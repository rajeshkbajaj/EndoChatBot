import base64
import os
import re
import shutil
import subprocess
from pathlib import Path
from urllib.parse import quote, urlsplit, urlunsplit
from lxml import etree as ElementTree


_SEARCH_STOP_WORDS = frozenset({
    "a", "an", "and", "are", "as", "at", "be", "by", "can", "could", "do", "does", "for", "from",
    "get", "how", "i", "in", "is", "it", "me", "of", "on", "or", "please", "show", "tell", "that",
    "the", "there", "these", "this", "to", "what", "when", "where", "which", "who", "why", "with",
})


def build_polarion_chat_query(question):
    item_id = re.search(r"\b[A-Za-z][A-Za-z0-9_]*-\d+\b", question or "")
    if item_id:
        return f'id:"{item_id.group(0).upper()}"'
    terms = []
    for token in re.findall(r"[A-Za-z0-9_]+", question or ""):
        token = token.lower()
        if len(token) > 1 and token not in _SEARCH_STOP_WORDS and token not in terms:
            terms.append(token)
        if len(terms) == 8:
            break
    if not terms:
        return ""
    return "(" + " OR ".join(f"title:{term} OR description:{term}" for term in terms) + ")"


def search_polarion_chat(question, project_id, query_work_items, max_items=10, base_url=None):
    project_id = (project_id or "").strip()
    if not project_id:
        return False, "Select Polarion as the document source and enter a Project ID before asking a question."
    if not re.fullmatch(r"[A-Za-z0-9_.-]+", project_id):
        return False, "Enter a valid Polarion project short code containing only letters, numbers, underscores, dots or hyphens."
    query = build_polarion_chat_query(question)
    if not query:
        return False, "Include a work item ID or specific search terms in your question."
    items, error = query_work_items(project_id, query, max_items)
    if error:
        return False, f"Polarion search failed: {error}"
    if not items:
        return True, f"No matching Polarion work items were found in project {project_id}. Try a work item ID or different search terms."

    def safe_text(value):
        return re.sub(r"([\\`*_{}\[\]()<>#!|])", r"\\\1", str(value or ""))

    lines = [f"Polarion work items in project **{safe_text(project_id)}** (direct search results, not an AI-generated answer):"]
    for item in items:
        item_id = str(item.get("id") or "")
        lines.append(f"\n**{safe_text(item_id or '(ID unavailable)')}: {safe_text(item.get('title', '(no title)'))}**")
        if base_url and re.fullmatch(r"[A-Za-z0-9_.-]+", item_id):
            item_url = (f"{normalize_polarion_base_url(base_url)}/polarion/#/project/"
                        f"{quote(project_id, safe='')}/workitem?id={quote(item_id, safe='')}")
            lines.append(f"\n[Open work item in Polarion]({item_url})")
        for field in ("type", "status", "description", "_uri"):
            if item.get(field):
                label = "Polarion URI" if field == "_uri" else field.capitalize()
                lines.append(f"\n{label}: {safe_text(item[field])}")
        if item.get("testSteps"):
            lines.append("\nTest steps:")
            for step in item["testSteps"]:
                lines.append(f"\n- {safe_text(step.get('step', ''))}: {safe_text(step.get('description', ''))}")
                if step.get("expectedResult"):
                    lines.append(f"  Expected: {safe_text(step['expectedResult'])}")
        elif item.get("testStepsError"):
            lines.append("\nTest steps could not be retrieved.")
    if len(items) >= max_items:
        lines.append(f"\nShowing up to {max_items} results; narrow the question to find additional matches.")
    lines.append("\nDescriptions may be truncated; consult the Polarion work item for complete source content.")
    return True, "\n".join(lines)


def normalize_polarion_base_url(base_url):
    parsed_url = urlsplit((base_url or "").strip())
    if parsed_url.scheme not in {"http", "https"} or not parsed_url.netloc:
        raise ValueError("Enter a valid Polarion URL beginning with http:// or https://.")

    path = parsed_url.path.rstrip("/")
    if path.lower().endswith("/polarion"):
        path = path[:-len("/polarion")]
    return urlunsplit((parsed_url.scheme, parsed_url.netloc, path, "", "")).rstrip("/")


def _encode_powershell_value(value):
    return base64.b64encode(value.encode("utf-8")).decode("ascii")


def _safe_helper_error(output):
    if "No stored credentials found" in output:
        return "No DPAPI-stored Polarion credentials were found for this host. Configure them with the Polarion skill setup script."
    status_match = re.search(r"HTTP\s+(\d{3})", output, re.IGNORECASE)
    if status_match:
        if re.search(r"SOAP request to '[^']*/SessionWebService' failed", output, re.IGNORECASE):
            return f"Polarion SOAP login failed with HTTP {status_match.group(1)}. Check the secure credential setup and server."
        return f"Polarion SOAP request failed with HTTP {status_match.group(1)}."
    if "SOAP Fault" in output:
        return "Polarion rejected the SOAP request. Check the project permissions and SOAP operation."
    return "The secure Polarion helper failed. Check its local setup and connectivity; do not paste credentials into chat."


class PolarionSoapClient:
    def __init__(self, base_url, helper_script=None, powershell_executable=None):
        self.base_url = normalize_polarion_base_url(base_url)
        configured_script = helper_script or os.getenv("COPILOT_POLARION_SOAP_HELPER")
        self.helper_script = Path(configured_script).expanduser() if configured_script else (
            Path.home() / ".copilot" / "skills" / "polarion" / "scripts" / "Invoke-PolarionSoap.ps1"
        )
        self.helper_script = self.helper_script.resolve()
        if not self.helper_script.is_file():
            raise FileNotFoundError("The DPAPI-backed Polarion SOAP helper was not found.")

        configured_powershell = powershell_executable or os.getenv("COPILOT_POWERSHELL_EXECUTABLE")
        self.powershell_executable = configured_powershell or shutil.which("powershell.exe") or shutil.which("pwsh")
        if not self.powershell_executable:
            raise FileNotFoundError("PowerShell was not found; the secure Polarion helper requires PowerShell.")

    def request(self, service, operation, body_xml):
        service_namespaces = {
            "TrackerWebService": ("trac", "http://tracker.ws.polarion.com/"),
            "ProjectWebService": ("proj", "http://project.ws.polarion.com/"),
            "TestManagementWebService": ("test", "http://testmanagement.ws.polarion.com/"),
        }
        service_namespace = service_namespaces.get(service)
        if not service_namespace:
            return None, f"Unsupported Polarion SOAP service: {service}"

        prefix, namespace_uri = service_namespace
        try:
            body_root = ElementTree.fromstring(f'<bridge xmlns:svc="{namespace_uri}">{body_xml}</bridge>')
        except ElementTree.ParseError:
            return None, "The chatbot generated an invalid Polarion SOAP request."
        if len(body_root) != 1:
            return None, "The chatbot generated an invalid Polarion SOAP operation."

        ElementTree.register_namespace(prefix, namespace_uri)
        body_xml = ElementTree.tostring(body_root[0], encoding="unicode")
        operation = body_root[0].tag.rsplit("}", 1)[-1]
        encoded_values = {
            "helper_path": _encode_powershell_value(str(self.helper_script)),
            "base_url": _encode_powershell_value(self.base_url),
            "service": _encode_powershell_value(service),
            "operation": _encode_powershell_value(operation),
            "body": _encode_powershell_value(body_xml),
        }
        powershell_script = "\n".join(
            f"${name} = [System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String('{encoded}'))"
            for name, encoded in encoded_values.items()
        )
        powershell_script += "\n$soapResponse = & $helper_path -BaseUrl $base_url -Service $service -Operation $operation -Body $body\n"
        powershell_script += "[System.Console]::Out.Write($soapResponse.OuterXml)\n"
        encoded_command = base64.b64encode(powershell_script.encode("utf-16le")).decode("ascii")

        try:
            completed = subprocess.run(
                [
                    self.powershell_executable,
                    "-NoLogo",
                    "-NoProfile",
                    "-NonInteractive",
                    "-ExecutionPolicy",
                    "Bypass",
                    "-EncodedCommand",
                    encoded_command,
                ],
                capture_output=True,
                text=True,
                timeout=90,
                check=False,
            )
        except subprocess.TimeoutExpired:
            return None, "Polarion SOAP request timed out."
        except OSError:
            return None, "PowerShell could not start the secure Polarion helper."

        if completed.returncode != 0:
            return None, _safe_helper_error(f"{completed.stdout}\n{completed.stderr}")

        response_xml = completed.stdout.strip()
        try:
            parser = ElementTree.XMLParser(recover=True, resolve_entities=False, no_network=True)
            ElementTree.fromstring(response_xml.encode("utf-8"), parser=parser)
        except (ElementTree.XMLSyntaxError, ValueError):
            return None, "The secure Polarion helper returned an invalid SOAP response."
        return response_xml, None