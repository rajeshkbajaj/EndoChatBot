param(
    [switch]$CheckOnly,
    [switch]$Network
)

$ErrorActionPreference = "Stop"
$ProjectRoot = $PSScriptRoot
Set-Location $ProjectRoot

$VenvPath = Join-Path $ProjectRoot ".venv"
$PythonExe = Join-Path $VenvPath "Scripts\python.exe"
$RequirementsFile = Join-Path $ProjectRoot "requirements.txt"
$RequirementsMarker = Join-Path $VenvPath ".requirements.sha256"

if (-not (Test-Path $RequirementsFile)) {
    throw "requirements.txt not found in $ProjectRoot"
}

$RebuildVenv = -not (Test-Path $PythonExe)
if (-not $RebuildVenv) {
    try {
        $null = & $PythonExe -c "import sys, streamlit" 2>&1
        $RebuildVenv = $LASTEXITCODE -ne 0
    } catch {
        $RebuildVenv = $true
    }
}
if (-not $RebuildVenv) {
    try {
        $null = & $PythonExe -m pip check 2>&1
        $RebuildVenv = $LASTEXITCODE -ne 0
    } catch {
        $RebuildVenv = $true
    }
}

if ($RebuildVenv) {
    $PythonLauncher = Get-Command py.exe -ErrorAction SilentlyContinue
    if (-not $PythonLauncher) {
        throw "Python 3.12 is required. Install it with the Windows Python Launcher, then run start_app.bat again."
    }
    Write-Host "Repairing the project venv with installed Python 3.12..." -ForegroundColor Yellow
    & $PythonLauncher.Source -3.12 -m venv --clear $VenvPath
    if ($LASTEXITCODE -ne 0) {
        throw "Could not create the project venv with Python 3.12."
    }
}

$RequirementsHash = (Get-FileHash -Algorithm SHA256 $RequirementsFile).Hash
$InstalledHash = if (Test-Path $RequirementsMarker) {
    (Get-Content -Raw $RequirementsMarker).Trim()
} else {
    ""
}

if ($RebuildVenv -or $InstalledHash -ne $RequirementsHash) {
    Write-Host "Installing project requirements..." -ForegroundColor Yellow
    & $PythonExe -m pip install -r $RequirementsFile
    if ($LASTEXITCODE -ne 0) {
        throw "Dependency installation failed. Check the network connection and try again."
    }
    Set-Content -Path $RequirementsMarker -Value $RequirementsHash -Encoding ascii
}

& $PythonExe -m pip check
if ($LASTEXITCODE -ne 0) {
    throw "The project venv has dependency conflicts. Review requirements.txt and retry."
}

function Get-ProjectSetting([string]$Name) {
    $value = $null
    foreach ($configName in @(".env", ".env.local")) {
        $configPath = Join-Path $ProjectRoot $configName
        if (-not (Test-Path $configPath)) { continue }
        foreach ($line in Get-Content -Path $configPath) {
            if ($line -match ("^\s*(?:export\s+)?" + [regex]::Escape($Name) + "\s*=(.*)$")) {
                $value = $Matches[1].Trim()
                if ($value.Length -ge 2) {
                    $first = $value[0]
                    $last = $value[$value.Length - 1]
                    if (($first -eq '"' -and $last -eq '"') -or ($first -eq "'" -and $last -eq "'")) {
                        $value = $value.Substring(1, $value.Length - 2)
                    }
                }
            }
        }
    }
    $processValue = [Environment]::GetEnvironmentVariable($Name)
    if (-not [string]::IsNullOrWhiteSpace($processValue)) { $value = $processValue }
    return $value
}

if ($CheckOnly) {
    Write-Host "Project environment is healthy: $PythonExe" -ForegroundColor Green
}

$BindAddress = "127.0.0.1"
$SslCertFile = $null
$SslKeyFile = $null
$PublicHost = $null
if ($Network) {
    $PasswordConfigured = -not [string]::IsNullOrWhiteSpace((Get-ProjectSetting "APP_PASSWORD"))
    if (-not $PasswordConfigured) {
        throw "Network mode requires APP_PASSWORD in .env.local or the process environment. The value is never printed."
    }
    $SslCertFile = Get-ProjectSetting "APP_SSL_CERT_FILE"
    $SslKeyFile = Get-ProjectSetting "APP_SSL_KEY_FILE"
    $PublicHost = Get-ProjectSetting "APP_PUBLIC_HOST"
    if ([string]::IsNullOrWhiteSpace($SslCertFile) -xor [string]::IsNullOrWhiteSpace($SslKeyFile)) {
        throw "Set both APP_SSL_CERT_FILE and APP_SSL_KEY_FILE, or leave both unset."
    }
    if (-not [string]::IsNullOrWhiteSpace($SslCertFile)) {
        if (-not (Test-Path $SslCertFile -PathType Leaf) -or -not (Test-Path $SslKeyFile -PathType Leaf)) {
            throw "The configured TLS certificate or private key file does not exist."
        }
        if ([string]::IsNullOrWhiteSpace($PublicHost)) {
            throw "Set APP_PUBLIC_HOST to the DNS name covered by the TLS certificate."
        }
        if ($PublicHost -match '[/\\:]') {
            throw "APP_PUBLIC_HOST must be a DNS hostname only, without a scheme, slash, or port."
        }
    }
    $BindAddress = "0.0.0.0"
}

if ($CheckOnly) {
    if ($Network) {
        if ($SslCertFile) {
            Write-Host "Password-protected HTTPS network mode is ready for launch." -ForegroundColor Green
        } else {
            Write-Host "Password-protected HTTP network mode is ready; browser microphone access requires IT-provided HTTPS." -ForegroundColor Yellow
        }
    }
    exit 0
}

$Port = 8503
while ($Port -le 8510) {
    $Listener = $null
    try {
        $ListenAddress = if ($Network) { [System.Net.IPAddress]::Any } else { [System.Net.IPAddress]::Loopback }
        $Listener = [System.Net.Sockets.TcpListener]::new($ListenAddress, $Port)
        $Listener.Start()
        $Listener.Stop()
        break
    } catch {
        if ($Listener) { $Listener.Stop() }
        $Port++
    }
}
if ($Port -gt 8510) {
    throw "No available app port found between 8503 and 8510."
}

if ($Network) {
    Write-Host "Starting password-protected network mode on port $Port." -ForegroundColor Yellow
    if ($SslCertFile) {
        Write-Host "HTTPS URL: https://${PublicHost}:$Port"
    } else {
        $LanAddresses = @(
            Get-NetIPConfiguration |
                Where-Object { $_.IPv4DefaultGateway } |
                ForEach-Object { $_.IPv4Address } |
                Where-Object { $_.IPAddress -and $_.IPAddress -notlike '127.*' } |
                Select-Object -ExpandProperty IPAddress -Unique
        )
        if ($LanAddresses.Count) {
            foreach ($Address in $LanAddresses) {
                Write-Host "HTTP URL: http://${Address}:$Port"
            }
        } else {
            Write-Host "No active LAN IPv4 address found. Check the network adapter after startup."
        }
        Write-Host "Browser microphone access will remain disabled on these HTTP URLs."
    }
    Write-Host "Allow TCP port $Port only on the approved private network in Windows Firewall. Do not port-forward this app."
} else {
    Write-Host "Starting Medtronic Endoscopy ChatBot at http://localhost:$Port" -ForegroundColor Green
}
$StreamlitArgs = @(
    "-m", "streamlit", "run", (Join-Path $ProjectRoot "app.py"),
    "--server.address", $BindAddress,
    "--server.port", "$Port"
)
if ($Network -and $SslCertFile) {
    $StreamlitArgs += @("--server.sslCertFile", $SslCertFile, "--server.sslKeyFile", $SslKeyFile)
}
& $PythonExe @StreamlitArgs
exit $LASTEXITCODE