def get_env_int(env_getter, key, default):
    value = env_getter(key)
    if value in (None, ""):
        return default
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def build_recent_history_messages(history, max_turns=6, char_budget=12000):
    if not history or max_turns <= 0 or char_budget <= 0:
        return []

    selected = []
    total_chars = 0
    user_turns = 0

    for message in reversed(history):
        role = message.get("role")
        content = message.get("content", "")
        if role not in {"user", "assistant"} or not isinstance(content, str):
            continue

        content = content.strip()
        if not content:
            continue

        projected = total_chars + len(content)
        if selected and projected > char_budget:
            break
        if not selected and len(content) > char_budget:
            content = content[-char_budget:]
            projected = len(content)

        selected.append({"role": role, "content": content})
        total_chars = projected
        if role == "user":
            user_turns += 1
            if user_turns >= max_turns:
                break

    selected.reverse()
    return selected


def get_memory_usage(history, max_turns=6, char_budget=12000):
    remembered = build_recent_history_messages(
        history,
        max_turns=max_turns,
        char_budget=char_budget,
    )
    remembered_turns = sum(1 for message in remembered if message.get("role") == "user")
    remembered_chars = sum(
        len((message.get("content") or "").strip())
        for message in remembered
        if isinstance(message.get("content"), str)
    )
    return {
        "remembered_messages": len(remembered),
        "remembered_turns": remembered_turns,
        "remembered_chars": remembered_chars,
        "max_turns": max_turns,
        "char_budget": char_budget,
    }


def format_memory_usage(history, max_turns=6, char_budget=12000):
    usage = get_memory_usage(history, max_turns=max_turns, char_budget=char_budget)
    return (
        f"{usage['remembered_turns']} turn(s) remembered / {usage['max_turns']} max"
        f" | {usage['remembered_chars']:,} / {usage['char_budget']:,} chars"
    )
