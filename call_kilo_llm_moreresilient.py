
### Improvements 
###to make it potentially more resilient

## Pipeline error: HTTPSConnectionPool(host='api.kilo.ai', port=443): Read timed out. (read timeout=180)
# 1. Add an automatic retry + shorter per-attempt timeout (timeout=90, 2 attempts): If the first free-tier route stalls, retrying immediately often hits a faster backend node in 10–15 seconds instead of waiting 3 full minutes to fail.
# 2. Trim abstract length slightly in run_demo_step1 ([:800] instead of [:1200]): Cuts ~30% of input tokens so free models respond noticeably faster without losing the core findings.


###replacement for call_kilo_llm


def call_kilo_llm(prompt: str, model: str = KILO_DEFAULT_MODEL, temperature: float = 0.25, json_mode: bool = True) -> str:
    """Call Kilo Gateway's free auto-router with automatic retry on slow free-tier nodes."""
    headers = {"Content-Type": "application/json"}
    payload = {
        "model": model,
        "temperature": temperature,
        "messages": [{"role": "user", "content": prompt}],
    }
    if json_mode:
        payload["response_format"] = {"type": "json_object"}

    last_err = None
    for attempt in range(2):
        try:
            r = requests.post(KILO_CHAT_URL, headers=headers, json=payload, timeout=90)
            if not r.ok:
                raise RuntimeError(f"Kilo Gateway HTTP {r.status_code}: {r.text[:400]}")
            data = r.json()
            return (data.get("choices") or [{}])[0].get("message", {}).get("content", "").strip()
        except (requests.exceptions.Timeout, RuntimeError) as exc:
            last_err = exc
            time.sleep(2)
    raise RuntimeError(f"Free LLM tier timed out or busy after 2 attempts ({last_err}). Please click Run again.")
