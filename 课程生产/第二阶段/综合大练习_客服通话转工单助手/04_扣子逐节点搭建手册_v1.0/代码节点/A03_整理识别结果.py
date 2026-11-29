import json

async def main(args: Args) -> Output:
    p = args.params
    call_id = str(p.get("call_id", "")).strip()
    code = p.get("code")
    raw = p.get("text")
    text = raw.strip() if isinstance(raw, str) else ""
    ok = str(code) == "0" and bool(text)
    error = {} if ok else {
        "stage": "asr",
        "code": "ASR_EMPTY_OR_FAILED",
        "provider_code": str(code),
        "message": str(p.get("msg") or "识别失败或文本为空，请检查音频与插件调用记录")
    }
    return {
        "ok": ok,
        "call_id": call_id,
        "status": "transcribed" if ok else "asr_failed",
        "transcript": text if ok else "",
        "error_json": json.dumps(error, ensure_ascii=False)
    }
