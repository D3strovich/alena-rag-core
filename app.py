# app.py
import os
import json
from datetime import datetime
from typing import List, Literal, Optional, Dict

import requests
from fastapi import FastAPI, HTTPException
from fastapi.responses import JSONResponse, StreamingResponse
from pydantic import BaseModel

# ==========================
# Конфигурация
# ==========================
LMSTUDIO_HOST = os.getenv("LMSTUDIO_HOST", "http://127.0.0.1:1234")
CHAT_URL = f"{LMSTUDIO_HOST}/v1/chat/completions"
COMP_URL = f"{LMSTUDIO_HOST}/v1/completions"
MODEL_NAME = os.getenv("LMSTUDIO_MODEL", "mistral-7b-instruct-v0.2")
TIMEOUT = int(os.getenv("LLM_TIMEOUT", "60"))
USE_LLM_BYPASS = os.getenv("USE_LLM_BYPASS", "0") == "1"  # 1 = генерить отчёт без вызова LLM (для диагностики)

# ==========================
# Хранилище сессий (in-memory)
# ==========================
# dialogues[session_id] = [{"role":"user"|"assistant","content":"..."}]
dialogues: Dict[str, List[Dict[str, str]]] = {}

# ==========================
# Схемы
# ==========================
class MessageIn(BaseModel):
    session_id: str
    text: str

class ReportRequest(BaseModel):
    session_id: str
    child_id: Optional[str] = "child-001"
    format: Literal["json", "docx"] = "json"  # по умолчанию JSON
    temperature: float = 0.3
    max_tokens: int = 1024

# ==========================
# Утилиты
# ==========================
def append_message(session_id: str, role: Literal["user", "assistant"], content: str):
    if session_id not in dialogues:
        dialogues[session_id] = []
    dialogues[session_id].append({"role": role, "content": content})

def get_dialogue_text(session_id: str) -> str:
    msgs = dialogues.get(session_id, [])
    lines = []
    for m in msgs:
        who = "Ребёнок" if m["role"] == "user" else "Психолог"
        lines.append(f"{who}: {m['content']}")
    return "\n".join(lines)

# ==========================
# Вызов модели: chat → fallback completions
# ==========================
def call_llm(system_prompt: str, user_prompt: str, temperature: float, max_tokens: int) -> str:
    """
    1) Пробуем /v1/chat/completions (только роли user/assistant; вшиваем system в user).
    2) Если не вышло — уходим на /v1/completions с шаблоном Mistral [INST] <<SYS>> ... [/INST].
    Возвращаем текст ответа ассистента.
    """
    # --- Вариант 1: CHAT ---
    merged_user = (
        "Инструкция для ассистента (не показывать пользователю):\n"
        f"{system_prompt}\n\n"
        "Запрос пользователя:\n"
        f"{user_prompt}"
    )
    chat_payload = {
        "model": MODEL_NAME,
        "messages": [{"role": "user", "content": merged_user}],
        "temperature": temperature,
        "max_tokens": max_tokens,
    }
    try:
        r = requests.post(CHAT_URL, headers={"Content-Type":"application/json"}, json=chat_payload, timeout=TIMEOUT)
        print("== CHAT status:", r.status_code)
        print("== CHAT body  :", r.text[:800])
        if r.status_code == 200:
            data = r.json()
            return data["choices"][0]["message"]["content"].strip()
    except Exception as e:
        print("== CHAT exception:", repr(e))

    # --- Вариант 2: COMPLETIONS ---
    inst_prompt = f"[INST] <<SYS>>\n{system_prompt}\n<</SYS>>\n\n{user_prompt} [/INST]"
    comp_payload = {
        "model": MODEL_NAME,
        "prompt": inst_prompt,
        "temperature": temperature,
        "max_tokens": max_tokens,
    }
    r = requests.post(COMP_URL, headers={"Content-Type":"application/json"}, json=comp_payload, timeout=TIMEOUT)
    print("== COMP status:", r.status_code)
    print("== COMP body  :", r.text[:800])
    r.raise_for_status()
    data = r.json()
    return data["choices"][0]["text"].strip()

# ==========================
# Промпты
# ==========================
SYSTEM_REPORT_PROMPT = (
    "Ты — помощник-психолог. На основе стенограммы беседы с ребёнком создай краткий, аккуратный отчёт. "
    "Не ставь диагнозов. Используй только факты из диалога. Структурируй вывод."
)

def build_report_prompt(dialogue_text: str, child_id: str) -> str:
    today = datetime.now().strftime("%Y-%m-%d")
    return f"""
Сгенерируй отчёт СТРОГО в JSON со следующими полями:
- child_id (строка),
- session_date (YYYY-MM-DD),
- summary (2–4 предложения),
- observations (список фактических наблюдений по речи/аффекту/темам),
- strengths (список сильных сторон/ресурсов),
- concerns (список рисков/опасений),
- recommendations (список рекомендаций психологу/родителям/школе),
- next_steps (список конкретных шагов),
- risk_level (строка: "low"|"medium"|"high").

Если какой-то информации нет в беседе — верни пустую строку или пустой список.
Не добавляй комментарии. Ответ ТОЛЬКО корректный JSON.

Данные:
- child_id: "{child_id}"
- session_date: "{today}"

Стенограмма (может быть неполной, генерируй отчёт по имеющимся данным):
\"\"\" 
{dialogue_text}
\"\"\"
""".strip()

# ==========================
# DOCX
# ==========================
def build_docx_from_report(report: dict) -> bytes:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from io import BytesIO

    doc = Document()
    title = doc.add_heading("Отчёт по сессии (детский психолог)", level=1)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph(f"Ребёнок: {report.get('child_id','')}")
    doc.add_paragraph(f"Дата сессии: {report.get('session_date','')}")
    doc.add_paragraph("")

    def add_section(h, content):
        doc.add_heading(h, level=2)
        if isinstance(content, list):
            for item in content:
                doc.add_paragraph(f"• {item}")
        else:
            doc.add_paragraph(content or "")

    add_section("Краткое резюме", report.get("summary",""))
    add_section("Наблюдения", report.get("observations",[]))
    add_section("Сильные стороны", report.get("strengths",[]))
    add_section("Опасения/риски", report.get("concerns",[]))
    add_section("Рекомендации", report.get("recommendations",[]))
    add_section("Следующие шаги", report.get("next_steps",[]))
    add_section("Уровень риска", report.get("risk_level",""))

    bio = BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio.read()

# ==========================
# FastAPI
# ==========================
app = FastAPI(title="Psych Dialogue → Report API", version="1.2.0")

@app.get("/health")
def health():
    return {
        "status": "ok",
        "model": MODEL_NAME,
        "chat_url": CHAT_URL,
        "comp_url": COMP_URL,
        "bypass": USE_LLM_BYPASS
    }

@app.post("/message/user")
def post_user_message(msg: MessageIn):
    append_message(msg.session_id, "user", msg.text.strip())
    return {"ok": True, "messages": len(dialogues[msg.session_id])}

@app.post("/message/assistant")
def post_assistant_message(msg: MessageIn):
    append_message(msg.session_id, "assistant", msg.text.strip())
    return {"ok": True, "messages": len(dialogues[msg.session_id])}

@app.get("/dialogue/{session_id}")
def get_dialogue(session_id: str):
    return {"session_id": session_id, "messages": dialogues.get(session_id, [])}

@app.post("/report")
def generate_report(req: ReportRequest):
    msgs = dialogues.get(req.session_id, [])
    if not msgs:
        raise HTTPException(status_code=400, detail="Для этой сессии нет сообщений. Сначала отправьте /message/user и/или /message/assistant.")

    dialogue_text = get_dialogue_text(req.session_id)

    # Быстрый байпас без LLM для диагностики
    if USE_LLM_BYPASS:
        report = {
            "child_id": req.child_id or "child-001",
            "session_date": datetime.now().strftime("%Y-%m-%d"),
            "summary": "Тестовый отчёт (LLM BYPASS). Диалог получен, генерация без модели.",
            "observations": ["Ребёнок сообщил о переживаниях", "Был диалог с ассистентом"],
            "strengths": ["Готовность говорить о чувствах"],
            "concerns": [],
            "recommendations": ["Продолжить беседу", "Задавать уточняющие вопросы"],
            "next_steps": ["Назначить следующую встречу"],
            "risk_level": "low"
        }
        if req.format == "json":
            return JSONResponse(report)
        doc_bytes = build_docx_from_report(report)
        filename = f"psych_report_{req.session_id}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
        return StreamingResponse(
            iter([doc_bytes]),
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            headers={"Content-Disposition": f'attachment; filename="{filename}"'}
        )

    user_prompt = build_report_prompt(dialogue_text, req.child_id or "child-001")
    raw = call_llm(SYSTEM_REPORT_PROMPT, user_prompt, temperature=req.temperature, max_tokens=req.max_tokens)

    # Пытаемся распарсить JSON
    try:
        report = json.loads(raw)
    except Exception:
        start = raw.find("{"); end = raw.rfind("}")
        if start != -1 and end != -1 and end > start:
            try:
                report = json.loads(raw[start:end+1])
            except Exception as e:
                raise HTTPException(status_code=502, detail=f"Model returned near-JSON but invalid: {repr(e)} | RAW: {raw[:800]}")
        else:
            raise HTTPException(status_code=502, detail=f"Model returned non-JSON: {raw[:800]}")

    # Заполним обязательные поля
    report.setdefault("child_id", req.child_id or "child-001")
    report.setdefault("session_date", datetime.now().strftime("%Y-%m-%d"))
    report.setdefault("summary", "")
    report.setdefault("observations", [])
    report.setdefault("strengths", [])
    report.setdefault("concerns", [])
    report.setdefault("recommendations", [])
    report.setdefault("next_steps", [])
    report.setdefault("risk_level", "low")

    if req.format == "json":
        return JSONResponse(report)

    # DOCX
    try:
        doc_bytes = build_docx_from_report(report)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"DOCX build error: {e}")

    filename = f"psych_report_{req.session_id}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
    return StreamingResponse(
        iter([doc_bytes]),
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'}
    )
