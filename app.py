"""E2FESH • python -m streamlit run app.py
Requires Streamlit with components v2, python-docx and requests. PDF support uses pypdf.
Keep eqfesh-alert.png and E2fesh Sound.m4a beside app.py for the contradiction alert.
"""
from __future__ import annotations

import base64
import io
import json
import os
import re
import tempfile
import uuid
from datetime import datetime
from pathlib import Path
from urllib.parse import urlsplit
from zipfile import ZipFile

import requests
import streamlit as st
from docx import Document

try:
    from pypdf import PdfReader
except ImportError:
    PdfReader = None

ROOT = Path(__file__).resolve().parent
CHATS = ROOT / "chats"
BATCH = 28  # Up to 28 pairs per click (e.g. an 8-claim case finishes in one run).
MAX_UPLOAD = 8 * 1024 * 1024
MAX_CLAIMS = 500
LABELS = {"contradiction", "entailment", "neutral"}


def now():
    return datetime.now().astimezone().isoformat(timespec="seconds")


def fresh_case():
    return dict(id=uuid.uuid4().hex, title="", created=now(), saved=None,
                messages=[], claims=[], checks=[])


def save_case(case):
    CHATS.mkdir(exist_ok=True)
    record = dict(case, saved=now())
    target = CHATS / (case["id"] + ".json")
    with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", dir=CHATS, delete=False) as f:
        temp = Path(f.name)
        json.dump(record, f, ensure_ascii=False, indent=2)
    try:
        temp.replace(target)
    finally:
        temp.unlink(missing_ok=True)
    case["saved"] = record["saved"]


def read_case(uid):
    if not re.fullmatch("[0-9a-f]{32}", uid):
        raise ValueError
    record = json.loads((CHATS / f"{uid}.json").read_text(encoding="utf-8"))
    if not isinstance(record, dict) or record.get("id") != uid:
        raise ValueError
    for field in ["title", "created", "saved"]:
        if not isinstance(record.get(field), str):
            raise ValueError
    for field in ["messages", "claims", "checks"]:
        if not isinstance(record.get(field), list):
            raise ValueError
    for m in record["messages"]:
        if m.get("role") not in ("user", "bot") or not isinstance(m.get("text"), str):
            raise ValueError
    for c in record["claims"]:
        if not isinstance(c["text"], str) or not isinstance(c["source"], str):
            raise ValueError
    for result in record["checks"]:
        if result["label"] not in LABELS or not 0 <= result["a"] < result["b"] < len(record["claims"]):
            raise ValueError
    return record


def delete_case(uid):
    if not re.fullmatch("[0-9a-f]{32}", uid):
        raise ValueError
    (CHATS / f"{uid}.json").unlink(missing_ok=True)


def history():
    rows, broken = [], 0
    for path in CHATS.glob("*.json"):
        try:
            case = read_case(path.stem)
            rows.append(dict(id=case["id"], title=case["title"], saved=case["saved"],
                             count=len(case["claims"]), flags=sum(
                                 r["label"] == "contradiction" for r in case["checks"])))
        except (OSError, ValueError, TypeError, KeyError, AttributeError):
            broken += 1
    return sorted(rows, key=lambda row: row["saved"], reverse=True), broken


def file_text(item):
    name = item["name"]
    try:
        raw = base64.b64decode(item["content"], validate=True)
        if len(raw) > MAX_UPLOAD:
            raise ValueError
        ext = Path(name).suffix.lower()
        if ext == ".txt":
            text = raw.decode("utf-8-sig")
        elif ext == ".docx":
            with ZipFile(io.BytesIO(raw)) as z:
                if sum(e.file_size for e in z.infolist()) > 40_000_000:
                    raise ValueError
            doc = Document(io.BytesIO(raw))
            lines = [p.text for p in doc.paragraphs]
            for table in doc.tables:
                for row in table.rows:
                    lines.append(" | ".join(cell.text for cell in row.cells))
            text = "\n".join(lines)
        elif ext == ".pdf" and PdfReader:
            reader = PdfReader(io.BytesIO(raw))
            text = "\n".join(page.extract_text() or "" for page in reader.pages)
        else:
            raise ValueError
    except Exception as error:
        raise ValueError(f"ماعرفتش أقرأ «{name}». جرّب ملف نصّي أو انسخ الكلام هنا.") from error
    if not text.strip():
        raise ValueError(f"ملقيتش كلام في «{name}». لو الملف صور، انسخ النص هنا.")
    return text.strip()


_SECTION_SKIP = re.compile(
    r"^(?:questions?\b|important\b|caution\b|warning\b|notes?\b|instructions?\b|"
    r"الأسئلة|أسئلة|ملاحظات|ملاحظة|تنبيه|تحذير)",
    re.I,
)
_SECTION_SUMMARY = re.compile(r"^(?:case\s+summary|summary|ملخص(?:\s+القضية)?)\b", re.I)
_SECTION_HEADER = re.compile(
    r"^(?:statement|evidence|witness|testimony|exhibit|transcript|report|claim|"
    r"case\s+summary|questions?\s+for|important\s+analysis|"
    r"شهادة|أقوال|قول|دليل|الأدلة|تقرير|محضر|ملخص\s+القضية|أسئلة\s+للتحقيق|الأسئلة)\b.{0,100}$",
    re.I,
)
_DIVIDER = re.compile(r"^[=\-_*~#]{3,}\s*$")
_INLINE_META = re.compile(r"^(?:note|important\s+analysis\s+caution|caution|ملاحظة|تنبيه)\s*[:：]", re.I)


def _split_structured_sections(text):
    """Group structured case files (banner or titled sections) into coherent claims."""
    lines = text.splitlines()
    sections = []
    header, body = None, []
    i = 0
    while i < len(lines):
        s = lines[i].strip()
        # Pattern 1: === \n TITLE \n ===
        if _DIVIDER.match(s) and i + 2 < len(lines) and _DIVIDER.match(lines[i + 2].strip()) and lines[i + 1].strip():
            if header is not None:
                sections.append((header, "\n".join(body).strip()))
            header, body = lines[i + 1].strip(), []
            i += 3
            continue
        # Pattern 2: TITLE \n === (or ---)
        if s and i + 1 < len(lines) and _DIVIDER.match(lines[i + 1].strip()) and len(s) <= 120:
            if header is not None:
                sections.append((header, "\n".join(body).strip()))
            header, body = s, []
            i += 2
            continue
        # Pattern 3: Explicit standalone header line like "STATEMENT 1 – ..." or "شهادة ١:"
        if _SECTION_HEADER.match(s) and not re.search(r"[.!?؟]\s+\S", s):
            if header is not None:
                sections.append((header, "\n".join(body).strip()))
            header, body = s.rstrip(":："), []
            i += 1
            continue
        if header is not None and not _DIVIDER.match(s):
            body.append(lines[i])
        i += 1
    if header is not None:
        sections.append((header, "\n".join(body).strip()))

    if len(sections) < 2:
        return None

    kept = [(h, b) for h, b in sections if b and not _SECTION_SKIP.match(h)]
    non_summary = [(h, b) for h, b in kept if not _SECTION_SUMMARY.match(h)]
    chosen = non_summary or kept

    statements = []
    max_chunk = 850
    for h, b in chosen:
        # Drop trailing meta notes (e.g. "NOTE: The message extracts above are fictional...")
        paras = [p.strip() for p in re.split(r"\n\s*\n", b) if p.strip()]
        paras = [p for p in paras if not _INLINE_META.match(p)]
        if not paras:
            continue
        chunks, cur = [], ""
        for p in paras:
            cand = f"{cur}\n\n{p}" if cur else p
            if cur and len(h) + 2 + len(cand) > max_chunk:
                chunks.append(cur)
                cur = p
            else:
                cur = cand
        if cur:
            chunks.append(cur)
        for chunk in chunks:
            entry = f"{h}\n{chunk}"
            if entry not in statements:
                statements.append(entry)
    return statements or None


def split_claims(text):
    text = re.sub(r"^(?:افحص الكلام ده|افحص|راجع|check for contradictions?)\s*[:：]?\s*",
                  "", text.strip(), flags=re.I)
    structured = _split_structured_sections(text)
    if structured:
        return structured
    statements = []
    for line in text.splitlines():
        if _DIVIDER.match(line.strip()):
            continue
        if re.match(r"^(?:ملف القضية|case file)\s*[:：]", line.strip(), re.I):
            continue
        if re.fullmatch(r".{1,90}[:：]", line.strip()):
            continue
        for part in re.split(r"(?<=[.!?؟؛])\s+|\s+(?:لكن|ولكن|بينما|في حين أن)\s+", line):
            part = part.strip(" \t:：—-")
            if re.search(r"\w", part) and part not in statements:
                statements.append(part)
    return statements


def pending_pairs(case):
    done = {(p["a"], p["b"]) for p in case["checks"]}
    # Prioritize the latest statements, retaining all unfinished comparisons.
    for b in reversed(range(len(case["claims"]))):
        for a in reversed(range(b)):
            if (a, b) not in done:
                yield a, b


def api_request(url, key, route, payload=None):
    try:
        resp = requests.request(
            "GET" if payload is None else "POST", url + route, json=payload,
            headers={"Authorization": "Bearer " + key, "ngrok-skip-browser-warning": "true"},
            timeout=(10, 180), allow_redirects=False,
        )
        if resp.status_code in (401, 403):
            raise ValueError("المفتاح مرفوض. اتأكد إنك كاتب نفس قيمة E2FESH_API_KEY.")
        if resp.status_code in (413, 422):
            raise ValueError("النص طويل أو مش مناسب للفحص. جرّب جمل أقصر.")
        if resp.status_code != 200:
            raise ValueError(f"كولاب رجّع خطأ {resp.status_code}. راجع آخر خلية والرابط.")
        result = resp.json()
    except requests.exceptions.JSONDecodeError as error:
        raise ValueError("الرد مش من موديل اقفش. راجع رابط كولاب.") from error
    except (requests.RequestException, UnicodeError) as error:
        raise ValueError("الاتصال بكولاب وقف. اتأكد إن الجلسة شغّالة وراجع الرابط.") from error
    if not isinstance(result, dict):
        raise ValueError("رد كولاب مش مفهوم.")
    return result


def predict(url, key, premise, hypothesis):
    result = api_request(url, key, "/detect", {
        "premise": premise, "hypothesis": hypothesis, "explain": False,
    })
    label = str(result.get("verdict", "")).lower().strip(" .\n")
    if label not in LABELS:
        raise ValueError("رد الموديل مش واضح. جرّب الفحص تاني.")
    return label


def connect(state, event):
    url = re.sub(r"/(?:detect|chat|health)$", "", event["url"].strip().rstrip("/"))
    key = event["key"].strip() or (state.key if url == state.url else "")
    parts = urlsplit(url)
    if not parts.hostname or parts.username or parts.query or parts.fragment or not (
        parts.scheme == "https" or
        (parts.scheme == "http" and parts.hostname in ("localhost", "127.0.0.1"))
    ):
        raise ValueError("انسخ رابط HTTPS من آخر خلية في كولاب.")
    if not key or not key.isascii() or not key.isprintable():
        raise ValueError("اكتب مفتاح اقفش بحروف إنجليزي وأرقام أو رموز.")
    health = api_request(url, key, "/health")
    state.model_name = "Nile Chat" if health.get("model") == "Nile Chat" else "Qwen"
    state.chat_enabled = health.get("authenticated") is True and health.get("chat") is True
    if state.chat_enabled:
        state.notice = f"متصل بموديل {state.model_name}. الفحص والدردشة شغّالين."
    else:
        # Older notebooks expose a public health route and only authenticate /detect.
        predict(url, key, "الاجتماع كان يوم السبت.", "الاجتماع كان يوم الأحد.")
        state.notice = "متصل بنسخة التصنيف بس. شغّل E2FESH_API.ipynb عشان تفعّل الرد بالمصري."
    state.url, state.key, state.connected = url, key, True


def reply(case, text, **details):
    case["messages"].append(dict(role="bot", text=text, **details))


def search_words(text):
    text = re.sub(r"[\u064b-\u065f\u0670ـ]", "", text.casefold())
    return re.sub("[أإآ]", "ا", text)


_SMALL_TALK = re.compile(
    r"^(?:السلام عليكم|وعليكم السلام|اهلا|أهلا|أهلاً|مرحبا|مرحباً|ازيك|إزيك|عامل ايه|عامل إيه|"
    r"كيف حالك|انا بخير|أنا بخير|الحمد لله|شكرا|شكراً|متشكر|يسلمو|تسلم|تمام|ماشي|حاضر|اوكي|أوكي|"
    r"صباح الخير|مساء الخير|باي|مع السلامة|hi|hello|thanks|thank you|ok|bye)[\s!؟?.،]*$",
    re.I,
)


def chat_context(case, question, start, prompt=None):
    """Include the new comparisons first, then relevant older evidence from this case."""
    claims, checks = case["claims"], case["checks"]
    messages = case["messages"][:-1] if question else case["messages"]
    # Keep the last two exchanges for pronouns like "هو" and "كلامه". Never use
    # generated answers as evidence or send messages from another case.
    history = [dict(role=m["role"], text=m["text"][:450]) for m in messages
               if (m.get("question") or m.get("generated")) and not m.get("outdated")][-4:] if question else []
    if question and prompt is None and _SMALL_TALK.match(question.strip()):
        return dict(question=question, statements=[], total_statements=0,
                    recent_results=[], previous_results=[], history=history, pending_comparisons=0)
    prior_question = next((m["text"] for m in reversed(history) if m["role"] == "user"), "")
    common = {"فين", "ايه", "وايه", "ليه", "مين", "كان", "قال", "اللي", "قول", "كلامه", "الدليل"}
    terms = set(re.findall(r"\w{3,}", search_words(question))) - common
    prior = set(re.findall(r"\w{3,}", search_words(prior_question))) - common
    numbers = {int(s) for s in re.findall(r"\b\d{1,4}\b", question)}

    def score(i):
        body = search_words(claims[i]["text"])
        return (i + 1 in numbers, sum(w in body for w in terms), sum(w in body for w in prior))

    relevance = [score(i) for i in range(len(claims))]

    recent = sorted(
        checks[start:],
        key=lambda r: (r["label"] == "contradiction", r["label"] == "entailment"),
        reverse=True,
    )[:8]
    previous = sorted(reversed(checks[:start]), key=lambda r: (
        max(relevance[r["a"]], relevance[r["b"]]),
        r["label"] == "contradiction",
    ), reverse=True)[:8]
    chosen = dict.fromkeys(i for r in recent + previous for i in (r["a"], r["b"]))
    for i in sorted(range(len(claims)), key=lambda i: (relevance[i], i), reverse=True):
        if len(chosen) >= 24:
            break
        chosen[i] = None
    # Keep the prompt compact for 4B models on Colab so they don't echo the JSON context.
    limit = min(1200, 4200 // max(1, len(chosen)))
    statements = []
    for i in sorted(chosen):
        text = claims[i]["text"]
        if len(text) > limit:
            text = text[:limit//2] + " … " + text[-limit//2:]
        statements.append(dict(number=i+1, text=text))

    def comparisons(rows):
        return [dict(first=r["a"]+1, second=r["b"]+1, verdict=r["label"]) for r in rows]

    n = len(claims)
    return dict(question=prompt if prompt is not None else question, statements=statements, total_statements=n,
                recent_results=comparisons(recent), previous_results=comparisons(previous),
                history=history, pending_comparisons=n*(n-1)//2-len(checks))


def _is_prompt_echo(text):
    return any(marker in text for marker in (
        "بيانات القضية المتاحة", "الحوار السابق لفهم المتابعة", '{"statements":', "طلب المستخدم دلوقتي"
    ))


def _clean_reply(text):
    text = re.sub(r"<think>.*?</think>\s*", "", text, flags=re.S).strip()
    m = re.search(r"(?:^|\n)\s*\*{0,2}(?:الإجابة|الرد)\*{0,2}\s*[:：]\s*", text)
    if m and text[m.end():].strip():
        text = text[m.end():].strip()
    return re.sub(r"^(?:الحوار السابق[^\n]*\n+)+", "", text).strip()


def natural_reply(state, question, start, prompt=None):
    if not state.connected or not state.get("chat_enabled", False):
        return False
    case = state.case
    try:
        result = api_request(state.url, state.key, "/chat", chat_context(case, question, start, prompt=prompt))
        raw = result.get("reply")
        text = _clean_reply(raw) if isinstance(raw, str) else ""
        if not text or _is_prompt_echo(text):
            raise ValueError("الموديل مرجّعش رد واضح.")
    except ValueError as error:
        state.error = f"الرد بالمصري متاحش دلوقتي. {error}"
        return False
    details = dict(first=start, end=len(case["checks"])) if len(case["checks"]) > start else {}
    state.model_name = "Nile Chat" if result.get("model") == "Nile Chat" else "Qwen"
    reply(case, text, generated=True, model=state.model_name, **details)
    return True


def suggest_title(state):
    case = state.case
    prompt = ("اكتب عنوان فقط للمحادثة دي من ٣ إلى ٦ كلمات بالعربي. "
              "ركّز على موضوع الأدلة لو موجودة، وإلا على موضوع الدردشة. "
              "من غير مقدمة أو اتهامات أو علامات تنصيص.")
    context = chat_context(case, "", len(case["checks"]))
    context["question"] = prompt
    turns = [m for m in case["messages"] if m.get("question") or m.get("generated")]
    if not case["claims"]:
        context["history"] = [dict(role=m["role"], text=m["text"][:300])
                              for m in (turns if len(turns) <= 4 else turns[:2]+turns[-2:])]
    response = api_request(state.url, state.key, "/chat", context)
    text = response.get("reply")
    if isinstance(text, str) and text.strip():
        title = re.sub(r"^(?:عنوان(?: المحادثة| القضية)?|العنوان)\s*[:：]\s*", "", text.strip())
        title = title.strip('«»"“” *#.،!؟')
        if title and len(title) <= 80 and len(title.split()) <= 10 and "\n" not in title:
            return title
    raise ValueError("مقدرناش نقترح عنوان قصير. اكتب الاسم اللي تحبه.")


def exclude_claim(case, index):
    """Retain the chat transcript and reindex surviving comparisons and message ranges."""
    if not isinstance(index, int) or not 0 <= index < len(case["claims"]):
        raise ValueError("القول مش موجود.")
    case["claims"].pop(index)
    checks, offsets = [], [0]
    for check in case["checks"]:
        if index not in (check["a"], check["b"]):
            checks.append(dict(check, a=check["a"] - (check["a"] > index),
                               b=check["b"] - (check["b"] > index)))
        offsets.append(len(checks))
    case["checks"] = checks
    for msg in case["messages"]:
        if msg.get("end"):
            first, end = msg["first"], msg["end"]
            msg["first"], msg["end"] = offsets[first], offsets[end]
            if end - first != offsets[end] - offsets[first]:
                msg["outdated"] = True
    reply(case, "شلت القول من الأدلة والمقارنات. كلام الشات القديم لسه موجود.")


_EGYPTIAN_HINT = re.compile(
    r"(?:^|\s)(?:مش|ده|دي|دول|عشان|لسه|خالص|دلوقتي|النهارده|إيه|ايه|إنت|انت|مفيش|"
    r"بقالنا|معدية|بعتلي|بعتتلي|بعتله|شوفت|شافت|شافهوش|روحت|رحتش|كانش|قابلتش|خرجتش|اتكلمت|"
    r"ترابيزة|أخويا|صاحبتي|الرسايل|بتوضح|بتسجل|بتثبت|هتتأخر|اقعدي|جوه|لوحده|بالليل|تعبان|"
    r"هينام|هنام|هيخرج|هيقعد|هيعد|ما\s+\w+ش)(?=\s|$|[.،,!?؟:])",
    re.U,
)


def _needs_distill(text, model_name="Qwen"):
    if len(text) > 350 or len(re.findall(r"[A-Za-z]", text)) > 40:
        return True
    if model_name == "Qwen" and _EGYPTIAN_HINT.search(text):
        return True
    return False


def distill_claim(state, claim):
    """Strip section header locally; for Qwen translate Egyptian/long/English claims to crisp MSA for /detect."""
    if claim.get("nli"):
        return claim["nli"]
    if claim.get("distilled"):
        return claim["text"]
    claim["distilled"] = True
    raw = claim["text"]
    lines = [ln.strip() for ln in raw.splitlines() if ln.strip()]
    if len(lines) > 1 and len(lines[0]) <= 90 and _SECTION_HEADER.match(lines[0]):
        claim["source"] = lines[0]
        body = " ".join(lines[1:])
        claim["text"] = body
    else:
        body = raw
    model_name = state.get("model_name", "Qwen")
    if not _needs_distill(body, model_name) or not state.get("chat_enabled", False):
        return body
    if model_name == "Qwen":
        prompt = (
            "أعد صياغة القول التالي في جملة خبرية واحدة واضحة بالعربية الفصحى بدون أي مقدمات أو عناوين أو تنسيق. "
            "اذكر اسم الشخص وأهم الوقائع والأماكن والأشخاص والأوقات التي أكدها أو نفاها فقط."
        )
    else:
        prompt = (
            "لخّص القول ده في جملة واحدة واضحة بالعربي المصري بدون مقدمات أو عناوين أو علامات تنصيص، "
            "واذكر اسم الشخص وأهم الوقائع والأماكن والأوقات اللي أكدها أو نفاها."
        )
    try:
        resp = api_request(state.url, state.key, "/chat", dict(
            question=prompt,
            statements=[dict(number=1, text=body[:1950])],
            total_statements=1,
            recent_results=[],
            previous_results=[],
            history=[],
            pending_comparisons=0,
        ))
        summary = str(resp.get("reply", "")).strip()
        summary = re.sub(r"^(?:التلخيص|الملخص|القول|إعادة الصياغة|الترجمة)\s*[:：]\s*", "", summary)
        summary = re.sub(r"\s+", " ", summary).strip('«»"“” ')
        if summary and not _is_prompt_echo(summary) and len(summary) <= 450:
            claim["nli"] = summary
            return summary
    except ValueError:
        pass
    return body


def analyse(state):
    case = state.case
    start = len(case["checks"])
    if len(case["claims"]) < 2:
        reply(case, "سجّلت أول قول. اختار «ببعت دليل» تاني وابعت رواية تانية عشان أقارن بينهم.")
        return
    if not state.connected:
        state.notice = "الكلام موجود في القضية. وصّل كولاب وبعدين دوس «كمّل الفحص»."
        return
    try:
        for a, b in pending_pairs(case):
            first = distill_claim(state, case["claims"][a])
            second = distill_claim(state, case["claims"][b])
            label = predict(state.url, state.key, first, second)
            case["checks"].append(dict(a=a, b=b, label=label))
            if len(case["checks"]) - start >= BATCH:
                break
    except ValueError as error:
        state.connected = False
        state.error = str(error)
    results = case["checks"][start:]
    if not results:
        return
    flags = [p for p in results if p["label"] == "contradiction"]
    if flags:
        state.burst = uuid.uuid4().hex
    if flags:
        pairs_str = "، ".join(f"قول {p['a']+1} مع قول {p['b']+1}" for p in flags[:8])
        summary_prompt = (
            f"رصد الفحص تعارضاً محتملاً بين: {pairs_str}. "
            "اشرح التناقض بين هذه الأقوال المحددة فقط بوضوح وبأسلوب طبيعي، ولا تقل إن النتيجة محايدة."
            if state.get("model_name", "Qwen") == "Qwen"
            else f"الفحص لقى تعارض محتمل بين: {pairs_str}. "
                 "اشرح التناقض بين الأقوال دي بس بالمصري، وما تقولش إن النتيجة محايدة."
        )
    else:
        summary_prompt = None
    if natural_reply(state, "", start, prompt=summary_prompt):
        return
    if flags:
        answer = "اقفش! في كلام مش راكب على بعضه. راجع الروايتين واتأكد إنهم عن نفس الشخص ونفس الواقعة."
    else:
        answer = "ملقيتش تناقض في المقارنات دي. ده لوحده مش دليل إن الكلام كله صح."
    reply(case, answer, first=start, end=len(case["checks"]))


def chat_question(case, text):
    """Answer questions about this case from its actual records, without inventing evidence."""
    flags = [r for r in case["checks"] if r["label"] == "contradiction"]
    if re.search(r"لخّ?ص|ملخص|summary|تناقض|نتيجة", text, re.I):
        n = len(case["claims"])
        summary = f"عدد الأقوال في القضية {n}. خلّصنا {len(case['checks'])} من {n*(n-1)//2} مقارنة."
        if n < 2:
            summary += " محتاجين قولين على الأقل عشان نقدر نقارن."
        if flags:
            summary += "\nأقوال ممكن تتعارض مع بعض:\n" + "\n".join(
                f"• قول {p['a']+1} مع قول {p['b']+1}" for p in flags)
        elif case["checks"]:
            summary += " مفيش تناقض ظاهر في اللي اتفحص لحد دلوقتي."
        reply(case, summary)
    else:
        words = set(re.findall(r"\w{3,}", text)) - {"فين", "ايه", "إيه", "قال", "مين", "اللي", "كان", "عنها", "الكلام"}
        matches = [f"قول {i+1} من {claim['source']} — {claim['text']}" for i, claim in enumerate(case["claims"])
                   if any(w.casefold() in claim["text"].casefold() for w in words)]
        reply(case, "\n".join(matches[:10]) if matches else
              "أقدر أقارن الأقوال أو أدوّر على كلمة في القضية. جرّب «ملخص القضية» أو «فين اتذكر المخزن؟»")


def send(state, event):
    case = state.case
    message = event.get("text", "").strip()
    if event.get("evidence") is not True:
        if event.get("files"):
            raise ValueError("اختار «ببعت دليل» عشان تضيف الملفات للقضية.")
        if not message:
            raise ValueError("اكتب رسالة الأول.")
        if len(message) > 2000:
            raise ValueError("الرسالة طويلة على الدردشة العادية (الحد ٢٠٠٠ حرف). لو دي أقوال أو ملف قضية، اختار «ببعت دليل» الأول.")
        if not case["title"]:
            case["title"] = message.splitlines()[0][:42]
        case["messages"].append(dict(role="user", text=message, question=True))
        state.dirty = True
        if not natural_reply(state, message, len(case["checks"])):
            if message == "ملخص القضية":
                chat_question(case, message)
            else:
                reply(case, state.error or "وصّل كولاب بنوتبوك Qwen أو Nile Chat عشان نتكلم. رسالتك متسجلتش كدليل.")
        return

    files = [(f["name"], file_text(f)) for f in event.get("files", [])]
    submissions = files + ([(None, message)] if message else [])
    entries, claims = [], []
    for name, body in submissions:
        source = name or f"رسالة {1 + sum(m['role']=='user' for m in case['messages'] + entries)}"
        entries.append(dict(role="user", text=body, file=name, evidence=True))
        claims.extend(dict(text=c, source=source) for c in split_claims(body))
    if not claims:
        raise ValueError("اكتب قول أو اختار ملف الأول.")
    if len(claims) + len(case["claims"]) > MAX_CLAIMS or sum(len(m["text"]) for m in entries) > 150000:
        raise ValueError("الكلام كتير على قضية واحدة. جرّب جزء أصغر من الملف.")
    if not case["claims"] and not case["saved"]:
        case["title"] = (files[0][0] if files else message.splitlines()[0])[:42]
    case["messages"].extend(entries)
    case["claims"].extend(claims)
    state.dirty = True
    analyse(state)


def handle_event():
    s = st.session_state
    event = s.desk.action
    if not event or event["id"] == s.ack:
        return
    s.ack, s.notice, s.error, s.burst, s.suggested = event["id"], "", "", "", ""
    kind = event["kind"]
    try:
        if kind == "connect":
            s.connected = s.chat_enabled = False
            connect(s, event)
        elif kind == "disconnect":
            s.connected, s.chat_enabled, s.url, s.key = False, False, "", ""
        elif kind == "send":
            send(s, event)
        elif kind == "check":
            s.dirty = True
            analyse(s)
        elif kind == "exclude":
            exclude_claim(s.case, event["index"])
            s.dirty = True
        elif kind == "title" and s.connected and s.get("chat_enabled"):
            try:
                s.suggested = suggest_title(s)
            except ValueError:
                s.notice = "مقدرناش نقترح عنوان دلوقتي. تقدر تكتب اسم بنفسك."
        elif kind == "save" and s.case["messages"]:
            s.case["title"] = event["title"].strip()[:80] or s.case["title"]
            save_case(s.case)
            s.dirty = False
            s.notice = "اتحفظت القضية في السجل."
        elif kind == "delete":
            delete_case(event["uid"])
            if s.case["id"] == event["uid"]:
                s.case["saved"] = None
                s.dirty = bool(s.case["messages"])
            s.notice = "اتمسحت القضية من السجل."
        elif kind in ("new", "open"):
            s.case = read_case(event["uid"]) if kind == "open" else fresh_case()
            s.dirty = False
    except (OSError, ValueError, TypeError, KeyError, AttributeError) as error:
        if kind in ("send", "connect") and isinstance(error, ValueError):
            s.error = str(error)
        else:
            s.error = "ماقدرتش أفتح الملف أو أحفظه. اتأكد من مكان الملف وصلاحياته."


def media(filename):
    path = ROOT / filename
    if path.is_file():
        mime = {".png": "image/png", ".mp3": "audio/mpeg", ".m4a": "audio/mp4"}[path.suffix]
        return f"data:{mime};base64," + base64.b64encode(path.read_bytes()).decode("ascii")
    return ""

# The interface lives in one Streamlit component. No frontend build or second server.
CSS = r"""
@import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;500;600;700;800;900;1000&family=Lalezar&display=swap');
#app {
 --paper:#fff9eb; --ink:#191c2d; --red:#e4332c; --sun:#ffcb36; --dim:#5c5c65;
 --line:#d8d1c2; --soft:#f5efdf; --white:#fffefa; --mint:#28765c;
 font:600 16px/1.75 Cairo,Tahoma,Arial,sans-serif;color:var(--ink);background:var(--paper);
 min-height:100dvh; text-align:right; isolation:isolate; position:relative;
}
*{box-sizing:border-box}
button,input,textarea{font:inherit;color:inherit}
button,a{cursor:pointer;touch-action:manipulation}
button{border:0;background:none;padding:0;line-height:1.5;font-weight:800}
button:disabled{opacity:.52;cursor:default}
button:focus-visible,input:focus-visible,textarea:focus-visible,summary:focus-visible{outline:3px solid #347dc4;outline-offset:4px}
h1,h2,h3,p{margin:0}p{color:var(--dim)}h1,h2,h3,strong,b{font-weight:900;line-height:1.5}
svg{display:block;flex-shrink:0}
.row,.btn,.logo,.nav,.chip,.link{display:flex;align-items:center;gap:10px}
.between{justify-content:space-between}.wrap{flex-wrap:wrap}.grow{flex:1;min-width:0}.muted,small{color:var(--dim)}
.shell{max-width:1280px;width:89%;margin:auto}
header{border-bottom:1.5px solid var(--ink);background:var(--paper)}
header .shell{height:84px;display:grid;grid-template-columns:1fr auto 1fr;align-items:center}
.logo{justify-self:start;gap:6px;font:900 38px/1 Lalezar,Cairo,Tahoma,Arial,sans-serif;letter-spacing:-1px}
.logo span{transform:rotate(-5deg);display:inline-block}
.nav{gap:clamp(20px,3vw,55px);height:100%}
.nav button{display:flex;align-items:center;gap:8px;position:relative;font-size:16px;height:100%}
.nav button.active,.nav button:hover,.link:hover{color:var(--red)}
.nav button.active:after{content:"";position:absolute;bottom:12px;height:5px;background:var(--red);left:0;right:0;transform:rotate(-2deg);clip-path:polygon(0 15%,100% 0,96% 88%,9% 100%)}
.chip{font-size:14px;justify-self:end;padding:9px 16px;border-radius:40px;border:1.5px solid var(--ink);white-space:nowrap}
.chip:hover,.outline:hover,.nav2 button:hover{background:#f4e9ce}
.dot{display:inline-block;border-radius:100%;height:10px;width:10px;background:#ed9521;box-shadow:0 0 0 3px #ed952129}
.on{background:#199569;box-shadow:0 0 0 3px #19956922}
.btn{border-radius:12px;justify-content:center;padding:11px 21px;font-size:16px;font-weight:900;min-height:48px;transition:.16s;white-space:nowrap;border:2px solid var(--ink)}
.primary,.yellow,.dark{box-shadow:-3px 4px 0 var(--ink)}
.primary{background:var(--red);color:white}.yellow{background:var(--sun)}.dark{background:var(--ink);color:white}
.primary:hover,.yellow:hover,.dark:hover{transform:translate(2px,-2px);box-shadow:-5px 6px 0 var(--ink)}
.btn:active{transform:translate(-2px,2px);box-shadow:none}
.link{gap:6px;font-size:15px}.square{display:grid;place-items:center;width:40px;height:40px;border-radius:11px;flex:none}.square:hover{background:#1a192316}
.hero{display:grid;grid-template-columns:1fr 1.08fr;align-items:center;gap:2%;padding:clamp(36px,4.2vw,72px) 0 44px}
.tag{font-size:15px;display:flex;align-items:center;gap:9px;font-weight:900}
.tag:before{content:'';width:32px;height:3px;background:var(--red)}
.headline{font:900 clamp(67px,7.4vw,109px)/1.07 Lalezar,Cairo,Tahoma,Arial,sans-serif;letter-spacing:-2px;margin:22px 0}
.headline span{display:inline-block;position:relative;color:var(--red);z-index:0}
.headline span:after{content:'';position:absolute;bottom:5%;height:26%;right:-2%;left:-1%;background:var(--sun);z-index:-1;clip-path:polygon(0 17%,95% 0,100% 23%,97% 53%,100% 88%,8% 100%,1% 72%,5% 58%);transform:rotate(-2deg)}
.lead{max-width:510px;font-size:clamp(17px,1.44vw,21px);line-height:1.85;color:var(--ink);font-weight:600}
.actions{margin-top:28px;gap:20px}.actions .btn{min-height:55px;padding:11px 26px;font-size:18px}
.art{width:100%;max-height:535px;overflow:visible}
.how{padding:24px 0 36px;border-top:2px solid var(--ink)}
.how h2{font-size:26px;display:flex;gap:10px;align-items:center}
.steps{display:grid;grid-template-columns:repeat(3,1fr);gap:3%;margin-top:18px}
.step{display:flex;gap:16px;align-items:flex-start}
.step h3{font-size:19px;margin:1px 0 5px}.step p{font-size:15px}
.sticker{border:2px solid var(--ink);background:var(--sun);border-radius:15px;height:55px;width:55px;display:grid;place-items:center;transform:rotate(5deg);box-shadow:-2px 3px var(--ink);flex:none}
.step:nth-child(2) .sticker{transform:rotate(-6deg);color:white;background:var(--red)}
.step:nth-child(3) .sticker{background:#a8d8cf}
.foot{font-size:14px;border-top:1px dashed #bbb39f;margin-top:24px;padding-top:16px;display:flex;gap:8px;align-items:center;color:var(--dim)}
/* Investigation */
.page{padding:28px 0 36px}.page h1{font-size:30px;overflow-wrap:anywhere}
.tools{margin-top:20px;display:grid;grid-template-columns:minmax(0,1fr) minmax(290px,32%);gap:22px;align-items:start}
.panel,.modal,.history{background:var(--white);border:2px solid var(--ink);border-radius:20px;box-shadow:-4px 5px var(--ink);overflow:hidden}
.chat{display:flex;flex-direction:column;height:clamp(550px,calc(100dvh - 245px),920px)}
.messages{overflow:auto;flex:1;padding:20px;overscroll-behavior:contain}
/* Keep all panels scrollable while hiding native scrollbars completely. */
:host,#app,#app *{
 scrollbar-width:none!important;
 -ms-overflow-style:none!important;
}
:host::-webkit-scrollbar,
#app::-webkit-scrollbar,
#app *::-webkit-scrollbar{
 display:none!important;
 width:0!important;
 height:0!important;
}
.bubble{padding:12px 17px;border-radius:18px 3px 18px 18px;max-width:87%;width:fit-content;margin:0 0 17px;overflow-wrap:anywhere;background:var(--ink);color:#fffefa}
.msg{white-space:pre-wrap;unicode-bidi:plaintext}
.bubble.bot{background:var(--soft);color:var(--ink);margin-right:auto;border-radius:3px 18px 18px 18px}
.bubble summary,.result summary{cursor:pointer;font-weight:800}
.empty{display:grid;justify-items:center;align-content:center;text-align:center;gap:14px;min-height:100%;padding:24px}
.empty p{max-width:450px}.empty h2{font-size:24px}.empty .sticker{width:78px;height:78px;border-radius:22px;margin-bottom:6px}
.suggest{border-radius:50px;padding:7px 14px;border:1px solid #c7bdac;font-size:14px;background:var(--white)}
.suggest:hover{background:#fff1b9}
.composer{margin:0 14px 14px;border:1.5px solid var(--ink);border-radius:14px;padding:9px;background:var(--paper)}
textarea{resize:none;border:none;background:none;flex:1;max-height:140px;min-width:50px;padding:5px 8px;line-height:1.7}
textarea:focus-visible{outline:none}.composer:focus-within{box-shadow:0 0 0 2px #ffcb36}
.send{color:white;background:var(--red);border-radius:10px;width:44px;height:44px}
.send:hover{background:#bf241e}
.attachments{display:flex;gap:6px;flex-wrap:wrap}.attachments button{display:flex;align-items:center;gap:7px;background:var(--sun);font-size:13px;padding:5px 9px;border-radius:8px;overflow-wrap:anywhere;max-width:100%}
.hint{font-size:13px;text-align:center;margin:0 12px 8px}
.evidence-mode{display:flex;align-items:center;gap:6px;font-size:14px;font-weight:800;cursor:pointer}
.composer.evidence{background:#fff1bd;border-color:var(--ink)}
.evidence-mode:has(input:checked){background:var(--sun);border-radius:14px;padding:2px 9px}
.evidence-mode input{accent-color:var(--red);width:17px;height:17px}
.generated{display:block;font-size:12px;color:var(--mint);font-weight:900}
.side{display:grid;gap:16px}.info{padding:20px}.info h3{font-size:18px}
.stats{padding:16px 0;display:flex;justify-content:space-between;text-align:center}
.stats b{display:block;font-size:28px}.stats small{font-size:13px}.red{color:#ce2925}
.info .btn{width:100%;margin-top:14px}.info p{font-size:14px;margin-top:10px}
.progress{height:7px;background:#eae5da;border-radius:9px;overflow:hidden}.progress i{background:var(--mint);display:block;height:100%}
.result{border-right:4px solid var(--mint);margin-top:12px;padding:8px 12px;background:white;border-radius:8px;font-size:14px;overflow-wrap:anywhere}
.result.flag{border-color:var(--red);background:#fff3e9}
.result small{display:block;font-weight:700;margin-top:9px}.result p{color:var(--ink)}
.file{padding:9px 0;border-top:1px solid var(--line);font-size:14px;overflow-wrap:anywhere}
.board{background-color:#fcf3dc;background-image:radial-gradient(#c9bda4 1px,transparent 1px);background-size:14px 14px;padding:18px;cursor:pointer;width:100%;display:block;text-align:right}
.board svg.preview{width:100%;max-height:138px}
.paper{padding:16px;border:1px solid var(--line);border-radius:10px;background:white;white-space:pre-wrap;overflow:auto;max-height:44vh;overflow-wrap:anywhere}
.maparea{overflow:hidden;background:radial-gradient(#cac0a8 1px,transparent 1px) var(--paper);background-size:14px 14px;border:1.5px solid var(--line);border-radius:14px;margin:12px 0;padding:10px;position:relative}
.mindmap{display:block;width:100%;height:auto;max-height:54dvh;user-select:none}
.mindmap .node{cursor:pointer;transition:filter .15s}
.mindmap .node:hover{filter:drop-shadow(0 4px 8px rgba(25,28,45,.22))}
.map-legend{display:flex;align-items:center;gap:18px;flex-wrap:wrap;font-size:13px;color:var(--dim);margin:6px 4px 10px}
.map-legend span{display:inline-flex;align-items:center;gap:6px;font-weight:800}
.map-legend i{display:inline-block;width:24px;height:0}
.map-legend .l-red{border-top:4px solid var(--red);border-radius:4px}
.map-legend .l-dash{border-top:2.5px dashed var(--ink)}
/* Fullscreen radial mind map */
.shade.full{padding:0}
.modal.full{width:100vw;height:100dvh;max-height:100dvh;border-radius:0;border:0;box-shadow:none;padding:12px 18px;display:flex;flex-direction:column;overflow:hidden;background:var(--paper)}
.map-toggle{min-height:38px!important;padding:6px 12px!important;font-size:14px!important;border-radius:10px}
.modal.full .maparea{flex:1;min-height:0;margin:8px 0 0;padding:6px;display:grid;place-items:center}
.modal.full .mindmap{width:100%;height:100%;max-height:none}
.map-drawer{position:absolute;bottom:14px;left:14px;right:14px;max-width:680px;margin:auto;max-height:42dvh;overflow:auto;background:var(--white);border:2px solid var(--ink);border-radius:16px;box-shadow:-4px 5px var(--ink);padding:14px 16px;z-index:5}
.map-drawer .paper{max-height:18dvh;font-size:14px;padding:10px 12px;margin:8px 0}
@media(max-width:600px){
 .maparea{padding:6px}
 .map-drawer{left:8px;right:8px;bottom:8px;max-height:50dvh;padding:12px}
}
.legend{display:flex;align-items:center;gap:8px;font-size:14px}.legend:before{content:'';height:3px;width:23px;background:currentColor}
.casegrid{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(320px,100%),1fr));gap:22px;margin-top:24px}
.history{padding:21px;max-width:600px}.history h3{overflow-wrap:anywhere;margin:14px 0;font-size:21px}
.history .row:last-child{margin-top:18px}
.field{padding:10px 13px;border:1.5px solid var(--ink);border-radius:10px;background:white;width:100%;margin:5px 0;min-width:0}
.search{max-width:340px}.historyEmpty{min-height:50vh}
.shade{position:fixed;inset:0;background:#17172999;z-index:30;display:grid;place-items:center;padding:18px;backdrop-filter:blur(3px)}
.modal{padding:24px;width:min(470px,100%);max-height:90dvh;overflow:auto}.modal.wide{width:min(870px,100%)}
.modal h2{font-size:23px;overflow-wrap:anywhere}.modal label{display:block;font-size:15px;margin-top:14px}
.toast{pointer-events:none}.shade{overscroll-behavior:contain}.panel.chat{min-width:0}
.modal p{font-size:15px;margin:12px 0}.modal .actions{margin-top:20px}.modal .btn{min-height:46px;font-size:16px;padding:10px 18px}
.toast,.busy{position:fixed;z-index:60;bottom:22px;left:50%;transform:translateX(-50%);background:var(--ink);border-radius:14px;box-shadow:0 7px 22px #16162933;padding:14px 22px;color:white;max-width:92%;width:max-content;display:flex;align-items:center;gap:12px}
.toast.err{background:#ae231d}.busy:before{content:'';width:18px;height:18px;border-radius:50%;border:3px solid #fff5;border-top-color:var(--sun);animation:spin .75s linear infinite}
@keyframes spin{to{transform:rotate(360deg)}}
.pop{width:min(630px,92vw,76dvh);text-align:center;position:relative;animation:pop .5s cubic-bezier(.17,.84,.44,1.35) both}
.alert-art{display:block;width:100%;aspect-ratio:1;object-fit:contain;filter:drop-shadow(0 7px 16px #26060255)}
.pop .row{justify-content:center;margin:0 auto}
.pop .row .btn{margin:0}
.pop [data-do="sound"]{padding:10px 13px;background:var(--sun)}
@keyframes pop{0%{transform:scale(.12) rotate(-17deg);opacity:0}65%{transform:scale(1.05) rotate(5deg)}100%{transform:scale(1)}}
.burst{position:relative;display:grid;place-items:center;aspect-ratio:1.12;width:100%;max-height:72vh}
.burst>svg{position:absolute;inset:0;width:100%;height:100%;z-index:-1}
.burst img,.fish{width:48%;height:46%;object-fit:contain;margin-top:-12%}
.burst b{font:900 clamp(38px,6vw,68px)/1 Lalezar,Cairo,Tahoma,sans-serif;position:absolute;bottom:19%;transform:rotate(-7deg);text-shadow:2px 3px #fff}
.pop .btn{margin:0 auto;background:var(--white)}
@media(max-width:900px){
 .shell{width:93%}.steps{gap:16px}.step{flex-direction:column}.nav{gap:14px}.nav button{font-size:15px}
 .hero{grid-template-columns:1fr 1fr}.headline{font-size:64px}.actions{gap:12px}.actions .btn{font-size:16px;padding:10px 16px}
 .tools{gap:14px;grid-template-columns:minmax(0,1fr) 260px}.info{padding:14px}
}
@media(max-width:720px){
 header .shell{height:auto;grid-template-columns:1fr 1fr;padding-top:12px}.logo{font-size:32px}.logo svg{width:40px}
 .chip{font-size:13px}.nav{grid-row:2;grid-column:1/-1;justify-content:space-around;height:56px}.nav button.active:after{bottom:3px}
 .nav button{gap:5px;font-size:14px}.nav svg{width:18px}.hero,.steps,.tools{grid-template-columns:1fr}
 .hero{padding:30px 4px 14px;gap:10px}.art{max-height:315px}.headline{font-size:clamp(56px,14vw,78px);margin:16px 0}
 .actions{margin-top:18px;flex-wrap:wrap}.step{flex-direction:row}.page{padding-top:18px}.page h1{font-size:23px}
 .chat{height:clamp(450px,65dvh,700px)}.tools{gap:22px}.messages{padding:12px}.side{gap:20px}.modal{padding:16px}
 .btn{padding:9px 12px;font-size:14px;min-height:42px}.row{gap:8px}.hint{font-size:12px}.bubble{max-width:94%}
 .search{max-width:none}.empty{padding:10px}.field{font-size:16px}.toolbar{width:100%;justify-content:space-between}
}
@media(prefers-reduced-motion:reduce){*{animation:none!important;transition:none!important}}
"""


JS = r"""
export default function(component) {
 const {parentElement,data:d,setTriggerValue}=component;
 const app=parentElement.querySelector('#app');
 const ui=app._ui ||= {page:'home',draft:'',files:[],busy:false,modal:'',mapPage:0,search:''};
 const c=d.case, checked=c.checks, claims=c.claims, n=claims.length;
 const pending=n*(n-1)/2-checked.length;
 const flags=checked.filter(r=>r.label==='contradiction');
 const files=c.messages.filter(m=>m.file);
 const $=selector=>app.querySelector(selector);
 const esc=v=>String(v??'').replace(/[&<>"']/g,z=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[z]));
 const paths={
 home:'M3 10 12 3l9 7v10a1 1 0 0 1-1 1h-5v-8H9v8H4a1 1 0 0 1-1-1Z',
 chat:'M4 4h16q2 0 2 2v10q0 2-2 2h-9l-7 4v-4q-2 0-2-2V6q0-2 2-2ZM7 10h.1m4.9 0h.1m4.9 0h.1',
 history:'M3 11a9 9 0 1 1 2 7M3 5v6h6m3-4v6l4 2',
 arrow:'M21 12H3m8-8-8 8 8 8',
 search:'M17 10a7 7 0 1 1-14 0 7 7 0 0 1 14 0ZM15 15l6 6',
 map:'M8 4a3 3 0 1 1-6 0 3 3 0 1 1 6 0Zm0 16a3 3 0 1 1-6 0 3 3 0 1 1 6 0Zm14-8a4 4 0 1 1-8 0 4 4 0 1 1 8 0ZM8 5l7 5m-7 9 7-5',
 folder:'M2 7V5h7l3 3h10v12H2ZM2 11h20',
 plug:'M8 2v5m8-5v5M5 7h14v3a7 7 0 0 1-14 0Zm7 10v5',
 plus:'M12 4v16M4 12h16', close:'M5 5l14 14M19 5 5 19',
 save:'M4 3h13l4 4v14H3V3ZM7 3v6h9V3M7 21v-8h10v8',
 paper:'M6 2h8l5 5v15H5V2ZM14 2v6h5M9 12h6m-6 5h5',
 clip:'M21 11 12 20A6 6 0 0 1 3.5 11.5L13 2a4 4 0 0 1 5.6 5.6L9 17a2 2 0 0 1-2.8-2.8L15 5.5',
 send:'M2 12 22 3l-4 9 4 9ZM3 12h15', play:'M22 12a10 10 0 1 1-20 0 10 10 0 1 1 20 0ZM10 8l6 4-6 4Z',
 sound:'M2 9h5l5-5v16l-5-5H2ZM16 8q4 4 0 8m3-12q8 8 0 16',
 info:'M22 12a10 10 0 1 1-20 0 10 10 0 1 1 20 0ZM12 11v6m0-10v.1',
 download:'M12 3v12m-5-5 5 5 5-5M3 16v5h18v-5',
 check:'M4 12l5 5L20 6', spark:'M12 1q0 11 11 11-11 0-11 11 0-11-11-11Q12 12 12 1Z',
 expand:'M15 3h6v6M9 21H3v-6M21 3l-7 7M3 21l7-7',
 compress:'M4 14h6v6M20 10h-6V4M14 10l7-7M10 14l-7 7',
 trash:'M3 6h18M8 6V4h8v2m-9 0 1 14h8l1-14'
 };
 const icon=(name,size=21)=>`<svg width="${size}" height="${size}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="${paths[name]}"/></svg>`;
 const mark=`<svg viewBox="0 0 60 58" width="52" height="52" aria-hidden="true"><g stroke="#191c2d" stroke-width="4"><path d="M21 36 6 51" stroke-width="11" stroke-linecap="round"/><circle cx="33" cy="23" r="20" fill="#ffcb36"/><path d="M17 23q16-21 32 0-16 21-32 0Z" fill="#fffefa" stroke-width="3"/><circle cx="33" cy="23" r="6" fill="#191c2d"/><circle cx="35" cy="21" r="2" stroke="none" fill="#fff"/><path d="m49 41 5 6m0-12 5 2" stroke="#e4332c" stroke-width="3"/></g></svg>`;
 const art=`<svg class="art" viewBox="0 0 620 510" role="img" aria-label="ملف قضية بيجري برجلين وعدسة بتكشف بصمة على الورق">
 <defs>
  <pattern id="dots" width="7" height="7" patternUnits="userSpaceOnUse"><circle cx="2" cy="2" r="1.3" fill="#191c2d"/></pattern>
  <pattern id="hatch" width="5" height="5" patternUnits="userSpaceOnUse" patternTransform="rotate(35)"><path d="M0 0V5" stroke="#191c2d" stroke-width="1.5"/></pattern>
  <clipPath id="glass"><circle cx="202" cy="212" r="79"/></clipPath>
 </defs>
 <ellipse cx="318" cy="469" rx="211" ry="12" fill="url(#dots)"/>
 <path d="M110 326 61 350l40-78-78-15 86-37-61-55 103 2-37-77 99 42 8-110 68 77 70-88 6 97 94-57-10 79 96-21-57 81 113 19-99 48 78 53-88-3 38 81-99-31-80 54-183-24Z" fill="#ffcb36"/>
 <path d="M110 326 61 350l40-78-78-15 86-37-61-55 103 2-37-77 99 42 8-110 68 77 70-88 6 97 94-57-10 79 96-21-57 81 113 19-99 48 78 53-88-3 38 81-99-31-80 54-183-24Z" transform="translate(-7 6)" fill="none" stroke="#191c2d" stroke-width="2"/>
 <g stroke="#191c2d" stroke-linecap="round" stroke-linejoin="round" stroke-width="4">
 <path d="M516 175q91-5 64-67t-44 6q0 38 65 13M148 88Q55 2 34 97q-6 46 43 36" fill="none" stroke-width="3" stroke-dasharray="7 10"/>
 <path d="M45 75 65 36l15 7-24 38Zm-2 10 10 4-4 10-11-5Z" fill="#e4332c" stroke-width="3"/>
 <g transform="rotate(-10 298 316)">
 <!-- two running legs and red canvas sneakers -->
 <path d="M269 309q6 34-21 72l-78-12M359 315l-8 80 76 37" fill="none" stroke-width="29"/>
 <path d="M185 358l-35-9-9 31 38 6Zm213 43 33 16-16 29-31-16Z" fill="#fffefa"/>
 <path d="m166 356-6 24m14-22-5 24m237 8-12 22m20-18-12 22" stroke="#e4332c" stroke-width="4"/>
 <g transform="translate(149 366) rotate(-76)">
 <path d="M-16 9q-9-30 3-50l38 1 8 19q16 15 45 21 15 5 12 26H-16Z" fill="#e4332c"/>
 <path d="M-17 13H89v13H-17ZM62 12Q61-5 74-2q18 3 15 15Z" fill="#fffefa"/>
 <path d="m35-18-10 8m21-1L36-3m21-3L47 2" stroke="#fffefa"/><circle cx="5" cy="-13" r="7" fill="white"/></g>
 <g transform="translate(422 431) rotate(15)">
 <path d="m-12 15-7-36 10-20 28 13 6 13Q40-6 80-7q25-1 25 29H-9Z" fill="#e4332c"/>
 <path d="M-12 10h117v13H-10ZM76 10Q69-8 85-7q17 0 20 17Z" fill="#fffefa"/>
 <path d="m31-16-9 10m24-7L36-3m23-9L50-2" stroke="white"/><circle cx="4" cy="-10" r="7" fill="#fffefa"/></g>
 <!-- case folder -->
 <path d="M174 120q0-12 14-12h93l30 31h173q12 0 12 12v177q0 13-15 13H182Z" fill="#191c2d"/>
 <path d="M165 113q0-12 14-12h93l30 31h173q12 0 12 12v177q0 13-15 13H173Z" fill="#e4332c"/>
 <g transform="rotate(16 345 225)">
 <path d="M231 74h181l44 42v168H231Z" fill="#fffefa"/>
 <path d="M412 74v43h44" fill="#c6dfd6"/>
 <path d="M258 112h75m-75 18h136m-136 20h158m-158 20h148m-148 20h121" stroke-width="6"/>
 <path d="M365 89V52q0-15 12-15t12 15v47q0 16-11 16t-11-12" fill="none" stroke-width="5"/>
 </g>
 <path d="M145 189h349l-31 139q-2 13-20 13H173Z" fill="#ffc331"/>
 <path d="M151 200h339l-28 127q-2 12-20 12H176Z" fill="url(#dots)" opacity=".18" stroke="none"/>
 <path d="M459 204 429 334h19q11 0 12-10l26-120Z" fill="url(#hatch)" stroke="none"/>
 <g transform="translate(365 262) rotate(8)">
 <rect x="-68" y="-29" width="136" height="58" rx="5" fill="#fff4d8" stroke="#c32529"/>
 <rect x="-62" y="-23" width="124" height="46" rx="2" fill="none" stroke="#c32529" stroke-width="2"/>
 <text x="0" y="11" text-anchor="middle" font-size="27" font-weight="900" fill="#c32529" stroke="none">سرّي جدًا</text></g></g>
 <!-- magnifier with inked fingerprint -->
 <path d="m139 275-36 43" stroke-width="30"/><path d="m141 276-38 43" stroke="#fffefa" stroke-width="17"/>
 <path d="M107 300 23 397q-10 17 15 33 14 10 24-1l80-99Z" fill="#191c2d"/>
 <path d="m106 316-72 84" stroke="white" stroke-width="5"/><path d="m92 315 37 31" stroke="#e4332c" stroke-width="11"/>
 <circle cx="207" cy="217" r="98" fill="#191c2d"/><circle cx="202" cy="212" r="98" fill="#92d4c9"/>
 <circle cx="202" cy="212" r="81" fill="#fffefa"/><path d="M125 174q32-61 102-44" stroke="white" stroke-width="6" fill="none"/>
 <g clip-path="url(#glass)" transform="rotate(22 202 212)" stroke-width="5.6" fill="none">
 <path d="M142 199q5-59 64-59 64 5 60 79M141 212q0 20-9 29m20-52q15-42 60-37 47 6 43 63 0 29-6 44M152 204q0 39-17 54M153 259q10-15 11-51 2-45 40-45 43 0 39 54m0 13q-2 31-18 51M161 267q16-28 15-60-1-33 27-33 30 1 28 41-1 34-18 58M170 277q21-33 18-69-1-23 15-23 19 2 16 31-4 50-27 71M199 206q2-16 8-2 4 52-25 85M198 222q0 17-9 38" />
 </g>
 <path d="m512 77 15-37m-1 48 32-18m-25 30 20-1M72 310l-38 9m49 6-53 21m469 35 45 18m-40-39 60 11" fill="none" stroke-width="6"/>
 <path d="M132 79q-1 27-26 27 26 1 26 28 2-28 27-28-25-1-27-27Zm403 177q-1 22-22 22 20 2 22 24 2-22 22-24-20-1-22-22Z" fill="#fffefa" stroke-width="3"/>
 </g></svg>`;
 function header(){
   return `<header><div class="shell">
    <button class="logo" data-do="home" aria-label="اقفش الرئيسية">${mark}<span>اقفش!</span></button>
    <nav class="nav">${[['home','الرئيسية'],['chat','التحقيق'],['history','السجل']].map(([id,title])=>`<button class="${ui.page===id?'active':''}" data-do="${id}">${icon(id)}${title}</button>`).join('')}</nav>
    <button class="chip" data-do="connect"><i class="dot ${d.connected?'on':''}"></i>${d.connected?'متصل · '+esc(d.modelName):'وصّل كولاب'}${icon('plug',18)}</button>
   </div></header>`;
 }
 function home(){
   return `<section class="hero">
    <div><div class="tag">تحقيقات بالذكاء الاصطناعي</div>
    <h1 class="headline">الكدب بقي <br><span>ليه رجلين</span></h1>
    <p class="lead">عندك روايتين لنفس الحكاية؟ «اقفش» بيقارن الكلام اللي بتكتبه والملفات اللي بترفعها، ويورّيك فين الكلام مش راكب على بعضه.</p>
    <div class="row actions"><button class="btn primary" data-do="chat">${c.messages.length?'كمّل التحقيق':'ابدأ تحقيق'}${icon('arrow',25)}</button>
    <button class="btn outline" data-do="example">${icon('play')}جرّب مثال</button></div></div>
    ${art}</section>
    <section class="how"><h2>اقفش بيشتغل إزاي؟</h2><div class="steps">
    ${[['chat','احكي اللي حصل','اختار «ببعت دليل» واكتب أقوال الشهود أو ارفع ملفات القضية.'],['search','قارن الروايات','الموديل بيفحص كل قولين مع بعض. لو لقى تناقض محتمل، هينبّهك.'],['map','اربط الخيوط','شوف الأقوال على خريطة القضية واحفظ التحقيق عشان ترجع له.']].map(([i,t,b])=>`<article class="step"><div class="sticker">${icon(i,31)}</div><div><h3>${t}</h3><p>${b}</p></div></article>`).join('')}
    </div><div class="foot">${icon('info',18)}التناقض مش دليل إن حد بيكدب. راجع تفاصيل الواقعة قبل ما تحكم.</div></section>`;
 }


 function claim(i){
   return `<small>قول ${i+1} · ${esc(claims[i].source)}</small><p dir="auto">${esc(claims[i].text)}</p>`;
 }
 function result(r){
   const conflict=r.label==='contradiction';
   return `<details class="result ${conflict?'flag':''}" ${conflict?'open':''}><summary>${conflict?'تناقض محتمل':r.label==='neutral'?'مفيش تعارض واضح':'القول الأول بيدعم التاني'} · ${r.a+1} و${r.b+1}</summary>${claim(r.a)}${claim(r.b)}</details>`;
 }
 function message(m){
   const body=`<div class="msg">${esc(m.text)}</div>`;
   return `<div class="bubble ${m.role}">${m.evidence?'<small style="color:var(--sun)">دليل</small>':''}${m.generated?`<span class="generated">رد من ${esc(m.model||'Qwen')}</span>`:''}${m.file?`<details><summary>${esc(m.file)}</summary>${body}</details>`:body}
      ${m.outdated?'<small>رد قديم قبل تعديل الأدلة</small>':''}
      ${m.end?checked.slice(m.first,m.end).map(result).join(''):''}</div>`;
 }
 function desk(){
   const formats=d.pdf?'TXT، DOCX، PDF':'TXT، DOCX';
   return `<section class="page"><div class="row between wrap">
    <div class="grow"><h1>${esc(c.title||'تحقيق جديد')}</h1>
    <small>${d.dirty?'فيه تغييرات لسه متحفظتش':c.saved?'القضية محفوظة':'كل اللي بتبعته هنا بيخص القضية دي بس.'}</small></div>
    <div class="row toolbar">
    <button class="btn outline" data-do="new">${icon('plus')}قضية جديدة</button>
    <button class="btn yellow" data-do="save" ${!c.messages.length?'disabled':''}>${icon('save')}احفظ الشات</button></div></div>
    <div class="tools"><div class="panel chat">
    <div class="messages" role="log" tabindex="0" aria-label="رسائل المحادثة">${c.messages.length?c.messages.map(message).join(''):`
     <div class="empty"><div class="sticker">${icon('chat',44)}</div>
     <h2>احكيلي، إيه اللي حصل؟</h2><p>اتكلم معايا عادي. لو عندك أقوال أو ملفات، اختار «ببعت دليل» قبل الإرسال.</p>
     <div class="row wrap"><button class="suggest" data-do="sample">حط مثال للأدلة</button><button class="suggest" data-do="upload">ارفع ملف</button></div>
     </div>`}</div>
    <div class="row wrap" style="margin:0 14px 8px">
    <label class="evidence-mode"><input id="evidence" type="checkbox" ${ui.evidence?'checked':''}>ببعت دليل</label>
    ${n?`<button class="suggest" data-do="summary">ملخص القضية</button><button class="suggest" data-do="map">خريطة القضية</button>`:''}</div>
    <p class="hint" id="mode-hint" aria-live="polite"></p>
    <div class="composer"><div class="attachments"></div><div class="row">
     <input type="file" id="upload" multiple hidden accept=".txt,.docx${d.pdf?',.pdf':''}">
     <button class="square" data-do="upload" title="ارفع ملف" aria-label="ارفع ملف">${icon('clip',24)}</button>
     <textarea rows="1" placeholder="اكتب أقوال أو اسأل عن القضية…" aria-label="رسالة" maxlength="12000">${esc(ui.draft)}</textarea>
     <button class="square send" data-do="send" aria-label="ابعت" title="ابعت">${icon('send',24)}</button>
    </div></div>
    </div><aside class="side">
    <div class="panel"><button class="board" data-do="map"><div class="row between"><h3>خريطة القضية</h3>${icon('map')}</div>${graph(true)}
     <div class="row between"><span>${n?'افتح الخريطة':'الخريطة هتظهر مع أول قول'}</span>${icon('arrow',18)}</div></button>
     <div class="info"><div class="stats"><div><b>${n}</b><small>أقوال</small></div>
     <div><b>${checked.length}</b><small>مقارنات</small></div><div><b class="red">${flags.length}</b><small>تناقضات محتملة</small></div></div>
     <div class="progress"><i style="width:${100*checked.length/Math.max(1,pending+checked.length)}%"></i></div>
     ${pending?`<p>فاضل ${pending} مقارنة. ${pending>d.batch?`بنفحص ${d.batch} في المرة.`:''}</p>
     <button class="btn primary" data-do="${d.connected?'check':'connect'}">${d.connected?'كمّل الفحص':'وصّل كولاب للفحص'}${icon('arrow')}</button>`:`<p>${n<2?'محتاجين قولين على الأقل عشان نبدأ الفحص.':'خلّصنا كل المقارنات. راجع النتايج في الشات.'}</p>`}
    </div></div>
    <div class="panel info"><h3 class="row">${icon('folder')}ملفات القضية</h3>
    <p>${formats} · لحد ٨ ميجا للملف</p>
    ${files.map((m,i)=>`<button class="row file" data-do="file" data-i="${i}">${icon('paper',17)}${esc(m.file)}</button>`).join('')}
    <button class="btn outline" data-do="upload">${icon('clip',18)}ضيف ملف</button></div>
    </aside></div></section>`;
 }
 function graph(mini){
   const page=mini?0:ui.mapPage;
   const ids=claims.map((_,i)=>i).slice(page*6,page*6+6);
   const pos=[[505,60],[115,60],[505,268],[115,268],[310,42],[310,286]];
   if(ids.length<=2){pos[0]=[485,232];pos[1]=[135,232]}
   const node=(x,y,w,label,sub,fill,id)=>`<g transform="translate(${x},${y})" ${id!=null&&!mini?`class="node" role="button" tabindex="0" data-do="focus" data-i="${id}"`:''}>
    <rect x="${-w/2-3}" y="-30" width="${w}" height="66" fill="#191c2d" rx="11"/>
    <rect x="${-w/2}" y="-34" width="${w}" height="66" fill="${fill}" stroke="#191c2d" stroke-width="2.5" rx="11"/>
    <text text-anchor="middle" y="-6" font-weight="900" font-size="18" fill="#191c2d">${esc(label)}</text>
    <text text-anchor="middle" y="17" font-size="14" fill="#191c2d">${esc(sub)}</text></g>`;
   const line=([x,y],[u,v],red)=>{
     const cy=y===v?(y>165?350:-25):(y+v)/2-65;
     return `<path d="M${x} ${y} ${red?`Q${(x+u)/2} ${cy}`:'L'} ${u} ${v}" stroke="${red?'#e4332c':'#191c2d'}" stroke-width="${red?5:2.5}" fill="none" ${red?'':'stroke-dasharray="6 5"'}/>`;
   };
   const center=ids.length>0&&ids.length<=2?[310,74]:[310,164];
   return `<svg class="preview" viewBox="0 0 620 330" aria-label="أقوال القضية وروابطها">
    ${ids.map((i,j)=>line(center,pos[j],false)).join('')}
    ${flags.filter(f=>ids.includes(f.a)&&ids.includes(f.b)).map(f=>line(pos[ids.indexOf(f.a)],pos[ids.indexOf(f.b)],true)).join('')}
    ${node(...center,172,'القضية',`عدد الأقوال ${n}`,'#ffcb36')}
    ${ids.map((i,j)=>node(...pos[j],175,`قول ${i+1}`,'افتح الخريطة',flags.some(f=>f.a===i||f.b===i)?'#ffbdb2':'#fffefa',i)).join('')}
   </svg>`;
 }
 function mindMap(){
   const W=1100, H=680, cx=W/2, cy=H/2;
   const compact=n>12;
   const nw=n<=5?200:n<=8?176:n<=12?152:128;
   const nh=n<=5?70:n<=8?62:n<=12?54:46;
   const tf=n<=5?18:n<=8?16:n<=12?14:13;
   const sf=n<=5?13:n<=8?12:n<=12?11:10;
   const maxChars=n<=5?22:n<=8?19:n<=12?16:13;
   const pos=claims.map((_,k)=>{
     if(n===1)return [cx,cy+170];
     if(n===2)return [k===0?cx+260:cx-260,cy+70];
     if(!compact){
       const a=-Math.PI/2+(2*Math.PI*k)/n;
       return [cx+Math.cos(a)*(W/2-nw/2-34), cy+Math.sin(a)*(H/2-nh/2-28)];
     }
     const inner=Math.ceil(n*0.4);
     if(k<inner){
       const a=-Math.PI/2+(2*Math.PI*k)/inner;
       return [cx+Math.cos(a)*245, cy+Math.sin(a)*150];
     }
     const outer=n-inner, j=k-inner;
     const a=-Math.PI/2+(2*Math.PI*(j+0.5))/outer;
     return [cx+Math.cos(a)*(W/2-nw/2-22), cy+Math.sin(a)*(H/2-nh/2-18)];
   });
   const shortLabel=t=>{
     let s=t.split('\n')[0].trim().replace(/^(?:STATEMENT|EVIDENCE|WITNESS)\s+[A-Z0-9]+\s*[–—:-]\s*/i,'');
     return s.length>maxChars?s.slice(0,maxChars-1)+'…':s;
   };
   const spokes=pos.map(([x,y])=>`<line x1="${cx}" y1="${cy}" x2="${x.toFixed(1)}" y2="${y.toFixed(1)}" stroke="#191c2d" stroke-width="2" stroke-dasharray="6 5" opacity=".55"/>`).join('');
   const redArcs=flags.map(f=>{
     const p1=pos[f.a], p2=pos[f.b]; if(!p1||!p2)return '';
     const [x1,y1]=p1, [x2,y2]=p2;
     const mx=(x1+x2)/2, my=(y1+y2)/2;
     const dx=x2-x1, dy=y2-y1, len=Math.hypot(dx,dy)||1;
     const bend=Math.min(75,len*0.2);
     const qx=mx+(cx-mx)*0.22-(dy/len)*bend*0.35;
     const qy=my+(cy-my)*0.22+(dx/len)*bend*0.35;
     const active=ui.focus===f.a||ui.focus===f.b;
     return `<path d="M${x1.toFixed(1)} ${y1.toFixed(1)} Q${qx.toFixed(1)} ${qy.toFixed(1)} ${x2.toFixed(1)} ${y2.toFixed(1)}" stroke="#e4332c" stroke-width="${active?6:4}" fill="none" stroke-linecap="round" opacity="${active?1:.85}"/>`;
   }).join('');
   const box=(x,y,w,h,title,sub,fill,id,selected)=>`<g transform="translate(${x.toFixed(1)},${y.toFixed(1)})" ${id!=null?`class="node" role="button" tabindex="0" data-do="focus" data-i="${id}"`:''}>
     ${selected?`<rect x="${-w/2-6}" y="${-h/2-6}" width="${w+12}" height="${h+12}" fill="none" stroke="#ffcb36" stroke-width="5" rx="15"/>`:''}
     <rect x="${-w/2-3}" y="${-h/2+4}" width="${w}" height="${h}" fill="#191c2d" rx="12"/>
     <rect x="${-w/2}" y="${-h/2}" width="${w}" height="${h}" fill="${fill}" stroke="#191c2d" stroke-width="2.5" rx="12"/>
     <text text-anchor="middle" y="${sub?-4:6}" font-weight="900" font-size="${tf}" fill="#191c2d">${esc(title)}</text>
     ${sub?`<text text-anchor="middle" y="${Math.round(h*0.26)}" font-size="${sf}" font-weight="700" fill="#191c2d">${esc(sub)}</text>`:''}</g>`;
   const cw=n>12?156:182, ch=n>12?56:66;
   const nodes=claims.map((s,k)=>{
     const bad=flags.some(f=>f.a===k||f.b===k);
     return box(pos[k][0],pos[k][1],nw,nh,`قول ${k+1}`,shortLabel(s.text),bad?'#ffbdb2':'#fffefa',k,ui.focus===k);
   }).join('');
   const center=box(cx,cy,cw,ch,'القضية',`${n} أقوال · ${flags.length} تناقضات`,'#ffcb36',null,false);
   return `<svg class="mindmap" viewBox="0 0 ${W} ${H}" preserveAspectRatio="xMidYMid meet" aria-label="خريطة القضية والتناقضات">${spokes}${redArcs}${center}${nodes}</svg>`;
 }
 function mapView(){
   const i=ui.focus, current=claims[i];
   const links=checked.filter(r=>r.a===i||r.b===i).sort((a,b)=>Number(b.label==='contradiction')-Number(a.label==='contradiction'));
   const legend=`<div class="map-legend"><span><i class="l-red"></i>تعارض محتمل (${flags.length})</span><span><i class="l-dash"></i>أقوال القضية (${n})</span><span>دوس على أي قول لعرض تفاصيله</span></div>`;
   if(!n)return `<p>لسه مفيش أقوال. اختار «ببعت دليل» لإضافة أول قول.</p>`;
   const detail=current?`<div class="row between wrap" id="selection"><strong>قول ${i+1} · ${esc(current.source)}</strong>
     <div class="row"><button class="link red" data-do="exclude">شيل من الأدلة</button>
     ${ui.mapFull?'<button class="square" data-do="mapdrawer-close" aria-label="اخفي التفاصيل">'+icon('close',17)+'</button>':''}</div></div>
     <div class="paper" dir="auto">${esc(current.text)}</div>
     ${links.map(result).join('')||'<p>لسه مفيش مقارنات للقول ده.</p>'}`:'';
   if(ui.mapFull){
     return `${legend}<div class="maparea">${mindMap()}${ui.mapDrawer&&current?`<div class="map-drawer">${detail}</div>`:''}</div>`;
   }
   return `${legend}<div class="maparea">${mindMap()}</div>${detail}`;
 }
 function archiveRows(){
    return d.history.filter(row=>row.title.toLowerCase().includes(ui.search.trim().toLowerCase())).map(row=>`
     <article class="history"><div class="row between">${icon('folder',30)}<small>${new Date(row.saved).toLocaleString('ar-EG',{dateStyle:'medium',timeStyle:'short'})}</small></div>
     <h3>${esc(row.title)}</h3><p>${row.count} أقوال · ${row.flags} تناقضات محتملة</p>
     <div class="row between"><button class="btn yellow" data-do="open" data-uid="${row.id}">افتح الشات ${icon('arrow')}</button>
     <button class="link red" data-do="ask-delete" data-uid="${row.id}" data-title="${esc(row.title)}" aria-label="امسح القضية">${icon('trash',18)}امسح</button>
     </div></article>`).join('')||'<p>ملقيتش قضية بالاسم ده.</p>';
 }
 function archive(){
   return `<section class="page"><div class="row between wrap"><div><h1>سجل التحقيقات</h1>
    <p>كل شات بتحفظه بيتخزّن في ملف JSON على جهاز تشغيل التطبيق.</p></div>
    ${d.history.length?`<input type="search" class="field search" placeholder="دوّر باسم القضية…" aria-label="دوّر باسم القضية" value="${esc(ui.search)}">`:''}</div>
    ${d.broken?`<p class="red">فيه ${d.broken} ملف مقدرناش نفتحه.</p>`:''}
    ${d.history.length?`<div class="casegrid">${archiveRows()}</div>`:`<div class="empty historyEmpty">
     <div class="sticker">${icon('folder',43)}</div><h2>لسه مفيش قضايا محفوظة</h2>
     <p>افتح التحقيق ودوس «احفظ الشات» عشان تلاقيه هنا.</p><button class="btn primary" data-do="chat">روح للتحقيق ${icon('arrow')}</button></div>`}</section>`;
 }
 const example='الشاهد قال إنه كان في البيت طول الليل.\nالشاهد قال إنه خرج من البيت الساعة عشرة بالليل.';
 function popup(demo){
   const picture=d.picture?`<img alt="اقفش" src="${d.picture}">`:`<div class="fish"><svg viewBox="0 0 240 180" width="100%" height="100%" aria-hidden="true">
   <g transform="rotate(-10 120 90)" stroke="#191c2d" stroke-width="5" stroke-linejoin="round">
   <path d="M78 93Q36 36 6 42q33 45 2 91 28 2 70-40ZM89 52q13-51 63-32l-3 38M88 123l43 42 18-38" fill="#e4332c"/>
   <path d="M51 90Q136-6 222 73l-19 16 21 16Q155 181 51 90Z" fill="#85d7cf"/>
   <path d="M158 48q-30 35-4 88M112 89q-22-15-35 8l25 19Z" fill="#ef4533"/>
   <circle cx="178" cy="72" r="22" fill="white"/><circle cx="185" cy="67" r="8" fill="#191c2d"/>
   <path d="m168 30 28 10m9-24 6-15m4 25 16-9" stroke-width="7"/></g></svg></div>`;
   const artwork=d.alertArt?`<img class="alert-art" alt="اقفش!" src="${d.alertArt}">`:`<div class="burst">
    <svg viewBox="0 0 420 380" preserveAspectRatio="none"><defs><path id="bang" d="M42 78Q127 119 77 18Q173 93 145 11Q226 90 263 14Q268 82 323 27Q301 95 390 72Q335 134 407 147Q343 183 407 232Q318 215 372 306Q277 264 294 369Q226 282 182 372Q167 291 104 348Q126 253 21 303Q93 212 7 223Q88 173 21 127Q100 157 42 78Z"/></defs>
    <use href="#bang" fill="#f52926" transform="rotate(9 210 190)"/><use href="#bang" fill="#ffcb36" stroke="#ed3329" stroke-width="3"/></svg>
    ${picture}<b>اقفش!</b></div>`;
   return `<div class="pop" role="alertdialog" aria-modal="true" aria-label="اقفش! تناقض محتمل">${artwork}
    <div class="row"><button class="btn" data-do="close">${demo?'ارجع للمثال':'راجع التناقض المحتمل'} ${icon('arrow')}</button>
    ${d.audio?`<button class="btn" data-do="sound" title="شغّل الصوت تاني" aria-label="شغّل الصوت تاني">${icon('sound')}</button>`:''}</div></div>`;
 }


 function modal(){
   let title='',content='',wide=false;
   switch(ui.modal){
    case 'alert':case 'demo':return `<div class="shade">${popup(ui.modal==='demo')}</div>`;
    case 'connect':
     title='توصيل كولاب';
     content=`<p>افتح <bdi>Nile_Chat_API.ipynb</bdi> أو <bdi>E2FESH_API.ipynb</bdi> في كولاب على GPU، وشغّل الخمس خلايا بالترتيب وسيب الجلسة مفتوحة.</p>
     <form id="connection"><label>رابط آخر خلية<input class="field" id="url" type="url" required dir="ltr" placeholder="https://….ngrok-free.app" value="${esc(ui.tryUrl??d.url)}"></label>
     <label>مفتاح اقفش <bdi>E2FESH_API_KEY</bdi><input class="field" id="key" dir="ltr" type="password" autocomplete="off" placeholder="${d.hasKey?'سيبه فاضي لو المفتاح متغيّرش':'اكتب المفتاح اللي اخترته في كولاب'}"></label>
     <p>الفحص والرد بيبعتوا أقوال من القضية وسياق الشات لموديلك على كولاب. المفتاح مش بيتحفظ في ملفات الشات.</p>
     <div class="row actions"><button class="btn primary" type="submit">${icon('plug')}وصّل وجرّب</button>
     ${d.connected?'<button class="link red" type="button" data-do="disconnect">افصل كولاب</button>':''}</div></form>`;break;
    case 'save':
     title='احفظ الشات';
     content=`<form id="saving"><label>عنوان المحادثة<input id="title" class="field" required maxlength="80" value="${esc(ui.titleDraft||c.title)}"></label>
      ${d.chatEnabled?`<button type="button" class="link" data-do="title">اقترح عنوان مع ${esc(d.modelName)}</button>`:''}
      <p>الرسائل ونصوص الملفات والنتايج هتتحفظ في فولدر chats. ${c.saved?'هنحدّث نفس الملف.':''}</p>
      <div class="row actions"><button class="btn yellow" type="submit">${icon('save')}احفظ</button>
      <button type="button" class="link" data-do="download">${icon('download')}نزّل نسخة JSON</button></div></form>`;break;
    case 'exclude':
     title='تشيل القول من الأدلة؟';
     content=`<div class="paper">${claim(ui.focus)}</div><p>هنشيل المقارنات اللي تخصّه ونسيب الرسالة الأصلية في الشات. احفظ الشات عشان تثبّت التغيير.</p>
     <button class="btn primary" data-do="confirm-exclude">شيل من الأدلة</button>`;break;
    case 'delete':
     title='تمسح القضية من السجل؟';
     content=`<p>هنمسح «${esc(ui.delTitle||'القضية')}» نهائيًا من فولدر chats. مش هتقدر ترجّعها بعد المسح.</p>
     <div class="row actions"><button class="btn primary" data-do="confirm-delete">${icon('trash',18)}امسح نهائيًا</button>
     <button class="link" data-do="close">إلغاء</button></div>`;break;
    case 'leave':
     title='تحب تحفظ الشات الأول؟';
     content=`<p>لو فتحت قضية تانية من غير حفظ، هتخسر التغييرات وآخر مسوّدة.</p>
     <div class="row actions">${d.dirty?'<button class="btn yellow" data-do="savefirst">احفظ الأول</button>':''}
     <button class="link red" data-do="discard">كمّل من غير حفظ</button></div>`;break;
    case 'file':title=esc(files[ui.file].file);content=`<div class="paper" tabindex="0">${esc(files[ui.file].text)}</div>`;break;
    case 'map':title='خريطة القضية';content=mapView();wide=true;break;
    case 'example':
     title='جرّب اقفش من غير كولاب';
     content=`<p>ده مثال توضيحي جاهز. مش هيتضاف لشاتك.</p>
      <div class="paper">${esc(example)}</div><p>الرواية الأولى بتقول إنه مخرجش، والتانية بتقول إنه خرج الساعة عشرة. لو دي نفس الليلة، فيه تناقض محتمل.</p>
      <button class="btn primary" data-do="demo">شوف تنبيه اقفش ${icon('play')}</button>`;break;
    default:return '';
   }
   const full=ui.modal==='map'&&ui.mapFull;
   const extraBtn=ui.modal==='map'?`<button class="btn outline map-toggle" data-do="mapfull" aria-label="${full?'تصغير الخريطة':'ملء الشاشة'}">${icon(full?'compress':'expand',16)}<span>${full?'تصغير':'ملء الشاشة'}</span></button>`:'';
   return `<div class="shade ${full?'full':''}"><section role="dialog" tabindex="0" aria-modal="true" aria-label="${title}" class="modal ${wide?'wide':''} ${full?'full':''}"><div class="row between"><h2>${title}</h2>
     <div class="row">${extraBtn}<button class="square" data-do="close" aria-label="اقفل">${icon('close')}</button></div></div>${content}</section></div>`;
 }
 function notify(msg,error=false){
   $('.toast')?.remove();
   const box=document.createElement('div');box.className='toast'+(error?' err':'');
   box.setAttribute('role','alert');box.textContent=msg;app.appendChild(box);
   setTimeout(()=>box.remove(),error?8500:4100);
 }
 // Start decoding the recording before the first alert.
 if(d.audio && ui.player?.src!==d.audio){
   ui.player?.pause();
   ui.player=new Audio(d.audio);
   ui.player.preload='auto';
 }
 function play(){
   if(!d.audio)return;
   ui.player.currentTime=0;
   ui.player.play().catch(error=>{
     if(error.name==='NotAllowedError')notify('دوس على علامة الصوت عشان تسمع اقفش.');
     else if(error.name!=='AbortError')notify('المتصفح مقدرش يشغّل التسجيل.',true);
   });
 }
 function updateFiles(){
    if($('.attachments'))$('.attachments').innerHTML=ui.files.map((f,i)=>`<button data-do="remove" data-i="${i}">${esc(f.name)}${icon('close',15)}</button>`).join('');
 }
 function drawModal(){
    $('.shade')?.remove();
    app.insertAdjacentHTML('beforeend',modal());
    if(ui.modal==='alert'||ui.modal==='demo')play();
    else ui.player?.pause();
    $('.modal input, .shade .pop button')?.focus({preventScroll:true});
 }
 function updateMode(){
    if(!$('#evidence'))return;
    $('#evidence').checked=!!ui.evidence;
    $('.composer').classList.toggle('evidence',!!ui.evidence);
    $('#mode-hint').textContent=ui.evidence
      ? 'الرسالة دي بس هتتضاف للقضية. اكتب كل قول في سطر أو ارفع ملف.'
      : d.chatEnabled?`دردشة عادية مع ${d.modelName}. اختار «ببعت دليل» قبل ما تبعت أقوال أو ملفات.`
      : d.connected?'متصل بالتصنيف بس. شغّل E2FESH_API.ipynb للرد بالمصري.':'وصّل كولاب للدردشة. تقدر تسجّل أدلة دلوقتي وتفحصها بعدين.';
    $('textarea').placeholder=ui.evidence?'اكتب كل قول في سطر…':'اتكلم مع اقفش…';
    $('.send').title=ui.evidence?'ابعت الدليل':'ابعت رسالة';
    $('.send').setAttribute('aria-label',$('.send').title);
 }
 function draw(){
    app.innerHTML=header()+`<main class="shell">${ui.page==='home'?home():ui.page==='history'?archive():desk()}</main>`;
    if($('.messages'))$('.messages').scrollTop=$('.messages').scrollHeight;
    updateFiles();updateMode();drawModal();
 }
 function busy(label){
   ui.busy=true;app.setAttribute('aria-busy','true');
   app.insertAdjacentHTML('beforeend',`<div class="busy" role="status">${label}</div>`);
 }
 function request(kind,extra={}){
   const id=Date.now()+'-'+Math.random();
   ui.wait={kind,id,count:c.messages.length};
   if(!ui.busy)busy(kind==='connect'?'بنجرب الاتصال بكولاب…':kind==='check'||kind==='send'?'بنراجع الأقوال…':'ثواني…');
   setTriggerValue('action',{kind,id,...extra});
 }
 const readFile=f=>new Promise((resolve,reject)=>{
    const reader=new FileReader();
    reader.onload=()=>resolve({name:f.name,content:reader.result.split(',')[1]});
    reader.onerror=reject;reader.readAsDataURL(f);
 });
 async function submit(){
   if(ui.busy||(!ui.draft.trim()&&!ui.files.length))return;
   if(ui.files.length&&!ui.evidence)return notify('اختار «ببعت دليل» عشان تضيف الملفات للقضية.',true);
   busy(!ui.evidence?'اقفش بيحضّر الرد…':d.connected?'بنفحص الأقوال على كولاب…':'بنضيف الكلام للقضية…');
   try{request('send',{text:ui.draft,evidence:!!ui.evidence,files:await Promise.all(ui.files.map(readFile))})}
   catch(e){ui.busy=false;$('.busy')?.remove();notify('ماقدرتش أقرأ الملف.',true)}
 }
 function changeCase(target){
   if(d.dirty||ui.draft||ui.files.length){ui.target=target;ui.modal='leave';drawModal()}
   else request(target.kind,target);
 }
 function go(page){ui.page=page;ui.modal='';draw();window.scrollTo(0,0)}
 app.oninput=e=>{
    if(e.target.matches('textarea')){
      ui.draft=e.target.value;e.target.style.height='auto';e.target.style.height=e.target.scrollHeight+'px';
    }
    if(e.target.matches('.search')){
       ui.search=e.target.value;$('.casegrid').innerHTML=archiveRows();
    }
 };
 app.onchange=e=>{
    if(e.target.id==='evidence'){ui.evidence=e.target.checked;updateMode();$('textarea').focus();return}
    if(e.target.id!=='upload'||ui.busy)return;
    const next=[...ui.files,...e.target.files];e.target.value='';
    if(next.some(f=>f.size>d.limit)||next.reduce((s,f)=>s+f.size,0)>d.limit*3)
      return notify('الحد ٨ ميجا للملف و٢٤ ميجا في الرسالة الواحدة.',true);
    ui.files=next;updateFiles();$('textarea').focus();
 };
 app.onsubmit=e=>{
    e.preventDefault();if(ui.busy)return;
    if(e.target.id==='connection'){
      ui.tryUrl=$('#url').value;
      request('connect',{url:ui.tryUrl,key:$('#key').value});
    }
    if(e.target.id==='saving')request('save',{title:$('#title').value});
 };
 app.onkeydown=e=>{
   if(ui.busy){e.preventDefault();return}
   if(e.key==='Escape'&&ui.modal){$('.shade [data-do=close]')?.click();return}
   if(e.key==='Enter'&&e.target.matches('.node'))e.target.dispatchEvent(new MouseEvent('click',{bubbles:true}));
   if(e.key==='Enter'&&e.target.matches('textarea')&&!e.shiftKey&&!e.isComposing){e.preventDefault();submit()}
 };
 app.onclick=e=>{
   if(ui.busy){e.preventDefault();return}
   const b=e.target.closest('[data-do]');if(!b)return;
   const action=b.dataset.do,i=Number(b.dataset.i);
   switch(action){
    case 'home':case 'chat':case 'history':go(action);return;
    case 'upload':$('#upload').click();return;
    case 'remove':ui.files.splice(i,1);updateFiles();return;
    case 'send':submit();return;
    case 'summary':request('send',{text:'ملخص القضية'});ui.preserve=true;return;
    case 'check':case 'disconnect':request(action);return;
    case 'new':case 'open':changeCase({kind:action,uid:b.dataset.uid});return;
    case 'savefirst':case 'save':
      if(action==='savefirst')ui.afterSave=ui.target;
      ui.titleDraft=c.title;
      if(!c.saved&&d.chatEnabled){busy('اقفش بيقترح عنوان…');request('title');return}
      ui.modal='save';break;
    case 'title':ui.titleDraft=$('#title').value;busy('اقفش بيقترح عنوان…');request('title');return;
    case 'confirm-exclude':request('exclude',{index:ui.focus});return;
    case 'ask-delete':ui.delUid=b.dataset.uid;ui.delTitle=b.dataset.title;ui.modal='delete';break;
    case 'confirm-delete':request('delete',{uid:ui.delUid});return;
    case 'discard':request(ui.target.kind,ui.target);return;
    case 'close':ui.afterSave=null;ui.tryUrl=null;ui.modal=ui.modal==='demo'?'example':'';break;
    case 'file':ui.file=i;ui.modal='file';break;
    case 'map':ui.mapPage=0;ui.focus=0;ui.mapFull=false;ui.mapDrawer=false;ui.modal='map';break;
    case 'mapfull':ui.mapFull=!ui.mapFull;ui.mapDrawer=false;break;
    case 'mapdrawer-close':ui.mapDrawer=false;break;
    case 'focus':ui.focus=i;if(ui.mapFull)ui.mapDrawer=true;drawModal();if(!ui.mapFull)$('#selection')?.scrollIntoView({block:'nearest'});return;
    case 'prev':case 'next':ui.mapPage+=action==='prev'?-1:1;ui.focus=ui.mapPage*6;break;
    case 'sample':ui.draft=example;$('textarea').value=example;$('textarea').dispatchEvent(new Event('input',{bubbles:true}));$('textarea').focus();return;
    case 'sound':play();return;
    case 'download':{
      const a=document.createElement('a');
      a.href=URL.createObjectURL(new Blob([JSON.stringify({...c,title:$('#title').value,saved:new Date().toISOString()},null,2)],{type:'application/json'}));
      a.download=c.id+'.json';a.click();setTimeout(()=>URL.revokeObjectURL(a.href),1000);return;
    }
    default:ui.modal=action;
   }
   drawModal();
 };
 if(ui.wait && ui.wait.id!==d.ack)return;
 const done=ui.wait;ui.wait=null;ui.busy=false;app.removeAttribute('aria-busy');
 if(done){
    if(done.kind==='send'&&!ui.preserve&&c.messages.length>done.count){ui.draft='';ui.files=[];ui.evidence=false}
    ui.preserve=false;
    if(!d.error){
       ui.modal='';ui.tryUrl=null;
       if(done.kind==='title'){ui.titleDraft=d.suggested||ui.titleDraft;ui.modal='save'}
       if(done.kind==='exclude'){ui.focus=Math.max(0,Math.min(ui.focus,n-1));ui.mapPage=Math.floor(ui.focus/6);ui.modal='map'}
       if(done.kind==='open'||done.kind==='new'){ui.page='chat';ui.draft='';ui.files=[];ui.evidence=false;ui.mapPage=0;ui.focus=0;window.scrollTo(0,0)}
       if(done.kind==='save'&&ui.afterSave){
         const target=ui.afterSave;ui.afterSave=null;draw();request(target.kind,target);return;
       }
    }
 }
 if(d.burst&&ui.burst!==d.burst){ui.burst=d.burst;ui.modal='alert'}
 draw();
 if(done&&d.error)notify(d.error,true);
 else if(done&&d.notice)notify(d.notice);
}
"""


def main():
    st.set_page_config(page_title="اقفش! | الكدب بقي ليه رجلين", page_icon="🔎", layout="wide",
                       initial_sidebar_state="collapsed")
    if not hasattr(st.components, "v2"):
        st.error("حدّث Streamlit عشان تفتح التطبيق")
        st.code("python -m pip install -U streamlit")
        return
    st.html("""<style>
        header[data-testid="stHeader"],[data-testid="stToolbar"],#MainMenu,footer{display:none!important}
        [data-testid="stMainBlockContainer"]{max-width:none!important;padding:0!important}
        [data-testid="stAppViewContainer"],.stApp{background:#fff9eb}
        [data-testid="stVerticalBlock"]{gap:0!important}
        [data-stale="true"]{opacity:1!important}
        @media (forced-colors:none){
          html,body,.stApp,.stApp *,[data-testid="stAppViewContainer"],[data-testid="stMain"],[data-testid="stMainBlockContainer"]{
            scrollbar-width:none!important;
            -ms-overflow-style:none!important;
          }
          html::-webkit-scrollbar,
          body::-webkit-scrollbar,
          .stApp::-webkit-scrollbar,
          .stApp *::-webkit-scrollbar,
          [data-testid="stAppViewContainer"]::-webkit-scrollbar,
          [data-testid="stMain"]::-webkit-scrollbar,
          [data-testid="stMainBlockContainer"]::-webkit-scrollbar{
            display:none!important;
            width:0!important;
            height:0!important;
          }
        }
    </style>""")
    s = st.session_state
    if "case" not in s:
        s.update(case=fresh_case(), dirty=False, connected=False, ack="", notice="", error="", burst="",
                 url=os.getenv("E2FESH_API_URL", ""), key=os.getenv("E2FESH_API_KEY", ""))
    rows, broken = history()
    component = st.components.v2.component(
        "e2fesh", html='<div id="app" dir="rtl" lang="ar-EG"></div>', css=CSS, js=JS,
    )
    artwork = media("eqfesh-alert.png")
    component(key="desk", on_action_change=handle_event, data=dict(
        case=s.case, history=rows, broken=broken, dirty=s.dirty, connected=s.connected,
        url=s.url, hasKey=bool(s.key), chatEnabled=s.connected and s.get("chat_enabled", False),
        modelName=s.get("model_name", "Qwen"),
        ack=s.ack, notice=s.notice, error=s.error, suggested=s.get("suggested", ""),
        burst=s.burst, alertArt=artwork, picture="" if artwork else media("fish.png"),
        audio=media("E2fesh Sound.m4a") or media("fish.mp3"),
        pdf=bool(PdfReader), limit=MAX_UPLOAD, batch=BATCH,
    ))


if __name__ == "__main__":
    main()

