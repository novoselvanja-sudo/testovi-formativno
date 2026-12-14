from __future__ import annotations

import io
import json
import ssl
import time
from datetime import datetime

import pandas as pd
import requests
import streamlit as st
from docx import Document
from google import genai
from google.auth.exceptions import RefreshError
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

SEP = ":" + "//"
FORMS_BASE = "https" + SEP + "forms.googleapis.com/v1/forms/"
OAUTH_TOKEN_URI = "https" + SEP + "oauth2.googleapis.com/token"
AUTH_PREFIX = "https" + SEP + "www.googleapis.com/auth/"

SCOPES = [
    AUTH_PREFIX + "forms.body",
    AUTH_PREFIX + "forms.responses.readonly",
    AUTH_PREFIX + "spreadsheets",
]

MODEL_NAME = "gemini-2.5-flash"

RAZREDI = [
    "1. razred osnovne škole",
    "2. razred osnovne škole",
    "3. razred osnovne škole",
    "4. razred osnovne škole",
    "5. razred osnovne škole",
    "6. razred osnovne škole",
    "7. razred osnovne škole",
    "8. razred osnovne škole",
    "1. razred srednje škole",
    "2. razred srednje škole",
    "3. razred srednje škole",
    "4. razred srednje škole",
]

st.set_page_config(page_title="Forms Test & Formativno Vrednovanje", layout="wide")


# ---------------- Klijenti i servisi ----------------
@st.cache_resource
def get_gemini_client():
    return genai.Client(api_key=st.secrets["GEMINI_API_KEY"])


@st.cache_resource
def get_credentials():
    """Prijava tvojim osobnim Google računom preko OAuth refresh tokena (iz secrets)."""
    return Credentials(
        token=None,
        refresh_token=st.secrets["OAUTH_REFRESH_TOKEN"],
        token_uri=OAUTH_TOKEN_URI,
        client_id=st.secrets["OAUTH_CLIENT_ID"],
        client_secret=st.secrets["OAUTH_CLIENT_SECRET"],
        scopes=SCOPES,
    )


def get_fresh_credentials() -> Credentials:
    """Osigurava važeći OAuth token prije poziva prema Google API-jima."""
    creds = get_credentials()
    if not creds.valid:
        creds.refresh(Request())
    return creds


def get_forms_service():
    return build("forms", "v1", credentials=get_fresh_credentials())


def get_sheets_service():
    return build("sheets", "v4", credentials=get_fresh_credentials())


# ---------------- Pomoćne funkcije ----------------
def parse_json_response(text: str):
    """Parsira JSON iz Gemini odgovora (uklanja ```json ograde ako ih ima)."""
    raw = (text or "").strip()
    if raw.startswith("```"):
        raw = raw.split("```")[1]
        if raw.startswith("json"):
            raw = raw[4:]
    return json.loads(raw.strip())


def gemini_json(client: genai.Client, prompt: str):
    response = client.models.generate_content(
        model=MODEL_NAME,
        contents=prompt,
        config={"response_mime_type": "application/json"},
    )
    return parse_json_response(response.text)


# ---------------- Google Sheets ----------------
def ensure_sheets_tabs(sheets_service, spreadsheet_id: str):
    meta = sheets_service.spreadsheets().get(spreadsheetId=spreadsheet_id).execute()
    existing = {s["properties"]["title"] for s in meta.get("sheets", [])}
    requests_list = []
    for tab in ["Testovi", "Rezultati"]:
        if tab not in existing:
            requests_list.append({"addSheet": {"properties": {"title": tab}}})
    if requests_list:
        sheets_service.spreadsheets().batchUpdate(
            spreadsheetId=spreadsheet_id, body={"requests": requests_list}
        ).execute()

    res_t = sheets_service.spreadsheets().values().get(
        spreadsheetId=spreadsheet_id, range="Testovi!A1:F1"
    ).execute()
    if "values" not in res_t:
        sheets_service.spreadsheets().values().update(
            spreadsheetId=spreadsheet_id,
            range="Testovi!A1:F1",
            valueInputOption="RAW",
            body={"values": [["FormID", "Datum", "Ishod", "PitanjaJSON", "LinkZaUcenike", "Razred"]]},
        ).execute()
    elif len(res_t["values"][0]) < 6:
        sheets_service.spreadsheets().values().update(
            spreadsheetId=spreadsheet_id,
            range="Testovi!F1",
            valueInputOption="RAW",
            body={"values": [["Razred"]]},
        ).execute()

    res_r = sheets_service.spreadsheets().values().get(
        spreadsheetId=spreadsheet_id, range="Rezultati!A1:G1"
    ).execute()
    if "values" not in res_r:
        sheets_service.spreadsheets().values().update(
            spreadsheetId=spreadsheet_id,
            range="Rezultati!A1:G1",
            valueInputOption="RAW",
            body={"values": [["FormID", "Datum", "Ucenik", "Bodovi", "Postotak", "FormativnoVrednovanje", "ResponseID"]]},
        ).execute()
    elif len(res_r["values"][0]) < 7:
        sheets_service.spreadsheets().values().update(
            spreadsheetId=spreadsheet_id,
            range="Rezultati!G1",
            valueInputOption="RAW",
            body={"values": [["ResponseID"]]},
        ).execute()


def save_test_to_sheet(
    sheets_service,
    spreadsheet_id: str,
    form_id: str,
    grade: str,
    outcome: str,
    questions: list[dict],
    link: str,
):
    ensure_sheets_tabs(sheets_service, spreadsheet_id)
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
    row = [[form_id, now_str, outcome, json.dumps(questions, ensure_ascii=False), link, grade]]
    sheets_service.spreadsheets().values().append(
        spreadsheetId=spreadsheet_id,
        range="Testovi!A:F",
        valueInputOption="RAW",
        body={"values": row},
    ).execute()


def load_test_from_sheet(
    sheets_service, spreadsheet_id: str, form_id: str
) -> tuple[str, str, list[dict]] | None:
    """Vraća (razred, ishod, pitanja) ili None ako test nije pronađen."""
    ensure_sheets_tabs(sheets_service, spreadsheet_id)
    res = sheets_service.spreadsheets().values().get(
        spreadsheetId=spreadsheet_id, range="Testovi!A2:F"
    ).execute()
    for row in reversed(res.get("values", [])):
        if len(row) >= 4 and row[0].strip() == form_id.strip():
            grade = row[5].strip() if len(row) >= 6 and row[5].strip() else "Nije naveden razred"
            return grade, row[2], json.loads(row[3])
    return None


def save_results_to_sheet(
    sheets_service, spreadsheet_id: str, form_id: str, results: list[dict]
) -> int:
    """Sprema samo nove rezultate (preskače odgovore koji su već u tablici). Vraća broj dodanih redaka."""
    if not results:
        return 0
    ensure_sheets_tabs(sheets_service, spreadsheet_id)

    existing = sheets_service.spreadsheets().values().get(
        spreadsheetId=spreadsheet_id, range="Rezultati!A2:G"
    ).execute().get("values", [])

    fid = form_id.strip()
    seen_ids = set()
    seen_legacy = set()
    for row in existing:
        if len(row) < 4 or row[0].strip() != fid:
            continue
        if len(row) >= 7 and row[6].strip():
            seen_ids.add((row[0].strip(), row[6].strip()))
        else:
            seen_legacy.add((row[0].strip(), row[2].strip(), row[3].strip()))

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
    rows = []
    for r in results:
        response_id = str(r.get("ResponseID", "")).strip()
        if response_id and (fid, response_id) in seen_ids:
            continue
        if (fid, r["Učenik"].strip(), r["Bodovi"].strip()) in seen_legacy:
            continue
        rows.append([
            fid,
            now_str,
            r["Učenik"],
            r["Bodovi"],
            r["Postotak"],
            r["Formativno vrednovanje"],
            response_id,
        ])

    if rows:
        sheets_service.spreadsheets().values().append(
            spreadsheetId=spreadsheet_id,
            range="Rezultati!A:G",
            valueInputOption="RAW",
            body={"values": rows},
        ).execute()
    return len(rows)


# ---------------- Google Forms ----------------
def publish_form(credentials, form_id: str):
    """
    Forme izrađene preko API-ja nakon 30. 6. 2026. nastaju kao neobjavljene
    i ne primaju odgovore dok se eksplicitno ne objave (forms.setPublishSettings).
    """
    if not credentials.valid:
        credentials.refresh(Request())

    endpoint = FORMS_BASE + form_id + ":setPublishSettings"
    last_err = None

    for attempt in range(3):
        try:
            resp = requests.post(
                endpoint,
                headers={
                    "Authorization": f"Bearer {credentials.token}",
                    "Content-Type": "application/json",
                },
                json={
                    "publishSettings": {
                        "publishState": {"isPublished": True, "isAcceptingResponses": True}
                    },
                    "updateMask": "publishState",
                },
                timeout=30,
            )
            if resp.status_code >= 400:
                raise RuntimeError(f"{resp.status_code}: {resp.text}")
            return
        except (
            requests.exceptions.SSLError,
            requests.exceptions.ConnectionError,
            ssl.SSLError,
            RuntimeError,
        ) as e:
            last_err = e
            if attempt < 2:
                time.sleep(1.5 * (attempt + 1))
            else:
                raise last_err


# ---------------- Generiranje pitanja ----------------
def generate_questions(
    client: genai.Client, grade: str, outcome_or_topic: str, num_mcq: int, num_open: int
) -> list[dict]:
    prompt = """Ti si iskusan učitelj/nastavnik u Republici Hrvatskoj.
Razred: "{grade}"
Obrazovni ishod / tema: "{outcome_or_topic}"

Na temelju zadanog ishoda ili teme i u skladu s hrvatskim predmetnim kurikulumom za {grade}, izradi:
- {num_mcq} pitanja višestrukog izbora (4 ponuđena odgovora, 1 bod po pitanju)
- {num_open} pitanja otvorenog tipa za kratak odgovor (maksimalno 2 boda po pitanju)

Važne pedagoške smjernice:
- Jezik, terminologiju, složenost zadataka i razinu apstrakcije strogo prilagodi dobi učenika i kurikulumskim očekivanjima za {grade}.
- Svako pitanje treba provjeravati konkretan element ishoda ili pod-vještinu iz kurikuluma za taj razred.

Vrati ISKLJUČIVO valjani JSON (bez ```json oznaka) u ovom formatu:
[
  {{
    "type": "mcq",
    "max_points": 1,
    "question": "Tekst pitanja višestrukog izbora",
    "options": ["Opcija A", "Opcija B", "Opcija C", "Opcija D"],
    "correct_answer": "Točan odgovor (točno jedan od elemenata iz options)",
    "rubric_or_key": "Kratko objašnjenje točnog odgovora",
    "sub_skill": "Naziv pod-ishoda ili koncepta iz kurikuluma"
  }},
  {{
    "type": "open",
    "max_points": 2,
    "question": "Pitanje otvorenog tipa koje traži kratko objašnjenje ili primjer",
    "options": [],
    "correct_answer": "",
    "rubric_or_key": "Ključni elementi i kriteriji za 2 boda i 1 bod",
    "sub_skill": "Naziv pod-ishoda ili koncepta iz kurikuluma"
  }}
]""".format(
        grade=grade,
        outcome_or_topic=outcome_or_topic,
        num_mcq=num_mcq,
        num_open=num_open,
    )
    data = gemini_json(client, prompt)
    if isinstance(data, dict):
        data = next((v for v in data.values() if isinstance(v, list)), [])
    return validate_questions(data)


def clean_text(value) -> str:
    """Google Forms ne dopušta prijelome redaka u prikazanom tekstu: sve razmake svodi na jedan razmak."""
    return " ".join(str(value if value is not None else "").split())


def validate_questions(raw_questions: list) -> list[dict]:
    """Čisti i provjerava pitanja da Google Forms API ne odbije zahtjev."""
    valid = []
    for q in raw_questions:
        if not isinstance(q, dict):
            continue
        question_text = clean_text(q.get("question", ""))
        if not question_text:
            continue

        q_type = "open" if q.get("type") == "open" else "mcq"
        sub_skill = clean_text(q.get("sub_skill") or "Ishod").replace("[", "(").replace("]", ")")

        cleaned = {
            "type": q_type,
            "question": question_text,
            "sub_skill": sub_skill,
            "rubric_or_key": str(q.get("rubric_or_key", "")).strip(),
        }

        if q_type == "mcq":
            options = [clean_text(o) for o in q.get("options", []) if clean_text(o)]
            options = list(dict.fromkeys(options))
            if len(options) < 2:
                continue
            correct = clean_text(q.get("correct_answer", ""))
            if correct not in options:
                match = next((o for o in options if o.casefold() == correct.casefold()), None)
                if match is None:
                    continue
                correct = match
            cleaned["options"] = options
            cleaned["correct_answer"] = correct
            cleaned["max_points"] = 1
        else:
            try:
                pts = int(q.get("max_points", 2))
            except (TypeError, ValueError):
                pts = 2
            cleaned["options"] = []
            cleaned["correct_answer"] = ""
            cleaned["max_points"] = max(1, min(pts, 2))

        valid.append(cleaned)
    return valid


def create_google_form(service, title: str, questions: list[dict]) -> tuple[str, str]:
    # Google Forms API u forms.create dopušta isključivo info.title (documentTitle ovdje izaziva HttpError 500)
    created = service.forms().create(
        body={"info": {"title": title}}
    ).execute(num_retries=3)
    form_id = created["formId"]
    responder_uri = created["responderUri"]

    requests_body = [
        {
            "updateSettings": {
                "settings": {"quizSettings": {"isQuiz": True}},
                "updateMask": "quizSettings.isQuiz",
            }
        },
        {
            "createItem": {
                "item": {
                    "title": "Ime i prezime učenika",
                    "questionItem": {"question": {"required": True, "textQuestion": {}}},
                },
                "location": {"index": 0},
            }
        },
    ]

    for idx, q in enumerate(questions, start=1):
        q_type = q.get("type", "mcq")
        max_pts = int(q.get("max_points", 1 if q_type == "mcq" else 2))
        title_text = f"{q['question']} [{q['sub_skill']}]"

        if q_type == "mcq" and q.get("options"):
            question_payload = {
                "required": True,
                "grading": {
                    "pointValue": max_pts,
                    "correctAnswers": {"answers": [{"value": q["correct_answer"]}]},
                },
                "choiceQuestion": {
                    "type": "RADIO",
                    "options": [{"value": opt} for opt in q["options"]],
                    "shuffle": True,
                },
            }
        else:
            question_payload = {
                "required": True,
                "grading": {"pointValue": max_pts},
                "textQuestion": {"paragraph": False},
            }

        requests_body.append(
            {
                "createItem": {
                    "item": {
                        "title": title_text,
                        "questionItem": {"question": question_payload},
                    },
                    "location": {"index": idx},
                }
            }
        )

    service.forms().batchUpdate(
        formId=form_id, body={"requests": requests_body}
    ).execute(num_retries=3)
    return form_id, responder_uri


def create_google_form_with_retry(
    title: str, questions: list[dict], max_attempts: int = 3
) -> tuple[str, str]:
    last_err = None
    for attempt in range(max_attempts):
        try:
            forms_srv = get_forms_service()
            return create_google_form(forms_srv, title, questions)
        except HttpError as e:
            if e.resp.status < 500:
                raise
            last_err = e
        except (
            ssl.SSLError,
            requests.exceptions.SSLError,
            requests.exceptions.ConnectionError,
            OSError,
        ) as e:
            last_err = e
            get_forms_service.clear()
        if attempt < max_attempts - 1:
            time.sleep(2 * (attempt + 1))
    raise last_err


# ---------------- Ocjenjivanje ----------------
def grade_open_answer(
    client: genai.Client,
    grade: str,
    outcome: str,
    question: str,
    rubric: str,
    max_points: int,
    student_answer: str,
) -> tuple[int, str]:
    if not student_answer.strip():
        return 0, "Učenik nije upisao odgovor."

    prompt = """Ti si pravedan i konstruktivan učitelj/nastavnik. Ocijeni kratki odgovor učenika ({grade}).
Razred: "{grade}"
Ishod/tema: "{outcome}"
Pitanje: "{question}"
Kriterij: "{rubric}"
Maksimalan broj bodova: {max_points}
Odgovor učenika: "{student_answer}"

Ocijeni u skladu s očekivanjima kurikuluma za {grade}.
Vrati ISKLJUČIVO valjani JSON (bez ```json oznaka):
{{
  "points": <cijeli broj od 0 do {max_points}>,
  "comment": "Kratak komentar zašto je dodijeljen taj broj bodova i što nedostaje"
}}""".format(
        grade=grade,
        outcome=outcome,
        question=question,
        rubric=rubric,
        max_points=max_points,
        student_answer=student_answer,
    )
    try:
        parsed = gemini_json(client, prompt)
        pts = max(0, min(int(parsed.get("points", 0)), max_points))
        return pts, parsed.get("comment", "")
    except Exception as e:
        return 0, f"Automatsko ocjenjivanje nije uspjelo ({e}). Ocijeni ručno."


def generate_formative_feedback(
    client: genai.Client,
    grade: str,
    student_name: str,
    outcome: str,
    score: int,
    total: int,
    details: list[dict],
) -> str:
    details_json = json.dumps(details, ensure_ascii=False, indent=2)
    prompt = """Ti si učitelj/nastavnik u Republici Hrvatskoj. Napiši bilješku formativnog vrednovanja (praćenja) na hrvatskom jeziku za e-Dnevnik, strogo u skladu s hrvatskim nacionalnim kurikulumom za {grade}.

Podaci o učeniku i provjeri:
Razred: {grade}
Učenik: {student_name}
Ishod/tema: {outcome}
Ostvareni bodovi: {score}/{total}

Detalji po pitanjima i pod-ishodima:
{details_json}

Pravila pisanja bilješke:
- Piši u 3. licu jednine, kratkim, jasnim i konkretnim pedagoškim rečenicama (bez natuknica, bez uvodnih pozdrava i bez navođenja broja bodova).
- Koristi glagole iz kurikuluma za {grade} (npr. razlikuje, prepoznaje, objašnjava, navodi, uspoređuje, primjenjuje...).
- Prvo navedi što učenik/učenica usvojeno pokazuje (npr. "Točno prepoznaje..."), zatim što je djelomično usvojeno (npr. "Djelomično objašnjava..."), a na kraju što je potrebno dodatno uvježbati ili usvojiti (npr. "Potrebno je usvojiti...").
- Ako su svi zadatci točno riješeni, pohvali potpunu usvojenost ishoda prema kurikulumu za {grade} i navedi mogući smjer daljnjeg napretka.

Primjer željenog stila i strukture:
Uspješno deklinira imenice u jednini i množini. Djelomično opisuje ulogu padeža u rečenici. Potrebno je usvojiti razlikovanje lokativa i dativa uz prijedloge.""".format(
        grade=grade,
        student_name=student_name,
        outcome=outcome,
        score=score,
        total=total,
        details_json=details_json,
    )
    try:
        resp = client.models.generate_content(model=MODEL_NAME, contents=prompt)
        return resp.text.strip()
    except Exception as e:
        return f"Formativno vrednovanje nije generirano ({e})."


def fetch_all_responses(service, form_id: str) -> list[dict]:
    """Dohvaća sve odgovore (uz straničenje)."""
    all_responses = []
    page_token = None
    while True:
        kwargs = {"formId": form_id}
        if page_token:
            kwargs["pageToken"] = page_token
        data = service.forms().responses().list(**kwargs).execute()
        all_responses.extend(data.get("responses", []))
        page_token = data.get("nextPageToken")
        if not page_token:
            break
    return all_responses


def grade_all_responses(
    client: genai.Client,
    service,
    form_id: str,
    grade: str,
    outcome: str,
    questions: list[dict],
) -> list[dict]:
    form_meta = service.forms().get(formId=form_id).execute()
    q_map = {}
    student_name_qid = None

    for item in form_meta.get("items", []):
        title = item.get("title", "")
        q_item = item.get("questionItem", {}).get("question", {})
        qid = q_item.get("questionId")
        if not qid:
            continue
        if "Ime i prezime" in title:
            student_name_qid = qid
        else:
            clean_q = title.rsplit(" [", 1)[0]
            matched = next((q for q in questions if q["question"] == clean_q), None)
            q_type = matched.get("type", "mcq") if matched else "mcq"
            max_pts = int(matched.get("max_points", 1 if q_type == "mcq" else 2)) if matched else 1
            q_map[qid] = {
                "type": q_type,
                "max_points": max_pts,
                "question": clean_q,
                "correct_answer": matched.get("correct_answer", "") if matched else "",
                "rubric_or_key": matched.get("rubric_or_key", "") if matched else "",
                "sub_skill": matched.get("sub_skill", outcome) if matched else outcome,
            }

    rows = []

    for resp in fetch_all_responses(service, form_id):
        answers = resp.get("answers", {})
        student_name = "Nepoznat učenik"
        if student_name_qid and student_name_qid in answers:
            txt_ans = answers[student_name_qid].get("textAnswers", {}).get("answers", [])
            if txt_ans:
                student_name = txt_ans[0].get("value", student_name)

        score = 0
        total = sum(m["max_points"] for m in q_map.values())
        details = []

        for qid, meta in q_map.items():
            if meta["type"] == "mcq":
                chosen = ""
                if qid in answers:
                    c_ans = answers[qid].get("textAnswers", {}).get("answers", [])
                    if c_ans:
                        chosen = c_ans[0].get("value", "")
                pts = meta["max_points"] if chosen == meta["correct_answer"] else 0
                score += pts
                details.append({
                    "type": "mcq",
                    "sub_skill": meta["sub_skill"],
                    "question": meta["question"],
                    "student_answer": chosen,
                    "correct_answer": meta["correct_answer"],
                    "earned_points": pts,
                    "max_points": meta["max_points"],
                })
            else:
                open_ans = ""
                if qid in answers:
                    t_ans = answers[qid].get("textAnswers", {}).get("answers", [])
                    if t_ans:
                        open_ans = t_ans[0].get("value", "")
                pts, ai_comment = grade_open_answer(
                    client,
                    grade,
                    outcome,
                    meta["question"],
                    meta["rubric_or_key"],
                    meta["max_points"],
                    open_ans,
                )
                score += pts
                details.append({
                    "type": "open",
                    "sub_skill": meta["sub_skill"],
                    "question": meta["question"],
                    "student_answer": open_ans,
                    "ai_comment": ai_comment,
                    "earned_points": pts,
                    "max_points": meta["max_points"],
                })

        formative = generate_formative_feedback(client, grade, student_name, outcome, score, total, details)
        pct = round((score / total) * 100) if total else 0

        rows.append({
            "Učenik": student_name,
            "Bodovi": f"{score}/{total}",
            "Postotak": f"{pct}%",
            "Formativno vrednovanje": formative,
            "ResponseID": resp.get("responseId", ""),
        })

    return rows


# ---------------- Izvoz ----------------
def build_docx_bytes(grade: str, outcome: str, results: list[dict]) -> bytes:
    doc = Document()
    doc.add_heading("Formativno vrednovanje učenika", level=1)
    doc.add_paragraph(f"Razred: {grade}")
    doc.add_paragraph(f"Tema / ishod: {outcome}")
    for r in results:
        doc.add_heading(f"{r['Učenik']} — {r['Bodovi']} ({r['Postotak']})", level=2)
        doc.add_paragraph(r["Formativno vrednovanje"])
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


def build_excel_bytes(results: list[dict]) -> bytes:
    df = pd.DataFrame(results).drop(columns=["ResponseID"], errors="ignore")
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Formativno vrednovanje")
    buf.seek(0)
    return buf.getvalue()


def show_api_error(prefix: str, e: Exception):
    if isinstance(e, RefreshError):
        st.error(
            "Google prijava više ne vrijedi (refresh token je istekao ili opozvan). "
            "Ponovno pokreni skriptu get_refresh_token.py i u secrets upiši novi OAUTH_REFRESH_TOKEN. "
            f"Detalji: {e}"
        )
    else:
        st.error(f"{prefix}: {e}")


# ---------------- UI ----------------
st.title("📝 Generator Google Forms testa i formativnog vrednovanja")

for key, default in {
    "form_id": "",
    "responder_uri": "",
    "questions": None,
    "outcome": "",
    "grade": RAZREDI[4],
    "results": None,
    "loaded_outcome": "",
    "loaded_grade": "",
}.items():
    st.session_state.setdefault(key, default)

spreadsheet_id = st.secrets["SPREADSHEET_ID"]

tab1, tab2 = st.tabs(["1️⃣ Izrada testa u Google Formsu", "2️⃣ Ispravljanje i formativno vrednovanje"])

# ---------- TAB 1: izrada testa ----------
with tab1:
    selected_grade = st.selectbox(
        "Odaberi razred",
        options=RAZREDI,
        index=RAZREDI.index(st.session_state.grade) if st.session_state.grade in RAZREDI else 4,
    )

    outcome_input = st.text_area(
        "Upiši temu ili obrazovni ishod",
        placeholder="npr. Učenik razlikuje obnovljive i neobnovljive izvore energije te objašnjava njihov utjecaj na okoliš.",
        height=90,
    )

    col_a, col_b = st.columns(2)
    with col_a:
        num_mcq = st.number_input("Broj pitanja višestrukog izbora (1 bod)", min_value=1, max_value=15, value=4)
    with col_b:
        num_open = st.number_input("Broj pitanja otvorenog tipa - kratki odgovor (2 boda)", min_value=0, max_value=10, value=2)

    if st.button("Generiraj pitanja", type="primary", key="btn_generate"):
        if not outcome_input.strip():
            st.warning("Najprije upiši temu ili obrazovni ishod.")
        else:
            try:
                with st.spinner(f"Generiram pitanja usklađena s kurikulumom ({selected_grade})..."):
                    client = get_gemini_client()
                    qs = generate_questions(
                        client, selected_grade, outcome_input.strip(), int(num_mcq), int(num_open)
                    )

                if not qs:
                    st.error("Nisu generirana valjana pitanja. Pokušaj ponovno.")
                else:
                    st.session_state.questions = qs
                    st.session_state.outcome = outcome_input.strip()
                    st.session_state.grade = selected_grade
                    st.session_state.form_id = ""
                    st.session_state.responder_uri = ""
                    st.success(
                        f"Generirano je {len(qs)} pitanja za {selected_grade}. Pregledaj ih i izradi formu."
                    )
            except Exception as e:
                st.error(f"Greška pri generiranju pitanja: {e}")

    if st.session_state.questions:
        with st.expander(f"Pregled generiranih pitanja i kriterija ({st.session_state.grade})", expanded=True):
            for i, q in enumerate(st.session_state.questions, start=1):
                st.markdown(f"**{i}. ({q.get('max_points', 1)} bod.)** {q.get('question', '')}")
                if q.get("options"):
                    st.write("Odgovori:", ", ".join(q["options"]))
                if q.get("correct_answer"):
                    st.markdown(f"**Točan odgovor:** {q['correct_answer']}")
                if q.get("rubric_or_key"):
                    st.markdown(f"**Kriterij / ključ:** {q['rubric_or_key']}")
                st.divider()

        if st.button("Izradi Google Form i spremi test", type="primary", key="btn_create_form"):
            try:
                with st.spinner("Kreiram formu, objavljujem je i spremam u Google Sheets..."):
                    grade_text = st.session_state.grade
                    outcome_text = st.session_state.outcome
                    form_title = clean_text(f"Test ({grade_text}): {outcome_text[:60]}")

                    form_id, link = create_google_form_with_retry(form_title, st.session_state.questions)
                    st.session_state.form_id = form_id
                    st.session_state.responder_uri = link

                    try:
                        publish_form(get_fresh_credentials(), form_id)
                    except Exception as e:
                        st.warning(
                            "Forma je izrađena, ali je nisam uspio objaviti pa učenici možda još ne mogu "
                            f"slati odgovore. Objavi je ručno u Google Formsu. Detalji: {e}"
                        )

                    try:
                        sheets_srv = get_sheets_service()
                        save_test_to_sheet(
                            sheets_srv,
                            spreadsheet_id,
                            form_id,
                            grade_text,
                            outcome_text,
                            st.session_state.questions,
                            link,
                        )
                    except Exception as e:
                        st.warning(
                            "Forma je izrađena, ali spremanje u Google Sheets nije uspjelo "
                            "(provjeri je li Google Sheets API uključen u projektu i pripada li tablica "
                            f"Google računu kojim si se prijavila u skripti). Detalji: {e}"
                        )
            except HttpError as e:
                if e.resp.status >= 500:
                    st.error(
                        "Google je vratio internu grešku (5xx) i nakon nekoliko pokušaja. "
                        "Pokušaj ponovno za nekoliko minuta. "
                        f"Detalji: {e}"
                    )
                else:
                    st.error(f"Greška pri izradi forme: {e}")
            except Exception as e:
                show_api_error("Greška pri izradi forme", e)

    if st.session_state.responder_uri:
        st.success("Test je kreiran! Sačuvaj Form ID za kasnije ispravljanje.")
        st.markdown(f"**Poveznica za učenike:** {st.session_state.responder_uri}")
        st.markdown("**Form ID (kopiraj i sačuvaj):**")
        st.code(st.session_state.form_id, language="text")

# ---------- TAB 2: ispravljanje ----------
with tab2:
    form_id_input = st.text_input(
        "Unesi Form ID testa",
        value=st.session_state.form_id,
    )

    if st.button("Ispravi odgovore i izradi formativno vrednovanje", type="primary", key="btn_grade"):
        if not form_id_input.strip():
            st.error("Unesi Form ID testa.")
        else:
            try:
                with st.spinner("Učitavam test iz Google Sheetsa, ocjenjujem odgovore i pišem formativno vrednovanje..."):
                    client = get_gemini_client()
                    forms_srv = get_forms_service()
                    sheets_srv = get_sheets_service()

                    loaded = load_test_from_sheet(sheets_srv, spreadsheet_id, form_id_input.strip())
                    if not loaded:
                        st.error("Test s tim Form ID-jem nije pronađen u tablici.")
                    else:
                        grade_loaded, outcome_loaded, qs_loaded = loaded
                        res = grade_all_responses(
                            client,
                            forms_srv,
                            form_id_input.strip(),
                            grade_loaded,
                            outcome_loaded,
                            qs_loaded,
                        )
                        if not res:
                            st.info("Još nema predanih učeničkih odgovora za ovaj test.")
                        else:
                            added = save_results_to_sheet(
                                sheets_srv, spreadsheet_id, form_id_input.strip(), res
                            )
                            st.session_state.results = res
                            st.session_state.loaded_outcome = outcome_loaded
                            st.session_state.loaded_grade = grade_loaded
                            st.success(
                                f"Ispravljeno ukupno {len(res)} odgovora (novih spremljeno u tablicu: {added})."
                            )
            except Exception as e:
                show_api_error("Greška pri ispravljanju odgovora", e)

    if st.session_state.results:
        df_display = pd.DataFrame(st.session_state.results).drop(columns=["ResponseID"], errors="ignore")
        st.dataframe(df_display, use_container_width=True, hide_index=True)

        col_d1, col_d2 = st.columns(2)
        with col_d1:
            docx_data = build_docx_bytes(
                st.session_state.loaded_grade,
                st.session_state.loaded_outcome,
                st.session_state.results,
            )
            st.download_button(
                "Preuzmi Word izvještaj (.docx)",
                data=docx_data,
                file_name="formativno_vrednovanje.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        with col_d2:
            xlsx_data = build_excel_bytes(st.session_state.results)
            st.download_button(
                "Preuzmi Excel tablicu (.xlsx)",
                data=xlsx_data,
                file_name="formativno_vrednovanje.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
