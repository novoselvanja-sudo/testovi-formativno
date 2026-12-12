from __future__ import annotations

import io
import json
from datetime import datetime

import pandas as pd
import streamlit as st
from docx import Document
from google import genai
from google.auth.exceptions import RefreshError
from google.auth.transport.requests import AuthorizedSession
from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

SCOPES = [
    "https://www.googleapis.com/auth/forms.body",
    "https://www.googleapis.com/auth/forms.responses.readonly",
    "https://www.googleapis.com/auth/spreadsheets",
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
        token_uri="https://oauth2.googleapis.com/token",
        client_id=st.secrets["OAUTH_CLIENT_ID"],
        client_secret=st.secrets["OAUTH_CLIENT_SECRET"],
        scopes=SCOPES,
    )


@st.cache_resource
def get_forms_service():
    return build("forms", "v1", credentials=get_credentials())


@st.cache_resource
def get_sheets_service():
    return build("sheets", "v4", credentials=get_credentials())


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
    requests = []
    for tab in ["Testovi", "Rezultati"]:
        if tab not in existing:
            requests.append({"addSheet": {"properties": {"title": tab}}})
    if requests:
        sheets_service.spreadsheets().batchUpdate(
            spreadsheetId=spreadsheet_id, body={"requests": requests}
        ).execute()

    # Zaglavlja za Testovi (uključuje stupac Razred u F1)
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

    # Zaglavlja za Rezultati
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
    sheets_service, spreadsheet_id: str, form_id: str, grade: str, outcome: str, questions: list[dict], link: str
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


def load_test_from_sheet(sheets_service, spreadsheet_id: str, form_id: str) -> tuple[str, str, list[dict]] | None:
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


def save_results_to_sheet(sheets_service, spreadsheet_id: str, form_id: str, results: list[dict]) -> int:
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
            fid, now_str, r["Učenik"], r["Bodovi"], r["Postotak"],
            r["Formativno vrednovanje"], response_id,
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
    session = AuthorizedSession(credentials)
    resp = session.post(
        f"[https://forms.googleapis.com/v1/forms/](https://forms.googleapis.com/v1/forms/){form_id}:setPublishSettings",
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


# ---------------- Generiranje pitanja ----------------
def generate_questions(client: genai.Client, grade: str, outcome_or_topic: str, num_mcq: int, num_open: int) -> list[dict]:
    prompt = f"""
    Ti si iskusan učitelj/nastavnik u Republici Hrvatskoj.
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
    ]
    """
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
            cleaned.update({"options": options, "correct_answer": correct, "max_points": 1})
        else:
            try:
                pts = int(q.get("max_points", 2))
            except (TypeError, ValueError):
                pts = 2
            cleaned.update({"options": [], "correct_answer": "", "max_points": max(1, min(pts, 2))})

        valid.append(cleaned)
    return valid


def create_google_form(service, title: str, questions: list[dict]) -> tuple[str, str]:
    created = service.forms().create(
        body={"info": {"title": title, "documentTitle": title}}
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


# ---------------- Ocjenjivanje ----------------
def grade_open_answer(
    client: genai.Client, grade: str, outcome: str, question: str, rubric: str, max_points: int, student_answer: str
) -> tuple[int, str]:
    if not student_answer.strip():
        return 0, "Učenik nije upisao odgovor."

    prompt = f"""
    Ti si pravedan i konstruktivan učitelj/nastavnik. Ocijeni kratki odgovor učenika ({grade}).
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
    }}
    """
    try:
        parsed = gemini_json(client, prompt)
        pts = max(0, min(int(parsed.get("points", 0)), max_points))
        return pts, parsed.get("comment", "")
    except Exception as e:
        return 0, f"Automatsko ocjenjivanje nije uspjelo ({e}). Ocijeni ručno."


def generate_formative_feedback(
    client: genai.Client, grade: str, student_name: str, outcome: str, score: int, total: int, details: list[dict]
) -> str:
    prompt = f"""
    Ti si učitelj/nastavnik u Republici Hrvatskoj. N
