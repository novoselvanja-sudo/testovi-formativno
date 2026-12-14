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
    sheets
