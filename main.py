from fastapi import FastAPI, UploadFile, File
from fastapi.responses import HTMLResponse
from pydantic import BaseModel
from google import genai
import speech_recognition as sr
import pypdf
import openpyxl
import docx
import csv
import glob
import json
import io
import os
import time

app = FastAPI()

# HINWEIS: Bitte ersetze den Platzhalter durch deinen echten Gemini API-Key
# oder setze die Umgebungsvariable GEMINI_API_KEY im Terminal.
# API_KEY = os.environ.get("GEMINI_API_KEY", "DEIN_GEMINI_API_KEY_HIER")
client = genai.Client()

DOKUMENTE_ORDNER = "support_dokumente"
os.makedirs(DOKUMENTE_ORDNER, exist_ok=True)


def erstelle_demo_dateien_falls_leer():
    """Legt beim allerersten Start je eine kleine Beispiel-Excel, -CSV und -Word-Datei an, falls der Ordner komplett leer ist."""
    vorhanden = os.listdir(DOKUMENTE_ORDNER)
    if vorhanden:
        return

    # 1. Beispiel Excel (.xlsx) - Preisliste & Lagerbestand
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Ersatzteile_Preise"
    ws.append(["Artikelnummer", "Bezeichnung", "Kategorie", "Preis_EUR", "Lagerbestand"])
    ws.append(["KFZ-101", "Bremsbeläge Vorderachse Bosch", "KFZ-Werkstatt", "89,50", "14 Stück auf Lager"])
    ws.append(["KFZ-204", "Ölfilter & 5L Synthetiköl 5W-30", "KFZ-Werkstatt", "64,00", "22 Stück auf Lager"])
    ws.append(["HT-305", "Heizkörper-Thermostatventil Danfoss", "Hausverwaltung", "34,90", "8 Stück auf Lager"])
    ws.append(["HT-410", "Dichtungssatz Wasserhahn Grohe", "Hausverwaltung", "12,50", "30 Stück auf Lager"])
    wb.save(os.path.join(DOKUMENTE_ORDNER, "Preisliste_und_Lager.xlsx"))

    # 2. Beispiel CSV (.csv) - Bereitschafts- & Notdienstplan
    csv_pfad = os.path.join(DOKUMENTE_ORDNER, "Notdienst_und_Bereitschaft.csv")
    with open(csv_pfad, "w", encoding="utf-8", newline="") as f:
        writer = csv.writer(f, delimiter=";")
        writer.writerow(["Bereich", "Zustaendiger_Mitarbeiter", "Telefon", "Einsatzzeiten"])
        writer.writerow(["Heizung & Sanitär Notdienst", "Herr Markus Brenner", "0171-4455661", "Wochenende & Feiertage 00:00 - 24:00 Uhr"])
        writer.writerow(["Elektrik & Aufzug", "Firma Elektro-Blitz GmbH", "0711-998877", "Rund um die Uhr erreichbar"])
        writer.writerow(["Schlüsseldienst Hausverwaltung", "Herr Thomas Keller", "0152-3344559", "Mo-So 06:00 - 23:00 Uhr"])

    # 3. Beispiel Word (.docx) - Interne Arbeitsanweisung & Praxis-Ablauf
    doc = docx.Document()
    doc.add_heading("Arbeitsanweisung: Rezeptbestellung & Hausbesuche", level=1)
    doc.add_paragraph("1. Folgerezepte für Dauermedikamente können telefonisch oder per Sprachassistent bestellt werden. Sie liegen am nächsten Werktag ab 10:00 Uhr an der Anmeldung bereit.")
    doc.add_paragraph("2. Für die Abholung eines Kassenrezepts muss im laufenden Quartal bereits die elektronische Gesundheitskarte (eGK) eingelesen worden sein.")
    doc.add_paragraph("3. Hausbesuche durch Dr. Weber finden dienstags und donnerstags zwischen 12:30 Uhr und 14:30 Uhr statt. Anmeldung bitte bis spätestens 11:00 Uhr.")
    doc.save(os.path.join(DOKUMENTE_ORDNER, "Praxis_Arbeitsanweisung.docx"))


class SupportAntwort(BaseModel):
    antwort_text: str
    gefundene_datei: str
    fundstelle: str
    dateityp: str
    relevanter_auszug: str


class TextAnfrage(BaseModel):
    frage: str
    typ_filter: str = "alle"


def lese_pdf(pfad: str) -> tuple[str, str]:
    reader = pypdf.PdfReader(pfad)
    teile = []
    for idx, page in enumerate(reader.pages, start=1):
        txt = (page.extract_text() or "").strip()
        if txt:
            teile.append(f"[Seite {idx}]\n{txt}")
    return "\n".join(teile), f"{len(reader.pages)} Seiten"


def lese_excel(pfad: str) -> tuple[str, str]:
    wb = openpyxl.load_workbook(pfad, data_only=True)
    teile = []
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        zeilen_txt = []
        for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            werte = [str(c).strip() if c is not None else "" for c in row]
            if any(werte):
                zeilen_txt.append(f"Zeile {row_idx}: " + " | ".join(werte))
        if zeilen_txt:
            teile.append(f"[Tabellenblatt: {sheet_name}]\n" + "\n".join(zeilen_txt))
    return "\n".join(teile), f"{len(wb.sheetnames)} Tabellenblatt/Blätter"


def lese_csv(pfad: str) -> tuple[str, str]:
    zeilen_txt = []
    with open(pfad, "r", encoding="utf-8", errors="replace") as f:
        sample = f.read(2048)
        f.seek(0)
        trenner = ";" if sample.count(";") >= sample.count(",") else ","
        reader = csv.reader(f, delimiter=trenner)
        for row_idx, row in enumerate(reader, start=1):
            if any(c.strip() for c in row):
                zeilen_txt.append(f"Zeile {row_idx}: " + " | ".join(c.strip() for c in row))
    return "\n".join(zeilen_txt), f"{len(zeilen_txt)} Zeilen"


def lese_word(pfad: str) -> tuple[str, str]:
    doc = docx.Document(pfad)
    teile = []
    for idx, p in enumerate(doc.paragraphs, start=1):
        if p.text.strip():
            teile.append(f"Absatz {idx}: {p.text.strip()}")
    for t_idx, table in enumerate(doc.tables, start=1):
        for r_idx, row in enumerate(table.rows, start=1):
            zellen = [c.text.strip().replace("\n", " ") for c in row.cells]
            if any(zellen):
                teile.append(f"Tabelle {t_idx} Zeile {r_idx}: " + " | ".join(zellen))
    return "\n".join(teile), f"{len(doc.paragraphs)} Absätze"


def lade_alle_dokumente(typ_filter: str = "alle") -> tuple[str, list[dict]]:
    """Liest automatisch alle PDF-, Excel-, CSV- und Word-Dateien aus dem Ordner aus."""
    erstelle_demo_dateien_falls_leer()
    erlaubte_endungen = (".pdf", ".xlsx", ".csv", ".docx")
    alle_pfade = sorted(
        p for p in glob.glob(os.path.join(DOKUMENTE_ORDNER, "*"))
        if p.lower().endswith(erlaubte_endungen)
    )

    gesamter_inhalt = []
    datei_liste = []

    for pfad in alle_pfade:
        dateiname = os.path.basename(pfad)
        ext = os.path.splitext(dateiname)[1].lower()

        if typ_filter != "alle":
            if typ_filter == "pdf" and ext != ".pdf":
                continue
            if typ_filter == "excel" and ext not in (".xlsx", ".csv"):
                continue
            if typ_filter == "word" and ext != ".docx":
                continue

        try:
            if ext == ".pdf":
                text, info = lese_pdf(pfad)
                typ_label = "PDF"
            elif ext == ".xlsx":
                text, info = lese_excel(pfad)
                typ_label = "Excel"
            elif ext == ".csv":
                text, info = lese_csv(pfad)
                typ_label = "CSV"
            elif ext == ".docx":
                text, info = lese_word(pfad)
                typ_label = "Word"
            else:
                continue

            datei_liste.append({"name": dateiname, "typ": typ_label, "info": info})
            gesamter_inhalt.append(f"=== DOKUMENT: {dateiname} (Typ: {typ_label}) ===\n{text}")
        except Exception as e:
            datei_liste.append({"name": dateiname, "typ": "Fehler", "info": str(e)})

    return "\n\n".join(gesamter_inhalt), datei_liste


def beantworte_support_frage(frage: str, typ_filter: str = "alle") -> dict:
    dokument_text, dateien = lade_alle_dokumente(typ_filter)
    if not dokument_text.strip():
        return {
            "status": "error",
            "text": frage,
            "answer": "Es wurden noch keine Dokumente gefunden. Bitte laden Sie PDF-, Excel-, CSV- oder Word-Dateien hoch.",
            "quelle": {}
        }

    prompt = f"""Du bist ein präziser KI-Support-Assistent für Unternehmen.
Dir liegen verschiedene Firmendokumente vor (PDF-Handbücher, Excel-Preislisten, CSV-Pläne und Word-Arbeitsanweisungen).

Dokumenten-Inhalte:
{dokument_text[:120000]}

Frage des Nutzers: "{frage}"

Aufgaben:
1. Durchsuche alle Dokumente und beantworte die Frage präzise, verständlich und freundlich in 'antwort_text'.
2. WICHTIG für 'antwort_text': Verwende KEINE Sternchen (*), Rauten (#) oder Markdown-Zeichen, damit die Sprachausgabe flüssig und natürlich vorliest.
3. Nenne in 'gefundene_datei' den exakten Dateinamen (z.B. "Preisliste_und_Lager.xlsx"), in 'fundstelle' die genaue Seite, Zeile oder den Absatz (z.B. "Zeile 2"), und in 'dateityp' das Format (PDF, Excel, CSV oder Word).
4. Kopiere in 'relevanter_auszug' die exakte Textzeile oder Passage aus dem Dokument, auf der deine Antwort basiert.
5. Falls die Information in keinem Dokument steht, sage das ehrlich und freundlich.
"""

    # Aktuelle Modelle verwenden (gemini-2.5-flash / gemini-2.5-flash-lite sind für neue Keys gesperrt -> 404)
    modelle = ["gemini-3.5-flash-lite", "gemini-3.5-flash", "gemini-2.5-pro"]
    letzter_fehler = None

    for modell_name in modelle:
        for versuch in range(2):
            try:
                response = client.models.generate_content(
                    model=modell_name,
                    contents=prompt,
                    config={
                        "response_mime_type": "application/json",
                        "response_schema": SupportAntwort,
                    },
                )
                res_json = json.loads(response.text)
                return {
                    "status": "ok",
                    "text": frage,
                    "answer": res_json.get("antwort_text", ""),
                    "quelle": {
                        "datei": res_json.get("gefundene_datei", ""),
                        "fundstelle": res_json.get("fundstelle", ""),
                        "typ": res_json.get("dateityp", ""),
                        "auszug": res_json.get("relevanter_auszug", "")
                    }
                }
            except Exception as e:
                letzter_fehler = e
                print(f"GEMINI API FEHLER ({modell_name}, Versuch {versuch+1}):", repr(e))
                if ("429" in str(e) or "503" in str(e)) and versuch == 0:
                    time.sleep(2)
                    continue
                break

    return {
        "status": "error",
        "text": frage,
        "answer": f"Entschuldigung, die KI-Server sind gerade ausgelastet ({letzter_fehler}). Bitte versuchen Sie es gleich noch einmal.",
        "quelle": {}
    }


@app.get("/", response_class=HTMLResponse)
async def serve_ui():
    with open("index.html", "r", encoding="utf-8") as f:
        return f.read()


@app.get("/dokumente")
async def get_dokumente():
    _, dateien = lade_alle_dokumente("alle")
    return {"dokumente": dateien}


@app.get("/dokument/{dateiname}")
async def get_dokument_inhalt(dateiname: str):
    pfad = os.path.join(DOKUMENTE_ORDNER, os.path.basename(dateiname))
    if not os.path.exists(pfad):
        return {"status": "error", "inhalt": "Datei nicht gefunden."}

    ext = os.path.splitext(dateiname)[1].lower()
    if ext == ".pdf":
        text, info = lese_pdf(pfad)
    elif ext == ".xlsx":
        text, info = lese_excel(pfad)
    elif ext == ".csv":
        text, info = lese_csv(pfad)
    elif ext == ".docx":
        text, info = lese_word(pfad)
    else:
        return {"status": "error", "inhalt": "Format nicht unterstützt."}

    return {"status": "ok", "dateiname": dateiname, "info": info, "inhalt": text}


@app.post("/upload")
async def upload_dokument(file: UploadFile = File(...)):
    erlaubt = (".pdf", ".xlsx", ".csv", ".docx")
    if not file.filename.lower().endswith(erlaubt):
        return {"status": "error", "message": "Bitte nur .pdf, .xlsx, .csv oder .docx Dateien hochladen."}
    ziel = os.path.join(DOKUMENTE_ORDNER, os.path.basename(file.filename))
    with open(ziel, "wb") as f:
        f.write(await file.read())
    return {"status": "ok", "message": f"{file.filename} wurde erfolgreich hinzugefügt."}


@app.post("/ask-text")
async def ask_text_endpoint(anfrage: TextAnfrage):
    return beantworte_support_frage(anfrage.frage.strip(), anfrage.typ_filter)


@app.post("/transcribe")
async def transcribe_and_answer(file: UploadFile = File(...), typ_filter: str = "alle"):
    audio_bytes = await file.read()
    recognizer = sr.Recognizer()
    with sr.AudioFile(io.BytesIO(audio_bytes)) as source:
        audio_data = recognizer.record(source)
    try:
        user_text = recognizer.recognize_google(audio_data, language="de-DE")
    except sr.UnknownValueError:
        return {
            "status": "error",
            "text": "",
            "answer": "Ich habe Sie leider nicht verstanden. Bitte drücken Sie auf den roten Knopf und sprechen Sie etwas deutlicher.",
            "quelle": {}
        }
    except sr.RequestError as e:
        return {
            "status": "error",
            "text": "",
            "answer": f"Technischer Fehler bei der Spracherkennung: {e}",
            "quelle": {}
        }
    return beantworte_support_frage(user_text, typ_filter)
