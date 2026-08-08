"""
FinancePlus App 10_07 - Streamlit
Archivio AI documentale con importazione file, ZIP e cartella locale con sottocartelle.

Compatibile con:
- Streamlit locale: lettura cartella locale tramite percorso.
- Streamlit Cloud: caricamento file multipli o ZIP.
"""

from __future__ import annotations

import csv
import hashlib
import io
import mimetypes
import os
import re
import shutil
import sqlite3
import zipfile
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Iterable, Optional

import pandas as pd
import streamlit as st

try:
    from pypdf import PdfReader
except Exception:  # pragma: no cover
    PdfReader = None

try:
    from docx import Document
except Exception:  # pragma: no cover
    Document = None

APP_NAME = "FinancePlus App 10_07"
ROOT_DIR = Path(__file__).resolve().parent
DATA_DIR = ROOT_DIR / "data"
ARCHIVE_DIR = ROOT_DIR / "archivio"
REPORT_DIR = ROOT_DIR / "reports"
DOCS_DIR = ROOT_DIR / "docs"
DB_PATH = DATA_DIR / "financeplus_app_10_07.db"

SUPPORTED_EXTENSIONS = {
    ".pdf", ".doc", ".docx", ".xls", ".xlsx", ".csv", ".txt", ".eml",
    ".msg", ".zip", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp",
}

IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp"}

TYPE_KEYWORDS = {
    "Visura": ["visura", "camerale", "rea", "registro imprese"],
    "Bilancio": ["bilancio", "stato patrimoniale", "conto economico", "nota integrativa"],
    "Centrale Rischi": ["centrale rischi", "cr", "banca d'italia", "segnalazione"],
    "Estratti Conto": ["estratto conto", "movimenti", "lista movimenti", "conto corrente"],
    "Contratti": ["contratto", "fornitura", "ordine", "preventivo", "accordo"],
    "Documenti Identita": ["carta identita", "documento identita", "patente", "passaporto", "codice fiscale"],
    "Mail": ["eml", "mail", "pec", "posta certificata"],
    "Report": ["report", "analisi", "dossier", "rating", "mcc", "phantom", "business plan"],
}


@dataclass
class ImportResult:
    original_name: str
    saved_path: str
    azienda: str
    tipologia: str
    estensione: str
    dimensione_bytes: int
    sha256: str
    esito: str
    note: str = ""


def ensure_dirs() -> None:
    for folder in (DATA_DIR, ARCHIVE_DIR, REPORT_DIR, DOCS_DIR):
        folder.mkdir(parents=True, exist_ok=True)


def db_connect() -> sqlite3.Connection:
    ensure_dirs()
    conn = sqlite3.connect(DB_PATH)
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS documenti (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            created_at TEXT NOT NULL,
            azienda TEXT NOT NULL,
            tipologia TEXT NOT NULL,
            original_name TEXT NOT NULL,
            saved_path TEXT NOT NULL,
            relative_source TEXT,
            extension TEXT,
            mime_type TEXT,
            size_bytes INTEGER,
            sha256 TEXT UNIQUE,
            testo_estratto TEXT,
            sintesi TEXT
        )
        """
    )
    conn.execute("CREATE INDEX IF NOT EXISTS idx_documenti_azienda ON documenti(azienda)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_documenti_tipologia ON documenti(tipologia)")
    conn.commit()
    return conn


def slugify(value: str, fallback: str = "SENZA_NOME") -> str:
    value = (value or "").strip().upper()
    value = value.replace("S.R.L.", "SRL").replace("S.P.A.", "SPA")
    value = re.sub(r"[^A-Z0-9_ .-]+", "", value)
    value = re.sub(r"[\s/\\]+", "_", value)
    value = re.sub(r"_+", "_", value).strip("._-")
    return value or fallback


def clean_filename(name: str) -> str:
    path = Path(name)
    stem = slugify(path.stem, fallback="DOCUMENTO")[:120]
    ext = path.suffix.lower()
    return f"{stem}{ext}"


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def classify_document(filename: str, text: str = "") -> str:
    haystack = f"{filename} {text[:5000]}".lower()
    for doc_type, keywords in TYPE_KEYWORDS.items():
        if any(k.lower() in haystack for k in keywords):
            return doc_type
    ext = Path(filename).suffix.lower()
    if ext in IMAGE_EXTENSIONS:
        return "Immagini"
    if ext == ".zip":
        return "Archivio ZIP"
    return "Altro"


def infer_company(filename: str, manual_company: str = "") -> str:
    if manual_company.strip():
        return manual_company.strip()
    name = Path(filename).stem
    name = re.sub(r"\d{1,2}[-_/]\d{1,2}[-_/]\d{2,4}", " ", name)
    name = re.sub(r"\b(visura|bilancio|report|cr|centrale|rischi|estratto|conto|documentazione|documenti|allegato)\b", " ", name, flags=re.I)
    name = re.sub(r"[_\-.]+", " ", name).strip()
    words = [w for w in name.split() if len(w) > 1]
    return " ".join(words[:4]) if words else "Cliente non riconosciuto"


def extract_text_from_pdf(data: bytes) -> str:
    if PdfReader is None:
        return ""
    try:
        reader = PdfReader(io.BytesIO(data))
        chunks = []
        for page in reader.pages[:5]:
            chunks.append(page.extract_text() or "")
        return "\n".join(chunks).strip()
    except Exception:
        return ""


def extract_text_from_docx(data: bytes) -> str:
    if Document is None:
        return ""
    try:
        document = Document(io.BytesIO(data))
        return "\n".join(p.text for p in document.paragraphs[:80]).strip()
    except Exception:
        return ""


def extract_text(filename: str, data: bytes) -> str:
    ext = Path(filename).suffix.lower()
    if ext == ".pdf":
        return extract_text_from_pdf(data)
    if ext == ".docx":
        return extract_text_from_docx(data)
    if ext in {".txt", ".csv", ".eml"}:
        for encoding in ("utf-8", "latin-1", "cp1252"):
            try:
                return data[:200_000].decode(encoding, errors="ignore")
            except Exception:
                continue
    return ""


def make_summary(filename: str, text: str, tipologia: str) -> str:
    if text.strip():
        compact = re.sub(r"\s+", " ", text).strip()
        return f"Documento {tipologia}. Anteprima testo: {compact[:450]}"
    return f"Documento {tipologia}. Anteprima testuale non disponibile; classificazione basata su nome file ed estensione."


def unique_destination(folder: Path, filename: str) -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    target = folder / clean_filename(filename)
    if not target.exists():
        return target
    stem = target.stem
    ext = target.suffix
    counter = 2
    while True:
        candidate = folder / f"{stem}_{counter}{ext}"
        if not candidate.exists():
            return candidate
        counter += 1


def save_record(
    *,
    conn: sqlite3.Connection,
    azienda: str,
    tipologia: str,
    original_name: str,
    saved_path: Path,
    relative_source: str,
    extension: str,
    mime_type: str,
    size_bytes: int,
    sha256: str,
    text: str,
    summary: str,
) -> bool:
    try:
        conn.execute(
            """
            INSERT INTO documenti
            (created_at, azienda, tipologia, original_name, saved_path, relative_source,
             extension, mime_type, size_bytes, sha256, testo_estratto, sintesi)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                datetime.now().isoformat(timespec="seconds"),
                azienda,
                tipologia,
                original_name,
                str(saved_path),
                relative_source,
                extension,
                mime_type,
                size_bytes,
                sha256,
                text[:20000],
                summary,
            ),
        )
        conn.commit()
        return True
    except sqlite3.IntegrityError:
        return False


def process_bytes(
    conn: sqlite3.Connection,
    *,
    filename: str,
    data: bytes,
    manual_company: str = "",
    relative_source: str = "",
    preserve_subfolders: bool = True,
) -> ImportResult:
    ext = Path(filename).suffix.lower()
    mime_type = mimetypes.guess_type(filename)[0] or "application/octet-stream"
    if ext not in SUPPORTED_EXTENSIONS:
        return ImportResult(filename, "", manual_company, "Non supportato", ext, len(data), "", "SALTATO", "Estensione non supportata")

    digest = sha256_bytes(data)
    existing = conn.execute("SELECT saved_path FROM documenti WHERE sha256 = ?", (digest,)).fetchone()
    if existing:
        return ImportResult(filename, existing[0], manual_company, "Duplicato", ext, len(data), digest, "DUPLICATO", "File gia presente in archivio")

    text = extract_text(filename, data)
    azienda = infer_company(filename, manual_company)
    tipologia = classify_document(filename, text)
    summary = make_summary(filename, text, tipologia)

    azienda_slug = slugify(azienda, fallback="CLIENTE_NON_RICONOSCIUTO")
    month_folder = datetime.now().strftime("%m-%Y")
    type_folder = slugify(tipologia, fallback="ALTRO")

    destination_folder = ARCHIVE_DIR / azienda_slug / month_folder / type_folder
    if preserve_subfolders and relative_source:
        rel_parent = Path(relative_source).parent
        if str(rel_parent) not in (".", ""):
            safe_parts = [slugify(part, fallback="cartella") for part in rel_parent.parts if part not in (".", "")]
            for part in safe_parts[:8]:
                destination_folder = destination_folder / part

    destination = unique_destination(destination_folder, filename)
    destination.write_bytes(data)

    inserted = save_record(
        conn=conn,
        azienda=azienda,
        tipologia=tipologia,
        original_name=filename,
        saved_path=destination,
        relative_source=relative_source,
        extension=ext,
        mime_type=mime_type,
        size_bytes=len(data),
        sha256=digest,
        text=text,
        summary=summary,
    )
    if not inserted:
        destination.unlink(missing_ok=True)
        return ImportResult(filename, "", azienda, tipologia, ext, len(data), digest, "DUPLICATO", "Hash gia registrato")

    return ImportResult(filename, str(destination), azienda, tipologia, ext, len(data), digest, "IMPORTATO", summary)


def iter_local_files(folder: Path) -> Iterable[Path]:
    for root, _, files in os.walk(folder):
        for name in files:
            path = Path(root) / name
            if path.suffix.lower() in SUPPORTED_EXTENSIONS:
                yield path


def import_local_folder(conn: sqlite3.Connection, folder: Path, manual_company: str = "") -> list[ImportResult]:
    results: list[ImportResult] = []
    for path in iter_local_files(folder):
        try:
            data = path.read_bytes()
            rel = str(path.relative_to(folder))
            results.append(process_bytes(conn, filename=path.name, data=data, manual_company=manual_company, relative_source=rel))
        except Exception as exc:
            results.append(ImportResult(path.name, "", manual_company, "Errore", path.suffix.lower(), 0, "", "ERRORE", str(exc)))
    return results


def import_zip(conn: sqlite3.Connection, zip_data: bytes, manual_company: str = "") -> list[ImportResult]:
    results: list[ImportResult] = []
    with zipfile.ZipFile(io.BytesIO(zip_data)) as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            filename = Path(info.filename).name
            if not filename:
                continue
            ext = Path(filename).suffix.lower()
            if ext not in SUPPORTED_EXTENSIONS:
                continue
            try:
                data = zf.read(info.filename)
                results.append(process_bytes(conn, filename=filename, data=data, manual_company=manual_company, relative_source=info.filename))
            except Exception as exc:
                results.append(ImportResult(filename, "", manual_company, "Errore", ext, 0, "", "ERRORE", str(exc)))
    return results


def results_to_dataframe(results: list[ImportResult]) -> pd.DataFrame:
    return pd.DataFrame([r.__dict__ for r in results]) if results else pd.DataFrame()


def export_report_csv(df: pd.DataFrame) -> Optional[Path]:
    if df.empty:
        return None
    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    path = REPORT_DIR / f"report_import_app_10_07_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
    df.to_csv(path, index=False, encoding="utf-8-sig")
    return path


def load_documents(conn: sqlite3.Connection, azienda_query: str = "", tipologia: str = "") -> pd.DataFrame:
    sql = "SELECT id, created_at, azienda, tipologia, original_name, saved_path, size_bytes, sha256, sintesi FROM documenti WHERE 1=1"
    params: list[str] = []
    if azienda_query.strip():
        sql += " AND azienda LIKE ?"
        params.append(f"%{azienda_query.strip()}%")
    if tipologia and tipologia != "Tutte":
        sql += " AND tipologia = ?"
        params.append(tipologia)
    sql += " ORDER BY created_at DESC"
    return pd.read_sql_query(sql, conn, params=params)


def stats(conn: sqlite3.Connection) -> dict[str, int]:
    docs = conn.execute("SELECT COUNT(*) FROM documenti").fetchone()[0]
    aziende = conn.execute("SELECT COUNT(DISTINCT azienda) FROM documenti").fetchone()[0]
    tipi = conn.execute("SELECT COUNT(DISTINCT tipologia) FROM documenti").fetchone()[0]
    bytes_total = conn.execute("SELECT COALESCE(SUM(size_bytes), 0) FROM documenti").fetchone()[0]
    return {"documenti": docs, "aziende": aziende, "tipologie": tipi, "mb": round(bytes_total / (1024 * 1024), 2)}


def make_archive_zip() -> bytes:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for file in ARCHIVE_DIR.rglob("*"):
            if file.is_file():
                zf.write(file, file.relative_to(ROOT_DIR))
        for file in REPORT_DIR.rglob("*.csv"):
            zf.write(file, file.relative_to(ROOT_DIR))
        if DB_PATH.exists():
            zf.write(DB_PATH, DB_PATH.relative_to(ROOT_DIR))
    buffer.seek(0)
    return buffer.read()


def render_header() -> None:
    st.markdown(
        """
        <style>
            .main-title {font-size: 2.15rem; font-weight: 800; color:#0E2A47; margin-bottom:0;}
            .subtitle {font-size:1rem; color:#4B5563; margin-top:0.2rem;}
            .metric-card {background:#FFFFFF; border:1px solid #E5E7EB; border-radius:16px; padding:16px;}
            .fp-badge {display:inline-block; padding:4px 10px; border-radius:999px; background:#F4E7D7; color:#7A3E12; font-weight:700;}
            div[data-testid="stSidebar"] {background:#0E2A47;}
            div[data-testid="stSidebar"] * {color:#FFFFFF;}
        </style>
        """,
        unsafe_allow_html=True,
    )
    st.markdown('<div class="fp-badge">FinancePlus.Tech</div>', unsafe_allow_html=True)
    st.markdown(f'<p class="main-title">{APP_NAME}</p>', unsafe_allow_html=True)
    st.markdown('<p class="subtitle">Archivio intelligente AI: importazione cartelle, sottocartelle, file, ZIP, deduplica SHA-256 e report CSV.</p>', unsafe_allow_html=True)


def page_dashboard(conn: sqlite3.Connection) -> None:
    s = stats(conn)
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Documenti", s["documenti"])
    c2.metric("Aziende", s["aziende"])
    c3.metric("Tipologie", s["tipologie"])
    c4.metric("Archivio MB", s["mb"])

    st.subheader("Ultimi documenti importati")
    df = load_documents(conn).head(20)
    if df.empty:
        st.info("Archivio vuoto. Importa file, ZIP o una cartella locale dalla sezione Importa.")
    else:
        st.dataframe(df[["created_at", "azienda", "tipologia", "original_name", "size_bytes"]], use_container_width=True, hide_index=True)

    st.subheader("Funzionalita operative")
    st.markdown(
        """
        | Area | Stato | Note |
        |---|---:|---|
        | Importa file multipli | ✅ | Compatibile con locale e cloud |
        | Importa ZIP con sottocartelle | ✅ | Mantiene la struttura interna dello ZIP |
        | Importa cartella locale + sottocartelle | ✅ | Funziona quando Streamlit gira sul PC/server locale |
        | Deduplica SHA-256 | ✅ | Evita doppioni nello stesso archivio |
        | Classificazione documentale | ✅ | Regole per visure, bilanci, CR, contratti, report, mail |
        | Report CSV | ✅ | Generazione automatica a ogni importazione |
        """
    )


def page_import(conn: sqlite3.Connection) -> None:
    st.subheader("Importa documenti")
    st.caption("Su Streamlit Cloud usa upload file/ZIP. In locale puoi indicare anche un percorso cartella del PC.")

    manual_company = st.text_input("Azienda/cliente di destinazione", placeholder="Es. BEL GARDEN EUROPE S.R.L. - lascia vuoto per tentare riconoscimento da nome file")

    tab_files, tab_zip, tab_folder = st.tabs(["File multipli", "ZIP con sottocartelle", "Cartella locale"])

    with tab_files:
        uploaded_files = st.file_uploader(
            "Carica uno o piu file",
            type=[e.replace(".", "") for e in sorted(SUPPORTED_EXTENSIONS - {".zip"})],
            accept_multiple_files=True,
        )
        if st.button("Importa file selezionati", type="primary", disabled=not uploaded_files):
            results = []
            for uf in uploaded_files:
                results.append(process_bytes(conn, filename=uf.name, data=uf.getvalue(), manual_company=manual_company, relative_source=uf.name))
            df = results_to_dataframe(results)
            report = export_report_csv(df)
            st.success(f"Importazione completata: {len(df)} elementi elaborati.")
            st.dataframe(df, use_container_width=True, hide_index=True)
            if report:
                st.download_button("Scarica report CSV", report.read_bytes(), file_name=report.name, mime="text/csv")

    with tab_zip:
        uploaded_zip = st.file_uploader("Carica uno ZIP", type=["zip"], accept_multiple_files=False)
        if st.button("Importa ZIP", type="primary", disabled=uploaded_zip is None):
            try:
                results = import_zip(conn, uploaded_zip.getvalue(), manual_company=manual_company)
                df = results_to_dataframe(results)
                report = export_report_csv(df)
                st.success(f"ZIP elaborato: {len(df)} file supportati trovati.")
                st.dataframe(df, use_container_width=True, hide_index=True)
                if report:
                    st.download_button("Scarica report CSV", report.read_bytes(), file_name=report.name, mime="text/csv")
            except zipfile.BadZipFile:
                st.error("ZIP non valido o danneggiato.")

    with tab_folder:
        folder_path = st.text_input("Percorso cartella locale", placeholder=r"C:\Users\Nome\Desktop\DocumentiCliente oppure /Users/nome/Documenti")
        st.warning("Questa funzione legge il filesystem del computer/server dove gira Streamlit. Su Streamlit Cloud non puo leggere cartelle del tuo PC.")
        if st.button("IMPORTA CARTELLA + TUTTE LE SOTTOCARTELLE", type="primary", disabled=not folder_path.strip()):
            folder = Path(folder_path).expanduser()
            if not folder.exists() or not folder.is_dir():
                st.error("Cartella non trovata. Verifica il percorso e riprova in esecuzione locale.")
            else:
                results = import_local_folder(conn, folder, manual_company=manual_company)
                df = results_to_dataframe(results)
                report = export_report_csv(df)
                st.success(f"Cartella elaborata: {len(df)} file supportati trovati nelle sottocartelle.")
                st.dataframe(df, use_container_width=True, hide_index=True)
                if report:
                    st.download_button("Scarica report CSV", report.read_bytes(), file_name=report.name, mime="text/csv")


def page_archive(conn: sqlite3.Connection) -> None:
    st.subheader("Archivio e ricerca azienda")
    query = st.text_input("Cerca azienda", placeholder="Scrivi il nome azienda, es. BEL GARDEN")
    types = ["Tutte"] + [row[0] for row in conn.execute("SELECT DISTINCT tipologia FROM documenti ORDER BY tipologia").fetchall()]
    selected_type = st.selectbox("Tipologia", types)
    df = load_documents(conn, query, selected_type)
    st.caption(f"Risultati: {len(df)}")

    if df.empty:
        st.info("Nessun documento trovato.")
        return

    st.dataframe(df[["created_at", "azienda", "tipologia", "original_name", "size_bytes", "sintesi"]], use_container_width=True, hide_index=True)

    selected_id = st.selectbox("Seleziona documento per anteprima/download", df["id"].tolist(), format_func=lambda x: df.loc[df["id"] == x, "original_name"].iloc[0])
    row = df.loc[df["id"] == selected_id].iloc[0]
    st.markdown(f"**Azienda:** {row['azienda']}  \n**Tipologia:** {row['tipologia']}  \n**File:** `{row['original_name']}`")
    st.write(row["sintesi"])
    path = Path(row["saved_path"])
    if path.exists():
        st.download_button("Scarica documento selezionato", path.read_bytes(), file_name=path.name)
    else:
        st.error("File non trovato sul filesystem dell'app.")

    st.divider()
    st.download_button("Scarica tutto archivio + report in ZIP", make_archive_zip(), file_name="FinancePlus_App_10_07_archivio_export.zip", mime="application/zip")


def page_reports(conn: sqlite3.Connection) -> None:
    st.subheader("Report CSV")
    df = load_documents(conn)
    if df.empty:
        st.info("Nessun dato disponibile per il report.")
        return
    csv_bytes = df.to_csv(index=False).encode("utf-8-sig")
    st.download_button("Scarica elenco documenti CSV", csv_bytes, file_name="elenco_documenti_app_10_07.csv", mime="text/csv")

    st.markdown("### Documenti per tipologia")
    pivot = df.groupby("tipologia").size().reset_index(name="documenti").sort_values("documenti", ascending=False)
    st.dataframe(pivot, use_container_width=True, hide_index=True)

    st.markdown("### Documenti per azienda")
    aziende = df.groupby("azienda").size().reset_index(name="documenti").sort_values("documenti", ascending=False)
    st.dataframe(aziende, use_container_width=True, hide_index=True)


def page_guide() -> None:
    st.subheader("Guida sintetica App 10_07")
    st.markdown(
        """
        **Come usarla:**

        1. Apri la sezione **Importa**.
        2. Inserisci il nome azienda se vuoi forzare l'archiviazione in una cartella cliente specifica.
        3. Carica file multipli, uno ZIP oppure indica una cartella locale.
        4. L'app classifica, evita duplicati, salva in archivio e produce report CSV.
        5. Vai in **Archivio** per cercare azienda, vedere anteprima/sintesi e scaricare file.

        **Struttura archivio:**

        `archivio / AZIENDA / MESE-ANNO / TIPOLOGIA / eventuale_sottocartella / file`
        """
    )
    guide = DOCS_DIR / "Guida_Sintesi_Illustrativa_App_10_07.pdf"
    if guide.exists():
        st.download_button("Scarica PDF sintesi illustrativa", guide.read_bytes(), file_name=guide.name, mime="application/pdf")


def require_access_password() -> bool:
    try:
        expected = st.secrets.get("ACCESS_PASSWORD", "")
    except Exception:
        expected = ""
    if not expected:
        return True
    if st.session_state.get("_access_ok"):
        return True
    st.title("🔒 Accesso protetto")
    pwd = st.text_input("Password di accesso", type="password")
    if st.button("Entra"):
        if pwd == expected:
            st.session_state["_access_ok"] = True
            st.rerun()
        else:
            st.error("Password errata.")
    return False


def main() -> None:
    st.set_page_config(page_title=APP_NAME, page_icon="📁", layout="wide")
    if not require_access_password():
        return
    ensure_dirs()
    conn = db_connect()
    render_header()

    with st.sidebar:
        st.markdown("## Menu")
        page = st.radio(
            "Sezione",
            ["Dashboard", "Importa", "Archivio", "Report", "Guida"],
            label_visibility="collapsed",
        )
        st.divider()
        st.markdown("**Cartelle progetto**")
        st.caption(f"Archivio: `{ARCHIVE_DIR.name}`")
        st.caption(f"Database: `{DB_PATH.name}`")
        st.caption(f"Report: `{REPORT_DIR.name}`")

    if page == "Dashboard":
        page_dashboard(conn)
    elif page == "Importa":
        page_import(conn)
    elif page == "Archivio":
        page_archive(conn)
    elif page == "Report":
        page_reports(conn)
    elif page == "Guida":
        page_guide()


if __name__ == "__main__":
    main()
