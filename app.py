import asyncio
import hashlib
import threading
import uuid
import base64
import re
import json
import math
import hmac
import html
import mimetypes
import random
import shutil
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import folium
import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components
from folium import plugins
from jinja2 import Template
from streamlit_folium import st_folium

SCRIPT_DIR = Path(__file__).resolve().parent

XLSX = SCRIPT_DIR / "photos14.xlsx"
PHOTOS = Path("photos")
BACKUPS = Path("photos_backups")
PHOTOS.mkdir(exist_ok=True)
COLS = ["title", "name", "city", "region", "administrative_region", "country", "date", "year", "lat", "lon", "image", "description", "source", "people", "nosv"]
DEFAULT_CENTER = [39.7137, -82.5993]  # Lancaster, Ohio (sert encore au géocodage)
WORLD_CENTER = [25, 10]               # vue planisphère à l'ouverture du site
WORLD_ZOOM = 2
IMG_TYPES = ["jpg", "jpeg", "png", "webp"]

st.set_page_config(
    page_title="History Map",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ── THÈME CLAIR / SOMBRE ──────────────────────────────────────────────────────
# Le thème choisi (bouton ☀️/🌙 en haut à droite) est lu ici, avant tout affichage.
THEME = st.session_state.get("theme", "dark")

_DARK_MAP = {
    "#ffffff": "#0e1117", "#f9fafb": "#161a22", "#f3f4f6": "#161a22", "#f1f5f9": "#161a22",
    "#1a1a1a": "#fafafa", "#1a1a2e": "#fafafa", "#666": "#9ca3af", "#6b7280": "#9ca3af",
    "#374151": "#d1d5db", "#d1d5db": "#3b4252", "#e5e7eb": "#2d3340", "#eff6ff": "#1e3a5f",
    "#9ca3af": "#6b7280", "#dcfce7": "#14532d", "#166534": "#bbf7d0", "#fef3c7": "#78350f",
    "#92400e": "#fde68a", "rgba(255,255,255,0.88)": "rgba(14,17,23,0.88)",
    "color-scheme: light": "color-scheme: dark",
}
_DARK_RE = re.compile(
    "|".join(re.escape(k) + (r"(?![0-9a-fA-F])" if k.startswith("#") else "")
             for k in sorted(_DARK_MAP, key=len, reverse=True)))


def apply_theme(s: str) -> str:
    """Thème clair : texte inchangé. Thème sombre : remplace les couleurs claires par leurs équivalents sombres."""
    if THEME != "dark":
        return s
    return _DARK_RE.sub(lambda m: _DARK_MAP[m.group(0)], s)


# Le texte du bouton bleu reste blanc dans les deux thèmes
PRIMARY_FIX = ('<style>.stButton > button[kind="primary"] p, '
               '.stButton > button[data-testid="stBaseButton-primary"] p { color: #ffffff !important; }</style>')

CSS = """
<style>
    .stApp { background-color: #ffffff !important; }
    .stApp > header { background-color: #ffffff !important; }
    [data-testid="stAppViewContainer"] { background-color: #ffffff !important; }
    [data-testid="stHeader"] { background-color: #ffffff !important; }
    section[data-testid="stMain"] { background-color: #ffffff !important; }
    .block-container { background-color: #ffffff !important; }
    p, span, label, div { color: #1a1a1a !important; }
    h1, h2, h3 { color: #1a1a1a !important; }
    .main .block-container { padding: 1rem 1.5rem; max-width: 100%; }
    #MainMenu, footer, header { visibility: hidden; }
    .app-title { font-size: 22px; font-weight: 600; color: #1a1a2e; margin-bottom: 4px; }
    .app-sub { font-size: 13px; color: #666; margin-bottom: 16px; }
    .stButton > button { background-color: #ffffff !important; color: #1a1a1a !important; border: 1px solid #d1d5db !important; }
    .stButton > button:hover { background-color: #f3f4f6 !important; }
    [data-baseweb="select"] > div { background-color: #ffffff !important; border-color: #d1d5db !important; }
    [data-baseweb="popover"] { background-color: #ffffff !important; }
    [data-baseweb="menu"] * { background-color: #ffffff !important; color: #1a1a1a !important; }
    [role="option"]:hover { background-color: #eff6ff !important; }
    hr { border-color: #e5e7eb !important; }
    /* Champs de saisie : fond blanc, texte noir */
    [data-baseweb="input"], [data-baseweb="input"] > div, [data-baseweb="base-input"],
    [data-baseweb="textarea"], [data-baseweb="textarea"] > div {
        background-color: #ffffff !important; border-color: #d1d5db !important; }
    input, textarea { background-color: #ffffff !important; color: #1a1a1a !important;
        -webkit-text-fill-color: #1a1a1a !important; caret-color: #1a1a1a !important; }
    input::placeholder, textarea::placeholder { color: #9ca3af !important; -webkit-text-fill-color: #9ca3af !important; }
    [data-testid="stNumberInput"] button { background-color: #ffffff !important; color: #1a1a1a !important; border-color: #d1d5db !important; }
    [data-testid="stFileUploaderDropzone"] { background-color: #f9fafb !important; border: 1px dashed #d1d5db !important; }
    [data-testid="stFileUploaderDropzone"] * { color: #1a1a1a !important; }
    [data-testid="stFileUploaderDropzone"] button { background-color: #ffffff !important; border: 1px solid #d1d5db !important; }
    .stButton > button[kind="primary"], .stButton > button[data-testid="stBaseButton-primary"] {
        background-color: #2563eb !important; border: 1px solid #2563eb !important; }
    .stButton > button[kind="primary"] p, .stButton > button[data-testid="stBaseButton-primary"] p { color: #ffffff !important; }
    /* Listes déroulantes : fond blanc, texte noir */
    [data-baseweb="popover"], [data-baseweb="popover"] > div, [data-baseweb="popover"] ul,
    [data-baseweb="popover"] li, [data-baseweb="popover"] [role="listbox"],
    [data-baseweb="popover"] [role="option"] { background-color: #ffffff !important; }
    [data-baseweb="popover"] *, [role="option"] * { color: #1a1a1a !important; -webkit-text-fill-color: #1a1a1a !important; }
    [data-baseweb="popover"] li:hover, [role="option"]:hover,
    [role="option"][aria-selected="true"] { background-color: #eff6ff !important; }
    [data-baseweb="select"] * { color: #1a1a1a !important; }
    iframe { color-scheme: light; background-color: #ffffff !important; }
    /* Listes déroulantes et champs : tout en blanc (flèche, liste, options), contours gris clair */
    [data-baseweb="select"], [data-baseweb="select"] div, [data-baseweb="select"] [role="button"],
    [data-baseweb="select"] input { background-color: #ffffff !important; color: #1a1a1a !important; }
    [data-baseweb="select"] > div, [data-baseweb="input"] > div, [data-baseweb="textarea"],
    [data-baseweb="base-input"] { border: 1px solid #d1d5db !important; }
    [data-baseweb="select"] > div:focus-within, [data-baseweb="input"]:focus-within,
    [data-baseweb="textarea"]:focus-within { border-color: #2563eb !important; }
    [data-baseweb="select"] svg, [data-baseweb="select"] svg path { fill: #1a1a1a !important; color: #1a1a1a !important; }
    [data-baseweb="popover"], [data-baseweb="popover"] div, [data-baseweb="popover"] ul,
    [data-baseweb="popover"] li, [data-baseweb="menu"], [data-baseweb="menu"] li,
    [data-testid="stSelectboxVirtualDropdown"], [data-testid="stSelectboxVirtualDropdown"] *,
    ul[role="listbox"], div[role="listbox"], li[role="option"] {
        background-color: #ffffff !important; color: #1a1a1a !important; -webkit-text-fill-color: #1a1a1a !important; }
    [data-baseweb="popover"] { border: 1px solid #d1d5db !important; border-radius: 8px !important;
        box-shadow: 0 4px 14px rgba(0,0,0,0.12) !important; }
    li[role="option"]:hover, li[role="option"][aria-selected="true"],
    [data-baseweb="menu"] li:hover { background-color: #eff6ff !important; }
    /* Fichiers choisis dans le champ de téléversement : fond blanc, texte noir */
    [data-testid="stFileUploader"] section, [data-testid="stFileUploader"] button,
    [data-testid^="stFileChip"], [data-testid^="stFileUploaderFile"],
    [data-testid="stFileUploaderPagination"], [data-testid="stFileUploaderDeleteBtn"] {
        background-color: #ffffff !important; color: #1a1a1a !important; }
    [data-testid^="stFileChip"], [data-testid^="stFileUploaderFile"] {
        border: 1px solid #d1d5db !important; border-radius: 8px !important; }
    [data-testid^="stFileChip"] *, [data-testid^="stFileUploaderFile"] *,
    [data-testid="stFileUploader"] small { color: #1a1a1a !important; background-color: transparent !important;
        -webkit-text-fill-color: #1a1a1a !important; }
    [data-testid^="stFileChip"] svg, [data-testid^="stFileUploaderFile"] svg,
    [data-testid="stFileUploader"] button svg { fill: #1a1a1a !important; color: #1a1a1a !important; }
    /* Blocs repliables (expander) : fond blanc, y compris ouverts, survolés ou sélectionnés */
    [data-testid="stExpander"], [data-testid="stExpander"] details,
    [data-testid="stExpander"] summary, [data-testid="stExpander"] summary:hover,
    [data-testid="stExpander"] summary:focus, [data-testid="stExpander"] summary:active,
    [data-testid="stExpander"] details[open] > summary, [data-testid="stExpanderDetails"] {
        background-color: #ffffff !important; color: #1a1a1a !important; }
    [data-testid="stExpander"] { border: 1px solid #e5e7eb !important; border-radius: 8px !important; }
    [data-testid="stExpander"] summary *, [data-testid="stExpander"] summary p { color: #1a1a1a !important; background-color: transparent !important; }
    /* Bouton plein écran des images + infobulle : fond blanc, icône noire */
    [data-testid="stElementToolbar"], [data-testid="stElementToolbar"] > div {
        background-color: #ffffff !important; border: 1px solid #d1d5db !important;
        border-radius: 8px !important; box-shadow: 0 1px 4px rgba(0,0,0,0.15) !important; }
    [data-testid="stElementToolbarButton"], [data-testid="stElementToolbar"] button,
    button[title="View fullscreen"], button[title="Fullscreen"] {
        background-color: #ffffff !important; color: #1a1a1a !important; border: none !important; }
    [data-testid="stElementToolbar"] svg, [data-testid="stElementToolbarButton"] svg,
    button[title="View fullscreen"] svg { fill: #1a1a1a !important; color: #1a1a1a !important; stroke: #1a1a1a !important; }
    [data-testid="stTooltipContent"], [data-baseweb="tooltip"], [data-baseweb="tooltip"] > div,
    div[role="tooltip"], div[role="tooltip"] > div {
        background-color: #ffffff !important; color: #1a1a1a !important;
        border: 1px solid #d1d5db !important; }
    [data-testid="stTooltipContent"] *, div[role="tooltip"] * { color: #1a1a1a !important; background-color: transparent !important; }
    /* Image en plein écran : fond blanc */
    [data-testid="stFullScreenFrame"] { background-color: #ffffff !important; }
    /* Script invisible de collage (Ctrl+V) : ne prend aucune place */
    [data-testid="stElementContainer"]:has(iframe[height="0"]) { height: 0 !important; margin: 0 !important; overflow: hidden; }
    .panel-title { font-size: 17px; font-weight: 700; color: #1a1a2e; margin: 0 0 6px 0; }
    .badge { display: inline-block; font-size: 11px; font-weight: 600; padding: 3px 10px; border-radius: 20px; margin-right: 6px; margin-bottom: 10px; }
    .badge-year { background: #dcfce7; color: #166534 !important; }
    .badge-src { background: #fef3c7; color: #92400e !important; }
    .bio-section { background: #f9fafb; border-left: 3px solid #3b82f6; border-radius: 0 8px 8px 0; padding: 12px 14px; margin-top: 14px; font-size: 13px; color: #374151; line-height: 1.5; white-space: pre-wrap; overflow-wrap: anywhere; box-sizing: border-box; }
</style>
"""
st.markdown(apply_theme(CSS) + PRIMARY_FIX, unsafe_allow_html=True)
if THEME == "dark":
    st.markdown("""
    <style>
        [data-testid="stAlert"],
        [data-testid="stAlert"] > div,
        [data-testid="stAlert"] [data-baseweb="notification"] {
            background-color: #0e1117 !important;
            color: #ffffff !important;
            border-radius: 8px !important;
        }

        [data-testid="stAlert"] * {
            color: #ffffff !important;
            background-color: transparent !important;
        }
    </style>
    """, unsafe_allow_html=True)

# Collage d'image avec Ctrl+V : une image du presse-papier est déposée dans le
# champ « photos » affiché à l'écran. Script invisible (hauteur 0), sans bouton.
components.html(
    """
    <script>
    (function () {
      const w = window.parent;
      if (w.__lancasterPasteHook) return;
      w.__lancasterPasteHook = true;
      const doc = w.document;
      doc.addEventListener("paste", function (e) {
        // Du texte dans le presse-papier (même accompagné d'une image, comme depuis Word
        // ou une page web) : collage normal, on ne touche à rien.
        const txt = e.clipboardData ? e.clipboardData.getData("text/plain") : "";
        if (txt && txt.trim()) return;
        const items = (e.clipboardData && e.clipboardData.items) || [];
        for (const it of items) {
          if (it.kind === "file" && it.type.indexOf("image/") === 0) {
            const file = it.getAsFile();
            const inputs = Array.from(doc.querySelectorAll('input[type="file"]'));
            const input = inputs[0];  // premier champ de la page = photos du lieu
            if (!file || !input) return;
            const dt = new DataTransfer();
            dt.items.add(file);
            input.files = dt.files;
            input.dispatchEvent(new Event("change", { bubbles: true }));
            e.preventDefault();
            return;
          }
        }
      });
    })();
    </script>
    """,
    height=0,
)


# ── DONNÉES ───────────────────────────────────────────────────────────────────
@st.cache_resource
def storage_lock():
    return threading.RLock()


@st.cache_data(show_spinner=False, max_entries=3)
def base_digest(path, stamp):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def stamp(path):
    return path.stat().st_mtime_ns if path.exists() else 0


def load_df():
    state = workbook_state()
    with state["lock"]:
        return state["df"]


def workbook_version():
    return workbook_state()["version"]


@st.cache_data(show_spinner=False, max_entries=3)
def _load_df_cached(path, version):
    d = pd.read_excel(path, dtype=str, keep_default_na=False, engine="openpyxl")
    for c in COLS + ["wikipedia"]:
        if c not in d: d[c] = ""
    return d


@st.cache_data(show_spinner=False, max_entries=3)
def _merged_cached(path, base_version):
    d = _load_df_cached(path, base_version)
    if "_pin_id" not in d or d["_pin_id"].eq("").any() or d["_pin_id"].duplicated().any():
        d["_pin_id"] = [f"base-{i}" for i in range(len(d))]
    for c in ["year", "lat", "lon"]: d[c] = pd.to_numeric(d[c], errors="coerce")
    for c in d.columns.difference(["year", "lat", "lon"]): d[c] = d[c].fillna("").astype(str)
    d["nosv"] = d["nosv"].map(lambda x: "1" if x in ("1", "1.0", "True", "true") else "")
    return d


def secret(name: str, default=None):
    """Lit un secret Streamlit (Settings > Secrets) ; None si absent (mode local)."""
    try:
        return st.secrets.get(name, default)
    except Exception:
        return default


def gh_enabled() -> bool:
    return bool(secret("GITHUB_TOKEN") and secret("GITHUB_REPO"))


def gh_put(repo_path: str, data: bytes, message: str) -> None:
    """Crée ou met à jour un fichier du dépôt GitHub (il survit ainsi aux redémarrages de Streamlit Cloud)."""
    repo, branch = secret("GITHUB_REPO"), secret("GITHUB_BRANCH", "main")
    url = f"https://api.github.com/repos/{repo}/contents/{repo_path}"
    headers = {"Authorization": f"Bearer {secret('GITHUB_TOKEN')}",
               "Accept": "application/vnd.github+json"}
    payload = {"message": message, "branch": branch,
               "content": base64.b64encode(data).decode()}
    r = requests.get(url, headers=headers, params={"ref": branch}, timeout=30)
    if r.status_code == 200:
        payload["sha"] = r.json()["sha"]
    r = requests.put(url, headers=headers, json=payload, timeout=90)
    r.raise_for_status()


def gh_sync(repo_path: str, local: Path, message: str) -> None:
    """Envoie un fichier local vers GitHub si le stockage en ligne est configuré."""
    if not gh_enabled():
        return
    try:
        gh_put(repo_path, local.read_bytes(), message)
        st.session_state["sync_error"] = None
    except Exception as e:  # on garde l'enregistrement local et on prévient
        st.session_state["sync_error"] = f"GitHub: {type(e).__name__}: {e}"


def can_edit() -> bool:
    """Ajouter des pins et des photos, compléter les champs vides : ouvert à tous."""
    return True


def can_modify() -> bool:
    """Modifier un texte déjà rempli (titre/description du pin, nom/crédit/description d'une photo) et
    supprimer un pin ou une photo : uniquement avec le mot de passe éditeur (secret EDIT_PASSWORD).
    Sans ce secret, personne ne le peut."""
    return bool(secret("EDIT_PASSWORD")) and bool(st.session_state.get("is_editor"))


def merge_field(old: str, new: str) -> str:
    """Un champ déjà rempli garde sa valeur, sauf pour l'éditeur (mot de passe) qui peut la remplacer."""
    return new.strip() if can_modify() else (old.strip() or new.strip())


def check_password():
    pw = st.session_state.get("pw_box") or ""
    if hmac.compare_digest(pw.encode(), str(secret("EDIT_PASSWORD", "")).encode()):
        st.session_state["is_editor"] = True
        st.session_state["pw_wrong"] = False
    else:
        st.session_state["pw_wrong"] = bool(pw)


def git_blob(data):
    return hashlib.sha1(f"blob {len(data)}\0".encode() + data).hexdigest()


def remote_file(name, config, data=None, expected=None, delete=False):
    token, repo, branch = config
    if not token or not repo: return None
    url = f"https://api.github.com/repos/{repo}/contents/{name}"
    headers = {"Authorization": f"Bearer {token}", "Accept": "application/vnd.github+json"}
    r = requests.get(url, headers=headers, params={"ref": branch}, timeout=30)
    if r.status_code != 404: r.raise_for_status()
    info = r.json() if r.ok else None
    sha = info["sha"] if info else None
    if data is None and not delete: return info
    if data is not None and sha == git_blob(data): return sha
    if sha != expected: raise RuntimeError(f"GitHub conflict: {name} changed externally.")
    payload = {"message": f"History Map: {name}", "branch": branch}
    if sha: payload["sha"] = sha
    if delete:
        if not sha: return None
        r = requests.delete(url, headers=headers, json=payload, timeout=90)
    else:
        payload["content"] = base64.b64encode(data).decode()
        r = requests.put(url, headers=headers, json=payload, timeout=180)
    r.raise_for_status()
    return None if delete else git_blob(data)


def write_workbook(d):
    BACKUPS.mkdir(exist_ok=True)
    shutil.copy2(XLSX, BACKUPS / f"{XLSX.stem}_{time.time_ns()}.xlsx")
    for f in sorted(BACKUPS.glob(f"{XLSX.stem}_*.xlsx"))[:-5]: f.unlink(missing_ok=True)
    tmp = XLSX.with_name(f".{XLSX.stem}_{time.time_ns()}.xlsx")
    try:
        # Preserve other worksheets; replace only the first (data) sheet.
        shutil.copy2(XLSX, tmp)
        with pd.ExcelWriter(tmp, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            sheet = writer.book.sheetnames[0]
            d.to_excel(writer, index=False, sheet_name=sheet)
            ws = writer.sheets[sheet]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    if cell.data_type == "f": cell.data_type = "s"
        tmp.replace(XLSX)
    finally:
        tmp.unlink(missing_ok=True)

UPDATE = SCRIPT_DIR / "update.xlsx"


def clean_rows(d):
    d = d.copy().fillna("")
    return d.astype(str)


def changes_between(base, current):
    old = clean_rows(base).set_index("_pin_id")
    new = clean_rows(current).set_index("_pin_id")
    cols = list(new.columns.union(old.columns, sort=False))
    old = old.reindex(columns=cols, fill_value="")
    new = new.reindex(columns=cols, fill_value="")
    common = new.index.intersection(old.index)
    changed = common[(new.loc[common] != old.loc[common]).any(axis=1)]
    ids = new.index[~new.index.isin(old.index) | new.index.isin(changed)]
    delta = new.loc[ids].reset_index()
    delta["_deleted"] = "0"
    removed = old.loc[old.index.difference(new.index)].reset_index()
    removed["_deleted"] = "1"
    return pd.concat([delta, removed], ignore_index=True)


def apply_changes(base, delta):
    d = clean_rows(base).set_index("_pin_id")
    for _, row in delta.iterrows():
        pid = row["_pin_id"]
        if row["_deleted"] == "1":
            d = d.drop(index=pid, errors="ignore")
        else:
            for col in row.index.difference(["_pin_id", "_deleted"]):
                if col not in d: d[col] = ""
                d.loc[pid, col] = row[col]
    d = d.reset_index().fillna("")
    for c in ["year", "lat", "lon"]: d[c] = pd.to_numeric(d[c], errors="coerce")
    return d


def journal_bytes(delta, base_sha, target_sha=""):
    import io
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        delta.to_excel(writer, sheet_name="Updates", index=False)
        pd.DataFrame([{"base_sha": base_sha, "target_sha": target_sha, "base_file": XLSX.name}]).to_excel(writer, sheet_name="Metadata", index=False)
        for ws in writer.book.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.data_type == "f": cell.data_type = "s"
    return out.getvalue()


def persist_journal(state, delta, target=""):
    data = journal_bytes(delta, state["expected"], target)
    tmp = UPDATE.with_suffix(".tmp")
    tmp.write_bytes(data)
    tmp.replace(UPDATE)
    state["journal_sha"] = remote_file(UPDATE.name, state["config"], data, state["journal_sha"])


@st.cache_resource
def workbook_state():
    config = (secret("GITHUB_TOKEN"), secret("GITHUB_REPO"), secret("GITHUB_BRANCH", "main"))
    if XLSX.with_suffix(".queued.pkl").exists() or XLSX.with_suffix(".pending.json").exists():
        raise RuntimeError("Previous version has pending saves. Finish those before switching to manual sync.")
    base = _merged_cached(str(XLSX), stamp(XLSX))
    expected = git_blob(XLSX.read_bytes())
    info = remote_file(UPDATE.name, config)
    if info:
        if info.get("encoding") == "base64":
            UPDATE.write_bytes(base64.b64decode(info["content"]))
        else:
            r = requests.get(info["download_url"], headers={"Authorization": f"Bearer {config[0]}"}, timeout=60)
            r.raise_for_status(); UPDATE.write_bytes(r.content)
    delta = pd.DataFrame()
    target = ""
    if UPDATE.exists():
        meta = pd.read_excel(UPDATE, sheet_name="Metadata", dtype=str, keep_default_na=False).iloc[0]
        if meta["base_file"] != XLSX.name or expected not in (meta["base_sha"], meta["target_sha"]):
            raise RuntimeError("update.xlsx belongs to another base version. Restore the original workbook before syncing.")
        delta = pd.read_excel(UPDATE, sheet_name="Updates", dtype=str, keep_default_na=False)
        target = meta["target_sha"]
    d = apply_changes(base, delta) if len(delta) and expected != target else base.copy()
    return {"lock": threading.RLock(), "df": d, "base": base, "version": 0,
            "dirty": UPDATE.exists(), "running": False, "error": None, "saved": False,
            "expected": expected, "delta": delta, "target": target,
            "journal_sha": info["sha"] if info else None, "config": config}


def workbook_worker(state):
    try:
        with state["lock"]:
            d = state["df"].copy()
            expected = state["expected"]
        github_filename = "photos14.xlsx"
        if github_filename != XLSX.name: raise RuntimeError("Workbook names must match")
        # Build candidate separately; keep original intact until GitHub confirms.
        candidate = XLSX.with_name(".sync_candidate.xlsx")
        if state["target"] and candidate.exists() and git_blob(candidate.read_bytes()) == state["target"]:
            pass
        elif state["target"] == expected:
            shutil.copy2(XLSX, candidate)
        else:
            shutil.copy2(XLSX, candidate)
            with pd.ExcelWriter(candidate, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                sheet = writer.book.sheetnames[0]
                d.to_excel(writer, index=False, sheet_name=sheet)
                ws = writer.sheets[sheet]; ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
                for row in ws.iter_rows():
                    for cell in row:
                        if cell.data_type == "f": cell.data_type = "s"
        data = candidate.read_bytes(); target = git_blob(data)
        with state["lock"]:
            persist_journal(state, state["delta"], target)
            state["target"] = target
        remote_file(github_filename, state["config"], data, expected)
        with state["lock"]:
            BACKUPS.mkdir(exist_ok=True)
            shutil.copy2(XLSX, BACKUPS / f"{XLSX.stem}_{time.time_ns()}.xlsx")
            for f in sorted(BACKUPS.glob(f"{XLSX.stem}_*.xlsx"))[:-5]: f.unlink(missing_ok=True)
            candidate.replace(XLSX)
            state["expected"] = target
            state["base"] = d.copy()
            remote_file(UPDATE.name, state["config"], expected=state["journal_sha"], delete=True)
            UPDATE.unlink(missing_ok=True)
            state.update(delta=pd.DataFrame(), target="", journal_sha=None, dirty=False, saved=True)
    except Exception as e:
        with state["lock"]: state["error"] = str(e)
    finally:
        with state["lock"]: state["running"] = False


def start_workbook_worker(state):
    with state["lock"]:
        if state["running"] or not state["dirty"]: return
        state["running"] = True; state["error"] = None
        threading.Thread(target=workbook_worker, args=(state,), daemon=True).start()


def save_df(d, changed=None, deleted=None):
    state = workbook_state()
    with state["lock"]:
        if state["running"] or state["target"]:
            st.error("Finish the current synchronization before editing again."); st.stop()
        if state["version"] != ss.get("loaded_base_stamp"):
            st.error("Data changed in another session. Refresh and retry."); st.stop()
        d = d.copy()
        missing = d["_pin_id"].isna() | d["_pin_id"].eq("")
        for i in d.index[missing]: d.at[i, "_pin_id"] = f"new-{uuid.uuid4().hex}"
        if changed is None and deleted is None:
            delta = changes_between(state["base"], d)
        else:
            rows = d.loc[changed or []].copy().fillna("").astype(str)
            rows["_deleted"] = "0"
            if deleted is not None:
                gone = state["df"].loc[[deleted]].copy().fillna("").astype(str)
                gone["_deleted"] = "1"
                rows = pd.concat([rows, gone], ignore_index=True)
            for col in rows:
                if rows[col].str.len().gt(32767).any():
                    st.error(f"Excel text too long: {col}"); st.stop()
            old = state["delta"]
            if len(old): old = old.loc[~old["_pin_id"].isin(rows["_pin_id"])]
            delta = pd.concat([old, rows], ignore_index=True)
        try:
            persist_journal(state, delta)
        except Exception as e:
            st.error(f"Journal saved locally but GitHub failed: {e}. Retry Save before leaving."); st.stop()
        # Keep existing indexes for a date-only edit; invalidate combined filters.
        date_only = False
        if changed and deleted is None and len(d) == len(state["df"]):
            before = state["df"].loc[changed].drop(columns=["date"])
            after = d.loc[changed].drop(columns=["date"])
            date_only = before.equals(after)
        state.update(df=d, delta=delta, dirty=True, saved=False, error=None)
        state["version"] += 1
        if date_only:
            version = state["version"]
            if ss.get("search_version") == version - 1:
                if ss.get("date_index") is not None:
                    for i in changed:
                        ss.date_index.at[i] = creation_year(d.at[i, "date"])
                ss.combined_cache.clear()
                ss.search_version = version
            if ss.get("tips_version") == version - 1:
                ss.tips_version = version


def date_key(name: str):
    """Année (et mois éventuel) trouvés dans le nom de la photo, ex. « … (1904 12) » -> (1904, 12)."""
    m = re.search(r"(?<!\d)(1[5-9]\d{2}|20\d{2})(?!\d)(?:[\s/.\-]+(\d{1,2})(?!\d))?", name or "")
    if not m:
        return (9999, 0)  # sans date : à la fin
    month = int(m.group(2)) if m.group(2) and 1 <= int(m.group(2)) <= 12 else 0
    return (int(m.group(1)), month)


def sort_entries(entries) -> list:
    """Tri croissant par date du nom (tri stable : l'ordre d'ajout départage)."""
    return sorted(entries, key=lambda e: date_key(e[1]))


def photo_entries(value) -> list:
    return sort_entries(parse_entries(value))


def people_entries(value) -> list:
    """Personnes : même format chemin::nom, ordre d'ajout conservé."""
    return parse_entries(value)


def parse_entries(value) -> list:
    """Colonne « image » : photos séparées par « ; », chacune au format chemin::nom::source::description."""
    out = []
    for item in str(value or "").split(";"):
        item = item.strip()
        if not item:
            continue
        path, _, rest = item.partition("::")
        name, _, rest = rest.partition("::")
        source, _, desc = rest.partition("::")
        out.append((path.strip(), name.strip(), source.strip(), desc.strip()))
    return out


def photo_list(value) -> list:
    return [e[0] for e in photo_entries(value)]


def encode_entries(entries) -> str:
    # « ; » et « :: » servent de séparateurs : on les neutralise dans les textes saisis
    clean = lambda n: " ".join(str(n or "").replace(";", ",").replace("::", ":").split()).strip(":").strip()
    out = []
    for e in entries:
        p, n = e[0], clean(e[1])
        src = clean(e[2]) if len(e) > 2 else ""
        desc = clean(e[3]) if len(e) > 3 else ""
        parts = [p, n, src, desc]
        while len(parts) > 1 and not parts[-1]:  # n'écrit que les champs utiles
            parts.pop()
        out.append("::".join(parts))
    return ";".join(out)


def photo_name_inputs(files, prefix: str, with_source: bool = True) -> list:
    """Champs « nom » (et « source ») par fichier ajouté. Renvoie une liste de (nom, source)."""
    out = []
    for i, f in enumerate(files or []):
        n = st.text_input(
            f"{t('Nom de la photo', 'Photo name')} — {f.name}",
            value=Path(f.name).stem,
            key=f"{prefix}_{i}_{f.name}",
        )
        sr = ""
        if with_source:
            sr = st.text_input(
                t("Source / crédit", "Source / credit"),
                placeholder=t("ex. Ohio Memory, domaine public", "e.g. Ohio Memory, public domain"),
                key=f"{prefix}s_{i}_{f.name}",
            )
        ds = st.text_area(
            t("Description de la photo", "Photo description"),
            placeholder=t("ex. Vue vers l'ouest depuis High St., vers 1910", "e.g. Looking west from High St., around 1910"),
            height=90,
            key=f"{prefix}d_{i}_{f.name}",
        )
        out.append((n, sr, ds))
    return out


def save_photo(f) -> str:
    """Enregistre un fichier téléversé dans photos/ et renvoie son chemin."""
    from io import BytesIO
    from PIL import Image

    raw = bytes(f.getbuffer())
    name = time.time_ns()
    try:  # réduit les très grosses images (2400 px max, JPEG) pour garder le dépôt léger
        with Image.open(BytesIO(raw)) as im:
            im.load()
            if max(im.size) > 2400:
                im.thumbnail((2400, 2400), Image.LANCZOS)
            if im.mode not in ("RGB", "L"):
                bg = Image.new("RGB", im.size, (255, 255, 255))
                rgba = im.convert("RGBA")
                bg.paste(rgba, mask=rgba.split()[-1])
                im = bg
            buf = BytesIO()
            im.save(buf, format="JPEG", quality=88, optimize=True)
        raw, ext = buf.getvalue(), ".jpg"
    except Exception:
        ext = Path(f.name).suffix.lower() or ".png"
    dest = PHOTOS / f"{name}{ext}"
    dest.write_bytes(raw)
    gh_sync(dest.as_posix(), dest, "Add photo from the app")
    if st.session_state.get("sync_error"):
        st.error(st.session_state["sync_error"])
        st.stop()
    return dest.as_posix()  # toujours des « / » (compatible Windows et Linux)


def resolve_photo(path_or_url: str):
    """Retrouve le fichier image, que l'app tourne sous Windows ou sous Linux (Streamlit Cloud).

    Accepte « photos\\123.png » (ancien format Windows), cherche à côté du script ET dans le
    dossier de travail, et ignore les différences de majuscules dans le nom du fichier.
    """
    if not isinstance(path_or_url, str) or not path_or_url.strip():
        return None
    rel = Path(path_or_url.strip().replace("\\", "/"))
    for cand in (rel, SCRIPT_DIR / rel):
        if cand.is_file():
            return cand
    # même nom de fichier dans les dossiers photos/ connus (insensible à la casse)
    for folder in (PHOTOS, SCRIPT_DIR / "photos"):
        if not folder.is_dir():
            continue
        exact = folder / rel.name
        if exact.is_file():
            return exact
        for f in folder.iterdir():
            if f.is_file() and f.name.lower() == rel.name.lower():
                return f
    return None


def photo_ok(path_or_url: str) -> bool:
    return path_or_url.startswith("http") or resolve_photo(path_or_url) is not None


@st.cache_data(show_spinner=False, max_entries=200)
def _encode_image(path_str: str, mtime: float) -> str:
    """Image réduite (1800 px max, JPEG) en data-URI : bien plus légère à envoyer au navigateur.
    Le résultat est mis en cache, donc chaque photo n'est traitée qu'une fois."""
    from io import BytesIO
    from PIL import Image

    p = Path(path_str)
    try:
        with Image.open(p) as im:
            im.load()
            if max(im.size) > 1800:
                im.thumbnail((1800, 1800), Image.LANCZOS)
            if im.mode not in ("RGB", "L"):
                bg = Image.new("RGB", im.size, (255, 255, 255))
                rgba = im.convert("RGBA")
                bg.paste(rgba, mask=rgba.split()[-1])
                im = bg
            buf = BytesIO()
            im.save(buf, format="JPEG", quality=82, optimize=True)
        return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode()
    except Exception:  # format inattendu : on renvoie le fichier tel quel
        mime = mimetypes.guess_type(p.name)[0] or "image/jpeg"
        return f"data:{mime};base64,{base64.b64encode(p.read_bytes()).decode()}"


def image_src(path_or_url):
    """URL telle quelle, ou fichier local converti en base64."""
    if not isinstance(path_or_url, str) or not path_or_url.strip():
        return None
    if path_or_url.startswith("http"):
        return path_or_url
    p = resolve_photo(path_or_url)
    if p is None:
        return None
    return _encode_image(str(p), p.stat().st_mtime)


# Lecture vocale MP3 à la demande, avec la voix unique de Vivienne.
@st.cache_data(show_spinner=False, ttl=3600, max_entries=64)
def vivienne_audio(text):
    import edge_tts
    async def generate():
        data = bytearray()
        async for chunk in edge_tts.Communicate(
            text, "fr-FR-VivienneMultilingualNeural", rate="+0%", pitch="+0Hz"
        ).stream():
            if chunk["type"] == "audio":
                data.extend(chunk["data"])
        if not data:
            raise ValueError("Audio vide")
        return bytes(data)
    with ThreadPoolExecutor(max_workers=1) as pool:
        return pool.submit(lambda: asyncio.run(generate())).result()


def creation_badge(year):
    if not year:
        return ""
    return ('<span style="display:inline-flex;align-items:center;justify-content:center;'
            'box-sizing:border-box;min-width:64px;height:30px;margin-left:0;'
            'border:1px solid #d1d5db;border-radius:8px;color:#1a1a1a;'
            'font:13px sans-serif;vertical-align:middle;">' + html.escape(str(year)) + '</span>')


def listen_html(text, year="", wiki="", wiki_label="Read on Wikipedia", coords=""):
    gps = (f'<span style="margin-left:12px;font:13px sans-serif;color:{"white" if THEME == "dark" else "black"};user-select:text;flex-shrink:0;">{html.escape(coords)}</span>') if coords else ""
    badge = creation_badge(year)
    link = (f'<a style="margin-left:12px;color:#6195ff;font:14px sans-serif;" '
            f'href="{html.escape(wiki, quote=True)}" target="_blank" rel="noopener noreferrer">'
            f'📖 {html.escape(wiki_label)}</a>') if wiki else ""
    return ('<div style="display:flex;align-items:center;flex-wrap:wrap;white-space:nowrap;">'
            + badge + link + gps + '</div>')


def carousel_html(entries, start: int = 0, img_h: int = 380) -> str:
    """Photo avec flèches ◀ ▶ superposées, nom au-dessus, compteur en bas (100 % côté navigateur)."""
    items = []
    for e in entries:
        src = image_src(e[0])
        if src:
            items.append({"src": src, "name": e[1], "source": e[2] if len(e) > 2 else "",
                          "desc": e[3] if len(e) > 3 else "",
                          "audio": e[3] if len(e) > 3 else ""})
    data = json.dumps(items).replace("</", "<\\/")
    return f"""
<style>
  html, body {{ margin:0; padding:0; background:#ffffff; font-family: "Source Sans Pro", sans-serif; }}
  #name {{ font-size:14px; font-weight:600; color:#1a1a2e; line-height:20px; min-height:20px;
           padding:2px 0; white-space:normal; overflow-wrap:anywhere; }}
  #wrap {{ position:relative; height:{img_h}px; background:#f3f4f6; border-radius:8px; overflow:hidden; }}
  #pic {{ width:100%; height:100%; object-fit:contain; display:block; }}
  .arrow {{ position:absolute; top:50%; transform:translateY(-50%); width:42px; height:42px;
            border-radius:50%; border:1px solid #d1d5db; background:rgba(255,255,255,0.88);
            color:#1a1a1a; font-size:18px; cursor:pointer; display:flex; align-items:center;
            justify-content:center; box-shadow:0 1px 5px rgba(0,0,0,0.25); padding:0; }}
  .arrow:hover {{ background:#ffffff; }}
  #prev {{ left:10px; }} #next {{ right:10px; }}
  #full {{ position:absolute; top:10px; right:10px; width:36px; height:36px; border-radius:8px;
           border:1px solid #d1d5db; background:rgba(255,255,255,0.88); color:#1a1a1a; font-size:18px;
           cursor:pointer; display:flex; align-items:center; justify-content:center; padding:0;
           box-shadow:0 1px 5px rgba(0,0,0,0.25); }}
  #full:hover {{ background:#ffffff; }}
  #pic {{ cursor:zoom-in; }}
  #box:fullscreen {{ background:#ffffff; padding:12px; box-sizing:border-box; }}
  #box:fullscreen #wrap {{ height:calc(100vh - 240px); }}
  #box:fullscreen #name {{ font-size:18px; line-height:26px; min-height:32px; }}
  #box:fullscreen #pic {{ cursor:zoom-out; }}
  #source {{ font-size:12px; color:#6b7280; line-height:18px; min-height:22px; margin-top:4px;
             white-space:normal; overflow-wrap:anywhere; }}
  #box:fullscreen #source {{ font-size:14px; }}
  #desc {{ font-size:13px; color:#374151; line-height:1.5; margin-top:6px; white-space:pre-wrap; overflow-wrap:anywhere; }}
  #box:fullscreen #desc {{ font-size:16px; }}
  #count {{ position:absolute; bottom:10px; left:50%; transform:translateX(-50%); font-size:12px;
            background:rgba(255,255,255,0.88); color:#1a1a1a; border:1px solid #d1d5db;
            border-radius:12px; padding:2px 10px; }}
</style>
<div id="box">
<div id="name"></div>
<div id="wrap">
  <img id="pic" alt="">
  <button id="full" title="Plein écran">&#9974;</button>
  <button class="arrow" id="prev" title="Précédent">&#10094;</button>
  <button class="arrow" id="next" title="Suivant">&#10095;</button>
  <div id="count"></div>
</div>
<div id="source"></div>
<div id="desc"></div>
</div>
<script>
  const items = {data};
  let i = {max(0, start)};
  if (i >= items.length) i = 0;
  const pic = document.getElementById("pic"), nm = document.getElementById("name"),
        ct = document.getElementById("count"), pv = document.getElementById("prev"),
        nx = document.getElementById("next");
  function show() {{
    if (!items.length) {{ return; }}
    pic.src = items[i].src;
    nm.textContent = items[i].name || "";
    document.getElementById("source").textContent = items[i].source ? "📚 " + items[i].source : "";
    const desc = document.getElementById("desc");
    desc.hidden = !(items[i].desc || "").trim();
    desc.textContent = items[i].desc || "";
    ct.textContent = (i + 1) + " / " + items.length;
  }}
  function go(d) {{ i = (i + d + items.length) % items.length; show(); }}
  pv.onclick = () => go(-1); nx.onclick = () => go(1);
  document.addEventListener("keydown", e => {{ if (e.key === "ArrowLeft") go(-1); if (e.key === "ArrowRight") go(1); }});
  const box = document.getElementById("box"), fb = document.getElementById("full");
  async function toggleFull() {{
    if (document.fullscreenElement) {{ document.exitFullscreen(); return; }}
    try {{ await box.requestFullscreen(); }}
    catch (err) {{
      // plein écran refusé par le navigateur : ouvre l'image dans un nouvel onglet
      try {{
        const blob = await (await fetch(items[i].src)).blob();
        window.open(URL.createObjectURL(blob), "_blank");
      }} catch (e2) {{}}
    }}
  }}
  fb.onclick = toggleFull; pic.onclick = toggleFull;
  if (items.length < 2) {{ pv.style.display = nx.style.display = ct.style.display = "none"; }}
  if (!items.length) {{ document.getElementById("wrap").innerHTML = '<div style="height:100%;display:flex;align-items:center;justify-content:center;font-size:48px;">🏛️</div>'; }}
  show();
  function resizeFrame() {{
    const frame = window.frameElement;
    if (!frame || document.fullscreenElement) return;
    const height = Math.ceil(box.getBoundingClientRect().height + 8);
    // Streamlit fixe aussi la hauteur du conteneur parent du composant.
    frame.style.setProperty("height", height + "px", "important");
    const container = frame.closest('[data-testid="stElementContainer"]');
    if (container) {{
      container.style.setProperty("height", height + "px", "important");
      container.style.setProperty("min-height", height + "px", "important");
      container.style.setProperty("max-height", "none", "important");
    }}
  }}
  new ResizeObserver(resizeFrame).observe(box);
  document.addEventListener("fullscreenchange", resizeFrame);
  resizeFrame();
</script>
"""


def carousel_height(entries, img_h: int = 380) -> int:
    """Hauteur du cadre du carrousel : tient compte des noms / crédits longs qui passent à la ligne
    et de la zone de description (le cadre d'un composant HTML a une hauteur fixe)."""
    nb = lambda txt, per: max(1, math.ceil(len(txt or "") / per))  # nombre de lignes estimé
    name_lines = max([nb(e[1], 55) for e in entries] or [1])
    src_lines = max([nb(e[2], 75) if len(e) > 2 else 1 for e in entries] or [1])
    has_desc = any(len(e) > 3 and e[3] for e in entries)
    return 24 + (name_lines - 1) * 20 + img_h + 30 + (src_lines - 1) * 18 + (136 if has_desc else 0)


def no_street_view_box() -> str:
    return (
        '<div style="width:100%;height:380px;box-sizing:border-box;border-radius:8px;background:#f1f5f9;'
        'border:1px solid #e5e7eb;display:flex;flex-direction:column;align-items:center;'
        'justify-content:center;gap:6px;">'
        '<div style="font-size:48px;">🛣️</div>'
        '<div style="font-size:14px;color:#6b7280;">No street view</div></div>'
    )


def street_view_embed(lat: float, lon: float) -> str:
    return f"""
    <style>html, body {{ margin:0; padding:0; overflow:hidden; }}</style>
    <iframe width="100%" height="380" frameborder="0"
        style="display:block; width:100%; height:380px !important; min-height:380px; border-radius:8px; border:none;"
        src="https://www.google.com/maps?q=&layer=c&cbll={lat},{lon}&cbp=12,0,0,0,0&output=svembed"
        allowfullscreen>
    </iframe>
    """


# ── SESSION STATE ─────────────────────────────────────────────────────────────
ss = st.session_state
ss.setdefault("selected", None)      # index de la ligne sélectionnée
ss.setdefault("new_pin", None)       # {"lat":…, "lng":…} en attente de formulaire
ss.setdefault("map_center", WORLD_CENTER)   # à l'ouverture : planisphère
ss.setdefault("map_zoom", WORLD_ZOOM)
ss.setdefault("map_v", 0)            # change la clé de la carte pour réinitialiser ses clics
ss.setdefault("address_msg", None)   # (niveau, texte) affiché sous la barre d'adresse
ss.setdefault("editing", False)      # mode modification du pin sélectionné
ss.setdefault("moving", False)
ss.setdefault("lang", "en")
ss.setdefault("is_editor", False)
ss.setdefault("sync_error", None)
ss.setdefault("text_hits", [])       # résultats de la recherche dans les textes
ss.setdefault("text_msg", None)
ss.setdefault("text_q", "")
ss.setdefault("date_q", "")
ss.setdefault("move_to", None)       # {"lat":…, "lng":…} : nouvel emplacement choisi, en attente de confirmation


def t(fr: str, en: str) -> str:
    return en if ss.lang == "en" else fr


EN_STYLES = {
    "🌍 OpenStreetMap": "🌍 OpenStreetMap",
    "🛰️ Satellite + rues": "🛰️ Satellite + streets",
    "🗺️ Satellite + OpenStreetMap": "🗺️ Satellite + OpenStreetMap",
}       # mode déplacement : le prochain clic sur la carte repositionne le pin

# Réinitialise la barre de recherche (doit se faire avant de la créer)
if ss.pop("reset_search", False):
    ss.pop("search_box", None)

with workbook_state()["lock"]:
    df = load_df()
    ss.loaded_base_stamp = workbook_version()
    previous_ids = ss.get("loaded_pin_ids")
    if ss.get("loaded_workbook") != str(XLSX):
        previous_ids = []
    ss.loaded_workbook = str(XLSX)
    current_ids = ss.get("loaded_pin_ids") if ss.get("ids_version") == ss.loaded_base_stamp and previous_ids is not None else df["_pin_id"].tolist()
    ss.ids_version = ss.loaded_base_stamp
    if previous_ids is not None and previous_ids != current_ids:
        ss.selected = None
        ss.editing = False
        ss.moving = False
        ss.map_v += 1
    ss.loaded_pin_ids = current_ids


# ── DATE DE LA DERNIÈRE PHOTO AJOUTÉE ─────────────────────────────────────────
def last_photo_added():
    """Date/heure de la dernière photo ajoutée, lue dans le nom du fichier (time.time_ns)."""
    best = 0
    for v in df.loc[df["image"].ne(""), "image"]:
        for e in parse_entries(v):
            stem = Path(e[0].replace("\\", "/")).stem
            if stem.isdigit() and len(stem) >= 18:  # horodatage en nanosecondes
                best = max(best, int(stem))
    if not best:
        return None
    try:
        return datetime.fromtimestamp(best / 1e9, tz=ZoneInfo("Europe/Malta"))
    except Exception:
        return datetime.fromtimestamp(best / 1e9)


def fmt_dt(dt) -> str:
    return dt.strftime("%d/%m/%Y à %Hh%M") if ss.lang == "fr" else dt.strftime("%b %d, %Y at %I:%M %p")


# ── TRADUCTION AUTOMATIQUE (interface en français) ────────────────────────────
# Les titres et descriptions saisis par les visiteurs sont traduits à l'affichage seulement :
# les données enregistrées ne changent jamais. Service : Google Translate (accès public, sans clé).
# En cas d'échec (service bloqué, réseau), le texte d'origine est affiché.
TR_HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; historymap-lancaster-ohio/1.0)"}
_TR_CACHE: dict = ss.setdefault("translation_cache", {})  # (texte, langue) -> traduction ; partagé entre visiteurs tant que l'appli tourne


def _tr_pieces(text: str, max_len: int = 3500) -> list:
    """Coupe un long texte en morceaux acceptés par le service, en fin de phrase."""
    if len(text) <= max_len:
        return [text]
    pieces, cur = [], ""
    for part in re.split(r"(?<=[.!?\n]) +", text):
        if len(cur) + len(part) + 1 > max_len and cur:
            pieces.append(cur)
            cur = part
        else:
            cur = (cur + " " + part).strip()
    if cur:
        pieces.append(cur)
    return pieces


def _tr_call(text: str, target: str) -> str:
    resp = requests.post(
        "https://translate.googleapis.com/translate_a/single",
        params={"client": "gtx", "sl": "auto", "tl": target, "dt": "t"},
        data={"q": text}, headers=TR_HEADERS, timeout=10,
    )
    resp.raise_for_status()
    return "".join(seg[0] for seg in resp.json()[0] if seg and seg[0])


def translate(text: str, target: str = "fr") -> str:
    """Texte traduit (langue d'origine détectée automatiquement) ; texte d'origine si la traduction échoue."""
    text = str(text or "").strip()
    if not text or not re.search(r"[^\W\d_]{2,}", text):  # rien à traduire : chiffres, ponctuation…
        return text
    key = (text, target)
    if key in _TR_CACHE:
        return _TR_CACHE[key]
    try:
        out = " ".join(_tr_call(p, target) for p in _tr_pieces(text)).strip() or text
    except Exception:
        return text  # pas mis en cache : on réessaiera au prochain affichage
    _TR_CACHE[key] = out
    return out


def translate_many(texts, target: str = "fr") -> None:
    """Traduit plusieurs textes en parallèle (remplit le cache) : un seul temps d'attente pour tous les titres."""
    todo = {x for x in texts if isinstance(x, str) and x.strip() and (x.strip(), target) not in _TR_CACHE}
    if todo:
        with ThreadPoolExecutor(max_workers=6) as ex:
            list(ex.map(lambda x: translate(x, target), todo))


def translating() -> bool:
    return ss.lang == "fr" and bool(ss.get("translate_requested")) and not ss.get("show_original")


def disp(text) -> str:
    """Texte à afficher : traduit en français si l'interface est en français (sauf « Texte original »)."""
    return translate(text, "fr") if translating() else str(text or "")



# Libellés uniques (tooltip = libellé → ligne)
if ss.get("tips_version") != ss.loaded_base_stamp or "tips_cache" not in ss:
    tips, tip_of = {}, {}
    for i, title in df["title"].items():
        tip = f"{title or 'Unnamed place'} #{i}"
        tips[tip] = i
        tip_of[i] = tip
        tips.setdefault(title, i)
    ss.tips_cache = (tips, tip_of)
    ss.tips_version = ss.loaded_base_stamp
tips, tip_of = ss.tips_cache


MIN_PIN_DISTANCE_M = 10  # deux pins ne peuvent pas être plus proches que cela


def pin_near(lat, lon, exclude=None):
    """Renvoie l'index d'un pin existant situé à moins de MIN_PIN_DISTANCE_M mètres, sinon None."""
    dy = (df["lat"] - lat) * 111_320
    dx = (df["lon"] - lon) * 111_320 * math.cos(math.radians(lat))
    hits = df.index[(dx * dx + dy * dy < MIN_PIN_DISTANCE_M ** 2) & (df.index != exclude)]
    if len(hits):
        return hits[0]
    return None


def dup_msg(i) -> tuple:
    return ("warn", t(
        f"Un pin existe déjà ici : « {tip_of[i]} ». Clique sur ce pin pour le voir ou choisis un autre emplacement.",
        f"A pin already exists here: “{tip_of[i]}”. Click that pin to open it, or choose another location.",
    ))


def select_pin(i: int, zoom: int = 17, recenter: bool = True):
    ss.selected = i
    ss.new_pin = None
    ss.editing = False
    ss.moving = False
    ss.move_to = None
    ss.text_msg = None  # message de la recherche par texte (réaffiché par open_hit si besoin)
    r = df.loc[i]
    if recenter and pd.notna(r["lat"]) and pd.notna(r["lon"]):
        ss.map_center = [float(r["lat"]), float(r["lon"])]
        ss.map_zoom = zoom
    ss.map_v += 1


# User-Agent explicite : Nominatim refuse les requêtes anonymes (HTTP 403)
GEO_HEADERS = {"User-Agent": "historymap-lancaster-ohio/1.0 (https://historymap.streamlit.app)"}


def _geo_nominatim(q: str):
    resp = requests.get(
        "https://nominatim.openstreetmap.org/search",
        params={"q": q, "format": "json", "limit": 1,
                "viewbox": "-82.75,39.85,-82.45,39.60", "bounded": 0},  # privilégie Lancaster, sans exclure le reste
        headers=GEO_HEADERS, timeout=10,
    )
    resp.raise_for_status()
    data = resp.json()
    return (float(data[0]["lat"]), float(data[0]["lon"]), data[0]["display_name"]) if data else None


def _geo_photon(q: str):
    resp = requests.get(
        "https://photon.komoot.io/api/",
        params={"q": q, "limit": 1, "lat": DEFAULT_CENTER[0], "lon": DEFAULT_CENTER[1]},
        headers=GEO_HEADERS, timeout=10,
    )
    resp.raise_for_status()
    feats = resp.json().get("features") or []
    if not feats:
        return None
    lon, lat = feats[0]["geometry"]["coordinates"][:2]
    p = feats[0].get("properties", {})
    street = " ".join(x for x in (p.get("housenumber"), p.get("street")) if x)
    parts = [p.get("name"), street, p.get("city"), p.get("state"), p.get("country")]
    name = ", ".join(dict.fromkeys(str(x) for x in parts if x)) or q
    return float(lat), float(lon), name


def _geo_arcgis(q: str):
    resp = requests.get(
        "https://geocode.arcgis.com/arcgis/rest/services/World/GeocodeServer/findAddressCandidates",
        params={"f": "json", "singleLine": q, "maxLocations": 1, "outFields": "",
                "location": f"{DEFAULT_CENTER[1]},{DEFAULT_CENTER[0]}"},
        headers=GEO_HEADERS, timeout=10,
    )
    resp.raise_for_status()
    cands = resp.json().get("candidates") or []
    if not cands or float(cands[0].get("score", 100)) < 70:
        return None
    loc = cands[0]["location"]
    return float(loc["y"]), float(loc["x"]), cands[0].get("address") or q


def geocode(query: str):
    """Adresse -> (lat, lon, nom), sans clé API. Essaie Nominatim (OpenStreetMap), puis Photon, puis Esri :
    Streamlit Cloud partage ses adresses IP et Nominatim en bloque parfois une partie.
    Renvoie None si introuvable, "error" si aucun service n'a répondu."""
    ss.geo_error = None
    reached = False
    for fn in (_geo_nominatim, _geo_photon, _geo_arcgis):
        try:
            res = fn(query)
        except Exception as e:
            ss.geo_error = f"{fn.__name__[5:]}: {type(e).__name__}: {e}"[:160]
            continue
        reached = True
        if res:
            return res
    return None if reached else "error"


def on_address():
    q = (ss.get("address_box") or "").strip()
    if not q:
        ss.address_msg = None
        return
    res = geocode(q)
    if res == "error":
        detail = f" [{ss.geo_error}]" if ss.get("geo_error") else ""
        ss.address_msg = ("error", t("Service d'adresses injoignable, réessaie dans un instant.", "Address service unreachable, try again in a moment.") + detail)
    elif res is None:
        ss.address_msg = ("warn", t("Adresse introuvable. Ajoute la ville et l'État, par ex. « 811 E Main St, Lancaster, Ohio ».", "Address not found. Add the city and state, e.g. “811 E Main St, Lancaster, Ohio”."))
    else:
        lat, lon, name = res
        dup = pin_near(lat, lon)
        if dup is not None:
            ss.address_msg = dup_msg(dup)
            return
        if can_edit():
            ss.new_pin = {"lat": lat, "lng": lon}
        ss.selected = None
        ss.editing = False
        ss.moving = False
        ss.map_center = [lat, lon]
        ss.map_zoom = 18
        ss.map_v += 1
        ss.reset_search = True
        ss.address_msg = ("ok", f"📍 {name}")


# ── RECHERCHE DANS TOUS LES TEXTES ────────────────────────────────────────────
def norm(s) -> str:
    """Minuscules, sans accents ni ponctuation : « Accounting & Data-Processing » ~ « accounting data processing »."""
    s = unicodedata.normalize("NFKD", str(s or ""))
    s = "".join(ch for ch in s if not unicodedata.combining(ch)).casefold()
    return " ".join(re.sub(r"[\W_]+", " ", s).split())


def text_match(txt: str, qn: str) -> bool:
    """La phrase exacte, ou tous ses mots, se trouvent dans le texte (déjà normalisé)."""
    return bool(qn) and (qn in txt or all(w in txt for w in qn.split()))


def search_pins(query: str) -> list:
    """Pins dont le titre, la description ou les photos (titre, crédit, description) contiennent la requête.
    Les pins qui contiennent la phrase exacte passent en premier, puis ceux qui contiennent tous les mots."""
    qn = norm(query)
    if not qn:
        return []
    if qn in _search_results:
        return _search_results[qn]
    txt = _search_text()
    valid = df["lat"].notna() & df["lon"].notna()
    exact = txt.str.contains(qn, regex=False) & valid
    partial = valid.copy()
    for word in qn.split():
        partial &= txt.str.contains(word, regex=False)
    result = df.index[exact].tolist() + df.index[partial & ~exact].tolist()
    if len(_search_results) >= 32: _search_results.clear()
    _search_results[qn] = result
    return result


if ss.get("search_version") != ss.loaded_base_stamp:
    ss.search_version = ss.loaded_base_stamp
    ss.search_cache = {}
    ss.search_index = None
    ss.date_index = None
    ss.combined_cache = {}
_search_results = ss.search_cache

def _make_search_index(data):
    cols = ["title", "name", "city", "region", "administrative_region", "country", "description", "image"]
    return pd.Series([norm(" ".join(str(v) for v in row[:-1]) + " " + " ".join(" ".join(e[1:]) for e in parse_entries(row[-1]))) for row in data[cols].itertuples(index=False, name=None)], index=data.index)


def _search_text():
    if ss.search_index is None:
        ss.search_index = _make_search_index(df)
    return ss.search_index



def match_where(r, qn: str) -> list:
    """Dans quels champs de ce pin la requête a été trouvée."""
    labels = []
    ents = parse_entries(r["image"])
    if text_match(norm(r["title"]), qn):
        labels.append(t("titre du pin", "pin title"))
    if text_match(norm(" ".join(str(r.get(c, "")) for c in ["name", "city", "region", "administrative_region", "country"])), qn):
        labels.append(t("localisation", "location"))
    if text_match(norm(r["description"]), qn):
        labels.append(t("description du pin", "pin description"))
    if any(text_match(norm(e[1]), qn) for e in ents):
        labels.append(t("titre de photo", "photo title"))
    if any(text_match(norm(e[3]), qn) for e in ents):
        labels.append(t("description de photo", "photo description"))
    if any(text_match(norm(e[2]), qn) for e in ents):
        labels.append(t("crédit de photo", "photo credit"))
    return labels


def open_hit(i, query: str, n_hits: int):
    """Ouvre le pin, affiche la photo concernée et explique où le texte a été trouvé."""
    i = int(i)
    select_pin(i)
    ss.reset_search = False
    ss.address_msg = None
    qn = norm(query)
    for j, e in enumerate(photo_entries(df.loc[i, "image"])):
        if text_match(norm(" ".join(e[1:])), qn):
            ss[f"pic_{i}"] = j  # le carrousel s'ouvre sur cette photo
            break
    where = ", ".join(match_where(df.loc[i], qn)) or t("plusieurs champs", "several fields")
    ss.text_msg = ("ok", t(
        f"🔎 {n_hits} résultat(s) · ouvert : « {tip_of[i]} » (trouvé dans : {where})",
        f"🔎 {n_hits} result(s) · opened: “{tip_of[i]}” (found in: {where})",
    ))


def valid_wikipedia_input(value):
    from urllib.parse import urlparse
    value = value.strip()
    if re.fullmatch(r"[a-z-]+:.+", value) and not value.startswith(("http:", "https:")):
        return True
    try:
        parsed = urlparse(value)
        return bool(parsed.scheme == "https" and re.fullmatch(r"[a-z-]+\.wikipedia\.org", parsed.hostname or "") and parsed.path.startswith("/wiki/") and len(parsed.path) > 6)
    except ValueError:
        return False


@st.cache_data(show_spinner=False, ttl=86400, max_entries=4096)
def wikipedia_link(name, city, lat, lon, language, explicit=""):
    from urllib.parse import urlparse, quote
    explicit = str(explicit or "").strip()
    if explicit:
        if re.fullmatch(r"[a-z-]+:.+", explicit) and not explicit.startswith(("http:", "https:")):
            lang, title = explicit.split(":", 1)
            explicit = f"https://{lang}.wikipedia.org/wiki/{quote(title.replace(' ', '_'))}"
        parsed = urlparse(explicit)
        if parsed.scheme == "https" and re.fullmatch(r"[a-z-]+\.wikipedia\.org", parsed.hostname or "") and parsed.path.startswith("/wiki/"):
            return explicit
    if explicit: return ""
    if not name or norm(name) in ("sans nom", "unnamed place"):
        return ""
    if not (math.isfinite(lat) and math.isfinite(lon)):
        return ""
    for lang in dict.fromkeys([language, "fr", "en"]):
        try:
            response = requests.get(
                f"https://{lang}.wikipedia.org/w/api.php",
                params={"action": "query", "list": "geosearch", "gscoord": f"{lat}|{lon}",
                        "gsradius": 500, "gslimit": 50, "format": "json"},
                headers={"User-Agent": "HistoryMap/1.0 (https://historymap.streamlit.app)"}, timeout=3)
            response.raise_for_status()
            matches = []
            for page in response.json().get("query", {}).get("geosearch", []):
                title = page["title"]
                base = re.sub(r"\s*\([^)]*\)\s*$", "", title)
                if norm(base) == norm(name) or (city and norm(base) == norm(name + " " + city)):
                    matches.append(page)
            if len(matches) == 1:
                return f"https://{lang}.wikipedia.org/wiki/{quote(matches[0]['title'].replace(' ', '_'))}"
        except (requests.RequestException, ValueError, KeyError, TypeError):
            continue
    return ""



# Date historique : colonne date uniquement.
_ROMAN = {"i":1,"v":5,"x":10,"l":50,"c":100}
def century_number(token):
    if token.isdigit():
        return int(token)
    if not token or any(c not in _ROMAN for c in token):
        return 0
    return sum(-_ROMAN[c] if i+1<len(token) and _ROMAN[c]<_ROMAN[token[i+1]] else _ROMAN[c] for i,c in enumerate(token))

_CENTURY = r"\b(\d{1,2}|[ivxlc]+)(?:\s*(?:eme|ieme|er|e|st|nd|rd|th))?\s*(?:siecle|century)\b"
def date_limit(value):
    v = norm(value)
    if not v:
        return None
    if v in ("unknown", "known"):
        return v
    raw = str(value).strip()
    if re.fullmatch(r"-?\d{1,4}", raw) and -9999 <= int(raw) <= 2100 and int(raw) != 0:
        return int(raw)
    m = re.fullmatch(_CENTURY, v)
    if m and 1 <= century_number(m[1]) <= 21:
        return century_number(m[1])*100
    return "invalid"

def creation_year(value):
    """Only the explicit creation date; never infer from descriptions."""
    value = str(value).strip()
    if re.fullmatch(r"[+-]?\d{1,4}(?:\.0+)?", value):
        y = int(float(value))
        if -9999 <= y <= 2100 and y != 0:
            return y
    return float("nan")

def historical_index(data):
    return data.map(creation_year)

def filters_active():
    return bool(ss.text_q.strip() or ss.get("date_q", "").strip())

def filtered_pins(query=None):
    q = ss.text_q if query is None else query
    limit = date_limit(ss.get("date_q", ""))
    key = (ss.get("loaded_base_stamp"), q, limit)
    if key in _combined_results:
        return _combined_results[key]
    ids = search_pins(q) if q.strip() else df.index[df["lat"].notna() & df["lon"].notna()].tolist()
    if limit == "invalid":
        ids = []
    elif limit is not None:
        if ss.date_index is None:
            ss.date_index = historical_index(df["date"])
        years = ss.date_index
        if limit == "unknown":
            mask = years.isna()
        elif limit == "known":
            mask = years.notna()
        else:
            mask = years.le(limit)
        eligible = set(years.index[mask])
        ids = [i for i in ids if i in eligible]
    if len(_combined_results) >= 32: _combined_results.clear()
    _combined_results[key] = ids
    return ids

_combined_results = ss.combined_cache

def on_text_search():
    q = (ss.get("text_box") or "").strip()
    ss.text_q = q
    ss.date_q = (ss.get("date_box") or "").strip()
    ss.pop("text_pick", None)
    ss.text_hits = filtered_pins(q)
    ss.selected = None
    ss.new_pin = None
    ss.editing = False
    ss.moving = False
    ss.move_to = None
    ss.address_msg = None
    ss.map_center = WORLD_CENTER
    ss.map_zoom = WORLD_ZOOM
    ss.map_v += 1
    ss.search_fit_version = ss.map_v if ss.text_hits else None
    if date_limit(ss.date_q) == "invalid":
        ss.text_msg = ("warn", t("Date invalide : ex. 1200, XVe siècle, unknown ou known.", "Invalid date: e.g. 1200, 15th century, unknown or known."))
    elif not filters_active():
        ss.text_msg = None
    elif not ss.text_hits:
        ss.text_msg = ("warn", t(f"Aucun résultat pour « {q} {ss.date_q} ».", f"No results for “{q} {ss.date_q}”."))
    elif len(ss.text_hits) == 1:
        open_hit(ss.text_hits[0], q, 1)
        ss.reset_search = False
        ss.search_fit_version = None
    else:
        n = len(ss.text_hits)
        ss.text_msg = ("ok", t(f"🔎 {n} pin(s) trouvé(s) pour « {q} {ss.date_q} ».", f"🔎 {n} pin(s) found for “{q} {ss.date_q}”."))


def on_text_pick():
    i = ss.get("text_pick")
    if i is not None and i in df.index:
        open_hit(i, ss.get("text_q", ""), len(ss.get("text_hits", [])))


# ── CARTE ─────────────────────────────────────────────────────────────────────
TILES_OPTIONS = {
    "🌍 OpenStreetMap": [("OpenStreetMap", "OpenStreetMap")],
    "🛰️ Satellite + rues": [
        ("https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}", "Esri World Imagery"),
        ("https://server.arcgisonline.com/ArcGIS/rest/services/Reference/World_Transportation/MapServer/tile/{z}/{y}/{x}", "Esri Transportation"),
        ("https://server.arcgisonline.com/ArcGIS/rest/services/Reference/World_Boundaries_and_Places/MapServer/tile/{z}/{y}/{x}", "Esri Labels"),
    ],
    "🗺️ Satellite + OpenStreetMap": [
        ("https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}", "Esri World Imagery"),
        ("OpenStreetMap", "OpenStreetMap", 0.5),  # opacité des rues OpenStreetMap
    ],
}


def pin_icon(color: str, size: int, border: float, plus: bool = False) -> folium.DivIcon:
    inner = "+" if plus else ""
    return folium.DivIcon(
        html=(
            f'<div style="width:{size*2}px;height:{size*2}px;background:{color};'
            f'border:{border}px solid #fff;border-radius:50%;'
            f'box-shadow:0 2px 6px rgba(0,0,0,0.45);cursor:pointer;color:#fff;'
            f'font-weight:700;text-align:center;line-height:{size*2-2}px;">{inner}</div>'
        ),
        icon_size=(size * 2, size * 2),
        icon_anchor=(size, size),
    )


def build_map(center, zoom, tile_layers, selected, new_pin, move_to=None) -> folium.Map:
    m = folium.Map(location=center, zoom_start=zoom, tiles=None, scrollWheelZoom=True)
    # Les infobulles restent en texte brut pour conserver la sélection par libellé.
    m.get_root().header.add_child(folium.Element("""<style>
    .leaflet-tooltip {
        width: max-content !important;
        max-width: min(420px, 70vw) !important;
        white-space: normal !important;
        overflow-wrap: normal;
        word-break: normal;
        line-height: 1.35;
        text-align: left;
        box-sizing: border-box;
        display: -webkit-box;
        -webkit-box-orient: vertical;
        -webkit-line-clamp: 2;
        overflow: hidden;
    }
    </style>"""))
    for url, attr, *rest in tile_layers:
        opacity = rest[0] if rest else 1.0
        folium.TileLayer(
            tiles=url, attr=attr, overlay=False, control=False, opacity=opacity
        ).add_to(m)

    last_idx = df.index.max() if len(df) else None  # dernier pin ajouté = dernière ligne du XLSX

    visible_df = df.loc[df.index.isin(filtered_pins())] if filters_active() else df
    valid = visible_df.dropna(subset=["lat", "lon"])
    # Regroupement rapide côté navigateur, sans créer 85 000 objets Python.
    special = valid.loc[valid.index.isin([selected, last_idx])]
    ordinary = valid.loc[~valid.index.isin(special.index)]
    limit = date_limit(ss.get("date_q", ""))
    near_date = set()
    if isinstance(limit, int):
        years = ss.date_index if ss.date_index is not None else historical_index(df["date"])
        near_date = set(years.index[years.between(limit - 50, limit)])
    data = [[float(lat), float(lon), tip_of[i], "#f59e0b" if i in near_date else "#3b82f6"]
            for i, lat, lon in ordinary[["lat", "lon"]].itertuples()]
    if data:
        cluster = plugins.FastMarkerCluster(data, callback="""function(row) {
            var marker = L.marker([row[0], row[1]], {icon: L.divIcon({
                html: '<div style="width:14px;height:14px;background:' + row[3] + ';border:1.5px solid white;border-radius:50%"></div>',
                className: '', iconSize: [14,14], iconAnchor: [7,7]
            })});
            var label = document.createElement('span');
            label.textContent = row[2];
            marker.bindTooltip(label.innerHTML);
            return marker;
        }""", options={"chunkedLoading": True, "removeOutsideVisibleBounds": True})
        # Uniquement pour la vue mondiale volumineuse : ajouter en lots Leaflet.
        # Les vues filtrées gardent exactement le chemin de rendu précédent.
        if len(data) > 5000 and not filters_active() and selected is None and not new_pin and not move_to:
            cluster.options.update({"chunkInterval": 40, "chunkDelay": 20})
            cluster._template = Template("""
            {% macro script(this, kwargs) %}
            var {{ this.get_name() }} = (function(){
                {{ this.callback }}
                var data = {{ this.data|tojson }};
                var cluster = L.markerClusterGroup({{ this.options|tojson }});
                var markers = new Array(data.length);
                for (var i = 0; i < data.length; i++) {
                    markers[i] = callback(data[i]);
                }
                cluster.addTo({{ this._parent.get_name() }});
                cluster.addLayers(markers);
                return cluster;
            })();
            {% endmacro %}
            """)
        cluster.add_to(m)
    for i, r in special.iterrows():
        folium.Marker(location=[r["lat"], r["lon"]], tooltip=html.escape(tip_of[i]),
                      icon=pin_icon("#e53e3e" if i == selected else "#f59e0b" if i in near_date else "#16a34a", 10, 2.5)).add_to(m)

    if new_pin:
        folium.Marker(
            location=[new_pin["lat"], new_pin["lng"]],
            tooltip=t("Nouveau pin", "New pin"),
            icon=pin_icon("#22c55e", 10, 2.5, plus=True),
        ).add_to(m)

    if move_to:  # nouvel emplacement proposé pour le pin sélectionné (en attente de confirmation)
        folium.Marker(
            location=[move_to["lat"], move_to["lng"]],
            tooltip=t("Nouvel emplacement", "New location"),
            icon=pin_icon("#22c55e", 10, 2.5, plus=True),
        ).add_to(m)

    plugins.Fullscreen(position="topright").add_to(m)
    return m


# ── EN-TÊTE + BARRE DE RECHERCHE ──────────────────────────────────────────────
c_title, c_lang = st.columns([8, 2])
with c_lang:
    st.radio(
        "Langue / Language",
        ["en", "fr"],
        format_func=lambda c: "🇫🇷 Français" if c == "fr" else "🇬🇧 English",
        horizontal=True,
        label_visibility="collapsed",
        key="lang",
    )
    st.radio(
        "Theme",
        ["light", "dark"],
        index=1,
        format_func=lambda k: "☀️ Light" if k == "light" else "🌙 Dark",
        horizontal=True,
        label_visibility="collapsed",
        key="theme",
    )
    if ss.lang == "fr":
        st.checkbox("Traduire les textes (service externe)", key="translate_requested")
    if secret("EDIT_PASSWORD"):
        if ss.is_editor:
            st.caption(t("✏️ Mode éditeur", "✏️ Editor mode"))
        else:
            st.text_input(
                "Editor password", type="password", key="pw_box", on_change=check_password,
                placeholder=t("🔒 Mot de passe éditeur (modifier les textes)", "🔒 Editor password (edit texts)"),
                label_visibility="collapsed",
            )
            if ss.get("pw_wrong"):
                st.caption(t("Mot de passe incorrect.", "Wrong password."))
with c_title:
    last_dt = last_photo_added()
    last_line = (
        f'<p class="app-sub">📸 {t("Dernière photo ajoutée", "Last photo added")} : {fmt_dt(last_dt)}</p>'
        if last_dt else ""
    )
    st.markdown(
        f'<p class="app-title">🗺️ {t("Photos du passé — autour du monde", "Photos from the past — around the world")}</p>'
        f'<p class="app-sub">{t("Clique sur la carte pour ajouter un pin, ou sur un pin pour voir ses photos.", "Click the map to add a pin, or a pin to see its photos.") if can_edit() else t("Clique sur un pin pour voir ses photos.", "Click a pin to see its photos.")}</p>'
        + last_line,
        unsafe_allow_html=True,
    )

c_search, c_addr, c_date, c_rand, c_sync, c_style = st.columns([3.5, 2, 1, 1.4, 1.5, 1.8])

with c_search:
    # Recherche dans TOUS les textes : titre et description du pin, titre / crédit / description de chaque photo.
    # Entrée filtre les pins sur la carte ; la liste permet de choisir un résultat.
    st.text_input(
        "Recherche",
        placeholder=t("Rechercher partout : titres, descriptions, photos… (Entrée)",
                      "Search everywhere: titles, descriptions, photos… (Enter)"),
        label_visibility="collapsed",
        key="text_box",
        on_change=on_text_search,
    )
    hits = filtered_pins() if filters_active() else []
    ss.text_hits = hits
    if filters_active() and hits:
        st.selectbox(
            "Résultats",
            hits[:500],
            index=None,
            format_func=lambda i: tip_of[i],
            placeholder=t(f"{len(hits)} pin(s) trouvé(s) — choisis dans la liste",
                          f"{len(hits)} found — first 500 in list"),
            label_visibility="collapsed",
            key="text_pick",
            on_change=on_text_pick,
        )

with c_addr:
    st.text_input(
        "Adresse",
        placeholder=t("Ou tapez une adresse : 811 E Main St, Lancaster, Ohio", "Or type an address: 811 E Main St, Lancaster, Ohio"),
        label_visibility="collapsed",
        key="address_box",
        on_change=on_address,
    )

with c_date:
    st.text_input("Date", placeholder=t("Date : 1200, XVe siècle", "Date: 1200, 15th century"), label_visibility="collapsed", key="date_box", on_change=on_text_search)

with c_rand:
    if st.button(t("🎲 Pin aléatoire", "🎲 Random pin"), use_container_width=True):
        candidates = filtered_pins()
        if candidates:
            select_pin(random.choice(candidates))
            ss.reset_search = True
            st.rerun()

with c_style:
    style_carte = st.selectbox(
        "Style carte",
        list(TILES_OPTIONS.keys()),
        format_func=lambda k: EN_STYLES[k] if ss.lang == "en" else k,
        index=2,  # satellite + OpenStreetMap par défaut
        label_visibility="collapsed",
        key="style_carte",
    )


@st.fragment(run_every="2s" if workbook_state()["running"] else None)
def workbook_status():
    state = workbook_state()
    with state["lock"]:
        running, dirty, error, saved = (state[k] for k in ("running", "dirty", "error", "saved"))
        count = len(state["delta"])
    if st.button(f"💾 Sync now ({count})", disabled=running or not dirty, use_container_width=True):
        start_workbook_worker(state)
        st.rerun()
    if running: st.caption("⏳ Synchronizing…")
    elif error: st.error("Sync failed — " + error)
    elif dirty: st.caption(f"{count} pending changes")
    elif saved: st.caption("✓ All changes saved")

with c_sync:
    workbook_status()
if ss.sync_error:
    st.error(t("Enregistré sur le site mais pas sur GitHub (les données seront perdues au redémarrage) : ", "Saved on the site but not to GitHub (data will be lost on restart): ") + ss.sync_error)

if ss.address_msg:
    level, text = ss.address_msg
    {"ok": st.success, "warn": st.warning, "error": st.error}[level](text)

if ss.text_msg:
    level, text = ss.text_msg
    {"ok": st.success, "warn": st.warning, "error": st.error}[level](text)

n_pins = len(filtered_pins())
st.markdown(
    f'<p style="font-size:13px;color:#6b7280;margin-bottom:8px;">📊 <b>{n_pins}</b> ' + t('lieux', 'places') + '</p>',
    unsafe_allow_html=True,
)
layers = TILES_OPTIONS[style_carte]


def valid_center(c) -> bool:
    try:
        return len(c) == 2 and all(math.isfinite(float(x)) for x in c)
    except Exception:
        return False


# Garde-fou : une position invalide (NaN) ne doit jamais faire planter la carte
if not valid_center(ss.map_center):
    ss.map_center = WORLD_CENTER
try:
    ss.map_zoom = int(ss.map_zoom)
except Exception:
    ss.map_zoom = WORLD_ZOOM
st.divider()

# ── LAYOUT : carte à gauche, panneau à droite ────────────────────────────────
selected = ss.selected if ss.selected in df.index else None
if selected is None or ss.editing or (ss.get("pin_audio") and ss.pin_audio[0][0] != selected):
    ss.pop("pin_audio", None)

if selected is None:
    ss.selected = None
show_panel = selected is not None or ss.new_pin is not None

if show_panel:
    map_col, detail_col = st.columns([6, 4], gap="medium")
else:
    map_col = st.columns(1)[0]
    detail_col = None

with map_col:
    m = build_map(
        center=ss.map_center,
        zoom=ss.map_zoom,
        tile_layers=layers,
        selected=selected,
        new_pin=ss.new_pin,
        move_to=ss.move_to if ss.moving else None,
    )
    if ss.get("search_fit_version") == ss.map_v and filters_active() and not show_panel:
        coords = df.loc[filtered_pins(), ["lat", "lon"]].dropna()
        coords = coords[coords["lat"].between(-90, 90) & coords["lon"].between(-180, 180)]
        if not coords.empty:
            south, west = coords.min().tolist()
            north, east = coords.max().tolist()
            m.fit_bounds([[south, west], [north, east]], padding=(35, 35), max_zoom=17)
    out = st_folium(
        m,
        height=620,
        use_container_width=True,
        returned_objects=["last_object_clicked_tooltip", "last_object_clicked", "last_clicked"],
        key=f"carte_{ss.map_v}",
    ) or {}

    tip = out.get("last_object_clicked_tooltip")
    click = out.get("last_clicked")

    def keep_view():
        # Le zoom et le déplacement restent côté navigateur.
        # Lors d'une action explicite, recentrer sur le point cliqué.
        point = out.get("last_object_clicked") or click
        if point and valid_center([point.get("lat"), point.get("lng")]):
            ss.map_center = [float(point["lat"]), float(point["lng"])]
            ss.map_zoom = 17

    obj = out.get("last_object_clicked")
    if tip not in tips and obj:
        same = df.index[(df["lat"] - obj["lat"]).abs().lt(1e-8) & (df["lon"] - obj["lng"]).abs().lt(1e-8)]
        if len(same):
            tip = tip_of[same[0]]
    if tip not in tips and isinstance(tip, str):
        tip = html.unescape(tip)
    if tip in tips:
        keep_view()
        select_pin(tips[tip], recenter=True)
        ss.reset_search = True
        st.rerun()
    elif click and ss.moving and selected is not None and can_modify():
        keep_view()  # éditeur en mode « déplacer » : le clic propose un nouvel emplacement (à confirmer)
        dup = pin_near(click["lat"], click["lng"], exclude=selected)
        if dup is not None:
            ss.address_msg = dup_msg(dup)
        else:
            ss.address_msg = None
            ss.move_to = {"lat": click["lat"], "lng": click["lng"]}
        ss.map_v += 1
        st.rerun()
    elif click and not can_edit():
        keep_view()  # lecteur : un clic sur la carte ne crée rien
    elif click:
        keep_view()
        dup = pin_near(click["lat"], click["lng"])
        if dup is not None:
            ss.address_msg = dup_msg(dup)
            ss.map_v += 1
            st.rerun()
        ss.address_msg = None
        ss.text_msg = None
        ss.new_pin = {"lat": click["lat"], "lng": click["lng"]}
        ss.selected = None
        ss.editing = False
        ss.moving = False
        ss.map_v += 1
        ss.reset_search = True
        st.rerun()

# ── PANNEAU DE DROITE ─────────────────────────────────────────────────────────
def render_detail():
    global df
    if detail_col is not None:

        # --- Formulaire d'ajout ---
        if ss.new_pin:
            lat, lon = ss.new_pin["lat"], ss.new_pin["lng"]
            st.markdown(f'<p class="panel-title">➕ {t("Nouveau pin", "New pin")}</p>', unsafe_allow_html=True)
            st.caption(f"{t('Position', 'Location')} : {lat:.6f}, {lon:.6f}")
            v = ss.map_v  # change à chaque nouveau pin : remet le formulaire à zéro
            title = st.text_input(t("Titre", "Title"), key=f"t_{v}")
            desc = ss.get(f"d_{v}", "")
            creation = st.text_input(t("Année de création", "Creation year"), key=f"creation_{v}", placeholder="1200")
            wiki_url = st.text_input("Wikipedia URL", key=f"wiki_{v}", placeholder="https://fr.wikipedia.org/wiki/...")

            files = st.file_uploader(
                t("Photos (une ou plusieurs)", "Photos (one or more)"),
                type=IMG_TYPES,
                accept_multiple_files=True,
                key=f"f_{v}",
            )
            st.caption(t("💡 Pour coller une image : copie-la, puis fais Ctrl+V sur cette page.", "💡 To paste an image: copy it, then press Ctrl+V on this page."))
            new_names = photo_name_inputs(files, f"pn_{v}")

            ok = st.button(t("Ajouter le pin", "Add pin"), type="primary", use_container_width=True, key=f"ok_{v}")

            if st.button(t("Annuler", "Cancel"), use_container_width=True, key=f"cancel_{v}"):
                ss.new_pin = None
                ss.map_v += 1
                st.rerun()

            if ok:
                if not title.strip():
                    st.error(t("Il faut au moins un titre.", "A title is required."))
                elif creation.strip() and pd.isna(creation_year(creation)):
                    st.error(t("Année de création invalide.", "Invalid creation year."))
                elif wiki_url.strip() and not valid_wikipedia_input(wiki_url):
                    st.error(t("Lien Wikipédia invalide.", "Invalid Wikipedia URL."))
                elif pin_near(lat, lon) is not None:
                    st.error(dup_msg(pin_near(lat, lon))[1])
                else:
                    entries = [(save_photo(f), *ns) for f, ns in zip(files or [], new_names)]
                    row = {
                        "title": title.strip(), "name": title.strip(), "year": None,
                        "date": creation.strip(),
                        "wikipedia": wiki_url.strip(),
                        "lat": lat, "lon": lon, "image": encode_entries(sort_entries(entries)),
                        "description": desc, "source": "", "people": "", "nosv": "",
                    }
                    new_df = pd.concat([df, pd.DataFrame([row])], ignore_index=True)
                    save_df(new_df, changed=[len(new_df)-1])
                    df = load_df()
                    ss.loaded_pin_ids = df["_pin_id"].tolist()
                    ss.selected = len(df) - 1
                    ss.editing = False
                    ss.moving = False
                    ss.new_pin = None
                    ss.map_center = [lat, lon]
                    ss.map_v += 1
                    ss.reset_search = True
                    st.rerun()

        # --- Modification d'un pin ---
        elif selected is not None and ss.editing:
            s = df.loc[selected]
            k = f"{selected}_{ss.map_v}"  # clés propres à ce pin
            st.markdown(f'<p class="panel-title">✏️ {t("Modifier le pin", "Edit pin")}</p>', unsafe_allow_html=True)

            locked = not can_modify()  # champs déjà remplis : modifiables seulement avec le mot de passe
            if locked:
                st.caption(t(
                    "🔒 Les champs déjà remplis ne peuvent être modifiés (ni les pins ou photos supprimés) qu'avec le mot de passe éditeur.",
                    "🔒 Fields that are already filled can only be changed (and pins or photos deleted) with the editor password.",
                ))

            title = st.text_input(t("Titre", "Title"), value=s["title"], key=f"et_{k}",
                                  disabled=locked and bool(s["title"].strip()))
            desc = ss.get(f"ed_{k}", s["description"])

            raw_date = str(s.get("date", "")).strip()
            parsed_date = creation_year(raw_date)
            shown_date = str(int(parsed_date)) if not pd.isna(parsed_date) else raw_date
            creation = st.text_input(t("Année de création", "Creation year"), value=shown_date,
                                     key=f"edit_creation_{k}", disabled=locked and bool(raw_date))

            old_wiki = str(s.get("wikipedia", "") or s.get("wikipedia_url", "")).strip()
            wiki_url = st.text_input("Wikipedia URL", value=old_wiki,
                                     key=f"edit_wiki_{k}", disabled=locked and bool(old_wiki),
                                     placeholder="https://fr.wikipedia.org/wiki/...")

            st.markdown("**Photos**")
            current = photo_entries(s["image"])
            edited_names = []
            if current:
                cols = st.columns(3, vertical_alignment="top")
                for j, (p, nm, sr, ds) in enumerate(current):
                    with cols[j % 3]:
                        if photo_ok(p):
                            st.image(p if p.startswith("http") else str(resolve_photo(p)), use_container_width=True)
                        else:
                            st.caption(t("(fichier introuvable)", "(file not found)"))
                        e_name = st.text_input(
                            t("Nom de la photo", "Photo name"), value=nm,
                            key=f"en_{k}_{j}", disabled=locked and bool(nm.strip()))
                        e_src = st.text_input(
                            t("Source / crédit", "Source / credit"), value=sr,
                            key=f"esr_{k}_{j}", disabled=locked and bool(sr.strip()))
                        e_desc = st.text_area(
                            t("Description de la photo", "Photo description"), value=ds,
                            key=f"edsc_{k}_{j}", disabled=locked and bool(ds.strip()), height=90)
                        e_del = False
                        if not locked:  # éditeur : peut retirer cette photo (appliqué à « Enregistrer »)
                            e_del = st.checkbox(t("🗑️ Supprimer cette photo", "🗑️ Delete this photo"),
                                                key=f"edl_{k}_{j}")
                        edited_names.append((e_name, e_src, e_desc, e_del))
            else:
                st.caption(t("Aucune photo pour l'instant.", "No photos yet."))

            files = st.file_uploader(
                t("Ajouter d'autres photos", "Add more photos"),
                type=IMG_TYPES,
                accept_multiple_files=True,
                key=f"ef_{k}",
            )
            st.caption(t("💡 Pour coller une image : copie-la, puis fais Ctrl+V sur cette page.", "💡 To paste an image: copy it, then press Ctrl+V on this page."))
            added_names = photo_name_inputs(files, f"epn_{k}")

            if st.button(t("💾 Enregistrer", "💾 Save"), type="primary", use_container_width=True, key=f"esave_{k}"):
                if not title.strip():
                    st.error(t("Il faut au moins un titre.", "A title is required."))
                elif creation.strip() and pd.isna(creation_year(creation)):
                    st.error(t("Année de création invalide.", "Invalid creation year."))
                elif wiki_url.strip() and not valid_wikipedia_input(wiki_url):
                    st.error(t("Lien Wikipédia invalide.", "Invalid Wikipedia URL."))
                else:
                    # Sans mot de passe : un champ déjà rempli est verrouillé, seuls les champs vides
                    # peuvent être complétés. Avec le mot de passe : tout est modifiable (noms, crédits,
                    # descriptions) et les photos cochées « Supprimer » sont retirées du pin.
                    kept = [(c[0], merge_field(c[1], n), merge_field(c[2], sr), merge_field(c[3], dsc))
                            for c, (n, sr, dsc, rm) in zip(current, edited_names) if not rm]
                    new_entries = [(save_photo(f), *ns) for f, ns in zip(files or [], added_names)]
                    d2 = df.copy()
                    d2.at[selected, "title"] = merge_field(s["title"], title)
                    d2.at[selected, "description"] = merge_field(s["description"], desc)
                    d2.at[selected, "date"] = merge_field(s["date"], creation)
                    d2.at[selected, "wikipedia"] = merge_field(old_wiki, wiki_url)
                    if "wikipedia_url" in d2.columns and can_modify():
                        d2.at[selected, "wikipedia_url"] = ""
                    d2.at[selected, "image"] = encode_entries(sort_entries(kept + new_entries))
                    save_df(d2, changed=[selected])
                    ss.pop("text_pick", None)
                    ss.editing = False
                    ss.map_v += 1
                    ss.reset_search = True
                    st.rerun()

            if st.button(t("Annuler", "Cancel"), use_container_width=True, key=f"ecancel_{k}"):
                ss.editing = False
                ss.map_v += 1
                st.rerun()

            # Suppression d'un pin entier : éditeur uniquement, avec case de confirmation.
            # save_df() garde une copie de sauvegarde du XLSX avant d'écrire (photos_backups/).
            if can_modify():
                st.divider()
                sure = st.checkbox(
                    t("Je confirme vouloir supprimer ce pin et toutes ses photos",
                      "I confirm I want to delete this pin and all its photos"),
                    key=f"edelc_{k}")
                if st.button(t("🗑️ Supprimer ce pin", "🗑️ Delete this pin"), use_container_width=True,
                             disabled=not sure, key=f"edel_{k}"):
                    save_df(df.drop(index=selected).reset_index(drop=True), deleted=selected)
                    ss.selected = None
                    ss.editing = False
                    ss.moving = False
                    ss.map_v += 1
                    ss.reset_search = True
                    st.rerun()

        # --- Détail d'un pin ---
        elif selected is not None:
            s = df.loc[selected]
            entries = photo_entries(s["image"])
            photos = [e[0] for e in entries]
            n_ph = len(photos)
            pk = f"pic_{selected}"
            pic_idx = ss.get(pk, 0) % max(n_ph, 1)

            if translating():  # traduit d'un coup titre, description et photos de ce pin
                translate_many([s["title"], s["description"]] + [x for e in entries for x in (e[1], e[3])])

            title_col, listen_col = st.columns([8, 2], gap="small", vertical_alignment="center")
            with title_col:
                st.markdown(
                    f'<p class="panel-title">{html.escape(disp(s["title"]))}</p>',
                    unsafe_allow_html=True,
                )
            audio_text = disp(s["description"]).strip()
            audio_identity = (selected, ss.lang, audio_text)
            if ss.get("pin_audio") and ss.pin_audio[0] != audio_identity:
                ss.pop("pin_audio", None)
            with listen_col:
                lire = bool(audio_text) and st.button("🔊 Listen", key=f"listen_pin_{selected}")
            autoplay = False
            if lire:
                try:
                    with st.spinner(t("Génération de la voix…", "Generating audio…")):
                        audio = vivienne_audio(audio_text)
                    ss.pin_audio = (audio_identity, audio)
                    autoplay = True
                except Exception as e:
                    st.error(t("Lecture vocale indisponible : ", "Audio unavailable: ") + str(e))
            if translating():
                st.caption("🌐 Titres et descriptions traduits automatiquement (peuvent contenir des erreurs).")

            pin_year = creation_year(s.get("date", ""))
            year_label = "" if pd.isna(pin_year) else str(int(pin_year))
            explicit_wiki = str(s.get("wikipedia", "") or s.get("wikipedia_url", "")).strip()
            wiki = wikipedia_link(
                "", "", 0.0, 0.0, "fr" if ss.lang == "fr" else "en", explicit_wiki
            ) if explicit_wiki else ""
            coords = f'{float(s["lat"]):.6f}, {float(s["lon"]):.6f}' if pd.notna(s["lat"]) and pd.notna(s["lon"]) else ""
            if year_label or wiki or coords:
                components.html(apply_theme(listen_html(
                    "", year_label, wiki,
                    t("Lire sur Wikipédia", "Read on Wikipedia"), coords)), height=45)

            if ss.get("pin_audio"):
                st.audio(ss.pin_audio[1], format="audio/mp3", autoplay=autoplay)
                if st.button(t("⏹ Arrêter la lecture", "⏹ Stop playback"), key=f"stop_pin_audio_{selected}"):
                    ss.pop("pin_audio", None)
                    st.rerun()

            # Street View pleine largeur (pendant un déplacement : aperçu du nouvel emplacement)
            if ss.moving and ss.move_to:
                st.caption(t("📍 Aperçu Street View du nouvel emplacement", "📍 Street View preview of the new location"))
                components.html(street_view_embed(ss.move_to["lat"], ss.move_to["lng"]), height=380, scrolling=False)
            elif s["nosv"] == "1":
                st.markdown(apply_theme(no_street_view_box()), unsafe_allow_html=True)
            else:
                components.html(street_view_embed(s["lat"], s["lon"]), height=380, scrolling=False)


            if n_ph:
                st.write("")
                # noms et descriptions traduits ; la source / le crédit reste tel quel (noms propres)
                view_entries = [(e[0], disp(e[1]), e[2], disp(e[3])) for e in entries]
                components.html(apply_theme(carousel_html(view_entries, start=pic_idx)), height=carousel_height(view_entries))

            if can_edit():
                # Ajout rapide de photos sur ce pin
                with st.expander(t("➕ Ajouter des photos à ce pin", "➕ Add photos to this pin")):
                    new_files = st.file_uploader(
                        t("Photos (une ou plusieurs)", "Photos (one or more)"),
                        type=IMG_TYPES,
                        accept_multiple_files=True,
                        key=f"qa_{selected}_{ss.map_v}",
                    )
                    st.caption(t("💡 Pour coller une image : copie-la, puis fais Ctrl+V sur cette page.", "💡 To paste an image: copy it, then press Ctrl+V on this page."))
                    qa_names = photo_name_inputs(new_files, f"qn_{selected}_{ss.map_v}")
                    if st.button(t("Ajouter ces photos", "Add these photos"), type="primary", use_container_width=True,
                                 key=f"qa_ok_{selected}_{ss.map_v}"):
                        if new_files:
                            added = [(save_photo(f), *ns) for f, ns in zip(new_files, qa_names)]
                            all_entries = sort_entries(entries + added)
                            d2 = df.copy()
                            d2.at[selected, "image"] = encode_entries(all_entries)
                            save_df(d2, changed=[selected])
                            ss[pk] = [e[0] for e in all_entries].index(added[-1][0])  # affiche la dernière photo ajoutée
                            ss.map_v += 1
                            st.rerun()
                        else:
                            st.warning(t("Choisis ou colle d'abord une image.", "Choose or paste an image first."))

            st.write("")

            # Déplacer le pin : éditeur uniquement (mot de passe). Clic sur la carte, aperçu Street View,
            # puis confirmation. save_df() garde une copie de sauvegarde du XLSX avant d'écrire.
            if can_modify():
                if not ss.moving:
                    if st.button(t("📍 Déplacer ce pin", "📍 Move this pin"), use_container_width=True,
                                 key=f"mv_{selected}"):
                        ss.moving = True
                        ss.move_to = None
                        ss.address_msg = None
                        ss.map_v += 1
                        st.rerun()
                else:
                    if ss.move_to:
                        st.info(t(
                            f"Nouvel emplacement : {ss.move_to['lat']:.6f}, {ss.move_to['lng']:.6f}. "
                            "Vérifie l'aperçu ci-dessus (clique ailleurs pour le changer), puis confirme.",
                            f"New location: {ss.move_to['lat']:.6f}, {ss.move_to['lng']:.6f}. "
                            "Check the preview above (click elsewhere to change it), then confirm.",
                        ))
                        if st.button(t("✅ Confirmer le nouvel emplacement", "✅ Confirm new location"),
                                     type="primary", use_container_width=True, key=f"mvok_{selected}"):
                            d2 = df.copy()
                            d2.at[selected, "lat"] = ss.move_to["lat"]
                            d2.at[selected, "lon"] = ss.move_to["lng"]
                            d2.at[selected, "nosv"] = ""  # l'ancien « pas de Street View » ne vaut plus ici
                            save_df(d2, changed=[selected])
                            ss.map_center = [ss.move_to["lat"], ss.move_to["lng"]]
                            ss.moving = False
                            ss.move_to = None
                            ss.map_v += 1
                            ss.reset_search = True
                            st.rerun()
                    else:
                        st.info(t("Clique sur la carte à l'endroit où le pin doit aller.",
                                  "Click the map where the pin should go."))
                    if st.button(t("Annuler le déplacement", "Cancel move"), use_container_width=True,
                                 key=f"mvno_{selected}"):
                        ss.moving = False
                        ss.move_to = None
                        ss.map_v += 1
                        st.rerun()

            if can_edit() and st.button(t("✏️ Modifier", "✏️ Edit"), use_container_width=True):
                ss.editing = True
                ss.moving = False
                ss.move_to = None
                st.rerun()

            if st.button(t("✖ Fermer", "✖ Close"), use_container_width=True):
                ss.editing = False
                ss.moving = False
                ss.move_to = None
                ss.selected = None
                ss.map_v += 1
                ss.reset_search = True
                st.rerun()


# Nouveau pin : Street View et description extensible dans la colonne gauche.
if detail_col is not None and ss.new_pin:
    with map_col:
        components.html(street_view_embed(ss.new_pin["lat"], ss.new_pin["lng"]), height=380, scrolling=False)
        st.caption(t(
            "Pas de Street View ici ? Le pin est placé là où tu as cliqué. Pour le changer, clique ailleurs sur la carte.",
            "No Street View here? The pin is placed where you clicked. To change it, click elsewhere on the map.",
        ))
        with st.container(key="new_pin_description_editor"):
            st.markdown("""<style>
            .st-key-new_pin_description_editor textarea {
                field-sizing: content; height: auto !important;
                min-height: 120px; max-height: none !important;
                overflow-y: hidden !important;
            }
            .st-key-new_pin_description_editor [data-baseweb="textarea"] {
                height: auto !important; max-height: none !important;
            }
            </style>""", unsafe_allow_html=True)
            st.text_area(t("Description", "Description"), key=f"d_{ss.map_v}", height=120)

# Description du pin dans la colonne gauche, sous la carte.
if detail_col is not None and selected is not None and not ss.new_pin:
    pin_description = str(df.loc[selected, "description"])
    with map_col:
        if pin_description.strip():
            description_text = disp(pin_description)
        if ss.editing:
            k = f"{selected}_{ss.map_v}"
            # Afficher le texte entier, avec une hauteur adaptée à sa longueur.
            lines = sum(max(1, math.ceil(len(line) / 85)) for line in pin_description.split("\n"))
            with st.container(key="pin_description_editor"):
                st.markdown("""<style>
                .st-key-pin_description_editor textarea {
                    field-sizing: content; height: auto !important;
                    min-height: 120px; max-height: none !important;
                    overflow-y: hidden !important;
                }
                .st-key-pin_description_editor [data-baseweb="textarea"] {
                    height: auto !important; max-height: none !important;
                }
                </style>""", unsafe_allow_html=True)
                st.text_area(t("Description", "Description"), value=pin_description,
                             height=max(120, lines * 23 + 36), key=f"ed_{k}",
                             disabled=not can_modify() and bool(pin_description.strip()))
        elif pin_description.strip():
            st.markdown(
                f'<div class="bio-section">{html.escape(description_text)}</div>',
                unsafe_allow_html=True,
            )

if detail_col is not None:
    with detail_col:
        if ss.editing:
            with st.container(key="pin_edit_panel"):
                st.markdown("""<style>
                .st-key-pin_edit_panel [data-testid="stHorizontalBlock"] {
                    flex: 0 0 auto !important; align-items: flex-start !important;
                }
                .st-key-pin_edit_panel [data-testid="stColumn"] {
                    align-self: flex-start !important;
                }
                </style>""", unsafe_allow_html=True)
                render_detail()
        elif ss.new_pin:
            render_detail()
        else:
            with st.container():
                st.fragment(render_detail)()
