# -*- coding: utf-8 -*-
"""Récupération locale des contenus de séance d'Histoire depuis École Directe.

La connexion est toujours effectuée manuellement dans Firefox. Le programme ne
collecte ni ne stocke le mot de passe. Le jeton de session éventuel est gardé
uniquement en mémoire pendant l'exécution.

Fonctionnement :
- progression conservée entre les exécutions (historique écrit après chaque date) ;
- reprise automatique là où la précédente exécution s'est arrêtée ;
- détection des modifications : un contenu ancien modifié remplace l'ancienne
  version au lieu d'ajouter un doublon ;
- copie de sauvegarde du document Word avant chaque actualisation ;
- export Word (.docx) et texte (.txt) ;
- bilan détaillé à la fin de chaque exécution (logs/bilan_...json).
"""

from __future__ import annotations

import argparse
import asyncio
import base64
import hashlib
import json
import logging
import os
import re
import shutil
import sys
import time
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from html import unescape
from logging.handlers import RotatingFileHandler
from pathlib import Path
from typing import Any, Iterable
from urllib.parse import urlencode

from bs4 import BeautifulSoup, NavigableString, Tag
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent
CONFIG_PATH = ROOT / "config.json"
HISTORY_PATH = ROOT / "historique_seances.json"
DOCX_PATH = ROOT / "Cours_Histoire_EcoleDirecte.docx"
TXT_PATH = ROOT / "Cours_Histoire_EcoleDirecte.txt"
LOG_DIR = ROOT / "logs"
BACKUP_DIR = ROOT / "backups"

DEFAULT_CONFIG: dict[str, Any] = {
    "cahier_url": "https://www.ecoledirecte.com/E/14619/CahierDeTexte",
    "start_date": "2026-09-01",
    "end_date": None,
    "weekdays": [0, 2, 4],  # lundi=0, mercredi=2, vendredi=4
    "api_version": "7.12.1",
    "fallback_api_versions": ["4.75.0"],
    "account_id": None,
    "request_pause_seconds": 0.45,
    "browser_profile": "firefox_profile",
    "navigation_timeout_ms": 60000,
    "refresh_recent_days": 10,  # Jours récents re-vérifiés pour détecter une modification.
    "keep_backups": 10,  # Nombre de sauvegardes Word conservées dans backups/.
    "txt_export": True,  # Export parallèle en .txt (import facile dans ChatGPT).
}

LOGGER = logging.getLogger("ecoledirecte_cours_histoire")

DATE_STATUT_COURS = "cours"
DATE_STATUT_VIDE = "vide"
DATE_STATUT_ECHEC = "echec"


class ExtractionError(Exception):
    """Erreur contrôlée pendant l'extraction."""


class AuthenticationError(ExtractionError):
    """La session ou le jeton d'authentification n'est pas disponible."""


@dataclass
class AuthCapture:
    """Capture temporairement les éléments d'authentification issus du navigateur."""

    token: str | None = None
    observed_account_id: str | None = None
    accounts: list[dict[str, Any]] = field(default_factory=list)
    user_agent: str | None = None

    def attach(self, page: Any) -> None:
        page.on("request", self._on_request)
        page.on("response", lambda response: asyncio.create_task(self._on_response(response)))

    def _on_request(self, request: Any) -> None:
        url = request.url
        if "ecoledirecte.com" not in url.lower():
            return
        try:
            headers = request.headers
        except Exception:
            headers = {}
        token = headers.get("x-token") or headers.get("X-Token")
        if token and len(str(token)) > 20:
            self.token = str(token)
        ua = headers.get("user-agent") or headers.get("User-Agent")
        if ua:
            self.user_agent = str(ua)
        match = re.search(r"/v3/(?:Eleves|eleves)/(\d+)/", url, re.IGNORECASE)
        if match:
            self.observed_account_id = match.group(1)

    async def _on_response(self, response: Any) -> None:
        url = response.url
        if "ecoledirecte.com" not in url.lower() or "/v3/" not in url.lower():
            return
        try:
            payload = await response.json()
        except Exception:
            return
        if not isinstance(payload, dict):
            return
        token = payload.get("token")
        if isinstance(token, str) and len(token) > 20:
            self.token = token
        data = payload.get("data")
        if isinstance(data, dict):
            possible_accounts = data.get("accounts")
            if isinstance(possible_accounts, list):
                self.accounts = [a for a in possible_accounts if isinstance(a, dict)]


# ------------------------------ Configuration ------------------------------


def load_config() -> dict[str, Any]:
    if not CONFIG_PATH.exists():
        save_config(DEFAULT_CONFIG.copy())
    try:
        user_config = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise ExtractionError(f"Impossible de lire config.json : {exc}") from exc
    if not isinstance(user_config, dict):
        raise ExtractionError("config.json doit contenir un objet JSON.")
    config = DEFAULT_CONFIG.copy()
    config.update(user_config)
    return config


def save_config(config: dict[str, Any]) -> None:
    CONFIG_PATH.write_text(
        json.dumps(config, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )


def setup_logging() -> None:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    LOGGER.setLevel(logging.INFO)
    LOGGER.handlers.clear()
    formatter = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")

    console = logging.StreamHandler(sys.stdout)
    console.setFormatter(formatter)
    LOGGER.addHandler(console)

    file_handler = RotatingFileHandler(
        LOG_DIR / "execution.log", maxBytes=1_000_000, backupCount=3, encoding="utf-8"
    )
    file_handler.setFormatter(formatter)
    LOGGER.addHandler(file_handler)


def requested_dates(config: dict[str, Any], today: date | None = None) -> list[date]:
    start = date.fromisoformat(str(config["start_date"]))
    current = today or date.today()
    configured_end = config.get("end_date")
    end = date.fromisoformat(configured_end) if configured_end else current
    end = min(end, current)  # Ne jamais interroger des dates futures.
    weekdays = {int(x) for x in config.get("weekdays", [0, 2, 4])}
    if any(day < 0 or day > 6 for day in weekdays):
        raise ExtractionError("Les jours de la semaine dans config.json doivent être compris entre 0 et 6.")
    if end < start:
        return []
    result: list[date] = []
    cursor = start
    while cursor <= end:
        if cursor.weekday() in weekdays:
            result.append(cursor)
        cursor += timedelta(days=1)
    return result


def select_dates_to_fetch(
    config: dict[str, Any], history: dict[str, Any], full_mode: bool = False
) -> list[date]:
    """Choisit les dates à consulter selon la progression déjà enregistrée.

    Sans mode complet, seules les dates jamais vérifiées ou restées en échec
    sont consultées, complétées par les jours récents re-vérifiés pour
    détecter une éventuelle modification d'un contenu déjà récupéré.
    """
    base = requested_dates(config)
    if full_mode:
        return base
    checked = history.get("checked_dates", {})
    if not isinstance(checked, dict):
        checked = {}
    pending = [
        day
        for day in base
        if str(checked.get(day.isoformat(), {}).get("statut", "")) not in {DATE_STATUT_COURS, DATE_STATUT_VIDE}
    ]
    try:
        refresh_days = int(config.get("refresh_recent_days", 10))
    except (TypeError, ValueError):
        refresh_days = 10
    recent = base[-refresh_days:] if refresh_days > 0 else []
    return list(dict.fromkeys(pending + recent))


# ----------------------------- Données de cours -----------------------------


def _looks_like_base64(value: str) -> bool:
    compact = re.sub(r"\s+", "", value)
    return (
        len(compact) >= 8
        and len(compact) % 4 == 0
        and re.fullmatch(r"[A-Za-z0-9+/]*={0,2}", compact) is not None
    )


def decode_content(value: Any) -> tuple[str, bool]:
    """Décode le champ contenu de l'API (souvent du HTML en Base64).

    Renvoie (contenu, décodage_fiable).
    """
    if value is None:
        return "", False
    if not isinstance(value, str):
        value = str(value)
    raw = value.strip()
    if not raw:
        return "", False
    if _looks_like_base64(raw) and "<" not in raw and ">" not in raw:
        compact = re.sub(r"\s+", "", raw)
        try:
            decoded = base64.b64decode(compact, validate=True).decode("utf-8", errors="replace")
            # Écarte un décodage accidentel de texte non encodé.
            if decoded and sum(ch.isprintable() or ch in "\r\n\t" for ch in decoded) / len(decoded) > 0.85:
                return unescape(decoded), True
        except Exception:
            pass
    return unescape(raw), False


def html_to_plain_text(html: str) -> str:
    soup = BeautifulSoup(html or "", "html.parser")
    for node in soup(["script", "style", "noscript"]):
        node.decompose()
    text = soup.get_text(" ", strip=True)
    return re.sub(r"\s+", " ", text).strip()


def content_is_complete(html: str, plain: str) -> bool:
    """Vérification d'intégrité avant enregistrement d'un contenu."""
    if not plain or not html.strip():
        return False
    if plain.count("\ufffd") > max(2, len(plain) // 20):
        return False  # Trop de caractères de remplacement : décodage douteux.
    return True


def is_history_subject(subject: str, subject_code: str = "") -> bool:
    normalized = (subject or "").casefold()
    code = (subject_code or "").casefold()
    # Ne retient pas la géographie seule. Les intitulés mixtes Histoire-Géographie
    # sont retenus car ils correspondent à une matière commune.
    return "histoire" in normalized or code.startswith("hist") or "hist" in code


def extract_history_lessons(api_data: Any, requested_day: date) -> list[dict[str, Any]]:
    """Extrait uniquement le champ Contenu de séance, jamais le devoir à faire."""
    if not isinstance(api_data, dict):
        return []
    returned_date = api_data.get("date")
    expected = requested_day.isoformat()
    if returned_date and str(returned_date)[:10] != expected:
        LOGGER.warning(
            "La réponse pour %s indique la date %s : réponse ignorée pour éviter une mauvaise association.",
            expected,
            returned_date,
        )
        return []

    subjects = api_data.get("matieres") or api_data.get("matieresDuJour") or []
    if not isinstance(subjects, list):
        return []

    extracted: list[dict[str, Any]] = []
    for index, matter in enumerate(subjects):
        if not isinstance(matter, dict):
            continue
        subject = str(matter.get("matiere") or matter.get("libelleMatiere") or "").strip()
        subject_code = str(matter.get("codeMatiere") or "").strip()
        if not is_history_subject(subject, subject_code):
            continue

        # On lit exclusivement le champ directement rattaché à la matière.
        # Le champ éventuellement présent dans "aFaire" est volontairement ignoré :
        # il appartient à la partie travail à faire / contenu prévisionnel.
        direct_block = matter.get("contenuDeSeance")
        content_encoded = direct_block.get("contenu") if isinstance(direct_block, dict) else None
        html, decode_ok = decode_content(content_encoded)
        plain = html_to_plain_text(html)
        if not content_is_complete(html, plain):
            # Aucun intitulé ni contenu inventé : les séances vides sont ignorées.
            if decode_ok and plain:
                LOGGER.warning(
                    "Contenu du %s (matière %s) écarté : intégrité douteuse après décodage.",
                    expected,
                    subject,
                )
            continue

        lesson_id = matter.get("id")
        if lesson_id is None and isinstance(direct_block, dict):
            lesson_id = direct_block.get("idDevoir")
        if lesson_id is None and isinstance(matter.get("aFaire"), dict):
            lesson_id = matter["aFaire"].get("idDevoir")
        entity = str(matter.get("entityLibelle") or matter.get("classe") or matter.get("groupe") or "").strip()
        teacher = str(matter.get("nomProf") or matter.get("prof") or "").strip()
        if lesson_id is None:
            lesson_identity = f"{subject}|{entity}|{teacher}|{index}"
        else:
            lesson_identity = str(lesson_id)

        content_hash = hashlib.sha256(plain.encode("utf-8")).hexdigest()
        extracted.append(
            {
                "date": expected,
                "lesson_id": str(lesson_id) if lesson_id is not None else "",
                "lesson_identity": lesson_identity,
                "matiere": subject,
                "code_matiere": subject_code,
                "classe_groupe": entity,
                "professeur": teacher,
                "contenu_html": html,
                "contenu_texte": plain,
                "empreinte_contenu": content_hash,
                "recupere_le": datetime.now().astimezone().isoformat(timespec="seconds"),
            }
        )
    return extracted


def dedupe_records(records: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], int]:
    """Ne conserve que la version la plus récente de chaque séance.

    Les historiques créés par les versions précédentes du programme pouvaient
    garder plusieurs versions d'une même séance : le document Word doit
    n'afficher que la plus récente.
    """
    best: dict[tuple[str, str], dict[str, Any]] = {}
    for record in records:
        if not isinstance(record, dict):
            continue
        key = record_key(record)
        current = best.get(key)
        if current is None or str(record.get("recupere_le", "")) >= str(current.get("recupere_le", "")):
            best[key] = record
    deduped = sorted(
        best.values(),
        key=lambda r: (
            str(r.get("date", "")),
            str(r.get("lesson_identity", "")),
            str(r.get("recupere_le", "")),
        ),
    )
    return deduped, max(0, len(records) - len(deduped))


def load_history() -> dict[str, Any]:
    if not HISTORY_PATH.exists():
        return {"schema_version": 2, "updated_at": None, "records": [], "checked_dates": {}}
    try:
        data = json.loads(HISTORY_PATH.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise ExtractionError(f"L'historique JSON est illisible : {exc}") from exc
    if not isinstance(data, dict) or not isinstance(data.get("records"), list):
        raise ExtractionError("historique_seances.json n'a pas le format attendu.")
    data.setdefault("schema_version", 2)
    if not isinstance(data.get("checked_dates"), dict):
        data["checked_dates"] = {}
    records, removed = dedupe_records(data["records"])
    if removed:
        LOGGER.warning(
            "%s ancienne(s) version(s) de séance(s) supprimée(s) de l'historique : "
            "seule la version la plus récente de chaque cours est conservée.",
            removed,
        )
        data["records"] = records
    return data


def record_key(record: dict[str, Any]) -> tuple[str, str]:
    return (str(record.get("date", "")), str(record.get("lesson_identity", "")))


def apply_records(
    history: dict[str, Any], new_records: Iterable[dict[str, Any]]
) -> tuple[int, int, int]:
    """Fusionne les enregistrements dans l'historique.

    Une même séance (même date + même identité) dont l'empreinte change
    remplace l'ancienne version : pas de doublon, l'ancien contenu est mis
    à jour. Renvoie (ajouts, mises_a_jour, inchangés).
    """
    records = history.setdefault("records", [])
    index_by_key: dict[tuple[str, str], int] = {}
    for position, existing in enumerate(records):
        if isinstance(existing, dict):
            index_by_key[record_key(existing)] = position

    added = updated = unchanged = 0
    for record in new_records:
        key = record_key(record)
        if key in index_by_key:
            position = index_by_key[key]
            previous = records[position]
            if previous.get("empreinte_contenu") != record.get("empreinte_contenu"):
                record["modifie_le"] = record.get("recupere_le", "")
                record["version_precedente_du"] = previous.get("recupere_le", "")
                records[position] = record
                updated += 1
            else:
                unchanged += 1
        else:
            index_by_key[key] = len(records)
            records.append(record)
            added += 1

    history["records"] = sorted(
        records,
        key=lambda r: (
            str(r.get("date", "")),
            str(r.get("lesson_identity", "")),
            str(r.get("recupere_le", "")),
        ),
    )
    history["updated_at"] = datetime.now().astimezone().isoformat(timespec="seconds")
    return added, updated, unchanged


def mark_date(history: dict[str, Any], day: date, statut: str) -> None:
    checked = history.setdefault("checked_dates", {})
    checked[day.isoformat()] = {
        "statut": statut,
        "verifie_le": datetime.now().astimezone().isoformat(timespec="seconds"),
    }


def _replace_with_retry(source: Path, target: Path, attempts: int = 6, delay: float = 0.3) -> None:
    """Remplace un fichier en réessayant : Windows peut verrouiller la cible
    quelques secondes (antivirus, OneDrive, fichier ouvert ailleurs)."""
    for attempt in range(attempts):
        try:
            source.replace(target)
            return
        except PermissionError:
            if attempt == attempts - 1:
                break
            time.sleep(delay)
    try:
        shutil.copyfile(source, target)
        source.unlink(missing_ok=True)
    except PermissionError as exc:
        raise ExtractionError(
            f"Impossible de mettre à jour {target.name} : le fichier est utilisé par un autre "
            "programme (Bloc-notes, Excel, synchronisation OneDrive ou antivirus). Ferme-le, "
            "attends quelques secondes puis relance : la progression est conservée."
        ) from exc


def write_history(history: dict[str, Any]) -> None:
    temporary = HISTORY_PATH.with_name(f"{HISTORY_PATH.name}.{os.getpid()}.tmp")
    temporary.write_text(json.dumps(history, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    _replace_with_retry(temporary, HISTORY_PATH)


# ------------------------------- Document Word -------------------------------


def _add_inline(node: Any, paragraph: Any, style: dict[str, bool] | None = None) -> None:
    style = style or {}
    if isinstance(node, NavigableString):
        text = str(node)
        if text:
            run = paragraph.add_run(text)
            run.bold = style.get("bold", False)
            run.italic = style.get("italic", False)
            run.underline = style.get("underline", False)
            if style.get("code"):
                run.font.name = "Consolas"
                run.font.size = Pt(9)
            if style.get("superscript"):
                run.font.superscript = True
            if style.get("subscript"):
                run.font.subscript = True
        return
    if not isinstance(node, Tag):
        return
    name = node.name.lower()
    if name in {"script", "style", "noscript"}:
        return
    if name == "br":
        paragraph.add_run().add_break()
        return
    child_style = dict(style)
    if name in {"b", "strong"}:
        child_style["bold"] = True
    elif name in {"i", "em"}:
        child_style["italic"] = True
    elif name == "u":
        child_style["underline"] = True
    elif name in {"code", "pre", "kbd"}:
        child_style["code"] = True
    elif name == "sup":
        child_style["superscript"] = True
    elif name == "sub":
        child_style["subscript"] = True
    for child in node.children:
        _add_inline(child, paragraph, child_style)


def _render_list(document: Document, tag: Tag, level: int = 0) -> None:
    ordered = tag.name.lower() == "ol"
    for item in tag.find_all("li", recursive=False):
        style_name = "List Number" if ordered else "List Bullet"
        paragraph = document.add_paragraph(style=style_name)
        if level:
            paragraph.paragraph_format.left_indent = Cm(0.65 * level)
        for child in item.children:
            if isinstance(child, Tag) and child.name.lower() in {"ul", "ol"}:
                continue
            if isinstance(child, Tag) and child.name.lower() in {"p", "div"}:
                for inner in child.children:
                    _add_inline(inner, paragraph)
            else:
                _add_inline(child, paragraph)
        for nested in item.find_all(["ul", "ol"], recursive=False):
            _render_list(document, nested, level + 1)


def _render_table(document: Document, table_tag: Tag) -> None:
    rows = table_tag.find_all("tr")
    if not rows:
        return
    cell_rows = [row.find_all(["th", "td"], recursive=False) for row in rows]
    max_cols = max((len(row) for row in cell_rows), default=0)
    if max_cols == 0:
        return
    table = document.add_table(rows=0, cols=max_cols)
    table.style = "Table Grid"
    for row_index, cells in enumerate(cell_rows):
        out_cells = table.add_row().cells
        for col_index, cell_tag in enumerate(cells):
            cell = out_cells[col_index]
            cell.text = ""
            p = cell.paragraphs[0]
            for child in cell_tag.children:
                _add_inline(child, p, {"bold": cell_tag.name.lower() == "th" or row_index == 0})


def _render_block_node(document: Document, node: Any) -> None:
    if isinstance(node, NavigableString):
        text = str(node).strip()
        if text:
            document.add_paragraph(text)
        return
    if not isinstance(node, Tag):
        return
    name = node.name.lower()
    if name in {"script", "style", "noscript"}:
        return
    if name == "table":
        _render_table(document, node)
        return
    if name in {"ul", "ol"}:
        _render_list(document, node)
        return
    if name in {"p", "h1", "h2", "h3", "h4", "h5", "h6", "blockquote", "pre"}:
        style_name = {
            "h1": "Heading 2", "h2": "Heading 2", "h3": "Heading 3",
            "h4": "Heading 4", "h5": "Normal", "h6": "Normal",
            "blockquote": "Quote", "pre": "No Spacing",
        }.get(name, "Normal")
        paragraph = document.add_paragraph(style=style_name)
        if name == "blockquote":
            paragraph.paragraph_format.left_indent = Cm(0.7)
        for child in node.children:
            _add_inline(child, paragraph, {"code": name == "pre"})
        return

    # Conteneur (div, section, article...) : traite les blocs séparément et
    # regroupe les fragments inline en paragraphes sans écraser les listes.
    inline_buffer: list[Any] = []

    def flush_inline() -> None:
        if not inline_buffer:
            return
        if all(isinstance(n, NavigableString) and not str(n).strip() for n in inline_buffer):
            inline_buffer.clear()
            return
        paragraph = document.add_paragraph()
        for inline_node in inline_buffer:
            _add_inline(inline_node, paragraph)
        inline_buffer.clear()

    block_names = {"p", "div", "section", "article", "main", "ul", "ol", "table", "h1", "h2", "h3", "h4", "h5", "h6", "blockquote", "pre"}
    for child in node.children:
        if isinstance(child, Tag) and child.name.lower() in block_names:
            flush_inline()
            _render_block_node(document, child)
        else:
            inline_buffer.append(child)
    flush_inline()


def add_html_to_document(document: Document, html: str) -> None:
    soup = BeautifulSoup(html or "", "html.parser")
    for node in soup(["script", "style", "noscript"]):
        node.decompose()
    root = soup.body if soup.body else soup
    for child in root.children:
        _render_block_node(document, child)


def format_date_fr(iso_date: str) -> str:
    try:
        value = date.fromisoformat(iso_date)
    except (TypeError, ValueError):
        return iso_date
    days = ["lundi", "mardi", "mercredi", "jeudi", "vendredi", "samedi", "dimanche"]
    months = ["janvier", "février", "mars", "avril", "mai", "juin", "juillet", "août", "septembre", "octobre", "novembre", "décembre"]
    return f"{days[value.weekday()].capitalize()} {value.day} {months[value.month - 1]} {value.year}"


def backup_document(keep: int = 10) -> Path | None:
    """Copie le document Word existant dans backups/ avant actualisation."""
    if not DOCX_PATH.exists():
        return None
    try:
        keep = max(1, int(keep))
    except (TypeError, ValueError):
        keep = 10
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    destination = BACKUP_DIR / f"Cours_Histoire_{stamp}.docx"
    shutil.copy2(DOCX_PATH, destination)
    existing = sorted(BACKUP_DIR.glob("Cours_Histoire_*.docx"))
    for old in existing[:-keep]:
        try:
            old.unlink()
        except OSError:
            pass
    return destination


def add_toc(document: Document) -> None:
    """Insère un sommaire interactif (champ TOC Word) listant les dates.

    Les entrées sont cliquables. Word remplit le sommaire à l'ouverture du
    document (mise à jour automatique des champs activée plus bas).
    """
    heading = document.add_heading("Sommaire", level=1)
    heading.paragraph_format.space_before = Pt(6)
    paragraph = document.add_paragraph()
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = r'TOC \o "1-1" \h \z \u'
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    placeholder = OxmlElement("w:t")
    placeholder.text = "Sommaire en cours de génération…"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instruction)
    run._r.append(separate)
    run._r.append(placeholder)
    run._r.append(end)
    hint = document.add_paragraph()
    hint_run = hint.add_run("Astuce : si le sommaire reste vide, clic droit dessus → « Mettre à jour les champs ».")
    hint_run.italic = True
    hint_run.font.size = Pt(8.5)
    hint_run.font.color.rgb = RGBColor(120, 120, 120)


def enable_field_update_on_open(document: Document) -> None:
    """Demande à Word de rafraîchir le sommaire à chaque ouverture."""
    settings = document.settings.element
    for existing in settings.findall(qn("w:updateFields")):
        settings.remove(existing)
    update = OxmlElement("w:updateFields")
    update.set(qn("w:val"), "true")
    settings.append(update)


def remove_empty_paragraphs(document: Document) -> int:
    """Supprime les lignes vides parasites laissées par le HTML d'origine."""
    removed = 0
    for paragraph in list(document.paragraphs):
        if paragraph.text.strip():
            continue
        if paragraph._p.findall(".//" + qn("w:drawing")):
            continue
        if paragraph.style.name.startswith("List"):
            continue
        previous = paragraph._p.getprevious()
        following = paragraph._p.getnext()
        if (
            previous is not None
            and following is not None
            and previous.tag == qn("w:tbl")
            and following.tag == qn("w:tbl")
        ):
            continue
        paragraph._p.getparent().remove(paragraph._p)
        removed += 1
    return removed


def build_docx(records: list[dict[str, Any]], output_path: Path = DOCX_PATH) -> None:
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Cm(1.8)
    section.bottom_margin = Cm(1.8)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)

    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(10.5)
    normal.paragraph_format.space_after = Pt(5)
    for style_name in ["Heading 1", "Heading 2", "Heading 3", "Heading 4"]:
        doc.styles[style_name].font.name = "Arial"

    title = doc.add_heading("Cours d'Histoire", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle = doc.add_paragraph("École Directe — contenus de séance récupérés")
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if records:
        dates = [str(r.get("date", "")) for r in records if r.get("date")]
        if dates:
            range_line = doc.add_paragraph(f"Période couverte : {format_date_fr(min(dates))} au {format_date_fr(max(dates))}")
            range_line.alignment = WD_ALIGN_PARAGRAPH.CENTER
    else:
        note = doc.add_paragraph("Aucun contenu de séance d'Histoire n'a encore été récupéré. Lance DEMARRER.bat après installation.")
        note.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph()
    add_toc(doc)
    last_date = None
    version_counts: dict[tuple[str, str], int] = {}
    for record in records:
        day = str(record.get("date", ""))
        identity = str(record.get("lesson_identity", ""))
        group_key = (day, identity)
        version_counts[group_key] = version_counts.get(group_key, 0) + 1
        version_number = version_counts[group_key]

        if day != last_date:
            heading = doc.add_heading(format_date_fr(day), level=1)
            heading.paragraph_format.space_before = Pt(18)
            last_date = day

        descriptor = [str(record.get("matiere", "Histoire"))]
        if record.get("classe_groupe"):
            descriptor.append(str(record["classe_groupe"]))
        if record.get("professeur"):
            descriptor.append(f"Professeur : {record['professeur']}")
        meta = doc.add_paragraph(" | ".join(descriptor))
        meta.paragraph_format.space_after = Pt(3)
        for run in meta.runs:
            run.bold = True
            run.font.color.rgb = RGBColor(70, 70, 70)

        if record.get("modifie_le"):
            note = doc.add_paragraph(f"Contenu mis à jour le {record['modifie_le']}")
            note.paragraph_format.space_after = Pt(4)
            for run in note.runs:
                run.italic = True
                run.font.size = Pt(8.5)
        elif version_number > 1:
            note = doc.add_paragraph(f"Version {version_number} — ajoutée le {record.get('recupere_le', 'date inconnue')}")
            note.paragraph_format.space_after = Pt(4)
            for run in note.runs:
                run.italic = True
                run.font.size = Pt(8.5)
        add_html_to_document(doc, str(record.get("contenu_html", "")))

    # En-tête et pied de page sobres.
    header = section.header.paragraphs[0]
    header.text = "École Directe — Cours d'Histoire"
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for run in header.runs:
        run.font.size = Pt(8)
        run.font.color.rgb = RGBColor(120, 120, 120)

    footer = section.footer.paragraphs[0]
    footer.text = "Document généré localement — lecture seule"
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in footer.runs:
        run.font.size = Pt(8)
        run.font.color.rgb = RGBColor(120, 120, 120)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    remove_empty_paragraphs(doc)
    enable_field_update_on_open(doc)
    temporary_path = output_path.with_name(f"{output_path.name}.{os.getpid()}.tmp")
    doc.save(temporary_path)
    _replace_with_retry(temporary_path, output_path)


def build_txt(records: list[dict[str, Any]], output_path: Path = TXT_PATH) -> None:
    """Export texte simple, adapté à un copier-coller dans ChatGPT."""
    lines: list[str] = [
        "COURS D'HISTOIRE — ÉCOLE DIRECTE",
        "Contenus de séance (export texte)",
        "",
    ]
    last_date: str | None = None
    for record in records:
        day = str(record.get("date", ""))
        if day != last_date:
            lines.append("=" * 60)
            lines.append(format_date_fr(day).upper())
            lines.append("=" * 60)
            last_date = day
        descriptor = [str(record.get("matiere", "Histoire"))]
        if record.get("classe_groupe"):
            descriptor.append(str(record["classe_groupe"]))
        if record.get("professeur"):
            descriptor.append(f"Professeur : {record['professeur']}")
        lines.append(" | ".join(descriptor))
        lines.append(str(record.get("contenu_texte", "")))
        lines.append("")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text("\n".join(lines), encoding="utf-8")


def write_bilan(summary: dict[str, Any]) -> Path:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = LOG_DIR / f"bilan_{stamp}.json"
    path.write_text(json.dumps(summary, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return path


# ----------------------------- Session / API -----------------------------


def _account_id_from_account(account: dict[str, Any]) -> str | None:
    value = account.get("id") or account.get("idEleve") or account.get("idCompte")
    return str(value) if value is not None else None


def _has_cdt_module(account: dict[str, Any]) -> bool:
    modules = account.get("modules")
    if not isinstance(modules, list):
        return True  # Anciennes réponses : le module n'est pas toujours fourni.
    for module in modules:
        if isinstance(module, dict) and module.get("code") == "CAHIER_DE_TEXTES":
            return bool(module.get("enable", True))
    return False


def choose_account_id(capture: AuthCapture, config: dict[str, Any]) -> str:
    if config.get("account_id"):
        return str(config["account_id"])
    if capture.observed_account_id:
        account_id = capture.observed_account_id
        config["account_id"] = account_id
        save_config(config)
        return account_id

    candidates: list[tuple[str, dict[str, Any]]] = []
    seen: set[str] = set()
    for account in capture.accounts:
        account_id = _account_id_from_account(account)
        if account_id and account_id not in seen and _has_cdt_module(account):
            candidates.append((account_id, account))
            seen.add(account_id)
    if len(candidates) == 1:
        config["account_id"] = candidates[0][0]
        save_config(config)
        return candidates[0][0]
    if len(candidates) > 1:
        print("\nPlusieurs comptes compatibles avec le cahier de textes ont été détectés :")
        for index, (account_id, account) in enumerate(candidates, start=1):
            type_compte = str(account.get("typeCompte") or account.get("type") or "compte")
            print(f"  {index}. {type_compte} — identifiant interne {account_id}")
        while True:
            choice = input("Numéro du compte élève à utiliser (choix mémorisé dans config.json) : ").strip()
            if choice.isdigit() and 1 <= int(choice) <= len(candidates):
                selected = candidates[int(choice) - 1][0]
                config["account_id"] = selected
                save_config(config)
                return selected
            print("Choix invalide.")
    raise AuthenticationError(
        "Le jeton a été capturé, mais l'identifiant du compte élève n'a pas été détecté. "
        "Ouvre le Cahier de textes dans Firefox, actualise la page puis relance le programme. "
        "Le script n'essaiera pas de deviner quel compte utiliser."
    )


async def discover_token_from_storage(page: Any) -> str | None:
    try:
        values = await page.evaluate(
            """() => {
              const found = [];
              for (const storage of [window.localStorage, window.sessionStorage]) {
                for (let i = 0; i < storage.length; i++) {
                  const key = storage.key(i) || '';
                  const value = storage.getItem(key) || '';
                  if (/token|auth/i.test(key) && value.length > 20) found.push(value);
                }
              }
              return found;
            }"""
        )
        if isinstance(values, list):
            for value in values:
                if isinstance(value, str) and len(value) > 20 and " " not in value:
                    return value
    except Exception:
        pass
    return None


async def acquire_browser_session(config: dict[str, Any]) -> tuple[Any, Any, AuthCapture, str]:
    try:
        from playwright.async_api import async_playwright
    except ImportError as exc:
        raise ExtractionError("Playwright n'est pas installé. Lance INSTALLER.bat.") from exc

    profile_dir = (ROOT / str(config.get("browser_profile", "firefox_profile"))).resolve()
    profile_dir.mkdir(parents=True, exist_ok=True)
    capture = AuthCapture()
    playwright = await async_playwright().start()
    try:
        context = await playwright.firefox.launch_persistent_context(
            user_data_dir=str(profile_dir),
            headless=False,
            viewport={"width": 1440, "height": 900},
            firefox_user_prefs={"signon.rememberSignons": False},
        )
    except Exception:
        await playwright.stop()
        raise

    context.set_default_timeout(15000)
    context.on("page", capture.attach)
    page = context.pages[0] if context.pages else await context.new_page()
    capture.attach(page)

    url = str(config.get("cahier_url") or DEFAULT_CONFIG["cahier_url"])
    LOGGER.info("Ouverture du cahier de textes dans Firefox.")
    try:
        await page.goto(url, wait_until="domcontentloaded", timeout=int(config.get("navigation_timeout_ms", 60000)))
    except Exception as exc:
        LOGGER.warning("Le chargement initial a rencontré un problème : %s", exc)

    await page.wait_for_timeout(5000)
    if not capture.token:
        print("\nConnexion École Directe requise dans la fenêtre Firefox.")
        print("Connecte-toi manuellement et réponds toi-même aux éventuelles vérifications.")
        print("Quand le cahier de textes est affiché, reviens ici et appuie sur Entrée.")
        await asyncio.to_thread(input, "Appuie sur Entrée après la connexion : ")
        await page.wait_for_timeout(3000)

    if not capture.token:
        capture.token = await discover_token_from_storage(page)
    if not capture.token:
        await context.close()
        await playwright.stop()
        raise AuthenticationError(
            "Aucun jeton de session n'a été détecté après la connexion. "
            "Le site a peut-être modifié son mécanisme d'authentification. "
            "Aucun cours n'a été déclaré récupéré. Consulte logs/execution.log."
        )

    user_agent = capture.user_agent
    if not user_agent:
        try:
            user_agent = await page.evaluate("() => navigator.userAgent")
        except Exception:
            user_agent = "Mozilla/5.0"
    return playwright, context, capture, str(user_agent)


async def api_get_day(
    context: Any,
    capture: AuthCapture,
    user_agent: str,
    account_id: str,
    day: date,
    config: dict[str, Any],
) -> dict[str, Any]:
    base = "https://api.ecoledirecte.com/v3"
    versions = [str(config.get("api_version") or "7.12.1")] + [
        str(v) for v in config.get("fallback_api_versions", [])
    ]
    last_error = ""
    for version in versions:
        params = urlencode({"verbe": "get", "v": version})
        endpoint = f"{base}/Eleves/{account_id}/cahierdetexte/{day.isoformat()}.awp?{params}"
        headers = {
            "X-Token": str(capture.token),
            "User-Agent": user_agent,
            "Accept": "application/json, text/plain, */*",
            "Origin": "https://www.ecoledirecte.com",
            "Referer": str(config.get("cahier_url", DEFAULT_CONFIG["cahier_url"])),
        }
        try:
            response = await context.request.post(
                endpoint,
                form={"data": json.dumps({}, separators=(",", ":"))},
                headers=headers,
                timeout=30000,
            )
        except Exception as exc:
            last_error = f"erreur réseau : {exc}"
            continue
        if response.status == 429:
            await asyncio.sleep(2.0)
            last_error = "limitation temporaire des requêtes (HTTP 429)"
            continue
        if response.status >= 500:
            last_error = f"serveur HTTP {response.status}"
            continue
        try:
            payload = await response.json()
        except Exception:
            body_preview = (await response.text())[:250]
            last_error = f"réponse non JSON (HTTP {response.status}) : {body_preview}"
            continue
        if not isinstance(payload, dict):
            last_error = "format de réponse inattendu"
            continue

        refreshed_token = payload.get("token")
        if isinstance(refreshed_token, str) and len(refreshed_token) > 20:
            capture.token = refreshed_token
        code = payload.get("code")
        if str(code) == "200":
            data = payload.get("data")
            if isinstance(data, dict):
                return data
            if isinstance(data, list):
                return {"matieres": data, "date": day.isoformat()}
            return {"date": day.isoformat(), "matieres": []}
        if str(code) in {"520", "525"}:
            raise AuthenticationError(
                f"Session École Directe expirée ou jeton refusé (code {code}). "
                "Relance le programme et reconnecte-toi dans Firefox."
            )
        if str(code) == "517":
            last_error = f"version d'API refusée ({version})"
            continue
        last_error = f"code École Directe {code} : {payload.get('message', '')}"
        break
    raise ExtractionError(f"Échec pour le {day.isoformat()} : {last_error}")


async def run_extraction(config: dict[str, Any], full_mode: bool = False) -> dict[str, Any]:
    all_dates = requested_dates(config)
    if not all_dates:
        LOGGER.info("Aucune date à parcourir selon les paramètres.")
        return {"dates_consultees": 0}

    history = load_history()
    dates = select_dates_to_fetch(config, history, full_mode)
    if not dates:
        LOGGER.info("Tout est déjà à jour : aucune nouvelle date à vérifier.")
        return {"dates_consultees": 0}
    if full_mode:
        LOGGER.info(
            "MODE RÉCUPÉRATION COMPLÈTE : %s dates re-vérifiées, du %s au %s.",
            len(dates), dates[0].isoformat(), dates[-1].isoformat(),
        )
    else:
        LOGGER.info(
            "%s date(s) à consulter (reprise là où la dernière exécution s'est arrêtée).",
            len(dates),
        )

    summary: dict[str, Any] = {
        "demarre_le": datetime.now().astimezone().isoformat(timespec="seconds"),
        "mode": "complet" if full_mode else "reprise",
        "dates_ciblees": [d.isoformat() for d in dates],
        "dates_consultees": 0,
        "dates_sans_cours": [],
        "dates_en_echec": [],
        "cours_recuperes": 0,
        "ajouts": 0,
        "mises_a_jour": 0,
        "interruption": None,
    }

    playwright = context = None
    capture: AuthCapture | None = None
    total_records = 0
    try:
        playwright, context, capture, user_agent = await acquire_browser_session(config)
        account_id = choose_account_id(capture, config)
        LOGGER.info("Session détectée. Début de la lecture des contenus de séance.")
        total_records = len(history.get("records", []))

        for index, day in enumerate(dates, start=1):
            label = day.strftime("%d/%m/%Y")
            LOGGER.info("[%s/%s] Lecture du %s", index, len(dates), label)
            try:
                payload = await api_get_day(context, capture, user_agent, account_id, day, config)
                courses = extract_history_lessons(payload, day)
                added, updated, unchanged = apply_records(history, courses)
                total_records = len(history.get("records", []))
                summary["dates_consultees"] += 1
                summary["cours_recuperes"] += len(courses)
                summary["ajouts"] += added
                summary["mises_a_jour"] += updated
                if courses:
                    mark_date(history, day, DATE_STATUT_COURS)
                    LOGGER.info(
                        "  %s contenu(s) d'Histoire : %s nouveau(x), %s mis à jour (total historique : %s).",
                        len(courses), added, updated, total_records,
                    )
                else:
                    mark_date(history, day, DATE_STATUT_VIDE)
                    summary["dates_sans_cours"].append(day.isoformat())
                    LOGGER.info("  Aucun contenu de séance d'Histoire disponible pour cette date.")
            except AuthenticationError:
                summary["interruption"] = "session_expirée"
                summary["termine_le"] = datetime.now().astimezone().isoformat(timespec="seconds")
                write_history(history)
                write_bilan(summary)
                LOGGER.warning("Progression sauvegardée. Relance le programme après t'être reconnecté : la reprise se fera automatiquement.")
                raise
            except Exception as exc:
                mark_date(history, day, DATE_STATUT_ECHEC)
                summary["dates_en_echec"].append(day.isoformat())
                LOGGER.error("  Échec pour %s : %s (retenté à la prochaine exécution)", day.isoformat(), exc)
            # Sauvegarde incrémentale : la progression est conservée même en cas
            # d'interruption, et la reprise repart de la dernière date traitée.
            write_history(history)
            await asyncio.sleep(max(0.0, float(config.get("request_pause_seconds", 0.45))))

        all_records = history.get("records", [])
        if all_records or not DOCX_PATH.exists():
            backup = backup_document(config.get("keep_backups", 10))
            if backup:
                LOGGER.info("Sauvegarde de l'ancien document : %s", backup)
            build_docx(all_records, DOCX_PATH)
        else:
            LOGGER.warning(
                "L'historique est vide mais un document Word existe déjà : le document existant est conservé."
            )
        if config.get("txt_export", True) and all_records:
            build_txt(all_records, TXT_PATH)
            LOGGER.info("Export texte : %s", TXT_PATH)

        summary["termine_le"] = datetime.now().astimezone().isoformat(timespec="seconds")
        summary["total_seances_historique"] = total_records
        bilan_path = write_bilan(summary)
        LOGGER.info("BILAN : %s date(s) consultée(s), %s cours trouvé(s), %s ajout(s), %s mise(s) à jour.",
                    summary["dates_consultees"], summary["cours_recuperes"],
                    summary["ajouts"], summary["mises_a_jour"])
        if summary["dates_sans_cours"]:
            LOGGER.info("Dates sans cours d'Histoire (%s) : %s",
                        len(summary["dates_sans_cours"]), ", ".join(summary["dates_sans_cours"]))
        if summary["dates_en_echec"]:
            LOGGER.warning("Dates en échec, à retenter (%s) : %s",
                           len(summary["dates_en_echec"]), ", ".join(summary["dates_en_echec"]))
        LOGGER.info("Document Word : %s", DOCX_PATH)
        LOGGER.info("Historique : %s", HISTORY_PATH)
        LOGGER.info("Bilan détaillé : %s", bilan_path)
        return summary
    finally:
        if context is not None:
            try:
                await context.close()
            except Exception:
                pass
        if playwright is not None:
            try:
                await playwright.stop()
            except Exception:
                pass


# ----------------------------------- Tests -----------------------------------


def run_self_tests() -> int:
    """Tests hors ligne : dates, Base64, champ strict, fusion, sauvegardes, exports."""
    import tempfile
    from docx import Document as WordDocument

    tests_ok = 0
    test_day = date(2026, 9, 2)
    dates = requested_dates({"start_date": "2026-09-01", "end_date": "2026-09-07", "weekdays": [0, 2, 4]}, today=date(2026, 9, 7))
    assert [d.isoformat() for d in dates] == ["2026-09-02", "2026-09-04", "2026-09-07"]
    tests_ok += 1

    html = "<h2>La Révolution</h2><p><strong>1789</strong> : début.</p><ul><li>Cause A</li></ul>"
    encoded = base64.b64encode(html.encode("utf-8")).decode("ascii")
    decoded, decode_ok = decode_content(encoded)
    assert decode_ok and "Révolution" in decoded
    tests_ok += 1

    fixture = {
        "date": test_day.isoformat(),
        "matieres": [
            {
                "id": 12,
                "matiere": "HISTOIRE-GEOGRAPHIE",
                "codeMatiere": "H-G",
                "entityLibelle": "Première A",
                "nomProf": "Professeur",
                "contenuDeSeance": {"contenu": encoded},
                "aFaire": {
                    "contenu": "NE PAS INCLURE CE DEVOIR",
                    "contenuDeSeance": {"contenu": base64.b64encode(b"CONTENU PREVISIONNEL A IGNORER").decode("ascii")},
                },
            },
            {
                "id": 15,
                "matiere": "HISTOIRE",
                "codeMatiere": "HIST",
                "aFaire": {
                    "contenu": "DEVOIR A FAIRE",
                    "contenuDeSeance": {"contenu": base64.b64encode(b"NE PAS IMPORTER DEPUIS A FAIRE").decode("ascii")},
                },
            },
            {
                "id": 13,
                "matiere": "MATHEMATIQUES",
                "codeMatiere": "MATH",
                "contenuDeSeance": {"contenu": encoded},
            },
            {
                "id": 14,
                "matiere": "GEOGRAPHIE",
                "codeMatiere": "GEOG",
                "contenuDeSeance": {"contenu": encoded},
            },
        ],
    }
    lessons = extract_history_lessons(fixture, test_day)
    assert len(lessons) == 1
    assert lessons[0]["matiere"] == "HISTOIRE-GEOGRAPHIE"
    assert "1789" in lessons[0]["contenu_texte"]
    assert "NE PAS INCLURE" not in lessons[0]["contenu_texte"]
    assert "PREVISIONNEL" not in lessons[0]["contenu_texte"]
    assert "NE PAS IMPORTER" not in lessons[0]["contenu_texte"]
    tests_ok += 1

    store = {"records": [], "checked_dates": {}}
    added, updated, unchanged = apply_records(store, lessons)
    assert (added, updated, unchanged) == (1, 0, 0)
    added, updated, unchanged = apply_records(store, lessons)
    assert (added, updated, unchanged) == (0, 0, 1)

    modified = dict(lessons[0])
    modified["contenu_html"] = "<p>Contenu révisé par le professeur.</p>"
    modified["contenu_texte"] = "Contenu révisé par le professeur."
    modified["empreinte_contenu"] = hashlib.sha256(modified["contenu_texte"].encode("utf-8")).hexdigest()
    added, updated, unchanged = apply_records(store, [modified])
    assert (added, updated, unchanged) == (0, 1, 0)
    assert len(store["records"]) == 1
    assert store["records"][0]["contenu_texte"] == "Contenu révisé par le professeur."
    assert store["records"][0]["modifie_le"]
    tests_ok += 1

    old_version = dict(lessons[0])
    old_version["recupere_le"] = "2026-09-01T08:00:00+01:00"
    duplicate_old = dict(old_version)
    latest = dict(modified)
    latest["recupere_le"] = "2026-09-05T18:30:00+01:00"
    cleaned, removed = dedupe_records([old_version, latest, duplicate_old])
    assert removed == 2
    assert len(cleaned) == 1
    assert cleaned[0]["contenu_texte"] == "Contenu révisé par le professeur."
    tests_ok += 1

    history = {"records": [], "checked_dates": {}}
    config = {"start_date": "2026-09-01", "end_date": "2026-09-30", "weekdays": [0, 2, 4], "refresh_recent_days": 2}
    everything = select_dates_to_fetch(config, history)
    assert len(everything) == len(requested_dates(config, today=date.today()))
    mark_date(history, everything[0], DATE_STATUT_COURS)
    mark_date(history, everything[1], DATE_STATUT_ECHEC)
    resumed = select_dates_to_fetch(config, history)
    assert everything[0] not in resumed
    assert everything[1] in resumed
    assert select_dates_to_fetch(config, history, full_mode=True) == requested_dates(config, today=date.today())
    tests_ok += 1

    with tempfile.TemporaryDirectory() as temp_dir:
        temp_root = Path(temp_dir)
        global DOCX_PATH, TXT_PATH, BACKUP_DIR
        old_paths = (DOCX_PATH, TXT_PATH, BACKUP_DIR)
        DOCX_PATH = temp_root / "Cours.docx"
        TXT_PATH = temp_root / "Cours.txt"
        BACKUP_DIR = temp_root / "backups"
        try:
            path = temp_root / "test.docx"
            build_docx(store["records"], path)
            check = WordDocument(path)
            combined_text = "\n".join(p.text for p in check.paragraphs)
            assert "Cours d'Histoire" in combined_text
            assert "Contenu révisé par le professeur." in combined_text
            assert "Contenu mis à jour" in combined_text

            build_docx(store["records"], DOCX_PATH)
            backup_document(keep=2)
            assert len(sorted(BACKUP_DIR.glob("Cours_Histoire_*.docx"))) == 1
            backup_document(keep=2)
            backup_document(keep=2)
            backups = sorted(BACKUP_DIR.glob("Cours_Histoire_*.docx"))
            assert len(backups) == 2  # Rotation : seules les 2 plus récentes sont conservées.

            build_txt(store["records"], TXT_PATH)
            text = TXT_PATH.read_text(encoding="utf-8")
            assert "MERCREDI 2 SEPTEMBRE" in text.upper()
            assert "Contenu révisé par le professeur." in text
        finally:
            DOCX_PATH, TXT_PATH, BACKUP_DIR = old_paths
    tests_ok += 1

    print(f"Tests hors ligne réussis : {tests_ok}/7")
    return 0


async def async_main(args: argparse.Namespace) -> int:
    setup_logging()
    if args.self_test:
        return run_self_tests()
    config = load_config()
    try:
        summary = await run_extraction(config, full_mode=args.complet)
    except AuthenticationError as exc:
        LOGGER.error("AUTHENTIFICATION : %s", exc)
        print("\nLe programme s'est arrêté proprement. Relance DEMARRER.bat puis reconnecte-toi dans Firefox : la reprise reprendra à la dernière date traitée.")
        return 2
    except ExtractionError as exc:
        LOGGER.error("ERREUR : %s", exc)
        return 1
    except KeyboardInterrupt:
        LOGGER.warning("Interruption demandée par l'utilisateur. La progression est sauvegardée.")
        return 130
    except Exception:
        LOGGER.exception("Erreur inattendue.")
        return 1
    if summary.get("interruption"):
        return 2
    return 0


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Récupération des contenus de séance d'Histoire École Directe")
    parser.add_argument("--self-test", action="store_true", help="Exécute les tests hors ligne sans ouvrir Firefox.")
    parser.add_argument("--complet", action="store_true", help="Mode récupération complète : re-vérifie toutes les dates depuis la date de début.")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    try:
        exit_code = asyncio.run(async_main(args))
    except KeyboardInterrupt:
        exit_code = 130
    raise SystemExit(exit_code)


if __name__ == "__main__":
    main()
