# -*- coding: utf-8 -*-
"""Exercices SES — récupération hebdomadaire du sujet d'implication sur decodes.fr.

Le programme :
1. parcourt les chapitres de Première sur decodes.fr (API WordPress publique) ;
2. trouve, chapitre après chapitre, le doc d'implication le plus récent SANS
   « corr » dans le titre (= le sujet en cours, pas encore corrigé) ;
3. si c'est le même que la semaine précédente (vacances…), il ne fait rien ;
4. télécharge le PDF, en extrait le texte et prépare un fichier
   « Pour_ChatGPT_….txt » prêt à coller dans ChatGPT ou Le Chat pour obtenir
   le corrigé avec la mise en page demandée.

Aucun identifiant, aucun crédit : tout tourne en local, avec la connexion du PC.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import urllib.request
from pathlib import Path
from typing import Any, Callable

BASE = "https://www.decodes.fr"
API = BASE + "/wp-json/wp/v2"
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0 Safari/537.36",
    "Accept": "*/*",
}
ROOT = Path(__file__).resolve().parent
STATE_PATH = ROOT / "etat_exercices_ses.json"
OUT_DIR = ROOT / "Exercices_SES"
TIMEOUT = 40


def http_get(url: str, as_bytes: bool = False) -> Any:
    request = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(request, timeout=TIMEOUT) as response:
        data = response.read()
    if as_bytes:
        return data
    return data.decode("utf-8", errors="replace")


def http_get_json(url: str) -> Any:
    return json.loads(http_get(url))


def chapter_number(category: dict[str, Any]) -> int:
    for source in (category.get("slug", ""), category.get("name", "")):
        match = re.search(r"chap(?:itre)?\s*-?\s*(\d+)", str(source), re.IGNORECASE)
        if match:
            return int(match.group(1))
    return 99


def select_chapter_categories(categories: list[dict[str, Any]]) -> list[dict[str, Any]]:
    chapters = [
        c for c in categories
        if c.get("parent") == 4 and not str(c.get("slug", "")).startswith("0-")
    ]
    return sorted(chapters, key=chapter_number)


def extract_doc_links(rendered_content: str) -> list[tuple[str, str]]:
    """Renvoie (nom, url) des documents attachés à un article, dans l'ordre."""
    links: list[tuple[str, str]] = []
    for chunk in rendered_content.split("wp-block-file")[1:]:
        match = re.search(r'<a href="([^"]+)"[^>]*>([^<]+)</a>', chunk)
        if not match:
            continue
        url, name = match.group(1), match.group(2).strip()
        if name.casefold() == "télécharger" or name.casefold() == "telecharger":
            continue
        links.append((name, url))
    return links


def pick_current_subject(
    categories: list[dict[str, Any]],
    fetch_posts: Callable[[int], list[dict[str, Any]]],
) -> dict[str, Any] | None:
    """Applique la règle : chapitres dans l'ordre, dernier post « Implication »,
    premier document du post ; si ce document a « corr » dans le titre, le
    chapitre est terminé, on passe au suivant."""
    for category in categories:
        for post in fetch_posts(int(category["id"])):
            title = str(post.get("title", {}).get("rendered", ""))
            if "implication" not in title.casefold():
                continue
            links = extract_doc_links(str(post.get("content", {}).get("rendered", "")))
            if not links:
                continue
            name, url = links[0]
            if "corr" in name.casefold():
                break
            trimester = re.search(r"[Tt](\d)", name)
            week = re.search(r"[Ss](\d)", name)
            return {
                "chapitre": str(category.get("name", "")),
                "article": re.sub(r"<[^>]+>", "", title),
                "article_url": str(post.get("link", "")),
                "doc": name,
                "pdf_url": url,
                "trimestre": trimester.group(1) if trimester else "",
                "semaine": week.group(1) if week else "",
                "date_article": str(post.get("date", "")),
            }
    return None


def fetch_posts_for_category(category_id: int) -> list[dict[str, Any]]:
    url = (
        f"{API}/posts?categories={category_id}&per_page=10&orderby=date&order=desc"
        "&_fields=id,date,title,link,content"
    )
    return http_get_json(url)


def extract_pdf_text(pdf_path: Path) -> str:
    try:
        import fitz

        with fitz.open(pdf_path) as document:
            return "\n".join(page.get_text() for page in document)
    except ImportError:
        pass
    try:
        from pypdf import PdfReader

        reader = PdfReader(str(pdf_path))
        return "\n".join((page.extract_text() or "") for page in reader.pages)
    except ImportError:
        raise SystemExit(
            "Aucune bibliothèque PDF trouvée. Lance : .venv\\Scripts\\python.exe -m pip install pymupdf"
        )


def build_chatgpt_prompt(subject: dict[str, Any], text: str) -> str:
    trimestre = f"Trimestre {subject['trimestre']}" if subject["trimestre"] else "Trimestre ?"
    semaine = f"Semaine {subject['semaine']}" if subject["semaine"] else "Semaine ?"
    return f"""Tu es un professeur de SES. Voici le sujet d'implication « {subject['article']} » (chapitre : {subject['chapitre']}), document « {subject['doc']} ».

Rédige un corrigé complet, d'un niveau Première, avec EXACTEMENT cette mise en page :
- « NOM : ...... CLASSE : ...... » en haut à droite (pointillés à compléter) ;
- « TRIMESTRE {subject['trimestre'] or '?'} » en ROUGE puis « SEMAINE {subject['semaine'] or '?'} » à côté ;
- « SUJET : {subject['article']} » en VERT, centré ;
- chaque question réécrite de façon synthétique, numérotée « Q. 1. », « Q. 2. », etc. (numéro en vert), suivie de la réponse rédigée en quelques phrases claires ;
- une colonne « Marge » vide à gauche de chaque question (comme un cahier) ;
- si une question demande un schéma, décris précisément le graphique à tracer (axes, courbes, point d'équilibre).

Donne le résultat sous forme de document Word que je peux recopier.

--- TEXTE DU SUJET ---
{text}
--- FIN DU TEXTE ---"""


def load_state() -> dict[str, Any]:
    if STATE_PATH.exists():
        try:
            return json.loads(STATE_PATH.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            pass
    return {}


def save_state(state: dict[str, Any]) -> None:
    STATE_PATH.write_text(json.dumps(state, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def clean_filename(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|]+', "-", name).strip()


def run() -> int:
    print("Recherche du sujet d'implication en cours sur decodes.fr…")
    categories = select_chapter_categories(http_get_json(f"{API}/categories?per_page=100&_fields=id,name,slug,parent"))
    if not categories:
        print("ERREUR : impossible de lister les chapitres de Première sur decodes.fr.")
        return 1
    subject = pick_current_subject(categories, fetch_posts_for_category)
    if not subject:
        print("Aucun sujet d'implication non corrigé trouvé pour le moment.")
        return 0

    print(f"Chapitre : {subject['chapitre']}")
    print(f"Article  : {subject['article']}")
    print(f"Document : {subject['doc']}")

    state = load_state()
    if state.get("doc") == subject["doc"]:
        print("\nPAS DE NOUVEAU SUJET : c'est le même document que la semaine dernière (vacances ?).")
        print("Rien à faire — le corrigé de ce sujet a déjà été préparé.")
        return 0

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    pdf_path = OUT_DIR / f"{clean_filename(subject['doc'])}.pdf"
    text = ""
    try:
        print("Téléchargement du PDF…")
        data = http_get(subject["pdf_url"], as_bytes=True)
        if not data.startswith(b"%PDF"):
            raise ValueError("le fichier téléchargé n'est pas un PDF valide")
        pdf_path.write_bytes(data)
        print(f"PDF enregistré : {pdf_path.name}")
        text = extract_pdf_text(pdf_path)
        if not text.strip():
            raise ValueError("le PDF ne contient pas de texte exploitable")
        print(f"Texte extrait : {len(text)} caractères.")
    except Exception as exc:
        print(f"\nATTENTION : récupération automatique impossible ({exc}).")
        print(f"Ouvre cet article et télécharge le PDF à la main : {subject['article_url']}")
        print("Puis relance ce programme, ou colle simplement le lien dans ChatGPT.")
        prompt = build_chatgpt_prompt(subject, f"(Texte non récupéré automatiquement : {exc}. "
                                               f"Télécharge le PDF ici : {subject['pdf_url']})")
        (OUT_DIR / f"Pour_ChatGPT_{clean_filename(subject['doc'])}.txt").write_text(prompt, encoding="utf-8")
        return 1

    prompt_path = OUT_DIR / f"Pour_ChatGPT_{clean_filename(subject['doc'])}.txt"
    prompt_path.write_text(build_chatgpt_prompt(subject, text), encoding="utf-8")
    save_state(subject)
    print(f"\nPrêt ! Ouvre ce fichier et copie-colle son contenu dans ChatGPT ou Le Chat :")
    print(f"  {prompt_path}")
    try:
        import os

        os.startfile(prompt_path)  # type: ignore[attr-defined]
    except Exception:
        pass
    return 0


def run_self_tests() -> int:
    categories = [
        {"id": 99, "name": "TP et travaux d'implications en 1ère", "slug": "0-tp-et-travaux-d-implications-en-1-ere", "parent": 4},
        {"id": 59, "name": "Chapitre 2 - MarchéS", "slug": "chapitre-2-marches", "parent": 4},
        {"id": 13, "name": "Chap1 Entreprises", "slug": "chapitre-1-premiere", "parent": 4},
        {"id": 64, "name": "Chapitre 4 - La monnaie", "slug": "chapitre-4-la-monnaie", "parent": 4},
    ]
    ordered = [c["id"] for c in select_chapter_categories(categories)]
    assert ordered == [13, 59, 64], ordered

    def make_post(title: str, files: list[tuple[str, str]]) -> dict[str, Any]:
        rendered = "".join(
            f'<div class="wp-block-file"><a href="{url}">{name}</a>'
            f'<a href="{url}" class="wp-block-file__button">Télécharger</a></div>'
            for name, url in files
        )
        return {"id": 1, "date": "2026-12-01", "link": "https://x", "title": {"rendered": title}, "content": {"rendered": rendered}}

    posts_chap1 = [make_post("1ère - Chap.1 - Implication", [("T1-S5-Corr-Vie-mort-2026", "https://pdf1")])]
    posts_chap2 = [make_post("1ère - Chap.2 - Le marché - Implication", [
        ("T2-S1-marche-olive-et-prix-huile-23", "https://pdf-olive"),
        ("S6-T1cORR-marche-cerises", "https://pdf-cerises"),
    ])]
    posts_chap2_done = [make_post("1ère - Chap.2 - Le marché - Implication", [
        ("T2-S2-Corr-olive", "https://pdf-corr"),
    ])]
    by_cat = {13: posts_chap1, 59: posts_chap2, 64: []}
    subject = pick_current_subject(select_chapter_categories(categories), lambda cid: by_cat.get(cid, []))
    assert subject is not None
    assert subject["doc"] == "T2-S1-marche-olive-et-prix-huile-23"
    assert subject["trimestre"] == "2" and subject["semaine"] == "1"
    assert subject["pdf_url"] == "https://pdf-olive"

    by_cat[59] = posts_chap2_done
    subject_done = pick_current_subject(select_chapter_categories(categories), lambda cid: by_cat.get(cid, []))
    assert subject_done is None

    links = extract_doc_links('<div class="wp-block-file"><a href="https://a">Doc-1</a><a href="https://a" class="b">Télécharger</a></div>')
    assert links == [("Doc-1", "https://a")], links

    print("Tests hors ligne réussis : 4/4")
    return 0


def main() -> None:
    parser = argparse.ArgumentParser(description="Récupération du sujet d'implication SES (decodes.fr)")
    parser.add_argument("--self-test", action="store_true", help="Tests hors ligne, sans connexion.")
    args = parser.parse_args()
    if args.self_test:
        sys.exit(run_self_tests())
    try:
        sys.exit(run())
    except KeyboardInterrupt:
        sys.exit(130)


if __name__ == "__main__":
    main()
