#!/usr/bin/env python3
"""Сборка Markdown-документации при помощи Pandoc и Citeproc."""
from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
BUILD = ROOT / "build"
SITE = BUILD / "site"
ORDER_FILE = ROOT / "docs/chapters/order.txt"

def chapter_files() -> list[str]:
    lines = ORDER_FILE.read_text(encoding="utf-8").splitlines()
    names = [line.strip() for line in lines if line.strip() and not line.lstrip().startswith("#")]
    if len(names) != 7 or len(set(names)) != 7:
        raise RuntimeError("В docs/chapters/order.txt должны быть ровно семь уникальных файлов глав.")
    for name in names:
        if Path(name).name != name or not (ROOT / "docs/chapters" / name).is_file():
            raise RuntimeError(f"Некорректный или отсутствующий файл главы в order.txt: {name}")
    return [f"docs/chapters/{name}" for name in names]

CHAPTERS = chapter_files() + ["docs/references.md"]
REQUIRED = [
    "docs/index.md", "docs/toc.md", "docs/chapters/order.txt", "references.bib", "metadata.yaml", "reference.docx", "scripts/numbering.lua",
    "assets/styles/gost-r-7-0-5-2008-numeric.csl", "assets/styles/site.css",
    "assets/images/figure-01-classification.png",
    "assets/images/figure-02-lifecycle.png",
    "assets/images/figure-03-metadata.png",
    "assets/images/figure-04-backup-321.png",
    *CHAPTERS,
]
DOCX_NAME = "Аудиовизуальные_документы_Иванов.docx"
PDF_NAME = "Аудиовизуальные_документы_Иванов.pdf"


def run(cmd: list[str]) -> None:
    print("\n> " + subprocess.list2cmdline(cmd), flush=True)
    subprocess.run(cmd, cwd=ROOT, check=True)


def pandoc_path() -> str:
    path = shutil.which("pandoc")
    if not path:
        raise RuntimeError("Pandoc не найден в PATH. Установите Pandoc и перезапустите терминал.")
    return path


def check() -> None:
    missing = [p for p in REQUIRED if not (ROOT / p).is_file()]
    if missing:
        raise RuntimeError("Не найдены обязательные файлы:\n - " + "\n - ".join(missing))
    pandoc = pandoc_path()
    result = subprocess.run([pandoc, "--version"], cwd=ROOT, capture_output=True, text=True, check=True)
    version = result.stdout.splitlines()[0]
    print(f"Проверка пройдена: {version}")
    print(f"Markdown-файлов содержательной части: {len(CHAPTERS) - 1}; библиография и четыре рисунка найдены.")


def assemble(static_toc: bool = False) -> Path:
    BUILD.mkdir(parents=True, exist_ok=True)
    parts = [(ROOT / "docs/index.md").read_text(encoding="utf-8")]
    parts.extend((ROOT / rel).read_text(encoding="utf-8") for rel in CHAPTERS)
    source = BUILD / ("combined-docx.md" if static_toc else "combined.md")
    source.write_text("\n\n".join(parts), encoding="utf-8")
    return source


def common_args(source: Path, include_toc: bool = True) -> list[str]:
    args = [
        pandoc_path(), str(source.relative_to(ROOT)),
        "--from=markdown+pipe_tables+table_captions+tex_math_dollars+implicit_figures+link_attributes",
        "--standalone", "--citeproc",
        "--bibliography=references.bib",
        "--csl=assets/styles/gost-r-7-0-5-2008-numeric.csl",
        "--metadata-file=metadata.yaml", "--reference-doc=reference.docx", "--resource-path=.",
        "--metadata=link-citations:true", "--lua-filter=scripts/numbering.lua",
    ]
    if include_toc:
        args += ["--toc", "--toc-depth=3"]
    return args



def postprocess_docx(path: Path) -> None:
    """Apply no-indent exceptions to tables, figures, captions and equations in DOCX XML."""
    import xml.etree.ElementTree as ET
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    ns = {"w": W, "m": M}
    ET.register_namespace("w", W); ET.register_namespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
    ET.register_namespace("m", M)
    with zipfile.ZipFile(path, "r") as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    root = ET.fromstring(files["word/document.xml"])
    body = root.find("w:body", ns)
    # Put equation number on the same line using a right-aligned tab stop.
    for parent in root.iter():
        children = list(parent)
        for idx, p in enumerate(children[:-1]):
            if p.tag != f"{{{W}}}p" or p.find(".//m:oMath", ns) is None:
                continue
            nxt = children[idx + 1]
            if nxt.tag != f"{{{W}}}p":
                continue
            number = "".join(node.text or "" for node in nxt.findall(".//w:t", ns)).strip()
            if number not in ("(1)", "(2)", "(3)", "(4)", "(5)", "(6)", "(7)", "(8)", "(9)"):
                continue
            ppr = p.find("w:pPr", ns)
            if ppr is None: ppr = ET.Element(f"{{{W}}}pPr"); p.insert(0, ppr)
            tabs = ppr.find("w:tabs", ns)
            if tabs is None: tabs = ET.SubElement(ppr, f"{{{W}}}tabs")
            tab = ET.SubElement(tabs, f"{{{W}}}tab")
            tab.set(f"{{{W}}}val", "right"); tab.set(f"{{{W}}}pos", "9000")
            tab_run = ET.SubElement(p, f"{{{W}}}r")
            ET.SubElement(tab_run, f"{{{W}}}tab")
            num_run = ET.SubElement(p, f"{{{W}}}r")
            rpr = ET.SubElement(num_run, f"{{{W}}}rPr")
            rf = ET.SubElement(rpr, f"{{{W}}}rFonts")
            for k in ("ascii", "hAnsi", "eastAsia", "cs"): rf.set(f"{{{W}}}{k}", "Times New Roman")
            t = ET.SubElement(num_run, f"{{{W}}}t"); t.text = number
            parent.remove(nxt)
    for p in root.findall(".//w:p", ns):
        # Any paragraph nested inside a table must have zero first-line indent.
        in_table = any(parent.tag == f"{{{W}}}tc" for parent in [])
        # XML parent pointers are unavailable; locate table paragraphs by checking their ancestor path.
        # Build a direct set of all paragraphs under table cells below.
        ppr = p.find("w:pPr", ns)
        if ppr is None:
            ppr = ET.Element(f"{{{W}}}pPr"); p.insert(0, ppr)
        ind = ppr.find("w:ind", ns)
        if ind is None:
            ind = ET.SubElement(ppr, f"{{{W}}}ind")
        # Determine paragraph category from content/style; table membership set below overrides.
        style = ppr.find("w:pStyle", ns)
        style_val = style.get(f"{{{W}}}val", "") if style is not None else ""
        has_drawing = p.find(".//w:drawing", ns) is not None
        has_math = p.find(".//m:oMath", ns) is not None or p.find(".//m:oMathPara", ns) is not None
        is_caption = style_val.lower().startswith("caption")
        is_body = style_val in ("Normal", "BodyText", "FirstParagraph")
        if is_body and not (has_drawing or has_math or is_caption):
            ind.set(f"{{{W}}}firstLine", "709")  # 1,25 см в twips
            ind.attrib.pop(f"{{{W}}}left", None)
            spacing = ppr.find("w:spacing", ns)
            if spacing is None: spacing = ET.SubElement(ppr, f"{{{W}}}spacing")
            spacing.set(f"{{{W}}}line", "360"); spacing.set(f"{{{W}}}lineRule", "auto")
            jc = ppr.find("w:jc", ns)
            if jc is None: jc = ET.SubElement(ppr, f"{{{W}}}jc")
            jc.set(f"{{{W}}}val", "both")
        if has_drawing or has_math or is_caption:
            ind.set(f"{{{W}}}firstLine", "0"); ind.set(f"{{{W}}}left", "0")
        if has_drawing or has_math:
            jc = ppr.find("w:jc", ns)
            if jc is None: jc = ET.SubElement(ppr, f"{{{W}}}jc")
            jc.set(f"{{{W}}}val", "center")
        # Force the requested single typeface for all runs without changing heading sizes/boldness.
        for rpr in p.findall(".//w:rPr", ns):
            rf = rpr.find("w:rFonts", ns)
            if rf is None: rf = ET.SubElement(rpr, f"{{{W}}}rFonts")
            for k in ("ascii", "hAnsi", "eastAsia", "cs"):
                rf.set(f"{{{W}}}{k}", "Times New Roman")
    # Zero paragraph indentation in every table cell (including paragraphs without drawings/captions).
    for tc in root.findall(".//w:tbl//w:tc", ns):
        for p in tc.findall(".//w:p", ns):
            ppr = p.find("w:pPr", ns)
            if ppr is None: ppr = ET.Element(f"{{{W}}}pPr"); p.insert(0, ppr)
            ind = ppr.find("w:ind", ns)
            if ind is None: ind = ET.SubElement(ppr, f"{{{W}}}ind")
            ind.set(f"{{{W}}}firstLine", "0"); ind.set(f"{{{W}}}left", "0")
    files["word/document.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    # Make Word refresh the TOC field when the document is opened.
    if "word/settings.xml" in files:
        settings = ET.fromstring(files["word/settings.xml"])
        upd = settings.find("w:updateFields", ns)
        if upd is None: upd = ET.SubElement(settings, f"{{{W}}}updateFields")
        upd.set(f"{{{W}}}val", "true")
        files["word/settings.xml"] = ET.tostring(settings, encoding="utf-8", xml_declaration=True)
    tmp = path.with_suffix(".tmp.docx")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in files.items(): zout.writestr(name, data)
    tmp.replace(path)


def build_docx(source: Path) -> None:
    out = BUILD / DOCX_NAME
    run(common_args(source, include_toc=True) + ["--to=docx", f"--output={out.relative_to(ROOT)}"])
    postprocess_docx(out)
    print(f"DOCX создан: {out}")


def build_html(source: Path) -> None:
    SITE.mkdir(parents=True, exist_ok=True)
    shutil.copytree(ROOT / "assets/images", SITE / "assets/images", dirs_exist_ok=True)
    shutil.copytree(ROOT / "assets/styles", SITE / "assets/styles", dirs_exist_ok=True)
    out = SITE / "index.html"
    run(common_args(source, include_toc=True) + [
        "--to=html5", "--mathml", "--css=assets/styles/site.css",
        f"--output={out.relative_to(ROOT)}",
    ])
    (SITE / "README.txt").write_text(
        "Откройте index.html в современном браузере. Формулы сохраняются в MathML; изображения и CSS находятся локально в папке assets. Сайт открывается без локального сервера.\n",
        encoding="utf-8",
    )
    print(f"HTML-сайт создан: {out}")


def build_pdf(source: Path) -> None:
    if not shutil.which("xelatex"):
        raise RuntimeError("Для PDF требуется XeLaTeX. Установите MiKTeX или TeX Live и добавьте xelatex в PATH.")
    out = BUILD / PDF_NAME
    run(common_args(source, include_toc=True) + [
        "--to=pdf", "--pdf-engine=xelatex",
        "-V", f"mainfont={os.environ.get('AVDOC_PDF_FONT', 'Times New Roman')}", "-V", "geometry:a4paper,margin=2.2cm",
        f"--output={out.relative_to(ROOT)}",
    ])
    print(f"PDF создан: {out}")


def clean() -> None:
    if BUILD.exists():
        shutil.rmtree(BUILD)
    print("Папка build удалена.")


def main() -> int:
    parser = argparse.ArgumentParser(description="Сборка Markdown-документации по аудиовизуальным документам")
    parser.add_argument("target", choices=["all", "docx", "html", "pdf", "check", "clean"])
    target = parser.parse_args().target
    try:
        if target == "clean":
            clean()
            return 0
        if target == "check":
            check()
            return 0
        check()
        if target in ("all", "docx"):
            build_docx(assemble(static_toc=False))
        if target in ("all", "html"):
            build_html(assemble(static_toc=False))
        if target == "pdf":
            build_pdf(assemble(static_toc=False))
        return 0
    except (RuntimeError, subprocess.CalledProcessError) as exc:
        print(f"ОШИБКА: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
