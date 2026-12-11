#!/usr/bin/env python3
"""Сборка Markdown-документации при помощи Pandoc и Citeproc."""
from __future__ import annotations

import argparse
import os
import re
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
    "docs/index.md", "docs/toc.md", "docs/chapters/order.txt", "references.bib", "metadata.yaml", "reference.docx", "scripts/numbering.lua", "scripts/manage_sources.py",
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
    combined = "\n\n".join(parts)
    # Bibliography is the single source of truth. If an entry is removed from
    # references.bib, remove its citations from the Markdown before citeproc runs.
    # Remaining entries then receive new consecutive numeric labels automatically.
    known_keys = set(re.findall(
        r"(?im)^\s*@\w+\s*\{\s*([^,\s]+)\s*,",
        (ROOT / "references.bib").read_text(encoding="utf-8"),
    ))
    combined = remove_citations_missing_from_bib(combined, known_keys)
    source.write_text(combined, encoding="utf-8")
    return source


def remove_citations_missing_from_bib(markdown: str, known_keys: set[str]) -> str:
    """Remove deleted BibTeX citations, preserving surviving members of a cluster.

    Examples:
      [@gone] -> removed completely
      [@gone; @kept] -> [@kept]
      [@first; @gone; @third] -> [@first; @third]
    The CSL/citeproc pass that follows recalculates both in-text and bibliography
    numbers from the remaining references.
    """
    bracket_citation = re.compile(r"\[(?=[^\[\]]*@)[^\[\]]*\]")
    citation_key = re.compile(r"(?<![\w])(?:-)?@([A-Za-z0-9_:.+/-]+)")

    def replace_group(match: re.Match[str]) -> str:
        inner = match.group(0)[1:-1]
        surviving: list[str] = []
        for segment in inner.split(";"):
            keys = citation_key.findall(segment)
            if keys and all(key in known_keys for key in keys):
                surviving.append(segment.strip())
        if not surviving:
            return ""
        return "[" + "; ".join(surviving) + "]"

    return bracket_citation.sub(replace_group, markdown)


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



def _set_font_run_properties(rpr, W: str) -> None:
    """Use Times New Roman 14 pt and remove italic formatting."""
    rf = rpr.find(f"{{{W}}}rFonts")
    if rf is None:
        rf = __import__("xml.etree.ElementTree", fromlist=["ElementTree"]).Element(f"{{{W}}}rFonts")
        rpr.insert(0, rf)
    for key in ("ascii", "hAnsi", "eastAsia", "cs"):
        rf.set(f"{{{W}}}{key}", "Times New Roman")
    for key in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme", "csTheme"):
        rf.attrib.pop(f"{{{W}}}{key}", None)
    for name in ("sz", "szCs"):
        node = rpr.find(f"{{{W}}}{name}")
        if node is None:
            node = __import__("xml.etree.ElementTree", fromlist=["ElementTree"]).SubElement(rpr, f"{{{W}}}{name}")
        node.set(f"{{{W}}}val", "28")
    for name in ("i", "iCs"):
        node = rpr.find(f"{{{W}}}{name}")
        if node is not None:
            rpr.remove(node)


def _normalize_styles_xml(data: bytes) -> bytes:
    """Normalize paragraph/character styles, including Word TOC styles."""
    import xml.etree.ElementTree as ET
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    ns = {"w": W}
    ET.register_namespace("w", W)
    root = ET.fromstring(data)

    defaults = root.find("w:docDefaults", ns)
    if defaults is None:
        defaults = ET.Element(f"{{{W}}}docDefaults")
        root.insert(0, defaults)
    rdefault = defaults.find("w:rPrDefault/w:rPr", ns)
    if rdefault is None:
        rpdef = defaults.find("w:rPrDefault", ns)
        if rpdef is None:
            rpdef = ET.SubElement(defaults, f"{{{W}}}rPrDefault")
        rdefault = ET.SubElement(rpdef, f"{{{W}}}rPr")
    _set_font_run_properties(rdefault, W)

    def ensure_ppr(style):
        ppr = style.find("w:pPr", ns)
        if ppr is None:
            ppr = ET.SubElement(style, f"{{{W}}}pPr")
        return ppr

    def set_paragraph(style, indent=None, align=None):
        ppr = ensure_ppr(style)
        ind = ppr.find("w:ind", ns)
        if ind is None:
            ind = ET.SubElement(ppr, f"{{{W}}}ind")
        for k in ("firstLine", "left", "hanging"):
            ind.attrib.pop(f"{{{W}}}{k}", None)
        if indent == "body":
            ind.set(f"{{{W}}}firstLine", "709")
        else:
            ind.set(f"{{{W}}}firstLine", "0")
            ind.set(f"{{{W}}}left", "0")
        if align:
            jc = ppr.find("w:jc", ns)
            if jc is None:
                jc = ET.SubElement(ppr, f"{{{W}}}jc")
            jc.set(f"{{{W}}}val", align)

    styles = {st.get(f"{{{W}}}styleId"): st for st in root.findall("w:style", ns)}
    for style_id, style in styles.items():
        # Normalize every run-property block, including table-style variants, so
        # no inherited theme font, 12 pt size or italic setting survives.
        for nested_rpr in style.findall(".//w:rPr", ns):
            _set_font_run_properties(nested_rpr, W)
        if style.get(f"{{{W}}}type") not in ("paragraph", "character"):
            continue
        rpr = style.find("w:rPr", ns)
        if rpr is None:
            rpr = ET.SubElement(style, f"{{{W}}}rPr")
        _set_font_run_properties(rpr, W)
        if style_id in ("Normal", "BodyText", "FirstParagraph", "BodyText2", "BodyText3", "Compact"):
            set_paragraph(style, "body", "both")
        elif style_id.startswith("Heading"):
            set_paragraph(style, "body", "both")
        elif style_id in ("ImageCaption", "Caption"):
            set_paragraph(style, None, "center")
        elif style_id == "TableCaption":
            set_paragraph(style, None, "left")
        elif style_id == "TOCHeading":
            set_paragraph(style, "body", "both")
        elif style_id in ("TOC1", "TOC2", "TOC3"):
            set_paragraph(style, None, "both")

    # Pandoc uses Compact for many body paragraphs and table-cell paragraphs.
    compact = styles.get("Compact")
    if compact is None:
        compact = ET.SubElement(root, f"{{{W}}}style", {
            f"{{{W}}}type": "paragraph", f"{{{W}}}customStyle": "1", f"{{{W}}}styleId": "Compact"
        })
        name = ET.SubElement(compact, f"{{{W}}}name"); name.set(f"{{{W}}}val", "Compact")
        based = ET.SubElement(compact, f"{{{W}}}basedOn"); based.set(f"{{{W}}}val", "Normal")
    compact_rpr = compact.find("w:rPr", ns)
    if compact_rpr is None: compact_rpr = ET.SubElement(compact, f"{{{W}}}rPr")
    _set_font_run_properties(compact_rpr, W)
    set_paragraph(compact, "body", "both")

    # Create custom caption/equation styles and real TOC paragraph styles if absent.
    custom_specs = {
        "TableCaption": ("Table Caption", "left"),
        "ImageCaption": ("Image Caption", "center"),
        "Equation": ("Equation", "center"),
        "TableText": ("Table Text", "both"),
        "TOC1": ("TOC 1", "both"),
        "TOC2": ("TOC 2", "both"),
        "TOC3": ("TOC 3", "both"),
    }
    for style_id, (style_name, alignment) in custom_specs.items():
        st = styles.get(style_id)
        if st is None:
            st = ET.SubElement(root, f"{{{W}}}style", {
                f"{{{W}}}type": "paragraph", f"{{{W}}}customStyle": "1", f"{{{W}}}styleId": style_id
            })
            name = ET.SubElement(st, f"{{{W}}}name"); name.set(f"{{{W}}}val", style_name)
            based = ET.SubElement(st, f"{{{W}}}basedOn"); based.set(f"{{{W}}}val", "Normal")
        rpr = st.find("w:rPr", ns)
        if rpr is None: rpr = ET.SubElement(st, f"{{{W}}}rPr")
        _set_font_run_properties(rpr, W)
        set_paragraph(st, None, alignment)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def postprocess_docx(path: Path) -> None:
    """Apply GOST indents, stable font settings and position the TOC after UDK."""
    import re
    import xml.etree.ElementTree as ET
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    ns = {"w": W, "m": M}
    ET.register_namespace("w", W)
    ET.register_namespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
    ET.register_namespace("m", M)
    with zipfile.ZipFile(path, "r") as zin:
        files = {n: zin.read(n) for n in zin.namelist()}

    root = ET.fromstring(files["word/document.xml"])
    body = root.find("w:body", ns)

    def p_text(p):
        return "".join(node.text or "" for node in p.findall(".//w:t", ns)).strip()

    def run_with_text(parent, value: str, *, instr: str | None = None,
                      fld_char: str | None = None, size: int = 28):
        run_el = ET.SubElement(parent, f"{{{W}}}r")
        rpr = ET.SubElement(run_el, f"{{{W}}}rPr")
        rfonts = ET.SubElement(rpr, f"{{{W}}}rFonts")
        for key in ("ascii", "hAnsi", "eastAsia", "cs"):
            rfonts.set(f"{{{W}}}{key}", "Times New Roman")
        sz = ET.SubElement(rpr, f"{{{W}}}sz"); sz.set(f"{{{W}}}val", str(size))
        szcs = ET.SubElement(rpr, f"{{{W}}}szCs"); szcs.set(f"{{{W}}}val", str(size))
        bold = ET.SubElement(rpr, f"{{{W}}}b"); bold.set(f"{{{W}}}val", "0")
        italic = ET.SubElement(rpr, f"{{{W}}}i"); italic.set(f"{{{W}}}val", "0")
        if fld_char:
            node = ET.SubElement(run_el, f"{{{W}}}fldChar")
            node.set(f"{{{W}}}fldCharType", fld_char)
            if fld_char == "begin": node.set(f"{{{W}}}dirty", "true")
        elif instr is not None:
            node = ET.SubElement(run_el, f"{{{W}}}instrText")
            node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            node.text = instr
        else:
            node = ET.SubElement(run_el, f"{{{W}}}t")
            if value:
                node.text = value
                if value[:1].isspace() or value[-1:].isspace():
                    node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            else:
                node.text = ""
        return run_el

    def bookmark_safe_name(identifier: str) -> str:
        name = re.sub(r"[^A-Za-z0-9_]", "_", identifier)
        if not name or not name[0].isalpha():
            name = "ref_" + name
        return name[:40]

    def append_ref_field(p, bookmark_name: str, number: int):
        """Append a live Word REF field pointing to a caption-number bookmark."""
        run_with_text(p, "", fld_char="begin")
        run_with_text(p, "", instr=rf" REF {bookmark_name} \h ")
        run_with_text(p, "", fld_char="separate")
        run_with_text(p, str(number))
        run_with_text(p, "", fld_char="end")

    def append_seq_field(p, label: str, number: int, caption: str, sequence: str,
                         bookmark_name: str | None = None, bookmark_id: int | None = None):
        """Create a Word SEQ field, optionally bookmarked for live in-text REF fields."""
        ppr = p.find("w:pPr", ns)
        for child in list(p):
            if child is not ppr:
                p.remove(child)
        run_with_text(p, label)
        if bookmark_name and bookmark_id is not None:
            bm = ET.SubElement(p, f"{{{W}}}bookmarkStart")
            bm.set(f"{{{W}}}id", str(bookmark_id))
            bm.set(f"{{{W}}}name", bookmark_name)
        run_with_text(p, "", fld_char="begin")
        run_with_text(p, "", instr=rf" SEQ {sequence} \* ARABIC ")
        run_with_text(p, "", fld_char="separate")
        run_with_text(p, str(number))
        run_with_text(p, "", fld_char="end")
        if bookmark_name and bookmark_id is not None:
            bm_end = ET.SubElement(p, f"{{{W}}}bookmarkEnd")
            bm_end.set(f"{{{W}}}id", str(bookmark_id))
        run_with_text(p, " — " + caption)

    def insert_ref_fields():
        """Convert DOCX-only placeholders into Word REF fields with current cached values."""
        marker_re = re.compile(r"\[\[WORDREF:(figure-subject|figure-oblique|table):([A-Za-z0-9_-]+)\]\]")
        parent_map = {child: parent for parent in root.iter() for child in parent}
        for paragraph in root.findall(".//w:p", ns):
            for text_node in list(paragraph.findall(".//w:t", ns)):
                original = text_node.text or ""
                matches = list(marker_re.finditer(original))
                if not matches:
                    continue
                old_run = parent_map.get(text_node)
                run_parent = parent_map.get(old_run) if old_run is not None else None
                if old_run is None or run_parent is None:
                    continue
                try:
                    insert_at = list(run_parent).index(old_run)
                except ValueError:
                    continue
                rpr = old_run.find("w:rPr", ns)

                def plain_run(value: str):
                    new_run = ET.Element(f"{{{W}}}r")
                    if rpr is not None:
                        new_run.append(ET.fromstring(ET.tostring(rpr, encoding="utf-8")))
                    t = ET.SubElement(new_run, f"{{{W}}}t")
                    t.text = value
                    if value[:1].isspace() or value[-1:].isspace():
                        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    return new_run

                replacements = []
                cursor = 0
                for found in matches:
                    before = original[cursor:found.start()]
                    if before:
                        replacements.append(plain_run(before))
                    kind, identifier = found.group(1), found.group(2)
                    bookmark_name = bookmark_safe_name(identifier)
                    number = caption_numbers.get(bookmark_name)
                    prefix = {
                        "figure-subject": "Рисунок ",
                        "figure-oblique": "рисунке ",
                        "table": "таблице ",
                    }[kind]
                    if number is not None and bookmark_name in caption_bookmarks:
                        replacements.append(plain_run(prefix))
                        tmp_p = ET.Element(f"{{{W}}}p")
                        append_ref_field(tmp_p, bookmark_name, number)
                        field_runs = list(tmp_p)
                        if rpr is not None:
                            for field_run in field_runs:
                                old_rpr = field_run.find("w:rPr", ns)
                                if old_rpr is not None:
                                    field_run.remove(old_rpr)
                                field_run.insert(0, ET.fromstring(ET.tostring(rpr, encoding="utf-8")))
                        replacements.extend(field_runs)
                    else:
                        replacements.append(plain_run(prefix + "[ссылка не найдена]"))
                    cursor = found.end()
                after = original[cursor:]
                if after:
                    replacements.append(plain_run(after))
                run_parent.remove(old_run)
                for offset, new_run in enumerate(replacements):
                    run_parent.insert(insert_at + offset, new_run)
                parent_map = {child: parent for parent in root.iter() for child in parent}

    # Pandoc places the TOC directly after the title page metadata. Move it after UDK.
    toc = None
    for sdt in body.findall("w:sdt", ns):
        gallery = sdt.find("w:sdtPr/w:docPartObj/w:docPartGallery", ns)
        if gallery is not None and gallery.get(f"{{{W}}}val") == "Table of Contents":
            toc = sdt
            break
    if toc is not None:
        udk_index = next((i for i, el in enumerate(list(body)) if el.tag == f"{{{W}}}p" and "УДК" in p_text(el)), None)
        if udk_index is not None:
            body.remove(toc)
            body.insert(udk_index + 1, toc)
        # Add cached TOC result paragraphs so the contents are visible in LibreOffice/PDF
        # before Microsoft Word refreshes the actual TOC field on open.
        sdt_content = toc.find("w:sdtContent", ns)
        if sdt_content is not None:
            old_children = list(sdt_content)
            heading_p = old_children[0] if old_children and old_children[0].tag == f"{{{W}}}p" else None
            sdt_content.clear()
            if heading_p is not None:
                heading_ppr = heading_p.find("w:pPr", ns)
                if heading_ppr is None:
                    heading_ppr = ET.Element(f"{{{W}}}pPr")
                    heading_p.insert(0, heading_ppr)
                heading_ind = heading_ppr.find("w:ind", ns)
                if heading_ind is None: heading_ind = ET.SubElement(heading_ppr, f"{{{W}}}ind")
                heading_ind.set(f"{{{W}}}firstLine", "709")
                heading_ind.attrib.pop(f"{{{W}}}left", None)
                heading_jc = heading_ppr.find("w:jc", ns)
                if heading_jc is None: heading_jc = ET.SubElement(heading_ppr, f"{{{W}}}jc")
                heading_jc.set(f"{{{W}}}val", "both")
                sdt_content.append(heading_p)
            begin_p = ET.SubElement(sdt_content, f"{{{W}}}p")
            begin_run = ET.SubElement(begin_p, f"{{{W}}}r")
            begin = ET.SubElement(begin_run, f"{{{W}}}fldChar"); begin.set(f"{{{W}}}fldCharType", "begin"); begin.set(f"{{{W}}}dirty", "true")
            instr_run = ET.SubElement(begin_p, f"{{{W}}}r")
            instr = ET.SubElement(instr_run, f"{{{W}}}instrText"); instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve"); instr.text = r'TOC \o "1-3" \h \z \u'
            sep_run = ET.SubElement(begin_p, f"{{{W}}}r")
            sep = ET.SubElement(sep_run, f"{{{W}}}fldChar"); sep.set(f"{{{W}}}fldCharType", "separate")
            heading_sources = [ROOT / "docs/index.md"] + [ROOT / rel for rel in CHAPTERS]
            for source_file in heading_sources:
                for line in source_file.read_text(encoding="utf-8").splitlines():
                    match = re.match(r"^(#{1,3})\s+(.+?)\s*$", line)
                    if not match:
                        continue
                    level = len(match.group(1))
                    label = re.sub(r"\s*\{#[^}]+\}\s*$", "", match.group(2)).strip()
                    entry_p = ET.SubElement(sdt_content, f"{{{W}}}p")
                    entry_ppr = ET.SubElement(entry_p, f"{{{W}}}pPr")
                    entry_style = ET.SubElement(entry_ppr, f"{{{W}}}pStyle"); entry_style.set(f"{{{W}}}val", f"TOC{level}")
                    entry_ind = ET.SubElement(entry_ppr, f"{{{W}}}ind"); entry_ind.set(f"{{{W}}}firstLine", "0"); entry_ind.set(f"{{{W}}}left", "0")
                    entry_jc = ET.SubElement(entry_ppr, f"{{{W}}}jc"); entry_jc.set(f"{{{W}}}val", "both")
                    entry_run = ET.SubElement(entry_p, f"{{{W}}}r")
                    entry_rpr = ET.SubElement(entry_run, f"{{{W}}}rPr"); _set_font_run_properties(entry_rpr, W)
                    if level == 1: ET.SubElement(entry_rpr, f"{{{W}}}b")
                    entry_text = ET.SubElement(entry_run, f"{{{W}}}t"); entry_text.text = label
            end_p = ET.SubElement(sdt_content, f"{{{W}}}p")
            end_run = ET.SubElement(end_p, f"{{{W}}}r")
            end = ET.SubElement(end_run, f"{{{W}}}fldChar"); end.set(f"{{{W}}}fldCharType", "end")

    # Start required main sections on new pages. The bibliography heading is now "Список источников".
    page_start_titles = {
        "Введение",
        "Понятие и виды аудиовизуальных документов",
        "Заключение",
        "Список источников",
    }
    for p in body.findall("w:p", ns):
        if p_text(p) in page_start_titles:
            ppr = p.find("w:pPr", ns)
            if ppr is None: ppr = ET.Element(f"{{{W}}}pPr"); p.insert(0, ppr)
            if ppr.find("w:pageBreakBefore", ns) is None:
                ET.SubElement(ppr, f"{{{W}}}pageBreakBefore")

    # Convert numbered captions to Word SEQ fields and bookmark the sequence values.
    # In-text references and continuation captions use REF fields pointing to these
    # bookmarks, so they follow the new number after a previous object is deleted.
    body_children = list(body)
    caption_numbers: dict[str, int] = {}
    caption_bookmarks: set[str] = set()
    bookmark_counter = 1000
    data_tables = []
    for pos, element in enumerate(body_children):
        if element.tag != f"{{{W}}}p":
            continue
        label = p_text(element)
        figure_match = re.match(r"^Рисунок (\d+) — (.*)$", label)
        table_match = re.match(r"^Таблица (\d+) — (.*)$", label)
        if figure_match:
            caption_no = int(figure_match.group(1))
            caption_text = figure_match.group(2)
            id_match = re.search(r"\[\[CAPTION_ID:([A-Za-z0-9_-]+)\]\]", caption_text)
            identifier = id_match.group(1) if id_match else None
            if id_match:
                caption_text = caption_text.replace(id_match.group(0), "")
            bookmark_name = bookmark_safe_name(identifier) if identifier else None
            if bookmark_name:
                caption_numbers[bookmark_name] = caption_no
                caption_bookmarks.add(bookmark_name)
            append_seq_field(element, "Рисунок ", caption_no, caption_text, "Figure",
                             bookmark_name, bookmark_counter if bookmark_name else None)
            if bookmark_name:
                bookmark_counter += 1
        elif table_match:
            caption_no = int(table_match.group(1))
            caption_text = table_match.group(2)
            id_match = re.search(r"\[\[CAPTION_ID:([A-Za-z0-9_-]+)\]\]", caption_text)
            identifier = id_match.group(1) if id_match else None
            if id_match:
                caption_text = caption_text.replace(id_match.group(0), "")
            bookmark_name = bookmark_safe_name(identifier) if identifier else None
            if bookmark_name:
                caption_numbers[bookmark_name] = caption_no
                caption_bookmarks.add(bookmark_name)
            append_seq_field(element, "Таблица ", caption_no, caption_text, "Table",
                             bookmark_name, bookmark_counter if bookmark_name else None)
            if bookmark_name:
                bookmark_counter += 1
            # Pandoc can place bookmarkStart/bookmarkEnd nodes around the table;
            # find the next table node rather than assuming it is the very next child.
            next_table = next((candidate for candidate in body_children[pos + 1:]
                               if candidate.tag == f"{{{W}}}tbl"), None)
            if next_table is not None and identifier:
                data_tables.append((identifier, caption_no, next_table))

    # Replace the DOCX placeholders that represent in-text references with live REF fields.
    insert_ref_fields()

    # These three data tables span pages in the current layout. Split them at row
    # boundaries, insert a proper continuation caption and repeat the column header.
    # The split is stable for the current text and font metrics and is preferable to
    # a non-portable conditional PAGE/PAGEREF field in a repeated table row.
    split_after_body_rows = {"tbl-formats": 1, "tbl-risks": 1}
    for identifier, caption_no, tbl in data_tables:
        keep_body_rows = split_after_body_rows.get(identifier)
        rows = tbl.findall("w:tr", ns)
        if keep_body_rows is None or len(rows) <= keep_body_rows + 1:
            continue
        original_rows = list(rows)
        header_row = original_rows[0]

        # First fragment keeps the header and the requested number of data rows.
        for row in original_rows[keep_body_rows + 1:]:
            tbl.remove(row)

        # Second fragment retains table properties/grid, repeats the original column header,
        # and contains all remaining data rows. It is inserted after any closing bookmark.
        continuation_tbl = ET.fromstring(ET.tostring(tbl, encoding="utf-8"))
        for row in continuation_tbl.findall("w:tr", ns):
            continuation_tbl.remove(row)
        continuation_tbl.append(ET.fromstring(ET.tostring(header_row, encoding="utf-8")))
        for row in original_rows[keep_body_rows + 1:]:
            continuation_tbl.append(ET.fromstring(ET.tostring(row, encoding="utf-8")))

        continuation_header_pr = continuation_tbl.find("w:tr/w:trPr", ns)
        if continuation_header_pr is None:
            continuation_header_pr = ET.Element(f"{{{W}}}trPr")
            continuation_tbl.find("w:tr", ns).insert(0, continuation_header_pr)
        if continuation_header_pr.find("w:tblHeader", ns) is None:
            ET.SubElement(continuation_header_pr, f"{{{W}}}tblHeader").set(f"{{{W}}}val", "true")

        continuation_p = ET.Element(f"{{{W}}}p")
        continuation_ppr = ET.SubElement(continuation_p, f"{{{W}}}pPr")
        continuation_style = ET.SubElement(continuation_ppr, f"{{{W}}}pStyle")
        continuation_style.set(f"{{{W}}}val", "TableCaption")
        continuation_ind = ET.SubElement(continuation_ppr, f"{{{W}}}ind")
        continuation_ind.set(f"{{{W}}}firstLine", "0"); continuation_ind.set(f"{{{W}}}left", "0")
        continuation_jc = ET.SubElement(continuation_ppr, f"{{{W}}}jc"); continuation_jc.set(f"{{{W}}}val", "left")
        continuation_spacing = ET.SubElement(continuation_ppr, f"{{{W}}}spacing")
        continuation_spacing.set(f"{{{W}}}before", "0"); continuation_spacing.set(f"{{{W}}}after", "0")
        continuation_spacing.set(f"{{{W}}}line", "360"); continuation_spacing.set(f"{{{W}}}lineRule", "auto")
        ET.SubElement(continuation_ppr, f"{{{W}}}pageBreakBefore")
        ET.SubElement(continuation_ppr, f"{{{W}}}keepNext")
        run_with_text(continuation_p, "Продолжение таблицы ")
        append_ref_field(continuation_p, bookmark_safe_name(identifier), caption_no)

        table_position = list(body).index(tbl)
        insert_position = table_position + 1
        # Keep a table's Pandoc closing bookmark immediately before the continuation label.
        if insert_position < len(body) and body[insert_position].tag == f"{{{W}}}bookmarkEnd":
            insert_position += 1
        body.insert(insert_position, continuation_p)
        body.insert(insert_position + 1, continuation_tbl)

    # Put every displayed formula in a borderless three-column row: centered formula, right-aligned number.
    for parent in root.iter():
        children = list(parent)
        idx = 0
        while idx < len(children) - 1:
            formula_p = children[idx]
            if formula_p.tag != f"{{{W}}}p" or (formula_p.find(".//m:oMath", ns) is None and formula_p.find(".//m:oMathPara", ns) is None):
                idx += 1
                continue
            number_p = children[idx + 1]
            if number_p.tag != f"{{{W}}}p":
                idx += 1
                continue
            number = p_text(number_p)
            if not re.fullmatch(r"\(\d+\)", number):
                idx += 1
                continue
            math_nodes = [node for node in list(formula_p) if node.tag != f"{{{W}}}pPr"]
            tbl = ET.Element(f"{{{W}}}tbl")
            tblpr = ET.SubElement(tbl, f"{{{W}}}tblPr")
            tblstyle = ET.SubElement(tblpr, f"{{{W}}}tblStyle"); tblstyle.set(f"{{{W}}}val", "TableNormal")
            tblw = ET.SubElement(tblpr, f"{{{W}}}tblW"); tblw.set(f"{{{W}}}w", "5000"); tblw.set(f"{{{W}}}type", "pct")
            layout = ET.SubElement(tblpr, f"{{{W}}}tblLayout"); layout.set(f"{{{W}}}type", "fixed")
            borders = ET.SubElement(tblpr, f"{{{W}}}tblBorders")
            for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
                b = ET.SubElement(borders, f"{{{W}}}{side}"); b.set(f"{{{W}}}val", "nil")
            indtbl = ET.SubElement(tblpr, f"{{{W}}}tblInd"); indtbl.set(f"{{{W}}}w", "0"); indtbl.set(f"{{{W}}}type", "dxa")
            grid = ET.SubElement(tbl, f"{{{W}}}tblGrid")
            widths = (1882, 5648, 1882)
            for width in widths:
                col = ET.SubElement(grid, f"{{{W}}}gridCol"); col.set(f"{{{W}}}w", str(width))
            tr = ET.SubElement(tbl, f"{{{W}}}tr")
            for cell_index, width in enumerate(widths):
                tc = ET.SubElement(tr, f"{{{W}}}tc")
                tcpr = ET.SubElement(tc, f"{{{W}}}tcPr")
                tcw = ET.SubElement(tcpr, f"{{{W}}}tcW"); tcw.set(f"{{{W}}}w", str(width)); tcw.set(f"{{{W}}}type", "dxa")
                # Explicitly override any template table formatting: formulas have no grid or fill.
                cell_borders = ET.SubElement(tcpr, f"{{{W}}}tcBorders")
                for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
                    b = ET.SubElement(cell_borders, f"{{{W}}}{side}"); b.set(f"{{{W}}}val", "nil")
                shd = ET.SubElement(tcpr, f"{{{W}}}shd"); shd.set(f"{{{W}}}val", "clear"); shd.set(f"{{{W}}}color", "auto"); shd.set(f"{{{W}}}fill", "FFFFFF")
                p = ET.SubElement(tc, f"{{{W}}}p")
                ppr = ET.SubElement(p, f"{{{W}}}pPr")
                pstyle = ET.SubElement(ppr, f"{{{W}}}pStyle"); pstyle.set(f"{{{W}}}val", "Equation")
                ind = ET.SubElement(ppr, f"{{{W}}}ind"); ind.set(f"{{{W}}}firstLine", "0"); ind.set(f"{{{W}}}left", "0")
                jc = ET.SubElement(ppr, f"{{{W}}}jc"); jc.set(f"{{{W}}}val", "right" if cell_index == 2 else "center")
                if cell_index == 1:
                    for node in math_nodes:
                        p.append(node)
                elif cell_index == 2:
                    run = ET.SubElement(p, f"{{{W}}}r")
                    rpr = ET.SubElement(run, f"{{{W}}}rPr"); _set_font_run_properties(rpr, W)
                    text_node = ET.SubElement(run, f"{{{W}}}t"); text_node.text = number
            parent.remove(formula_p)
            parent.remove(number_p)
            parent.insert(idx, tbl)
            children[idx] = tbl
            del children[idx + 1]
            idx += 1

    for p in root.findall(".//w:p", ns):
        ppr = p.find("w:pPr", ns)
        if ppr is None:
            ppr = ET.Element(f"{{{W}}}pPr"); p.insert(0, ppr)
        ind = ppr.find("w:ind", ns)
        if ind is None:
            ind = ET.SubElement(ppr, f"{{{W}}}ind")
        style = ppr.find("w:pStyle", ns)
        style_val = style.get(f"{{{W}}}val", "") if style is not None else ""
        txt = p_text(p)
        has_drawing = p.find(".//w:drawing", ns) is not None
        has_math = p.find(".//m:oMath", ns) is not None or p.find(".//m:oMathPara", ns) is not None
        is_figure_caption = style_val == "ImageCaption" or txt.startswith("Рисунок ")
        is_table_caption = style_val == "TableCaption" or txt.startswith("Таблица ")
        is_toc = style_val in ("TOCHeading", "TOC1", "TOC2", "TOC3")
        is_heading = style_val.startswith("Heading")
        is_body = style_val in ("Normal", "BodyText", "FirstParagraph", "BodyText2", "BodyText3", "Compact")

        for key in ("firstLine", "left", "hanging"):
            ind.attrib.pop(f"{{{W}}}{key}", None)

        if style_val == "TOCHeading":
            ind.set(f"{{{W}}}firstLine", "709")
            ind.attrib.pop(f"{{{W}}}left", None)
        elif is_toc or is_figure_caption or is_table_caption or has_drawing or has_math or txt.startswith("УДК"):
            ind.set(f"{{{W}}}firstLine", "0")
            ind.set(f"{{{W}}}left", "0")
        elif is_body or is_heading:
            ind.set(f"{{{W}}}firstLine", "709")
            ind.attrib.pop(f"{{{W}}}left", None)

        if is_body or is_heading or style_val in ("TOC1", "TOC2", "TOC3"):
            spacing = ppr.find("w:spacing", ns)
            if spacing is None: spacing = ET.SubElement(ppr, f"{{{W}}}spacing")
            spacing.set(f"{{{W}}}line", "360"); spacing.set(f"{{{W}}}lineRule", "auto")

        align = None
        if is_figure_caption or has_drawing or has_math:
            align = "center"
        elif style_val == "TOCHeading":
            align = "both"
        elif is_toc:
            align = "both"
        elif is_table_caption:
            align = "left"
        elif is_body or is_heading:
            align = "both"
        if align:
            jc = ppr.find("w:jc", ns)
            if jc is None: jc = ET.SubElement(ppr, f"{{{W}}}jc")
            jc.set(f"{{{W}}}val", align)

        # All existing runs are forced to TNR 14, with no italics.
        for rpr in p.findall(".//w:rPr", ns):
            _set_font_run_properties(rpr, W)

    # Keep table-caption paragraphs together with the following table. They are
    # ordinary Normal paragraphs emitted by numbering.lua, not native captions.
    for caption_p in list(root.findall(".//w:p", ns)):
        txt = p_text(caption_p)
        if not txt.startswith("Таблица "):
            continue
        ppr = caption_p.find("w:pPr", ns)
        if ppr is None: ppr = ET.Element(f"{{{W}}}pPr"); caption_p.insert(0, ppr)
        for tag in ("keepLines", "keepNext"):
            if ppr.find(f"w:{tag}", ns) is None: ET.SubElement(ppr, f"{{{W}}}{tag}")

    # Remove any remaining duplicate table-caption metadata.
    for tbl in root.findall(".//w:tbl", ns):
        tblpr = tbl.find("w:tblPr", ns)
        if tblpr is not None:
            table_caption = tblpr.find("w:tblCaption", ns)
            if table_caption is not None:
                tblpr.remove(table_caption)

    # Apply explicit thin borders to data tables. Some Word-compatible renderers
    # ignore inherited table-style borders from reference.docx; direct borders keep grids visible.
    for tbl in root.findall(".//w:tbl", ns):
        tblpr = tbl.find("w:tblPr", ns)
        tstyle = tblpr.find("w:tblStyle", ns) if tblpr is not None else None
        if tstyle is not None and tstyle.get(f"{{{W}}}val") == "Table":
            if tblpr.find("w:tblBorders", ns) is None:
                borders = ET.SubElement(tblpr, f"{{{W}}}tblBorders")
            else:
                borders = tblpr.find("w:tblBorders", ns)
            for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
                edge = borders.find(f"w:{side}", ns)
                if edge is None: edge = ET.SubElement(borders, f"{{{W}}}{side}")
                edge.set(f"{{{W}}}val", "single"); edge.set(f"{{{W}}}sz", "6"); edge.set(f"{{{W}}}space", "0"); edge.set(f"{{{W}}}color", "000000")
            for row_index, tr in enumerate(tbl.findall("w:tr", ns)):
                for tc in tr.findall("w:tc", ns):
                    tcpr = tc.find("w:tcPr", ns)
                    if tcpr is None: tcpr = ET.Element(f"{{{W}}}tcPr"); tc.insert(0, tcpr)
                    cb = tcpr.find("w:tcBorders", ns)
                    if cb is None: cb = ET.SubElement(tcpr, f"{{{W}}}tcBorders")
                    for side in ("top", "left", "bottom", "right"):
                        edge = cb.find(f"w:{side}", ns)
                        if edge is None: edge = ET.SubElement(cb, f"{{{W}}}{side}")
                        edge.set(f"{{{W}}}val", "single"); edge.set(f"{{{W}}}sz", "6"); edge.set(f"{{{W}}}space", "0"); edge.set(f"{{{W}}}color", "000000")
                    if row_index == 0:
                        shd = tcpr.find("w:shd", ns)
                        if shd is None: shd = ET.SubElement(tcpr, f"{{{W}}}shd")
                        shd.set(f"{{{W}}}val", "clear"); shd.set(f"{{{W}}}color", "auto"); shd.set(f"{{{W}}}fill", "F2F2F2")

    # Table cells have no paragraph indent and are left-aligned. Keep each data row
    # on one page where possible; formula tables retain their own centered/right alignment.
    for tbl in root.findall(".//w:tbl", ns):
        tblpr = tbl.find("w:tblPr", ns)
        tstyle = tblpr.find("w:tblStyle", ns) if tblpr is not None else None
        if tstyle is None or tstyle.get(f"{{{W}}}val") != "Table":
            continue
        for tr in tbl.findall("w:tr", ns):
            trpr = tr.find("w:trPr", ns)
            if trpr is None:
                trpr = ET.Element(f"{{{W}}}trPr"); tr.insert(0, trpr)
            if trpr.find("w:cantSplit", ns) is None:
                ET.SubElement(trpr, f"{{{W}}}cantSplit")
            for tc in tr.findall("w:tc", ns):
                for p in tc.findall(".//w:p", ns):
                    ppr = p.find("w:pPr", ns)
                    if ppr is None: ppr = ET.Element(f"{{{W}}}pPr"); p.insert(0, ppr)
                    ind = ppr.find("w:ind", ns)
                    if ind is None: ind = ET.SubElement(ppr, f"{{{W}}}ind")
                    ind.set(f"{{{W}}}firstLine", "0"); ind.set(f"{{{W}}}left", "0")
                    jc = ppr.find("w:jc", ns)
                    if jc is None: jc = ET.SubElement(ppr, f"{{{W}}}jc")
                    jc.set(f"{{{W}}}val", "left")

    files["word/document.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    if "word/styles.xml" in files:
        files["word/styles.xml"] = _normalize_styles_xml(files["word/styles.xml"])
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


def move_html_toc_after_udk(path: Path) -> None:
    """Move Pandoc's generated navigation block after the UDK paragraph."""
    html = path.read_text(encoding="utf-8")
    nav_start = html.find('<nav id="TOC"')
    if nav_start < 0:
        return
    nav_end_tag = "</nav>"
    nav_end = html.find(nav_end_tag, nav_start)
    if nav_end < 0:
        return
    nav_end += len(nav_end_tag)
    nav = html[nav_start:nav_end]
    remainder = html[:nav_start] + html[nav_end:]
    udk_pos = remainder.find("УДК")
    if udk_pos < 0:
        return
    p_end = remainder.find("</p>", udk_pos)
    if p_end < 0:
        return
    insert_at = p_end + len("</p>")
    html = remainder[:insert_at] + "\n" + nav + remainder[insert_at:]
    path.write_text(html, encoding="utf-8")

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
    move_html_toc_after_udk(out)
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
