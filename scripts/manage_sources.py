#!/usr/bin/env python3
"""Управление источниками библиографии с автоматической перенумерацией ссылок.

Команды:
  python scripts/manage_sources.py list
  python scripts/manage_sources.py remove 7
  python scripts/manage_sources.py remove-key yumasheva2020

Удаление выполняется в references.bib (источник проекта), после чего DOCX и сайт
пересобираются. Удалять записи непосредственно из уже собранного DOCX нельзя:
там ссылки Citeproc являются результатом сборки, а не редактируемыми полями Word.
"""
from __future__ import annotations

import argparse
import json
import re
import shutil
import subprocess
import sys
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
BIB = ROOT / "references.bib"
BUILD = ROOT / "build"
MARKDOWN_FORMAT = "markdown+pipe_tables+table_captions+tex_math_dollars+implicit_figures+link_attributes"


@dataclass(frozen=True)
class BibEntry:
    key: str
    start: int
    end: int
    text: str


def parse_bib_entries(text: str) -> list[BibEntry]:
    """Read balanced BibTeX entries, including nested braces in field values."""
    start_re = re.compile(r"(?m)^[ \t]*@[A-Za-z][A-Za-z0-9_-]*\s*([({])\s*([^,\s]+)\s*,")
    entries: list[BibEntry] = []
    cursor = 0
    while True:
        match = start_re.search(text, cursor)
        if not match:
            break
        open_pos = match.start(1)
        opener = match.group(1)
        closer = "}" if opener == "{" else ")"
        depth = 0
        quoted = False
        escaped = False
        end = None
        for i in range(open_pos, len(text)):
            ch = text[i]
            if escaped:
                escaped = False
                continue
            if ch == "\\":
                escaped = True
                continue
            if ch == '"':
                quoted = not quoted
                continue
            if quoted:
                continue
            if ch == opener:
                depth += 1
            elif ch == closer:
                depth -= 1
                if depth == 0:
                    end = i + 1
                    break
        if end is None:
            raise ValueError(f"Не удалось найти закрывающую скобку BibTeX-записи {match.group(2)}")
        start = match.start()
        entries.append(BibEntry(match.group(2), start, end, text[start:end]))
        cursor = end
    keys = [entry.key for entry in entries]
    if len(keys) != len(set(keys)):
        raise ValueError("В references.bib обнаружены повторяющиеся ключи источников.")
    return entries


def citation_order() -> list[str]:
    """Get distinct citation keys in first-appearance order from Pandoc's AST."""
    # Use the same assembly and Markdown extensions as the normal document build.
    sys.path.insert(0, str(ROOT / "scripts"))
    import build as project_build  # type: ignore

    source = project_build.assemble(static_toc=False)
    cmd = [
        project_build.pandoc_path(), str(source.relative_to(ROOT)),
        f"--from={MARKDOWN_FORMAT}", "--to=json",
    ]
    result = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True, check=True)
    ast = json.loads(result.stdout)
    ordered: list[str] = []
    seen: set[str] = set()

    def walk(node):
        if isinstance(node, dict):
            if node.get("t") == "Cite":
                citations = node.get("c", [[], []])[0]
                for citation in citations:
                    key = citation.get("citationId")
                    if key and key not in seen:
                        seen.add(key)
                        ordered.append(key)
                # Citation fallback text is not traversed: it contains the same
                # citation spelling and would otherwise be visited twice.
                return
            for value in node.values():
                walk(value)
        elif isinstance(node, list):
            for value in node:
                walk(value)

    walk(ast)
    return ordered


def source_map() -> tuple[list[str], dict[str, BibEntry]]:
    entries = {entry.key: entry for entry in parse_bib_entries(BIB.read_text(encoding="utf-8"))}
    cited = citation_order()
    order = [key for key in cited if key in entries]
    missing = [key for key in cited if key not in entries]
    if missing:
        raise RuntimeError("В Markdown найдены ссылки на отсутствующие источники: " + ", ".join(missing))
    return order, entries


def _bib_field(entry_text: str, field_name: str) -> str:
    """Extract a brace-delimited BibTeX field while respecting nested braces."""
    match = re.search(rf"(?i)\b{re.escape(field_name)}\s*=\s*\{{", entry_text)
    if not match:
        return ""
    start = match.end()
    depth = 1
    for pos in range(start, len(entry_text)):
        if entry_text[pos] == "{":
            depth += 1
        elif entry_text[pos] == "}":
            depth -= 1
            if depth == 0:
                value = entry_text[start:pos]
                return re.sub(r"\s+", " ", value).strip().strip("{}")
    return ""


def list_sources() -> None:
    order, entries = source_map()
    if not order:
        print("Цитируемых источников нет.")
        return
    print("Нумерация формируется по первому упоминанию источника в тексте:")
    for number, key in enumerate(order, 1):
        title = _bib_field(entries[key].text, "title")
        print(f"{number:>2}. {key}" + (f" — {title}" if title else ""))


def remove_entry(key: str) -> None:
    text = BIB.read_text(encoding="utf-8")
    entries = parse_bib_entries(text)
    entry = next((item for item in entries if item.key == key), None)
    if entry is None:
        raise RuntimeError(f"В references.bib нет источника с ключом {key!r}.")

    BUILD.mkdir(parents=True, exist_ok=True)
    backup_dir = BUILD / "source-backups" / datetime.now().strftime("%Y%m%d-%H%M%S")
    backup_dir.mkdir(parents=True, exist_ok=True)
    backup = backup_dir / "references.bib"
    shutil.copy2(BIB, backup)

    updated = text[:entry.start] + text[entry.end:]
    updated = re.sub(r"\n{3,}", "\n\n", updated).lstrip("\ufeff")
    remaining_keys = {item.key for item in parse_bib_entries(updated)}

    # Persistently remove the deleted key from the Markdown source files. This is
    # important: otherwise adding the same BibTeX key back later would resurrect
    # citations that the user had explicitly removed. Cluster citations keep all
    # remaining members; a single-key citation and its brackets disappear.
    sys.path.insert(0, str(ROOT / "scripts"))
    import build as project_build  # type: ignore
    markdown_files = [ROOT / "docs/index.md", *sorted((ROOT / "docs/chapters").glob("*.md"))]
    changed_files: list[Path] = []
    for md_file in markdown_files:
        original = md_file.read_text(encoding="utf-8")
        cleaned = project_build.remove_citations_missing_from_bib(original, remaining_keys)
        if cleaned != original:
            relative = md_file.relative_to(ROOT)
            backup_file = backup_dir / relative
            backup_file.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(md_file, backup_file)
            changed_files.append(md_file)
            md_file.write_text(cleaned, encoding="utf-8")

    BIB.write_text(updated.rstrip() + "\n", encoding="utf-8")

    try:
        subprocess.run([sys.executable, str(ROOT / "scripts" / "build.py"), "all"], cwd=ROOT, check=True)
    except Exception:
        shutil.copy2(backup, BIB)
        for md_file in changed_files:
            relative = md_file.relative_to(ROOT)
            shutil.copy2(backup_dir / relative, md_file)
        raise

    print(f"Источник {key} удалён из references.bib.")
    print(f"Удалены его ссылки в {len(changed_files)} Markdown-файлах; остальные номера пересчитаны.")
    print(f"Резервные копии исходников: {backup_dir.relative_to(ROOT)}")


def main() -> int:
    parser = argparse.ArgumentParser(description="Список и удаление источников с перенумерацией ссылок")
    sub = parser.add_subparsers(dest="command", required=True)
    sub.add_parser("list", help="показать текущую нумерацию источников")
    remove_parser = sub.add_parser("remove", help="удалить источник по текущему номеру и пересобрать проект")
    remove_parser.add_argument("number", type=int, help="номер источника в текущем списке")
    key_parser = sub.add_parser("remove-key", help="удалить источник по BibTeX-ключу и пересобрать проект")
    key_parser.add_argument("key", help="ключ записи в references.bib")
    args = parser.parse_args()

    try:
        if args.command == "list":
            list_sources()
            return 0
        if args.command == "remove-key":
            remove_entry(args.key)
            return 0
        order, entries = source_map()
        if args.number < 1 or args.number > len(order):
            raise RuntimeError(f"Номер должен быть от 1 до {len(order)}.")
        key = order[args.number - 1]
        print(f"Будет удалён источник № {args.number}: {key}")
        remove_entry(key)
        return 0
    except (RuntimeError, ValueError, subprocess.CalledProcessError, json.JSONDecodeError) as exc:
        print(f"ОШИБКА: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
