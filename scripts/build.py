#!/usr/bin/env python3
"""Сборка Markdown-документации при помощи Pandoc и Citeproc."""
from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
BUILD = ROOT / "build"
SITE = BUILD / "site"
CHAPTERS = [
    "docs/chapters/01-introduction.md",
    "docs/chapters/02-concept-and-classification.md",
    "docs/chapters/03-formats-and-digitization.md",
    "docs/chapters/04-metadata-and-description.md",
    "docs/chapters/05-long-term-preservation.md",
    "docs/chapters/06-use-and-legal-framework.md",
    "docs/chapters/07-conclusion.md",
    "docs/references.md",
]
REQUIRED = [
    "docs/index.md", "docs/toc.md", "references.bib", "metadata.yaml", "reference.docx",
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
    if static_toc:
        parts.append((ROOT / "docs/toc.md").read_text(encoding="utf-8"))
    parts.extend((ROOT / rel).read_text(encoding="utf-8") for rel in CHAPTERS)
    source = BUILD / ("combined-docx.md" if static_toc else "combined.md")
    source.write_text("\n\n".join(parts), encoding="utf-8")
    return source


def common_args(source: Path, include_toc: bool = True) -> list[str]:
    args = [
        pandoc_path(), str(source.relative_to(ROOT)),
        "--from=markdown+pipe_tables+tex_math_dollars+implicit_figures+link_attributes",
        "--standalone", "--citeproc",
        "--bibliography=references.bib",
        "--csl=assets/styles/gost-r-7-0-5-2008-numeric.csl",
        "--metadata-file=metadata.yaml", "--reference-doc=reference.docx", "--resource-path=.",
        "--metadata=link-citations:true",
    ]
    if include_toc:
        args += ["--toc", "--toc-depth=3"]
    return args


def build_docx(source: Path) -> None:
    out = BUILD / DOCX_NAME
    run(common_args(source, include_toc=False) + ["--to=docx", f"--output={out.relative_to(ROOT)}"])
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
        if target == "docx":
            build_docx(assemble(static_toc=True))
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
