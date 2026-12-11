PYTHON ?= python
BUILDER = $(PYTHON) scripts/build.py

.PHONY: all docx html pdf check clean

# Основной результат: статический HTML-сайт (не требует LaTeX).
all: docx html

docx:
	$(BUILDER) docx

html:
	$(BUILDER) html

# PDF требует установленный XeLaTeX.
pdf:
	$(BUILDER) pdf

check:
	$(BUILDER) check

clean:
	$(BUILDER) clean
