PYTHON ?= python

.PHONY: all check test docx figures

all: docx

check:
	$(PYTHON) tools/build.py check
	$(PYTHON) -m unittest discover -s tests -v

test:
	$(PYTHON) -m unittest discover -s tests -v

docx:
	$(PYTHON) tools/build.py docx

figures:
	$(PYTHON) tools/draw_search_pipeline.py
