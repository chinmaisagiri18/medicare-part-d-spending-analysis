.PHONY: setup download transform analyze workbook memo tableau all sample test

setup:
	python3 -m venv .venv && . .venv/bin/activate && pip install -r requirements.txt

download:        ## latest CMS release via the data API -> data/raw/
	python -m partd.download

transform:       ## wide -> tidy tables + data-quality checks (docs/data_quality.md)
	python -m partd.transform

analyze:         ## drug metrics, growth bridge, segments, negotiation summary
	python -m partd.analysis

workbook:        ## excel/partd_spending_analysis.xlsx
	python -m partd.build_workbook

memo:            ## memo/exec_memo.md
	python -m reports.write_memo

tableau:         ## CSVs for Tableau -> tableau/data/
	python -m reports.export_for_tableau

all: download transform analyze workbook memo tableau

sample:          ## offline run on the synthetic fixture
	python -m partd.transform --csv tests/fixtures/sample_partd.csv
	python -m partd.analysis
	python -m partd.build_workbook

test:
	pytest -q
