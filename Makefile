.PHONY: install run

install:
	uv sync

run:
	uv run python consulta_planilha.py
