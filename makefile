# ============================================
# STDF-Viewer-NG Makefile
# ============================================
# Canonical toolchain: uv. `make help` lists all targets.
# `make check` runs the same five commands as the CI job "Quality gates".

UV := uv

.DEFAULT_GOAL := help
.PHONY: help install run test lint-check pylint typecheck check clean

install: ## Install dependencies from the committed lock file
	$(UV) sync --locked --dev

run: ## Run the app from source
	$(UV) run python STDF-Viewer.py

test: ## Run the tests with coverage (>= 95 %)
	$(UV) run pytest --cov=deps/exporter --cov-report=term --cov-fail-under=95

lint-check: ## Ruff, without fixing
	$(UV) run ruff check deps/exporter

pylint: ## Pylint (score >= 10.0)
	$(UV) run pylint deps/exporter --fail-under=10.0

typecheck: ## Pyright
	$(UV) run pyright

check: ## All CI gates, read-only: tests, ruff, pylint, pyright
	$(UV) run pytest --cov=deps/exporter --cov-report=term --cov-fail-under=95
	$(UV) run ruff check deps/exporter
	$(UV) run pylint deps/exporter --fail-under=10.0
	$(UV) run pyright

clean: ## Remove caches and coverage data (keeps .venv)
	rm -rf .pytest_cache .ruff_cache .coverage
	find . -type d -name __pycache__ -not -path "./.venv/*" -prune -exec rm -rf {} +

help: ## Show this list
	@grep -E '^[a-zA-Z_-]+:.*?## .*$$' $(MAKEFILE_LIST) | awk 'BEGIN {FS = ":.*?## "}; {printf "  %-14s %s\n", $$1, $$2}'
