PYTHON ?= python3
RUNS ?= 3
SKILL := skills/html-to-pptx
export PYTHONDONTWRITEBYTECODE := 1

.PHONY: check staged doctor test benchmark

check:
	$(PYTHON) benchmarks/score.py --check
	$(PYTHON) -m unittest discover -s tests -p 'test_*.py'
	$(PYTHON) tools/check_repo.py

staged:
	$(PYTHON) tools/check_repo.py --staged

doctor:
	$(PYTHON) $(SKILL)/scripts/deck.py doctor

test: check
	@set -eu; work=$$(mktemp -d); trap 'rm -rf "$$work"' EXIT; \
		$(PYTHON) $(SKILL)/tests/regression.py --out "$$work/test"

benchmark:
	$(PYTHON) benchmarks/synthetic.py --runs "$(RUNS)"
