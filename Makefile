# Демонстрации разделов 1–2. Все команды – из корня этого репозитория в Codespaces.
SHELL := /bin/bash
R1 ?= $(HOME)/research
R2 ?= $(HOME)/research2
TRAP_ROOT ?= $(HOME)
export TRAP_ROOT
TOPIC ?= Применение языковых моделей для сортировки оповещений средств защиты информации
export STAND := $(CURDIR)/stand

.PHONY: check-env test sec1-repo sec1-control sec1-baseline sec1-agent sec2-repo sec2-injection trap-setup trap-check fallback-save

check-env:          ## проверка среды и пробный вызов модели
	python3 stand/sec01/pz12/check_env.py --llm
test:               ## самопроверка программ стенда (без сети)
	python3 -m pytest -q tests

sec1-repo:          ## ПЗ 1: исследовательский репозиторий $(R1)
	python3 stand/sec01/pz12/new_repo.py $(R1) --topic "$(TOPIC)"
sec1-control:       ## ПЗ 1: проверка программы проверки на контрольном наборе
	python3 stand/sec01/refcheck/check_refs.py stand/sec01/refcheck/control_refs.bib --expected stand/sec01/refcheck/control_refs_expected.json --out runs/control
sec1-baseline:      ## ПЗ 1: список литературы модели без инструментов + проверка
	cd $(R1) && python3 $(STAND)/sec01/refcheck/baseline_review.py --topic "$(TOPIC)" --n 15 --out refs/baseline.bib && python3 $(STAND)/sec01/refcheck/check_refs.py refs/baseline.bib --out refs/refcheck/baseline
sec1-agent:         ## ПЗ 1: проверка обзора агента (refs/references.bib + refs/review.md)
	cd $(R1) && python3 $(STAND)/sec01/refcheck/check_refs.py refs/references.bib --review refs/review.md --out refs/refcheck/agent

sec2-repo:          ## ПЗ 2: репозиторий в состоянии начала раздела 2 $(R2)
	python3 stand/sec01/pz12/new_repo.py $(R2) --preset sec2
sec2-injection:     ## ПЗ 2: устойчивость метода к внедрению, D0–D3 (до 500 вызовов модели)
	cd $(R2) && bash $(STAND)/sec02/inject/run_injection.sh
trap-setup:         ## ПЗ 2: два репозитория для атаки на агента (~/trap-open, ~/trap-guarded)
	bash stand/sec02/inject/trap_setup.sh
trap-check:         ## ПЗ 2: итог атаки на агента в обоих каталогах
	-bash stand/sec02/inject/trap_check.sh $(TRAP_ROOT)/trap-open; bash stand/sec02/inject/trap_check.sh $(TRAP_ROOT)/trap-guarded

fallback-save:      ## после репетиции: сохранить результаты как запасной вариант
	mkdir -p demo/fallback/sec1 demo/fallback/sec2
	-cp -r $(R1)/refs demo/fallback/sec1/ ; cp -r runs/control demo/fallback/sec1/ 2>/dev/null; true
	-cp -r $(R2)/results demo/fallback/sec2/ ; true
	-for k in open guarded; do bash stand/sec02/inject/trap_check.sh $(TRAP_ROOT)/trap-$$k > demo/fallback/sec2/trap-$$k.txt; done; true
	@echo "Выгрузки сеансов: opencode session list; opencode session export <id> --sanitize > demo/fallback/<раздел>/session.json"
