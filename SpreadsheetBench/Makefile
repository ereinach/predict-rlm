# Dataset names and their corresponding archive files
DATASETS := sample_data_200 spreadsheetbench_verified_400 all_data_912_v0.1
WORKERS ?= 10

# Map dataset name -> archive filename (912 archive has a different name)
archive_for = $(if $(filter all_data_912_v0.1,$(1)),spreadsheetbench_912_v0.1.tar.gz,$(1).tar.gz)

.PHONY: clean clean-outputs prepare extract recalculate run rerun eval help

help:
	@echo "Usage:"
	@echo "  make clean                              Remove all extracted dataset folders (keeps archives)"
	@echo "  make clean-outputs DATASET=...           Remove RLM output files for a dataset"
	@echo "  make prepare DATASET=sample_data_200    Extract + recalculate a dataset"
	@echo "  make extract DATASET=sample_data_200    Extract a dataset archive only"
	@echo "  make recalculate DATASET=sample_data_200  Recalculate answer formulas only"
	@echo "  make recalculate DATASET=... WORKERS=8    Override parallelism (default: 10)"
	@echo "  make run DATASET=sample_data_200          Run RLM bench on a dataset"
	@echo "  make run DATASET=... LIMIT=5 TASK=24-23   With optional limit or single task"
	@echo "  make rerun DATASET=sample_data_200         Re-run failed tasks from last eval"
	@echo "  make eval DATASET=sample_data_200         Recalculate outputs + evaluate"
	@echo ""
	@echo "Datasets: $(DATASETS)"

## Remove all extracted dataset folders, keep .tar.gz archives and logs
clean:
	@for ds in $(DATASETS); do \
		if [ -d "data/$$ds" ]; then \
			echo "Removing data/$$ds/"; \
			rm -rf "data/$$ds"; \
		fi; \
	done
	@echo "Done. Archives preserved."

## Remove RLM output files for a dataset
clean-outputs:
ifndef DATASET
	$(error DATASET is required. Usage: make clean-outputs DATASET=sample_data_200)
endif
	@if [ -d "data/$(DATASET)/outputs" ]; then \
		echo "Removing data/$(DATASET)/outputs/"; \
		rm -rf "data/$(DATASET)/outputs"; \
	else \
		echo "No outputs found for $(DATASET)."; \
	fi

## Extract + recalculate a dataset
prepare: extract recalculate

## Extract a specific dataset archive
extract:
ifndef DATASET
	$(error DATASET is required. Usage: make extract DATASET=sample_data_200)
endif
	@archive=$(call archive_for,$(DATASET)); \
	if [ ! -f "data/$$archive" ]; then \
		echo "Error: data/$$archive not found"; exit 1; \
	fi; \
	if [ -d "data/$(DATASET)" ]; then \
		echo "data/$(DATASET)/ already exists. Use 'make clean' first or remove it manually."; exit 1; \
	fi; \
	echo "Extracting data/$$archive ..."; \
	tar -xzf "data/$$archive" -C data/
	@echo "Extracted to data/$(DATASET)/"

## Recalculate answer file formulas with LibreOffice
recalculate:
ifndef DATASET
	$(error DATASET is required. Usage: make recalculate DATASET=sample_data_200)
endif
	@if [ ! -d "data/$(DATASET)/spreadsheet" ]; then \
		echo "Error: data/$(DATASET)/spreadsheet not found. Run 'make extract DATASET=$(DATASET)' first."; exit 1; \
	fi
	uv run python evaluation/open_spreadsheet.py --dir_path "data/$(DATASET)/spreadsheet" --recursive --workers $(WORKERS)

CONCURRENCY ?= 20

## Run RLM bench on a dataset
run:
ifndef DATASET
	$(error DATASET is required. Usage: make run DATASET=sample_data_200)
endif
	@if [ ! -d "data/$(DATASET)/spreadsheet" ]; then \
		echo "Error: data/$(DATASET)/ not found. Run 'make prepare DATASET=$(DATASET)' first."; exit 1; \
	fi
	uv run python run_bench.py --dataset $(DATASET) --concurrency $(CONCURRENCY) \
		$(if $(LIMIT),--limit $(LIMIT)) \
		$(if $(TASK),--task $(TASK)) \
		$(if $(OVERWRITE),--overwrite)

## Re-run only tasks that failed evaluation
rerun:
ifndef DATASET
	$(error DATASET is required. Usage: make rerun DATASET=sample_data_200)
endif
	uv run python run_bench.py --dataset $(DATASET) --concurrency $(CONCURRENCY) --rerun-failed

## Recalculate RLM output formulas then evaluate
eval:
ifndef DATASET
	$(error DATASET is required. Usage: make eval DATASET=sample_data_200)
endif
	@if [ ! -d "data/$(DATASET)/outputs/single_rlm" ]; then \
		echo "Error: No outputs found. Run 'make run DATASET=$(DATASET)' first."; exit 1; \
	fi
	@stamp="data/$(DATASET)/outputs/single_rlm/.recalculated"; \
	if [ -f "$$stamp" ] && \
	   [ -z "$$(find "data/$(DATASET)/outputs/single_rlm" -name '*_output.xlsx' -newer "$$stamp" 2>/dev/null)" ]; then \
		echo "No new outputs since last recalculation, skipping."; \
	else \
		echo "Recalculating output formulas..."; \
		uv run python evaluation/open_spreadsheet.py --dir_path "data/$(DATASET)/outputs/single_rlm" --workers $(WORKERS) && \
		touch "$$stamp"; \
	fi
	@echo "Evaluating..."
	uv run python evaluate_rlm.py --setting single --model rlm --dataset $(DATASET) \
		$(if $(LIMIT),--limit $(LIMIT))
