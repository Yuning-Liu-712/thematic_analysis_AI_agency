# LLM-Assisted Thematic Analysis Pipeline

This pipeline was developed as part of a research project studying how people perceive and experience agency in their interactions with AI. The project examines attitudes toward AI, feelings of control, and the role AI plays in supporting personal goals — drawing on open-ended survey responses from a nationally representative sample. We are currently working on the paper and will share more details, including the full citation, upon publication.

A Python pipeline for automated thematic content analysis of open-ended survey responses using large language models (LLMs). The pipeline generates a shared codebook across the full sample, classifies responses using majority-vote labeling, identifies demographic-specific unique themes, and produces publication-ready figures and summary outputs.

This code accompanies the paper:
> [citation to be added upon publication]

---

## Overview

The pipeline processes one open-ended survey question at a time. For each question it runs the following phases:

| Phase | Description |
|-------|-------------|
| 1 | Build a shared codebook from the full sample via multi-run LLM induction and consensus merging |
| 2 | Prune low-frequency themes below a prevalence threshold |
| 3 | Apply the shared codebook to classify responses for all demographic subgroups |
| 3.5 | (Optional) Generate a stratified validation sample for human inter-rater reliability coding |
| 4–5 | Gap screening per demographic subgroup — identifies responses not captured by shared themes, then induces unique themes from those residuals |
| 6 | Classify responses against each demographic's unique codebook |
| 7 | Generate figures (bar charts, quote-card tiles) and an Excel summary table |

Each phase skips automatically if its output files already exist, so the pipeline is safe to re-run after interruption or after manually editing a codebook file.

---

## Requirements

- Python 3.9+
- An OpenAI-compatible API endpoint (tested with GPT-4o-mini via Harvard's Azure OpenAI gateway; any OpenAI-compatible endpoint works)

Install dependencies:

```bash
pip install -r requirements.txt
```

---

## Data format

The pipeline expects two CSV files in your data directory:

**`uas738_open_answers.csv`** — long-format open-ended responses:

| Column | Description |
|--------|-------------|
| `uasid` | Respondent identifier |
| `question` | Question identifier (e.g. `sc003`) |
| `answer` | Open-ended text response |

**`uas738.csv`** — respondent demographics:

| Column | Description |
|--------|-------------|
| `uasid` | Respondent identifier |
| `age` | Numeric age |
| `gender` | Gender string (`0 Female` / `1 Male`) |

To adapt the pipeline to your own data, rename your columns to match the above or update the column references in the `DATA LOADING & SUBGROUPS` section of the script.

---

## Configuration

Open `llm_thematic_pipeline.py` and edit the `CONFIG` section near the top of the file:

```python
QUESTION_TO_RUN = 'sc003'       # question identifier to process

url     = 'https://your-api-endpoint/v1/chat/completions'
headers = {
    'Content-Type': 'application/json',
    'api-key': 'YOUR_API_KEY_HERE',
}

MODEL             = 'gpt-4o-mini'   # model name at your endpoint
uas_path          = Path(r'path/to/your/data')   # directory containing input CSVs
```

Key parameters:

| Parameter | Default | Description |
|-----------|---------|-------------|
| `N_RUNS` | 3 | LLM runs for codebook induction (consensus merge) |
| `N_CLASSIFICATION_RUNS` | 5 | Runs for majority-vote classification |
| `PRUNE_THRESHOLD` | 0.03 | Drop shared themes below this prevalence (3%) |
| `MIN_UNIQUE_PRUNE_N` | 5 | Drop unique themes assigned to fewer than N responses |
| `MAX_WORKERS` | 4 | Parallel API threads — reduce if hitting rate limits |
| `RUN_HUMAN_VALIDATION` | False | Set to True to generate an inter-rater validation sample |
| `VALIDATION_SAMPLE_N` | 100 | Number of responses in the validation sample |

---

## Running the pipeline

```bash
python llm_thematic_pipeline.py
```

The pipeline will pause at four human checkpoints (CP1–CP4) where it saves a JSON codebook file for review, opens it, and waits for you to press Enter before continuing. At each checkpoint you can:

- Rename theme labels
- Tighten or rewrite definitions
- Delete spurious themes
- Merge near-duplicate themes by removing one key

The reviewed codebook is saved as `{tag}_REVIEWED.json`. On subsequent runs, if this file exists the checkpoint is skipped automatically.

---

## Output files

All outputs are written to `out_path` (configured above), organized into subdirectories:

```
out_path/
├── codebooks/          # generated and reviewed codebook JSON files
├── labeled/            # classified response CSVs and stability reports
├── examples/           # example responses per theme
├── plots/              # figure PNG files (300 dpi)
├── logs/               # full console log per run
├── cross_group_freq_*.csv        # theme prevalence by demographic
├── unique_summary_*.csv          # unique theme counts
└── results_summary_*.txt         # plain-text results summary per question
```

An Excel table (`{question}_thematic_table.xlsx`) is also saved to `out_path` with one sheet per demographic group, showing theme prevalence and representative quotes.

---

## Demographic groups

The pipeline runs analysis for four groups defined in the `DATA LOADING & SUBGROUPS` section:

| Key | Definition |
|-----|------------|
| `all` | Full sample |
| `old` | Age 65+ |
| `young_female` | Age ≤ 35, Female |
| `young_male` | Age ≤ 35, Male |

To use different demographic splits, edit the `demo_map` dictionary.

---

## Citation

If you use this pipeline in your research, please cite:

> [citation to be added upon publication]

---

## License

MIT License. See `LICENSE` for details.
