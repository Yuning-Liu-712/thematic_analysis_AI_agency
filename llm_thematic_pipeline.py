# ─────────────────────────────────────────────────────────────────────────────
# llm_thematic_pipeline.py
#
# LLM-assisted thematic analysis pipeline for open-ended survey responses.
#
# Processes one question at a time. Set QUESTION_TO_RUN below to select
# the question. The pipeline builds a shared codebook from the full sample,
# classifies responses using majority-vote LLM labeling, identifies
# demographic-specific unique themes via gap screening, and generates
# figures and summary outputs.
#
# Phases:
#   1  — Build shared codebook (multi-run + consensus merge)
#   2  — Prune low-frequency shared themes
#   3  — Apply shared codebook to all demographic subgroups
#   3.5 — Optional human validation sample with inter-rater metrics
#   4-5 — Gap screening and unique theme detection per demographic
#   6  — Classify unique themes for each demographic
#   7  — Generate bar chart figures (Figs 1-7, 9, 11) and Excel table
# ─────────────────────────────────────────────────────────────────────────────

QUESTION_TO_RUN = 'as001b'   # question identifier to process

import sys
import os
import re
import json
import math
import textwrap
import threading
import colorsys
import requests
from pathlib import Path
from datetime import datetime
from collections import defaultdict, Counter
from concurrent.futures import ThreadPoolExecutor, as_completed

import pandas as pd
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
from sklearn.metrics import precision_recall_fscore_support, cohen_kappa_score
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────────────────────────────────────
# LOGGING
# ─────────────────────────────────────────────────────────────────────────────

class _Tee:
    def __init__(self, *streams):
        self._streams = streams
    def write(self, msg):
        for s in self._streams:
            s.write(msg)
            s.flush()
    def flush(self):
        for s in self._streams:
            s.flush()

# ─────────────────────────────────────────────────────────────────────────────
# TIMER
# ─────────────────────────────────────────────────────────────────────────────

class _Timer:
    def __init__(self):
        self._start = datetime.now()
    def elapsed_str(self):
        secs = int((datetime.now() - self._start).total_seconds())
        h, rem = divmod(secs, 3600)
        m, s   = divmod(rem, 60)
        return f'{h}h {m:02d}m {s:02d}s' if h else f'{m}m {s:02d}s'
    def reset(self):
        self._start = datetime.now()

_timer = _Timer()

# ─────────────────────────────────────────────────────────────────────────────
# THREAD-SAFE API CALL COUNTER
# ─────────────────────────────────────────────────────────────────────────────

_counter_lock = threading.Lock()
_api_stats    = {'calls': 0, 'errors': 0}

# ─────────────────────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────────────────────

url = "https://go.apis.huit.harvard.edu/ais-openai-direct-limited-schools/v1/chat/completions"
headers = {
    'Content-Type': 'application/json',
    'api-key': 'YOUR_API_KEY_HERE'
  }

MODEL                  = 'gpt-5.4-mini'
N_RUNS                 = 3
N_CLASSIFICATION_RUNS  = 5
MAJORITY_THRESHOLD     = 3
STABILITY_STABLE       = 0.8
STABILITY_UNCERTAIN    = 0.6
VALIDATION_SAMPLE_N    = 100   # validation sample size
GAP_SCREEN_BATCH_SIZE  = 10    # responses per batch in gap-screening step
RUN_HUMAN_VALIDATION   = False  # set to True to enable Phase 3.5 human validation
MIN_CARD_DISPLAY_N     = 5     # Fig 11: hide themes with fewer responses than this
SEEDS                  = [321, 712, 916]
CHUNK_SIZE             = 100
MAX_WORKERS            = 4
MIN_RESPONSES          = 10
PRUNE_THRESHOLD        = 0.03
NONE_RATE_WARN         = 0.15
RUN_STABILITY_CHECK    = False
MIN_EXAMPLES           = 5
MIN_UNIQUE_PRUNE_N     = 5     # prune unique themes with fewer responses than this

# ── Figure 9 constants ────────────────────────────────────────────────────────
FIG9_BASE_COLORS = ['#729ECE','#FF9E4A','#67BF5C','#ED665D','#AD8BC9',
                    '#A8786E','#ED97CA','#A2A2A2','#CDCC5D','#6DCCDA']
FIG9_ALPHA_CYCLE      = [1.0, 0.60, 0.35]
FIG9_INSIDE_THRESHOLD = 6.0   # pct > this → label inside bar (white), else outside (black)

# ── Figure 11 constants ───────────────────────────────────────────────────────
FIG11_DEMO_SPECS = [
    {'demo':'old',          'label':'Older Adults (Age 65+)',    'header_clr':'#C97B50','card_clr':'#FDF4EE','title_clr':'#7A3A15','badge_clr':'#A85A2A'},
    {'demo':'young_female', 'label':'Young Female (Age 18-35)', 'header_clr':'#8E6BAD','card_clr':'#F6F1FB','title_clr':'#52277A','badge_clr':'#6B3F9A'},
    {'demo':'young_male',   'label':'Young Male (Age 18-35)',   'header_clr':'#3F9BAD','card_clr':'#EEF8FA','title_clr':'#1A5F6E','badge_clr':'#1F7A8C'},
]
FIG11_MIN_N    = 5
FIG11_CARD_H   = 0.5   # card height; controls header/body proportions
FIG11_CARD_GAP = 0.22
FIG11_SLOT_H   = FIG11_CARD_H + FIG11_CARD_GAP
FIG11_HDR_FRAC = 0.26   # header fraction of card height (header 26% → body 74%)

uas_path = Path(r'path/to/your/data')  # set to your data directory
out_path = uas_path / 'robust_analysis3'   # output subfolder; rename as needed
for _sub in ['codebooks', 'labeled', 'plots', 'examples', 'logs']:
    (out_path / _sub).mkdir(parents=True, exist_ok=True)

# ── Logging ───────────────────────────────────────────────────────────────────
_ts              = datetime.now().strftime('%Y%m%d_%H%M%S')
_log_path        = out_path / 'logs' / f'run_{QUESTION_TO_RUN}_{_ts}.txt'
_log_file        = open(_log_path, 'w', encoding='utf-8')
_original_stdout = sys.stdout
sys.stdout       = _Tee(_original_stdout, _log_file)

print(f'Run started    : {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}')
print(f'Question       : {QUESTION_TO_RUN}')
print(f'Model          : {MODEL}  |  chunk_size={CHUNK_SIZE}  |  max_workers={MAX_WORKERS}')
print(f'N_CLASSIFICATION_RUNS : {N_CLASSIFICATION_RUNS}  |  MAJORITY_THRESHOLD={MAJORITY_THRESHOLD}')
print(f'Log file       : {_log_path}')
print(f'Output dir     : {out_path}')

# ─────────────────────────────────────────────────────────────────────────────
# QUESTIONS
# ─────────────────────────────────────────────────────────────────────────────

TARGET_QUESTIONS = [QUESTION_TO_RUN]

question_dict = {
    'ai002b': 'In a sentence or two, please describe a time when AI made you feel more able to reach your goals.',
    'as001b': 'In a sentence or two, please describe a time when you used [most used AI], where you felt very much in control.',
    'sc003':  'In a sentence or two, please tell us what you are most excited about regarding AI (for yourself or society at large).',
    'sc004':  'In a sentence or two, please tell us your biggest concern regarding AI (for yourself or society at large).',
}

# ─────────────────────────────────────────────────────────────────────────────
# DATA LOADING & SUBGROUPS
# ─────────────────────────────────────────────────────────────────────────────

print('\nLoading data...')
tf_base = pd.read_csv(uas_path / 'uas738_open_answers.csv', encoding='latin1')
ua1     = pd.read_csv(uas_path / 'uas738.csv')
tf_base = pd.merge(
    tf_base,
    ua1[['uasid', 'age', 'gender']].drop_duplicates(),
    on='uasid', how='inner'
)

n_before = len(tf_base)
tf_base  = tf_base.loc[
    tf_base['answer'].astype(str).str.strip().str.len() >= 10
].drop_duplicates(subset=['uasid', 'question', 'answer']).reset_index(drop=True)
print(f'  Dropped {n_before - len(tf_base)} rows (too short or duplicate); {len(tf_base)} remain')

age_num = pd.to_numeric(tf_base['age'], errors='coerce')
demo_map = {
    'all':          tf_base,
    'old':          tf_base.loc[age_num >= 65].reset_index(drop=True),
    'young_female': tf_base.loc[(age_num <= 35) & (tf_base['gender'] == '0 Female')].reset_index(drop=True),
    'young_male':   tf_base.loc[(age_num <= 35) & (tf_base['gender'] == '1 Male')].reset_index(drop=True),
}
for name, df in demo_map.items():
    print(f'  {name:15s}: {len(df):>5d} respondents')

# ─────────────────────────────────────────────────────────────────────────────
# LLM HELPER
# ─────────────────────────────────────────────────────────────────────────────

def call_gpt(prompt, model=MODEL, temperature=0.0):
    with _counter_lock:
        _api_stats['calls'] += 1
        call_n = _api_stats['calls']
    t0 = datetime.now()
    try:
        payload  = json.dumps({
            'model': model,
            'messages': [{'role': 'user', 'content': prompt}],
            'temperature': temperature,
        })
        response = requests.post(url, headers=headers, data=payload)
        res      = json.loads(response.text)
        content  = res['choices'][0]['message']['content']
        match    = re.search(r'\{.*\}', content, re.DOTALL)
        if not match:
            raise ValueError(f'No valid JSON:\n{content[:300]}')
        result = json.loads(match.group())
        secs   = (datetime.now() - t0).total_seconds()
        print(f'      API #{call_n:>4d} | {secs:4.1f}s | total elapsed: {_timer.elapsed_str()}')
        return result
    except Exception as e:
        with _counter_lock:
            _api_stats['errors'] += 1
        secs = (datetime.now() - t0).total_seconds()
        print(f'      API #{call_n:>4d} | ERROR after {secs:.1f}s: {e} | elapsed: {_timer.elapsed_str()}')
        raise

# ─────────────────────────────────────────────────────────────────────────────
# PROMPT BUILDERS
# ─────────────────────────────────────────────────────────────────────────────

def _prompt_merge(extractive, question_text):
    return textwrap.dedent(f"""\
You are a qualitative researcher doing thematic content analysis on participants' short responses to:
"{question_text}"

Please read the following responses and identify recurring ideas or topics.
Summarize them into a list of initial codes where each code has:
  -- A concise, descriptive label (3–7 words)
  -- A clear definition (1–2 sentences)

Output strictly as a JSON object:
{{
  "Label 1": "Definition of label 1.",
  "Label 2": "Definition of label 2.",
  ...
}}
Do not include any text outside the JSON block.

Responses:
{extractive}
""")


def _prompt_merge2(extractive, codebook, question_text):
    return textwrap.dedent(f"""\
You are a qualitative researcher doing iterative thematic analysis on responses to:
"{question_text}"

Existing codebook:
{json.dumps(codebook, ensure_ascii=False, indent=2)}

New responses:
{extractive}

Update the codebook:
-- Keep valid labels; refine definitions if new nuances emerge.
-- Merge labels that overlap substantially.
-- Add new labels for genuinely new recurring ideas.
-- Remove labels no longer supported.

Output strictly as valid JSON:
{{
  "Label 1": "Updated definition.",
  ...
}}
Do not include any text outside the JSON block.
""")


def _prompt_consensus_merge(codebooks_list, question_text):
    formatted = "\n\n".join([
        f"## Codebook {i + 1}\n{json.dumps(cb, ensure_ascii=False, indent=2)}"
        for i, cb in enumerate(codebooks_list)
    ])
    return textwrap.dedent(f"""\
You are a qualitative researcher reconciling multiple independently-developed codebooks from thematic analysis of responses to:
"{question_text}"

Each codebook was built from the same pool of responses processed in a different random order.
Merge them into one consensus codebook by:
-- 1) Grouping labels referring to the same underlying theme; merge into one with the clearest name and definition.
-- 2) Keeping labels that are genuinely distinct and appear in at least two codebooks.
-- 3) Discarding labels that appear in only one codebook and represent a narrow or idiosyncratic idea.
-- 4) Writing a clear, specific definition for each consensus label.

{formatted}

Output strictly as valid JSON:
{{
  "Label 1": "Definition.",
  ...
}}
Do not include any text outside the JSON block.
""")


def _prompt_simplify(codebook, question_text):
    return textwrap.dedent(f"""\
You are a qualitative researcher reviewing a thematic codebook developed from survey responses to:
"{question_text}"

Review the codebook and:
-- 1) Merge overlapping or redundant labels.
-- 2) Simplify label names for clarity (3–7 words).
-- 3) Refine definitions to be distinct, specific, and consistently applicable.

Current codebook:
{json.dumps(codebook, ensure_ascii=False, indent=2)}

Return revised codebook using D-numbered keys. Output only valid JSON:
{{
  "D1": {{"Label Name": "...", "Explanation": "..."}},
  "D2": {{"Label Name": "...", "Explanation": "..."}},
  ...
}}
Do not include any text outside the JSON block.
""")


def _prompt_classify(extractive, codebook, question_text):
    return textwrap.dedent(f"""\
You are a qualitative researcher conducting thematic content analysis on responses to:
"{question_text}"

Assign one or more thematic codes to each response based on its meaning and context.

Codebook:
{json.dumps(codebook, ensure_ascii=False, indent=2)}

Participant responses:
{extractive}

Guidelines:
-- Use only the code keys (e.g., "D1", "D2") — do not include label names.
-- A response may receive multiple codes if it fits several themes.
-- If no label clearly applies, assign ["None"].
-- Focus on semantic meaning, not keyword matching.
-- Apply labels consistently according to their definitions.

Output strictly as valid JSON mapping response number to a list of codes:
{{
  "1": ["D1", "D3"],
  "2": ["D2"],
  "3": ["None"]
}}
Do not include any text outside the JSON block.
""")


def _prompt_unique_themes(shared_codebook, demo_codebook, demo_label, question_text):
    return textwrap.dedent(f"""\
You are a qualitative researcher comparing two thematic codebooks developed from survey responses to:
"{question_text}"

The SHARED codebook was built from the full population.
The DEMOGRAPHIC codebook was built specifically from the {demo_label} subgroup.

Identify labels in the demographic codebook that represent themes NOT adequately covered by the shared codebook.

For each label in the demographic codebook:
-- If it is already well-covered by a shared label → exclude it.
-- If it is absent from or meaningfully distinct from all shared labels → include it as a unique theme.

SHARED codebook:
{json.dumps(shared_codebook, ensure_ascii=False, indent=2)}

DEMOGRAPHIC codebook ({demo_label}):
{json.dumps(demo_codebook, ensure_ascii=False, indent=2)}

Return ONLY the unique/distinct labels using U-numbered keys (U1, U2, ...).
If no unique themes exist, return an empty object.
Output only valid JSON:
{{
  "U1": {{"Label Name": "...", "Explanation": "..."}},
  "U2": {{"Label Name": "...", "Explanation": "..."}}
}}
""")

def _prompt_gap_screen(batch_responses, shared_codebook, question_text):
    cb_text = "\n".join(
        f"  {code}: {v.get('Label Name', '')} — {v.get('Explanation', '')}"
        if isinstance(v, dict) else f"  {code}: {v}"
        for code, v in shared_codebook.items()
    )
    responses_text = "\n".join(f"{i + 1}: {r}" for i, r in enumerate(batch_responses))
    return textwrap.dedent(f"""\
You are a qualitative researcher analyzing survey responses to:
"{question_text}"

A finalized shared codebook is provided below. Screen each response and identify whether it \
expresses any idea, nuance, or emphasis that is absent from or only WEAKLY covered by the codebook.
Be LIBERAL in flagging — if there is any meaningful signal not well captured, flag it. \
Only return flagged=false when the response is fully and clearly covered by existing labels.

Shared codebook:
{cb_text}

Responses to screen:
{responses_text}

For each response return:
- "flagged": true if it contains content not well covered, false if fully covered
- "gap_description": if flagged, 1-2 sentences describing the specific uncovered idea or nuance; \
empty string if not flagged

Output strictly as valid JSON:
{{
  "1": {{"flagged": true,  "gap_description": "Description of what is not covered."}},
  "2": {{"flagged": false, "gap_description": ""}},
  ...
}}
Do not include any text outside the JSON block.
""")


def _prompt_merge_advisor(codebook, question_text):
    cb_lines = "\n".join(
        f"  {code}: {v.get('Label Name', '')} — {v.get('Explanation', '')}"
        if isinstance(v, dict) else f"  {code}: {v}"
        for code, v in codebook.items()
    )
    return textwrap.dedent(f"""\
You are a qualitative research consultant reviewing a thematic codebook developed from survey responses to:
"{question_text}"

The codebook currently has {len(codebook)} labels. Your job is to identify opportunities to simplify it \
by flagging groups of labels that are conceptually redundant or overlapping enough to be merged into one.

Codebook:
{cb_lines}

Instructions:
-- Group together labels that share a core underlying theme and could reasonably be merged.
-- For each group, suggest a single merged label name and briefly explain why they overlap.
-- Also list labels you consider clearly distinct that should NOT be merged.
-- Be specific: reference the D-codes.

Output strictly as valid JSON in this format:
{{
  "merge_groups": [
    {{
      "codes": ["D4", "D17", "D31"],
      "suggested_label": "Labor Displacement Concerns",
      "rationale": "All three describe fear of AI eliminating human jobs and economic disruption."
    }}
  ],
  "keep_separate": ["D1", "D3", "D12"],
  "keep_separate_rationale": "These address sufficiently distinct themes and should remain as independent labels."
}}
Do not include any text outside the JSON block.
""")


# ─────────────────────────────────────────────────────────────────────────────
# SHARED LOW-LEVEL HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _make_chunks(answers):
    a = answers.reset_index(drop=True)
    return [a[i:i + CHUNK_SIZE] for i in range(0, len(a), CHUNK_SIZE)]


# ── Original single-run parallel classifier (kept for Phase 2 pruning) ────────

def _classify_chunks_parallel(answers, codebook, question_text, tag=''):
    answers   = answers.reset_index(drop=True)
    chunks    = _make_chunks(answers)
    n         = len(chunks)
    label_map = {k: v['Label Name'] for k, v in codebook.items()}
    print(f'    Classifying {len(answers)} responses | {n} chunks | '
          f'max_workers={MAX_WORKERS} | {_timer.elapsed_str()} elapsed')

    results   = [None] * n
    completed = 0

    def _do_chunk(ci):
        chunk      = chunks[ci]
        extractive = "\n".join([f"{i + 1}: {r}" for i, r in enumerate(chunk)])
        dres       = call_gpt(_prompt_classify(extractive, codebook, question_text))
        return ci, chunk, dres

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        futures = {pool.submit(_do_chunk, ci): ci for ci in range(n)}
        for future in as_completed(futures):
            ci, chunk, dres = future.result()
            results[ci]     = (chunk, dres)
            completed      += 1
            print(f'    Chunk {ci + 1:>3d}/{n} done  '
                  f'[{completed}/{n} complete | {_timer.elapsed_str()} elapsed]')

    rows = []
    for chunk, dres in results:
        if len(dres) != len(chunk):
            print(f'    Warning: expected {len(chunk)} results, got {len(dres)}')
        for i in range(len(chunk)):
            codes = dres.get(str(i + 1), ['None'])
            rows.append({
                'answer':      list(chunk)[i],
                'label_codes': "||".join(codes),
                'label_names': 'None' if 'None' in codes
                               else "||".join(label_map.get(c, c) for c in codes),
            })
    return pd.DataFrame(rows)


# ── Majority-vote classifier for Phases 3 & 6 ────────────────────────────────

def _classify_and_vote(answers, codebook, question_text, tag=''):
    """Classify each answer N_CLASSIFICATION_RUNS times (sequentially per chunk),
    then aggregate via majority vote. Chunks are processed in parallel.

    Returns a DataFrame with columns:
        answer, label_codes, label_names, agreement_score, stability_flag,
        run1_codes … run{N_CLASSIFICATION_RUNS}_codes
    """
    answers   = answers.reset_index(drop=True)
    chunks    = _make_chunks(answers)
    n         = len(chunks)
    label_map = {k: v['Label Name'] for k, v in codebook.items()}
    print(f'    [vote] Classifying {len(answers)} responses | {n} chunks | '
          f'{N_CLASSIFICATION_RUNS} runs each | max_workers={MAX_WORKERS} | '
          f'{_timer.elapsed_str()} elapsed')

    # results[ci] = list of N_CLASSIFICATION_RUNS dicts (index -> list of codes)
    chunk_run_results = [None] * n
    completed = 0

    def _do_chunk_all_runs(ci):
        chunk      = chunks[ci]
        extractive = "\n".join([f"{i + 1}: {r}" for i, r in enumerate(chunk)])
        prompt     = _prompt_classify(extractive, codebook, question_text)
        run_results = []
        for run_i in range(N_CLASSIFICATION_RUNS):
            dres = call_gpt(prompt)
            run_results.append(dres)
            print(f'    [vote] Chunk {ci + 1}/{n} run {run_i + 1}/{N_CLASSIFICATION_RUNS} done '
                  f'| {_timer.elapsed_str()}')
        return ci, chunk, run_results

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        futures = {pool.submit(_do_chunk_all_runs, ci): ci for ci in range(n)}
        for future in as_completed(futures):
            ci, chunk, run_results = future.result()
            chunk_run_results[ci]  = (chunk, run_results)
            completed             += 1
            print(f'    [vote] Chunk {ci + 1:>3d}/{n} all runs complete '
                  f'[{completed}/{n} chunks | {_timer.elapsed_str()}]')

    rows = []
    for chunk, run_results in chunk_run_results:
        chunk_list = list(chunk)
        n_chunk    = len(chunk_list)
        for i in range(n_chunk):
            idx_str = str(i + 1)
            # Collect per-run code lists for this response
            per_run_codes = []
            for run_res in run_results:
                codes = run_res.get(idx_str, ['None'])
                if not isinstance(codes, list) or len(codes) == 0:
                    codes = ['None']
                per_run_codes.append(codes)

            # ── Majority vote ─────────────────────────────────────────────────
            code_vote = Counter()
            for codes in per_run_codes:
                for c in codes:
                    code_vote[c] += 1

            majority_codes = sorted(
                [c for c, cnt in code_vote.items() if cnt >= MAJORITY_THRESHOLD]
            )
            if not majority_codes:
                majority_codes = ['None']

            majority_set = frozenset(majority_codes)

            # ── Agreement score ───────────────────────────────────────────────
            matching_runs = sum(
                1 for codes in per_run_codes if frozenset(codes) == majority_set
            )
            agreement_score = matching_runs / N_CLASSIFICATION_RUNS

            # ── Stability flag ────────────────────────────────────────────────
            if agreement_score >= STABILITY_STABLE:
                stability_flag = 'stable'
            elif agreement_score >= STABILITY_UNCERTAIN:
                stability_flag = 'uncertain'
            else:
                stability_flag = 'unstable'

            # ── Build row ─────────────────────────────────────────────────────
            row = {
                'answer':          chunk_list[i],
                'label_codes':     "||".join(majority_codes),
                'label_names':     'None' if majority_codes == ['None']
                                   else "||".join(label_map.get(c, c) for c in majority_codes),
                'agreement_score': agreement_score,
                'stability_flag':  stability_flag,
            }
            for run_i, codes in enumerate(per_run_codes, 1):
                row[f'run{run_i}_codes'] = "||".join(codes)
            rows.append(row)

    return pd.DataFrame(rows)


def _none_rate(labeled_df, tag):
    rate = (labeled_df['label_codes'] == 'None').sum() / max(len(labeled_df), 1)
    flag = '  ⚠ HIGH — codebook may be missing themes' if rate > NONE_RATE_WARN else ''
    print(f'    None rate [{tag}]: {rate:.1%}{flag}')
    return rate


def _count_df(tfa, codebook):
    all_codes = []
    for codes in tfa['label_codes']:
        if pd.isna(codes) or codes == 'None':
            continue
        all_codes.extend(codes.split("||"))
    counts = Counter(all_codes)
    df     = pd.DataFrame(counts.items(), columns=['Label Code', 'Count']).sort_values('Count', ascending=False)
    cb_df  = pd.DataFrame(
        [(k, v['Label Name']) for k, v in codebook.items()],
        columns=['Label Code', 'Label Name']
    )
    return df.merge(cb_df, on='Label Code', how='left')


def _save_examples(tfa, codebook, tag):
    examples_by_label = defaultdict(list)
    for _, row in tfa.iterrows():
        codes = row['label_codes']
        if codes == 'None' or not isinstance(codes, str):
            continue
        for code in codes.split("||"):
            examples_by_label[code.strip()].append(row['answer'])

    all_codes = []
    for codes in tfa['label_codes']:
        if pd.isna(codes) or codes == 'None':
            continue
        all_codes.extend(codes.split("||"))
    label_counts = Counter(all_codes)

    records = []
    for label, count in sorted(label_counts.items(), key=lambda x: -x[1]):
        for ex in examples_by_label.get(label, [])[:MIN_EXAMPLES]:
            records.append({'Label Code': label, 'Count': count, 'Example': ex})

    if not records:
        return
    df_ex = pd.DataFrame(records)
    df_ex['Label Name']  = df_ex['Label Code'].map(lambda x: codebook.get(x, {}).get('Label Name',  'Unknown'))
    df_ex['Explanation'] = df_ex['Label Code'].map(lambda x: codebook.get(x, {}).get('Explanation', ''))
    df_ex = df_ex[['Label Code', 'Label Name', 'Explanation', 'Count', 'Example']]
    df_ex.to_csv(out_path / 'examples' / f'{tag}_examples.csv', index=False)
    print(f'    Saved examples → {tag}_examples.csv')


def _build_codebook_single_run(answers, question_text, seed):
    shuffled = answers.sample(frac=1, random_state=seed).reset_index(drop=True)
    chunks   = _make_chunks(shuffled)
    n        = len(chunks)
    cb       = call_gpt(_prompt_merge(
        "\n".join([f"{i + 1}: {r}" for i, r in enumerate(chunks[0])]),
        question_text
    ))
    print(f'      [seed={seed}] Chunk  1/{n} done → {len(cb)} labels | {_timer.elapsed_str()}')
    for ci, chunk in enumerate(chunks[1:], 2):
        cb = call_gpt(_prompt_merge2(
            "\n".join([f"{i + 1}: {r}" for i, r in enumerate(chunk)]),
            cb, question_text
        ))
        print(f'      [seed={seed}] Chunk {ci:>2d}/{n} done → {len(cb)} labels | {_timer.elapsed_str()}')
    return cb


def _build_and_simplify(answers, question_text, question_num, tag):
    run_codebooks = [None] * N_RUNS

    def _do_run(args):
        i, seed = args
        print(f'    ── Run {i + 1}/{N_RUNS} starting (seed={seed}) | {_timer.elapsed_str()} ──')
        cb = _build_codebook_single_run(answers, question_text, seed)
        with open(out_path / 'codebooks' / f'{question_num}_{tag}_run{i + 1}.json', 'w', encoding='utf-8') as f:
            json.dump({'seed': seed, 'codebook': cb}, f, ensure_ascii=False, indent=2)
        print(f'    ── Run {i + 1}/{N_RUNS} DONE → {len(cb)} labels | {_timer.elapsed_str()} ──')
        return i, cb

    with ThreadPoolExecutor(max_workers=N_RUNS) as pool:
        futures = {pool.submit(_do_run, (i, seed)): i
                   for i, seed in enumerate(SEEDS[:N_RUNS])}
        for future in as_completed(futures):
            i, cb = future.result()
            run_codebooks[i] = cb

    print(f'    All {N_RUNS} runs complete | {_timer.elapsed_str()} elapsed')
    print(f'    Consensus merge...')
    consensus = call_gpt(_prompt_consensus_merge(run_codebooks, question_text))
    print(f'    → Consensus: {len(consensus)} labels | {_timer.elapsed_str()}')

    formatted = {
        f"D{i + 1}": {'Label Name': lbl, 'Explanation': defn}
        for i, (lbl, defn) in enumerate(consensus.items())
    }
    print(f'    Simplifying...')
    simplified = call_gpt(_prompt_simplify(formatted, question_text))
    print(f'    → Simplified: {len(simplified)} labels | {_timer.elapsed_str()}')

    with open(out_path / 'codebooks' / f'{question_num}_{tag}_codebook.json', 'w', encoding='utf-8') as f:
        json.dump({'codebook': simplified}, f, ensure_ascii=False, indent=2)
    return simplified

# ─────────────────────────────────────────────────────────────────────────────
# Sentence-case normalisation helpers
# ─────────────────────────────────────────────────────────────────────────────

def _sentence_case(s):
    """First char upper, rest lower — but keep 'I' and 'AI' always uppercase."""
    if not s:
        return s
    result = s[0].upper() + s[1:].lower()
    import re
    # Restore standalone 'I' (word-boundary pronoun)
    result = re.sub(r'\bI\b', 'I', result, flags=re.IGNORECASE)
    # Restore 'AI' as a word
    result = re.sub(r'\bai\b', 'AI', result, flags=re.IGNORECASE)
    return result

def _apply_sentence_case(codebook):
    """Normalize all Label Name fields in a codebook dict to sentence case."""
    result = {}
    for code, val in codebook.items():
        if isinstance(val, dict):
            new_val = dict(val)
            if 'Label Name' in new_val:
                new_val['Label Name'] = _sentence_case(str(new_val['Label Name']))
            result[code] = new_val
        else:
            result[code] = val
    return result

# ─────────────────────────────────────────────────────────────────────────────
# Per-label stability report
# ─────────────────────────────────────────────────────────────────────────────

def _stability_report(tfa, codebook, question_num, demo_g, phase_tag):
    """Compute per-label stability metrics and save CSV + print to stdout."""
    label_map = {k: v['Label Name'] for k, v in codebook.items()}

    # Collect all unique label codes present in the labeled data
    all_codes_in_data = set()
    for codes_str in tfa['label_codes']:
        if pd.isna(codes_str) or codes_str == 'None':
            continue
        for c in codes_str.split('||'):
            c = c.strip()
            if c and c != 'None':
                all_codes_in_data.add(c)

    run_cols = [f'run{r}_codes' for r in range(1, N_CLASSIFICATION_RUNS + 1)
                if f'run{r}_codes' in tfa.columns]

    records = []
    for code in sorted(all_codes_in_data):
        # Rows that have this code in their majority label_codes
        mask = tfa['label_codes'].apply(
            lambda x: isinstance(x, str) and code in x.split('||')
        )
        sub = tfa[mask]
        n_responses  = len(sub)
        mean_agree   = sub['agreement_score'].mean() if 'agreement_score' in sub.columns else float('nan')
        pct_unstable = (
            (sub['stability_flag'] == 'unstable').sum() / max(n_responses, 1) * 100
            if 'stability_flag' in sub.columns else float('nan')
        )

        # Label entropy: mean per-response Shannon entropy over run assignments
        if run_cols:
            entropies = []
            for _, row in sub.iterrows():
                run_sets = []
                for rc in run_cols:
                    raw = row.get(rc, 'None')
                    if pd.isna(raw):
                        raw = 'None'
                    run_sets.append(frozenset(str(raw).split('||')))
                # Distribution over distinct outcomes
                outcome_counts = Counter(run_sets)
                total_runs = len(run_sets)
                entropy = 0.0
                for cnt in outcome_counts.values():
                    p = cnt / total_runs
                    if p > 0:
                        entropy -= p * math.log2(p)
                entropies.append(entropy)
            label_entropy = float(np.mean(entropies)) if entropies else float('nan')
        else:
            label_entropy = float('nan')

        records.append({
            'Label Code':    code,
            'Label Name':    label_map.get(code, code),
            'N Responses':   n_responses,
            'Mean Agreement': round(mean_agree, 4),
            '% Unstable':    round(pct_unstable, 2),
            'Label Entropy': round(label_entropy, 4),
        })

    report_df = pd.DataFrame(records)
    fname = f'stability_report_{question_num}_{demo_g}_{phase_tag}.csv'
    report_df.to_csv(out_path / 'labeled' / fname, index=False)
    print(f'\n    ── Stability Report [{phase_tag}] for {question_num}/{demo_g} ──')
    print(report_df.to_string(index=False))
    print(f'    Saved → {fname}\n')
    return report_df

# ─────────────────────────────────────────────────────────────────────────────
# Merge advisor — runs before Checkpoint 1
# ─────────────────────────────────────────────────────────────────────────────

def _merge_advisor(codebook, question_num, question_text):
    """Call LLM to suggest label merges; save and open result alongside FOR_REVIEW files."""
    out_file = out_path / 'codebooks' / f'{question_num}_cp1_merge_suggestions.json'
    if out_file.exists():
        print(f'\n  [Merge Advisor] SKIP — suggestions already exist, loading.')
        with open(out_file, encoding='utf-8') as f:
            suggestions = json.load(f)
    else:
        print(f'\n  [Merge Advisor] Running LLM merge advisor ({len(codebook)} labels) | '
              f'{_timer.elapsed_str()} elapsed...')
        suggestions = call_gpt(_prompt_merge_advisor(codebook, question_text))
        with open(out_file, 'w', encoding='utf-8') as f:
            json.dump(suggestions, f, ensure_ascii=False, indent=2)
        print(f'  [Merge Advisor] Done — '
              f'{len(suggestions.get("merge_groups", []))} merge groups suggested | '
              f'{_timer.elapsed_str()}')

    # Print a human-readable summary to the log
    print(f'\n  ── Merge Advisor Summary ──────────────────────────────────────')
    for i, grp in enumerate(suggestions.get('merge_groups', []), 1):
        codes   = ', '.join(grp.get('codes', []))
        label   = grp.get('suggested_label', '')
        rationale = grp.get('rationale', '')
        print(f'  Group {i}: [{codes}] → "{label}"')
        print(f'           {rationale}')
    keep = suggestions.get('keep_separate', [])
    if keep:
        print(f'\n  Keep separate: {", ".join(keep)}')
        print(f'  {suggestions.get("keep_separate_rationale", "")}')
    print(f'  ───────────────────────────────────────────────────────────────')

    return out_file   # return path so _human_checkpoint can open it


# ─────────────────────────────────────────────────────────────────────────────
# Human checkpoint
# ─────────────────────────────────────────────────────────────────────────────

def _human_checkpoint(tag, codebook, examples_df=None, instructions='', extra_files=None,
                      n_responses=None):
    """Interactive human codebook review checkpoint.

    Checks for an existing REVIEWED file (skip if found), otherwise saves
    FOR_REVIEW files, opens them, and waits for the user to edit and confirm.
    Returns the (possibly edited) codebook dict.

    n_responses : if provided, prints total N in the banner.
    """
    reviewed_path   = out_path / 'codebooks' / f'{tag}_REVIEWED.json'
    for_review_json = out_path / 'codebooks' / f'{tag}_FOR_REVIEW.json'
    for_review_csv  = out_path / 'codebooks' / f'{tag}_FOR_REVIEW.csv'

    if reviewed_path.exists():
        print(f'\n  [Checkpoint {tag}] SKIP — REVIEWED file exists, loading it.')
        with open(reviewed_path, encoding='utf-8') as f:
            return json.load(f)

    # ── Save FOR_REVIEW JSON ──────────────────────────────────────────────────
    with open(for_review_json, 'w', encoding='utf-8') as f:
        json.dump(codebook, f, ensure_ascii=False, indent=2)

    # ── Build and save FOR_REVIEW CSV ─────────────────────────────────────────
    csv_rows = []
    for code, val in codebook.items():
        if isinstance(val, dict):
            label_name = val.get('Label Name', val.get('label_name', ''))
            definition = val.get('Explanation', val.get('explanation', val.get('Definition', '')))
        else:
            label_name = str(val)
            definition = ''

        # Pull up to 5 examples from examples_df if provided
        examples = [''] * 5
        if examples_df is not None and 'Label Code' in examples_df.columns:
            sub = examples_df[examples_df['Label Code'] == code]
            if 'Example' in sub.columns:
                ex_list = sub['Example'].dropna().tolist()[:5]
                for ei, ex in enumerate(ex_list):
                    examples[ei] = ex

        row = {
            'Code':       code,
            'Label Name': label_name,
            'Definition': definition,
            'N Responses': '',
        }
        for ei in range(5):
            row[f'Example {ei + 1}'] = examples[ei]
        csv_rows.append(row)

    pd.DataFrame(csv_rows).to_csv(for_review_csv, index=False)

    # ── Open files ────────────────────────────────────────────────────────────
    for fpath in [for_review_json, for_review_csv] + (list(extra_files) if extra_files else []):
        try:
            os.startfile(str(fpath))
        except Exception:
            pass

    # ── Print banner ──────────────────────────────────────────────────────────
    print(f'\n{"=" * 70}')
    print(f'  HUMAN CHECKPOINT: {tag}')
    print(f'  {instructions}')
    if n_responses is not None:
        print(f'  Total responses in this codebook: N = {n_responses}')
    print(f'  FOR_REVIEW JSON : {for_review_json}')
    print(f'  FOR_REVIEW CSV  : {for_review_csv}')
    print(f'  Edit the JSON file, save it, then press Enter here to continue.')
    print(f'{"=" * 70}')

    # ── Wait for valid JSON ───────────────────────────────────────────────────
    while True:
        input('  Press Enter when done editing to continue...')
        try:
            with open(for_review_json, encoding='utf-8') as f:
                reviewed_codebook = json.load(f)
            # Save as REVIEWED
            with open(reviewed_path, 'w', encoding='utf-8') as f:
                json.dump(reviewed_codebook, f, ensure_ascii=False, indent=2)
            print(f'  Codebook accepted and saved to {reviewed_path}')
            return reviewed_codebook
        except json.JSONDecodeError as e:
            print(f'  JSON error — please fix and press Enter again: {e}')

# ─────────────────────────────────────────────────────────────────────────────
# PIPELINE PHASES — each skips if output already exists
# ─────────────────────────────────────────────────────────────────────────────

def phase1_shared_codebook(answers_all, question_text, question_num):
    # Note: delete output files to force re-run after codebook edits
    out_file = out_path / 'codebooks' / f'{question_num}_shared_codebook.json'
    if out_file.exists():
        print(f'\n  [Phase 1] SKIP — loading existing shared codebook')
        cb = json.load(open(out_file, encoding='utf-8'))['codebook']
        return _apply_sentence_case(cb)
    print(f'\n  [Phase 1] Building shared codebook  '
          f'({len(answers_all)} responses | {_timer.elapsed_str()} elapsed)...')
    cb = _build_and_simplify(answers_all, question_text, question_num, 'shared')
    return _apply_sentence_case(cb)


def phase2_prune(shared_codebook, answers_all, question_text, question_num):
    # Note: delete output files to force re-run after codebook edits
    out_file     = out_path / 'codebooks' / f'{question_num}_shared_pruned.json'
    examples_csv = out_path / 'examples' / f'prune_pass_{question_num}_examples.csv'

    if out_file.exists():
        print(f'\n  [Phase 2] SKIP — loading existing pruned codebook')
        pruned = json.load(open(out_file, encoding='utf-8'))['codebook']
        pruned = _apply_sentence_case(pruned)
        examples_df = pd.read_csv(examples_csv) if examples_csv.exists() else None
        return pruned, examples_df

    print(f'\n  [Phase 2] Pruning shared codebook  '
          f'(threshold >= {PRUNE_THRESHOLD:.0%} | {_timer.elapsed_str()} elapsed)...')
    # Single-run classify for pruning (using the original parallel helper)
    labeled    = _classify_chunks_parallel(answers_all, shared_codebook, question_text)
    _none_rate(labeled, 'shared/all — pre-prune')
    all_codes  = [c for row in labeled['label_codes']
                  if row != 'None' and isinstance(row, str) for c in row.split("||")]
    code_count = Counter(all_codes)
    n_coded    = len(labeled.loc[labeled['label_codes'] != 'None'])
    keep       = {code for code, cnt in code_count.items()
                  if cnt / max(n_coded, 1) >= PRUNE_THRESHOLD}
    dropped    = [k for k in shared_codebook if k not in keep]
    if dropped:
        print(f'    Pruned {len(dropped)} labels: {[shared_codebook[k]["Label Name"] for k in dropped]}')
    else:
        print(f'    No labels pruned — all above threshold')
    pruned = {f"D{i + 1}": v for i, (k, v) in enumerate(
        {k: v for k, v in shared_codebook.items() if k in keep}.items()
    )}
    pruned = _apply_sentence_case(pruned)
    with open(out_file, 'w', encoding='utf-8') as f:
        json.dump({'codebook': pruned}, f, ensure_ascii=False, indent=2)
    print(f'    → Pruned codebook: {len(pruned)} labels | {_timer.elapsed_str()}')

    # Save examples for checkpoint
    _save_examples(labeled, pruned, f'prune_pass_{question_num}')
    examples_df = pd.read_csv(examples_csv) if examples_csv.exists() else None
    return pruned, examples_df


def phase3_apply_shared(pruned_codebook, question_text, question_num, tf_demo, demo_g):
    # Note: delete output files to force re-run after codebook edits
    out_file = out_path / 'labeled' / f'shared_{question_num}_{demo_g}_labeled.csv'
    if out_file.exists():
        print(f'\n  [Phase 3] SKIP {demo_g} — loading existing labeled file')
        return pd.read_csv(out_file)
    print(f'\n  [Phase 3] Shared codebook → {demo_g} | {_timer.elapsed_str()} elapsed')
    answers = tf_demo.loc[tf_demo['question'] == question_num, 'answer'].reset_index(drop=True)
    if len(answers) < MIN_RESPONSES:
        print(f'    Skipping {demo_g}: only {len(answers)} responses')
        return None

    # majority-vote classifier
    labeled = _classify_and_vote(answers, pruned_codebook, question_text, tag=demo_g)
    _none_rate(labeled, f'shared/{demo_g}')
    tfa = pd.merge(
        tf_demo.loc[tf_demo['question'] == question_num],
        labeled, on='answer', how='inner'
    ).drop_duplicates()
    tfa.to_csv(out_file, index=False)
    _save_examples(tfa, pruned_codebook, f'shared_{question_num}_{demo_g}')
    print(f'    → {len(tfa)} labeled responses saved | {_timer.elapsed_str()}')

    # stability report
    _stability_report(tfa, pruned_codebook, question_num, demo_g, 'phase3')
    return tfa


def phase4_5_unique_themes(pruned_codebook, question_text, question_num, tf_demo, demo_g):
    """Response-level gap screening → cluster gaps → validate → prune → human checkpoint.

    Step 1 — Screen every response in batches of GAP_SCREEN_BATCH_SIZE. Liberal flagging.
    Step 2 — Cluster flagged gap descriptions into candidate themes via _build_and_simplify.
    Step 3 — Validate candidates against shared codebook; drop anything already covered.
    Step 3.3 — Quick count pass: prune unique themes with count < MIN_UNIQUE_PRUNE_N.
    Step 3.5 — Human checkpoint: open pruned unique-theme JSON + examples CSV.
    """
    cp3_tag       = f'{question_num}_{demo_g}_cp3_unique'
    reviewed_file = out_path / 'codebooks' / f'{cp3_tag}_REVIEWED.json'
    gap_flags_file  = out_path / 'codebooks' / f'{question_num}_{demo_g}_gap_flags.json'
    candidate_file  = out_path / 'codebooks' / f'{question_num}_{demo_g}_candidate_unique.json'
    unique_file     = out_path / 'codebooks' / f'{question_num}_{demo_g}_unique.json'

    # Full skip if human has already reviewed
    if reviewed_file.exists():
        print(f'\n  [Phase 4-5] SKIP {demo_g} — loading reviewed unique themes')
        with open(reviewed_file, encoding='utf-8') as f:
            return json.load(f)

    answers = tf_demo.loc[
        tf_demo['question'] == question_num, 'answer'
    ].reset_index(drop=True)
    if len(answers) < MIN_RESPONSES:
        print(f'\n  [Phase 4-5] Skipping {demo_g}: only {len(answers)} responses')
        return {}

    print(f'\n  [Phase 4-5] Unique theme detection → {demo_g} | '
          f'{len(answers)} responses | {_timer.elapsed_str()}')

    # ── Step 1: Per-response gap screening ───────────────────────────────────
    if gap_flags_file.exists():
        print(f'    [Step 1] SKIP — loading existing gap flags')
        with open(gap_flags_file, encoding='utf-8') as f:
            gap_flags = json.load(f)
    else:
        print(f'    [Step 1] Screening all {len(answers)} responses '
              f'(batches of {GAP_SCREEN_BATCH_SIZE}) | {_timer.elapsed_str()}')
        answers_list = answers.tolist()
        batches      = [
            answers_list[i:i + GAP_SCREEN_BATCH_SIZE]
            for i in range(0, len(answers_list), GAP_SCREEN_BATCH_SIZE)
        ]
        gap_flags  = {}
        batch_results = [None] * len(batches)

        def _screen_batch(bi):
            batch  = batches[bi]
            result = call_gpt(_prompt_gap_screen(batch, pruned_codebook, question_text))
            return bi, batch, result

        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
            futures = {pool.submit(_screen_batch, bi): bi for bi in range(len(batches))}
            for future in as_completed(futures):
                bi, batch, result = future.result()
                batch_results[bi] = (batch, result)
                print(f'      Batch {bi + 1}/{len(batches)} done | {_timer.elapsed_str()}')

        for bi, (batch, result) in enumerate(batch_results):
            offset = bi * GAP_SCREEN_BATCH_SIZE
            for local_str, val in result.items():
                local_idx  = int(local_str)          # 1-indexed within batch
                global_idx = offset + local_idx      # 1-indexed globally
                gap_flags[str(global_idx)] = {
                    'answer':          batch[local_idx - 1],
                    'flagged':         val.get('flagged', False),
                    'gap_description': val.get('gap_description', '').strip(),
                }

        with open(gap_flags_file, 'w', encoding='utf-8') as f:
            json.dump(gap_flags, f, ensure_ascii=False, indent=2)

        n_flagged = sum(1 for v in gap_flags.values() if v.get('flagged'))
        print(f'    [Step 1] Done — {n_flagged}/{len(answers)} responses flagged | '
              f'{_timer.elapsed_str()}')

    gap_descriptions = [
        v['gap_description'] for v in gap_flags.values()
        if v.get('flagged') and v.get('gap_description', '').strip()
    ]

    if not gap_descriptions:
        print(f'    No gap descriptions found — no unique themes for {demo_g}')
        with open(unique_file, 'w', encoding='utf-8') as f:
            json.dump({'unique_themes': {}}, f, ensure_ascii=False, indent=2)
        return {}

    print(f'    {len(gap_descriptions)} gap descriptions collected for clustering')

    # ── Step 2: Cluster gap descriptions into candidate themes ────────────────
    if candidate_file.exists():
        print(f'    [Step 2] SKIP — loading existing candidate themes')
        with open(candidate_file, encoding='utf-8') as f:
            candidate_codebook = json.load(f)['codebook']
    else:
        print(f'    [Step 2] Clustering {len(gap_descriptions)} gap descriptions | '
              f'{_timer.elapsed_str()}')
        gap_series         = pd.Series(gap_descriptions)
        gap_question_text  = (
            f'gap descriptions of ideas not covered by the shared codebook '
            f'(original survey question: {question_text})'
        )
        candidate_codebook = _build_and_simplify(
            gap_series, gap_question_text,
            f'{question_num}_{demo_g}', 'gaps_candidate'
        )
        with open(candidate_file, 'w', encoding='utf-8') as f:
            json.dump({'codebook': candidate_codebook}, f, ensure_ascii=False, indent=2)
        print(f'    [Step 2] {len(candidate_codebook)} candidate themes | {_timer.elapsed_str()}')

    # ── Step 3: Validate candidates against shared codebook ───────────────────
    if unique_file.exists():
        print(f'    [Step 3] SKIP — loading existing validated unique themes')
        with open(unique_file, encoding='utf-8') as f:
            unique_themes = json.load(f)['unique_themes']
    else:
        print(f'    [Step 3] Validating {len(candidate_codebook)} candidates against '
              f'shared codebook | {_timer.elapsed_str()}')
        unique_themes = call_gpt(
            _prompt_unique_themes(pruned_codebook, candidate_codebook, demo_g, question_text)
        )
        with open(unique_file, 'w', encoding='utf-8') as f:
            json.dump({'unique_themes': unique_themes}, f, ensure_ascii=False, indent=2)
        if unique_themes:
            names = [v['Label Name'] for v in unique_themes.values() if isinstance(v, dict)]
            print(f'    [Step 3] {len(unique_themes)} unique themes after validation: '
                  f'{names} | {_timer.elapsed_str()}')
        else:
            print(f'    [Step 3] No unique themes survived validation | {_timer.elapsed_str()}')

    if not unique_themes:
        return {}

    # Apply sentence case after validation
    unique_themes = _apply_sentence_case(unique_themes)

    # ── Step 3.3: Quick count pass — prune low-frequency unique themes ────────
    pruned_unique_file = out_path / 'codebooks' / f'{question_num}_{demo_g}_unique_pruned.json'

    if pruned_unique_file.exists():
        print(f'    [Step 3.3] SKIP — loading pruned unique themes')
        with open(pruned_unique_file, encoding='utf-8') as f:
            unique_themes = json.load(f)
    else:
        print(f'    [Step 3.3] Count pass to prune unique themes '
              f'(MIN_UNIQUE_PRUNE_N={MIN_UNIQUE_PRUNE_N}) | {_timer.elapsed_str()}')
        # Single-run classification of all demo answers against unique_themes
        count_labeled = _classify_chunks_parallel(answers, unique_themes, question_text,
                                                  tag=f'{demo_g}_unique_count')
        # Count codes
        all_u_codes = []
        for codes_str in count_labeled['label_codes']:
            if pd.isna(codes_str) or codes_str == 'None':
                continue
            all_u_codes.extend(codes_str.split('||'))
        u_code_counts = Counter(all_u_codes)

        # Identify dropped and kept themes
        dropped_u = {code: cnt for code, cnt in u_code_counts.items()
                     if cnt < MIN_UNIQUE_PRUNE_N}
        # Also drop codes that got zero responses (not in u_code_counts at all)
        zero_u = {code for code in unique_themes if code not in u_code_counts}
        all_dropped = set(dropped_u.keys()) | zero_u

        if all_dropped:
            for code in sorted(all_dropped):
                cnt = u_code_counts.get(code, 0)
                name = unique_themes.get(code, {}).get('Label Name', code) if isinstance(unique_themes.get(code), dict) else code
                print(f'      Dropped {code} ({name}): N={cnt} < {MIN_UNIQUE_PRUNE_N}')
        else:
            print(f'      No unique themes dropped — all meet MIN_UNIQUE_PRUNE_N threshold')

        # Build pruned dict, renumber U1, U2, ...
        kept = {code: val for code, val in unique_themes.items()
                if code not in all_dropped}
        pruned_unique = {}
        for new_i, (old_code, val) in enumerate(kept.items(), 1):
            pruned_unique[f'U{new_i}'] = val

        print(f'      → {len(pruned_unique)} unique themes after pruning | {_timer.elapsed_str()}')

        with open(pruned_unique_file, 'w', encoding='utf-8') as f:
            json.dump(pruned_unique, f, ensure_ascii=False, indent=2)

        unique_themes = pruned_unique

    if not unique_themes:
        print(f'    All unique themes pruned — no unique themes remain for {demo_g}')
        return {}

    # ── Step 3.5: Build gap-description examples per unique theme (single-run) ─
    # Classify gap descriptions against unique_themes so the human can see
    # which descriptions contributed to each theme during the checkpoint.
    print(f'    [Step 3.5] Mapping gap descriptions to unique themes for checkpoint...')
    examples_by_code = defaultdict(list)
    gap_series_for_ex = pd.Series(gap_descriptions)
    for chunk in _make_chunks(gap_series_for_ex):
        extractive = "\n".join(f"{i + 1}: {r}" for i, r in enumerate(chunk))
        try:
            dres = call_gpt(_prompt_classify(extractive, unique_themes, question_text))
            for i in range(len(chunk)):
                codes = dres.get(str(i + 1), ['None'])
                for code in codes:
                    if code != 'None':
                        examples_by_code[code].append(list(chunk)[i])
        except Exception as e:
            print(f'      Warning: example mapping failed for a chunk: {e}')

    examples_records = [
        {'Label Code': code, 'Count': len(examples_by_code.get(code, [])), 'Example': ex}
        for code in unique_themes
        for ex in examples_by_code.get(code, [])[:MIN_EXAMPLES]
    ]
    examples_df = pd.DataFrame(examples_records) if examples_records else None

    # ── Step 3.5: Human checkpoint (reviews pruned unique themes) ─────────────
    unique_themes = _human_checkpoint(
        tag=cp3_tag,
        codebook=unique_themes,
        examples_df=examples_df,
        instructions=(
            f'Review unique themes identified for {demo_g}.\n'
            '  The CSV shows gap description examples that contributed to each theme,\n'
            '  so you can judge whether each U-code represents a genuine new signal.\n'
            '  You can: delete false positives, rename labels, rewrite definitions.\n'
            '  Edit the JSON file (U-coded keys) and save before pressing Enter.'
        ),
    )

    return unique_themes


def phase6_classify_unique(unique_codebook, question_text, question_num, tf_demo, demo_g):
    # Note: delete output files to force re-run after codebook edits
    if not unique_codebook:
        print(f'\n  [Phase 6] Skipping {demo_g}: no unique themes')
        return None
    out_file = out_path / 'labeled' / f'unique_{question_num}_{demo_g}_labeled.csv'
    if out_file.exists():
        print(f'\n  [Phase 6] SKIP {demo_g} — loading existing unique-labeled file')
        return pd.read_csv(out_file)
    print(f'\n  [Phase 6] Classifying unique themes → {demo_g} | {_timer.elapsed_str()} elapsed')
    answers = tf_demo.loc[tf_demo['question'] == question_num, 'answer'].reset_index(drop=True)

    # majority-vote classifier
    labeled = _classify_and_vote(answers, unique_codebook, question_text, tag=demo_g)
    _none_rate(labeled, f'unique/{demo_g}')
    tfa = pd.merge(
        tf_demo.loc[tf_demo['question'] == question_num],
        labeled, on='answer', how='inner'
    ).drop_duplicates()
    tfa.to_csv(out_file, index=False)
    _save_examples(tfa, unique_codebook, f'unique_{question_num}_{demo_g}')
    print(f'    → {len(tfa)} labeled responses saved | {_timer.elapsed_str()}')

    # stability report
    _stability_report(tfa, unique_codebook, question_num, demo_g, 'phase6')
    return tfa

# ─────────────────────────────────────────────────────────────────────────────
# Harmonisation checkpoint
# ─────────────────────────────────────────────────────────────────────────────

def _harmonize_unique_checkpoint(unique_codebooks, question_num):
    """Review all 3 unique codebooks together for cross-demographic naming consistency.

    Tag: {question_num}_cp4_harmonize
    Skips if REVIEWED file already exists.
    Saves a combined JSON of all 3 codebooks for convenient viewing, opens all
    individual CP3 REVIEWED files + the combined file, then waits for the user
    to edit the individual files. After confirmation, reloads all 3 individual
    REVIEWED files and saves the harmonise REVIEWED JSON.

    Returns updated dict {demo_g: codebook}.
    """
    tag           = f'{question_num}_cp4_harmonize'
    reviewed_path = out_path / 'codebooks' / f'{tag}_REVIEWED.json'

    if reviewed_path.exists():
        print(f'\n  [Harmonize CP4] SKIP — REVIEWED file exists, loading it.')
        with open(reviewed_path, encoding='utf-8') as f:
            return json.load(f)

    # Save combined JSON for viewing
    combined_path = out_path / 'codebooks' / f'{tag}_ALL_DEMOS.json'
    combined = {demo_g: cb for demo_g, cb in unique_codebooks.items()}
    with open(combined_path, 'w', encoding='utf-8') as f:
        json.dump(combined, f, ensure_ascii=False, indent=2)

    # Paths to each demo's CP3 REVIEWED file
    demo_reviewed_paths = {
        demo_g: out_path / 'codebooks' / f'{question_num}_{demo_g}_cp3_unique_REVIEWED.json'
        for demo_g in ['old', 'young_female', 'young_male']
    }

    # Open all individual REVIEWED files + combined file
    files_to_open = list(demo_reviewed_paths.values()) + [combined_path]
    for fpath in files_to_open:
        if fpath.exists():
            try:
                os.startfile(str(fpath))
            except Exception:
                pass

    print(f'\n{"=" * 70}')
    print(f'  HARMONIZATION CHECKPOINT: {tag}')
    print(f'  Review all 3 unique codebooks together for cross-demographic')
    print(f'  naming consistency. Rename U-codes so themes that appear across')
    print(f'  multiple demographics use consistent label names and definitions.')
    print(f'  Edit the individual CP3 REVIEWED JSON files directly (not the')
    print(f'  combined file). Save all edits before pressing Enter.')
    print(f'  Combined view  : {combined_path}')
    for demo_g, p in demo_reviewed_paths.items():
        print(f'  {demo_g:15s}: {p}')
    print(f'{"=" * 70}')

    input('  Press Enter when done harmonising to continue...')

    # Reload all 3 individual REVIEWED files
    updated_codebooks = {}
    for demo_g, p in demo_reviewed_paths.items():
        if p.exists():
            with open(p, encoding='utf-8') as f:
                updated_codebooks[demo_g] = json.load(f)
        else:
            updated_codebooks[demo_g] = unique_codebooks.get(demo_g, {})

    # Save the harmonise REVIEWED JSON
    with open(reviewed_path, 'w', encoding='utf-8') as f:
        json.dump(updated_codebooks, f, ensure_ascii=False, indent=2)

    print(f'  Harmonized codebooks saved to {reviewed_path}')
    return updated_codebooks

# ─────────────────────────────────────────────────────────────────────────────
# Phase 3.5: Human validation sample + sklearn metrics
# ─────────────────────────────────────────────────────────────────────────────

def phase3_5_human_validation(question_num, question_text, pruned_codebook, shared_labeled_all):
    """Build a stratified sample for human labeling, then compute inter-rater metrics.

    Controlled by RUN_HUMAN_VALIDATION and VALIDATION_SAMPLE_N at the top of the file.
    LLM labels are hidden from the human-facing CSV to avoid anchoring bias; they are
    stored separately and joined back automatically for metric computation.
    """
    if not RUN_HUMAN_VALIDATION:
        print(f'\n  [Phase 3.5] SKIP — RUN_HUMAN_VALIDATION=False')
        return

    metrics_file   = out_path / 'labeled' / f'human_validation_{question_num}_metrics.csv'
    to_label_file  = out_path / 'labeled' / f'human_validation_{question_num}_TO_LABEL.csv'
    llm_ref_file   = out_path / 'labeled' / f'human_validation_{question_num}_LLM_internal.csv'

    if metrics_file.exists():
        print(f'\n  [Phase 3.5] SKIP — metrics file already exists: {metrics_file}')
        return

    if shared_labeled_all is None:
        print(f'\n  [Phase 3.5] SKIP — no data for "all" demographic')
        return

    print(f'\n  [Phase 3.5] Human validation sample ({VALIDATION_SAMPLE_N} responses) '
          f'for {question_num} | {_timer.elapsed_str()}')

    # ── Step A: Build stratified sample ──────────────────────────────────────
    df = shared_labeled_all.copy()
    df = df[~(df['label_codes'].isna() | (df['label_codes'] == 'None'))].copy()
    if df.empty:
        print(f'    No labeled (non-None) responses available — skipping.')
        return

    df['primary_label'] = df['label_codes'].str.split('||').str[0]
    label_counts = df['primary_label'].value_counts()
    total        = len(df)

    sampled_parts = []
    for label, count in label_counts.items():
        n_sample = max(1, round(count / total * VALIDATION_SAMPLE_N))
        label_rows = df[df['primary_label'] == label]
        sampled_parts.append(label_rows.sample(n=min(n_sample, len(label_rows)), random_state=42))

    sample_df = (pd.concat(sampled_parts, ignore_index=True)
                   .drop_duplicates(subset=['answer'])
                   .head(VALIDATION_SAMPLE_N)
                   .reset_index(drop=True))
    sample_df['response_id'] = sample_df.index + 1

    # ── Save internal LLM reference (hidden from human) ───────────────────────
    llm_cols = ['response_id', 'label_codes', 'agreement_score']
    llm_cols = [c for c in llm_cols if c in sample_df.columns]
    sample_df[llm_cols].to_csv(llm_ref_file, index=False)

    # ── Save human-facing CSV (no LLM labels, no agreement scores) ───────────
    sample_df['human_label_codes'] = ''
    human_cols = ['response_id'] + (
        ['uasid'] if 'uasid' in sample_df.columns else []
    ) + ['answer', 'human_label_codes']
    sample_df[human_cols].to_csv(to_label_file, index=False)

    # ── Open the codebook JSON and the TO_LABEL CSV ───────────────────────────
    # Prefer the checkpoint-2-reviewed codebook file if it exists
    cb_json = out_path / 'codebooks' / f'{question_num}_cp2_pruned_REVIEWED.json'
    if not cb_json.exists():
        cb_json = out_path / 'codebooks' / f'{question_num}_shared_pruned.json'
    for fpath in [to_label_file, cb_json]:
        try:
            os.startfile(str(fpath))
        except Exception:
            pass

    # Print codebook reference to the log
    print('\n  ── Codebook Reference (also opened as JSON) ────────────────────')
    for code, val in pruned_codebook.items():
        name = val.get('Label Name', '') if isinstance(val, dict) else str(val)
        expl = val.get('Explanation', '') if isinstance(val, dict) else ''
        print(f'    {code}: {name}')
        print(f'         {expl}')
    print('  ────────────────────────────────────────────────────────────────')

    print(f'\n  {"=" * 68}')
    print(f'  HUMAN VALIDATION — {question_num}  (N={len(sample_df)})')
    print(f'  Labeling file  : {to_label_file}')
    print(f'  Codebook ref   : {cb_json}')
    print(f'  Instructions:')
    print(f'    Fill in "human_label_codes" using D-codes (e.g. D1 or D1||D3).')
    print(f'    Leave blank if unsure — those rows are excluded from metrics.')
    print(f'    LLM labels are intentionally hidden to avoid anchoring bias.')
    print(f'    Save the CSV when done, then press Enter here.')
    print(f'  {"=" * 68}')
    input('  Press Enter when done labeling to continue...')

    # ── Step B: Join human labels with internal LLM labels ───────────────────
    print(f'\n  [Phase 3.5] Computing validation metrics...')
    human_back = pd.read_csv(to_label_file)
    human_back = human_back[
        human_back['human_label_codes'].notna() &
        (human_back['human_label_codes'].astype(str).str.strip() != '')
    ].copy()

    if human_back.empty:
        print('    No human labels found — skipping metrics.')
        return

    llm_ref = pd.read_csv(llm_ref_file)
    merged  = human_back.merge(llm_ref, on='response_id', how='inner')

    if merged.empty:
        print('    Could not match human labels to LLM labels — skipping metrics.')
        return

    all_codes_sorted = sorted(pruned_codebook.keys())

    def _to_binary(codes_str):
        codes = set(str(codes_str).split('||')) if isinstance(codes_str, str) else set()
        return [1 if c in codes else 0 for c in all_codes_sorted]

    y_llm   = np.array([_to_binary(r) for r in merged['label_codes']])
    y_human = np.array([_to_binary(r) for r in merged['human_label_codes']])

    precision_arr, recall_arr, f1_arr, support_arr = precision_recall_fscore_support(
        y_llm, y_human, average=None, zero_division=0
    )
    macro_f1    = precision_recall_fscore_support(y_llm, y_human, average='macro',    zero_division=0)[2]
    micro_f1    = precision_recall_fscore_support(y_llm, y_human, average='micro',    zero_division=0)[2]
    weighted_f1 = precision_recall_fscore_support(y_llm, y_human, average='weighted', zero_division=0)[2]

    metric_rows = []
    for idx, code in enumerate(all_codes_sorted):
        try:
            kappa = cohen_kappa_score(y_llm[:, idx], y_human[:, idx])
        except Exception:
            kappa = float('nan')
        f1_val = f1_arr[idx]
        metric_rows.append({
            'Label Code': code,
            'Label Name': pruned_codebook.get(code, {}).get('Label Name', code)
                          if isinstance(pruned_codebook.get(code), dict) else code,
            'Precision':  round(float(precision_arr[idx]), 4),
            'Recall':     round(float(recall_arr[idx]),    4),
            'F1':         round(float(f1_val),             4),
            'Support':    int(support_arr[idx]),
            'Kappa':      round(float(kappa), 4) if not math.isnan(kappa) else '',
            'Note':       'LOW AGREEMENT — consider revising definition' if f1_val < 0.7 else '',
        })

    metrics_df = pd.DataFrame(metric_rows)
    summary_rows = pd.DataFrame([
        {'Label Code': 'OVERALL', 'Label Name': 'Macro F1',    'F1': round(macro_f1,    4)},
        {'Label Code': 'OVERALL', 'Label Name': 'Micro F1',    'F1': round(micro_f1,    4)},
        {'Label Code': 'OVERALL', 'Label Name': 'Weighted F1', 'F1': round(weighted_f1, 4)},
    ])
    metrics_df = pd.concat([metrics_df, summary_rows], ignore_index=True)
    metrics_df.to_csv(metrics_file, index=False)

    print(f'\n  ── Human Validation Metrics ──────────────────────────────────────')
    print(metrics_df.to_string(index=False))
    print(f'  Macro F1={macro_f1:.3f} | Micro F1={micro_f1:.3f} | Weighted F1={weighted_f1:.3f}')
    print(f'  Saved → {metrics_file}')
    print(f'  ────────────────────────────────────────────────────────────────\n')

# ─────────────────────────────────────────────────────────────────────────────
# PHASE 7: Bar chart figures (Figs 1-7)
# ─────────────────────────────────────────────────────────────────────────────

COLOR_SHARED = 'steelblue'
COLOR_UNIQUE = 'darkorange'


def _remove_spines(ax):
    """Remove all axis border lines for a cleaner look."""
    for spine in ax.spines.values():
        spine.set_visible(False)


def _two_line_label(code, codebook, max_expl=55):
    """Return 'Label Name\\nShort definition' for a D/U-code."""
    v    = codebook.get(code, {})
    name = v.get('Label Name', code) if isinstance(v, dict) else str(v)
    expl = v.get('Explanation', '')  if isinstance(v, dict) else ''
    short = textwrap.shorten(expl, width=max_expl, placeholder='...')
    return f'{name}\n{short}' if short else name


def _draw_bar(ax, count_df, title, n, color, top_n=10):
    if count_df is None or count_df.empty:
        ax.text(0.5, 0.5, 'No data available', ha='center', va='center',
                transform=ax.transAxes, fontsize=10, style='italic', color='gray')
        ax.set_title(f'{title}\n(N={n})', fontsize=10, fontweight='bold')
        ax.axis('off')
        return
    top    = count_df.head(top_n).sort_values('Count', ascending=True)
    labels = top['Label Name'].fillna(top['Label Code'])
    pct    = top['Count'] / max(n, 1) * 100
    ax.barh(labels, pct, color=color)
    ax.set_xlabel('% of Responses', fontsize=9)
    ax.set_title(f'{title}\n(N={n})', fontsize=10, fontweight='bold')
    max_p = pct.max() if len(pct) else 1
    ax.set_xlim(0, max_p * 1.22)          # extra room so % labels don't clip
    for i, v in enumerate(pct):
        ax.text(v + max_p * 0.015, i, f'{v:.1f}%', va='center', fontsize=8)
    ax.tick_params(axis='y', labelsize=8)
    ax.tick_params(axis='x', length=0)
    _remove_spines(ax)


def phase7_figures(question_num, question_text, fig_data):
    """Generate Figs 1-7 individual bar charts + panel figure only."""
    print(f'\n  [Phase 7] Generating figures for {question_num} | {_timer.elapsed_str()} elapsed...')
    fig_ids = ['fig1', 'fig2', 'fig3', 'fig4', 'fig5', 'fig6', 'fig7']

    for fig_id, spec in zip(fig_ids, fig_data):
        fig, ax = plt.subplots(figsize=(8, 6))
        cd = _count_df(spec['tfa'], spec['codebook']) if spec['tfa'] is not None and spec['codebook'] else None
        _draw_bar(ax, cd, spec['title'], n=len(spec['tfa']) if spec['tfa'] is not None else 0, color=spec['color'])
        plt.tight_layout()
        fig.savefig(out_path / 'plots' / f'{fig_id}_{question_num}.png', dpi=300, bbox_inches='tight')
        plt.close(fig)
        print(f'    Saved {fig_id}_{question_num}.png')

    fig_panel = plt.figure(figsize=(18, 28))
    gs = fig_panel.add_gridspec(4, 2, hspace=0.55, wspace=0.45)
    panel_axes = [
        fig_panel.add_subplot(gs[0, :]),
        fig_panel.add_subplot(gs[1, 0]),
        fig_panel.add_subplot(gs[1, 1]),
        fig_panel.add_subplot(gs[2, 0]),
        fig_panel.add_subplot(gs[2, 1]),
        fig_panel.add_subplot(gs[3, 0]),
        fig_panel.add_subplot(gs[3, 1]),
    ]
    for ax, spec in zip(panel_axes, fig_data):
        cd = _count_df(spec['tfa'], spec['codebook']) if spec['tfa'] is not None and spec['codebook'] else None
        _draw_bar(ax, cd, spec['title'], n=len(spec['tfa']) if spec['tfa'] is not None else 0, color=spec['color'])
    fig_panel.suptitle(
        f'Thematic Analysis — {question_num}\n"{question_text}"',
        fontsize=13, fontweight='bold', y=1.01
    )
    fig_panel.savefig(out_path / 'plots' / f'fig_panel_{question_num}.png', dpi=300, bbox_inches='tight')
    plt.close(fig_panel)
    print(f'    Saved fig_panel_{question_num}.png | {_timer.elapsed_str()} elapsed')


# ─────────────────────────────────────────────────────────────────────────────
# phase_fig9: 4-panel horizontal bar chart
# ─────────────────────────────────────────────────────────────────────────────

def phase_fig9(question_num, question_text, pruned_codebook, shared_labeled,
               exclude_codes=None):
    """4-panel horizontal bar chart (All, Older 65+, Young Female, Young Male).

    Saves as fig9_bars_{question_num}.png.
    """
    print(f'\n  [Fig 9] Generating 4-panel shared-theme bars for {question_num}...')

    # exclude_codes is a dict from _ask_plot_exclusions; extract the 'shared' set
    shared_exclude = exclude_codes.get('shared', set()) if isinstance(exclude_codes, dict) else (exclude_codes or set())

    # Build filtered codebook
    filtered_cb = {k: v for k, v in pruned_codebook.items() if k not in shared_exclude}
    if not filtered_cb:
        print('    No themes to plot after exclusion — skipping Fig 9.')
        return

    # Panel specs: (demo_g key in shared_labeled, panel title base)
    panel_specs_base = [
        ('all',          '(A) All'),
        ('old',          '(B) Older Adults (Age 65+)'),
        ('young_female', '(C) Young Female (Age 18-35)'),
        ('young_male',   '(D) Young Male (Age 18-35)'),
    ]
    # Add N= sample size to each panel title
    panel_specs = []
    for demo_g, title_base in panel_specs_base:
        tfa = shared_labeled.get(demo_g)
        n   = len(tfa) if tfa is not None and not tfa.empty else 0
        panel_specs.append((demo_g, f'{title_base}  (N={n:,})'))


    # Compute pct for each demo/code
    def _compute_pcts(demo_g):
        tfa = shared_labeled.get(demo_g)
        if tfa is None or tfa.empty:
            return {}
        n = len(tfa)
        code_counts = Counter()
        for codes_str in tfa['label_codes']:
            if pd.isna(codes_str) or codes_str == 'None':
                continue
            for c in codes_str.split('||'):
                if c in filtered_cb:
                    code_counts[c] += 1
        return {c: code_counts.get(c, 0) / max(n, 1) * 100 for c in filtered_cb}

    pct_data = {demo_g: _compute_pcts(demo_g) for demo_g, _ in panel_specs}

    # Sort codes by 'all' group prevalence descending
    all_pcts = pct_data.get('all', {})
    sorted_codes = sorted(filtered_cb.keys(), key=lambda c: all_pcts.get(c, 0), reverse=True)
    n_themes = len(sorted_codes)

    # Assign colors by rank
    n_colors = len(FIG9_BASE_COLORS)
    code_colors = {}
    for rank_i, code in enumerate(sorted_codes):
        base_color = FIG9_BASE_COLORS[rank_i % n_colors]
        code_colors[code] = base_color

    # Theme names for y-axis (from filtered_cb)
    theme_names = [
        filtered_cb[c].get('Label Name', c) if isinstance(filtered_cb[c], dict) else str(filtered_cb[c])
        for c in sorted_codes
    ]

    # Global max for shared x scale
    all_pct_vals = [v for d in pct_data.values() for v in d.values()]
    global_max = max(all_pct_vals) if all_pct_vals else 10.0
    import math
    x_max = math.ceil(global_max)   # round up to nearest integer %

    bar_h       = 0.82
    fig_w       = 34
    fig_h       = max(7, n_themes * bar_h + 2.5)
    TITLE_FS    = 17   # panel title (larger)
    LABEL_FS    = 18   # y-axis theme name labels
    PCT_FS      = 12   # in/out-bar percentage annotations
    XLABEL_FS   = 12   # x-axis label

    # Do NOT use sharey=True — it causes set_yticklabels on sibling axes to
    # wipe the labels on axes[0] via the shared state. Sync axes manually.
    fig, axes = plt.subplots(1, 4, figsize=(fig_w, fig_h),
                             gridspec_kw={'wspace': 0.03})

    y_pos  = list(range(n_themes))
    y_lo   = -0.5
    y_hi   = n_themes - 0.5

    for panel_i, (demo_g, panel_title) in enumerate(panel_specs):
        ax = axes[panel_i]
        pcts = pct_data.get(demo_g, {})

        for yi, (code, name) in enumerate(zip(sorted_codes, theme_names)):
            pct_val = pcts.get(code, 0.0)
            color   = code_colors[code]
            ax.barh(yi, pct_val, height=bar_h, color=color, left=0)

            # Label inside or outside bar
            if pct_val > FIG9_INSIDE_THRESHOLD:
                ax.text(pct_val * 0.97, yi, f'{pct_val:.1f}%',
                        va='center', ha='right',
                        fontsize=PCT_FS, fontweight='bold', color='white')
            else:
                ax.text(pct_val + global_max * 0.01, yi, f'{pct_val:.1f}%',
                        va='center', ha='left',
                        fontsize=PCT_FS, color='black')

        ax.set_xlim(0, x_max)
        ax.set_ylim(y_hi, y_lo)   # inverted: rank 0 at top (same on all panels)
        ax.set_title(panel_title, fontsize=TITLE_FS, fontweight='bold', pad=10)
        ax.set_xlabel('Prevalence (%)', fontsize=XLABEL_FS)
        ax.tick_params(axis='x', labelsize=XLABEL_FS - 1, length=4, direction='out')
        ax.tick_params(axis='y', length=4, direction='out')

        # Borders: show all four spines
        for spine in ax.spines.values():
            spine.set_visible(True)
            spine.set_linewidth(0.8)
            spine.set_color('#888888')

        # Subtle horizontal grid behind bars
        ax.xaxis.grid(True, linestyle='--', alpha=0.35, linewidth=0.5, zorder=0)
        ax.set_axisbelow(True)

        # Y-axis tick labels: theme names on Panel A only, hidden on others
        ax.set_yticks(y_pos)
        if panel_i == 0:
            ax.set_yticklabels(theme_names, fontsize=LABEL_FS)
        else:
            ax.set_yticklabels([])

    fig.suptitle(
        f'{question_num}: {question_text}\n'
        f'Shared Theme Prevalence by Group  (y-axis ordered by general sample rank)',
        fontsize=15, fontweight='bold'
    )
    fig.subplots_adjust(top=0.88)

    out_fig = out_path / 'plots' / f'fig9_bars_{question_num}.png'
    fig.savefig(out_fig, dpi=300, bbox_inches='tight')
    plt.close(fig)
    print(f'    Saved fig9_bars_{question_num}.png | {_timer.elapsed_str()} elapsed')


# ─────────────────────────────────────────────────────────────────────────────
# phase_fig11: quote card tiles for unique themes
# ─────────────────────────────────────────────────────────────────────────────

def phase_fig11(question_num, question_text, unique_codebooks, unique_labeled,
                exclude_codes=None):
    """Quote card tiles for unique themes per demographic group.

    Saves as fig11_cards_{question_num}.png.
    """
    print(f'\n  [Fig 11] Generating unique-theme cards for {question_num}...')

    # Pre-compute per-demo card data
    demo_card_data = []
    for spec in FIG11_DEMO_SPECS:
        demo_g  = spec['demo']
        ucb     = unique_codebooks.get(demo_g, {})
        tfa     = unique_labeled.get(demo_g)

        # Resolve per-demo exclusion set
        if isinstance(exclude_codes, dict):
            demo_exclude = exclude_codes.get(demo_g, set())
        else:
            demo_exclude = exclude_codes or set()

        if not ucb or tfa is None or tfa.empty:
            demo_card_data.append({'spec': spec, 'cards': []})
            continue

        # Count per U-code from label_codes column
        u_code_counts = Counter()
        for codes_str in tfa['label_codes']:
            if pd.isna(codes_str) or codes_str == 'None':
                continue
            for c in codes_str.split('||'):
                if c in ucb and c not in demo_exclude:
                    u_code_counts[c] += 1

        # Filter N >= FIG11_MIN_N, sort descending
        cards = [
            (code, u_code_counts[code])
            for code in ucb
            if u_code_counts.get(code, 0) >= FIG11_MIN_N and code not in demo_exclude
        ]
        cards.sort(key=lambda x: -x[1])

        demo_card_data.append({'spec': spec, 'cards': cards, 'ucb': ucb})

    max_cards = max((len(d['cards']) for d in demo_card_data), default=1)
    if max_cards == 0:
        print('    No unique themes to display — skipping Fig 11.')
        return

    fig_w = 21
    # Fix physical card height independently of FIG11_SLOT_H.
    # Changing FIG11_CARD_H now controls header/body proportions,
    # while CARD_INCH_TARGET controls the actual printed card size.
    CARD_INCH_TARGET = 1.1   # physical inches per card — tune this to fit text
    fig_h = max_cards * CARD_INCH_TARGET + 1.8   # +1.8 for panel titles & margins
    fig, axes = plt.subplots(1, 3, figsize=(fig_w, fig_h))

    ylim_top = max_cards * FIG11_SLOT_H

    # Pre-compute Ellipse badge dimensions so ALL badges are the same size.
    # Badge diameter = 70% of header height → snug fit inside the header strip.
    x_inch_per_unit = fig_w / 3            # approx panel width in inches per x-unit
    y_inch_per_unit = fig_h / ylim_top     # panel height in inches per y-unit
    hdr_h_global    = FIG11_CARD_H * FIG11_HDR_FRAC   # header height in data units
    badge_r_y  = hdr_h_global * 0.65     # radius in y data units (fits header)
    badge_r_x  = badge_r_y * (y_inch_per_unit / x_inch_per_unit)  # corrected for aspect

    for panel_i, d in enumerate(demo_card_data):
        ax   = axes[panel_i]
        spec = d['spec']
        ax.set_xlim(0, 1)
        ax.set_ylim(0, ylim_top)
        ax.invert_yaxis()
        ax.axis('off')
        demo_g  = spec['demo']
        tfa_n   = unique_labeled.get(demo_g)
        n_total = len(tfa_n) if tfa_n is not None and not tfa_n.empty else 0
        ax.set_title(f'{spec["label"]}  (N={n_total:,})', fontsize=13, fontweight='bold',
                     color=spec['header_clr'], pad=10)

        cards = d.get('cards', [])
        ucb   = d.get('ucb', {})

        if not cards:
            ax.text(0.5, ylim_top / 2, 'No unique themes\nidentified',
                    ha='center', va='center', transform=ax.transAxes,
                    fontsize=11, color='gray', style='italic', linespacing=1.5)
            continue

        for ci, (code, n_count) in enumerate(cards):
            y_top = ci * FIG11_SLOT_H

            val  = ucb.get(code, {})
            name = val.get('Label Name', code) if isinstance(val, dict) else str(val)
            expl = val.get('Explanation', '')  if isinstance(val, dict) else ''

            card_x, card_w = 0.01, 0.98

            # Shadow
            ax.add_patch(FancyBboxPatch(
                (card_x + 0.007, y_top + 0.018), card_w, FIG11_CARD_H,
                boxstyle='round,pad=0.02',
                facecolor='#C0C0C0', edgecolor='none', alpha=0.35,
                transform=ax.transData, zorder=1
            ))

            # Body
            ax.add_patch(FancyBboxPatch(
                (card_x, y_top), card_w, FIG11_CARD_H,
                boxstyle='round,pad=0.02',
                facecolor=spec['card_clr'], edgecolor='#CCCCCC', linewidth=0.8,
                transform=ax.transData, zorder=2
            ))

            # Header strip
            hdr_h = FIG11_CARD_H * FIG11_HDR_FRAC
            ax.add_patch(FancyBboxPatch(
                (card_x, y_top), card_w, hdr_h,
                boxstyle='round,pad=0.02',
                facecolor=spec['header_clr'], edgecolor='none',
                transform=ax.transData, zorder=3
            ))

            # ── N badge: fixed-size Ellipse (appears circular on screen) ──
            badge_cx = card_x + card_w - badge_r_x - 0.02
            badge_cy = y_top + hdr_h / 2
            from matplotlib.patches import Ellipse as _Ellipse
            ax.add_patch(_Ellipse(
                (badge_cx, badge_cy),
                width=2 * badge_r_x, height=2 * badge_r_y,
                facecolor='white', edgecolor='none', alpha=0.92,
                transform=ax.transData, zorder=5, clip_on=False
            ))
            ax.text(badge_cx, badge_cy, f'N={n_count}',
                    ha='center', va='center',
                    fontsize=7, fontweight='bold', color=spec['header_clr'],
                    transform=ax.transData, zorder=6)

            # ── Theme name: centered vertically in header, wider wrap ─────
            name_wrap    = 38   # wider wrap → fewer mid-word breaks
            wrapped_name = textwrap.fill(name, width=name_wrap)
            ax.text(card_x + 0.04, y_top + hdr_h / 2,
                    wrapped_name,
                    ha='left', va='center',
                    fontsize=13, fontweight='bold', color='white',
                    transform=ax.transData, zorder=4, linespacing=1.2)

            # ── Definition: centered, fontsize 11, narrow margins ─────────
            first_sentence = (expl.split('.')[0] + '.')[:200] if expl else ''
            wrapped_def    = textwrap.fill(first_sentence, width=68)
            body_top = y_top + hdr_h
            body_h   = FIG11_CARD_H - hdr_h
            ax.text(card_x + card_w / 2, body_top + body_h * 0.10,
                    wrapped_def,
                    ha='center', va='top',
                    fontsize=11, color=spec['title_clr'],
                    transform=ax.transData, zorder=4, linespacing=1.4,
                    clip_on=False)

    fig.subplots_adjust(left=0.01, right=0.99, top=0.97, bottom=0.01, wspace=0.04)

    out_fig = out_path / 'plots' / f'fig11_cards_{question_num}.png'
    fig.savefig(out_fig, dpi=300, bbox_inches='tight')
    plt.close(fig)
    print(f'    Saved fig11_cards_{question_num}.png | {_timer.elapsed_str()} elapsed')


# ─────────────────────────────────────────────────────────────────────────────
# save_excel_table
# ─────────────────────────────────────────────────────────────────────────────

def save_excel_table(question_num, question_text, pruned_codebook, unique_codebooks,
                     unique_labeled, shared_labeled, exclude_codes=None):
    """Write codebook_table_{question_num}.xlsx to out_path."""
    print(f'\n  [Excel] Building codebook table for {question_num}...')

    # Resolve exclusion sets per category type
    if isinstance(exclude_codes, dict):
        _excl_shared = exclude_codes.get('shared', set())
        _excl_old    = exclude_codes.get('old', set())
        _excl_yf     = exclude_codes.get('young_female', set())
        _excl_ym     = exclude_codes.get('young_male', set())
    else:
        _excl_shared = _excl_old = _excl_yf = _excl_ym = exclude_codes or set()

    MIN_COUNT = 3

    out_xlsx = out_path / f'codebook_table_{question_num}.xlsx'
    wb = openpyxl.Workbook()

    # ── Styling helpers ────────────────────────────────────────────────────────
    HDR_FILL  = PatternFill('solid', fgColor='1F497D')
    HDR_FONT  = Font(color='FFFFFF', bold=True, size=11)
    ALT_FILL  = PatternFill('solid', fgColor='EEF3F9')
    WHITE_FILL = PatternFill('solid', fgColor='FFFFFF')
    TITLE_FONT = Font(color='1F497D', bold=True, size=12)
    WRAP_ALIGN  = Alignment(wrap_text=True, vertical='top')
    HDR_ALIGN   = Alignment(horizontal='center', vertical='center', wrap_text=True)
    COL_WIDTHS  = {'A': 12, 'B': 28, 'C': 55, 'D': 8, 'E': 70}

    def _set_col_widths(ws):
        for col_letter, width in COL_WIDTHS.items():
            ws.column_dimensions[col_letter].width = width

    def _write_header_row(ws, title_text):
        """Row 1: merged A1:E1 with title."""
        ws.merge_cells('A1:E1')
        cell = ws['A1']
        cell.value = title_text
        cell.font  = TITLE_FONT
        cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        ws.row_dimensions[1].height = 24

    def _write_col_headers(ws, row=2):
        headers = ['Label Code', 'Label Name', 'Definition', 'N', 'Examples']
        for col_i, hdr in enumerate(headers, 1):
            cell = ws.cell(row=row, column=col_i, value=hdr)
            cell.fill      = HDR_FILL
            cell.font      = HDR_FONT
            cell.alignment = HDR_ALIGN

    def _load_examples_csv(tag):
        p = out_path / 'examples' / f'{tag}_examples.csv'
        if p.exists():
            return pd.read_csv(p)
        return None

    def _format_examples(ex_df, code, n_ex=3, max_chars=220):
        if ex_df is None or ex_df.empty:
            return ''
        rows = ex_df.loc[ex_df['Label Code'] == code, 'Example'].dropna().tolist()[:n_ex]
        parts = []
        for ei, ex in enumerate(rows, 1):
            ex_str = str(ex)[:max_chars]
            parts.append(f'Example {ei}:\n{ex_str}')
        return '\n\n'.join(parts)

    def _count_codes_from_tfa(tfa, code):
        if tfa is None or tfa.empty:
            return 0
        count = 0
        for codes_str in tfa['label_codes']:
            if pd.isna(codes_str) or codes_str == 'None':
                continue
            if code in codes_str.split('||'):
                count += 1
        return count

    def _write_data_rows(ws, codebook, tfa, ex_df, start_row=3, excl_set=None):
        excl_set = excl_set or set()
        row_i = start_row
        alt   = False
        for code, val in codebook.items():
            if code in excl_set:
                continue
            if isinstance(val, dict):
                name = val.get('Label Name', code)
                defn = val.get('Explanation', '')
            else:
                name = str(val)
                defn = ''

            n_count = _count_codes_from_tfa(tfa, code)
            if n_count < MIN_COUNT:
                continue

            ex_text = _format_examples(ex_df, code)

            fill = ALT_FILL if alt else WHITE_FILL
            vals = [code, name, defn, n_count, ex_text]
            for col_i, v in enumerate(vals, 1):
                cell = ws.cell(row=row_i, column=col_i, value=v)
                cell.fill      = fill
                cell.alignment = WRAP_ALIGN
            alt = not alt
            row_i += 1
        return row_i

    # ── Sheet 1: Shared Themes (All) ──────────────────────────────────────────
    ws1 = wb.active
    ws1.title = 'Shared Themes (All)'
    sheet1_title = f'Shared Themes (All) | Q: {question_text}'
    _write_header_row(ws1, sheet1_title)
    _write_col_headers(ws1, row=2)
    ex_df_all = _load_examples_csv(f'shared_{question_num}_all')
    tfa_all   = shared_labeled.get('all')
    _write_data_rows(ws1, pruned_codebook, tfa_all, ex_df_all, start_row=3, excl_set=_excl_shared)
    _set_col_widths(ws1)

    # ── Sheet 2: Unique — Older Adults (65+) ─────────────────────────────────
    ws2 = wb.create_sheet('Unique - Older Adults (65+)')
    _write_header_row(ws2, f'Unique - Older Adults (65+) | Q: {question_text}')
    _write_col_headers(ws2, row=2)
    ucb_old   = unique_codebooks.get('old', {})
    tfa_old   = unique_labeled.get('old')
    ex_df_old = _load_examples_csv(f'unique_{question_num}_old')
    _write_data_rows(ws2, ucb_old, tfa_old, ex_df_old, start_row=3, excl_set=_excl_old)
    _set_col_widths(ws2)

    # ── Sheet 3: Unique — Young Female (18-35) ────────────────────────────────
    ws3 = wb.create_sheet('Unique - Young Female (18-35)')
    _write_header_row(ws3, f'Unique - Young Female (18-35) | Q: {question_text}')
    _write_col_headers(ws3, row=2)
    ucb_yf   = unique_codebooks.get('young_female', {})
    tfa_yf   = unique_labeled.get('young_female')
    ex_df_yf = _load_examples_csv(f'unique_{question_num}_young_female')
    _write_data_rows(ws3, ucb_yf, tfa_yf, ex_df_yf, start_row=3, excl_set=_excl_yf)
    _set_col_widths(ws3)

    # ── Sheet 4: Unique — Young Male (18-35) ──────────────────────────────────
    ws4 = wb.create_sheet('Unique - Young Male (18-35)')
    _write_header_row(ws4, f'Unique - Young Male (18-35) | Q: {question_text}')
    _write_col_headers(ws4, row=2)
    ucb_ym   = unique_codebooks.get('young_male', {})
    tfa_ym   = unique_labeled.get('young_male')
    ex_df_ym = _load_examples_csv(f'unique_{question_num}_young_male')
    _write_data_rows(ws4, ucb_ym, tfa_ym, ex_df_ym, start_row=3, excl_set=_excl_ym)
    _set_col_widths(ws4)

    wb.save(out_xlsx)
    print(f'    Saved codebook_table_{question_num}.xlsx | {_timer.elapsed_str()} elapsed')


# ─────────────────────────────────────────────────────────────────────────────
# Fig 11 definition edit checkpoint
# ─────────────────────────────────────────────────────────────────────────────

def _fig11_definition_checkpoint(unique_codebooks, question_num):
    """Open a combined JSON of all 3 unique codebooks so the researcher can
    polish the Explanation text that will appear in Figure 11 cards.

    Saves:  {q}_fig11_defs_FOR_EDIT.json   — editable combined file
            {q}_fig11_defs_REVIEWED.json   — locked after confirmation

    Skips automatically if the REVIEWED file already exists.
    Returns a dict {demo_g: codebook} using the (possibly edited) definitions.
    """
    reviewed_path = out_path / 'codebooks' / f'{question_num}_fig11_defs_REVIEWED.json'
    edit_path     = out_path / 'codebooks' / f'{question_num}_fig11_defs_FOR_EDIT.json'

    if reviewed_path.exists():
        print(f'\n  [Fig11 Def CP] SKIP — REVIEWED file exists, loading it.')
        with open(reviewed_path, encoding='utf-8') as f:
            return json.load(f)

    # Write combined editable file
    combined = {demo_g: cb for demo_g, cb in unique_codebooks.items() if cb}
    with open(edit_path, 'w', encoding='utf-8') as f:
        json.dump(combined, f, ensure_ascii=False, indent=2)

    # Open for editing
    try:
        os.startfile(str(edit_path))
    except Exception:
        pass

    print(f'\n{"=" * 70}')
    print(f'  FIG 11 DEFINITION EDIT CHECKPOINT')
    print(f'  Edit the Explanation fields in the JSON below for each unique theme.')
    print(f'  These definitions will appear on the Figure 11 cards.')
    print(f'  Only the Explanation field is used in Fig 11 — you can leave')
    print(f'  Label Name and other fields unchanged.')
    print(f'  File: {edit_path}')
    print(f'  Save the file, then press Enter to continue.')
    print(f'{"=" * 70}')

    while True:
        input('  Press Enter when done editing...')
        try:
            with open(edit_path, encoding='utf-8') as f:
                updated = json.load(f)
            with open(reviewed_path, 'w', encoding='utf-8') as f:
                json.dump(updated, f, ensure_ascii=False, indent=2)
            print(f'  Fig 11 definitions saved to {reviewed_path}')
            return updated
        except json.JSONDecodeError as e:
            print(f'  JSON error — fix and press Enter again: {e}')


# ─────────────────────────────────────────────────────────────────────────────
# Pre-plot exclusion filter
# ─────────────────────────────────────────────────────────────────────────────

def _filter_codebook(codebook, exclude_set):
    """Remove codes in exclude_set (a plain set of code strings) from codebook."""
    if not exclude_set or not codebook:
        return codebook
    return {k: v for k, v in codebook.items() if k not in exclude_set}


def _ask_plot_exclusions(pruned_codebook, unique_codebooks):
    """Interactive pre-plot exclusion filter.

    Returns a dict:
        {
            'shared':       set of shared codes to exclude  (e.g. {'D3'}),
            'old':          set of older-adult unique codes  (e.g. {'U4'}),
            'young_female': set,
            'young_male':   set,
        }

    Shared codes: enter just the code, e.g.  D3
    Unique codes: prefix with demo name,  e.g.  old:U4  or  young_female:U2
    Multiple entries are comma-separated:  D3, old:U4, young_male:U1
    """
    DEMO_LABELS = {
        'old': 'Older Adults',
        'young_female': 'Young Female',
        'young_male': 'Young Male',
    }
    print('\n' + '=' * 65)
    print('PRE-PLOT EXCLUSION FILTER')
    print('The following categories will be plotted:')
    print('\nShared themes  (exclude with just the code, e.g. D3):')
    for code, val in pruned_codebook.items():
        name = val.get('Label Name', code) if isinstance(val, dict) else str(val)
        print(f'  {code}: {name}')
    for demo_g in ['old', 'young_female', 'young_male']:
        ucb = unique_codebooks.get(demo_g, {})
        if ucb:
            print(f'\nUnique themes ({DEMO_LABELS[demo_g]})'
                  f'  (exclude with  {demo_g}:<code>,  e.g. {demo_g}:{next(iter(ucb))}):')
            for code, val in ucb.items():
                name = val.get('Label Name', code) if isinstance(val, dict) else str(val)
                print(f'  {code}: {name}')
    print('\n' + '=' * 65)
    print('Enter codes to EXCLUDE (comma-separated).')
    print('  Shared:  D3')
    print('  Unique:  old:U4   young_female:U2   young_male:U1')
    print('Press Enter with no input to include all categories.')
    user_input = input('Exclude codes: ').strip()

    result = {'shared': set(), 'old': set(), 'young_female': set(), 'young_male': set()}
    if not user_input:
        print('  No exclusions — plotting all categories.')
        return result

    for token in user_input.split(','):
        token = token.strip()
        if not token:
            continue
        if ':' in token:
            demo_part, code_part = token.split(':', 1)
            demo_part = demo_part.strip()
            code_part = code_part.strip()
            if demo_part in result:
                result[demo_part].add(code_part)
            else:
                print(f'  [WARN] Unknown demo "{demo_part}" in "{token}" — skipped.'
                      f' Valid: old, young_female, young_male')
        else:
            result['shared'].add(token)

    # Print summary
    for key, codes in result.items():
        if codes:
            print(f'  Excluding from {key}: {sorted(codes)}')
    return result


# ─────────────────────────────────────────────────────────────────────────────
# SUMMARY CSVs and results summary
# ─────────────────────────────────────────────────────────────────────────────

def save_summary_csvs(question_num, pruned_codebook, shared_labeled, unique_labeled, unique_codebooks):
    print(f'\n  Saving summary CSVs for {question_num}...')
    rows = []
    for demo_g, tfa in shared_labeled.items():
        if tfa is None:
            continue
        cd    = _count_df(tfa, pruned_codebook)
        total = len(tfa)
        for _, r in cd.iterrows():
            rows.append({
                'Question': question_num, 'Demo': demo_g,
                'Label Code': r['Label Code'], 'Label Name': r.get('Label Name', ''),
                'Count': int(r['Count']), 'Pct': round(r['Count'] / total * 100, 1), 'N': total,
            })
    if rows:
        pd.DataFrame(rows).to_csv(out_path / f'cross_group_freq_{question_num}.csv', index=False)
        print(f'    Saved cross_group_freq_{question_num}.csv')
    u_rows = []
    for demo_g in ['old', 'young_female', 'young_male']:
        tfa = unique_labeled.get(demo_g)
        ucb = unique_codebooks.get(demo_g)
        if tfa is None or not ucb:
            continue
        cd    = _count_df(tfa, ucb)
        total = len(tfa)
        for _, r in cd.iterrows():
            u_rows.append({
                'Question': question_num, 'Demo': demo_g,
                'Label Code': r['Label Code'], 'Label Name': r.get('Label Name', ''),
                'Count': int(r['Count']), 'Pct': round(r['Count'] / total * 100, 1), 'N': total,
            })
    if u_rows:
        pd.DataFrame(u_rows).to_csv(out_path / f'unique_summary_{question_num}.csv', index=False)
        print(f'    Saved unique_summary_{question_num}.csv')

def generate_results_summary(question_num, question_text, pruned_codebook,
                              shared_labeled, unique_labeled, unique_codebooks):
    """Write a plain-text results summary for one question to results_summary_{q}.txt."""
    lines = []

    lines.append(f'RESULTS SUMMARY — Question {question_num}')
    lines.append('=' * 70)
    lines.append(f'Question wording: {question_text}')
    lines.append('')

    # ── 1. Shared theme prevalence (full-sample "all") ────────────────────────
    freq_path = out_path / f'cross_group_freq_{question_num}.csv'
    if freq_path.exists():
        freq_df = pd.read_csv(freq_path)
        all_freq = freq_df[freq_df['Demo'] == 'all'].copy()
        all_freq = all_freq.sort_values('Pct', ascending=False)
        n_themes = len(all_freq)
        lines.append(f'SHARED THEMES (full sample)')
        lines.append(f'We identified {n_themes} shared theme(s) across respondents.')
        lines.append('Themes ranked from most to least prevalent:')
        for _, row in all_freq.iterrows():
            lines.append(f'  {row["Label Code"]} — {row["Label Name"]}: {row["Pct"]:.1f}% (n={int(row["Count"])})')
        lines.append('')
    else:
        lines.append('  [cross_group_freq CSV not found — run save_summary_csvs first]')
        lines.append('')

    # ── 2. Stability / agreement report (phase 3, "all") ─────────────────────
    stab_path = out_path / 'labeled' / f'stability_report_{question_num}_all_phase3.csv'
    if stab_path.exists():
        stab_df = pd.read_csv(stab_path)
        mean_agr = stab_df['Mean Agreement'].dropna()
        if len(mean_agr) > 0:
            min_val  = mean_agr.min()
            max_val  = mean_agr.max()
            min_row  = stab_df.loc[mean_agr.idxmin()]
            max_row  = stab_df.loc[mean_agr.idxmax()]
            pct_over = (mean_agr >= STABILITY_STABLE).mean() * 100
            lines.append('CLASSIFICATION STABILITY (shared codebook, full sample)')
            lines.append(
                f'Mean Agreement (the average proportion of the {N_CLASSIFICATION_RUNS} classification runs '
                f'that fully agree with the majority-vote label assignment for each response) '
                f'ranged from {min_val:.2f} ({min_row["Label Code"]} — {min_row["Label Name"]}) '
                f'to {max_val:.2f} ({max_row["Label Code"]} — {max_row["Label Name"]}), '
                f'with {pct_over:.0f}% of themes achieving Mean Agreement ≥ {STABILITY_STABLE:.0%}.'
            )
            lines.append('')
            lines.append('Per-label stability:')
            for _, row in stab_df.iterrows():
                flag = row.get('Stability Flag', '')
                lines.append(
                    f'  {row["Label Code"]} — {row["Label Name"]}: '
                    f'Mean Agreement = {row["Mean Agreement"]:.2f}, '
                    f'% Unstable = {row["% Unstable"]:.1f}%, '
                    f'Label Entropy = {row["Label Entropy"]:.2f} '
                    f'[{flag}]'
                )
            lines.append('')
    else:
        lines.append('  [stability_report (phase3) CSV not found]')
        lines.append('')

    # ── 3. Human–AI validation ────────────────────────────────────────────────
    val_path = out_path / 'labeled' / f'human_validation_{question_num}_metrics.csv'
    if val_path.exists():
        val_df = pd.read_csv(val_path)
        overall = val_df[val_df['Label Code'].str.upper().str.startswith('OVERALL')]
        if not overall.empty:
            ov = overall.iloc[0]
            lines.append('HUMAN–AI VALIDATION')
            lines.append(
                f'Comparing human and LLM labels on a stratified sample of '
                f'{int(ov.get("Support", VALIDATION_SAMPLE_N))} responses: '
                f'Precision = {float(ov["Precision"]):.3f}, '
                f'Recall = {float(ov["Recall"]):.3f}, '
                f'F1 = {float(ov["F1"]):.3f}, '
                f'Cohen\'s Kappa = {float(ov["Kappa"]):.3f}.'
            )
            lines.append('')
            lines.append('Per-label metrics:')
            per_label = val_df[~val_df['Label Code'].str.upper().str.startswith('OVERALL')]
            for _, row in per_label.iterrows():
                lines.append(
                    f'  {row["Label Code"]} — {row.get("Label Name", "")}: '
                    f'Precision = {float(row["Precision"]):.3f}, '
                    f'Recall = {float(row["Recall"]):.3f}, '
                    f'F1 = {float(row["F1"]):.3f}, '
                    f'Support = {int(row["Support"])}'
                )
            lines.append('')
        else:
            lines.append('  [No OVERALL row found in human validation metrics]')
            lines.append('')
    else:
        lines.append('  [human_validation metrics CSV not found — human validation may have been skipped]')
        lines.append('')

    # ── 4. Unique themes per demographic ─────────────────────────────────────
    lines.append('UNIQUE THEMES BY DEMOGRAPHIC')
    any_unique = False
    for demo_g in ['old', 'young_female', 'young_male']:
        ustab_path = out_path / 'labeled' / f'stability_report_{question_num}_{demo_g}_phase6.csv'
        ucb        = unique_codebooks.get(demo_g, {})
        utfa       = unique_labeled.get(demo_g)
        if not ustab_path.exists() or not ucb or utfa is None:
            continue
        any_unique = True
        ustab_df   = pd.read_csv(ustab_path)
        n_unique   = len(ucb)
        mean_mv    = ustab_df['Mean Agreement'].mean() * 100  # as percent
        lines.append(f'  {demo_g.upper().replace("_", " ")}:')
        lines.append(f'    {n_unique} unique theme(s) identified.')
        lines.append(f'    Mean majority-vote agreement across unique themes: {mean_mv:.1f}%.')
        lines.append('    Themes:')
        for code, info in ucb.items():
            label_name = info.get('Label Name', code) if isinstance(info, dict) else str(info)
            if utfa is not None and 'label_codes' in utfa.columns:
                n_resp = utfa['label_codes'].apply(
                    lambda x: code in x.split('||') if isinstance(x, str) else False
                ).sum()
            else:
                n_resp = '?'
            lines.append(f'      {code} — {label_name} (n assigned = {n_resp})')
        lines.append('')
    if not any_unique:
        lines.append('  No unique-theme stability reports found.')
        lines.append('')

    # ── Write file ────────────────────────────────────────────────────────────
    out_txt = out_path / f'results_summary_{question_num}.txt'
    out_txt.write_text('\n'.join(lines), encoding='utf-8')
    print(f'    Saved results_summary_{question_num}.txt')


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────

try:
    question_num  = TARGET_QUESTIONS[0]
    question_text = question_dict[question_num]
    _timer.reset()

    print(f'\n{"=" * 65}')
    print(f'QUESTION : {question_num}')
    print(f'Text     : {question_text}')
    print(f'Started  : {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}')
    print(f'{"=" * 65}')

    answers_all = demo_map['all'].loc[
        demo_map['all']['question'] == question_num, 'answer'
    ].reset_index(drop=True)

    if len(answers_all) < MIN_RESPONSES:
        print(f'Skipping {question_num}: only {len(answers_all)} total responses')
    else:
        # ── Phase 1 ────────────────────────────────────────────────────────────
        shared_codebook = phase1_shared_codebook(answers_all, question_text, question_num)

        # ── Merge advisor (runs before Checkpoint 1) ───────────────────────────
        suggestions_file = _merge_advisor(shared_codebook, question_num, question_text)

        # ── Checkpoint 1: after Phase 1 ────────────────────────────────────────
        shared_codebook = _human_checkpoint(
            tag=f'{question_num}_cp1_shared',
            codebook=shared_codebook,
            examples_df=None,
            extra_files=[suggestions_file],
            instructions=(
                'Review the shared codebook alongside the merge suggestions file.\n'
                '  Suggestions file : shows which labels the LLM thinks can be merged.\n'
                '  Your task        : edit the JSON (rename, merge by deleting one entry,\n'
                '                     split by adding a new entry). Save before pressing Enter.'
            ),
        )
        # Apply sentence case after CP1
        shared_codebook = _apply_sentence_case(shared_codebook)

        # ── Phase 2 ────────────────────────────────────────────────────────────
        pruned_codebook, prune_examples_df = phase2_prune(
            shared_codebook, answers_all, question_text, question_num
        )

        # ── Checkpoint 2: after Phase 2 ───────────────────────────────────────
        pruned_codebook = _human_checkpoint(
            tag=f'{question_num}_cp2_pruned',
            codebook=pruned_codebook,
            examples_df=prune_examples_df,
            n_responses=len(answers_all),
            instructions=(
                'Review the pruned codebook. Infrequent labels have been dropped. '
                'You may rename vague labels, tighten definitions, or re-add dropped themes. '
                'Edit the JSON file and save before pressing Enter.'
            ),
        )
        # Apply sentence case after CP2
        pruned_codebook = _apply_sentence_case(pruned_codebook)

        # ── Phase 3: apply shared codebook across all demographics ─────────────
        shared_labeled = {}
        for demo_g, tf_demo in demo_map.items():
            shared_labeled[demo_g] = phase3_apply_shared(
                pruned_codebook, question_text, question_num, tf_demo, demo_g
            )

        # ── Phase 3.5: human validation (after all Phase 3 demographics) ───────
        phase3_5_human_validation(
            question_num, question_text, pruned_codebook,
            shared_labeled_all=shared_labeled.get('all')
        )

        # ── Phases 4-5: identify all unique codebooks ──────────────────────────
        # Pass 1: build unique codebooks for all 3 demographics
        unique_codebooks = {}
        for demo_g in ['old', 'young_female', 'young_male']:
            unique_codebooks[demo_g] = phase4_5_unique_themes(
                pruned_codebook, question_text, question_num, demo_map[demo_g], demo_g
            )

        # ── Harmonisation checkpoint: view all 3 together, align naming ─────────
        unique_codebooks = _harmonize_unique_checkpoint(unique_codebooks, question_num)
        unique_codebooks = {d: _apply_sentence_case(cb) for d, cb in unique_codebooks.items()}

        # ── Phase 6: classify all demographics (Pass 2) ────────────────────────
        unique_labeled = {}
        for demo_g in ['old', 'young_female', 'young_male']:
            unique_labeled[demo_g] = phase6_classify_unique(
                unique_codebooks[demo_g], question_text, question_num, demo_map[demo_g], demo_g
            )

        # ── Fig 11 definition edit checkpoint ─────────────────────────────────
        fig11_codebooks = _fig11_definition_checkpoint(unique_codebooks, question_num)

        # ── Pre-plot exclusion filter ─────────────────────────────────────────
        exclude_codes = _ask_plot_exclusions(pruned_codebook, unique_codebooks)

        # ── Phase 7: figures (Figs 1-7 only) ──────────────────────────────────
        filtered_pruned = _filter_codebook(pruned_codebook, exclude_codes.get('shared', set()))
        filtered_uniq   = {d: _filter_codebook(cb, exclude_codes.get(d, set()))
                           for d, cb in unique_codebooks.items()}

        fig_data = [
            {'title': 'All Respondents — Shared Themes',
             'tfa': shared_labeled.get('all'),          'codebook': filtered_pruned,                     'color': COLOR_SHARED},
            {'title': 'Older (65+) — Shared Themes',
             'tfa': shared_labeled.get('old'),          'codebook': filtered_pruned,                     'color': COLOR_SHARED},
            {'title': 'Older (65+) — Unique Themes',
             'tfa': unique_labeled.get('old'),          'codebook': filtered_uniq.get('old'),             'color': COLOR_UNIQUE},
            {'title': 'Young Female — Shared Themes',
             'tfa': shared_labeled.get('young_female'), 'codebook': filtered_pruned,                     'color': COLOR_SHARED},
            {'title': 'Young Female — Unique Themes',
             'tfa': unique_labeled.get('young_female'), 'codebook': filtered_uniq.get('young_female'),   'color': COLOR_UNIQUE},
            {'title': 'Young Male — Shared Themes',
             'tfa': shared_labeled.get('young_male'),   'codebook': filtered_pruned,                     'color': COLOR_SHARED},
            {'title': 'Young Male — Unique Themes',
             'tfa': unique_labeled.get('young_male'),   'codebook': filtered_uniq.get('young_male'),     'color': COLOR_UNIQUE},
        ]
        phase7_figures(question_num, question_text, fig_data)

        # ── Fig 9: 4-panel shared-theme bar chart ──────────────────────────────
        phase_fig9(question_num, question_text, pruned_codebook, shared_labeled,
                   exclude_codes=exclude_codes)

        # ── Fig 11: unique-theme quote cards (uses edited definitions) ────────
        phase_fig11(question_num, question_text, fig11_codebooks, unique_labeled,
                    exclude_codes=exclude_codes)

        # ── Excel table ────────────────────────────────────────────────────────
        save_excel_table(question_num, question_text, pruned_codebook, unique_codebooks,
                         unique_labeled, shared_labeled, exclude_codes=exclude_codes)

        save_summary_csvs(question_num, pruned_codebook, shared_labeled, unique_labeled, unique_codebooks)
        generate_results_summary(question_num, question_text, pruned_codebook,
                                  shared_labeled, unique_labeled, unique_codebooks)

        print(f'\n{"─" * 65}')
        print(f'DONE {question_num} | total API calls: {_api_stats["calls"]} '
              f'| errors: {_api_stats["errors"]} | {_timer.elapsed_str()} elapsed')
        print(f'{"─" * 65}')

finally:
    sys.stdout = _original_stdout
    _log_file.close()
