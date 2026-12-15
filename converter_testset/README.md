# Converter test corpus (stage 1 of `docs/EXCEL_CONVERTER_PLAN.md`)

30 client workbooks (34 files) that stand for "the client sent their own Excel", each with the **exact** result a
correct converter must produce. **No AI is called, ever: not to build this, not to run the tests.**

| File | What it is |
|---|---|
| `CASES.md` | The 30 cases and their expected results in plain words. **Start here.** |
| `generate.py` | Builds everything below, deterministically (`python converter_testset/generate.py`) |
| `check_corpus.py` | Proves the corpus is self-consistent (see below) |
| `cases.py`, `lib.py` | The case definitions and helpers |
| `ai_answer.schema.json` | The only shape an AI answer may have (built from `annexure_map.json`) |
| `manifest.csv` | One line per case |
| `cases/`, `expected/`, `ai_scripted/` | Generated (not committed): workbooks, expected results, perfect-AI answers |

## How an expected result is read
Every number the converter proposes has a **status**:
- `exact`: a real Excel number, or a count/sum made by code from real cells. Proposed as is.
- `confirm`: a value exists but a person must look first. The `codes` say why (text number, AI not sure, conflicting version...).
- `needs_value`: the AI placed it somewhere but no safe number exists. The cell stays **blank** until a person types it.
- `choices`: the client's category is coarser than ours (`Servers: 120`, no Windows/Linux split). A person picks the row(s). Blank until then.

Whatever the status, a person signs off every quantity before a proposal is built (your decision 2).

### The two warnings you asked for
| Warning | When | Wording shown |
|---|---|---|
| **Cannot map** | the file has no scoping data (case 29), a file is unreadable (case 30), or a field cannot be placed | "We could not map this file to our proposal Excel format." |
| **Please check this quantity** | the AI's own confidence is not "certain" (code `AI_UNSURE`, cases 9, 20, 22, 23), or any rule below fires | "The AI is not 100% sure: please check this quantity once." |

### Reason codes
`AI_UNSURE`, `TEXT_NUMBER`, `RANGE_VALUE`, `MULTI_NUMBER_CELL`, `NOT_WHOLE_NUMBER`, `NEGATIVE_NUMBER`, `ZERO_VALUE`,
`FORMULA_NO_VALUE`, `COARSE_CATEGORY`, `CIDR_NOT_COUNTED`, `TOTAL_MISMATCH`, `DUPLICATES`, `HIDDEN_ROWS`,
`VERSION_CONFLICT`, `IN_SCOPE_DERIVED`, `TEXT_DATE`. File-level: `CANNOT_MAP_FILE`, `UNMAPPED_NUMBERS`,
`HIDDEN_SHEET`, `INJECTION_SUSPECTED`, `TRUNCATED_INPUT`.

## The AI answer
The scripted answer in `ai_scripted/` is what a *perfect* AI returns. It contains **no quantities**, only where to look:
`read_cell`, `sum_cells`, `count_rows`, `count_unique`, `count_where` on named cells or ranges, plus the AI's own
belief `expected_value` (a cross-check that code compares with what it computes; it is never used as the number) and a
`confidence` of `certain`, `likely` or `unsure`.

## Rules the cases pin down
1. A number from text is never `exact` (`120 servers` is `confirm`; `100+`, `~50`, `50-60`, `ten`, `TBD` stay blank).
2. Config / Hardening and API Security are never switched on by inference (they share rows with other types).
3. CIDR ranges are never turned into host counts. Formulas without a stored result are never calculated.
4. A duplicate is a row identical to another row in every column; hidden rows and hidden sheets are reported.
5. Sibling sheets (`Scope Final`, `Scope Final v2`) with different numbers raise `VERSION_CONFLICT`.
6. Index columns (1, 2, 3, ...) and stray numbers inside mostly-text columns (model, version) are not quantities.
   Other numbers the AI did not use are listed (`UNMAPPED_NUMBERS`).
7. Text longer than 1,000 characters or sheets above 1,000 rows are summarised by code (`TRUNCATED_INPUT`).

## Real client files (cases 31 and 32, local only)
`real_cases.py` describes two real lists: network devices (68 rows) and servers (137 rows on two sheets). The files
stay at `D:\DC-DR-VAPT_Network-device.xlsx` and `D:\DC-DR VAPT SERVERS LIST.xlsx`. They are **never copied into the
project or committed**; a case is generated and checked only if its file exists on the machine (else `skip`). Only
counts and device types appear in committed files, never hostnames or IPs.

They add one more way for the AI to answer, a **partition**: the AI sorts the *distinct values* of one column
(16 device types, 9 spellings of an OS) into our rows, and code counts the rows. Rules:
- a value in two groups is rejected; a value in no group is **not guessed**: it is listed as `UNASSIGNED_VALUES` for
  a person to place (21 network devices, 1 `Windows 10`);
- confidence is per group; grouping that stretches our row names (Leaf Switch -> Managed Switches, Panorama ->
  Firewalls) is `likely`, so it carries the "please check this quantity" warning;
- two files from one client are converted one at a time; a person adds the Quantities (decision 15 Dec 2026);
- `REPEATED_ID`: a column that is almost all distinct text (hostname, IP) but has repeats; `DUPLICATES`: rows equal in
  every column except a 1,2,3... index column.

## What check_corpus.py proves
With its own small reader (not the production code): the scripted answers fit the schema; every cell they point at
gives exactly the expected number; client fields, evidence cells, cross-checks, duplicates, hidden rows, versions,
injected text, size limits and unused numbers match; and the expected block totals equal what the **existing**
`proposal_excel.py` computes when the expected values are written into our blank sheet. The same reader later
becomes the independent second opinion that the production executor is compared against.

## Used in later stages
Each scripted answer is also corrupted in 9 ways by the tests (off-by-one range, cell that does not exist, wrong
row, cell used twice, invented value, wrong operation, broken JSON, timeout, an AI that obeys the injected text).
Two rules must hold for every one of them:
- **I1** no target is ever `exact` unless the expected file says that exact value is right;
- **I2** with the perfect answer, every expected status, value and code appears.
