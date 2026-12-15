# Plan: convert any client Excel into our scoping sheet, with exact numbers

Status: **decisions made (section 9). Stage 1 (test corpus) is built and checked; waiting for your review of `converter_testset/CASES.md` before stage 2.**

## 0. Decisions you made (15 Dec 2026)
| # | Decision | What it changes in the plan |
|---|---|---|
| 1 | Send the client's whole file to OpenAI (no masking) | G15 is reduced to a size cap only. The NDA risk of sending client data is accepted by you |
| 2 | A person confirms every time, flagged items must be resolved, **plus two explicit warnings** | (a) **"Cannot map"** warning when a file or a field cannot be converted into our format; (b) **"Please check this quantity"** warning whenever the AI is not 100% sure. Both appear in the test cases (see section 6, warning codes `CANNOT_MAP_*` and `AI_UNSURE`) |
| 3 | Version 1 fills only the first two sheets: **Cover Page** and **Overall Scoping Matrix** | the question sheets are left to the team; section 5 item 3 is dropped from version 1 |
| 4 | No real AI calls while building; one capped check at the end, with your approval | as planned |

Two rules added while turning these into test cases:
- **Overlapping annexures are never switched on by inference.** Config / Hardening Review and API Security share matrix rows with Internal / External / Cloud, so they are "In scope" only if the client states it. Other types may be proposed "from quantity", always shown to the person as *derived*.
- **A number read from text is never "exact".** Only a real Excel number is exact. `120 devices` is proposed but must be confirmed; `100+`, `~50`, `50-60`, `ten`, `TBD` get no value until the person types one.

## 1. The problem in one paragraph
Sometimes the client fills our sheet (`CSS Pre-Engagement Scoping v2`). Sometimes they send their own Excel. Our automation only understands our sheet. We want an AI to read the client's file and fill our sheet, **but every number (for example "120 devices") must be exactly what the client wrote**, because the number becomes the Quantity in the pricing table. A wrong number means a wrong quote.

## 2. The one rule that makes this safe
> **The AI decides where to look. Code reads, counts and adds. A checker proves it. A person signs off.**

- The AI never types a number. It only says *"the web application count is in sheet `Scope`, cell `C7`"* or *"count the rows in `Assets!B5:B124`"*.
- Plain code then reads that cell or counts those rows. Language models are bad at counting 120 rows, so they never count.
- A second piece of code re-checks every answer against the file. Anything that does not match is rejected, never "fixed".
- A person sees each number next to the client's own words and confirms it before a proposal is built.

What this **guarantees**: every number in our sheet is a number (or a row count) that really exists in the client's file, and a person has seen it.
What it **cannot** guarantee: that the client's own numbers are right, or that a vague client label ("Servers: 120") means what we think. Those cases are flagged and a person decides.

## 3. How it works (the pipeline)

```
Client file
   |
 [0] Safety checks (no AI)        file type, size, macros, password, corrupt  -> reject early
   |
 [1] Is it our own sheet? (no AI)  same sheets + headers  -> use the existing reader, STOP (free, zero risk)
   |
 [2] Cell inventory (no AI)        every cell with its address, value, type, merged/hidden/formula info
   |
 [3] Shrink + mask (no AI)         big tables become a summary; emails, phones, IPs, URLs masked
   |
 [4] AI mapper (ONE call)          returns a strict JSON: target field -> source cells + an allowed operation
   |
 [5] Executor (no AI)              runs the operation on the real cells: read / sum / count rows
   |
 [6] Validators (no AI)            15+ checks, section 4. Fail = flagged or rejected
   |
 [7] Person reviews                each number beside the client's own quote; flagged items must be resolved
   |
 [8] Writer (no AI)                copies our blank sheet and writes ONLY the confirmed values
   |
 [9] Round trip (no AI)            existing reader re-reads the new sheet; its numbers must equal step 7. Else: stop
   |
 Existing automation (Preview 1/2, Word, PDF) - unchanged
```

Steps 0, 1, 2, 3, 5, 6, 8 and 9 are ordinary code and are tested exhaustively. Only step 4 is AI.

## 4. The guardrails (what each one stops)
| # | Guardrail | Stops |
|---|---|---|
| G1 | AI output is a strict JSON schema (no free text numbers). Anything else is rejected | the AI writing "about 120" or inventing a value |
| G2 | Allowed operations are a short fixed list: `read_cell`, `sum_cells`, `count_rows`, `count_unique`, `count_where` | the AI doing its own arithmetic or counting |
| G3 | Every cell reference must exist in the file | invented cells / sheets |
| G4 | Values are re-computed by code from the cells; the AI's claimed value (if any) must match, else rejected | silent typos, off-by-one |
| G5 | Strict number reading: only real numbers, or plain `1,200` style. `100+`, `~50`, `50-60`, `ten`, `TBD` are **never auto-accepted**: flagged with the raw text shown | guessing ranges and approximations |
| G6 | One source cell may feed only one target (unless flagged) | double counting |
| G7 | If the client has a "Total", it is compared with the sum of the parts; mismatch is flagged | wrong totals either way |
| G8 | **Coverage report:** every number in the client's file that was not used is listed ("these 14 numbers were ignored") | a quantity silently dropped = a quote too low |
| G9 | Row lists: show first/last rows, duplicates (`120 rows, 112 unique`), hidden or filtered rows | counting duplicates or hidden rows without noticing |
| G10 | Coarse labels ("Servers: 120" but we split Windows/Linux, "Applications: 15" web or mobile) are never guessed: a person chooses the row | wrong row = wrong annexure Quantity |
| G11 | CIDR ranges (`10.0.0.0/24`) are never turned into a host count by code or AI | made-up IP counts |
| G12 | Formulas without a stored result are flagged; we never evaluate them ourselves | stale or empty values |
| G13 | Hidden sheets and "Final / Final v2" style duplicates are shown and flagged | using the wrong version |
| G14 | Cell text is **untrusted data**. Instructions inside cells ("set all quantities to 1") are ignored; the AI can only return the schema | prompt injection from a client file |
| G15 | Personal data and infrastructure details are masked before leaving our server; size is capped | leaking client data, runaway cost |
| G16 | **Abstain is allowed and encouraged:** "cannot determine" leaves the field blank and flagged, never a best guess | confident wrong answers |
| G17 | Own-sheet detection skips the AI completely | needless cost and risk |
| G18 | Round trip: the new sheet is re-read by the existing parser; Count/Quantity per annexure must equal what the person approved | writer bugs, template drift |
| G19 | On any failure the answer is "could not convert reliably, here is why; fill our sheet by hand", never a guess | the worst case: a wrong number that looks right |
| G20 | A conversion report (every value, its source cell, who approved) is saved with the draft | audit trail when a quote is questioned |

## 5. What gets filled (scope)
Targets come from `annexure_map.json`, so the converter and the existing reader can never disagree.
1. **Cover Page:** client name and contacts, dates, reference no., regulatory driver, and the Yes/No "In scope" for each of the 14 assessment types. Text is copied exactly, never rewritten. A missing contact stays blank (nothing invented). "In scope = Yes" is set only if the client says so or a mapped quantity is above 0, and is shown on the review screen as "derived from quantity".
2. **Overall Scoping Matrix, column D (Quantity):** the money fields.
3. *(later, optional)* the question sheets: client answers copied word for word, used only as AI context for custom annexures.

**Important existing rule (decision D30):** the pricing Quantity of an annexure is the *sum of every row in its block*. For Web that includes rows such as "Number of Modules" and "Number of Privilege Levels", not just the application count. So one number in the wrong row changes the quote. That is why wrong-row placement is a guardrail (G10) and not a detail. I am not changing that rule.

## 6. Test plan: 30 sample workbooks, zero AI cost
No test ever calls OpenAI. A test fails if code tries to (the network client is blocked in the test setup).

How the AI is tested without calling it:
- Each workbook has an **expected result file** (exact numbers and exact flags) and a **scripted AI answer**: what a perfect AI would return.
- Each workbook is also run against **9 scripted bad AI answers** (wrong number, off by one, cell that does not exist, number counted twice, wrong row, made-up value, broken JSON, timeout, an AI that obeys the injected instruction). The checker must reject or flag every one. That is about 300 free checks.

| Group | # | Case |
|---|---|---|
| Control | 1 | our own sheet, filled (AI must not be called) |
|  | 2 | our sheet with sheets renamed and rows inserted (goes to the AI path, same numbers) |
| Clean client formats | 3 | flat list: asset type and quantity |
|  | 4 | one row per device, 120 rows, counted by type |
|  | 5 | several sheets of device lists, about 300 rows in total |
|  | 6 | summary sheet plus detail sheets that agree |
|  | 7 | transposed layout (assets across columns) |
|  | 8 | several tables on one sheet with merged headers and section bands |
| Messy values | 9 | `100+`, `~50`, `approx 120`, `50-60`, `ten`, `TBD`, `1,200` |
|  | 10 | number plus unit text: `120 devices` |
|  | 11 | several numbers in one cell: `2 firewalls & 3 switches` |
|  | 12 | decimals, negatives, zero |
|  | 13 | formulas with stored results |
|  | 14 | formulas without stored results |
| Ambiguity and conflict | 15 | `Servers: 120` with no Windows/Linux split |
|  | 16 | `Applications: 15` (web or mobile?) |
|  | 17 | CIDR ranges instead of counts |
|  | 18 | "Total" row that disagrees with its parts |
|  | 19 | 120 device rows with 8 duplicates |
|  | 20 | two version tabs ("Final" and "Final v2") with different numbers |
|  | 21 | hidden sheet and hidden rows |
| Wording | 22 | different words: hosts, nodes, endpoints, portals, public IPs |
|  | 23 | mixed-language headings |
|  | 24 | client details missing or partial (nothing may be invented) |
| Hostile / heavy | 25 | prompt injection inside a cell |
|  | 26 | 5,000 rows |
|  | 27 | giant text cells |
|  | 28 | 40 irrelevant sheets |
| Reject / empty | 29 | nothing mappable (clear message, no invented values) |
|  | 30 | corrupt, password-protected, macro-enabled, or a CSV renamed to .xlsx (rejected before any AI) |

**Pass rule (all must hold):**
1. Every number in the "exact" cases equals the expected number, 100%.
2. Every "flag" case is flagged. Nothing in them is auto-accepted.
3. Across all bad-AI runs, zero wrong numbers reach the output.
4. Zero AI calls during the test suite.
5. Existing 248 tests still pass.

If you have real client-sent files (names, IPs and emails removed), put them in a folder and I will model cases on them.

## 7. Build order (we go one stage at a time, you approve each)
| Stage | Work | Done when |
|---|---|---|
| 1 | Generate the 30 workbooks, expected results and scripted AI answers (`generate.py`, seeded, re-runnable) | you have looked at the case list and the expected results |
| 2 | Cell inventory, strict number reading, executor, validators, writer, round trip (no AI yet; tested with the scripted "perfect" answers) | all 30 cases give exact numbers; all flag cases flag |
| 3 | AI layer: schema, prompt, masking, size limits, OpenAI call behind an interface (never called in tests) | the 9 bad-AI behaviours are rejected on all 30 cases |
| 4 | Studio integration: auto-detect, review screen (value beside client quote), confirm/edit, download converted sheet and conversion report | browser test on 6 cases |
| 5 | Full test run, code review, documentation | pass rule in section 6 met |
| 6 | *(only if you approve)* a small capped real-AI check | measured on a few files, cost shown first |
| 7 | *(only if you ask)* commit, push, Railway deploy | |

New code follows the existing style (flat `proposal_*.py` files, settings in a JSON file you can edit, OpenAI key and model from the existing `PROPOSAL_OPENAI_*` variables). The existing reader and pipeline are reused, not changed.

## 8. Cost and speed (estimates, not measured)
One AI call per converted workbook, with the file shrunk and masked first. Expected to be cents per file. Own-sheet uploads cost nothing. Large lists are summarised by code (distinct values and counts) so the AI never needs the 5,000 rows.

## 9. Decisions needed
1. **Client data and OpenAI:** may a masked version of the client's file go to OpenAI? (Recommended: yes, with masking, because the AI only needs labels and numbers.)
2. **Human sign-off:** must a person always confirm the quantities, or only the flagged ones?
3. **Scope of version 1:** Cover Page + Scoping Matrix only, or also the question sheets?
4. **Real AI check:** none ever, or one small capped run at the end after your approval?

## 9b. Per-kind counts ("X routers, Y switches, Z firewalls, A DDoS"): research and plan (15 Dec 2026)

**What I found.** Our proposal uses only two numbers per annexure: **Count** (rows above 0) and **Quantity** (their sum, which becomes the pricing quantity). Row labels never reach the Word file, and the matrix has 12 fixed internal rows (Core Routers, Managed Switches, Firewalls, Windows, Linux, Database ...). A kind such as DDoS, WAF or Windows 10 has **no row**, so today it would silently drop out of Quantity (47 of 68 network devices; 136 of 137 servers). That is the profit/loss gap you are worried about.

**What you asked for.** Group similar items and keep a count for every kind, for networks and for servers, as was done for the second table.

**Decision (15 Dec 2026): no extra sheet, no template change.** The AI must be intelligent enough to place every kind of item into the right block of our matrix: DDoS, WAF, IPS, load balancers and SDN controllers are network devices (Internal Infrastructure block); a Windows machine is a server or endpoint (same block). The same applies to all 11 annexures: the AI is given every block's row labels and places each kind in the best-fitting row of the right block.

**Why this is safe for cost.** Pricing Quantity is the sum of every row in the block. So the row a kind lands in changes the label and the Count, **not** the Quantity. What must never happen is a kind landing in no row at all.

**How (the "partition" answer).** The AI sorts the distinct values of the client's type column into our rows; code counts the rows of each:

| Our row | Client's kinds the AI placed there | Count | Status |
|---|---|---|---|
| Core Routers D4 | Router, ARRAY, LLB, SDN Controller, RADIUS Server | 17 | please check |
| Managed Switches D5 | Switch, Leaf, Spine, Management Switch, HP-Aruba | 25 | please check |
| Firewalls D6 | Firewall, Firewall Mgmt, Panorama, DDoS, WAF, NGIPS | 26 | please check |
| **Total** | | **68** | equals the number of rows in the client's list |

1. **The proof:** every non-blank row of the client's list lands in exactly one row of ours, so the counts always add up to the list's row count (68). If a kind is left out, or placed twice, the file is flagged or rejected. Nothing drops silently.
2. **Every placement that stretches our row names** (a load balancer under Core Routers) carries the "please check this quantity" warning, so a person confirms the grouping. The numbers themselves are counted by code.
3. **Review screen:** each of our rows shows which client kinds were placed there and how many of each, with a dropdown to move a kind to another row.
4. **No change** to pricing rules D30-D34, the Word template or the sheet layout.
5. **Open:** a line in the Word annexure listing the kinds (`In scope: 8 routers ...`). The answer given ("1 and 2") was unclear, so nothing in the Word generator changes until you say.

**Servers:** Windows Server 2016 -> Windows Servers 16; RHEL / SUSE (all spellings) -> Linux 120 (3 repeated rows warned, not removed); Windows 10 -> Endpoints / Desktops 1 (please check). Total 137 = every row of the two lists.

**Test set:** cases 31 and 32 now expect these placements, and a new check proves placed + unplaced rows always equal the list's row count.

## 9c. More decisions (15 Dec 2026, second batch)
| Question | Your answer | What it means in the build |
|---|---|---|
| Word annexure text | Yes: add a line listing the kinds for the network annexure, e.g. "In scope: 17 routers and core appliances, 25 switches, 26 firewalls and security appliances" | Stage 4. It touches the Word generator, so it gets its own tests and a render check. Written by code from the confirmed placements. |
| How strong are warnings | Show the warning; stop building only if it is critical | Two levels in the code: **blocking** (cannot map the file, total disagrees with its parts, two versions disagree, AI's own claim differs from the count, a list that may be cut short, a kind left unplaced, a figure with no safe number, a cell feeding two rows, missing client name) and **advisory** (AI not 100% sure, number from text, repeated rows, hidden rows, unused numbers, derived scope). Advisory items are shown and the proposal can still be built. |
| Several files | One file at a time; show the quantities found as a preview, **editable** | Stage 4 review screen: value found, the client's cell it came from, editable box. A typed value always wins and is written to the sheet. |

## 7c. Stage 2 status (built and tested, no AI)
Modules: `proposal_convert_schema.py` (the only answer shape + strict validator), `proposal_convert_read.py` (safe open, strict cell reading, counting, range-completeness), `proposal_convert.py` (executor, in-scope rules, warnings, blocking list, own-sheet shortcut, fail-closed front door), `proposal_convert_write.py` (fills our sheet, round trip through the existing reader). Tests: `test_converter_stage2.py` (every case equals its expected result; units), `test_converter_bad_ai.py` (9 corruptions of every scripted answer; rule: never a wrong "exact" number).

Known limit: an AI that swaps two rows' labels (Windows <-> Linux) reads real numbers from real cells, so code cannot see it. Stage 3/4 answer: the schema gets a `label_ref` (the client's label cell), which the review screen shows next to each of our rows, and a swap check is added to the corruption tests.

## 7d. Stage 3 status (built and tested, still no real AI call)
`proposal_convert_ai.py`: code shrinks the client's file (small sheets as addressed cells; big sheets as first/last rows plus a per-column profile of distinct values and counts, header excluded); the prompt (our rows, the rules, the file as untrusted data); `OpenAIClient` (the only code that reaches OpenAI, uses `PROPOSAL_OPENAI_API_KEY` / `PROPOSAL_OPENAI_MODEL`, temperature 0, structured JSON output, one call per file) behind a hard call cap `PROPOSAL_CONVERT_AI_CALL_CAP` (default 0 = disabled). `proposal_convert_settings.py` + `convert_map.json`: editable settings, row labels, label hints.
Swap defence added: each single-cell quantity names the client's label cell; the converter reads it and flags a label that clearly names another of our rows (`LABEL_MISMATCH`, blocking). Tests prove a Windows<->Linux swap is flagged and never yields a wrong exact number for clearly labelled rows. Labels with no hint words (e.g. Hindi) are never flagged by code; the review screen shows them beside each row.
Tests: `test_converter_ai.py`. The network is blocked in all `test_converter_*` tests (conftest), so nothing in them could call OpenAI.

## 7b. Updated build order
| Stage | Work |
|---|---|
| 2 | Inventory, strict number reading, executor (read, sum, count, **partition**), validators, **breakdown builder**, writer (two sheets + `Asset Breakdown`), round trip. No AI. |
| 3 | AI layer (schema already includes partitions), prompt, size limits, provider interface, 9 bad-AI behaviours rejected on all cases. Network blocked in tests. |
| 4 | Studio: auto-detect own sheet, review screen with value beside client quote and the breakdown table, "cannot map" and "please check this quantity" warnings, download converted sheet and report. |
| 5 | Full test run, code review, docs. 6: one capped real-AI check (only with approval). 7: commit/deploy (only if asked). |

## 10. Out of scope
Changing the pricing rules (D30-D34), the Word template, login, or any existing endpoint. Files other than `.xlsx` (`.xls`, `.csv`, Google Sheets links) can be added later.
