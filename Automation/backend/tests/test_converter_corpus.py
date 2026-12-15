"""
The converter test corpus must stay self-consistent (docs/EXCEL_CONVERTER_PLAN.md, stage 1).

Generates the 30 cases into a temp folder and runs converter_testset/check_corpus.py, which verifies every expected
number against the workbooks with an independent reader and against the existing proposal_excel.py. No AI is called.
"""
from __future__ import annotations

import csv
import json
import subprocess
import sys
from pathlib import Path

import pytest

BACKEND = Path(__file__).resolve().parents[1]
CORPUS_SRC = BACKEND.parents[1] / "converter_testset"


@pytest.fixture(scope="module")
def corpus(converter_corpus) -> Path:
    return converter_corpus


def test_there_are_30_cases_and_the_right_files(corpus):
    with open(corpus / "manifest.csv", encoding="utf-8") as fh:
        rows = list(csv.DictReader(fh))
    ids = [r["id"] for r in rows]
    assert ids[:30] == [f"{i:02d}" for i in range(1, 31)]
    assert set(ids[30:]) <= {"31", "32"}                                 # local-only real client files, if present
    local = len(ids) - 30
    assert len(list((corpus / "cases").glob("*.xlsx"))) == 34            # case 30 has five files; real files are never copied
    assert len(list((corpus / "expected").glob("*.json"))) == 30 + local
    assert len(list((corpus / "ai_scripted").glob("*.json"))) == 28 + local   # none for cases 01 and 30


def test_only_the_ai_path_cases_are_expected_to_call_the_ai(corpus):
    called = {}
    for f in (corpus / "expected").glob("*.json"):
        e = json.loads(f.read_text(encoding="utf-8"))
        called[e["id"]] = e["ai_called"]
    assert not called["01"] and not called["30"]
    assert all(v for k, v in called.items() if k not in ("01", "30"))


def test_the_corpus_is_self_consistent(corpus):
    result = subprocess.run([sys.executable, str(CORPUS_SRC / "check_corpus.py"), "--dir", str(corpus)],
                            capture_output=True, text=True, timeout=900)
    assert result.returncode == 0, result.stdout[-4000:]
    assert "ALL CASES CONSISTENT" in result.stdout
