"""
Shared pytest fixtures.

`fixtures` gives the folder holding the generated scoping workbooks (samples/ + expected/).
The committed css_scoping_testset/ has no samples (they are regenerated, not stored), so they are
generated once per session into a temp folder, or reused from css_scoping_testset/samples when a
fresh copy already exists next to an up-to-date generate.py.
"""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

import pytest

BACKEND = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BACKEND))
TESTSET = BACKEND.parents[1] / "css_scoping_testset"


@pytest.fixture(autouse=True)
def _converter_tests_cannot_reach_the_network(request, monkeypatch):
    """The Excel converter's tests must never spend money: any attempt to open a connection fails the test."""
    if request.module.__name__.startswith("test_converter"):
        import socket

        real_connect, real_connect_ex = socket.socket.connect, socket.socket.connect_ex

        def is_local(address) -> bool:
            host = address[0] if isinstance(address, tuple) and address else address
            return host in ("127.0.0.1", "::1", "localhost") or not isinstance(host, str)

        def guard(real):
            def checked(self, address, *args, **kwargs):
                if not is_local(address):        # asyncio's own loopback socket pair is fine; the internet is not
                    raise AssertionError(f"a converter test tried to reach {address!r} over the network")
                return real(self, address, *args, **kwargs)
            return checked
        monkeypatch.setattr(socket.socket, "connect", guard(real_connect))
        monkeypatch.setattr(socket.socket, "connect_ex", guard(real_connect_ex))


@pytest.fixture(autouse=True)
def _no_pdf_engine_by_default(monkeypatch):
    """Tests must not start Word/LibreOffice implicitly (slow, machine-dependent).
    Tests that verify real rendering opt in with monkeypatch.setenv('PROPOSAL_PDF_ENGINE', ...)."""
    monkeypatch.setenv("PROPOSAL_PDF_ENGINE", "off")


CONVERTER_SET = BACKEND.parents[1] / "converter_testset"


@pytest.fixture(scope="session")
def converter_corpus(tmp_path_factory) -> Path:
    """The converter's 30 (+ local-only real) cases, generated once per session into a temp folder."""
    if not (CONVERTER_SET / "generate.py").is_file():
        pytest.skip("converter_testset/ not present")
    out = tmp_path_factory.mktemp("converter_corpus")
    subprocess.run([sys.executable, str(CONVERTER_SET / "generate.py"), "--out", str(out)],
                   check=True, capture_output=True, timeout=900)
    return out


@pytest.fixture(scope="session")
def fixtures(tmp_path_factory) -> Path:
    generator = TESTSET / "generate.py"
    if not generator.is_file():
        pytest.skip("css_scoping_testset/ not present")
    manifest = TESTSET / "manifest.csv"
    samples = TESTSET / "samples"
    if (samples / "31_image_example_counts.xlsx").is_file() and manifest.is_file() \
            and manifest.stat().st_mtime >= generator.stat().st_mtime:
        return TESTSET                                   # fresh enough: reuse
    out = tmp_path_factory.mktemp("scoping_fixtures")
    subprocess.run([sys.executable, str(generator), "--out", str(out)],
                   check=True, capture_output=True, timeout=900)
    return out
