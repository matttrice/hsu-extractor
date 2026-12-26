"""Shared pytest fixtures and corpus discovery helpers for hsu-extractor tests."""

from __future__ import annotations

import os
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
CORPUS_ENV_VAR = "HSU_PPTX_DIR"
DEFAULT_CORPUS_DIR = Path("/Users/badger/repos/hsu-pptx")
DEFAULT_MBS_REF_DIR = Path("/Users/badger/repos/hsu-extractor/.tmp/mbs-ref")


def get_corpus_dir() -> Path | None:
    """Resolve the local PPTX corpus directory if available."""
    env_dir = os.environ.get(CORPUS_ENV_VAR)
    candidates: list[Path] = []
    if env_dir:
        candidates.append(Path(env_dir))
    candidates.extend(
        [
            DEFAULT_CORPUS_DIR,
            REPO_ROOT.parent / "hsu-pptx",
            REPO_ROOT.parent / "pptx",
        ]
    )
    for candidate in candidates:
        if candidate.is_dir():
            return candidate
    return None


def discover_corpus_pptx(corpus_dir: Path | None = None) -> list[Path]:
    """Return sorted .pptx files from the corpus directory, excluding Office lock files."""
    resolved = corpus_dir if corpus_dir is not None else get_corpus_dir()
    if resolved is None or not resolved.is_dir():
        return []
    return sorted(
        path
        for path in resolved.glob("*.pptx")
        if path.is_file() and not path.name.startswith("~$")
    )


@pytest.fixture(scope="session")
def repo_root() -> Path:
    """Return the hsu-extractor repository root path."""
    return REPO_ROOT


@pytest.fixture(scope="session")
def corpus_dir() -> Path:
    """Return the PPTX corpus directory or skip if unavailable."""
    found = get_corpus_dir()
    if found is None:
        pytest.skip(f"PPTX corpus directory not found (checked {DEFAULT_CORPUS_DIR})")
    return found


@pytest.fixture(scope="session")
def corpus_pptx_files(corpus_dir: Path) -> list[Path]:
    """Return all non-lock .pptx files in the PPTX corpus."""
    files = discover_corpus_pptx(corpus_dir)
    if not files:
        pytest.skip(f"No .pptx files found in {corpus_dir}")
    return files


@pytest.fixture(scope="session")
def exodus_pptx(corpus_dir: Path) -> Path:
    """Return path to the 14-Exodus.pptx calibration deck."""
    path = corpus_dir / "14-Exodus.pptx"
    if not path.is_file():
        pytest.skip(f"Calibration deck not found: {path}")
    return path


@pytest.fixture(scope="session")
def physical_spiritual_pptx(corpus_dir: Path) -> Path:
    """Return path to the 02-Physical_Spiritual.pptx calibration deck."""
    path = corpus_dir / "02-Physical_Spiritual.pptx"
    if not path.is_file():
        pytest.skip(f"Calibration deck not found: {path}")
    return path


@pytest.fixture(scope="session")
def mbs_ref_dir() -> Path:
    """Return the calibration reference screenshot directory."""
    return DEFAULT_MBS_REF_DIR


@pytest.fixture(scope="session")
def golden_fixtures_dir(repo_root: Path) -> Path:
    """Return the portable golden fixtures directory."""
    return repo_root / "tests" / "fixtures" / "golden"
