from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]


@pytest.fixture
def repo_root() -> Path:
    return ROOT


@pytest.fixture
def mapping_path() -> Path:
    return ROOT / "config" / "mapping.yaml"


@pytest.fixture
def samples_dir() -> Path:
    return ROOT / "samples"
