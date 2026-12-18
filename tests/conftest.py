import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "tools"))

from make_sample_data import generate  # noqa: E402
from invoice_merger import merge_folder  # noqa: E402


@pytest.fixture(scope="session")
def messy(tmp_path_factory):
    """عيّنة صغيرة (~30%) فيها كل أشكال اللخبطة — + الحقيقة + ناتج الدمج."""
    d = tmp_path_factory.mktemp("messy")
    truth = generate(d, seed=11, scale=0.3, messy=True)
    return d, truth, merge_folder(d / "المستخلصات", d / "المقاولين.xlsx")


@pytest.fixture(scope="session")
def clean(tmp_path_factory):
    """نفس العيّنة بالظبط من غير لخبطة."""
    d = tmp_path_factory.mktemp("clean")
    truth = generate(d, seed=11, scale=0.3, messy=False)
    return d, truth, merge_folder(d / "المستخلصات", d / "المقاولين.xlsx")
