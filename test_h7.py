"""H7 rule for /populate-proforma. Run: python3 test_h7.py

Fakes Dropbox (an in-memory workbook) and FastAPI, then calls the real
populate_proforma endpoint. Needs pydantic and openpyxl only.
"""
import asyncio
import sys
import types
from io import BytesIO

from openpyxl import Workbook, load_workbook

# ── fakes ────────────────────────────────────────────────────────────────────
store = {}


class FakeDropbox:
    def __init__(self, **_):
        pass

    def files_download(self, path):
        return None, types.SimpleNamespace(content=store[path])

    def files_upload(self, data, path, mode=None):
        store[path] = data


dbx_mod = types.ModuleType("dropbox")
dbx_mod.Dropbox = FakeDropbox
dbx_mod.files = types.SimpleNamespace(WriteMode=types.SimpleNamespace(overwrite="overwrite"))
sys.modules["dropbox"] = dbx_mod


class FakeApp:
    def get(self, *_a, **_k):
        return lambda f: f

    post = get


fastapi_mod = types.ModuleType("fastapi")
fastapi_mod.FastAPI = FakeApp
sys.modules["fastapi"] = fastapi_mod
dotenv_mod = types.ModuleType("dotenv")
dotenv_mod.load_dotenv = lambda *_a, **_k: None
sys.modules["dotenv"] = dotenv_mod
if "urllib3" not in sys.modules:
    try:
        import urllib3.util.connection  # noqa: F401
    except ImportError:
        u = types.ModuleType("urllib3")
        u.util = types.SimpleNamespace(connection=types.SimpleNamespace())
        sys.modules["urllib3"] = u
        sys.modules["urllib3.util"] = u.util
        sys.modules["urllib3.util.connection"] = u.util.connection

import os  # noqa: E402

os.environ.update(DROPBOX_APP_KEY="k", DROPBOX_APP_SECRET="s", DROPBOX_REFRESH_TOKEN="t")
import main  # noqa: E402

PATH = "/Acquisitions team/Test/Properties/6060 Cowles/proforma.xlsx"


def fresh_template():
    wb = Workbook()
    wb.active["B9"] = 800000  # template placeholder
    wb.active["H7"] = 800000
    out = BytesIO()
    wb.save(out)
    store[PATH] = out.getvalue()


def run(**body):
    req = main.ProformaRequest(dropbox_path=PATH, subject_property={"address": "6060 Cowles Mountain Blvd"}, **body)
    res = asyncio.run(main.populate_proforma(req))
    assert res["success"], res
    ws = load_workbook(BytesIO(store[PATH])).active
    return ws["B9"].value, ws["H7"].value


# Older caller (no model_arv): B9 and H7 both get weighted_arv — unchanged behaviour.
fresh_template()
assert run(weighted_arv=1_250_000) == (1_250_000, 1_250_000)

# New caller, qualifying calculation: both cells.
fresh_template()
assert run(weighted_arv=1_250_000, model_arv=1_250_000) == (1_250_000, 1_250_000)

# Then a recalculation that only undid corrections: B9 moves, H7 stays.
assert run(weighted_arv=1_210_000, model_arv=1_250_000) == (1_210_000, 1_250_000)

# model_arv sent as null: H7 left exactly as it is.
assert run(weighted_arv=1_190_000, model_arv=None) == (1_190_000, 1_250_000)

# A later qualifying recalculation moves H7 again.
assert run(weighted_arv=1_300_000, model_arv=1_300_000) == (1_300_000, 1_300_000)

# High-End ARV withheld (nothing for B9), model ARV also null: both untouched.
assert run(weighted_arv=None, model_arv=None) == (1_300_000, 1_300_000)

# Rounding matches B9's.
fresh_template()
assert run(weighted_arv=1_249_999.6, model_arv=1_249_999.6) == (1_250_000, 1_250_000)

print("H7 tests passed")
