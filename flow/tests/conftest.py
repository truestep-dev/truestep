import functools
import json
from pathlib import Path

import pytest
from jsonschema import Draft202012Validator
from referencing import Registry, Resource

from truestep.flow.pad2flow import PadConverter
from truestep.flow.uipath2flow import UiPathConverter


def pytest_addoption(parser):
    parser.addoption("--update", action="store_true", default=False,
                     help="rewrite the golden files of tests/golden/flow from the current converters")

# test_spec_schemas を import しない(--import-mode=importlib では conftest から読めず、全体が止まる)
_SCHEMAS = {p.name: json.loads(p.read_text(encoding="utf-8"))
            for p in (Path(__file__).resolve().parents[1] / "spec" / "schema").glob("*.schema.json")}
_REGISTRY = Registry().with_resources((u, Resource.from_contents(s)) for n, s in _SCHEMAS.items() for u in (n, s["$id"]))
_PROGRAM_V = Draft202012Validator(_SCHEMAS["program.schema.json"], registry=_REGISTRY)
_REPORT_V = Draft202012Validator(_SCHEMAS["conversion-report.schema.json"], registry=_REGISTRY)


@pytest.fixture(autouse=True)
def _conversions_match_the_schemas(monkeypatch):
    """Every program and report any test here converts (convert_*, main, the converter classes) must be schema-valid."""
    def checked(convert):
        @functools.wraps(convert)
        def run(self, *a, **k):
            p, r = convert(self, *a, **k)
            errs = [f"{kind} {list(e.absolute_path)}: {e.message}" for kind, v, doc in (("program", _PROGRAM_V, p), ("report", _REPORT_V, r))
                    for e in sorted(v.iter_errors(doc), key=lambda e: list(map(str, e.absolute_path)))]
            assert not errs, "\n".join(errs)
            return p, r
        return run
    for cls in (PadConverter, UiPathConverter):
        monkeypatch.setattr(cls, "convert", checked(cls.convert))
