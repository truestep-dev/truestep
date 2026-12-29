import pytest

from truestep.flow.pad2flow import PadConverter
from truestep.flow.uipath2flow import UiPathConverter
from test_spec_schemas import validator


def pytest_addoption(parser):
    parser.addoption("--update", action="store_true", default=False,
                     help="rewrite the golden files of tests/golden/flow from the current converters")

_PROGRAM_V = validator("program.schema.json")
_REPORT_V = validator("conversion-report.schema.json")


@pytest.fixture(autouse=True)
def _conversions_match_the_schemas(monkeypatch):
    """Every program and report any test here converts (convert_*, main, the converter classes) must be schema-valid."""
    def checked(convert):
        def run(self, *a, **k):
            p, r = convert(self, *a, **k)
            _PROGRAM_V.validate(p)
            _REPORT_V.validate(r)
            return p, r
        return run
    for cls in (PadConverter, UiPathConverter):
        monkeypatch.setattr(cls, "convert", checked(cls.convert))
