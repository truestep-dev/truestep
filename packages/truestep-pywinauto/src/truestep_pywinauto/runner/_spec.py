"""Locate bundled runner resources, falling back to the source checkout."""

from pathlib import Path


def spec_path(*parts):
    here = Path(__file__).resolve().parent
    bundled = here.joinpath(*parts)
    if bundled.exists():
        return bundled
    return here.parents[4].joinpath("flow", "spec", *parts)
