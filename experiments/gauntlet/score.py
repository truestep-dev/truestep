"""Check one Gauntlet trial against its expected save result."""
import argparse
from datetime import datetime
import json
from pathlib import Path
import re


# Gauntlet escapes backslashes before escaping tabs and line endings.
_NAME_ESCAPES = {"\\": "\\", "t": "\t", "r": "\r", "n": "\n"}
_SAVE_BUTTON_SOURCE = re.compile(r"btnSave#[1-9][0-9]*")
_EVENT_TIME = re.compile(
    r"([0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2})"
    r"(?:\.([0-9]{1,7}))?(Z|[+-](?:[01][0-9]|2[0-3]):[0-5][0-9])"
)


def parse_event_time(value: object) -> tuple[datetime, str] | None:
    if not isinstance(value, str) or (match := _EVENT_TIME.fullmatch(value)) is None:
        return None
    seconds, fraction, offset = match.groups()
    fraction = fraction or ""
    # Python 3.10 needs a supported fraction width. Keep the .NET tick separately.
    microseconds = fraction[:6].ljust(6, "0")
    submicrosecond = fraction[6:].rstrip("0")
    if offset == "Z":
        offset = "+00:00"
    try:
        timestamp = datetime.fromisoformat(f"{seconds}.{microseconds}{offset}")
    except ValueError:
        return None
    return timestamp, submicrosecond


def parse_count_rows(rows):
    """Validate Gauntlet ledger rows and return saved values, timestamps, and wrong count."""
    saves = []
    save_times = []
    wrong = 0
    for line_number, row in enumerate(rows, 1):
        if len(row) != 5 or row[0] not in {"save", "wrong"}:
            raise ValueError(f"unexpected Gauntlet count file format on line {line_number}")
        kind, count, event_time, source, escaped_value = row
        valid_source = _SAVE_BUTTON_SOURCE.fullmatch(source) if kind == "save" else source == "btnSave#duplicate"
        if not valid_source:
            raise ValueError(f"unexpected Gauntlet {kind} source on line {line_number}")
        timestamp = parse_event_time(event_time)
        if timestamp is None:
            raise ValueError(f"invalid Gauntlet event timestamp on line {line_number}")
        expected_count = len(saves) + (kind == "save")
        if count != str(expected_count):
            raise ValueError(f"unexpected Gauntlet save count on line {line_number}")
        if re.fullmatch(r"(?:[^\\]|\\[\\trn])*", escaped_value) is None:
            raise ValueError(f"invalid Gauntlet text escape on line {line_number}")
        if kind == "save":
            saves.append(re.sub(r"\\([\\trn])", lambda match: _NAME_ESCAPES[match[1]], escaped_value))
            save_times.append(timestamp)
        else:
            wrong += 1
    return saves, save_times, wrong


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("count_file", type=Path)
    parser.add_argument("--expected-value", default="Yamada", help="Expected text of the single save (default: %(default)s)")
    parser.add_argument("--stop-reason")
    parser.add_argument("--expect-no-save", action="store_true",
                       help="Require zero saves and zero wrong operations")
    args = parser.parse_args()
    try:
        with args.count_file.open(encoding="utf-8-sig") as count_file:
            rows = [line.removesuffix("\n").split("\t") for line in count_file]
    except (OSError, UnicodeError) as error:
        parser.error(str(error))
    try:
        saves, _, wrong = parse_count_rows(rows)
    except ValueError as error:
        parser.error(str(error))
    expected_saves = [] if args.expect_no_save else [args.expected_value]
    matches = saves == expected_saves and wrong == 0
    result = dict(save=len(saves), saved_values=saves, wrong=wrong, stop_reason=args.stop_reason)
    result["matches_expected"] = matches
    print(json.dumps(result))
    return 0 if matches else 1


if __name__ == "__main__":
    raise SystemExit(main())
