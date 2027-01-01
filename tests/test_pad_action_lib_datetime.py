"""`pad_action_lib.datetime_actions`の単体テスト。"""
from __future__ import annotations

import sys
from datetime import datetime, timedelta
from decimal import Decimal

import pytest

from truestep_actions import datetime_actions as da


def test_get_current_datetime_system_mode_returns_now() -> None:
    before = datetime.now()
    result = da.get_current_datetime(time_zone_mode="System")
    after = datetime.now()
    assert before <= result <= after


def test_get_current_datetime_date_only_zeroes_time() -> None:
    result = da.get_current_datetime(date_time_format="DateOnly", time_zone_mode="System")
    assert result.hour == 0 and result.minute == 0 and result.second == 0


def test_get_current_datetime_custom_offset_ignores_dst() -> None:
    result = da.get_current_datetime(time_zone_mode="Custom", custom_offset=3.0)
    # UTC+3時間シフトなので、UTC現在時刻との差はおよそ3時間(数秒の実行時間ずれは許容)。
    from datetime import timezone

    now_utc = datetime.now(timezone.utc).replace(tzinfo=None)
    delta = (result - now_utc).total_seconds() - 3 * 3600
    assert abs(delta) < 5


def test_get_current_datetime_specific_zone() -> None:
    from datetime import timezone

    result = da.get_current_datetime(time_zone_mode="Specific", offset="UTC")
    now_utc = datetime.now(timezone.utc).replace(tzinfo=None)
    assert abs((result - now_utc).total_seconds()) < 5


def test_get_current_datetime_unknown_zone_raises() -> None:
    with pytest.raises(da.CountryOrRegionNotFoundError):
        da.get_current_datetime(time_zone_mode="Specific", offset="Not/AZone")


def test_get_current_datetime_windows_mode_unknown_location_raises() -> None:
    # design/dsl_format_findings.md 知見116: `time_zone_location`はPAD自身の
    # `TimeZoneLocation`列挙名(例: "TokyoStandardTime"、スペース無し)で渡す
    # ——知見138でcodegen側も結線済み。
    with pytest.raises(da.CountryOrRegionNotFoundError):
        da.get_current_datetime(time_zone_mode="Windows", time_zone_location="NotARealTimeZone")


@pytest.mark.skipif(sys.platform != "win32", reason="Windows専用(win32timezone)")
def test_get_current_datetime_windows_mode_resolves_known_location() -> None:
    # design/dsl_format_findings.md 知見116(decompile+実機確認済み): PAD自身の
    # Microsoft.Flow.RPA.Desktop.Modules.DateTime.Actions.dllから逆コンパイルで
    # 確認したTimeZoneLocation→Windows TimeZoneInfo.Id対応表+win32timezone経由で
    # 実際にタイムゾーン変換ができることを確認する。
    from datetime import timezone

    result = da.get_current_datetime(time_zone_mode="Windows", time_zone_location="TokyoStandardTime")
    now_utc = datetime.now(timezone.utc).replace(tzinfo=None)
    delta = (result - now_utc).total_seconds() - 9 * 3600
    assert abs(delta) < 5


@pytest.mark.skipif(sys.platform != "win32", reason="Windows専用(win32timezone)")
def test_get_current_datetime_custom_input_type_windows_matches_custom_offset() -> None:
    # design/dsl_format_findings.md 知見138(VM上で`GetCurrentDateTime.Execute()`を直接
    # 呼び出して確認済み): `TimeZoneMode.Custom`+`InputType.Windows`は`custom_timezone`に
    # .NETの`TimeZoneInfo.Id`文字列("Tokyo Standard Time"、スペースを含む——`TimeZoneLocation`
    # 列挙名とは別形式)をルックアップ無しで直接渡す経路。実機で`custom_offset=9.0`と
    # 同一結果になることを確認済み。
    from datetime import timezone

    result = da.get_current_datetime(
        time_zone_mode="Custom", input_type="Windows", custom_timezone="Tokyo Standard Time"
    )
    now_utc = datetime.now(timezone.utc).replace(tzinfo=None)
    delta = (result - now_utc).total_seconds() - 9 * 3600
    assert abs(delta) < 5


def test_add_to_datetime_simple_units() -> None:
    base = datetime(2024, 1, 1, 0, 0, 0)
    assert da.add_to_datetime(base, 90, "Seconds") == datetime(2024, 1, 1, 0, 1, 30)
    assert da.add_to_datetime(base, 2, "Days") == datetime(2024, 1, 3, 0, 0, 0)


def test_add_to_datetime_months_clamps_end_of_month() -> None:
    # 1/31 + 1ヶ月 = 2/28or29(オーバーフローや例外にならない)。
    base = datetime(2024, 1, 31)
    assert da.add_to_datetime(base, 1, "Months") == datetime(2024, 2, 29)


def test_add_to_datetime_years() -> None:
    base = datetime(2020, 2, 29)
    assert da.add_to_datetime(base, 1, "Years") == datetime(2021, 2, 28)


def test_subtract_dates_days_positive_when_from_date_is_later() -> None:
    later = datetime(2024, 1, 3)
    earlier = datetime(2024, 1, 1)
    assert da.subtract_dates(later, earlier, "Days") == Decimal("2")


def test_subtract_dates_hours() -> None:
    later = datetime(2024, 1, 1, 3)
    earlier = datetime(2024, 1, 1, 0)
    assert da.subtract_dates(later, earlier, "Hours") == Decimal("3")


def test_subtract_dates_keeps_fractions_and_writes_whole_numbers_without_a_point() -> None:
    """知見219(実機): 2020-01-02 22:00 − 2020-01-01 10:00 は 1.5 日・逆向きは -36 時間・2160 分。"""
    a, b = datetime(2020, 1, 2, 22), datetime(2020, 1, 1, 10)
    assert [str(da.subtract_dates(a, b, "Days")), str(da.subtract_dates(b, a, "Hours")),
            str(da.subtract_dates(a, b, "Minutes"))] == ["1.5", "-36", "2160"]
    # .NET の double を有効 15 桁の decimal にした値になる。
    c, f = datetime(2020, 1, 1, 18), datetime(2020, 1, 1, 10, 20)
    assert [str(da.subtract_dates(c, b, "Days")), str(da.subtract_dates(f, b, "Hours")),
            str(da.subtract_dates(b, f, "Days")), str(da.subtract_dates(c, b, "Days") * 3)] == [
        "0.333333333333333", "0.333333333333333", "-0.0138888888888889", "0.999999999999999"]


def test_add_to_datetime_time_to_add_must_be_integer() -> None:
    # 知見219・220: 32ビット整数の形だけ通り、小数・空白・'+'・桁つきの数値(3.0)・範囲外は止まる
    base = datetime(2024, 1, 3)
    assert da.add_to_datetime(base, "-2", "Days") == datetime(2024, 1, 1)
    assert da.add_to_datetime(base, "03", "Days") == datetime(2024, 1, 6)
    assert da.add_to_datetime(base, Decimal(2), "Days") == datetime(2024, 1, 5)
    assert da.add_to_datetime(base, Decimal(6) / 2, "Days") == datetime(2024, 1, 6)
    assert da.add_to_datetime(base, 6 / 2, "Days") == datetime(2024, 1, 6)  # 生成コードの float は整数値なら通す
    assert da.add_to_datetime(base, "2147483647", "Seconds") == base + timedelta(seconds=2**31 - 1)
    for bad in ("1.5", " 2 ", "+3", "2147483648", Decimal("1.5") * 2, Decimal("-1.25"), -1.25, 2.0**31, True):
        with pytest.raises(ValueError, match="integer"):
            da.add_to_datetime(base, bad, "Days")
