"""VB.NET・.NET の規則で動く部品(標準ライブラリだけを使う)。"""

import datetime as _vb_datetime
import os
import re
import time
from collections.abc import Callable
from typing import Any, NoReturn, TypeVar, cast, overload

_T = TypeVar("_T")


# VB の参照型の既定値 Nothing。値は None で、型の点検では引数の型(`x: str = vb.nothing(str)`)として扱う
def _vb_nothing(type_: type[_T]) -> _T:
    del type_  # 型の点検のためだけに受け取る
    return cast(_T, None)


# `x Is Nothing`(`--layout package`。型の注釈は Nothing を含まないので `x is None` と書くと型の点検が常に偽と読む)
def _vb_is_nothing(x: object) -> bool:
    return x is None


# 渡されなかった引数の既定値(`def f(x: str = vb.not_passed)`)。値は None で、型の点検では引数の型として扱う
_vb_not_passed: NoReturn = cast(NoReturn, None)

# DataTable の 1 行(列の名前 → 値)
_vb_DataRow = dict[str, Any]

# DataTable(行のリスト)
_vb_DataTable = list[dict[str, Any]]


# 変換できなかった値の印(人が直す所)。引数は元の VB の式。値は Nothing(None)で、型の点検では何の型としても通る
@overload
def _vb_todo(vb_source: str) -> Any: ...
@overload
def _vb_todo(vb_source: str, type_: type[_T]) -> _T: ...
def _vb_todo(vb_source: str, type_: Any = None) -> Any:
    del vb_source, type_  # 印として残すだけ(型は代入先の型の点検のため)
    return None


def _vb_cdbl(x: Any) -> float:
    if x is None:
        return 0.0
    if isinstance(x, bool):
        return -1.0 if x else 0.0
    if isinstance(x, str):
        s = x.strip()
        if len(s) >= 3 and s[0] == "&" and s[1].lower() in "ho":
            return float(int(s[2:], 16 if s[1].lower() == "h" else 8))
        return float(x.strip().replace(",", ""))
    return float(x)


def _net_int_parse(s: Any, bits: int = 32, try_parse: bool = False):
    # Int16・Int32・Int64.Parse(String)(NumberStyles.Integer): 前後の空白は U+0009〜U+000D・U+0020 だけ、符号は 1 個、ASCII の数字(知見431)
    # try_parse: TryParse(String, Nothing) の戻り値。null・書式の誤り・範囲の外で False(知見433)
    class _VbUnconvertedParseArgument(BaseException):  # VB は Double などを String に変換して通す。Catch に捕まらずに止める
        pass

    if s is None:
        if try_parse:
            return False
        raise TypeError("Value cannot be null. (ArgumentNullException in .NET)")
    if type(s) is not str:
        raise _VbUnconvertedParseArgument(f"Int{bits}.Parse with an argument that is not a String: " + type(s).__name__)
    # .NET Core は末尾の NUL を許す(空白の後ろだけ。レビューが pwsh で確かめた)
    match = re.fullmatch(r"[\t-\r ]*([+-]?)0*([0-9]+?)[\t-\r ]*\x00*", s)
    if match is None:
        if try_parse:
            return False
        raise ValueError(f"Input string was not in a correct format: {s!r} (FormatException in .NET)")
    digits = match.group(2)  # 先頭の 0 を除いたので、最大値より桁の多いものは範囲の外(Python の 4300 桁の上限にも当たらない)
    value = int(match.group(1) + digits) if len(digits) <= len(str(2**bits)) else 2**bits
    if not -(2 ** (bits - 1)) <= value < 2 ** (bits - 1):
        if try_parse:
            return False
        raise OverflowError(f"Value was either too large or too small for an Int{bits}. (OverflowException in .NET)")
    return True if try_parse else value


def _net_to_int32(x: Any, bits: int = 32, cell: bool = False):
    # Convert.ToInt16・ToInt32・ToInt64。Double・Decimal は偶数への丸め、String は IntNN.Parse(pwsh で確認、知見465)
    # cell: 引数が DataRow のセル。生成コードは DBNull を None で表し、Convert は DBNull で InvalidCastException
    if x is None and cell:
        raise TypeError("Object cannot be cast from DBNull to other types. (InvalidCastException in .NET)")
    if x is None:
        return 0
    if isinstance(x, bool):
        return int(x)
    if isinstance(x, float):
        x = round(x)
    elif isinstance(x, str):
        return _net_int_parse(x, bits)  # Convert.ToIntNN(String) は IntNN.Parse(String, CurrentCulture)
    else:
        x = int(x)
    if not -(2 ** (bits - 1)) <= x < 2 ** (bits - 1):
        raise OverflowError(f"Value was either too large or too small for an Int{bits}.")
    return x


def _net_to_boolean(x: Any):
    if x is None:
        return False
    if isinstance(x, str):
        s = x.strip().lower()
        if s in ("true", "false"):
            return s == "true"
        raise ValueError(f"String was not recognized as a valid Boolean: {x!r}")
    return bool(x)


def _vb_cstr_date(x: Any, g: Any):
    import datetime as _dt

    t = x.time() if isinstance(x, _dt.datetime) else _dt.time()
    date = f"{x.year:04d}/{x.month:02d}/{x.day:02d}"
    time = f"{t.hour:d}:{t.minute:02d}:{t.second:02d}"
    if not g and (x.year, x.month, x.day) in ((1, 1, 1), (1899, 12, 30)):  # VB の Conversions.ToString(Date)
        return time
    if not g and t == _dt.time():
        return date
    return date + " " + time


def _vb_cstr_timespan(x: Any):
    ticks = (x.days * 86400 + x.seconds) * 10**7 + x.microseconds * 10
    sign, ticks = ("-", -ticks) if ticks < 0 else ("", ticks)
    secs, frac = divmod(ticks, 10**7)
    days, secs = divmod(secs, 86400)
    day_part = f"{days:d}." if days else ""
    s = f"{sign}{day_part}{secs // 3600:02d}:{secs // 60 % 60:02d}:{secs % 60:02d}"
    return s + (f".{frac:07d}" if frac else "")


def _vb_cstr_not_convertible(x: Any, g: Any):
    if not g:  # & と CStr(Conversions.ToString)は IConvertible でない TimeSpan・Exception の Object で InvalidCastException(知見351・536)
        raise TypeError("CStr/& of " + ("an Exception" if isinstance(x, BaseException) else "a TimeSpan") + " (InvalidCastException in VB)")
    if isinstance(x, BaseException):  # .NET の ToString は型の完全な名前・メッセージ・スタックトレース
        _unresolved_vb_expr("ToString of an exception")
    return _vb_cstr_timespan(x)  # TimeSpan.ToString() の "c" 形式 [-][d.]hh:mm:ss[.fffffff]


def _vb_cstr_double(x: Any):
    if x != x:
        return "NaN"
    if x == float("inf"):
        return "Infinity"
    if x == float("-inf"):
        return "-Infinity"
    s = f"{x:.15g}"
    if "e" in s:  # .NET は大文字の E で、指数にする桁の境も %g と違う(レビュー 4949746)
        _unresolved_vb_expr("String of a Double in exponent notation")
    return s


def _vb_cstr(x: Any, g: Any = False, nothing: Any = "", cell: Any = False) -> Any:
    if x is None:  # CType(Nothing, String) は Nothing のまま(知見443)。& は ""
        if cell:  # DataRow のセルの None は DBNull: CStr・CType(…, String) は InvalidCastException(pwsh で確認)
            raise TypeError("CStr of DBNull (InvalidCastException in VB)")
        return nothing
    import datetime as _dt

    if isinstance(x, _dt.date):  # ja-JP の短い日付 yyyy/MM/dd・長い時刻 H:mm:ss(知見349)
        return _vb_cstr_date(x, g)
    if isinstance(x, (_dt.timedelta, BaseException)):
        return _vb_cstr_not_convertible(x, g)
    if isinstance(x, float):
        return _vb_cstr_double(x)
    if isinstance(x, (list, tuple, dict, set, bytes, bytearray)):
        if isinstance(x, (list, tuple)) and all(isinstance(c, str) and len(c) == 1 for c in x):
            # Char() の CStr・& はその文字列、String() は InvalidCastException(pwsh で確認)。実行時には見分けられない
            _unresolved_vb_expr("CStr/& of a list of 1-character strings (Char() or String() in VB)")
        if not g:  # CStr/& は String()・Byte()・List・DataTable・DataRow で InvalidCastException(pwsh で確認、知見458)
            raise TypeError("CStr/& of a collection (InvalidCastException in VB)")
        _unresolved_vb_expr("ToString of a collection (.NET gives the type name, or the TableName of a DataTable)")
    return str(x)


def _vb_dt_count(table: Any, member: Any) -> int:
    if not (isinstance(table, list) and all(isinstance(row, dict) for row in table)):
        raise NotImplementedError("DataTable." + member + ".Count of a DataTable that is not a list of dict rows")
    if member == "Rows":
        return len(table)
    if not table:
        raise NotImplementedError("DataTable.Columns.Count of a DataTable without rows is unmeasured")
    return len(table[0])


def _vb_timespan_total(span: Any, unit: Any):
    import datetime

    if not isinstance(span, datetime.timedelta):
        raise NotImplementedError("Total" + unit + " of a value that is not a TimeSpan")
    return span / datetime.timedelta(**{unit.lower(): 1})


def _vb_output_data_table(table: Any):
    if not (isinstance(table, list) and table and all(isinstance(row, dict) for row in table)):
        raise NotImplementedError("Output Data Table of a DataTable that is not a non-empty list of dict rows")
    lines = [list(table[0])]
    for row in table:
        if list(row) != lines[0]:
            raise NotImplementedError("Output Data Table of rows with different columns")
        lines.append(list(row.values()))
    for line in lines:
        for field in line:
            if not isinstance(field, str) or any(c in field for c in ',"\r'):
                raise NotImplementedError('Output Data Table of a cell that is not a string without , " or CR')
    return "".join(",".join(line) + "\r\n" for line in lines)


def _vb_s2f(s: Any):
    # 文字列を Double にする(&H・&O の 16 進・8 進も読む)
    if len(s) >= 3 and s[0] == "&" and s[1].lower() in "ho":
        return float(int(s[2:], 16 if s[1].lower() == "h" else 8))
    return float(s)


def _vb_from_bool(x: Any):
    # VB の True は数として -1
    return (-1 if x else 0) if isinstance(x, bool) else x


def _vb_arith_operand(x: Any):
    # 算術の演算子(/・Mod)の項: Boolean は -1・0、Nothing は 0、文字列は Double
    if isinstance(x, bool):
        return -1 if x else 0
    if x is None:
        return 0
    if isinstance(x, str):
        return _vb_s2f(x)
    return x


def _vb_cmp_nothing(other: Any):
    # 比べる相手の型の Nothing: 数は 0、文字列は ""、Date は 0001/01/01、TimeSpan は TimeSpan.Zero
    import datetime as _dt

    if isinstance(other, (int, float)) and not isinstance(other, bool):
        return 0
    if isinstance(other, str):
        return ""
    if isinstance(other, _dt.date):
        return _dt.datetime(1, 1, 1)
    if isinstance(other, _dt.timedelta):
        return _dt.timedelta(0)
    return None


# Date と文字列は文字列を CDate(ja-JP の DateTime.TryParse、NoCurrentDateDefault)で日時にして比べる(Operators.vb の
# CompareObject)。TryParse の受ける形は多いので、yyyy/M/d・yyyy-M-d と時刻 H:mm[:ss] だけ読み、ほかは止める。
def _vb_cmp_s2d(s: Any):
    import datetime as _dt
    import re

    m = re.fullmatch(r"\s*(?:(\d{4})[/-](\d{1,2})[/-](\d{1,2}))?\s*(?:(\d{1,2}):(\d{2})(?::(\d{2}))?)?\s*", s)
    if m is None or not (m.group(1) or m.group(4)):
        raise NotImplementedError(f"CDate({s!r}) under ja-JP is not reproduced for this form")
    ymd = [int(m.group(i)) for i in (1, 2, 3)] if m.group(1) else [1, 1, 1]
    hms = [int(m.group(4)), int(m.group(5)), int(m.group(6) or 0)] if m.group(4) else [0, 0, 0]
    return _dt.datetime(ymd[0], ymd[1], ymd[2], hms[0], hms[1], hms[2])


def _vb_cmp_dates(a: Any, b: Any):
    import datetime as _dt

    if isinstance(a, _dt.date) and isinstance(b, str):
        b = _vb_cmp_s2d(b)
    elif isinstance(b, _dt.date) and isinstance(a, str):
        a = _vb_cmp_s2d(a)
    # Today は date(.NET では 0 時の DateTime)。DateTime と比べるときは 0 時の datetime にする
    if isinstance(a, _dt.datetime) and type(b) is _dt.date:
        b = _dt.datetime(b.year, b.month, b.day)
    elif isinstance(b, _dt.datetime) and type(a) is _dt.date:
        a = _dt.datetime(a.year, a.month, a.day)
    return a, b


def _vb_cmp(a: Any, b: Any) -> tuple[Any, Any]:
    a, b = _vb_from_bool(a), _vb_from_bool(b)
    if a is None:
        a = _vb_cmp_nothing(b)
    elif b is None:
        b = _vb_cmp_nothing(a)
    a, b = _vb_cmp_dates(a, b)
    if isinstance(a, (int, float)) and isinstance(b, str):
        b = _vb_s2f(b)
    elif isinstance(a, str) and isinstance(b, (int, float)):
        a = _vb_s2f(a)
    return (a, b)


@overload
def _vb_add(a: str, b: str) -> str: ...
@overload
def _vb_add(a: int, b: int) -> int: ...
@overload
def _vb_add(a: float, b: float) -> float: ...
@overload
def _vb_add(a: _vb_datetime.datetime, b: _vb_datetime.timedelta) -> _vb_datetime.datetime: ...
@overload
def _vb_add(a: Any, b: Any) -> Any: ...
def _vb_add(a: Any, b: Any) -> Any:
    a, b = _vb_from_bool(a), _vb_from_bool(b)
    import datetime as _dt

    if type(a) is _dt.date:  # Today(date)は 0 時の DateTime。date + timedelta は時刻を捨てる(レビュー 501bbb5)
        a = _dt.datetime(a.year, a.month, a.day)
    if type(b) is _dt.date:
        b = _dt.datetime(b.year, b.month, b.day)
    if a is None and b is None:
        return 0
    if a is None:
        a = 0 if isinstance(b, (int, float)) else ""
    elif b is None:
        b = 0 if isinstance(a, (int, float)) else ""
    if isinstance(a, (int, float)) and isinstance(b, str):
        b = _vb_s2f(b)
    elif isinstance(a, str) and isinstance(b, (int, float)):
        a = _vb_s2f(a)
    return a + b  # pyright: ignore[reportOperatorIssue]  # VB の遅延束縛の +(型は実行時に決まる)


@overload
def _vb_num(x: int | None) -> int: ...
@overload
def _vb_num(x: float | str) -> float: ...
@overload
def _vb_num(x: Any) -> Any: ...
def _vb_num(x: Any) -> Any:
    import datetime as _dt

    if type(x) is _dt.date:  # Today(date)は 0 時の DateTime(Today - TimeSpan が時刻を捨てないように)
        return _dt.datetime(x.year, x.month, x.day)
    if isinstance(x, bool):
        return -1 if x else 0
    if x is None:
        return 0
    if isinstance(x, str):
        if len(x) >= 3 and x[0] == "&" and x[1].lower() in "ho":
            return float(int(x[2:], 16 if x[1].lower() == "h" else 8))
        return float(x)
    return x


def _vb_timespan_div(a: Any, b: Any):
    # TimeSpan / Double は tick(100 ns)に丸める(丸め方は測っていない)。割り切れてマイクロ秒で表せるときだけ
    import datetime as _dt
    from fractions import Fraction

    if type(b) not in (int, float) or b != b:
        _unresolved_vb_expr("TimeSpan divided by a value that is not a number")
    if b == 0:
        raise OverflowError("TimeSpan overflowed because the duration is too long.")
    if b in (float("inf"), float("-inf")):
        _unresolved_vb_expr("TimeSpan divided by infinity")
    ticks = Fraction(a // _dt.timedelta(microseconds=1) * 10) / Fraction(b)
    if ticks.denominator != 1 or ticks.numerator % 10:
        _unresolved_vb_expr("TimeSpan division whose result is not a whole number of microseconds")
    return _dt.timedelta(microseconds=ticks.numerator // 10)


def _vb_div(a: Any, b: Any) -> Any:
    import datetime as _dt

    if isinstance(a, _dt.timedelta) and not isinstance(b, _dt.timedelta):
        return _vb_timespan_div(a, b)
    a, b = _vb_arith_operand(a), _vb_arith_operand(b)
    if b == 0:
        if a == 0:
            return float("nan")
        return float("inf") if a > 0 else float("-inf")  # pyright: ignore[reportOperatorIssue]
    return a / b  # pyright: ignore[reportOperatorIssue]  # VB の遅延束縛の /(型は実行時に決まる)


def _vb_mod(a: Any, b: Any) -> Any:
    a, b = _vb_arith_operand(a), _vb_arith_operand(b)
    if b == 0:
        if isinstance(a, float) or isinstance(b, float):
            return float("nan")
        raise ZeroDivisionError("Mod by zero (VB would raise DivideByZeroException)")
    # 余りの符号は被除数。float の割り算を経由すると大きい Long でずれる(レビュー 4949746)
    if isinstance(a, float) or isinstance(b, float):
        import math

        return math.fmod(a, b)
    r = abs(a) % abs(b)
    return -r if a < 0 else r


def _vb_and(a: Any, b: Any) -> Any:
    def _s2i(s):
        if len(s) >= 3 and s[0] == "&" and s[1].lower() in "ho":
            return int(s[2:], 16 if s[1].lower() == "h" else 8)
        return round(float(s))

    if a is None and b is None:
        return 0
    if a is None:
        return False if isinstance(b, bool) else 0
    if b is None:
        return False if isinstance(a, bool) else 0
    if isinstance(a, str):
        a = _s2i(a)
    if isinstance(b, str):
        b = _s2i(b)
    return a & b


def _vb_or(a: Any, b: Any) -> Any:
    def _s2i(s):
        if len(s) >= 3 and s[0] == "&" and s[1].lower() in "ho":
            return int(s[2:], 16 if s[1].lower() == "h" else 8)
        return round(float(s))

    if a is None and b is None:
        return 0
    if a is None:
        return b
    if b is None:
        return a
    if isinstance(a, str):
        a = _s2i(a)
    if isinstance(b, str):
        b = _s2i(b)
    return a | b


def _vb_xor(a: Any, b: Any):
    def _s2i(s):
        if len(s) >= 3 and s[0] == "&" and s[1].lower() in "ho":
            return int(s[2:], 16 if s[1].lower() == "h" else 8)
        return round(float(s))

    if a is None and b is None:
        return 0
    if a is None:
        return b
    if b is None:
        return a
    if isinstance(a, str):
        a = _s2i(a)
    if isinstance(b, str):
        b = _s2i(b)
    return a ^ b


def _vb_bool(x: Any) -> bool:
    if isinstance(x, bool):
        return x
    if x is None:
        return False
    if isinstance(x, str):
        normalized = x.strip().lower()
        if normalized == "true":
            return True
        if normalized == "false":
            return False
        s = x.strip()
        if len(s) >= 3 and s[0] == "&" and s[1].lower() in "ho":
            return int(s[2:], 16 if s[1].lower() == "h" else 8) != 0
        return float(normalized.replace(",", "")) != 0
    return x != 0


class _VbUnconverted(BaseException):  # 生成した TryCatch(except Exception)に捕まらずに止める(知見358 のレビュー)
    pass


class _VbException(Exception):
    def __init__(self, message: Any):
        if not isinstance(
            message, str
        ):  # Nothing なら .NET は既定の文(Exception of type ... was thrown.)。測っていない
            raise _VbUnconverted("New " + type(self).__name__ + " with a message that is not a String")
        super().__init__(message)


class BusinessRuleException(_VbException):  # UiPath.Core.BusinessRuleException(string): base(message) だけ(知見534)。String でなければ止める(知見535)
    pass


class ApplicationException(_VbException):
    pass


class SystemException(_VbException):
    pass


class ArgumentException(SystemException):
    pass


class ExcelException(_VbException):  # UiPath.Excel.ExcelException(string): Exception の子で base(message) だけ
    pass


def _vb_exception_type_name(ex: Any):
    class _VbUnconvertedTypeName(BaseException):  # Catch の中で呼ぶので、外側の TryCatch に捕まらずに止める
        pass

    name = type(ex).__name__
    if (
        name not in ("ApplicationException", "SystemException", "ArgumentException", "ExcelException", "BusinessRuleException")
        or type(ex).__module__ != __name__
    ):
        raise _VbUnconvertedTypeName("GetType.Name of a " + name + " (no matching .NET exception type)")
    return name


def _vb_random_next(min_value: Any, max_value: Any):
    # System.Random.Next(Int32, Int32): min 以上 max 未満、min == max なら min、min > max は ArgumentOutOfRangeException
    import random

    class _VbUnconvertedRandomArgument(BaseException):  # VB は Double・String などを Int32 に変換して通す。Catch に捕まらずに止める
        pass

    for value in (min_value, max_value):
        if type(value) is not int:
            raise _VbUnconvertedRandomArgument("Random.Next with an argument that is not an Int32: " + type(value).__name__)
        if not -(2**31) <= value < 2**31:
            raise OverflowError("Arithmetic operation resulted in an overflow. (OverflowException in .NET)")
    if min_value > max_value:
        raise ValueError("'minValue' cannot be greater than maxValue. (ArgumentOutOfRangeException in .NET)")
    return min_value if min_value == max_value else random.randrange(min_value, max_value)


def _vb_math_floor(value: Any):
    import math
    from decimal import ROUND_FLOOR, Decimal

    if isinstance(value, Decimal) and value.is_finite():
        return value.to_integral_value(rounding=ROUND_FLOOR)
    if isinstance(value, float):
        if value == 0.0 or not math.isfinite(value):
            return value
        return float(math.floor(value))
    # VB は Integer/Long を Decimal と Double のどちらにも暗黙に広げられ、
    # Decimal は Double へ広げられるのでより限定的な Decimal の版が選ばれる
    # (コードレビューの指摘、2026-12-01)。bool は VB の Boolean で、
    # 数値として扱わない。
    if isinstance(value, int) and not isinstance(value, bool):
        return Decimal(value)
    raise TypeError("Math.Floor requires a Double, Decimal or integer")


def _vb_math_round(value: Any, digits: Any = 0) -> float:
    import math

    class _VbUnconvertedRoundArgument(BaseException):  # 型の違う値の VB の変換は再現しない。Catch に捕まらずに止める
        pass

    # Math.Round(Double)・Math.Round(Double, Int32) の既定の MidpointRounding.ToEven だけ(生成は VB の型が Double の式だけを渡す)。
    # digits は VB の Integer。Boolean は数値として扱わない。
    if not isinstance(digits, int) or isinstance(digits, bool):
        raise _VbUnconvertedRoundArgument("Math.Round digits that is not an Integer: " + type(digits).__name__)
    if type(value) is int:  # Assign は値を変数の型に変換しないので Double の変数にも int が入りうる
        value = float(value)
    if not isinstance(value, float):
        raise _VbUnconvertedRoundArgument("Math.Round of a value that is not a Double: " + type(value).__name__)
    if not 0 <= digits <= 15:
        raise ValueError("Math.Round digits must be between 0 and 15")
    # .NET Framework・.NET 8・.NET 10 の Math.Round(Double, Int32) と同じく 10^digits を掛けて偶数丸めし、割り戻す
    # (|value| が 1e16 以上・NaN・無限大はそのまま)。符号付きゼロも残す。.NET 11 は正確な 10 進丸めで違う(知見449)
    if abs(value) < 1e16:
        power10 = 10.0 ** digits
        scaled = value * power10
        value = math.copysign(float(round(scaled)), scaled) / power10
    return value


class UnresolvedVbExpression(BaseException):
    pass


def _unresolved_vb_expr(message: str) -> NoReturn:
    raise UnresolvedVbExpression("unresolved VB expression: " + message)


def _pywinauto_set_toggle_state(elem: Any, checked: Any):
    if (elem.get_toggle_state() == 1) != checked:
        elem.toggle()


class _Win32Credential:
    def __init__(self, cred: Any):
        self.Username = cred["UserName"]
        self.Password = cred["CredentialBlob"].decode("utf-16-le")


class _XAttribute:
    def __init__(self, name: Any, value: Any):
        self.Name = name
        self.Value = value


def _pywinauto_type_keys_escape(s: Any):
    out = []
    for ch in s:
        if ch in "~^%+(){}":
            out.append("{" + ch + "}")
        else:
            out.append({" ": "{SPACE}", "\t": "{TAB}", "\r": "{ENTER}", "\n": "^{ENTER}"}.get(ch, ch))
    return "".join(out)


def _pptx_delete_slide(prs: Any, index: Any):
    ns_r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    xml_slides = prs.slides._sldIdLst
    slides = list(xml_slides)
    rid = slides[index].get(f"{{{ns_r}}}id")
    prs.part.drop_rel(rid)
    xml_slides.remove(slides[index])


def _word_replace_picture(doc: Any, alt_text: Any, picture_path: Any):
    ns_wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
    ns_a = "http://schemas.openxmlformats.org/drawingml/2006/main"
    ns_pic = "http://schemas.openxmlformats.org/drawingml/2006/picture"
    ns_r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    with open(picture_path, "rb") as f:
        new_blob = f.read()
    for shape in doc.inline_shapes:
        docPr = shape._inline.find(f"{{{ns_wp}}}docPr")
        if (docPr.get("descr") or "").lower() != alt_text.lower():
            continue
        blip = (
            shape._inline.find(f"{{{ns_a}}}graphic")
            .find(f"{{{ns_a}}}graphicData")
            .find(f"{{{ns_pic}}}pic")
            .find(f"{{{ns_pic}}}blipFill")
            .find(f"{{{ns_a}}}blip")
        )
        rid = blip.get(f"{{{ns_r}}}embed")
        doc.part.rels[rid].target_part._blob = new_blob


def _log_fields_suffix(fields: Any):
    if not fields:
        return ""
    return " | " + ", ".join(f"{k}={v}" for k, v in fields.items())


def _vb_timespan_format(seconds: float, tokens: list[str]) -> str:
    # TimeSpan のカスタム書式の数値とエスケープした区切りはカルチャに依存しない。
    whole, fraction = divmod(int(seconds * 10_000_000), 10_000_000)
    parts = {"h": whole // 3600 % 24, "m": whole // 60 % 60, "s": whole % 60}
    result = []
    for token in tokens:
        if token[0] == "\\":
            result.append(token[1])
        elif token[0] == "f":
            result.append(f"{fraction:07d}"[:len(token)])
        else:
            result.append(str(parts[token[0]]).zfill(len(token)))
    return "".join(result)


class _TimeSpan:
    def __init__(self, seconds: Any):
        self._seconds = seconds

    @property
    def TotalSeconds(self):
        return self._seconds


class _Timer:
    def __init__(self):
        self._elapsed = 0.0
        self._start = time.monotonic()

    def stop(self):
        if self._start is not None:
            self._elapsed += time.monotonic() - self._start
            self._start = None

    def reset(self):
        self._elapsed = 0.0
        self._start = None

    def resume(self):
        if self._start is None:
            self._start = time.monotonic()

    def _current_seconds(self):
        if self._start is not None:
            return self._elapsed + (time.monotonic() - self._start)
        return self._elapsed

    @property
    def Elapsed(self):
        return _TimeSpan(self._current_seconds())

    @property
    def ElapsedMilliseconds(self):
        return self._current_seconds() * 1000.0


class _ImapMailMessage:
    def __init__(self, msg: Any, fetched: Any = None, folder: Any = None):
        # UiPath の Get IMAP Mail Messages は Headers("Uid")・Headers("Folder") に UID と読んだフォルダーを入れる(知見413)
        import re

        self._msg = msg
        self._folder = folder
        self._uid = None
        # 本文の literal を持つ応答(最初の tuple)と、その続き(UID が本文の後に来るとき)だけを見る。
        # ほかのメールの FETCH(フラグの変化の知らせなど)の UID を拾わない
        fetched = list(fetched or ())
        first = next((i for i, part in enumerate(fetched) if isinstance(part, tuple)), None)
        if msg is None:
            # 本文も同じ応答から。前に別のメールの FETCH の知らせ(bytes)が混ざっても [0] を本文と取り違えない
            import email

            if first is None:
                raise ValueError(f"FETCH returned no message: {fetched!r}")
            self._msg = email.message_from_bytes(fetched[first][1])
        if first is not None and isinstance(fetched[first][0], bytes):
            rest = fetched[first + 1] if first + 1 < len(fetched) and isinstance(fetched[first + 1], bytes) else b""
            found = re.search(rb"\bUID (\d+)", fetched[first][0]) or re.match(rb"[^{]*?\bUID (\d+)", rest)
            if found:
                self._uid = found[1].decode()

    @property
    def Body(self):
        # UiPath の IMAP・POP3 の Body(text/plain と text/html の選び方・デコード)は確かめていない(知見450)。Catch に捕まらずに止める
        class _ImapMailBodyUnconverted(BaseException):
            pass

        raise _ImapMailBodyUnconverted("MailMessage.Body of an IMAP/POP3 message is not converted")

    @property
    def Subject(self):
        # UiPath の MailMessage.Subject は RFC 2047 をデコードし、折り返しを外した文字列(知見383)
        import email.header
        import re

        value = self._msg.get("Subject", "")
        if isinstance(value, str):
            value = re.sub(r"\r?\n(?=[ \t])", "", value)
        parts = []
        for text, charset in email.header.decode_header(value):
            if isinstance(text, bytes):
                charset = "utf-8" if charset in (None, "unknown-8bit") else charset
                try:
                    text = text.decode(charset, errors="replace")
                except LookupError:
                    text = text.decode("utf-8", errors="replace")
            parts.append(text)
        return re.sub(r"\r?\n(?=[ \t])", "", "".join(parts))

    @property
    def Attachments(self):
        result = []
        for part in self._msg.walk():
            disposition = part.get_content_disposition()
            if disposition not in ("attachment", "inline"):
                continue
            filename = part.get_filename()
            if not filename:
                continue
            result.append((filename, disposition, part))
        return result


def _imap_quote(name: Any) -> str:
    if not isinstance(name, str):
        _unresolved_vb_expr("IMAP folder name that is not a String")
    if not name.isascii():
        # shortcut: MailKit は modified UTF-7 に直す。ASCII でない名前が要るなら UTF-7 の変換を足す
        _unresolved_vb_expr("IMAP folder name with non-ASCII characters")
    return '"' + name.replace("\\", "\\\\").replace('"', '\\"') + '"'


def _imap_connect(server: Any, port: Any):
    """SecureSocketOptions.Auto(MailKit): 993 は接続時から TLS、ほかは STARTTLS を使えるときだけ使う。0 は 143。時間切れは 30 秒。"""
    import imaplib
    import ssl

    port = int(port)
    if port == 993:
        return imaplib.IMAP4_SSL(server, port, ssl_context=ssl.create_default_context(), timeout=30)
    imap = imaplib.IMAP4(server, port or 143, timeout=30)
    try:
        if "STARTTLS" in imap.capabilities:
            imap.starttls(ssl.create_default_context())
    except BaseException:
        imap.shutdown()
        raise
    return imap


def _imap_uid_move(imap: Any, uid: str, target: str, capabilities: "list[str]"):
    """MailKit の MoveTo: MOVE が無ければ COPY・削除の印・UIDPLUS があれば UID EXPUNGE。"""
    import imaplib

    if "MOVE" in capabilities:
        typ, data = imap.uid("MOVE", uid, target)
    else:
        typ, data = imap.uid("COPY", uid, target)
        if typ == "OK":
            typ, data = imap.uid("STORE", uid, "+FLAGS.SILENT", "(\\Deleted)")
        if typ == "OK" and "UIDPLUS" in capabilities:
            typ, data = imap.uid("EXPUNGE", uid)
    if typ != "OK":
        raise imaplib.IMAP4.error(f"MOVE failed: {data!r}")


def _imap_move_message(server: Any, port: Any, user: Any, password: Any, message: Any, to_folder: Any, from_folder: Any):
    """Move IMAP Mail Message(UiPath.Mail.Activities 1.24.2〜1.24.11、知見413)。

    shortcut: MailKit の認証(NTLM・SASL を選ぶ)の代わりに LOGIN、CheckCertificateRevocation(IgnoreCRL False)は見ない。
    shortcut: 元のフォルダー(FromFolder が無いとき)は Get IMAP Mail Messages の MailFolder の文字列で、サーバーの FullName ではない。
    shortcut: 先のフォルダーが無いと UiPath は FolderNotFoundException、こちらは MOVE・COPY の NO で imaplib.IMAP4.error。
    """
    import imaplib

    if not isinstance(message, _ImapMailMessage) or message._uid is None:
        _unresolved_vb_expr("Move IMAP Mail Message with a message that Get IMAP Mail Messages did not read")
    imap = _imap_connect(server, port)
    try:
        imap.login(user, password)
        if from_folder is None:
            from_folder = message._folder
        if from_folder is None:
            raise TypeError("source folder is not set")  # UiPath は接続・認証の後に ArgumentNullException(SourceFolderNotSet)
        source, target = _imap_quote(from_folder), _imap_quote(to_folder)
        _typ, data = imap.capability()  # 認証の後に変わる(MailKit も取り直す)
        capabilities = data[-1].decode().upper().split()
        typ, data = imap.select(source)
        if typ != "OK":
            raise imaplib.IMAP4.error(f"SELECT failed: {data!r}")
        try:
            _imap_uid_move(imap, message._uid, target, capabilities)
        except BaseException:
            try:
                imap.close()
            except Exception:  # noqa: BLE001, S110 - 元の例外を隠さない
                pass
            raise
        imap.close()  # Close(true): \\Deleted の付いたメールを消す
    except BaseException:
        try:
            imap.logout()
        except Exception:  # noqa: BLE001, S110 - 元の例外を隠さない
            pass
        raise
    imap.logout()


def _outlook_find_folder(root: Any, name: Any):
    for f in root.Folders:
        if f.Name == name:
            return f
    for f in root.Folders:
        found = _outlook_find_folder(f, name)
        if found is not None:
            return found
    return None


def _ui_input_dialog(prompt: Any, options: Any) -> str:
    """知見406: 選択肢のある Input Dialog。1 個はその文字を入れた文字入力、2 個以上は番号で選ぶ(結果は選んだ文字)。"""
    options = [] if options is None else list(options)
    if not options:
        return input(prompt)
    if len(options) == 1:
        # shortcut: 空の入力は初期値のままとみなす(UiPath では消して空も返せる)、要るなら区別する
        return input(f"{prompt} [{options[0]}] ".lstrip()) or options[0]
    for i, option in enumerate(options, 1):
        print(f"{i}. {option}")
    while True:
        # 選択肢が数字のこともあるので、番号だけを受け付ける
        answer = input(prompt).strip()
        if not answer:
            # shortcut: 選ばずに OK と同じ空文字(21.4 以降。20.10 以前は Nothing)、古い版が要るなら版で分ける
            return ""
        if answer.isdigit() and 1 <= int(answer) <= len(options):
            return options[int(answer) - 1]


def _ui_input_int32(text: Any) -> int:
    """Input Dialog の Result が Int32 のとき(知見409)。UiPath は Int32Converter.ConvertFrom(text)。Trim して
    int.Parse(NumberStyles.Integer)。失敗は .NET の例外(Framework は Exception、5 以上は ArgumentException)で
    Catch(Exception)に入る。Message は .NET Framework の英語の文面(5 以上は "(Parameter 'value')" が付く)。"""

    class _InputDialogConversionError(Exception):  # GetType.Name は .NET の版で違うので _vb_exception_type_name で止まる
        pass

    class _InputDialogUnconverted(BaseException):  # 生成した TryCatch に捕まらずに止める
        pass

    s = "" if text is None else str(text)
    t = s.strip()
    if t[:1] == "#" or t[:2].lower() in ("0x", "&h"):
        # shortcut: 16 進は Convert.ToInt32(s, 16)(符号なしの読み替え)を写していない、要るなら写す
        raise _InputDialogUnconverted("Input Dialog: hexadecimal Int32 input not converted")
    if "\0" in s or not t.isascii():
        # shortcut: .NET は後ろの \0 を許し、カルチャの符号(U+2212 など)を読む。写していないので止める
        raise _InputDialogUnconverted("Input Dialog: Int32 input with NUL or non-ASCII characters not converted")
    # shortcut: 符号は "+"・"-" だけ(現在のカルチャの PositiveSign・NegativeSign は見ていない)
    if any("\x1c" <= c <= "\x1f" for c in s) or not re.fullmatch(r"[+-]?[0-9]+", t, re.ASCII):
        raise _InputDialogConversionError(f"{t} is not a valid value for Int32.")
    value = int(t)
    if not -(2**31) <= value < 2**31:
        raise _InputDialogConversionError(f"{t} is not a valid value for Int32.")
    return value


def _auto_rename_path(path: Any):
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    n = 1
    while True:
        candidate = f"{base} ({n}){ext}"
        if not os.path.exists(candidate):
            return candidate
        n += 1


def _vb_equals(a: Any, b: Any):
    import datetime as _dt

    if isinstance(a, _dt.datetime) and type(b) is _dt.date:
        b = _dt.datetime(b.year, b.month, b.day)
    elif isinstance(b, _dt.datetime) and type(a) is _dt.date:
        a = _dt.datetime(a.year, a.month, a.day)
    return a == b


def _vb_trim(s: Any) -> str:
    # String.Trim() は Char.IsWhiteSpace の文字を消す(Python の strip() は \x1c〜\x1f も消す。実機 run 47)
    return s.strip(
        "\t\n\x0b\x0c\r \x85\xa0\u1680\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008"
        "\u2009\u200a\u2028\u2029\u202f\u205f\u3000"
    )


def _vb_trim_end(s: Any):
    # String.TrimEnd() は Char.IsWhiteSpace の文字を消す(Python の strip() は \x1c〜\x1f も消す。実機 run 47)
    return s.rstrip(
        "\t\n\x0b\x0c\r \x85\xa0\u1680\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008"
        "\u2009\u200a\u2028\u2029\u202f\u205f\u3000"
    )


def _vb_trim_start(s: Any):
    # String.TrimStart() は Char.IsWhiteSpace の文字を消す(Python の strip() は \x1c〜\x1f も消す。実機 run 47)
    return s.lstrip(
        "\t\n\x0b\x0c\r \x85\xa0\u1680\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008"
        "\u2009\u200a\u2028\u2029\u202f\u205f\u3000"
    )


def _vb_case(s: Any, upper: Any):
    # String.ToUpper・ToLower(Invariant も)は 1 文字ずつの単純な対応(Robot の CurrentCulture は Invariant、知見361)。
    # Python は完全な対応(ß→SS、語末の Σ→ς)なので 1 文字ずつ写し、.NET と違いうる文字は止める(知見503)
    if s is None:  # Nothing のメンバーは NullReferenceException(Catch に捕まる)
        raise AttributeError("Object reference not set to an instance of an object. (NullReferenceException in .NET)")
    if not isinstance(s, str):
        _unresolved_vb_expr("ToUpper or ToLower of a value that is not a String")
    out = [c.upper() if upper else c.lower() for c in s]
    if not all(_vb_case_char_safe(c, m, upper) for c, m in zip(s, out)):
        _unresolved_vb_expr("String." + ("ToUpper" if upper else "ToLower") + " of a character that .NET may map differently")
    return "".join(out)


def _vb_re_args(pattern: Any, text: Any, ignore_case: Any):
    # Regex の活動のパターンと入力。IgnoreCase(パターンの (?i) も)なら、パターンと入力を確かめる(知見504)
    import re

    if isinstance(pattern, str) and re.search(r"\(\?[a-zA-Z-]*i", pattern):
        ignore_case = True
    if ignore_case and isinstance(pattern, str):
        _vb_re_pattern_check(pattern)
    if ignore_case:
        _vb_re_ignorecase(text)
    _vb_re_classes(pattern, text)
    return pattern, text


def _vb_re_syntax(uses: set, bare: str):
    # .NET と Python で読み方の違うパターンの構文を止める(知見505・507)。uses はエスケープの文字、bare はエスケープを除いたパターン
    import re

    if uses & set("UN") or "(?P" in bare or re.search(r"\(\?[a-zA-Z-]*[aLu]", bare):  # .NET に無い \U・\N・(?P・(?a) などは .NET が例外(Python は動く)
        _unresolved_vb_expr("a regex with a Python-only escape or inline flag")
    # [a-z-[aeiou]] は .NET だけクラスの引き算、a++・a{2}+ と \_ は .NET が例外(Python は動く)(レビュー、pwsh で確認)
    # \é など ASCII でない語の文字のエスケープも .NET は例外。クラスの中の [*+]+ は量指定子でないのでクラスを除いて見る(レビュー)
    outside = re.sub(r"\[\^?\]?[^\]]*\]", "", bare)
    if re.search(r"\[[^\]]*-\[", bare) or re.search(r"[*+?}]\+", outside) or any(u == "_" or u.isalnum() and not u.isascii() for u in uses):
        _unresolved_vb_expr("a regex with a .NET-only class subtraction, a possessive quantifier or \\_")
    if re.search(r"\[[^\]]*\[:", bare):  # [[:alpha:]] は Python が [[:alph] と ] に読む。.NET の読み方は未確認(レビュー)
        _unresolved_vb_expr("a regex with a POSIX-style [:name:] in a character class")
    if "Z" in uses or "{," in bare:  # Python の \Z は .NET の \z、a{,3} は Python だけ量指定子(.NET は文字どおり、pwsh で確認)
        _unresolved_vb_expr("a regex with \\Z or {,n}, which .NET reads differently")


def _vb_re_classes(pattern: Any, text: Any):
    # \w・\b・\s の文字の範囲は .NET と Python の re で違う(知見505)。.NET の \w は L・Mn・Nd・Pc、\b の語の文字は
    # それと ZWNJ・ZWJ、\s は \x1c〜\x1f を含まない。Python の \w は isalnum(Nl・No も、Mn は除く)と _。
    # パターンがそれを使い、入力に違いうる文字(Python の知らない文字・Unicode の版で分類が違う文字も)があれば止める。
    # .NET は UTF-16 の単位で照合する(知見416)。`.`・`\d`・`[^…]` などを使うパターンと BMP の外の文字の入力、
    # BMP の外の文字を含むパターン(量指定子が下位サロゲートにかかる)は止める
    # shortcut: .NET 11 で測っただけ。.NET Framework・Robot の .NET 10 は測っていない
    import re
    import sys
    import unicodedata

    if not isinstance(pattern, str) or not isinstance(text, str):
        return text
    escapes = re.findall(r"\\u[0-9a-fA-F]{4}|\\.", pattern, re.S)
    uses = {t[1] for t in escapes}
    bare = re.sub(r"\\.", "", pattern, flags=re.S)
    _vb_re_syntax(uses, bare)
    if "B" in uses and text == "" and sys.version_info < (3, 14):  # 空の入力の \B は .NET と 3.14 から一致する(レビュー)
        _unresolved_vb_expr("a regex \\B over an empty string")
    # \uD83D などのサロゲートのエスケープは .NET が UTF-16 の半分に当て、Python は対でない文字に当てる(レビュー)
    surrogate = any(len(t) == 6 and "\ud800" <= chr(int(t[2:], 16)) <= "\udfff" for t in escapes)
    if surrogate or any(c > "\uffff" for c in pattern) or any(c > "\uffff" for c in text) and (
        uses & set("dDwWsSbBpP") or "." in bare or "[" in bare
    ):
        _unresolved_vb_expr("a regex over a string with characters outside the BMP")
    if uses & set("sS") and any(c in text for c in "\x1c\x1d\x1e\x1f"):
        _unresolved_vb_expr("a regex \\s over a character .NET does not treat as white space")
    if uses & set("wWbB"):
        for c in set(text) - set(map(chr, range(128))):
            cat = unicodedata.category(c)
            if (
                cat == "Cn"
                or c in "\u088f\u0c5c\u0cdc\ua7ce\ua7cf\ua7d2\ua7d4\ua7f1\u200c\u200d"
                or tuple(map(int, unicodedata.unidata_version.split("."))) > (17, 0, 0)
                or c.isalnum() != (cat in ("Lu", "Ll", "Lt", "Lm", "Lo", "Mn", "Nd", "Pc"))
            ):
                _unresolved_vb_expr("a regex \\w or \\b over a character .NET may classify differently")
    return text


def _vb_re_pattern_check(pattern: Any, _checked: set = set()):  # noqa: B006 - 確かめたパターンを覚える
    # エスケープ(\u0131 など)を文字に戻して確かめる。文字クラスの中の a-b はその間の文字もすべて確かめる
    # ([À-ɏ] は ſ を含み s に当たる)。\N{…} は止める
    import re

    if pattern in _checked:
        return
    if "\\N{" in pattern:
        _unresolved_vb_expr("a case-insensitive regex with a named character")
    escape = r"\\(?:u([0-9a-fA-F]{4})|U([0-9a-fA-F]{8})|x([0-9a-fA-F]{2})|([0-7]{3}|0[0-7]{0,2}))"

    def char(m: Any) -> str:
        return chr(int(m.group(4), 8) if m.group(4) else int(m.group(1) or m.group(2) or m.group(3), 16))

    # 字句は (元の字句, 戻した文字)。クラスの区切りは元の字句で見る(\x5d は ] でもクラスを閉じない)
    tokens = [(m.group(0), char(m) if m.lastindex else m.group(0)) for m in re.finditer(escape + r"|\\.|.", pattern, re.S)]
    _vb_re_ignorecase("".join(c for _, c in tokens))
    in_class = None  # 文字クラスの中の字句(\d・\- などのエスケープは 2 文字のまま)。None はクラスの外
    for raw, c in tokens:
        if in_class is None:
            in_class = [] if raw == "[" else None
        elif raw == "]" and [r for r, _ in in_class] not in ([], ["^"]):
            for (_, lo), (dash, _), (_, hi) in zip(in_class, in_class[1:], in_class[2:]):
                # 端の \. \] などは記号そのもの、\t などは制御文字、\d などは最も広くとる(止めすぎる向き)
                lo, hi = (x if len(x) == 1 else x[1] if not (x[1].isascii() and x[1].isalnum())
                          else {"t": "\t", "n": "\n", "r": "\r", "f": "\f", "v": "\v", "a": "\a"}.get(x[1], d)
                          for x, d in ((lo, "\x00"), (hi, "\U0010ffff")))
                if dash == "-" and lo <= hi and not (lo + hi).isascii():
                    _vb_re_ignorecase("".join(map(chr, range(ord(lo), ord(hi) + 1))))
            in_class = None
        else:
            in_class.append((raw, c))
    _checked.add(pattern)


def _vb_re_ignorecase(s: Any):
    # Regex の IgnoreCase は Python の re.IGNORECASE より同じとみなす文字が狭い(i と İ・ı、s と ſ、σ と ς など)。
    # .NET 11 と Python 3.10・3.11・3.15 で BMP の全文字の組を比べ、違った組の片側(ASCII でない、字形の異体の側)の
    # 16 文字と、版で違いうる文字(大文字・小文字を持ち _vb_case_char_safe が通さないもの、Python の知らない文字)を止める。
    # 大文字・小文字を持たない文字(日本語・絵文字など)は通す(知見504)
    # shortcut: .NET Framework・Robot の .NET 10 は測っていない。測ったら止める文字を見直す
    import unicodedata

    if not isinstance(s, str) or s.isascii():
        return s
    differ = "\xb5\u017f\u0345\u03c2\u03d0\u03d1\u03d5\u03d6\u03f0\u03f1\u03f5\u1e9b\u1fbe\u1fd3\u1fe3\ufb06"
    for c in set(s):
        if c < "\x80":
            continue
        caseless = c.lower() == c == c.upper() and unicodedata.category(c) not in ("Lu", "Ll", "Lt", "Cn")
        if c in differ or not (caseless or _vb_case_char_safe(c, c.lower(), False)):
            _unresolved_vb_expr("a case-insensitive match over a character .NET may match differently")
    return s


def _vb_case_char_safe(c: Any, m: Any, upper: Any):
    import unicodedata

    if c < "\x80":
        return True
    # 対応は Unicode の版で足される(ƛ→U+A7DC は 16.0)。Python 3.10 の Unicode 13・Windows の ICU・.NET Framework の NLS
    # のどれの版でも同じになるよう、Unicode 3.2 にある文字どうしの対応と、対応を持たない向きの文字(小文字を大文字に
    # するとき小文字のまま)でないものだけ通す。
    # shortcut: 3.2 の文字どうしに後の版で足された対応は見ていない。BMP の外・Robot の .NET 10 は測ってから広げる
    old = unicodedata.ucd_3_2_0
    return (
        len(m) == 1
        and c <= "\uffff"
        and c not in "\u0130\u0131"
        and old.category(c) != "Cn"
        and old.category(m) != "Cn"
        and not (m == c and unicodedata.category(c) == ("Ll" if upper else "Lu"))
    )


def _vb_to_datetime(x: Any):
    import datetime as _dt

    if x is None:  # Nothing の DateTime は MinValue
        return _dt.datetime(1, 1, 1)
    if isinstance(x, _dt.datetime):
        return x
    if isinstance(x, _dt.date):  # Today は 0 時の DateTime
        return _dt.datetime.combine(x, _dt.time())
    raise TypeError("not a DateTime: " + type(x).__name__)


def _vb_add_days(d: Any, n: Any):
    import datetime as _dt

    if d is None:
        d = _dt.datetime(1, 1, 1)
    elif not isinstance(d, _dt.datetime):
        if not isinstance(d, _dt.date):
            raise TypeError("AddDays of a value that is not a DateTime: " + type(d).__name__)
        d = _dt.datetime.combine(d, _dt.time())
    if isinstance(n, bool) or not isinstance(n, (int, float)) or n != int(n):
        _unresolved_vb_expr("DateTime.AddDays with a value that is not a whole number (rounding is unmeasured)")
    return d + _dt.timedelta(days=int(n))


def _vb_array_index(index: Any) -> int:
    if isinstance(index, bool) or not isinstance(index, int):
        _unresolved_vb_expr("Expected an Integer array index")
    if index < 0:
        raise IndexError("Array index is negative")
    return index


def _vb_dt_row(table: Any, index: Any) -> dict[str, Any]:
    if not (isinstance(table, list) and all(isinstance(row, dict) for row in table)):
        _unresolved_vb_expr("DataTable.Rows(i) of a DataTable that is not a list of dict rows")
    if isinstance(index, bool) or not isinstance(index, int):
        _unresolved_vb_expr("DataTable.Rows(i) with an index that is not an Integer")
    if not 0 <= index < len(table):
        raise IndexError(f"There is no row at position {index:d}.")
    return table[index]


def _vb_dt_element_at(table: Any, index: Any) -> "dict[str, Any] | None":
    """VB の `dt(i)`: DataTable はクエリできる型なので `dt.AsEnumerable().ElementAtOrDefault(i)`(知見468)。
    範囲の外(負も)は例外でなく Nothing。"""
    if not (isinstance(table, list) and all(isinstance(row, dict) for row in table)):
        _unresolved_vb_expr("dt(i) of a DataTable that is not a list of dict rows")
    if isinstance(index, bool) or not isinstance(index, int) or not -2**31 <= index < 2**31:
        _unresolved_vb_expr("dt(i) with an index that is not an Integer")
    return table[index] if 0 <= index < len(table) else None


def _vb_dt_rows(table: Any) -> list[dict[str, Any]]:
    if not (isinstance(table, list) and all(isinstance(row, dict) for row in table)):
        _unresolved_vb_expr("DataTable.AsEnumerable() of a DataTable that is not a list of dict rows")
    return table


def _vb_dt_clone(table: Any) -> "list[dict[str, Any]]":
    """DataTable.Clone: 列の構造だけを写した、行の無い新しい表(Microsoft Learn)。辞書行のリストは列を行に持つので
    空のリストになり列は分からなくなる。空の表の列を使うところ(Columns.Count・見出しつきの書き出し)は止める。"""
    if not (isinstance(table, list) and all(isinstance(row, dict) for row in table)):
        _unresolved_vb_expr("DataTable.Clone of a DataTable that is not a list of dict rows")
    return []


def _vb_split(s: Any, separators: Any, remove_empty: Any) -> list[str]:
    import re

    separators = [x for x in separators if x]  # 空の区切りは使われない(実機 run 47 の sp6)
    if not separators:
        _unresolved_vb_expr("String.Split with no non-empty separator")
    # 同じ位置では配列の先の区切りが使われる(実機 run 47 の sp9)。正規表現の選択も左から試す
    parts = re.split("|".join(re.escape(x) for x in separators), s)
    return [x for x in parts if x] if remove_empty else parts


def _vb_strings_split(s: Any, delimiter: Any) -> list[str]:
    # Strings.Split(式, 区切り)(pwsh で確認):式が Nothing・空文字なら {""}、区切りが Nothing・空文字なら {式}
    if not isinstance(s, (str, type(None))) or not isinstance(delimiter, (str, type(None))):
        _unresolved_vb_expr("Split of a value that is not a String")
    if not s:
        return [""]
    return s.split(delimiter) if delimiter else [s]


def _vb_char_array(s: Any) -> list[str]:
    # String.ToCharArray は UTF-16 の単位の配列。BMP の外の文字は 2 つの単位に分かれるので Python の文字と違い、
    # 単独のサロゲートの区切りは .NET では受け手の BMP の外の文字を割る(レビュー 0b8d067)ので、どちらも止める
    if s is None:
        raise AttributeError("Object reference not set to an instance of an object. (NullReferenceException in .NET)")
    if not isinstance(s, str) or any(ord(ch) > 0xFFFF or 0xD800 <= ord(ch) <= 0xDFFF for ch in s):
        _unresolved_vb_expr("ToCharArray of a value that is not a String or with surrogates or characters outside the BMP")
    return list(s)


def _vb_scalar(x: "_T") -> "_T":
    if isinstance(x, (list, tuple, dict, set, bytes, bytearray)):  # 配列・DataRow の ToString は型名(System.String[] など)。再現しない
        _unresolved_vb_expr("String.Format/String.Join of an array, list or DataRow")
    return x


def _vb_distinct(xs: Any) -> list[Any]:
    xs = list(xs)  # Where の結果(ジェネレーター)も受ける
    if not all(isinstance(x, str) for x in xs):  # Python の == は 1 と 1.0 と True を同じとみなす(.NET は別)
        _unresolved_vb_expr("Distinct of values that are not all strings")
    return list(dict.fromkeys(xs))


def _vb_first(xs: Any, message: Any = "Sequence contains no elements"):
    for x in xs:
        return x
    raise ValueError(message)  # .NET は InvalidOperationException


def _vb_sum_double(values: Any) -> float:
    """Enumerable.Sum(Func(Of T, Double)): 左から順に足す(pwsh で確認。Python 3.12 の sum は補正つきの加算で違う)。空は 0。"""
    total = 0.0
    for value in values:
        total += value
    return total


def _vb_element_at(xs: Any, index: Any):
    """String() と List(Of String) の Enumerable.ElementAt(i)(知見476)。範囲の外(負も)は例外。"""
    if xs is None:
        raise TypeError("Value cannot be null. (Parameter 'source') (ArgumentNullException in .NET)")
    if not isinstance(xs, list) or isinstance(index, bool) or not isinstance(index, int):
        _unresolved_vb_expr("ElementAt of a value that is not a list, or with an index that is not an Integer")
    if not 0 <= index < len(xs):
        # .NET Framework の配列は IndexOutOfRangeException のはず(参照ソースから。確かめていない)
        raise IndexError(
            "Index was out of range. Must be non-negative and less than the size of the collection. (Parameter 'index') "
            "(ArgumentOutOfRangeException in .NET)"
        )
    return xs[index]


def _vb_last(xs: Any):
    xs = list(xs)
    if not xs:
        raise ValueError("Sequence contains no elements")  # .NET は InvalidOperationException
    return xs[-1]


def _vb_substring(s: Any, start: Any, length: Any = ...):
    start, length = _vb_str_range("Substring", s, start, length)
    return s[start : start + length]


def _vb_str_remove(s: Any, start: Any, count: Any = ...):
    if count is ... and isinstance(s, str) and start == len(s):  # 末尾の位置は .NET Framework は例外、.NET は元の文字列
        _unresolved_vb_expr("String.Remove(startIndex) at the end of the string (differs between .NET versions)")
    start, count = _vb_str_range("Remove", s, start, count)
    return s[:start] + s[start + count :]


def _vb_str_replace(s: Any, old: Any, new: Any):
    # String.Replace(String, String)(知見146・506)。old の Nothing は ArgumentNullException、空文字は ArgumentException
    # (Python の replace は文字の間に挿入する)、new の Nothing は空文字として消す(pwsh で確かめた)
    if s is None:
        raise AttributeError("Object reference not set to an instance of an object. (NullReferenceException in .NET)")
    if not (isinstance(s, str) and isinstance(old, (str, type(None))) and isinstance(new, (str, type(None)))):
        _unresolved_vb_expr("String.Replace of a value that is not a String")
    if old is None:
        raise TypeError("Value cannot be null. (Parameter 'oldValue') (ArgumentNullException in .NET)")
    if old == "":
        raise ValueError("The value cannot be an empty string. (Parameter 'oldValue') (ArgumentException in .NET)")
    return s.replace(old, new or "")


def _vb_str_pad(s: Any, width: Any, fill: Any, left: Any):
    # String.PadLeft・PadRight(知見510)。幅は UTF-16 の単位(Python の rjust は文字の数)、負の幅は例外(pwsh で確かめた)
    if s is None:
        raise AttributeError("Object reference not set to an instance of an object. (NullReferenceException in .NET)")
    if not isinstance(s, str) or type(width) is not int:
        _unresolved_vb_expr("String.PadLeft/PadRight of a value that is not a String or a width that is not an Integer")
    if width < 0:
        raise ValueError("Non-negative number required. (Parameter 'totalWidth') (ArgumentOutOfRangeException in .NET)")
    pad = fill * max(0, width - _vb_str_len(s))
    return pad + s if left else s + pad


def _vb_str_insert(s: Any, start: Any, value: Any):
    if s is not None and value is None:  # .NET は値の Nothing を位置より先に調べる
        raise TypeError("Value cannot be null. (ArgumentNullException in .NET)")
    start, _ = _vb_str_range("Insert", s, start, 0)
    assert isinstance(s, str)  # _vb_str_range が確かめた(型の検査に伝える)
    if not isinstance(value, str):
        _unresolved_vb_expr("String.Insert of a value that is not a String")
    return s[:start] + value + s[start:]


def _vb_str_range(method: Any, s: Any, start: Any, count: Any):
    # count の ... は「省略」。位置の None(Integer の Nothing は 0 だが、
    # 生成コードでは変換できなかった値のことがある)は止める
    if s is None:  # Nothing のメンバーは NullReferenceException(Catch に捕まる)
        raise AttributeError("Object reference not set to an instance of an object. (NullReferenceException in .NET)")
    # .NET の位置は UTF-16 の単位なので、BMP の外の文字(サロゲートペア)があると Python の位置とずれる
    if (
        not isinstance(s, str)
        or any(type(x) is not int for x in (start, count) if x is not ...)
        or len(s.encode("utf-16-le")) != 2 * len(s)
    ):
        _unresolved_vb_expr(
            "String." + method + " of a value that is not a String, with a position that is not an "
            "Integer, or of a string with characters outside the BMP"
        )
    if count is ...:
        count = len(s) - start
    if start < 0 or count < 0 or start + count > len(s):
        raise IndexError(
            "Index and length must refer to a location within the string. (ArgumentOutOfRangeException in .NET)"
        )
    return start, count


def _vb_str_chars(s: Any, i: Any):
    if s is None:
        raise AttributeError("Object reference not set to an instance of an object. (NullReferenceException in .NET)")
    # .NET の位置は UTF-16 の単位なので、BMP の外の文字があると Python の位置とずれる
    # encode は対になっていないサロゲートで UnicodeEncodeError になるので、文字コードで調べる(レビュー b2cdacc)
    if not isinstance(s, str) or type(i) is not int or any(ord(ch) > 0xFFFF for ch in s):
        _unresolved_vb_expr(
            "String.Chars of a value that is not a String, with a position that is not an Integer, "
            "or of a string with characters outside the BMP"
        )
    if not 0 <= i < len(s):
        raise IndexError("Index was outside the bounds of the array. (IndexOutOfRangeException in .NET)")
    return s[i]


def _vb_str_len(x: Any, vb_len: Any = False):
    # .NET の String.Length は UTF-16 の単位の数(BMP の外の文字は 2)。Strings.Len(Nothing) は 0(Microsoft Learn)
    if vb_len and x is None:
        return 0
    if isinstance(x, str):
        return len(x.encode("utf-16-le", "surrogatepass")) // 2
    return len(x)


def _vb_regex_matches(pattern: str, s: Any):
    # Regex.Matches(s, pattern) の一致の Value の遅延の列(知見416)。.NET は UTF-16 の単位で照合するので、
    # BMP の外の文字(サロゲートペア)があると `.`・`\D`・`[^…]` などの一致が Python と違う
    if isinstance(s, str) and any(ord(ch) > 0xFFFF for ch in s):
        _unresolved_vb_expr("Regex.Matches of a string with characters outside the BMP")
    return (m.group(0) for m in re.finditer(pattern, s))


def _vb_regex_replace(text: Any, pattern: Any, replacement: Any):
    # 式の Regex.Replace(入力, パターン, 置換)(知見144)。置換は知見417、\w・\s などの文字の範囲は知見505
    import re

    return re.sub(pattern, _vb_regex_replacement(replacement), _vb_re_args(pattern, text, False)[1])


def _vb_regex_ismatch(text: Any, pattern: Any):
    # 式の Regex.IsMatch(入力, パターン)。文字の範囲は知見505
    import re

    return re.search(pattern, _vb_re_args(pattern, text, False)[1]) is not None


def _vb_regex_match(text: Any, pattern: Any, group: int = 0):
    # 式の Regex.Match(入力, パターン).Value・.Groups(n).Value。一致しないとき・範囲の外の番号・参加しなかった
    # グループの Value は .NET では空文字(pwsh で確認)。Python は None か IndexError
    import re

    m = re.search(pattern, _vb_re_args(pattern, text, False)[1])
    if m is None or not 0 <= group <= m.re.groups:
        return ""
    return m.group(group) or ""


def _vb_regex_replacement(replacement: Any):
    # Regex.Replace の置換文字列(知見417)。.NET は $ の置換だけを解釈して \ は文字どおり、Python の re.sub は \ を解釈する。
    # $ を含むもの($1・$$・${name} など)は写していないので止める。Nothing は .NET が ArgumentNullException
    # (関数が None を返すと re.sub は空文字列にして進むので、ここで止める)
    if replacement is None:
        _unresolved_vb_expr("Regex.Replace replacement that is Nothing")
    if isinstance(replacement, str) and "$" in replacement:
        _unresolved_vb_expr("Regex.Replace replacement with a $ substitution")
    return lambda _m: replacement


def _net_char_is(kind: Any, c: Any):
    import unicodedata

    if not isinstance(c, str) or len(c) != 1 or ord(c) > 0xFFFF:  # Char は UTF-16 の 1 単位
        _unresolved_vb_expr("Char." + kind + " of a value that is not a single BMP character")
    cat = unicodedata.category(c)
    if (
        cat == "Cn"
        or c in "\u0295\u088f\u0c5c\u0cdc\ua7ce\ua7cf\ua7d2\ua7d4\ua7f1"
        or tuple(map(int, unicodedata.unidata_version.split("."))) > (17, 0, 0)
    ):
        _unresolved_vb_expr("Char." + kind + " of a character whose Unicode category may differ from .NET 10")
    letter = cat in ("Lu", "Ll", "Lt", "Lm", "Lo")
    return {
        "isupper": cat == "Lu",
        "islower": cat == "Ll",
        "isdigit": cat == "Nd",
        "isletter": letter,
        "isletterordigit": letter or cat == "Nd",
        "isnumber": cat in ("Nd", "Nl", "No"),
        "ispunctuation": cat[0] == "P",
        "iswhitespace": cat in ("Zs", "Zl", "Zp") or c in "\t\n\v\f\r\x85",
    }[kind.lower()]


def _vb_dt_add_row(values: Any, columns: Any, types: Any, nullable: Any, max_lengths: Any):
    # 知見471: AddDataRow の DataTable.Rows.Add(ArrayRow)。セルは列の型へ Convert.ToXxx(値, CurrentCulture) で変換する
    # (pwsh で確認)。Nothing・DBNull と足りない値は DBNull(None)で、null を許さない列は例外。String の列の Double は
    # ToString の書式を確かめていないので止める
    if values is None:
        raise TypeError("Value cannot be null. (ArgumentNullException in .NET)")
    values = list(values)
    if len(values) > len(columns):
        raise ValueError("Input array is longer than the number of columns in this table. (ArgumentException in .NET)")
    # 生成コードは `名前(` の形で部品を取り込むので、呼び出しの形で書く
    convert = {
        "xs:string": str,  # True は "True"
        "xs:boolean": lambda v: _net_to_boolean(v),
        "xs:double": lambda v: _net_to_double(v),
        "xs:int": lambda v: _net_to_int32(v),
        "xs:long": lambda v: _net_to_int32(v, 64),
        "xs:short": lambda v: _net_to_int32(v, 16),
    }
    row = {}
    for i, (name, kind, null_ok, max_length) in enumerate(zip(columns, types, nullable, max_lengths)):
        value = values[i] if i < len(values) else None
        if value is None:
            if not null_ok:
                raise ValueError(f"Column '{name}' does not allow nulls. (NoNullAllowedException in .NET)")
        elif type(value) not in (bool, int, float, str) or (kind == "xs:string" and type(value) is float):
            _unresolved_vb_expr(f"AddDataRow of a {type(value).__name__} value into a {kind} column")
        else:
            value = convert[kind](value)
        # maxLength は変換した後の UTF-16 の長さ
        if max_length is not None and value is not None and len(value.encode("utf-16-le", "surrogatepass")) // 2 > max_length:
            raise ValueError(f"Cannot set column '{name}'. The value violates the MaxLength limit of this column.")
        row[name] = value
    return row


def _vb_intdiv(a: Any, b: Any) -> Any:
    q = abs(a) // abs(b)
    return q if (a < 0) == (b < 0) else -q


def _net_to_double(x: Any):
    import re

    if x is None:
        return 0.0
    if type(x) in (bool, int, float):  # True は 1(CDbl の -1 とは違う)
        return float(x)
    # 前後の空白は ASCII の空白だけ。桁区切りは数字の間ならいくつでも("1,,2" は 12)。全角数字・NaN・Infinity は扱わない
    m = isinstance(x, str) and re.fullmatch(
        r"[\t\n\v\f\r ]*([+-]?(?:[0-9]+(?:,+[0-9]+)*(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?)[\t\n\v\f\r ]*", x
    )
    if not m:
        _unresolved_vb_expr("Convert.ToDouble of a value that is not a plain number string, number, Boolean or Nothing")
    return float(m.group(1).replace(",", ""))  # 1e400 は inf(.NET も Infinity)


def _ui_string_is_numeric(s: Any) -> bool:
    """UiPath.Core.Activities の拡張メソッド `s.IsNumeric`(知見477)。Long.TryParse か Double.TryParse(現在のカルチャ、
    Float と桁区切り)が通るか。ja-JP と Invariant で pwsh とランダムに突き合わせた。"""
    import re

    if s is None:
        return False
    if type(s) is not str:
        _unresolved_vb_expr("IsNumeric of a value that is not a String")
    m = re.fullmatch(
        r"[\t-\r ]*([+-]?(?:[0-9][0-9,]*(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?)[\t-\r ]*\x00*", s
    )
    # 桁あふれは .NET が Infinity(True)、.NET Framework は失敗(False)。NaN・Infinity の記号はカルチャで違う
    # 最大値の近くは .NET Framework の丸めが違いうる(レビュー、確かめていない)ので 1e308 を超えたら止める
    if m and abs(float(m.group(1).replace(",", ""))) > 1e308 or not m and re.search("(?i)nan|inf|\u221e", s):
        _unresolved_vb_expr("IsNumeric of an overflowing number, NaN or Infinity (differs between .NET versions and cultures)")
    return m is not None


def _vb_timespan_from(value: Any, ticks_per_unit: Any):
    import datetime as _dt

    if type(value) not in (int, float):  # Object(文字列など)からの暗黙の変換は測っていない
        _unresolved_vb_expr("TimeSpan.FromX of a value that is not an Integer or Double")
    if value != value:
        raise ValueError("TimeSpan does not accept floating point Not-a-Number values.")  # .NET は ArgumentException
    ticks = value * ticks_per_unit  # .NET も Double の掛け算
    if not -(2.0**63) <= ticks <= 2.0**63:
        raise OverflowError("TimeSpan overflowed because the duration is too long.")
    ticks = int(ticks)  # 0 の方向へ切り捨て(-0.5 tick は 0)
    if ticks % 10:  # timedelta はマイクロ秒(10 tick)まで
        _unresolved_vb_expr("TimeSpan finer than a microsecond")
    return _dt.timedelta(microseconds=ticks // 10)


def _vb_num_format(x: Any, fmt: Any):
    import math

    integral = type(x) is int  # bool・Decimal・文字列・日付は対象外
    if fmt[0] in "Nn" and (integral or type(x) is float and math.isfinite(x)):
        digits = int(fmt[1:])
        if integral:  # 大きな整数を float にしない
            return format(x, ",") + ("." + "0" * digits if digits else "")
        text = format(x, f",.{digits:d}f")  # Double は 2 進の値そのままを偶数丸め(2.5 は 2、0.125 は 0.12)
        # Decimal・Single の変数も float で持つ。Decimal は書いた値を 0 から遠い方へ丸める(2.5D は 3)。
        # どちらの規則でも同じ結果のときだけ返す。負の 0 は Decimal で測っていない
        # shortcut: Single は 7 桁を超える値で float32 の丸めがずれうる。型を追うようになったら Single は止める
        import decimal

        with decimal.localcontext(prec=100):
            away = decimal.Decimal(repr(x)).quantize(decimal.Decimal(1).scaleb(-digits), decimal.ROUND_HALF_UP)
        if format(away, ",f") != text or text.startswith("-") and not away:
            _unresolved_vb_expr("ToString(N) of a value whose rounding differs between Double and Decimal")
        return text
    if (
        not integral
    ):  # D は整数だけ(Double は FormatException)。0 のカスタム書式は Double を 0 から遠い方へ丸める(未対応)
        _unresolved_vb_expr("ToString(format) of a value that is not an Integer/Long (or a finite Double for N)")
    width = len(fmt) if fmt[0] == "0" else int(fmt[1:] or 0)
    return ("-" if x < 0 else "") + str(abs(x)).zfill(width)


def _vb_str_search(method: Any, s: Any, value: Any):
    if s is None:  # Nothing のメンバーは NullReferenceException(Catch に捕まる)
        raise AttributeError("Object reference not set to an instance of an object. (NullReferenceException in .NET)")
    if value is None:
        raise TypeError("Value cannot be null. (ArgumentNullException in .NET)")
    # shortcut: 探す文字列は ASCII の表示できる文字とタブだけ。
    # 日本語などを探す形は ja-JP の規則(長音・かなの種類)を測ってから広げる
    if (
        not (isinstance(s, str) and isinstance(value, str))
        or not all(" " <= c <= "~" or c == "\t" for c in value)
        or not all(_vb_str_search_char_safe(c) for c in s)
    ):
        _unresolved_vb_expr("String." + method + " whose culture-sensitive comparison may differ from an ordinal one")
    return {"IndexOf": s.find, "LastIndexOf": s.rfind, "StartsWith": s.startswith, "EndsWith": s.endswith}[method](
        value
    )


def _vb_str_search_char_safe(c: Any):
    import unicodedata

    if " " <= c <= "~" or c in "\t\n\r":
        return True
    if c == "\xa0":  # NBSP は空白と区別する(実機 run 49)
        return True
    # 数字(N)は ICU がほかの文字体系の数字を ASCII の数字と同じとみなす(〇 と 0、๑ と 1)。タトウィールなどは無視され、
    # 半角の濁点などは前の文字と結合する(レビューで ICU 78 を全文字で試して見つけた)
    if (
        c < "\x80"
        or c > "\uffff"
        or unicodedata.category(c)[0] in "MCN"
        or c in "\u0640\u07fa\u0d4e\u180a\u1cd3\ufe73\uff9e\uff9f"
    ):
        return False
    d = unicodedata.normalize("NFKD", c)
    if all(x >= "\x80" for x in d):
        return True
    # é などの ASCII の文字 + 結合文字に正準分解される文字は、ASCII の文字を途中で切って一致させない(.NET も同じ)
    return (
        len(d) > 1
        and d == unicodedata.normalize("NFD", c)
        and d[0].isascii()
        and d[0].isalpha()
        and all(unicodedata.combining(x) for x in d[1:])
    )


def _vb_dt_cell(row: Any, column: Any) -> Any:
    # 辞書行は列名、リスト行(列名の分からない AddDataRow の行)は列の番号で読む。辞書行の番号・
    # 大文字小文字の違う列名は .NET では読めるが、辞書の順と列の順が同じかを確かめていない
    if isinstance(row, list) and isinstance(column, int) and not isinstance(column, bool):
        if not 0 <= column < len(row):
            raise IndexError(f"Cannot find column {column:d}.")
        return row[column]
    if not (isinstance(row, dict) and isinstance(column, str) and column in row):
        _unresolved_vb_expr(f"DataRow column {column!r} is not a column name of this row")
    return row[column]


class _vb_dt_column:
    # 代入先の DataRow の列。読むときと同じ列だけ書く(無い列は .NET では ArgumentException)
    def __init__(self, row: Any, column: Any):
        _vb_dt_cell(row, column)
        self.row, self.column = row, column

    @property
    def value(self):
        return _vb_dt_cell(self.row, self.column)

    @value.setter
    def value(self, x: Any):
        self.row[self.column] = x


class _vb_dt_for_each:
    # 知見475: For Each Row の反復。今回している (項目の名前, 表, 行) の組を current に積む(index_of が見る)
    current: "list[list[Any]]" = []  # noqa: RUF012

    def __init__(self, table: Any, item: str):
        self.table, self.item = table, item

    @staticmethod
    def index_of(table: Any, row: Any, item: str) -> int:
        # 知見475: DataRowCollection.IndexOf(row)。表の行と同じもの(参照)の位置。生成コードは別の表(Sort Data Table の出力など)の
        # 行を同じ辞書で持ちうるので、項目 row を持つ一番内側の For Each Row がこの表(同じリスト)を回していて今の行が row のときだけ
        entry = next((e for e in reversed(_vb_dt_for_each.current) if e[0] == item), None)
        if entry is None or entry[1] is not table or entry[2] is not row:
            _unresolved_vb_expr("DataTable.Rows.IndexOf of a row that is not the current row of a For Each Row over the same table")
        return next((i for i, r in enumerate(table) if r is row), -1)  # Remove Data Row で消した今の行は -1

    def __iter__(self) -> Any:
        entry = [self.item, self.table, None]
        _vb_dt_for_each.current.append(entry)
        try:
            for row in self.table:
                entry[2] = row
                yield row
        finally:
            stack = _vb_dt_for_each.current
            del stack[next(i for i, e in enumerate(stack) if e is entry)]


def _vb_dt_remove_row(table: Any, row: Any) -> None:
    # Remove Data Row(Row): 同じ行(参照)を消す。list.remove は == で最初の等しい行を消すので使わない(知見475 のレビュー)
    for i, r in enumerate(table):
        if r is row:
            del table[i]
            return
    raise ValueError("Remove Data Row: the row is not in the DataTable")


def _vb_dt_select(table: Any, expression: Any, site: str) -> "list[dict[str, Any]]":
    # 知見474: DataTable.Select(filter) を Read CSV の表(列はすべて String)に。行の順は Select が使う索引の順で、表に前の
    # Select の索引があると変わる(セルを書くと .NET はその索引を捨てる)。codegen は表ごとに Select の呼び出しを 1 か所に限り、
    # ここで式の形(列・演算子・AND・OR・NOT・括弧)が呼び出し(site)ごとに毎回同じと確かめる。それなら毎回同じ索引になり、
    # 新しい表と同じく式の列(表の列の順)で比べ、同じなら行の順
    if not (isinstance(table, list) and table and all(isinstance(r, dict) for r in table)):
        _unresolved_vb_expr("DataTable.Select of a DataTable that is not a non-empty list of dict rows")
    if not isinstance(expression, str):
        _unresolved_vb_expr("DataTable.Select with a filter that is not a String")
    found = _vb_dt_filter(expression, list(table[0]))
    if _vb_dt_filter.shapes.setdefault(site, found.shape(found.tree)) != found.shape(found.tree):
        _unresolved_vb_expr(f"DataTable.Select filter changed its columns or operators: {expression!r}")
    ordered = [c for c in table[0] if c in found.deps]
    if any(not _vb_dt_filter.plain(row.get(c)) for row in table for c in ordered):
        _unresolved_vb_expr("DataTable.Select of a cell that is not a String of letters, digits and spaces")
    rows = sorted(table, key=lambda row: tuple(row[c].rstrip(" ").lower() for c in ordered))
    return [row for row in rows if found.test(found.tree, row)]


class _vb_dt_filter:
    # 知見474: DataTable の式のうち、列と '…' の =・<>・<・>・<=・>=、AND・OR・NOT・括弧だけ。比べ方は DataTable.Compare
    # (末尾の空白を除き、大文字小文字を区別しないカルチャの比較)で、英数字と空白だけの値なら小文字にした文字コードの比較と
    # 同じ(pwsh の en-US・ja-JP、ICU で確かめた。tr-TR などは違う。知見361 と同じく ja-JP・Invariant のカルチャとみなす)。
    # 数との比較(String の列は EvaluateException)・関数・LIKE・IN・IS NULL・列どうし・ほかの文字は確かめていないので止める
    shapes: "dict[str, Any]" = {}  # noqa: RUF012  # Select の呼び出し → 最初の式の形

    def __init__(self, expression: str, columns: "list[str]"):
        self.expression, self.columns, self.deps = expression, columns, set()
        self.tokens, self.i = self.tokenize(expression), 0
        self.tree = self.parse_or()
        if self.i != len(self.tokens):
            self.fail()

    @staticmethod
    def plain(value: Any) -> bool:
        import re

        return isinstance(value, str) and re.fullmatch(r"[A-Za-z0-9 ]*", value) is not None

    def fail(self) -> "NoReturn":  # 生成コードでは NoReturn の import が後ろにある
        _unresolved_vb_expr(f"DataTable.Select filter: {self.expression!r}")

    def tokenize(self, expression: str) -> "list[tuple[str, str]]":
        import re

        # .NET の式の空白は U+0020 以下の文字だけ(全角の空白などは名前の一部で、列が無ければ例外)
        pattern = re.compile(
            r"[\x00-\x20]*(?:(\[[^\]\\]*\])|'((?:[^']|'')*)'|(<>|<=|>=|[=<>()])|([A-Za-z_][A-Za-z0-9_]*))"
        )
        tokens, pos = [], 0
        while re.search(r"[^\x00-\x20]", expression[pos:]):
            m = pattern.match(expression, pos) or self.fail()
            bracket, text, op, name = m.groups()
            word = (name or "").lower()
            if word in ("like", "in", "is", "null", "true", "false", "between", "child", "parent"):
                self.fail()
            if word in ("and", "or", "not"):
                tokens.append(("kw", word))
            elif text is not None:
                tokens.append(("str", text.replace("''", "'")))
            else:
                tokens.append(("op", op) if op else ("col", name or bracket[1:-1]))
            pos = m.end()
        return tokens

    def take(self, kind: str, value: "str | None" = None) -> "str | None":
        if self.i < len(self.tokens) and self.tokens[self.i][0] == kind and value in (None, self.tokens[self.i][1]):
            self.i += 1
            return self.tokens[self.i - 1][1]
        return None

    def parse_or(self) -> Any:
        node = self.parse_and()
        while self.take("kw", "or"):
            node = ("or", node, self.parse_and())
        return node

    def parse_and(self) -> Any:
        node = self.parse_not()
        while self.take("kw", "and"):
            node = ("and", node, self.parse_not())
            # Select.AnalyzeExpression は両側が NOT の AND の右側を、索引で探す式のときに調べない(pwsh)。写さずに止める
            if all(self.unparen(n)[0] == "not" for n in node[1:]):
                self.fail()
        return node

    @staticmethod
    def unparen(node: Any) -> Any:
        while node[0] == "paren":
            node = node[1]
        return node

    def parse_not(self) -> Any:
        if self.take("kw", "not"):
            return ("not", self.parse_not())
        if self.take("op", "("):
            node = self.parse_or()
            return ("paren", node) if self.take("op", ")") else self.fail()
        name = self.take("col")
        literal = None if name else self.take("str")
        op = next((o for o in ("<>", "<=", ">=", "=", "<", ">") if self.take("op", o)), None)
        if name:
            literal = self.take("str")
        else:
            flipped = {"=": "=", "<>": "<>", "<": ">", ">": "<", "<=": ">=", ">=": "<="}  # 'x' < 列 は 列 > 'x'
            name, op = self.take("col"), flipped.get(op or "")
        if op is None or name is None or not self.plain(literal):
            self.fail()
        return ("cmp", self.column(name), op, literal.rstrip(" ").lower())

    def column(self, name: str) -> str:
        if name not in self.columns:
            # .NET は完全に一致する列が無ければ大文字小文字を区別せずに探す(ASCII の名前だけ)
            found = [c for c in self.columns if c.isascii() and name.isascii() and c.lower() == name.lower()]
            if len(found) != 1:
                _unresolved_vb_expr(f"DataTable.Select column {name!r} is not a column of this table")
            name = found[0]
        self.deps.add(name)
        return name

    def test(self, node: Any, row: Any) -> bool:
        if node[0] in ("or", "and"):
            left = self.test(node[1], row)
            return (left or self.test(node[2], row)) if node[0] == "or" else (left and self.test(node[2], row))
        if node[0] in ("not", "paren"):
            return self.test(node[1], row) == (node[0] == "paren")
        a, b = row[node[1]].rstrip(" ").lower(), node[3]
        return {"=": a == b, "<>": a != b, "<": a < b, ">": a > b, "<=": a <= b, ">=": a >= b}[node[2]]

    def shape(self, node: Any) -> Any:
        return node[:3] if node[0] == "cmp" else (node[0], *(self.shape(n) for n in node[1:]))


def _vb_string_format(fmt: Any, *args: Any) -> str:
    import re

    if fmt is None:
        raise TypeError("String.Format format is Nothing (ArgumentNullException in .NET)")
    if not isinstance(fmt, str):  # CultureInfo などの IFormatProvider や数値の書式は確かめていない
        _unresolved_vb_expr(f"String.Format with a non-String format {type(fmt).__name__}")
    pattern = re.compile(r"\{([0-9]+) *(, *-?[0-9]+ *)?(:[^{}]*)?\}")
    parts = []
    i = 0
    while i < len(fmt):
        c = fmt[i]
        if c not in "{}":
            parts.append(c)
            i += 1
        elif fmt[i + 1:i + 2] == c:
            parts.append(c)
            i += 2
        else:
            item = pattern.match(fmt, i)
            if item is None:
                raise ValueError(f"Input string was not in a correct format (FormatException in .NET): {fmt!r}")
            digits = item[1].lstrip("0") or "0"
            if len(digits) > len(str(len(args))) or int(digits) >= len(args):
                raise ValueError(f"Input string was not in a correct format (FormatException in .NET): {fmt!r}")
            # shortcut: 実行時に決まる書式では幅と書式指定子に未対応。
            if item[2] or item[3]:
                _unresolved_vb_expr(f"String.Format {fmt!r} with width or format specifier")
            parts.append(_vb_cstr(_vb_scalar(args[int(digits)]), g=True))
            i = item.end()
    return "".join(parts)


def _vb_fmt_item(x: Any, format_date: "Callable[[_vb_datetime.datetime], str]") -> str:
    import datetime as _dt

    if isinstance(x, (list, tuple, dict)):
        _unresolved_vb_expr("String.Format item of an array, list or DataRow")
    if x is None:
        return ""
    if isinstance(x, str):  # String は書式を無視する(実機 run 47 の fm10)
        return x
    if isinstance(x, _dt.datetime):
        return format_date(x)
    if isinstance(x, _dt.date):
        return format_date(_dt.datetime.combine(x, _dt.time()))
    _unresolved_vb_expr("String.Format item with a format string for a " + type(x).__name__)


def _vb_parse_exact(s: Any, pattern: Any, try_parse: bool = False):
    # try_parse: TryParseExact(s, 書式, InvariantCulture, DateTimeStyles.None, Nothing) の戻り値(知見440、pwsh で確かめた)
    import datetime as _dt
    import re

    if s is None:
        if try_parse:
            return False
        raise TypeError("DateTime.ParseExact of Nothing (ArgumentNullException in .NET)")
    m = re.fullmatch(pattern, s)
    if m is None:
        if try_parse:
            return False
        raise ValueError("String was not recognized as a valid DateTime (FormatException in .NET): " + repr(s))
    if not try_parse:
        return _dt.datetime(int(m["y"]), int(m["M"]), int(m["d"]))
    try:
        _dt.datetime(int(m["y"]), int(m["M"]), int(m["d"]))
    except ValueError:  # 2 月 30 日・0 年など
        return False
    return True


def _net_fi(value: Any):
    if value is None:
        raise AttributeError("FileInfo is Nothing (NullReferenceException in .NET)")
    return value


def _net_file_length(full: Any):
    # New FileInfo(p).Length。無いファイル・フォルダーは FileNotFoundException(実機 run 57)
    import os
    import stat

    if os.path.islink(full) or full.endswith(("\\", "/")):  # 末尾の区切りは測っていない
        _unresolved_vb_expr("FileInfo.Length of a symbolic link or a path ending with a separator")
    st = os.stat(full)
    if stat.S_ISDIR(st.st_mode):
        raise FileNotFoundError(f"Could not find file '{full}'")
    return st.st_size


def _net_file_info(path: Any):
    # New FileInfo(p) を FullName の文字列で持つ。Name は元のパスから取るので、違うものは止める(a.txt. など)
    full = _vb_full_path(path)
    if _vb_path_filename(full) != _vb_path_filename(path):
        _unresolved_vb_expr("FileInfo whose Name differs from the file name of its full path")
    return full


# 知見523: ForEachFile・ForEachFolderX の列挙(UiPath の RecursiveBuildFileList・RecursiveBuildDirectoryList)。
# 深さ優先の前順。読めないフォルダー・無いフォルダーは例外(os.walk の既定は黙って飛ばす)、リンク・ジャンクションの先にも潜る。
# 知見524: フォルダーは絶対パスにしてから(Helpers.GetFullPathFromRelative。FileInfo.FullName も正規化した絶対パス)
def _vb_walk(folder: Any, recursive: bool = True):
    def _raise(error: OSError):
        raise error

    if folder is None or not str(folder).strip():  # UiPath は IsNullOrWhiteSpace なら 1 回も回らない
        return iter(())
    walk = os.walk(_vb_full_path(folder), onerror=_raise, followlinks=True)
    return walk if recursive else iter([next(walk)])


# 知見522: ForEachFolderX の FilterByName。UiPath は Regex(パターン).IsMatch(フォルダーの名前)(部分一致・オプションなし)で
# 合ったフォルダーだけを返し、再帰でも合ったフォルダーにだけ潜る(RecursiveBuildDirectoryList)。順は _vb_walk と同じ前順
def _vb_folders(folder: Any, recursive: bool, pattern: Any) -> "list[str]":
    import re

    if pattern is None:  # UiPath は IsNullOrEmpty なら ".*"(知見522)
        pattern = ""
    if not isinstance(pattern, str):  # 文字列でない値の暗黙の変換は未確認
        _unresolved_vb_expr("ForEachFolder FilterByName that is not a string")
    out = []
    for dirpath, dirnames, _ in _vb_walk(folder, recursive):
        dirnames[:] = [d for d in dirnames if re.search(*_vb_re_args(pattern, d, False))]  # os.walk は残した子にだけ潜る
        out.extend([dirpath] if recursive else (os.path.join(dirpath, d) for d in dirnames))
    return out[1:] if recursive else out


def _vb_sort_by_name(paths: Any) -> "list[str]":
    # 知見527・528: OrderBy(Name) は CurrentCulture の比較。ASCII の英字・数字・「.」・「_」・空白では大文字小文字を無視して比べ、
    # 同じなら最初に違う位置の小文字が先(ICU・NLS とも)。隣どうしで最初に違う文字がそれ以外なら順が分からないので止める
    import itertools
    import os

    # 「_」は ICU・NLS とも空白の後・数字の前なので「!」に置いて並べる。「.」との順は食い違う(ICU は「_」が先、NLS は後)ので止める
    safe = set("0123456789abcdefghijklmnopqrstuvwxyz. _")
    names = sorted(
        ((os.path.basename(p), p) for p in paths),
        key=lambda n: (n[0].lower().replace("_", "!"), [c.isupper() for c in n[0]]),
    )
    for (x, _), (y, _) in itertools.pairwise(names):
        lx, ly = x.lower(), y.lower()
        i = next((i for i, (c, d) in enumerate(zip(lx, ly)) if c != d), min(len(lx), len(ly)))
        # 小文字で同じなら、大文字小文字だけ違う位置が ASCII の英字のときだけ並べられる(ǅ・İ など)
        tie = lx == ly and any(c != d and not (c.isascii() and d.isascii()) for c, d in zip(x, y))
        pair = {lx[i : i + 1], ly[i : i + 1]}
        if tie or not pair <= safe | {""} or pair == {"_", "."}:
            _unresolved_vb_expr(f"ForEachFile/ForEachFolder: culture order of {x!r} and {y!r} not modeled")
    return [p for _, p in names]


def _vb_extract_files(archive: Any, folder: Any, dedicated: bool, utf8_names: bool):
    # ExtractFiles(CodePage=Default・パスワードなし・SkipUnsupportedFiles=False)。知見521: UiPath.System.Activities 24.2 の
    # ExtractBuilder・ZipExtractor・GZipExtractor と SharpZipLib 1.3.3。先頭 2 バイトが gzip なら 1 ファイルに、ほかは拡張子に
    # 関係なく zip として展開する。UTF-8 の印の無い名前は Encoding.Default(.NET 6+ は UTF-8、Legacy は ANSI で未対応)で読む
    import os
    import shutil
    import zipfile

    if not archive:
        raise ValueError("ExtractFiles: FileToExtract is required")
    folder = folder or "."
    _vb_extract_check_path(archive)
    _vb_extract_check_path(folder)
    if not os.path.isfile(archive):
        raise FileNotFoundError(f"Could not find file '{archive}'")
    if dedicated:
        folder = os.path.join(folder, _vb_path_stem(archive))
    os.makedirs(folder, exist_ok=True)
    with open(archive, "rb") as f:
        is_gzip = f.read(2) == b"\x1f\x8b"
    if is_gzip:
        _vb_gunzip(archive, _vb_extract_target(archive, folder, _vb_path_stem(archive)))
        return
    with zipfile.ZipFile(archive) as zf:
        for info in zf.infolist():
            name = _vb_zip_entry_name(info, utf8_names)
            if not name:
                continue
            path = _vb_extract_target(archive, folder, name)
            os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
            if name[-1] not in "/\\":
                with zf.open(info) as src, open(path, "wb") as dst:
                    shutil.copyfileobj(src, dst)


def _vb_compress_files(archive: Any, contents: Any, net_core: bool):
    # CompressFiles(CodePage=Default・Normal・パスワードなし・重複を許さない)。知見525: UiPath.System.Activities 22.4.5・24.2・
    # 24.10.6 の ZipNamesService・ZipNamesForDirectoryService・CompressBuilder。フォルダーが 1 つだけでファイルが無いときだけ
    # フォルダー名を付けない。空のフォルダーは「名前/」で入れ、同じ名前の項目は例外。net_core=False(Legacy)は深さ優先で列挙し、
    # 名前を ANSI・UTF-8 の印なしで書く(.NET 6+ は Encoding.Default が UTF-8 で SharpZipLib が全部に印を付ける。zipfile は非 ASCII だけに付けるが名前は同じ)
    import os
    import zipfile
    from collections import Counter

    if archive is None:  # UiPath は null + ".zip" で cwd に .zip を作る。止める
        raise TypeError("CompressFiles: CompressedFileName is Nothing")
    if any(item is None for item in contents):
        raise TypeError("CompressFiles: a ContentToArchive item is Nothing (NullReferenceException in .NET)")
    # EnsureFileHasExtension: .zip(序数)以外は .zip を足す。大文字小文字だけ違う .zip はフォルダーを捨てる(UiPath のまま)
    ext = _vb_path_ext(archive)
    archive = archive if ext == ".zip" else _vb_path_stem(archive) + ".zip" if ext.lower() == ".zip" else archive + ".zip"
    # GetFileName が末尾の区切りを 1 つ取り、AddContent が | で分けて Trim、そのあと Distinct(大文字小文字を区別)
    stripped = (i[:-1] if i.endswith(("\\", "/")) else i for i in contents)
    items = list(dict.fromkeys(part.strip() for i in stripped for part in i.split("|")))
    if os.path.isfile(archive):  # Build は項目を調べる前に消す
        os.remove(archive)
    entries, folders = [], []
    for item in items:
        os.stat(item)  # File.GetAttributes: 無ければ例外
        if os.path.isdir(item):
            folders.append(item)
        else:
            entries.append((_vb_path_filename(item), item))
    include_self = bool(entries) or len(folders) != 1
    for folder in folders:
        entries += _vb_compress_folder(_vb_full_path(folder), include_self, net_core)
    if not net_core and not all(name.isascii() for name, _ in entries):
        _unresolved_vb_expr("CompressFiles: non-ASCII entry name in the ANSI code page (Legacy project)")
    duplicate = next((name for name, count in Counter(n for n, _ in entries).items() if count > 1), None)
    if duplicate is not None:
        raise ValueError(f"CompressFiles: duplicate entry '{duplicate}' (CompressionException in UiPath)")
    with zipfile.ZipFile(archive, "w", zipfile.ZIP_DEFLATED, compresslevel=5) as zf:
        for name, path in entries:
            zf.write(path, name)


def _vb_compress_folder(root: str, include_self: bool, net_core: bool) -> "list[tuple[str, str]]":
    # ZipNamesForDirectoryService.GetContent: EnumerateFiles と EnumerateDirectories(AllDirectories)。.NET 6+ は Queue で幅優先、
    # .NET Framework は子のフォルダーを順を保って先頭に積む深さ優先(FileSystemEnumerableIterator)。フォルダーは親を調べた順に返る
    import os
    from collections import deque

    prefix = _vb_path_filename(root) + "/" if include_self else ""
    files, dirs, empty = [], [], set()
    pending = deque([root])
    while pending:
        current = pending.popleft()
        with os.scandir(current) as scan:
            children = list(scan)
        if not children and current != root:
            empty.add(current)
        subdirs = [c.path for c in children if c.is_dir()]
        files += [c.path for c in children if not c.is_dir()]
        dirs += subdirs
        if net_core:
            pending.extend(subdirs)
        else:
            pending.extendleft(reversed(subdirs))
    skip = len(root.rstrip(os.sep)) + 1
    entries = [(prefix + p[skip:].replace(os.sep, "/"), p) for p in files]
    entries += [(prefix + p[skip:].replace(os.sep, "/") + "/", p) for p in dirs if p in empty]
    return entries or ([(prefix, root)] if prefix else [])


def _vb_extract_check_path(path: Any):
    # ExtractBuilder.EnsureValidPath: \ で区切った 2 つ目からに Path.GetInvalidFileNameChars(Windows)があれば例外
    bad = set('"<>|:*?\\/') | {chr(i) for i in range(32)}
    if "\0" in path or any(part.strip() and bad & set(part) for part in path.split("\\")[1:]):
        raise ValueError(f"ExtractFiles: invalid file name '{path}'")


def _vb_extract_target(archive: Any, folder: Any, name: str) -> str:
    # UiPath は FileShare.Read で開いたアーカイブ自身への File.Create で共有違反になる。Windows の open は上書きして消すので止める
    import os

    path = os.path.join(folder, name)
    same = os.path.normcase(os.path.abspath(path)) == os.path.normcase(os.path.abspath(archive))
    if same or (os.path.exists(path) and os.path.samefile(path, archive)):
        raise PermissionError(f"ExtractFiles: '{path}' is the archive being extracted")
    return path


def _vb_gunzip(archive: Any, path: str):
    # GZipExtractor。メンバーが 1 つで後ろに何も無い形だけ(複数のメンバー・後ろの 0 埋めは SharpZipLib と比べていない)
    import zlib

    d = zlib.decompressobj(31)
    with open(archive, "rb") as src, open(path, "wb") as dst:
        while not d.eof and (chunk := src.read(65536)):
            dst.write(d.decompress(chunk))
        rest = d.unused_data + src.read()
    if not d.eof:  # 壊れた入力。UiPath も例外になる(Catch で受けられる例外にする)
        raise EOFError(f"ExtractFiles: '{archive}' is a truncated gzip file")
    if rest:
        _unresolved_vb_expr("ExtractFiles: gzip with several members or trailing data")


def _vb_zip_entry_name(info: Any, utf8_names: bool) -> str:
    # SharpZipLib の ZipEntry の名前。展開できると確かめた形(外へ出ない名前、DOS の属性・版・圧縮方式)だけ通す。
    # orig_filename: 3.12+ の filename は Unicode Path(0x7075)で差し替わり、NUL の前で切られる(SharpZipLib はどちらもしない)
    name = info.orig_filename
    if not info.flag_bits & 0x800 and not name.isascii():
        if not utf8_names:
            _unresolved_vb_expr("ExtractFiles: non-ASCII entry name in the ANSI code page (Legacy project)")
        try:
            name = name.encode("cp437").decode("utf-8")
        except UnicodeDecodeError:  # .NET は不正な列を U+FFFD にする
            _unresolved_vb_expr("ExtractFiles: entry name that is not valid UTF-8")
    if not name:
        return name
    if name[0] in "/\\" or ":" in name or "\0" in name or ".." in name.replace("\\", "/").split("/"):
        _unresolved_vb_expr(f"ExtractFiles: entry name {name!r} outside the destination folder")
    dos_attrs = info.external_attr & 0x18 if info.create_system in (0, 11) else 0
    confirmed = info.extract_version in (0, 10, 11, 20, 45) and info.reserved == 0 and info.compress_type in (0, 8)
    if (dos_attrs and name[-1] not in "/\\") or not confirmed:
        _unresolved_vb_expr(f"ExtractFiles: entry {name!r} with DOS attributes, version or method not confirmed")
    return name


def _vb_path_stem(path: Any):
    # Path.GetFileNameWithoutExtension: ファイル名の最後の . より前
    name = _vb_path_filename(path)
    if name is None:
        return None
    i = name.rfind(".")
    return name if i < 0 else name[:i]


def _vb_path_filename(path: Any) -> Any:
    import ntpath

    if path is None:
        return None
    if path.startswith("\\??\\") or (path[1:2] == ":" and not (path[:1].isascii() and path[:1].isalpha())):
        _unresolved_vb_expr(
            "Path.GetFileName of a path whose root ntpath reads differently"
        )  # .NET のドライブは A〜Z だけ
    return ntpath.basename(path)


def _vb_path_ext(path: Any, info: Any = False):
    # Path.GetExtension(末尾の . は空)。info は FileInfo.Extension(: でも止まり、末尾の . もそのまま)
    if path is None:
        return None
    for i in range(len(path) - 1, -1, -1):
        ch = path[i]
        if ch == ".":
            return path[i:] if info or i != len(path) - 1 else ""
        if ch in "\\/" or (info and ch == ":"):
            break
    return ""


def _vb_path_dirname(path: Any):
    # .NET(Windows)の Path.GetDirectoryName。区切りを \\ にそろえ、続く区切りを 1 つにし、
    # ルートなら Nothing(実機 run 47)
    import ntpath
    import re

    if path is None or path == "":
        return None
    if path.startswith(("\\\\?\\", "\\\\.\\", "//?/", "//./")) or re.match(r"[\\/]{3}", path):
        _unresolved_vb_expr("Path.GetDirectoryName of a device path")
    p = path.replace("/", "\\")
    head = "\\\\" if p.startswith("\\\\") else ""
    p = head + re.sub(r"\\{2,}", r"\\", p[len(head) :])
    root = len(ntpath.splitdrive(p)[0])
    if not head and p[root : root + 1] == "\\":
        root += 1
    end = len(p)
    if end <= root:
        return None
    end -= 1
    while end > root and p[end] != "\\":
        end -= 1
    return p[:end]


def _vb_full_path(path: Any) -> str:
    import os

    if path is None:
        raise TypeError("Path.GetFullPath of Nothing (ArgumentNullException in .NET)")
    if path == "":
        raise ValueError("The path is empty (ArgumentException in .NET)")
    if os.name == "nt":  # .NET と同じ GetFullPathNameW(末尾の区切りを残し、末尾の . と空白を消す。実機 run 47)
        import nt

        return nt._getfullpathname(path)  # pyright: ignore[reportAttributeAccessIssue]  # 型の定義に無い
    full = os.path.abspath(path)  # .NET の Unix 版と同じく、末尾の区切りは残す
    return full + os.sep if path.endswith("/") and not full.endswith(os.sep) else full


# 以下は `--layout package` の生成コードを読みやすくする呼び出し(1 ファイルの出力は使わない)
def _vb_dt_from_rows(rows: Any) -> "list[dict[str, Any]]":
    """Read Range(AddHeaders): シートの行(openpyxl の値のタプル)の 1 行目を列の名前にした辞書行。"""
    rows = list(rows)
    # 知見424: 辞書行は同じ見出しの列をまとめ、UiPath は文字列にした列名の重複で例外
    if rows and (len(set(rows[0])) != len(rows[0]) or len(set(map(str, rows[0]))) != len(rows[0])):
        _unresolved_vb_expr("Read Range duplicate column names")
    # 知見426: UiPath は空の見出しを Column1… と名付けるが、A1 から読むこちらは使われた範囲の外の列と区別できない
    if rows and any(h is None or h == "" for h in rows[0]):
        _unresolved_vb_expr("Read Range empty column name")
    return [dict(zip(rows[0], r, strict=False)) for r in rows[1:]] if rows else []


def _vb_dt_merge(destination: Any, source: Any) -> None:
    """知見236: DataTable.Merge。行は値のコピー(辞書行は浅いコピー、リストの行はリストのコピー)。
    .NET は列を合わせて無い値を DBNull で埋める。辞書行は行ごとの列のままなので、列(並びも)が違えば止める(知見487)。"""
    if destination and source and (
        isinstance(destination[0], dict) != isinstance(source[0], dict)
        or (isinstance(source[0], dict) and list(destination[0]) != list(source[0]))
    ):
        raise NotImplementedError("Merge Data Table of tables with different columns")
    if source and isinstance(source[0], dict):
        destination.extend(dict(r) for r in source)
    else:
        destination.extend(list(r) for r in source)


# DataTable の行の数(`dt.Rows.Count`)
def _vb_count(table: Any) -> int:
    return _vb_dt_count(table, "Rows")


# VB の比較の演算子 =・<>・<・<=・>・>=(`_vb_cmp` で型を揃えてから比べる)
def _vb_eq(a: Any, b: Any) -> bool:
    a, b = _vb_cmp(a, b)
    return a == b


def _vb_ne(a: Any, b: Any) -> bool:
    a, b = _vb_cmp(a, b)
    return a != b


def _vb_lt(a: Any, b: Any) -> bool:
    a, b = _vb_cmp(a, b)
    return a < b


def _vb_le(a: Any, b: Any) -> bool:
    a, b = _vb_cmp(a, b)
    return a <= b


def _vb_gt(a: Any, b: Any) -> bool:
    a, b = _vb_cmp(a, b)
    return a > b


def _vb_ge(a: Any, b: Any) -> bool:
    a, b = _vb_cmp(a, b)
    return a >= b


# VB の Not(Boolean は論理の否定、数は整数のビット反転)
def _vb_not(x: Any) -> Any:
    return (not x) if isinstance(x, bool) else ~round(_vb_num(x))


def _vb_python_scope(path):
    import os
    import sys
    from contextlib import contextmanager

    @contextmanager
    def session():
        if path and not os.path.isdir(path):
            raise FileNotFoundError(path)
        names = {}
        try:
            yield names
        finally:
            for name in names.values():
                sys.modules.pop(name, None)

    return session()


def _vb_python_call(function, *args):
    try:
        return function(*args)
    except Exception:
        raise
    except BaseException as e:  # pythonnet は SystemExit なども PythonException にし、活動が InvalidOperationException に包む
        if type(e).__name__ == "UnresolvedVbExpression" or isinstance(e, KeyboardInterrupt):
            raise
        raise RuntimeError(f"Python raised {type(e).__name__}") from e


def _vb_python_load(names, script_file, code):
    import codecs
    import ctypes
    import os
    import uuid
    from pathlib import Path

    if not script_file and not code:
        raise ValueError("LoadScript requires ScriptFile or Code")
    if script_file and not os.path.isfile(script_file):
        raise FileNotFoundError(script_file)
    if not code:
        data = Path(script_file).read_bytes()
        encoding = "utf-8-sig"
        if data.startswith((codecs.BOM_UTF32_LE, codecs.BOM_UTF32_BE)):
            encoding = "utf-32"
        elif data.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
            encoding = "utf-16"
        code = data.decode(encoding, errors="replace")
    if not code.isascii():  # Py_CompileString の引数は ANSI のコードページで渡る(知見480)
        _unresolved_vb_expr("Python LoadScript with non-ASCII source (passed in the ANSI code page)")
    compiled = compile(code, "none", "exec", dont_inherit=True)
    if code not in names:
        names[code] = str(uuid.uuid4())
    execute = ctypes.pythonapi.PyImport_ExecCodeModule
    execute.restype = ctypes.py_object
    execute.argtypes = [ctypes.c_char_p, ctypes.py_object]
    return _vb_python_call(execute, names[code].encode("ascii"), compiled)


def _vb_python_invoke(instance, name, args):
    if instance is None:
        _unresolved_vb_expr("Python InvokeMethod requires Instance")
    if not name:
        raise ValueError("Python InvokeMethod requires Name")
    if any(arg is not None and type(arg) not in (str, bool, int, float) for arg in args):
        _unresolved_vb_expr("Unsupported Python InvokeMethod argument")
    if any(isinstance(arg, str) and any(ord(c) > 0xFFFF for c in arg) for arg in args):  # pythonnet は UCS-2 で渡す
        _unresolved_vb_expr("Python InvokeMethod with a string outside the BMP")
    return _vb_python_call(getattr(instance, name), *args)


def _vb_python_string(value):
    if value is not None and type(value) is not str:
        raise ValueError("Python GetObject requires a string or None")
    return value


# 公開の名前(生成コードは `from pad2py_runtime import vb` で `vb.<名前>` と使う)
nothing = _vb_nothing
is_nothing = _vb_is_nothing
not_passed = _vb_not_passed
DataRow = _vb_DataRow
DataTable = _vb_DataTable
todo = _vb_todo
cdbl = _vb_cdbl
net_int_parse = _net_int_parse
net_to_int32 = _net_to_int32
net_to_boolean = _net_to_boolean
cstr_date = _vb_cstr_date
cstr_timespan = _vb_cstr_timespan
cstr_not_convertible = _vb_cstr_not_convertible
cstr_double = _vb_cstr_double
cstr = _vb_cstr
dt_count = _vb_dt_count
timespan_total = _vb_timespan_total
output_data_table = _vb_output_data_table
s2f = _vb_s2f
from_bool = _vb_from_bool
arith_operand = _vb_arith_operand
cmp_nothing = _vb_cmp_nothing
cmp_s2d = _vb_cmp_s2d
cmp_dates = _vb_cmp_dates
cmp = _vb_cmp
add = _vb_add
num = _vb_num
timespan_div = _vb_timespan_div
div = _vb_div
mod = _vb_mod
and_ = _vb_and
or_ = _vb_or
xor = _vb_xor
cbool = _vb_bool
VbUnconverted = _VbUnconverted
VbException = _VbException
exception_type_name = _vb_exception_type_name
random_next = _vb_random_next
math_floor = _vb_math_floor
math_round = _vb_math_round
unresolved_vb_expr = _unresolved_vb_expr
pywinauto_set_toggle_state = _pywinauto_set_toggle_state
Win32Credential = _Win32Credential
XAttribute = _XAttribute
pywinauto_type_keys_escape = _pywinauto_type_keys_escape
pptx_delete_slide = _pptx_delete_slide
word_replace_picture = _word_replace_picture
log_fields_suffix = _log_fields_suffix
timespan_format = _vb_timespan_format
TimeSpan = _TimeSpan
Timer = _Timer
ImapMailMessage = _ImapMailMessage
imap_quote = _imap_quote
imap_connect = _imap_connect
imap_uid_move = _imap_uid_move
imap_move_message = _imap_move_message
outlook_find_folder = _outlook_find_folder
ui_input_dialog = _ui_input_dialog
ui_input_int32 = _ui_input_int32
auto_rename_path = _auto_rename_path
equals = _vb_equals
trim = _vb_trim
trim_end = _vb_trim_end
trim_start = _vb_trim_start
case = _vb_case
re_args = _vb_re_args
re_syntax = _vb_re_syntax
re_classes = _vb_re_classes
re_pattern_check = _vb_re_pattern_check
re_ignorecase = _vb_re_ignorecase
case_char_safe = _vb_case_char_safe
to_datetime = _vb_to_datetime
add_days = _vb_add_days
array_index = _vb_array_index
dt_row = _vb_dt_row
dt_element_at = _vb_dt_element_at
dt_rows = _vb_dt_rows
dt_clone = _vb_dt_clone
split = _vb_split
strings_split = _vb_strings_split
char_array = _vb_char_array
scalar = _vb_scalar
distinct = _vb_distinct
first = _vb_first
sum_double = _vb_sum_double
element_at = _vb_element_at
last = _vb_last
substring = _vb_substring
str_remove = _vb_str_remove
str_replace = _vb_str_replace
str_pad = _vb_str_pad
str_insert = _vb_str_insert
str_range = _vb_str_range
str_chars = _vb_str_chars
str_len = _vb_str_len
regex_matches = _vb_regex_matches
regex_replace = _vb_regex_replace
regex_ismatch = _vb_regex_ismatch
regex_match = _vb_regex_match
regex_replacement = _vb_regex_replacement
net_char_is = _net_char_is
dt_add_row = _vb_dt_add_row
intdiv = _vb_intdiv
net_to_double = _net_to_double
ui_string_is_numeric = _ui_string_is_numeric
timespan_from = _vb_timespan_from
num_format = _vb_num_format
str_search = _vb_str_search
str_search_char_safe = _vb_str_search_char_safe
dt_cell = _vb_dt_cell
dt_column = _vb_dt_column
dt_for_each = _vb_dt_for_each
dt_remove_row = _vb_dt_remove_row
dt_select = _vb_dt_select
dt_filter = _vb_dt_filter
string_format = _vb_string_format
fmt_item = _vb_fmt_item
parse_exact = _vb_parse_exact
net_fi = _net_fi
net_file_length = _net_file_length
net_file_info = _net_file_info
walk = _vb_walk
folders = _vb_folders
sort_by_name = _vb_sort_by_name
extract_files = _vb_extract_files
compress_files = _vb_compress_files
compress_folder = _vb_compress_folder
extract_check_path = _vb_extract_check_path
extract_target = _vb_extract_target
gunzip = _vb_gunzip
zip_entry_name = _vb_zip_entry_name
path_stem = _vb_path_stem
path_filename = _vb_path_filename
path_ext = _vb_path_ext
path_dirname = _vb_path_dirname
full_path = _vb_full_path
dt_from_rows = _vb_dt_from_rows
dt_merge = _vb_dt_merge
count = _vb_count
eq = _vb_eq
ne = _vb_ne
lt = _vb_lt
le = _vb_le
gt = _vb_gt
ge = _vb_ge
not_ = _vb_not
python_scope = _vb_python_scope
python_call = _vb_python_call
python_load = _vb_python_load
python_invoke = _vb_python_invoke
python_string = _vb_python_string
