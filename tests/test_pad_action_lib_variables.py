"""`pad_action_lib.variables_actions`の単体テスト。"""
from __future__ import annotations

from decimal import Decimal

import pytest

from truestep_actions import variables_actions as va


def test_truncate_number_integer_and_decimal_part() -> None:
    assert va.truncate_number(3.7, "GetIntegerPart") == 3
    assert va.truncate_number(3.7, "GetDecimalPart") == pytest.approx(0.7)


def test_truncate_number_round_at_nth_digit() -> None:
    assert va.truncate_number(3.14159, "RoundAtNthDecimalDigits", decimal_digits=2) == 3.14


def test_generate_random_number_without_duplicates_is_unique() -> None:
    result = va.generate_random_number(1, 5, count=5, allow_duplicates=False)
    assert sorted(result) == [1, 2, 3, 4, 5]


def test_generate_random_number_without_duplicates_raises_when_count_too_large() -> None:
    with pytest.raises(ValueError):
        va.generate_random_number(1, 3, count=5, allow_duplicates=False)


def test_increase_decrease_variable() -> None:
    assert va.increase_variable(5, 2) == 7
    assert va.decrease_variable(5, 2) == 3


def test_add_item_to_list_mutates_in_place() -> None:
    items = [1, 2]
    va.add_item_to_list(items, 3)
    assert items == [1, 2, 3]


def test_remove_item_from_list_by_index_and_value() -> None:
    items = ["a", "b", "c"]
    va.remove_item_from_list_by_index(items, 1)
    assert items == ["a", "c"]
    va.remove_item_from_list_by_value(items, "a")
    assert items == ["c"]


def test_remove_item_from_list_by_value_all_occurrences() -> None:
    # design/dsl_format_findings.md 知見135(実機確認済み): `all_occurrences=False`(既定)は
    # 最初の1件だけ削除、`True`は一致する全要素を削除する。
    items = ["a", "b", "a", "c"]
    va.remove_item_from_list_by_value(items, "a")
    assert items == ["b", "a", "c"]

    items2 = ["a", "b", "a", "c"]
    va.remove_item_from_list_by_value(items2, "a", all_occurrences=True)
    assert items2 == ["b", "c"]


def test_clear_reverse_shuffle_list() -> None:
    items = [1, 2, 3]
    va.reverse_list(items)
    assert items == [3, 2, 1]
    va.clear_list(items)
    assert items == []


def test_shuffle_list_uses_injected_rng() -> None:
    items = [1, 2, 3]

    class FixedRng:
        def shuffle(self, seq: list) -> None:
            seq.reverse()

    va.shuffle_list(items, rng=FixedRng())
    assert items == [3, 2, 1]


def test_merge_lists_extends_target() -> None:
    target = [1, 2]
    va.merge_lists(target, [3, 4])
    assert target == [1, 2, 3, 4]


def test_subtract_lists_is_case_sensitive_for_strings() -> None:
    # design/dsl_format_findings.md 知見85(実機確認済み): PADのComparisonCalculator.Compare
    # は文字列の大文字小文字を区別する(SubtractListsは一致する要素だけを取り除く)。
    assert va.subtract_lists(["Apple"], ["apple"]) == ["Apple"]


def test_subtract_lists_coerces_numeric_string_and_number_as_equal() -> None:
    # design/dsl_format_findings.md 知見85(実機確認済み): 数値を表す文字列と数値は
    # 型をまたいで等価と判定される(SubtractListsが一致とみなして取り除く)。
    assert va.subtract_lists(["1"], [1]) == []


def test_find_common_list_items_is_case_sensitive_for_strings() -> None:
    assert va.find_common_list_items(["Apple"], ["apple"]) == []


def test_find_common_list_items_coerces_numeric_string_and_number_as_equal() -> None:
    assert va.find_common_list_items(["1"], [1]) == ["1"]


def test_remove_duplicate_items_ignore_case_only_for_all_string_lists() -> None:
    items = ["a", "A", "b"]
    va.remove_duplicate_items_from_list(items, ignore_case=True)
    assert items == ["a", "b"]

    mixed = ["a", "A", 1, 1]
    va.remove_duplicate_items_from_list(mixed, ignore_case=True)
    # 文字列以外が混在する場合、IgnoreCaseは黙って無視される。
    assert mixed == ["a", "A", 1]


def test_sort_list_orders_strings_like_pad() -> None:
    # 知見215(実機): 記号<数字<英字、大文字小文字を区別せず、同じなら小文字が先。
    items = ["b", "A", "a", "B", "10", "9", "Z", "_", "e"]
    va.sort_list(items)
    assert items == ["_", "10", "9", "a", "A", "b", "B", "e", "Z"]
    numbers = [10, 9, 100, 2.5]
    va.sort_list(numbers)
    assert numbers == [2.5, 9, 10, 100]
    # 知見217(実機): `-`と`'`は無視、同じなら無いほうが先、`'`が`-`より先。
    items = ["b", "a-c", "ab", "a b", "a'c", "aa", "a_c", "-b", "ac", "a.c", "co-op", "coop", "cop"]
    va.sort_list(items)
    assert items == ["a b", "a.c", "a_c", "aa", "ab", "ac", "a'c", "a-c", "b", "-b", "coop", "co-op", "cop"]


def test_sort_list_by_properties() -> None:
    items = [{"age": 30, "name": "b"}, {"age": 20, "name": "a"}]
    va.sort_list(items, keys=["age"])
    assert [i["name"] for i in items] == ["a", "b"]


def test_sort_list_by_properties_with_independent_directions() -> None:
    # design/dsl_format_findings.md 知見133・134(VM上で実機の`SortListBase.Execute()`を
    # `CustomObject`で直接呼び出して確認済み): age昇順・name降順の2キーソート。
    # age=25が2件(Carol/Alice)あり、name降順で同順位内はCarolがAliceより先に来る。
    items = [
        {"name": "Bob", "age": 30},
        {"name": "Alice", "age": 25},
        {"name": "Carol", "age": 25},
    ]
    va.sort_list(items, keys=["age", "name"], key_descending=[False, True])
    assert [i["name"] for i in items] == ["Carol", "Alice", "Bob"]


def test_create_new_datatable_is_a_copy() -> None:
    source = [{"a": 1}]
    copy = va.create_new_datatable(source)
    copy[0]["a"] = 2
    assert source[0]["a"] == 1


def test_add_delete_modify_row() -> None:
    table: va.DataTable = [{"a": 1, "b": 2}]
    va.add_row_to_datatable(table, {"a": 3, "b": 4})
    assert table == [{"a": 1, "b": 2}, {"a": 3, "b": 4}]
    va.modify_datatable_item(table, 0, "a", 99)
    assert table[0]["a"] == 99
    va.delete_row_from_datatable(table, 0)
    assert table == [{"a": 3, "b": 4}]


def test_modify_datatable_item_accepts_numeric_column_index() -> None:
    # design/dsl_format_findings.md 知見133(実機確認済み): 列インデックスは0始まり。
    table: va.DataTable = [{"a": 1, "b": 2}]
    va.modify_datatable_item(table, 0, "1", 99)
    assert table == [{"a": 1, "b": 99}]


def test_insert_row_to_datatable() -> None:
    # design/dsl_format_findings.md 知見135(実機確認済み): `list.insert()`と同じ
    # 「指定位置の前に挿入」セマンティクス。
    table: va.DataTable = [{"a": 1}, {"a": 3}]
    va.insert_row_to_datatable(table, {"a": 2}, 1)
    assert table == [{"a": 1}, {"a": 2}, {"a": 3}]

    table2: va.DataTable = [{"a": 1, "b": 2}]
    va.insert_row_to_datatable(table2, [3, 4], 0)
    assert table2 == [{"a": 3, "b": 4}, {"a": 1, "b": 2}]


def test_insert_column_to_datatable() -> None:
    # design/dsl_format_findings.md 知見135(実機確認済み): 指定位置の前に列を挿入、
    # 既存行は既定値""で埋まる。
    table: va.DataTable = [{"a": 1, "b": 2}]
    va.insert_column_to_datatable(table, "new", 1)
    assert table == [{"a": 1, "new": "", "b": 2}]


def test_delete_column_from_datatable_by_numeric_index() -> None:
    table: va.DataTable = [{"a": 1, "b": 2, "c": 3}]
    va.delete_column_from_datatable(table, 1)
    assert table == [{"a": 1, "c": 3}]


def test_modify_datatable_item_numeric_column_index_out_of_range_raises() -> None:
    table: va.DataTable = [{"a": 1, "b": 2}]
    with pytest.raises(ValueError, match="out of range"):
        va.modify_datatable_item(table, 0, "5", 99)


def test_add_row_to_datatable_with_list_zips_positionally_against_existing_columns() -> None:
    # design/dsl_format_findings.md 知見124(decompile確認済み): PADの実際の
    # AddRowToDataTable.RowToAddはList<object>(DataRow.ItemArray = RowToAdd.ToArray()、
    # 辞書ではなく列順序による位置対応)——このため以前はdict(row)が直接クラッシュ
    # していた潜在バグを修正した。テーブルに既存の行が1件以上あれば、その列順序
    # (columns_of())と位置で対応付けて追加できる。
    table: va.DataTable = [{"a": 1, "b": 2}]
    va.add_row_to_datatable(table, [3, 4])
    assert table == [{"a": 1, "b": 2}, {"a": 3, "b": 4}]


def test_add_row_to_datatable_with_list_on_empty_table_raises_clear_error() -> None:
    # 通常の空listは列名を保持できない。
    with pytest.raises(ValueError, match="no rows yet"):
        va.add_row_to_datatable([], [1, 2])


def test_add_row_to_datatable_with_list_wrong_length_raises() -> None:
    table: va.DataTable = [{"a": 1, "b": 2}]
    with pytest.raises(ValueError, match="3 values but table has 2 columns"):
        va.add_row_to_datatable(table, [3, 4, 5])


def test_find_and_replace_in_datatable_everywhere_returns_matches_and_mutates_table() -> None:
    # design/dsl_format_findings.md 知見176: SearchMode=FindAndReplace側も
    # find_item_in_datatable_everywhereと同じ(行,列)マッチ位置の出力契約を持つ。
    table = [{"a": "hello", "b": "world"}]
    matches = va.find_and_replace_in_datatable_everywhere(table, "hello", "HI")
    assert matches == [(0, 0)]
    assert table[0]["a"] == "HI"


def test_find_and_replace_in_datatable_everywhere_case_insensitive_preserves_replacement() -> None:
    table = [{"a": "Hello world"}]
    va.find_and_replace_in_datatable_everywhere(table, "hello", "HI", match_case=False)
    assert table[0]["a"] == "HI world"


def test_find_and_replace_in_datatable_everywhere_match_case_true_is_case_sensitive() -> None:
    table = [{"a": "Hello world"}]
    matches = va.find_and_replace_in_datatable_everywhere(table, "hello", "HI", match_case=True)
    assert matches == []
    assert table[0]["a"] == "Hello world"


def test_find_and_replace_in_datatable_everywhere_entire_cell_contents() -> None:
    table = [{"a": "apple", "b": "apple"}]
    va.find_and_replace_in_datatable_everywhere(table, "apple", "banana", match_entire_cell_contents=True)
    assert table == [{"a": "banana", "b": "banana"}]


def test_find_and_replace_in_datatable_everywhere_use_regex_is_case_sensitive() -> None:
    # design/dsl_format_findings.md 知見176(decompile確認済みの修正): regex系セレクタは
    # MatchCaseがHiddenかつネイティブのRegexもIgnoreCase無しでコンパイルされるため、常に
    # 大文字小文字を区別する(match_case引数の値に関わらず)。
    table = [{"a": "order-123"}, {"a": "ORDER-456"}]
    matches = va.find_and_replace_in_datatable_everywhere(table, r"order-\d+", "MATCHED", use_regex=True)
    assert matches == [(0, 0)]
    assert table == [{"a": "MATCHED"}, {"a": "ORDER-456"}]


def test_find_and_replace_in_datatable_everywhere_substring_preserves_int_type() -> None:
    # design/dsl_format_findings.md 知見183(decompile確認済み): `TryReplaceCellContent()`が
    # 置換後の文字列を元のセルの型(`int`)へ変換し直す——部分文字列置換の場合。
    table = [{"a": 100}]
    matches = va.find_and_replace_in_datatable_everywhere(table, "100", "200")
    assert matches == [(0, 0)]
    assert table == [{"a": 200}]
    assert isinstance(table[0]["a"], int)


def test_find_and_replace_in_datatable_everywhere_regex_preserves_float_type() -> None:
    table = [{"a": 12.5}]
    matches = va.find_and_replace_in_datatable_everywhere(table, r"12\.5", "99.75", use_regex=True)
    assert matches == [(0, 0)]
    assert table == [{"a": 99.75}]
    assert isinstance(table[0]["a"], float)


def test_find_and_replace_in_datatable_everywhere_entire_cell_contents_does_not_preserve_type() -> None:
    # decompile確認済みの非対称性: `MatchEntireCellContents`は型変換を経由せず常に文字列になる。
    table = [{"a": 100}]
    va.find_and_replace_in_datatable_everywhere(table, "100", "200", match_entire_cell_contents=True)
    assert table == [{"a": "200"}]
    assert isinstance(table[0]["a"], str)


def test_find_and_replace_in_datatable_everywhere_all_matches_false_stops_at_first() -> None:
    table = [{"a": "x", "b": "x"}, {"a": "x", "b": "x"}]
    matches = va.find_and_replace_in_datatable_everywhere(table, "x", "y", all_matches=False)
    assert matches == [(0, 0)]
    assert table == [{"a": "y", "b": "x"}, {"a": "x", "b": "x"}]


def test_find_and_replace_in_datatable_everywhere_column_scoped() -> None:
    table = [{"a": "x", "b": "x"}, {"a": "y", "b": "x"}]
    matches = va.find_and_replace_in_datatable_everywhere(table, "x", "z", column="b")
    assert matches == [(0, 1), (1, 1)]
    assert table == [{"a": "x", "b": "z"}, {"a": "y", "b": "z"}]


def test_find_item_in_datatable_everywhere_use_regex_is_case_sensitive() -> None:
    # design/dsl_format_findings.md 知見176(decompile確認済みの修正): Find系のregexも
    # 同じ理由で常に大文字小文字を区別する——`_cell_matches()`の既存バグ修正。
    table = [{"a": "order-123"}, {"a": "ORDER-456"}]
    assert va.find_item_in_datatable_everywhere(table, r"order-\d+", use_regex=True) == [(0, 0)]


def test_find_item_in_datatable_everywhere_returns_row_col_pairs() -> None:
    # design/dsl_format_findings.md 知見89で実機確認済みの出力契約。
    table = [{"a": "apple", "b": "banana"}, {"a": "Apple", "b": "cherry"}]
    assert va.find_item_in_datatable_everywhere(table, "apple") == [(0, 0), (1, 0)]


def test_find_item_in_datatable_everywhere_all_matches_false_stops_at_first() -> None:
    table = [{"a": "apple", "b": "banana"}, {"a": "Apple", "b": "cherry"}]
    assert va.find_item_in_datatable_everywhere(table, "apple", all_matches=False) == [(0, 0)]


def test_find_item_in_datatable_everywhere_entire_cell_contents() -> None:
    table = [{"a": "apple", "b": "banana"}, {"a": "Apple", "b": "cherry"}]
    assert va.find_item_in_datatable_everywhere(
        table, "apple", match_entire_cell_contents=True
    ) == [(0, 0), (1, 0)]


def test_find_item_in_datatable_everywhere_no_match_returns_empty() -> None:
    table = [{"a": "apple", "b": "banana"}]
    assert va.find_item_in_datatable_everywhere(table, "zzz_nomatch") == []


def test_find_item_in_datatable_everywhere_use_regex() -> None:
    # design/dsl_format_findings.md 知見123(decompile確認済み、実機未確認):
    # FindOrReplaceInDataTableの兄弟セレクタFindItemInDataTableWithRegexEverywhere。
    table = [{"a": "order-123", "b": "no digits here"}]
    assert va.find_item_in_datatable_everywhere(table, r"\d+", use_regex=True) == [(0, 0)]


def test_find_item_in_datatable_everywhere_column_scoped() -> None:
    # design/dsl_format_findings.md 知見123の追記: 兄弟セレクタ
    # FindItemInDataTableByColumnIndex(この層では列名のみ対応)。
    table = [{"a": "x", "b": "x"}, {"a": "y", "b": "x"}]
    assert va.find_item_in_datatable_everywhere(table, "x", column="b") == [(0, 1), (1, 1)]


def test_delete_empty_and_duplicate_rows() -> None:
    table = [{"a": "", "b": ""}, {"a": "1", "b": "2"}, {"a": "1", "b": "2"}]
    va.delete_empty_rows_from_datatable(table)
    assert len(table) == 2
    va.delete_duplicate_rows_from_datatable(table)
    assert len(table) == 1


def test_add_and_delete_column() -> None:
    table = [{"a": 1}]
    va.add_column_to_datatable(table, "b", default_value=0)
    assert table == [{"a": 1, "b": 0}]
    va.delete_column_from_datatable(table, "a")
    assert table == [{"b": 0}]


def test_sort_datatable() -> None:
    table = [{"a": 2}, {"a": 1}]
    va.sort_datatable(table, "a")
    assert [r["a"] for r in table] == [1, 2]


def test_sort_datatable_orders_strings_like_pad() -> None:
    # 知見216(実機): 昇順 `_,10,9,a,A,b,B`、降順はその逆。
    values = ["b", "A", "a", "10", "9", "_", "B"]
    table = [{"k": v} for v in values]
    va.sort_datatable(table, "k")
    assert [r["k"] for r in table] == ["_", "10", "9", "a", "A", "b", "B"]
    va.sort_datatable(table, "k", descending=True)
    assert [r["k"] for r in table] == ["B", "b", "A", "a", "9", "10", "_"]
    # 知見218(実機): 大文字小文字が記号より先、記号は位置が後ろのほうが先。
    for items in (["ab-c", "a-bc", "abc", "Ac", "a-c", "ac", "A-c", "a'bc", "ab'c"],
                  ["ab'c", "a'bc", "A-c", "ac", "a-c", "Ac", "abc", "a-bc", "ab-c"]):
        va.sort_list(items)
        assert items == ["abc", "ab'c", "ab-c", "a'bc", "a-bc", "ac", "a-c", "Ac", "A-c"]
    # 知見217(実機): 降順でも同じキーの行は元の順のまま。
    table = [{"k": k, "n": n} for k, n in zip("abababca", "12345678")]
    va.sort_datatable(table, "k", descending=True)
    assert [r["k"] + r["n"] for r in table] == ["c7", "b2", "b4", "b6", "a1", "a3", "a5", "a8"]


def test_subtract_lists_compares_two_strings_as_text() -> None:
    # 知見216(実機): ['10','9','a','A'] - ['10.0','9'] は ['10','a','A']。
    assert va.subtract_lists(["10", "9", "a", "A"], ["10.0", "9"]) == ["10", "a", "A"]


def test_sort_datatable_by_column_index() -> None:
    # design/dsl_format_findings.md 知見133: `SortDataTable`の兄弟セレクタ
    # `SortWithColumnIndex`向け、列インデックスは0始まり。
    table = [{"a": "x", "b": 2}, {"a": "y", "b": 1}]
    va.sort_datatable(table, 1)
    assert [r["b"] for r in table] == [1, 2]


def test_merge_datatables() -> None:
    target = [{"a": 1}]
    va.merge_datatables(target, [{"a": 2}])
    assert target == [{"a": 1}, {"a": 2}]


def test_join_datatable_inner_equal_matches() -> None:
    # design/dsl_format_findings.md 知見91(実機確認済み)。
    t1 = [{"Name": "Alice", "Age": "30"}, {"Name": "Bob", "Age": "25"}]
    t2 = [{"Name": "Alice", "City": "NYC"}, {"Name": "Carol", "City": "LA"}]
    params = [{"COLUMN 1": "Name", "OPERATOR": "Equal", "COLUMN 2": "Name"}]
    assert va.join_datatable(t1, t2, params, join_operation="Inner") == [
        {"Name": "Alice", "Age": "30", "Name (2)": "Alice", "City": "NYC"},
    ]


def test_join_datatable_equal_does_not_cross_types() -> None:
    # 知見221(実機): k=['10','A',10]・j=['10.0','a','10',10]のInner EqualはPADで2行
    t1 = va.DataTable([{"k": "10"}, {"k": "A"}, {"k": 10}], ["k"])
    t2 = va.DataTable([{"j": "10.0"}, {"j": "a"}, {"j": "10"}, {"j": 10}], ["j"])
    joined = va.join_datatable(t1, t2, [{"COLUMN 1": "k", "OPERATOR": "Equal", "COLUMN 2": "j"}])
    assert [(r["k"], r["j"]) for r in joined] == [("10", "10"), (10, 10)]


@pytest.mark.parametrize(
    ("k", "j", "rows"),
    [(10, 10.0, 1), (True, 1, 0), (True, True, 1), (True, "True", 0), (Decimal("0.1"), 0.1, 1)],
)
def test_join_datatable_equal_bool_and_float(k: object, j: object, rows: int) -> None:
    # 知見222(実機): 一行ずつの表のInner Equalの行数。Decimalとfloatの0.1はPython側の表し方の差(PADはdecimalだけ)
    joined = va.join_datatable(
        va.DataTable([{"k": k}], ["k"]),
        va.DataTable([{"j": j}], ["j"]),
        [{"COLUMN 1": "k", "OPERATOR": "Equal", "COLUMN 2": "j"}],
    )
    assert len(joined) == rows


def test_join_datatable_left_pads_unmatched_first_rows_with_none() -> None:
    t1 = [{"Name": "Alice", "Age": "30"}, {"Name": "Bob", "Age": "25"}]
    t2 = [{"Name": "Alice", "City": "NYC"}, {"Name": "Carol", "City": "LA"}]
    params = [{"COLUMN 1": "Name", "OPERATOR": "Equal", "COLUMN 2": "Name"}]
    assert va.join_datatable(t1, t2, params, join_operation="Left") == [
        {"Name": "Alice", "Age": "30", "Name (2)": "Alice", "City": "NYC"},
        {"Name": "Bob", "Age": "25", "Name (2)": None, "City": None},
    ]


def test_join_datatable_full_also_includes_unmatched_second_rows() -> None:
    t1 = [{"Name": "Alice", "Age": "30"}, {"Name": "Bob", "Age": "25"}]
    t2 = [{"Name": "Alice", "City": "NYC"}, {"Name": "Carol", "City": "LA"}]
    params = [{"COLUMN 1": "Name", "OPERATOR": "Equal", "COLUMN 2": "Name"}]
    assert va.join_datatable(t1, t2, params, join_operation="Full") == [
        {"Name": "Alice", "Age": "30", "Name (2)": "Alice", "City": "NYC"},
        {"Name": "Bob", "Age": "25", "Name (2)": None, "City": None},
        {"Name": None, "Age": None, "Name (2)": "Carol", "City": "LA"},
    ]


def test_join_datatable_no_conditions_is_cartesian_product() -> None:
    # JoinDataTableActionはFilterDataTableと違い空条件での早期returnが無く、
    # all()が空リストに対してVacuous-Trueになる(PAD側の.All()と一致)ため直積になる。
    t1 = [{"a": 1}, {"a": 2}]
    t2 = [{"b": 10}]
    assert va.join_datatable(t1, t2, []) == [
        {"a": 1, "b": 10},
        {"a": 2, "b": 10},
    ]


def test_join_datatable_greater_than_compares_as_strings_not_numbers() -> None:
    # design/dsl_format_findings.md 知見97(実機確認済み): 順序比較演算子は数値文字列を
    # 数値に変換せず、そのまま辞書順で比較する——"9" GreaterThan "10"/"5"/"2"は全て真
    # になる("9">"1..."/"9">"5"/"9">"2"は辞書順でも真だが、"9">"10"は数値なら偽になる
    # はずなのに実機では真だったことから、数値変換していないと確定した)。
    t1 = [{"Value": "9"}]
    t2 = [{"Value": "5"}, {"Value": "10"}, {"Value": "2"}]
    params = [{"COLUMN 1": "Value", "OPERATOR": "GreaterThan", "COLUMN 2": "Value"}]
    result = va.join_datatable(t1, t2, params, join_operation="Inner")
    assert result == [
        {"Value": "9", "Value (2)": "5"},
        {"Value": "9", "Value (2)": "10"},
        {"Value": "9", "Value (2)": "2"},
    ]


def test_filter_datatable_no_conditions_returns_copy() -> None:
    # design/dsl_format_findings.md 知見90(実機確認済み): FilterParametersが空なら
    # FilterDataTableAction.Execute()自身がDataTable.Copy()を返す。
    table = [{"a": 1}]
    result = va.filter_datatable(table, [])
    assert result == table
    assert result is not table


def test_filter_datatable_equal_matches_same_type_values() -> None:
    table = [{"Name": "Alice", "Age": "30"}, {"Name": "Bob", "Age": "25"}, {"Name": "Carol", "Age": "30"}]
    conditions = [{"COLUMN": "Age", "OPERATOR": "Equal", "VALUE": "30", "RULE": "And"}]
    assert va.filter_datatable(table, conditions) == [
        {"Name": "Alice", "Age": "30"},
        {"Name": "Carol", "Age": "30"},
    ]


def test_filter_datatable_equal_type_mismatch_never_matches() -> None:
    # decompile済みソースの`flag`判定(列の実際の型とVALUEの型が食い違う場合、Equalは
    # 常に偽・NotEqualは常に真になる)を知見98で実機確認済み: ReadFieldsAsText: Falseで
    # 数値型(int)に変換した列を`Equal "30"`(文字列)でフィルタすると0件になった。
    table = [{"Age": 30}]
    conditions = [{"COLUMN": "Age", "OPERATOR": "Equal", "VALUE": "30", "RULE": "And"}]
    assert va.filter_datatable(table, conditions) == []


def test_filter_datatable_not_equal_type_mismatch_always_matches() -> None:
    # 知見107(実機確認済み): 上記の鏡像——型不一致時のNotEqualは常に真(行が残る)。
    table = [{"Age": 30}]
    conditions = [{"COLUMN": "Age", "OPERATOR": "NotEqual", "VALUE": "30", "RULE": "And"}]
    assert va.filter_datatable(table, conditions) == table


def test_filter_datatable_contains_matches_substring() -> None:
    table = [{"Name": "Alice"}, {"Name": "Bob"}, {"Name": "Carol"}]
    conditions = [{"COLUMN": "Name", "OPERATOR": "Contains", "VALUE": "ob", "RULE": "And"}]
    assert va.filter_datatable(table, conditions) == [{"Name": "Bob"}]


def test_filter_datatable_and_combines_consecutive_conditions() -> None:
    table = [{"Name": "Alice", "Age": "30"}, {"Name": "Bob", "Age": "25"}, {"Name": "Carol", "Age": "30"}]
    conditions = [
        {"COLUMN": "Age", "OPERATOR": "Equal", "VALUE": "30", "RULE": "And"},
        {"COLUMN": "Name", "OPERATOR": "Equal", "VALUE": "Carol", "RULE": "And"},
    ]
    assert va.filter_datatable(table, conditions) == [{"Name": "Carol", "Age": "30"}]


def test_filter_datatable_or_starts_a_new_and_group() -> None:
    # design/dsl_format_findings.md 知見99で実機確認済み: Age=30 OR Age=40の2条件
    # (単純なOR、グループ化無し)がAlice/Carolにマッチし、Bobが除外されることを確認。
    table = [{"Name": "Alice", "Age": "30"}, {"Name": "Bob", "Age": "25"}, {"Name": "Carol", "Age": "30"}]
    conditions = [
        {"COLUMN": "Name", "OPERATOR": "Equal", "VALUE": "Bob", "RULE": "And"},
        {"COLUMN": "Age", "OPERATOR": "Equal", "VALUE": "30", "RULE": "Or"},
    ]
    result = va.filter_datatable(table, conditions)
    assert result == [
        {"Name": "Alice", "Age": "30"},
        {"Name": "Bob", "Age": "25"},
        {"Name": "Carol", "Age": "30"},
    ]


def test_filter_datatable_match_case_false_ignores_case() -> None:
    table = [{"Name": "alice"}]
    conditions = [{"COLUMN": "Name", "OPERATOR": "Equal", "VALUE": "Alice", "RULE": "And"}]
    assert va.filter_datatable(table, conditions, match_case=True) == []
    assert va.filter_datatable(table, conditions, match_case=False) == table


def test_filter_list_no_conditions_returns_copy() -> None:
    # design/dsl_format_findings.md 知見165(decompile確認済み): `FilterParameters`が
    # 空なら`FilterListAction.Execute()`自身が元のリストのコピーを返す。
    items = [1, 2, 3]
    result = va.filter_list(items, [])
    assert result == items
    assert result is not items


def test_filter_list_equal_cross_type_when_not_ignore_case() -> None:
    # 知見165: `IgnoreCase=False`は`pad_equal()`(知見85/88のクロス型数値文字列同値
    # 判定)に委譲するため、`"30"`(文字列の項目)と`30`(数値のVALUE)が一致する。
    items = ["30", "25"]
    conditions = [{"OPERATOR": "Equal", "VALUE": 30, "RULE": "And"}]
    assert va.filter_list(items, conditions, ignore_case=False) == ["30"]


def test_filter_list_equal_matches_pad() -> None:
    # 知見220(実機): VALUE '10'は'10'と10だけ、数値10は数値として読める文字列も、IgnoreCaseは文字列として比べる
    from decimal import Decimal

    items = ["10", "10.0", "010", "A", "a", " 10", 10]
    eq = lambda v, ic=False: va.filter_list(items, [{"OPERATOR": "Equal", "VALUE": v, "RULE": "And"}], ic)
    assert eq("10") == ["10", 10]
    assert eq("10", True) == ["10", 10]
    assert eq("a") == ["a"]
    assert eq(10) == eq(Decimal(10)) == ["10", "10.0", "010", " 10", 10]


def test_filter_list_equal_pure_string_when_ignore_case() -> None:
    # 知見165: `IgnoreCase=True`はクロス型の数値文字列同値判定をしない単純な
    # 大文字小文字区別無し文字列比較——`FilterDataTable`/`JoinDataTable`とは異なる
    # `FilterList`特有の挙動。
    items = ["Alice", "BOB"]
    conditions = [{"OPERATOR": "Equal", "VALUE": "bob", "RULE": "And"}]
    assert va.filter_list(items, conditions, ignore_case=False) == []
    assert va.filter_list(items, conditions, ignore_case=True) == ["BOB"]


def test_filter_list_not_equal_inverts_equal() -> None:
    items = ["30", "25"]
    conditions = [{"OPERATOR": "NotEqual", "VALUE": 30, "RULE": "And"}]
    assert va.filter_list(items, conditions) == ["25"]


def test_filter_list_contains_and_starts_with_and_ends_with() -> None:
    items = ["Alice", "Bob", "Carol"]
    assert va.filter_list(items, [{"OPERATOR": "Contains", "VALUE": "ob", "RULE": "And"}]) == ["Bob"]
    assert va.filter_list(items, [{"OPERATOR": "StartsWith", "VALUE": "Al", "RULE": "And"}]) == ["Alice"]
    assert va.filter_list(items, [{"OPERATOR": "EndsWith", "VALUE": "rol", "RULE": "And"}]) == ["Carol"]
    assert va.filter_list(items, [{"OPERATOR": "NotContains", "VALUE": "ob", "RULE": "And"}]) == [
        "Alice",
        "Carol",
    ]


def test_filter_list_is_empty_and_is_not_empty() -> None:
    items = ["", "x", None]
    assert va.filter_list(items, [{"OPERATOR": "IsEmpty", "VALUE": None, "RULE": "And"}]) == ["", None]
    assert va.filter_list(items, [{"OPERATOR": "IsNotEmpty", "VALUE": None, "RULE": "And"}]) == ["x"]


def test_filter_list_or_rule_combines_groups() -> None:
    items = ["Alice", "Bob", "Carol"]
    conditions = [
        {"OPERATOR": "Equal", "VALUE": "Alice", "RULE": "And"},
        {"OPERATOR": "Equal", "VALUE": "Carol", "RULE": "Or"},
    ]
    assert va.filter_list(items, conditions) == ["Alice", "Carol"]


def test_filter_list_unsupported_operator_raises_not_implemented() -> None:
    # design/dsl_format_findings.md 知見165: `GreaterThan`系・`IsBlank`系は実機の
    # クロス型比較規則/PADの`Blank`値のPython表現が未確認のため、でっち上げず
    # 明示的に`NotImplementedError`にする。
    with pytest.raises(NotImplementedError):
        va.filter_list(["1", "2"], [{"OPERATOR": "GreaterThan", "VALUE": "1", "RULE": "And"}])
    with pytest.raises(NotImplementedError):
        va.filter_list(["1", "2"], [{"OPERATOR": "IsBlank", "VALUE": None, "RULE": "And"}])


def test_retrieve_column_into_list() -> None:
    table = [{"a": 1}, {"a": 2}]
    assert va.retrieve_datatable_column_into_list(table, "a") == [1, 2]


def test_retrieve_column_into_list_by_numeric_index() -> None:
    # design/dsl_format_findings.md 知見133: 列インデックスは0始まり。
    table = [{"a": 1, "b": "x"}, {"a": 2, "b": "y"}]
    assert va.retrieve_datatable_column_into_list(table, "1") == ["x", "y"]


def test_csv_round_trip() -> None:
    table = [{"a": "1", "b": "2"}, {"a": "3", "b": "4"}]
    text = va.datatable_to_csv_text(table)
    assert text == "a,b\r\n1,2\r\n3,4\r\n"
    parsed = va.datatable_from_csv_text(text)
    assert parsed == table


def test_csv_read_fields_as_text_false_converts_numeric_fields() -> None:
    # design/dsl_format_findings.md 知見92(実機確認済み): 数値として解釈できる
    # フィールドは実際の数値型に変換される(先頭ゼロは失われる、"007" -> 7)。
    # 数値として解釈できないフィールドは文字列のまま変化しない。
    text = "007,abc\r\n1,2\r\n"
    table = va.datatable_from_csv_text(
        text, first_line_contains_column_names=False, read_fields_as_text=False
    )
    assert table == [
        {"Column#1": 7, "Column#2": "abc"},
        {"Column#1": 1, "Column#2": 2},
    ]


def test_csv_read_fields_as_text_false_handles_decimals_negatives_and_exponents() -> None:
    # design/dsl_format_findings.md 知見100(実機確認済み): "3.14"は小数のまま、"-5"は
    # 負の整数のまま、"1e2"(指数表記、int()では解釈できずfloat()経由になる)は実機の
    # 表示(小数点無しの"100")と一致させるため整数`100`に変換する——`str(100.0)`が
    # "100.0"になりPythonとして実機の表示と食い違う既知の問題を修正した。
    text = "3.14,-5,1e2,abc\r\n"
    table = va.datatable_from_csv_text(
        text, first_line_contains_column_names=False, read_fields_as_text=False
    )
    row = table[0]
    assert row["Column#1"] == 3.14
    assert row["Column#2"] == -5
    assert row["Column#3"] == 100
    assert isinstance(row["Column#3"], int)
    assert row["Column#4"] == "abc"
    assert (
        va.datatable_to_csv_text(table, include_column_names=False)
        == "3.14,-5,100,abc\r\n"
    )


def test_csv_read_fields_as_text_false_handles_thousands_separator() -> None:
    # design/dsl_format_findings.md 知見103(実機確認済み): "1,000"(CSVのクォート構文
    # `"1,000"`で単一フィールドとして保護)は数値`1000`として変換される——知見102の
    # +/=演算子と同じコンマ許容の挙動がこのCSV読み込みサブシステムにもあると確認した。
    text = '"1,000"\r\n'
    table = va.datatable_from_csv_text(
        text, first_line_contains_column_names=False, read_fields_as_text=False
    )
    assert table == [{"Column#1": 1000}]


def test_csv_read_fields_as_text_true_keeps_strings() -> None:
    text = "007,abc\r\n"
    table = va.datatable_from_csv_text(text, first_line_contains_column_names=False)
    assert table == [{"Column#1": "007", "Column#2": "abc"}]


def test_csv_trim_fields_true_strips_whitespace() -> None:
    # design/dsl_format_findings.md 知見93(実機確認済み): " 7 , abc " -> "7"/"abc"。
    text = " 7 , abc \r\n"
    table = va.datatable_from_csv_text(text, first_line_contains_column_names=False)
    assert table == [{"Column#1": "7", "Column#2": "abc"}]


def test_csv_trim_fields_false_keeps_whitespace() -> None:
    text = " 7 , abc \r\n"
    table = va.datatable_from_csv_text(
        text, first_line_contains_column_names=False, trim_fields=False
    )
    assert table == [{"Column#1": " 7 ", "Column#2": " abc "}]


def test_csv_trim_fields_true_also_trims_header_row() -> None:
    # design/dsl_format_findings.md 知見106(実機確認済み): FirstLineContainsColumnNames:
    # True時のヘッダー行自体も" Name "->"Name"のようにトリム対象になる。
    text = " Name , Age \r\n Alice , 30 \r\n"
    table = va.datatable_from_csv_text(text, first_line_contains_column_names=True)
    assert table == [{"Name": "Alice", "Age": "30"}]


def test_datatable_from_fixed_width_csv_splits_by_character_position() -> None:
    # design/dsl_format_findings.md 知見132(VM上で`GenerateDataTableFromCSVAction`を
    # 直接インスタンス化・実行して確認済み): 区切り文字ではなく文字位置のみで列を切り出す。
    text = "AAABBBBBCC\nDDDEEEEEFF"
    table = va.datatable_from_fixed_width_csv(text, "3,5,2")
    assert table == [
        {"Column#1": "AAA", "Column#2": "BBBBB", "Column#3": "CC"},
        {"Column#1": "DDD", "Column#2": "EEEEE", "Column#3": "FF"},
    ]


def test_datatable_from_fixed_width_csv_trims_and_converts_like_delimited_csv() -> None:
    text = "G  H    II"
    table = va.datatable_from_fixed_width_csv(text, "3,5,2")
    assert table == [{"Column#1": "G", "Column#2": "H", "Column#3": "II"}]

    table2 = va.datatable_from_fixed_width_csv("007BBBBB42", "3,5,2", read_fields_as_text=False)
    assert table2 == [{"Column#1": 7, "Column#2": "BBBBB", "Column#3": 42}]


def test_datatable_from_fixed_width_csv_header_row_uses_same_widths() -> None:
    text = "COLABCDEHE\nAAABBBBBCC"
    table = va.datatable_from_fixed_width_csv(text, "3,5,2", first_line_contains_column_names=True)
    assert table == [{"COL": "AAA", "ABCDE": "BBBBB", "HE": "CC"}]


def test_datatable_from_fixed_width_csv_long_line_ignores_extra_chars() -> None:
    # design/dsl_format_findings.md 知見132: 行が長い場合は余りの文字を単に無視する
    # (実機ではエラーにならない)。
    table = va.datatable_from_fixed_width_csv("AAABBBBBCCXXXXX", "3,5,2")
    assert table == [{"Column#1": "AAA", "Column#2": "BBBBB", "Column#3": "CC"}]


def test_datatable_from_fixed_width_csv_short_line_raises() -> None:
    # design/dsl_format_findings.md 知見132: 行が`sum(widths)`より短いと実機では
    # ActionExceptionになる——でっち上げた空文字列で埋めずValueErrorにする。
    with pytest.raises(ValueError, match="too short"):
        va.datatable_from_fixed_width_csv("AAABB", "3,5,2")


def test_parse_fixed_column_widths_accepts_comma_or_whitespace_separated() -> None:
    # design/dsl_format_findings.md 知見132(実機の`CSVUtilities.TryParseColumnWidths`を
    # VM上で直接呼び出して確認済み): カンマ・空白どちらでも区切れ、空トークンは無視される。
    assert va.datatable_from_fixed_width_csv("ABCDE", "2,3") == [{"Column#1": "AB", "Column#2": "CDE"}]
    assert va.datatable_from_fixed_width_csv("ABCDE", "2 3") == [{"Column#1": "AB", "Column#2": "CDE"}]
    assert va.datatable_from_fixed_width_csv("ABCDE", "2,,3") == [{"Column#1": "AB", "Column#2": "CDE"}]


def test_json_custom_object_round_trip() -> None:
    obj = {"a": 1, "b": [1, 2, 3]}
    text = va.custom_object_to_json(obj)
    assert va.json_to_custom_object(text) == obj


def test_empty_datatable_tracks_columns_for_list_rows() -> None:
    table = va.create_new_datatable([])
    va.add_column_to_datatable(table, "a")
    va.add_column_to_datatable(table, "b")
    va.add_row_to_datatable(table, [1, 2])
    assert table[0]["b"] == 2
    va.clear_datatable(table)
    va.insert_column_to_datatable(table, "c", 1)
    assert table.columns == ["a", "c", "b"]
    va.delete_column_from_datatable(table, 0)
    assert table.columns == ["c", "b"]
    va.insert_row_to_datatable(table, [3, 4], 0)
    assert table == [{"c": 3, "b": 4}]


def test_empty_filter_preserves_independent_columns() -> None:
    table = va.DataTable([{"a": "x"}])
    result = va.filter_datatable(table, [{"COLUMN": "a", "OPERATOR": "Equal", "VALUE": "y"}])
    assert result == []
    assert result.columns == ["a"]
    va.add_column_to_datatable(result, "b")
    assert table.columns == ["a"]


def test_header_only_csv_preserves_columns_and_empty_output() -> None:
    table = va.datatable_from_csv_text("a,b\n")
    assert table.columns == ["a", "b"]
    assert va.datatable_to_csv_text(table) == "\r\n"


def test_join_datatable_left_with_empty_second_keeps_its_columns() -> None:
    # 知見91: 結果の列は行ではなく両方の表の列から作られる
    first = va.create_new_datatable([{"k": 1}])
    second = va.DataTable(columns=["k", "c"])
    result = va.join_datatable(first, second, [], "Left")
    assert result.columns == ["k", "k (2)", "c"]
    assert result == [{"k": 1, "k (2)": None, "c": None}]


def test_merge_datatable_into_itself_is_refused_instead_of_hanging() -> None:
    table = va.DataTable([{"a": 1}])
    with pytest.raises(NotImplementedError):
        va.merge_datatables(table, table)
    assert table == [{"a": 1}]


def test_dict_rows_are_ordered_by_datatable_columns() -> None:
    table = va.DataTable(columns=["a", "b"])
    va.add_row_to_datatable(table, {"b": 2, "a": 1})
    assert list(table[0]) == ["a", "b"]
    va.merge_datatables(table, va.DataTable([{"c": 3, "b": 4}]))
    assert table.columns == ["a", "b", "c"]
    assert va.find_item_in_datatable_everywhere(table, "2") == [(0, 1)]


def test_datatable_column_index_follows_columns_when_row_lacks_key() -> None:
    # キーが欠けた行でも、列番号は行のキー順でなく`.columns`の順で数える。
    table = va.DataTable(columns=["a", "b"])
    va.add_row_to_datatable(table, {"b": "x"})
    va.add_row_to_datatable(table, {"a": "y", "b": "x"})
    assert va.find_item_in_datatable_everywhere(table, "x") == [(0, 1), (1, 1)]
    assert va.find_and_replace_in_datatable_everywhere(table, "x", "z") == [(0, 1), (1, 1)]
    assert table == [{"b": "z"}, {"a": "y", "b": "z"}]

    va.insert_column_to_datatable(table, "new", 1)
    assert table.columns == ["a", "new", "b"]
    assert [list(row) for row in table] == [["new", "b"], ["a", "new", "b"]]
    assert va.find_item_in_datatable_everywhere(table, "z") == [(0, 2), (1, 2)]


def test_datatable_insert_existing_column_keeps_values_and_extra_keys() -> None:
    table = va.DataTable([{"a": 1, "b": 2}], ["a", "b"])
    va.insert_column_to_datatable(table, "b", 0)
    assert table.columns == ["b", "a"]
    assert [list(row.items()) for row in table] == [[("b", 2), ("a", 1)]]

    # `.columns`に無いキーは後ろに回す。列番号の数値文字列での指定も`.columns`の順。
    table[0]["z"] = 9
    va.insert_column_to_datatable(table, "n", 1)
    assert list(table[0]) == ["b", "n", "a", "z"]
    sparse = va.DataTable(columns=["a", "b"])
    va.add_row_to_datatable(sparse, {"b": "x"})
    assert va.find_item_in_datatable_everywhere(sparse, "x", column="1") == [(0, 1)]
    assert va.find_and_replace_in_datatable_everywhere(sparse, "x", "y", column="b", all_matches=False) == [(0, 1)]
