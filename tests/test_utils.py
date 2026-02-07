from enc_doc_reader.utils import (
    a1_addr,
    a1_col,
    safe_filename,
    values_to_delimited_text,
    values_to_rows,
)


def test_a1_col_and_addr():
    assert a1_col(1) == "A"
    assert a1_col(26) == "Z"
    assert a1_col(27) == "AA"
    assert a1_addr(3, 28) == "AB3"


def test_values_to_rows_and_text():
    values = (("x", "y"), ("1", "2"))
    assert values_to_rows(values) == [["x", "y"], ["1", "2"]]
    assert values_to_delimited_text(values, sep=",", row_sep="|") == "x,y|1,2"


def test_safe_filename():
    assert safe_filename('a:b*c?"<>|/\\') == "a_b_c_______"
