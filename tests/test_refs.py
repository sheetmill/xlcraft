import pytest

from xlcraft._refs import column_number, row_number, rows_of


@pytest.mark.parametrize(
    ("given", "number"), [(8, 8), ("8", 8), (" 8 ", 8), (1, 1), (1_048_576, 1_048_576)]
)
def test_row_number(given, number):
    assert row_number(given) == number


@pytest.mark.parametrize("given", [0, -1, 1_048_577, "A", "8A", "", "٣"])
def test_row_number_refuses(given):
    with pytest.raises(ValueError, match="row"):
        row_number(given)


@pytest.mark.parametrize("given", [True, 8.0, None])
def test_row_number_types(given):
    with pytest.raises(TypeError):
        row_number(given)


@pytest.mark.parametrize(
    ("given", "number"),
    [("A", 1), ("c", 3), (3, 3), ("3", 3), ("Z", 26), ("AA", 27), ("XFD", 16_384)],
)
def test_column_number(given, number):
    assert column_number(given) == number


@pytest.mark.parametrize("given", [0, 16_385, "XFE", "A1", "ABCD", "", "É"])
def test_column_number_refuses(given):
    with pytest.raises(ValueError, match="column"):
        column_number(given)


def test_rows_of_reads_any_iterables_lazily():
    rows = ((c for c in (r, r + 1)) for r in range(3))
    assert [list(row) for row in rows_of(rows)] == [[0, 1], [1, 2], [2, 3]]


def test_rows_of_refuses_a_text_row():
    with pytest.raises(TypeError, match="row 1 is a str"):
        list(rows_of([["a"], "bc"]))
    with pytest.raises(TypeError, match="not a str"):
        list(rows_of("abc"))
