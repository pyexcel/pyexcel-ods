#!/usr/bin/python
# -*- encoding: utf-8 -*-
import os
from io import BytesIO
from decimal import Decimal

import psutil
import pytest
import pyexcel as pe
from pyexcel_ods import get_data, save_data
from pyexcel_io.exceptions import IntegerAccuracyLossError

IN_TRAVIS = "TRAVIS" in os.environ


def test_bug_fix_for_issue_1():
    data = get_data(get_fixtures("repeated.ods"))
    assert data["Sheet1"] == [["repeated", "repeated", "repeated", "repeated"]]


def test_bug_fix_for_issue_2():
    data = {}
    data.update({"Sheet 1": [[1, 2, 3], [4, 5, 6]]})
    data.update({"Sheet 2": [["row 1", "Héllô!", "HolÁ!"]]})
    save_data("your_file.ods", data)
    new_data = get_data("your_file.ods")
    assert new_data["Sheet 2"] == [["row 1", "H\xe9ll\xf4!", "Hol\xc1!"]]


def test_invalid_date():
    with pytest.raises(Exception):
        from pyexcel_ods.ods import date_value

        value = "2015-08-"
        date_value(value)

    with pytest.raises(Exception):
        from pyexcel_ods.ods import date_value

        date_value("1234567890")


def test_fake_date_time_19():
    with pytest.raises(Exception):
        from pyexcel_ods.ods import date_value

        date_value("1234567890123456789")


def test_fake_date_time_20():
    with pytest.raises(Exception):
        from pyexcel_ods.ods import date_value

        date_value("12345678901234567890")


def test_issue_13():
    test_file = "test_issue_13.ods"
    data = [[1, 2], [], [], [], [3, 4]]
    save_data(test_file, {test_file: data})
    written_data = get_data(test_file, skip_empty_rows=False)
    assert data == written_data[test_file]
    os.unlink(test_file)


def test_issue_14():
    # pyexcel issue 61
    test_file = "issue_61.ods"
    data = get_data(get_fixtures(test_file), skip_empty_rows=True)
    assert data["S-LMC"] == [["aaa"], [0]]


def test_issue_6():
    test_file = "12_day_as_time.ods"
    data = get_data(get_fixtures(test_file), skip_empty_rows=True)
    assert data["Sheet1"][0][0].days == 12


def test_issue_19():
    test_file = "pyexcel_81_ods_19.ods"
    data = get_data(get_fixtures(test_file), skip_empty_rows=True)
    assert data["product.template"][1][1] == "PRODUCT NAME  PMP"


def test_issue_83_ods_file_handle():
    # this proves that odfpy
    # does not leave a file handle open at all
    proc = psutil.Process()
    test_file = get_fixtures("issue_61.ods")
    open_files_l1 = proc.open_files()

    # start with a csv file
    data = pe.iget_array(file_name=test_file, library="pyexcel-ods")
    open_files_l2 = proc.open_files()
    delta = len(open_files_l2) - len(open_files_l1)
    # cannot catch open file handle
    assert delta == 0

    # now the file handle get opened when we run through
    # the generator
    list(data)
    open_files_l3 = proc.open_files()
    delta = len(open_files_l3) - len(open_files_l1)
    # cannot catch open file handle
    assert delta == 0

    # free the fish
    pe.free_resources()
    open_files_l4 = proc.open_files()
    # this confirms that no more open file handle
    assert open_files_l1 == open_files_l4


def test_pr_22():
    test_file = get_fixtures("white_space.ods")
    data = get_data(test_file)
    assert (
        data["Sheet1"][0][0] == "paragraph with tab(\t),    space, \nnew line"
    )


def test_issue_23():
    if not IN_TRAVIS:
        pytest.skip("Need to be in Travis CI to run this test.")
    pe.get_book(
        url=(
            "https://github.com/pyexcel/pyexcel-ods/"
            + "raw/master/tests/fixtures/white_space.ods"
        )
    )


def test_issue_24():
    test_file = get_fixtures("comment-in-cell.ods")
    data = get_data(test_file)
    assert data["Sheet1"] == [["test"]]


def test_issue_27():
    test_file = get_fixtures("issue_27.ods")
    data = get_data(test_file, skip_empty_rows=True)
    assert data["VGPMX"] == [["", "Cost Basis", "0"]]


def test_issue_30():
    test_file = "issue_30.ods"
    sheet = pe.Sheet()
    sheet[0, 0] = 999999999999999
    sheet.save_as(test_file)
    sheet2 = pe.get_sheet(file_name=test_file)
    assert sheet[0, 0] == sheet2[0, 0]
    os.unlink(test_file)


def test_decimal_amounts_are_numeric():
    stream = BytesIO()
    rows = [["price", Decimal("12.50")], ["refund", Decimal("-0.25")]]
    save_data(stream, {"Sales": rows})

    data = get_data(BytesIO(stream.getvalue()))
    assert data["Sales"] == [["price", 12.5], ["refund", -0.25]]


def test_decimal_amounts_respect_the_precision_limit():
    with pytest.raises(IntegerAccuracyLossError):
        save_data(BytesIO(), {"Sales": [[Decimal("1000000000000000")]]})


def test_issue_30_precision_loss():
    with pytest.raises(IntegerAccuracyLossError):
        test_file = "issue_30_2.ods"
        sheet = pe.Sheet()
        sheet[0, 0] = 9999999999999999
        sheet.save_as(test_file)


def get_fixtures(filename):
    return os.path.join("tests", "fixtures", filename)
