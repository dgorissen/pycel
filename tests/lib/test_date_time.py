# -*- coding: UTF-8 -*-
#
# Copyright 2011-2019 by Dirk Gorissen, Stephen Rauch and Contributors
# All rights reserved.
# This file is part of the Pycel Library, Licensed under GPLv3 (the 'License')
# You may not use this work except in compliance with the License.
# You may obtain a copy of the Licence at:
#   https://www.gnu.org/licenses/gpl-3.0.en.html

import datetime as dt

import pytest
from openpyxl import Workbook

import pycel.lib.date_time
from pycel.excelcompiler import ExcelCompiler
from pycel.excelutil import (
    DIV0,
    ERROR_CODES,
    NA_ERROR,
    NUM_ERROR,
    VALUE_ERROR,
)
from pycel.lib.date_time import (
    date,
    date_from_int,
    DATE_MAX_INT,
    DATE_ZERO,
    DateTimeFormatter,
    datevalue,
    days,
    days360,
    edate,
    eomonth,
    hour,
    is_leap_year,
    isoweeknum,
    max_days_in_month,
    MICROSECOND,
    minute,
    month,
    networkdays,
    normalize_year,
    now,
    SECOND,
    second,
    time_from_serialnumber,
    time_from_serialnumber_with_microseconds,
    timevalue,
    today,
    weekday,
    weeknum,
    workday,
    year,
    yearfrac,
)
from pycel.lib.function_helpers import load_to_test_module


# dynamic load the lib functions from excellib and apply metadata
load_to_test_module(pycel.lib.date_time, __name__)


@pytest.mark.parametrize(
    'result, value', (
        ((1900, 1, 1), 1),
        ((1900, 1, 31), 31),
        ((1900, 2, 29), 60),
        ((1900, 3, 1), 61),
        ((2009, 7, 6), 40000),
    )
)
def test_date_from_int(result, value):
    assert date_from_int(value) == result


@pytest.mark.parametrize(
    'result, value', (
        ((23, 59, 59, 999999), 0 - (MICROSECOND)),
        ((0, 0, 0, 0), 0),
        ((23, 58, 33, 600000), 0.999),
        ((23, 59, 51, 360000), 0.9999),
        ((23, 59, 59, 0), 1 - (MICROSECOND * 1e6)),
        ((23, 59, 59, 136000), 0.99999),
        ((23, 59, 59, 900000), 1 - (MICROSECOND * 1e5)),
        ((23, 59, 59, 913600), 0.999999),
        ((23, 59, 59, 990000), 1 - (MICROSECOND * 1e4)),
        ((23, 59, 59, 999000), 1 - (MICROSECOND * 1e3)),
        ((23, 59, 59, 999900), 1 - (MICROSECOND * 1e2)),
        ((23, 59, 59, 999990), 1 - (MICROSECOND * 1e1)),
        ((23, 59, 59, 999999), 1 - (MICROSECOND)),
        ((0, 0, 0, 0), 1),
        ((0, 0, 0, 1), 1 + (MICROSECOND)),
        ((0, 0, 0, 10), 1 + (MICROSECOND * 10)),
        ((23, 59, 59, 500000), 0 - MICROSECOND * 5e5),
        ((23, 59, 59, 500000), 1 - MICROSECOND * 5e5),
        ((2, 24, 0, 0), 1.1),
        ((23, 59, 59, 999999), 1234 - (MICROSECOND)),
        ((0, 0, 0, 0), 1234),
        ((0, 0, 0, 1), 1234 + (MICROSECOND)),
    )
)
def test_time_from_serialnumber_microsecond(result, value):
    assert time_from_serialnumber_with_microseconds(value) == result


@pytest.mark.parametrize(
    'result, value', (
        ((0, 0, 0), 1),
        ((23, 58, 34), 0.999),
        ((23, 59, 51), 0.9999),
        ((23, 59, 59), 1 - (MICROSECOND * 1e6)),
        ((0, 0, 0), 0),
        ((23, 59, 59), 0 - MICROSECOND * 5e5),
        ((23, 59, 59), 1 - MICROSECOND * 5e5),
        ((2, 24, 0), 1.1),
        ((0, 0, 0), 1 - MICROSECOND * 2.5e5),
        ((0, 0, 0), 1234 - MICROSECOND * 2.5e5),
        ((0, 1, 0), (59.75 / 86400)),
        ((1, 0, 0), (3599.75 / 86400)),
        ((12, 30, 0), 0.5 + (1799.6 / 86400)),
        ((0, 0, 59), (59.4 / 86400)),
    )
)
def test_time_from_serialnumber(result, value):
    assert time_from_serialnumber(value) == result


@pytest.mark.parametrize(
    'value, result', (
        (1900, True),
        (1904, True),
        (2000, True),
        (2104, True),

        (1, False),
        (2100, False),
        (2101, False),
        (2103, False),
        (2102, False),

        ('x', TypeError),
        (-1, TypeError),
        (0, TypeError),
    )
)
def test_is_leap_year(value, result):
    if result == TypeError:
        with pytest.raises(result):
            is_leap_year(value)
    else:
        assert is_leap_year(value) == result


def test_get_max_days_in_month():
    assert 31 == max_days_in_month(1, 2000)
    assert 29 == max_days_in_month(2, 2000)
    assert 28 == max_days_in_month(2, 2001)
    assert 31 == max_days_in_month(3, 2000)
    assert 30 == max_days_in_month(4, 2000)
    assert 31 == max_days_in_month(5, 2000)
    assert 30 == max_days_in_month(6, 2000)
    assert 31 == max_days_in_month(7, 2000)
    assert 31 == max_days_in_month(8, 2000)
    assert 30 == max_days_in_month(9, 2000)
    assert 31 == max_days_in_month(10, 2000)
    assert 30 == max_days_in_month(11, 2000)
    assert 31 == max_days_in_month(12, 2000)

    # excel thinks 1900 is a leap year
    assert 29 == max_days_in_month(2, 1900)


@pytest.mark.parametrize(
    'result, value', (
        ((1900, 1, 1), (1900, 1, 1)),
        ((1900, 2, 1), (1900, 1, 32)),
        ((1900, 3, 1), (1900, 1, 61)),
        ((1900, 4, 1), (1900, 1, 92)),
        ((1900, 5, 1), (1900, 1, 122)),
        ((1900, 4, 1), (1900, 0, 123)),
        ((1900, 3, 1), (1900, -1, 122)),

        ((1899, 11, 30), (1900, 1, -31)),
        ((1899, 12, 1), (1900, 1, -30)),
        ((1899, 12, 1), (1900, 0, 1)),
        ((1899, 11, 1), (1900, -1, 1)),

        ((1918, 12, 1), (1920, -12, 1)),
        ((1919, 1, 1), (1920, -11, 1)),
        ((1919, 11, 1), (1920, -1, 1)),
        ((1919, 12, 1), (1920, 0, 1)),
        ((1920, 1, 1), (1920, 1, 1)),
        ((1920, 11, 1), (1920, 11, 1)),
        ((1920, 12, 1), (1920, 12, 1)),
        ((1921, 1, 1), (1920, 13, 1)),
        ((1921, 11, 1), (1920, 23, 1)),
        ((1921, 12, 1), (1920, 24, 1)),
        ((1922, 1, 1), (1920, 25, 1)),
        ((2024, 2, 29), (2024, 3, 0)),
        ((2023, 12, 31), (2024, 1, 0)),
        ((1900, 2, 29), (1900, 3, 0)),
        ((2024, 2, 28), (2024, 3, -1)),
    )
)
def test_normalize_year(result, value):
    assert normalize_year(*value) == result


@pytest.mark.parametrize(
    'year, month, day, expected', (
        ('2016', 1, 1, date(2016, 1, 1)),
        (2016, '1', 1, date(2016, 1, 1)),
        (2016, 1, '1', date(2016, 1, 1)),
        (-1, 1, 1, NUM_ERROR),
        (10000, 1, 1, NUM_ERROR),
        (1900, 1, -1, NUM_ERROR),
        (1900, 1, 0, 0),
        (1900, 1, 1, 1),
        (1900, 2, 28, 59),
        (1900, 2, 29, 60),
        (1900, 3, 1, 61),
        (2009, -1, 1, date(2008, 11, 1)),
        (2009, 1, -1, date(2008, 12, 30)),
        (2009, 14, 1, date(2010, 2, 1)),
        (2009, 1, 400, date(2010, 2, 4)),
        (2008, 2, 29, 39507),
        (2008, 11, 3, 39755),
        (2024, 3, 0, 45351),
        (2023, 3, 0, 44985),
        (1900, 2, 0, 31),
        (1900, 3, 0, 60),
        (2024, 0, 0, 45260),
        (2024, 14, 0, 45688),
        (2024, -1, -1, 45229),
        (2024, 1.9, 1, 45292),
        (2024, -0.5, 1, 45231),
        (2024, 1, -0.5, 45290),
        (-1, 13, 1, 1),
        (10000, 0, 1, 2958435),
        (1900, 0, 31, NUM_ERROR),
        (9999, 13, 0, NUM_ERROR),
        (9999, 12, 32, NUM_ERROR),
    )
)
def test_date(year, month, day, expected):
    assert date(year, month, day) == expected


def test_date_year_offset():
    zero = dt.datetime(1900, 1, 1) - dt.timedelta(2)
    assert (dt.datetime(1900, 1, 1) - zero).days == date(0, 1, 2)
    assert (dt.datetime(1900 + 1899, 1, 1) - zero).days == date(1899, 1, 1)
    assert (dt.datetime(1900 + 1899, 1, 1) - zero).days == date(1899, 1, 1)


@pytest.mark.parametrize(
    'value, expected', (
        ('1:00', 1 / 24),
        ('1:30', 1.5 / 24),
        ('1:30:30', (1.5 + 1 / 120) / 24),
        ('2:00', 2 / 24),
        ('2:00 PM', 14 / 24),
        ('1:00:00', 1 / 24),
        ('2:00:00 AM', 2 / 24),
        ('1:00:00 PM', 13 / 24),
        ('12:59:59 A', 0.041655093),
        ('12:59:59.99 A', 0.041666551),
        ('12.1:59:59.99 A', VALUE_ERROR),
        ('12:59.1:59.99 A', VALUE_ERROR),
        ('12:XX:59 AM', VALUE_ERROR),
        (DIV0, DIV0),
        (VALUE_ERROR, VALUE_ERROR),
        ('1', VALUE_ERROR),
        ('1 AM', VALUE_ERROR),
        ('1:00 ZM', VALUE_ERROR),
        ('1:00:00 ZM', VALUE_ERROR),
        (0, VALUE_ERROR),
        (1.0, VALUE_ERROR),
        (True, VALUE_ERROR),

        ('23:9999', 23 / 24 + 9999 / 24 / 60),
        ('24:9999', VALUE_ERROR),
        ('23:100000', VALUE_ERROR),
        ('23:59:9999', 23 / 24 + 59 / 24 / 60 + 9999 / 24 / 60 / 60),
        ('23:59:10000', VALUE_ERROR),
        ('59:9999.0', 59 / 24 / 60 + 9999 / 24 / 60 / 60),
        ('60:9999.0', VALUE_ERROR),
        ('59:9999.123456789', 59 / 24 / 60 + 9999.123456789 / 24 / 60 / 60),

        ('23.:59:9999', VALUE_ERROR),
        ('23:59.:9999', VALUE_ERROR),
        ('23:59:9999.', 23 / 24 + 59 / 24 / 60 + 9999 / 24 / 60 / 60),
        ('23:59', 23 / 24 + 59 / 24 / 60),
        ('23:59.', 23 / 24 + 59 / 24 / 60),
        ('23:59.0', 23 / 24 / 60 + 59 / 24 / 60 / 60),
        ('23:59.0.', VALUE_ERROR),
    )
)
def test_timevalue(value, expected):
    result = timevalue(value)
    if isinstance(result, str) or isinstance(expected, str):
        assert result == expected
    else:
        assert result == pytest.approx(expected)


@pytest.mark.parametrize(
    'value, expected', (
        ('12/31/1899', VALUE_ERROR),
        ('1/1/1900', 1),
        ('2/28/1900', 59),
        ('2/29/1900', 60),
        ('2/30/1900', VALUE_ERROR),
        ('12/31/1900 12:00', 366),
        ('3/1/1900', 61),
        ('1/1/1950', 18264),
        ('1/1/2000', 36526),
        ('xyzzy', VALUE_ERROR),
        (1, VALUE_ERROR),
        ('TRUE', VALUE_ERROR),
        ('1.1', VALUE_ERROR),
        (True, VALUE_ERROR),
        (DIV0, DIV0),
    )
)
def test_datevalue(value, expected):
    assert datevalue(value) == expected


@pytest.mark.parametrize(
    'start_date, months, expected', (
        (date(2011, 1, 31), 1, 40602),
        (date(2012, 3, 31), -1, 40968),
        (date(2023, 5, 31), 1, 45107),
        (date(2012, 2, 29), 12, 41333),
        (date(2011, 12, 31), 1, 40939),
        (date(2011, 1, 31), 0, 40574),
        (date(2011, 1, 31), 1.9, 40602),
        (date(2011, 3, 31), -1.9, 40602),
        (date(2011, 1, 31), 1201, 77126),
        (date(1900, 1, 31), 1, 59),
        (date(1900, 1, 31), -1, NUM_ERROR),
        (date(9999, 12, 31), 1, NUM_ERROR),
        (date(2011, 1, 31), 'x', VALUE_ERROR),
    )
)
def test_edate(start_date, months, expected):
    assert edate(start_date, months) == expected


@pytest.mark.parametrize(
    'start_date, months, expected', (
        (date(2011, 1, 1), 2.7, 40633),
        (date(2011, 3, 15), -1.9, 40602),
        (date(2011, 1, 15), 0, 40574),
        (date(2011, 1, 15), 1201, 77126),
        (date(1900, 1, 31), 1, 59),
        (date(1900, 1, 15), -1, NUM_ERROR),
        (date(9999, 12, 1), 0, 2958465),
    )
)
def test_eomonth(start_date, months, expected):
    assert eomonth(start_date, months) == expected


def test_edate_eomonth_text_date():
    # Excel parses date text for EDATE/EOMONTH, like other date functions
    assert edate('1/1/2024', 1) == 45323
    assert eomonth('1/1/2024', 0) == 45322
    assert edate('2024-01-01', 1) == 45323


def test_today_now():
    before = dt.date.today()
    a_today = today()
    after = dt.date.today()
    assert before <= DATE_ZERO.date() + dt.timedelta(days=a_today) <= after

    before = dt.datetime.now()
    a_now = now()
    after = dt.datetime.now()

    days = int(a_now)
    seconds = int((a_now - days) / SECOND + 1e-6)
    now_dt = dt.timedelta(days=days, seconds=seconds)

    before -= dt.timedelta(microseconds=before.microsecond)
    after -= dt.timedelta(microseconds=after.microsecond)
    assert before <= DATE_ZERO + now_dt <= after


class TestYearfrac:

    def test_start_date_must_be_number(self):
        assert VALUE_ERROR == yearfrac('not a number', 1)

    def test_end_date_must_be_number(self):
        assert VALUE_ERROR == yearfrac(1, 'not a number')

    def test_start_date_must_be_positive(self):
        assert NUM_ERROR == yearfrac(-1, 0)

    def test_end_date_must_be_positive(self):
        assert NUM_ERROR == yearfrac(0, -1)

    def test_basis_must_be_between_0_and_4(self):
        assert NUM_ERROR == yearfrac(1, 2, 5)

    def test_yearfrac_basis_0(self):
        assert 7.30277777777778 == pytest.approx(
            yearfrac(date(2008, 1, 1), date(2015, 4, 20)))

    def test_yearfrac_basis_1(self):
        assert 7.299110198 == pytest.approx(
            yearfrac(date(2008, 1, 1), date(2015, 4, 20), 1))

    def test_yearfrac_basis_2(self):
        assert 7.405555556 == pytest.approx(
            yearfrac(date(2008, 1, 1), date(2015, 4, 20), 2))

    def test_yearfrac_basis_3(self):
        assert 7.304109589 == pytest.approx(
            yearfrac(date(2008, 1, 1), date(2015, 4, 20), 3))

    def test_yearfrac_basis_4(self):
        assert 7.302777778 == pytest.approx(
            yearfrac(date(2008, 1, 1), date(2015, 4, 20), 4))

    def test_yearfrac_inverted(self):
        assert yearfrac(date(2008, 1, 1), date(2015, 4, 20)) == pytest.approx(
            yearfrac(date(2015, 4, 20), date(2008, 1, 1)))

    def test_yearfrac_basis_1_sub_year(self):
        assert 11 / 365 == pytest.approx(
            yearfrac(date(2015, 4, 20), date(2015, 5, 1), 1))

        assert 11 / 366 == pytest.approx(
            yearfrac(date(2016, 4, 20), date(2016, 5, 1), 1))

        assert 316 / 366 == pytest.approx(
            yearfrac(date(2016, 2, 20), date(2017, 1, 1), 1))

        assert 61 / 366 == pytest.approx(
            yearfrac(date(2015, 12, 31), date(2016, 3, 1), 1))

    @pytest.mark.parametrize(
        'start, end, expected', (
            # one year exactly, spanning 29 Feb (#224)
            (date(2024, 1, 1), date(2025, 1, 1), 1),
            (date(2023, 3, 1), date(2024, 3, 1), 1),
            (date(2019, 6, 3), date(2020, 6, 3), 1),
            # one year exactly, not spanning 29 Feb
            (date(2023, 1, 1), date(2024, 1, 1), 1),
            (date(2024, 2, 29), date(2025, 2, 28), 365 / 366),
            # a day past one year uses the average year length
            (date(2024, 1, 1), date(2025, 1, 2), 367 / 365.5),
            (date(2024, 2, 29), date(2025, 3, 1), 366 / 365.5),
        )
    )
    def test_yearfrac_basis_1_one_year(self, start, end, expected):
        assert expected == pytest.approx(yearfrac(start, end, 1))

    @pytest.mark.parametrize(
        'start, end, expected', (
            (date(2007, 2, 28), date(2007, 3, 31), 0.086111111),
            (date(2007, 2, 28), date(2007, 8, 31), 0.502777778),
            (date(2008, 2, 29), date(2008, 3, 31), 0.086111111),
            (date(2008, 2, 29), date(2008, 8, 31), 0.502777778),
        )
    )
    def test_yearfrac_basis_0_feb_eom(self, start, end, expected):
        assert expected == pytest.approx(yearfrac(start, end, 0))

    @pytest.mark.parametrize('basis', range(5))
    @pytest.mark.parametrize(
        'start, end', (
            (1.75, 361.25),
            (361.25, 1.75),
            (45292.75, 45323.25),
            (45292.25, 45323.75),
            (45292.75, 45292.25),
            # serial numbers 0 and 60 are dates that only exist in Excel
            (0.5, 31.5),
            (60.5, 91.5),
        )
    )
    def test_yearfrac_ignores_time_of_day(self, start, end, basis):
        assert yearfrac(int(start), int(end), basis) == yearfrac(start, end, basis)


def test_yearfrac_ws(fixture_xls_copy):
    excel_compiler = ExcelCompiler(fixture_xls_copy('yearfrac.xlsx'))

    failed_cells = excel_compiler.validate_serialized()
    assert failed_cells == {}


@pytest.mark.parametrize(
    'datetime, format, expected', (
        ('2007-02-03 9:08:07.0123', 'e', '2007'),
        ('2007-02-03 9:08:07.0123', 'yyyyy', '2007'),
        ('2007-02-03 9:08:07.0123', 'yyyy', '2007'),
        ('2007-02-03 9:08:07.0123', 'yyy', '2007'),
        ('2007-02-03 9:08:07.0123', 'yy', '07'),
        ('2007-02-03 9:08:07.0123', 'y', '07'),
        ('2007-02-03 9:08:07.0123', 'mmmmmm', 'February'),
        ('2007-02-03 9:08:07.0123', 'mmmmm', 'F'),
        ('2007-02-03 9:08:07.0123', 'mmmm', 'February'),
        ('2007-02-03 9:08:07.0123', 'mmm', 'Feb'),
        ('2007-02-03 9:08:07.0123', 'mm', '02'),
        ('2007-02-03 9:08:07.0123', 'm', '2'),
        ('2007-02-03 9:08:07.0123', 'ddddd', 'Saturday'),
        ('2007-02-03 9:08:07.0123', 'dddd', 'Saturday'),
        ('2007-02-03 9:08:07.0123', 'ddd', 'Sat'),
        ('2007-02-03 9:08:07.0123', 'dd', '03'),
        ('2007-02-03 9:08:07.0123', 'd', '3'),
        ('2007-02-03 9:08:07.0123', 'hhh', '09'),
        ('2007-02-03 9:08:07.0123', 'hh', '09'),
        ('2007-02-03 9:08:07.0123', 'h', '9'),
        ('2007-02-03 9:08:07.0123', 'HHH', '09'),
        ('2007-02-03 9:08:07.0123', 'HH', '09'),
        ('2007-02-03 9:08:07.0123', 'H', '9'),
        ('2007-02-03 9:08:07.0123', 'MMM', '08'),
        ('2007-02-03 9:08:07.0123', 'MM', '08'),
        ('2007-02-03 9:08:07.0123', 'M', '8'),
        ('2007-02-03 9:08:07.0123', 'sss', '07'),
        ('2007-02-03 9:08:07.0123', 'ss', '07'),
        ('2007-02-03 9:08:07.0123', 's', '7'),
        ('2007-02-03 9:08:07.0123', '.000', '.012'),
        ('2007-02-03 9:08:07.0123', '.00', '.01'),
        ('2007-02-03 9:08:07.0123', '.0', '.0'),
        ('2007-02-03 9:08:07.0123', '.', '.'),
        ('2007-02-03 9:08:07.0123', 'am/pm', 'AM'),
        ('2007-02-03 9:08:07.0123', 'a/p', 'a'),
        ('2007-02-03 9:08:07.0123', 'A/P', 'A'),
        ('2007-02-03 9:08:07.0123', 'A/p', 'A'),
        ('2007-02-03 9:08:07.0123', 'a/P', 'a'),
        ('2007-02-03 19:08:07.0123', 'am/pm', 'PM'),
        ('2007-02-03 19:08:07.0123', 'a/p', 'p'),
        ('2007-02-03 19:08:07.0123', 'A/P', 'P'),
        ('2007-02-03 19:08:07.0123', 'A/p', 'p'),
        ('2007-02-03 19:08:07.0123', 'a/P', 'P'),
        ('2007-02-03 19:08:07.0123', '[h]', '938803'),
        ('2007-02-03 19:08:07.0123', '[m]', '56328188'),
        ('2007-02-03 19:08:07.0123', '[s]', '3379691287'),
        ('1907-02-03 9:08:07.0123', 'yy', '07'),
        ('19:08:07.0123', 'd', '0'),
        ('19:08:07.0123', 'h', '19'),
        ('19:08:07.0123', '.000', '.012'),
        ('1907-02-03', 'yy', '07'),
        ('1907-02-03', 'h', '0'),
        ('1907-02-03', 's', '0'),
        ('1907-02-03', '.000', '.000'),
        ('10:08:07 pm', 'd', '0'),
        (39116.79730338, 'yyyy', '2007'),
        ('60', 'yyyy', '1900'),
        ('60', 'mm', '02'),
        ('60', 'dd', '29'),
        (60, 'yyyy', '1900'),
        (60, 'mm', '02'),
        (60, 'dd', '29'),
        (0, 'yyyy', '1900'),
        (0, 'mm', '01'),
        (0, 'dd', '00'),
        (2591.38063671296, 'yyyy', '1907'),
        (2591.38063671296, 'mm', '02'),
        (2591.38063671296, 'dd', '03'),
        (2591.38063671296, 'hh', '09'),
        (2591.38063671296, 'MM', '08'),
        (2591.38063671296, 'ss', '07'),
        (2591.38063671296, '.000', '.012'),

        # Excel counts 1900-02-29, so earlier day names are a day behind
        (0, 'dddd', 'Saturday'),
        (0, 'ddd', 'Sat'),
        (1, 'dddd', 'Sunday'),
        (1.75, 'dddd', 'Sunday'),
        (59, 'dddd', 'Tuesday'),
        (60, 'dddd', 'Wednesday'),
        ('60', 'ddd', 'Wed'),
        (61, 'dddd', 'Thursday'),
        ('1900-01-01', 'dddd', 'Sunday'),
        ('1900-02-28 12:00', 'dddd', 'Tuesday'),

        (True, '', None),
        (False, '', None),
        ({}, '', None),
        ('1907-02-xx', '', None),
        (-.1, '', None),
        (DATE_MAX_INT, '', None),
        (DATE_MAX_INT - 1, 'yyyy', '9999'),
        (DATE_MAX_INT - 1, 'mm', '12'),
        (DATE_MAX_INT - 1, 'dd', '31'),
        (0, '[hh]', VALUE_ERROR),
    )
)
def test_date_time_formatter_new(datetime, format, expected):
    obj = DateTimeFormatter.new(datetime)
    if expected is None:
        assert obj is expected
    else:
        assert obj.format(format) == expected


@pytest.mark.parametrize(
    'serial_number, format, expected', (
        (39116.79730338, 'yyyy', '2007'),
        (60, 'yyyy', '1900'),
        (60, 'mm', '02'),
        (60, 'dd', '29'),
        (0, 'yyyy', '1900'),
        (0, 'mm', '01'),
        (0, 'dd', '00'),
        (2591.38063671296, 'yyyy', '1907'),
        (2591.38063671296, 'mm', '02'),
        (2591.38063671296, 'dd', '03'),
        (2591.38063671296, 'hh', '09'),
        (2591.38063671296, 'MM', '08'),
        (2591.38063671296, 'ss', '07'),
        (2591.38063671296, '.000', '.012'),
        (DATE_MAX_INT, 'yyyy', VALUE_ERROR),
        (DATE_MAX_INT, '[h]', str(71003184)),
        (DATE_MAX_INT, '[m]', str(71003184 * 60)),
        (DATE_MAX_INT, '[s]', str(71003184 * 60 * 60)),
        (-1.25, 'yyyy', VALUE_ERROR),
        (-1.25, '[h]', str(-30)),
        (-1.25, '[m]', str(-30 * 60)),
        (-1.25, '[s]', str(-30 * 60 * 60)),
    )
)
def test_date_time_formatter_init(serial_number, format, expected):
    assert DateTimeFormatter(serial_number).format(format) == expected


@pytest.mark.parametrize(
    'serial_number, return_type, expected', (
        (45354, 1, 1),
        (45354, 2, 7),
        (45354, 3, 6),
        (45355, 2, 1),
        (45355, 3, 0),
        (45354, 11, 7),
        (45354, 16, 2),
        (45354, 17, 1),
        (45354, 4, NUM_ERROR),
        (-1, 1, NUM_ERROR),
    )
)
def test_weekday(serial_number, return_type, expected):
    assert weekday(serial_number, return_type) == expected


@pytest.mark.parametrize(
    'end_date, start_date, expected', (
        (45000, 44000, 1000),
        (44000, 45000, -1000),
        (45000.9, 44000.1, 1000),
        (34075, 34237, -162),
        ('2021-03-15', '2021-02-01', 42),
        ('3/15/2021', 44228, 42),
        ('44270', 44228, 42),
        (None, 1, -1),
        (-1, 1, NUM_ERROR),
        (1, -1, NUM_ERROR),
        ('x', 1, VALUE_ERROR),
        (1, 'x', VALUE_ERROR),
        (DIV0, 1, DIV0),
        (1, DIV0, DIV0),
    )
)
def test_days(end_date, start_date, expected):
    assert days(end_date, start_date) == expected


def _serial(year, month, day):
    return date(year, month, day)


@pytest.mark.parametrize(
    'start_date, end_date, us_result, eu_result', (
        ((2011, 1, 30), (2011, 2, 1), 1, 1),
        ((2011, 1, 1), (2011, 12, 31), 360, 359),
        ((2011, 1, 1), (2011, 2, 1), 30, 30),
        ((2011, 2, 28), (2011, 3, 31), 30, 32),
        ((2012, 2, 29), (2012, 3, 31), 30, 31),
        ((2012, 2, 28), (2012, 3, 31), 33, 32),
        ((2011, 3, 31), (2011, 2, 28), -32, -32),
        ((2011, 1, 31), (2011, 3, 31), 60, 60),
        ((2011, 1, 15), (2011, 1, 31), 16, 15),
        ((2011, 2, 28), (2011, 2, 28), -2, 0),
        ((2024, 12, 31), (2024, 1, 31), -330, -330),
        ((2023, 2, 28), (2024, 2, 29), 359, 361),
        ((1993, 4, 16), (1993, 9, 25), 159, 159),
        ((1900, 2, 29), (1900, 3, 31), 30, 31),
    )
)
def test_days360(start_date, end_date, us_result, eu_result):
    start_date = _serial(*start_date)
    end_date = _serial(*end_date)
    assert days360(start_date, end_date) == us_result
    assert days360(start_date, end_date, False) == us_result
    assert days360(start_date, end_date, True) == eu_result


@pytest.mark.parametrize(
    'start_date, end_date, method, expected', (
        ('2011-01-30', '2011-02-01', False, 1),
        (40573.7, 40575.2, 0, 1),
        (40573, 40575, 1, 1),
        (-1, 40575, False, NUM_ERROR),
        ('x', 40575, False, VALUE_ERROR),
        (40573, 'x', False, VALUE_ERROR),
        (40573, 40575, 'x', VALUE_ERROR),
        (40573, 40575, 'true', 1),
        (40573, 40575, '1', 1),
        (NUM_ERROR, 40575, False, NUM_ERROR),
    )
)
def test_days360_arguments(start_date, end_date, method, expected):
    assert days360(start_date, end_date, method) == expected


@pytest.mark.parametrize(
    'start_date, end_date, holidays, expected', (
        # 2024-01-01 is a Monday
        (45292, 45322, None, 23),
        (45322, 45292, None, -23),
        (45360, 45360, None, 0),
        (45359, 45359, None, 1),
        (45359, 45362, None, 2),
        (45292, 45657, ((45292, ), (45651, ), (45477, )), 259),
        (45292, 45322, ((45297, ), (45306, )), 22),
        (45292, 45322, ((45306, ), (45306, )), 22),
        (45292, 45322, ((45306, None), ), 22),
        (45292, 45322, 45306, 22),
        (45322, 45292, 45306, -22),
        (45292, 45322, 45400, 23),
        (36526, 47848, None, 8087),
        (39083, 39094, None, 10),
        (39083, 39094, 39083, 9),
        (39083, 39096, 39088, 10),
        (45292.9, 45322.1, None, 23),
        ('45292', '45322', None, 23),
        (-1, 45322, None, NUM_ERROR),
        (45292, -1, None, NUM_ERROR),
        (45292, 45322, -1, NUM_ERROR),
        ('x', 45322, None, VALUE_ERROR),
        (45292, 'x', None, VALUE_ERROR),
        (45292, 45322, 'x', VALUE_ERROR),
        (45292, 45322, ((45306, ), (DIV0, )), DIV0),
        (DIV0, 45322, None, DIV0),
    )
)
def test_networkdays(start_date, end_date, holidays, expected):
    assert networkdays(start_date, end_date, holidays) == expected


@pytest.mark.parametrize('start_date', range(45290, 45300))
@pytest.mark.parametrize('end_date', range(45280, 45320, 3))
def test_networkdays_counts_weekdays(start_date, end_date):
    low, high = sorted((start_date, end_date))
    count = sum(1 for d in range(low, high + 1) if (d - 1) % 7 not in (0, 6))
    sign = -1 if start_date > end_date else 1
    assert networkdays(start_date, end_date) == sign * count


@pytest.mark.parametrize(
    'start_date, days, holidays, expected', (
        # 2006-12-31 is a Sunday
        (39082, 3, None, 39085),
        (39082, -5, None, 39076),
        (39082, 3, 39083, 39086),
        (39082, -5, 39076, 39073),
        (39082, 0, None, 39082),
        (39080, 1, None, 39083),
        (39080, -1, None, 39079),
        (39082, 3.9, None, 39085),
        (39082, -5.9, None, 39076),
        (39082.7, 3, None, 39085),
        (39082, 3, ((39083, ), (39084, None)), 39087),
        (39082, 3, ((39083, ), (39083, )), 39086),
        (45292, 262, None, 45658),
        ('39082', '3', None, 39085),
        (-1, 3, None, NUM_ERROR),
        (2, -10, None, NUM_ERROR),
        (DATE_MAX_INT - 1, 1, None, NUM_ERROR),
        (1, 1E+20, None, NUM_ERROR),
        ('x', 3, None, VALUE_ERROR),
        (39082, 'x', None, VALUE_ERROR),
        (39082, 3, 'x', VALUE_ERROR),
        (39082, 3, NA_ERROR, NA_ERROR),
        (DIV0, 3, None, DIV0),
    )
)
def test_workday(start_date, days, holidays, expected):
    assert workday(start_date, days, holidays) == expected


@pytest.mark.parametrize(
    'serial_number, return_type, expected', (
        # 2012-03-09 is a Friday
        (40977, 1, 10),
        (40977, 2, 11),
        (40977, 11, 11),
        (40977, 12, 11),
        (40977, 13, 11),
        (40977, 14, 11),
        (40977, 15, 11),
        (40977, 16, 10),
        (40977, 17, 10),
        (40977, 21, 10),
        (40977.75, 1, 10),
        # 2012-01-01 is a Sunday
        (40909, 1, 1),
        (40909, 2, 1),
        (40910, 1, 1),
        (40910, 2, 2),
        (40909, 21, 52),
        (40910, 21, 1),
        # 2021-01-01 is a Friday, in ISO week 53 of 2020
        (44197, 1, 1),
        (44197, 21, 53),
        (44199, 1, 2),
        (44199, 2, 1),
        (44199, 21, 53),
        (44200, 21, 1),
        # 2024-12-31 is a Tuesday, in ISO week 1 of 2025
        (45657, 1, 53),
        (45657, 2, 53),
        (45657, 21, 1),
        (1, 1, 1),
        (0, 1, 0),
        ('40977', '2', 11),
        (40977, 3, NUM_ERROR),
        (40977, 10, NUM_ERROR),
        (40977, 18, NUM_ERROR),
        (-1, 1, NUM_ERROR),
        ('x', 1, VALUE_ERROR),
        (40977, 'x', VALUE_ERROR),
        (DIV0, 1, DIV0),
    )
)
def test_weeknum(serial_number, return_type, expected):
    assert weeknum(serial_number, return_type) == expected


def test_weeknum_default_return_type():
    assert weeknum(40977) == 10


@pytest.mark.parametrize(
    'serial_number, expected', (
        (40977, 10),
        (40909, 52),
        (40910, 1),
        (44197, 53),
        (44200, 1),
        (45657, 1),
        (45658.9, 1),
        (0, 52),
        (1, 52),
        (1.5, 52),
        (2, 1),
        (-1, NUM_ERROR),
        ('x', VALUE_ERROR),
        (DIV0, DIV0),
    )
)
def test_isoweeknum(serial_number, expected):
    assert isoweeknum(serial_number) == expected


@pytest.mark.parametrize('year', range(1901, 2100))
def test_isoweeknum_matches_python(year):
    for day in (1, 2, 3, 4, 5, 6, 7, 360, 361, 362, 363, 364, 365):
        a_date = dt.date(year, 1, 1) + dt.timedelta(days=day - 1)
        serial_number = (a_date - DATE_ZERO.date()).days
        assert isoweeknum(serial_number) == a_date.isocalendar()[1]
        assert weeknum(serial_number, 21) == a_date.isocalendar()[1]


@pytest.mark.parametrize(
    'function', (
        pycel.lib.date_time.day, hour, isoweeknum, minute, month, second,
        weekday, weeknum, year,
        lambda serial: days(serial, 1),
        lambda serial: days(1, serial),
        lambda serial: days360(serial, 1),
        lambda serial: days360(1, serial),
        lambda serial: edate(serial, -1),
        lambda serial: eomonth(serial, -1),
        lambda serial: networkdays(1, serial),
        lambda serial: networkdays(serial, 1),
        lambda serial: networkdays(1, 2, serial),
        lambda serial: workday(serial, -1),
        lambda serial: workday(1, 2, serial),
    )
)
def test_dates_end_with_9999(function):
    assert function(DATE_MAX_INT - 1) not in ERROR_CODES
    assert function(DATE_MAX_INT) == NUM_ERROR
    assert function(1E+20) == NUM_ERROR


@pytest.mark.parametrize(
    'function, expected', (
        (month, ((2, 12), (3, 1))),
        (year, ((2024, 2024), (2025, 1900))),
        (hour, ((6, 12), (18, 0))),
        (minute, ((0, 0), (45, 0))),
        (second, ((0, 0), (36, 0))),
        (weekday, ((5, 3), (7, 7))),
        (lambda serials: weekday(serials, 2), ((4, 2), (6, 6))),
        (isoweeknum, ((9, 1), (9, 52))),
    )
)
def test_date_parts_of_array(function, expected):
    # 2024-02-29 6:00, 2024-12-31 12:00, 2025-03-01 18:45:36 and an empty cell
    assert function(((45351.25, 45657.5), (45717.7816666667, None))) == expected


@pytest.mark.parametrize(
    'function', (
        hour, isoweeknum, minute, month, second, weekday, year,
    )
)
def test_date_parts_of_array_errors(function):
    assert function(((DIV0, 'x', -1), )) == ((DIV0, VALUE_ERROR, NUM_ERROR), )


def test_time_parts_of_text_array():
    assert hour((('8:15', '2:30:05 PM'), )) == ((8, 14), )
    assert minute((('8:15', '2:30:05 PM'), )) == ((15, 30), )
    assert second((('8:15', '2:30:05 PM'), )) == ((0, 5), )


def test_date_parts_of_range():
    wb = Workbook()
    ws = wb.active
    # 2023-03-04 6:00, 2024-03-05 18:00, 2024-07-06 12:00
    for row in ((44989.25, 10), (45356.75, 20), (45479.5, 40)):
        ws.append(row)
    formulas = {
        '=SUMPRODUCT((YEAR(A1:A3)=2024)*B1:B3)': 60,
        '=SUMPRODUCT((MONTH(A1:A3)=3)*B1:B3)': 30,
        '=SUMPRODUCT((YEAR(A1:A3)=2024)*(MONTH(A1:A3)=3)*B1:B3)': 20,
        '=SUMPRODUCT((DAY(A1:A3)>4)*B1:B3)': 60,
        '=SUMPRODUCT(DAY(A1:A3))': 15,
        '=SUMPRODUCT(--(WEEKDAY(A1:A3,2)>5))': 2,
        '=SUMPRODUCT((HOUR(A1:A3)>=12)*B1:B3)': 60,
        '=SUMPRODUCT(HOUR(OFFSET(A1,0,0,3,1)))': 36,
        '=YEAR(A2)': 2024,
        '=HOUR(A2)': 18,
    }
    for row, formula in enumerate(formulas, start=1):
        ws.cell(row, 4, formula)

    excel_compiler = ExcelCompiler(excel=wb)
    for row, (formula, expected) in enumerate(formulas.items(), start=1):
        assert excel_compiler.evaluate(f'Sheet!D{row}') == expected, formula


def test_with_spreadsheet(fixture_xls_copy):
    excel_compiler = ExcelCompiler(fixture_xls_copy('date-time.xlsx'))

    failed_cells = excel_compiler.validate_serialized()
    assert failed_cells == {}
