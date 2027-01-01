# -*- coding: UTF-8 -*-
#
# Copyright 2011-2019 by Dirk Gorissen, Stephen Rauch and Contributors
# All rights reserved.
# This file is part of the Pycel Library, Licensed under GPLv3 (the 'License')
# You may not use this work except in compliance with the License.
# You may obtain a copy of the Licence at:
#   https://www.gnu.org/licenses/gpl-3.0.en.html

import pytest

import pycel.excellib
from pycel.excelcompiler import ExcelCompiler
from pycel.excelutil import (
    DIV0,
    NA_ERROR,
    NAME_ERROR,
    VALUE_ERROR,
)
from pycel.lib.function_helpers import load_to_test_module
from pycel.lib.text import (
    char,
    clean,
    code,
    concat,
    concatenate,
    exact,
    find,
    left,
    len_,
    lower,
    mid,
    proper,
    replace,
    rept,
    right,
    substitute,
    text as text_func,
    textjoin,
    trim,
    unichar,
    unicode,
    upper,
    value,
)

# dynamic load the lib functions from excellib and apply metadata
load_to_test_module(pycel.lib.text, __name__)


def test_text_ws(fixture_xls_copy):
    compiler = ExcelCompiler(fixture_xls_copy('text.xlsx'))
    result = compiler.validate_serialized()
    assert result == {}


@pytest.mark.parametrize(
    'number, expected', (
        (65, 'A'),
        (32, ' '),
        (126, '~'),
        (48, '0'),
        (1, '\x01'),
        (10, '\n'),
        (128, '€'),
        (129, '\x81'),
        (150, '–'),
        (200, 'È'),
        (233, 'é'),
        (255, 'ÿ'),
        (65.9, 'A'),
        ('65', 'A'),
        (True, '\x01'),
        (0, VALUE_ERROR),
        (256, VALUE_ERROR),
        (-1, VALUE_ERROR),
        ('x', VALUE_ERROR),
        (NA_ERROR, NA_ERROR),
    )
)
def test_char(number, expected):
    assert char(number) == expected


@pytest.mark.parametrize(
    'text, expected', (
        ('A', 65),
        ('Alphabet', 65),
        ('a', 97),
        (' ', 32),
        ('€', 128),
        ('\x81', 129),
        ('–', 150),
        ('é', 233),
        ('ÿ', 255),
        ('中', 63),
        ('😀', 63),
        (1, 49),
        (True, 84),
        ('', VALUE_ERROR),
        (DIV0, DIV0),
    )
)
def test_code(text, expected):
    assert code(text) == expected


@pytest.mark.parametrize('number', range(1, 256))
def test_code_of_char(number):
    assert code(char(number)) == number


@pytest.mark.parametrize(
    'args, expected', (
        ('a 1 abc'.split(), 'a1abc'),
        ('a Jan-00 abc'.split(), 'aJan-00abc'),
        ('a	#DIV/0! abc'.split(), DIV0),
        ('a	1 #DIV/0!'.split(), DIV0),
        ('a #NAME? abc'.split(), NAME_ERROR),
        (('a', True, 'abc'), 'aTRUEabc'),
        (('a', False, 'abc'), 'aFALSEabc'),
        (('a', 2, 'abc'), 'a2abc'),
    )
)
def test_concatenate(args, expected):
    assert concat(*args) == expected
    assert concatenate(*args) == expected
    assert concat(args) == expected
    assert concatenate(args) == VALUE_ERROR


@pytest.mark.parametrize(
    'text1, text2, expected', (
        ('word', 'word', True),
        ('Word', 'word', False),
        ('w ord', 'word', False),
    )
)
def test_exact(text1, text2, expected):
    assert exact(text1, text2) == expected


@pytest.mark.parametrize(
    'to_find, find_in, expected', (
        (2, 2.5, 1),
        ('.', 2.5, 2),
        (5, 2.5, 3),
        ('2', 2.5, 1),
        ('.', 2.5, 2),
        ('5', 2.5, 3),
        ('2', '2.5', 1),
        ('.', '2.5', 2),
        ('T', True, 1),
        ('U', True, 3),
        ('u', True, VALUE_ERROR),
        (DIV0, 'x' + DIV0, DIV0),
        ('V', DIV0, DIV0),
    )
)
def test_find(to_find, find_in, expected):
    assert find(to_find, find_in) == expected


@pytest.mark.parametrize(
    'to_find, find_in, start_num, expected', (
        ('a', 'abc', 1, 1),
        ('c', 'abc', 1, 3),
        ('c', 'abc', 3, 3),
        ('c', 'abc', 0, VALUE_ERROR),
        ('b', 'abcb', 0, VALUE_ERROR),
        ('a', 'abc', -1, VALUE_ERROR),
        ('a', 'abc', 4, VALUE_ERROR),
        ('c', 'abc', 2.5, 3),
        ('a', 'abc', 0.5, VALUE_ERROR),
        ('', 'abc', 3, 3),
        ('', 'abc', 4, VALUE_ERROR),
        ('', '', 1, VALUE_ERROR),
        ('a', 'abc', True, 1),
    )
)
def test_find_start_num(to_find, find_in, start_num, expected):
    assert find(to_find, find_in, start_num) == expected


@pytest.mark.parametrize(
    'text, num_chars, expected', (
        ('abcd', 5, 'abcd'),
        ('abcd', 4, 'abcd'),
        ('abcd', 3, 'abc'),
        ('abcd', 2, 'ab'),
        ('abcd', 1, 'a'),
        ('abcd', 0, ''),

        (1.234, 3, '1.2'),

        (True, 3, 'TRU'),
        (False, 2, 'FA'),

        ('abcd', -1, VALUE_ERROR),
        ('abcd', 'x', VALUE_ERROR),
        ('abcd', 'inf', VALUE_ERROR),
        ('abcd', 'nan', VALUE_ERROR),
        ('abcd', '1_0', VALUE_ERROR),
        ('abcd', '$3', 'abc'),
        ('abcd', '1,000', 'abcd'),
        ('abcd', '0,003', VALUE_ERROR),
        ('abcd', 'TRUE', VALUE_ERROR),
        ('abcd', True, 'a'),
        (DIV0, 1, DIV0),
        ('abcd', NAME_ERROR, NAME_ERROR),
    )
)
def test_left(text, num_chars, expected):
    assert left(text, num_chars) == expected


@pytest.mark.parametrize(
    'text, expected', (
        ('aBcD', 'abcd'),
        (1.234, '1.234'),
        (1, '1'),
        (True, 'true'),
        (False, 'false'),
        ('TRUe', 'true'),
        (DIV0, DIV0),
    )
)
def test_lower(text, expected):
    assert lower(text) == expected


@pytest.mark.parametrize(
    'text, start, count, expected', (
        (VALUE_ERROR, 2, 2, VALUE_ERROR),
        ('Romain', VALUE_ERROR, 2, VALUE_ERROR),
        ('Romain', 2, VALUE_ERROR, VALUE_ERROR),
        (DIV0, 2, 2, DIV0),
        ('Romain', DIV0, 2, DIV0),
        ('Romain', 2, DIV0, DIV0),

        ('Romain', 'x', 2, VALUE_ERROR),
        ('Romain', 2, 'x', VALUE_ERROR),

        ('Romain', 1, 2.1, 'Ro'),

        ('Romain', 0, 3, VALUE_ERROR),
        ('Romain', 1, -1, VALUE_ERROR),

        (1234, 2, 2, '23'),
        (12.34, 2, 2, '2.'),

        (True, 2, 2, 'RU'),
        (False, 2, 2, 'AL'),
        (None, 2, 2, ''),

        ('Romain', 2, 9, 'omain'),
        ('Romain', 2.1, 2, 'om'),
        ('Romain', 2, 2.1, 'om'),
    )
)
def test_mid(text, start, count, expected):
    assert mid(text, start, count) == expected


@pytest.mark.parametrize(
    'expected, old_text, start_num, num_chars, new_text', (
        ('AB CD_X_', 'AB CD', 7, 2, '_X_'),
        ('AB CD_X_', 'AB CD', 6, 2, '_X_'),
        ('AB C_X_', 'AB CD', 5, 2, '_X_'),
        ('AB _X_', 'AB CD', 4, 2, '_X_'),
        ('AB_X_D', 'AB CD', 3, 2, '_X_'),
        ('A_X_CD', 'AB CD', 2, 2, '_X_'),
        ('_X_ CD', 'AB CD', 1, 2, '_X_'),
        (VALUE_ERROR, 'AB CD', 0, 2, '_X_'),
        ('_X_', 'AB CD', 1, 6, '_X_'),
        ('_X_', 'AB CD', 1, 5, '_X_'),
        ('_X_D', 'AB CD', 1, 4, '_X_'),
        ('AB C_X_', 'AB CD', 5, 1, '_X_'),
        ('AB C_X_', 'AB CD', 5, 2, '_X_'),
        ('AB _X_D', 'AB CD', 4, 1, '_X_'),
        ('AB _X_', 'AB CD', 4, 2, '_X_'),
        ('AB_X_ CD', 'AB CD', 3, 0, '_X_'),
        (VALUE_ERROR, 'AB CD', 3, -1, '_X_'),
        ('_X_ CD', 'AB CD', True, 2, '_X_'),
        (VALUE_ERROR, 'AB CD', False, 2, '_X_'),
        ('AB_X_CD', 'AB CD', 3, True, '_X_'),
        ('AB_X_ CD', 'AB CD', 3, False, '_X_'),
        ('_X_ CD', 'AB CD', 1, 2, '_X_'),
        (VALUE_ERROR, 'AB CD', 0, 2, '_X_'),
        (DIV0, DIV0, 2, 2, '_X_'),
        (DIV0, 'AB CD', DIV0, 2, '_X_'),
        (DIV0, 'AB CD', 2, DIV0, '_X_'),
        (DIV0, 'AB CD', 2, 2, DIV0),
        ('A0CD', 'AB CD', 2, 2, '0'),
        ('AFALSECD', 'AB CD', 2, 2, 'FALSE'),
        ('T_X_E', 'TRUE', 2, 2, '_X_'),
        ('F_X_SE', 'FALSE', 2, 2, '_X_'),
        ('A_X_', 'A', 2, 2, '_X_'),
        ('1_X_1', '1.1', 2, 1, '_X_'),
        (VALUE_ERROR, '1.1', 'A', 1, '_X_'),
        (VALUE_ERROR, '1.1', 2, 'A', '_X_'),
        ('1_X_1', '1.1', 2.2, 1, '_X_'),
        ('1_X_1', '1.1', 2.9, 1, '_X_'),
        ('1._X_', '1.1', 3, 1, '_X_'),
        ('1_X_1', '1.1', 2, 1.5, '_X_'),
        ('1.0', '1.1', 3, 1, 0),
    )
)
def test_replace(expected, old_text, start_num, num_chars, new_text):
    assert replace(old_text, start_num, num_chars, new_text) == expected


@pytest.mark.parametrize(
    'text, num_chars, expected', (
        ('abcd', 5, 'abcd'),
        ('abcd', 4, 'abcd'),
        ('abcd', 3, 'bcd'),
        ('abcd', 2, 'cd'),
        ('abcd', 1, 'd'),
        ('abcd', 0, ''),
        ('abcd', 0.5, ''),
        ('abcd', 0.99, ''),
        ('abcd', 1.5, 'd'),
        ('abcd', 2.9, 'cd'),
        ('abcd', '0.5', ''),
        (123, 0.5, ''),

        (1234.1, 2, '.1'),

        (True, 3, 'RUE'),
        (False, 2, 'SE'),

        ('abcd', -1, VALUE_ERROR),
        ('abcd', -0.5, VALUE_ERROR),
        ('abcd', 'x', VALUE_ERROR),
        (VALUE_ERROR, 1, VALUE_ERROR),
        ('abcd', VALUE_ERROR, VALUE_ERROR),
    )
)
def test_right(text, num_chars, expected):
    assert right(text, num_chars) == expected


@pytest.mark.parametrize(
    'text, old_text, new_text, instance_num, expected', (
        ('abcdef', 'cd', '', None, 'abef'),
        ('abcdef', 'cd', 'X', None, 'abXef'),
        ('abcdef', 'cd', 'XY', None, 'abXYef'),
        ('abcdef', 'cd', '', True, VALUE_ERROR),
        ('abcdef', 'cd', '', 'PLUGH', VALUE_ERROR),

        ('abcdabcdab', 'a', 'X', 1, 'Xbcdabcdab'),
        ('abcdabcdab', 'a', 'X', 2, 'abcdXbcdab'),
        ('abcdabcdab', 'a', 'X', 3, 'abcdabcdXb'),
        ('abcdabcdab', 'ab', 'X', None, 'XcdXcdX'),
        ('abcdabcdab', 'ab', 'X', 0, VALUE_ERROR),
        ('abcdabcdab', 'ab', 'X', 1, 'Xcdabcdab'),
        ('abcdabcdab', 'ab', 'X', 2, 'abcdXcdab'),
        ('abcdabcdab', 'ab', 'X', 3, 'abcdabcdX'),
        ('abcdabcdab', 'ab', 'X', 4, 'abcdabcdab'),
        ('abcdabcdab', 'abc', 'X', 1, 'Xdabcdab'),
        ('abcdabcdab', 'abc', 'X', 2, 'abcdXdab'),

        ('abcdabcdab', 'cd', 'X', None, 'abXabXab'),
        ('abcdabcdab', 'cd', 'X', -1, VALUE_ERROR),
        ('abcdabcdab', 'cd', 'X', 0, VALUE_ERROR),
        ('abcdabcdab', 'cd', 'X', 1, 'abXabcdab'),
        ('abcdabcdab', 'cd', 'X', 2, 'abcdabXab'),
        ('abcdabcdab', 'cd', 'X', 3, 'abcdabcdab'),

        ('abc', '', 'X', None, 'abc'),
        ('abc', '', 'X', 1, 'abc'),
        ('abc', '', 'X', 0, VALUE_ERROR),
        ('', '', 'X', None, ''),

        (VALUE_ERROR, 'ab', 'X', None, VALUE_ERROR),
        ('abcdabcdab', DIV0, 'X', None, DIV0),
        ('abcdabcdab', 'ab', NAME_ERROR, None, NAME_ERROR),
        ('abcdabcdab', 'ab', 'X', NA_ERROR, NA_ERROR),

        (True, 'R', '', None, 'TUE'),
        (False, 'AL', '^', None, 'F^SE'),
        (False, 'AL', 1.2, None, 'F1.2SE'),
        (321.245, 21, 1.2, None, '31.2.245'),
    )
)
def test_substitute(text, old_text, new_text, instance_num, expected):
    assert substitute(text, old_text, new_text, instance_num) == expected


@pytest.mark.parametrize(
    'text_value, value_format, expected', (

        # Thousand separator
        ('12200000', '#,###', '12,200,000'),
        ('12200000', '0,000.00', '12,200,000.00'),

        # Number, currency, accounting
        ('1234.56', '0.00', '1234.56'),
        ('1234.56', '#,##0', '1,235'),
        ('1234.56', '#,##0.00', '1,234.56'),
        ('1234.56', '$#,##0', '$1,235'),
        ('1234.56', '$#,##0.00', '$1,234.56'),
        ('1234.56', '$ * #,##0', '$ 1,235'),
        ('1234.56', '$ * #,##0.00', '$ 1,234.56'),

        # '_' and the character after it show as one space
        ('1234', '#,##0_);(#,##0)', '1,234 '),
        ('-1234', '#,##0_);(#,##0)', '(1,234)'),
        ('0.5', '#,##0.00_);(#,##0.00)', '0.50 '),
        ('1234', '_(0_)', ' 1234 '),
        ('-1234', '_(0_)', '- 1234 '),
        ('1234', '_($* #,##0_);_($* (#,##0);_($* "-"??_);_(@_)', ' $1,234 '),
        ('-1234', '_($* #,##0_);_($* (#,##0);_($* "-"??_);_(@_)', ' $(1,234)'),
        ('0', '_($* #,##0_);_($* (#,##0);_($* "-"??_);_(@_)', ' $-   '),
        ('1234', '0 "x"_)', '1234 x '),
        ('1234', '#_)#', '123 4'),
        ('1234', '0_)%', '123400 %'),
        ('1234', '0__)', '1234 )'),
        ('1234', '0_\\', '1234 '),
        ('1234', '0_', VALUE_ERROR),
        ('1234', '0_"x"', VALUE_ERROR),
        ('0.5', 'hh_)mm', '12 00'),
        ('0.5', '[h]:mm_)', '12:00 '),
        ('ab', '_(@_)', ' ab '),

        # Months, days, years
        ('2021-01-05', 'm', '1'),
        ('2021-01-05', 'mm', '01'),
        ('2021-01-05', 'mmm', 'Jan'),
        ('2021-01-05', 'mmmm', 'January'),
        ('2021-01-05', 'mmmmm', 'J'),
        ('2021-01-05', 'd', '5'),
        ('2021-01-05', 'dd', '05'),
        ('2021-01-05', 'ddd', 'Tue'),
        ('2021-01-05', 'dddd', 'Tuesday'),
        ('2021-01-05', 'ddddd', 'Tuesday'),
        ('2021-01-05', 'y', '21'),
        ('2021-01-05', 'yy', '21'),
        ('2021-01-05', 'yyy', '2021'),
        ('2021-01-05', 'yyyy', '2021'),
        ('2021-01-05', 'yyyyy', '2021'),

        # Hours, minutes and seconds
        ('3:33 am', 'h', '3'),
        ('3:33 am', 'hh', '03'),
        ('3:33 pm', 'h', '15'),
        ('3:33 pm', 'hh', '15'),
        ('3:33 pm', 'm', '1'),
        ('3:33 pm', 'mm', '01'),
        ('3:33:03 pm', 's', '3'),
        ('3:33:30 am', 's', '30'),
        ('3:33:30 pm', 'ss', '30'),
        ('3:33 pm', 'h AM/PM', '3 pm'),
        ('3:33 am', 'h AM/PM', '3 am'),
        ('3:33 pm', 'h:mm AM/PM', '3:33 PM'),
        ('3:33:30 pm', 'h:mm:ss A/P', '3:33:30 P'),
        ('3:33 pm', 'h:mm:ss.00', '15:33:00.00'),
        ('3:22:33.67 pm', 'mm:ss.00', '22:33.67'),
        ('99:99', '', '99:99'),

        # Elapsed Time
        ('3:33 pm', '[h]:mm', '15:33'),
        ('3:33:14 pm', '[mm]:ss', '933:14'),
        ('3:33:14.78 pm', '[ss].00', '55994.78'),
        (39815.17021, '[hh]:mm', '955564:05'),
        ('-1', '[hh]', '-24'),
        ('-1', '[hh]:mm', VALUE_ERROR),
        ('-1', '[mm]', '-1440'),
        ('-1', '[mm]:ss', VALUE_ERROR),
        ('-1', '[ss]', '-86400'),
        ('-1', '[ss].000', VALUE_ERROR),
        ('2958466', '[hh]', '71003184'),  # > 9999-12-31 ok w/ elapsed
        ('2958466', 'hh', VALUE_ERROR),
        ('23:59.012345', '#.#######', '.0166552'),
        ('59:9999.0123', '#.########', '.15670153'),
        ('60:9999.012345', '#.###########', '60:9999.012345'),

        # a fraction of a second that rounds up to the next second
        (59.94 / 86400, 'mm:ss.0', '00:59.9'),
        (59.96 / 86400, 'mm:ss.0', '01:00.0'),
        (59.996 / 86400, 'mm:ss.00', '01:00.00'),
        (59.9996 / 86400, 'mm:ss.000', '01:00.000'),
        (59.96 / 86400, 'mm:ss', '00:59'),
        (59.96 / 86400, 'ss.0 ss.00', '59.9 59.96'),
        (0.96 / 86400, '[s].0', '1.0'),
        (3599.96 / 86400, '[mm]:ss.0', '60:00.0'),
        (1 + 86399.96 / 86400, '[h]:mm:ss.0', '48:00:00.0'),
        (43199.96 / 86400, 'h:mm:ss.0 AM/PM', '12:00:00.0 PM'),
        ('11:59:59.96 pm', '[h]:mm:ss.0', '24:00:00.0'),
        ('2023-12-31 23:59:59.96', 'yyyy-mm-dd hh:mm:ss.0', '2024-01-01 00:00:00.0'),
        (45291 + 86399.96 / 86400, 'ddd d-mmm-yy h:mm:ss.0 AM/PM', 'Mon 1-Jan-24 12:00:00.0 AM'),
        (59 + 86399.96 / 86400, 'yyyy-mm-dd hh:mm:ss.0', '1900-02-29 00:00:00.0'),
        (45292 - 1E-11, 'yyyy-mm-dd hh:mm:ss.000', '2024-01-01 00:00:00.000'),
        (2958465 + 86399.96 / 86400, 'yyyy-mm-dd hh:mm:ss.0', VALUE_ERROR),

        # Date & Time
        ('1989-12-31 15:30:00', 'MM/DD/YYYY', '12/31/1989'),
        ('1989-12-31', 'YYYY-MM-DD', '1989-12-31'),
        ('1989-12-31', 'YYYY/MM/DD', '1989/12/31'),
        (39815.17, 'dddd, mmmm dd, yyyy  hh:mm:ss', 'Friday, January 02, 2009  04:04:48'),
        (39815.17, 'dddd, mmmm dd, yyyy', 'Friday, January 02, 2009'),
        (0, 'dddd, mmmm d, yyyy', 'Saturday, January 0, 1900'),
        (59.5, 'ddd d-mmm-yyyy h:mm', 'Tue 28-Feb-1900 12:00'),
        (-5, 'dddd', VALUE_ERROR),
        (-0.4, 'ddd', VALUE_ERROR),
        (12345678, 'dddd', VALUE_ERROR),
        (2958465.5, 'dddd', 'Friday'),
        (2958466, 'ddd', VALUE_ERROR),
        ('1989-12-31 15:30:00', 'MM/DD/YYYY hh:mm AM/PM', '12/31/1989 03:30 pm'),

        # Percentage
        ('0.244740088392962', '0%', '24%'),
        ('0.244740088392962', '0.0%', '24.5%'),
        (0.285, '0%', '29%'),
        (-0.285, '0%', '-29%'),
        (1.2125, '0.0%', '121.3%'),
        (0.038735, '0.0%%', '387.4%%'),
        (1.005 * 100, '0', '101'),
        (0.1 + 0.2, '0.00000000000000000', '0.30000000000000000'),

        # General
        (1.5, 'General', '1.5'),
        (-3, 'general', '-3'),
        (0, 'GENERAL', '0'),
        (1234567, 'General', '1234567'),
        (123456789012, 'General', '1.23457E+11'),
        # rounding adds a digit, which no longer fits in 11 characters
        (99999999999.5, 'General', '1E+11'),
        (999999999999, 'General', '1E+12'),
        (True, 'General', 'TRUE'),
        ('abc', 'General', 'abc'),
        (-2.5, 'General\" kg\"', '-2.5 kg'),
        (-2.5, '\"n=\"General', '-n=2.5'),
        (-2.5, 'General;(General);\"zero\"', '(2.5)'),
        (0, 'General;(General);\"zero\"', 'zero'),
        (-2.5, '0.00;General', '2.5'),
        (-2.5, '[Red]General', '-2.5'),
        (-2.5, 'General%', '-2.5%'),
        (-2.5, 'General,', '-2.5,'),
        ('abc', 'General;General;General;\"t\"@', 'tabc'),
        (1, 'General0', VALUE_ERROR),
        (1, 'General General', VALUE_ERROR),
        (1, 'General@', VALUE_ERROR),
        ('0.244740088392962', '0.00%', '24.47%'),
        ('0.244740088392962', '0#,#%%%%%%%', '24,474,008,839,296%%%%%%%'),

        # text without formatting - returned as-is
        ('test', '', 'test'),
        (55, '', ''),
        (0, '', ''),
        ('-55', '', '-'),

        # non-numerics
        ('FALSE', '#.#', 'FALSE'),
        ('TRUE', '#.#', 'TRUE'),
        ('PLUGH', '#.#', 'PLUGH'),
        (None, 'hh', '00'),
        (None, '#', ''),
        (None, '#.##', '.'),

        # m is month
        ('2000-12-30 15:35', 'am/p', 'a12/p'),
        # dates are converted to serial numbers
        ('2021-01-01 10:3', '#.00000', '44197.41875'),

        # multiple fields
        ('-1', '##.00;##.0;"ZERO";->@<-', '1.0'),
        ('0', '##.00;##.0;"ZERO";->@<-', 'ZERO'),
        ('1', '##.00;##.0;"ZERO";->@<-', '1.00'),
        ('X', '##.00;##.0;"ZERO";->@<-', '->X<-'),

        # mixed fields
        (-1, '#,#ZZ.##', '-1ZZ.'),
        (None, '#,#"ZZ"#.0z00', 'ZZ.0z00'),
        ('0', '#,#"ZZ"#.0z00', 'ZZ.0z00'),
        ('', '#,#"ZZ"#.0z00', ''),
        (-1, 'w;x@', '-w'),
        (0, '@', '0'),
        (1.5, '@', '1.5'),
        (-1.5, '@ x', '-1.5'),
        (1 / 3, '@', '0.333333333'),
        (12345678901.5, '@', '12345678902'),
        (123456789012, '@', '1.23457E+11'),
        (2e-9, '@', '0.000000002'),
        (2.1115915e-5, '@', '2.11159E-05'),
        (1e-10, '@', '1E-10'),
        (1.23456789e99, '@', '1.2346E+99'),
        ('12', '"a"@"b"', '12'),
        ('abc', '"a"@"b"', 'aabcb'),
        (890123.456789, ',#.00.0', ',890123.45.7'),
        (890123.456789, '.#', '890123.5'),
        (890123.456789, '%#', '%89012346'),
        (890123.456789, '%#%#%', '%89012345678%9%'),
        (890123.456789, '%#%#%#%', '%890123456789%0%0%'),
        ('1234.56', '.#', '1234.6'),
        ('1234.56', '.##', '1234.56'),
        ('1234.56', '.##0', '1234.560'),
        (2.5, '0', '3'),
        (-2.5, '0', '-3'),
        (1234.5, '#,##0', '1,235'),
        (0.125, '0.00', '0.13'),
        (2.675, '0.00', '2.68'),

        # a single section shows no minus sign when the value rounds to zero
        (-0.4, '0', '0'),
        (-0.004, '0.00', '0.00'),
        (-0.004, '#,##0', '0'),
        (-0.4, '#', ''),
        (-0.4, '$#', '$'),
        (-0.00001, '0%', '0%'),
        (-0.00001, '0.0%', '0.0%'),
        (-1E-20, '0.00', '0.00'),
        (-0.005, '0.00', '-0.01'),
        (-0.5, '0', '-1'),
        (-0.004, '0.00;(0.00)', '(0.00)'),

        # each comma after the last digit placeholder divides by 1000
        (1234567, '0,', '1235'),
        (1234567, '#,##0,', '1,235'),
        (1234567, '#,##0,,', '1'),
        (1234567, '0.0,,', '1.2'),
        (1234567, '0,.0', '1234.6'),
        (1234567, '#,##0,"K"', '1,235K'),
        (1234567, '0.0,,"M"', '1.2M'),
        (1234567, '0,%', '123457%'),
        (1234567, '0,,,', '0'),
        (-1234567, '#,##0,', '-1,235'),
        (-1234567, '0,;-0,;"z"', '-1235'),
        (1500, '#,', '2'),
        (-499, '0,', '0'),
        (0, '#,', ''),
        # a comma that is not after the last digit placeholder does not scale
        (1234567, '0%,', '123456700%,'),
        (1234567, '0,"x"0', '123456x7'),
        (1234567, '0.0,0', '1234567.00'),
        (1234567, '0", "', '1234567, '),

        # leading zeros get the thousands separators too
        (12, '0,000', '0,012'),
        (12, '00,000', '00,012'),
        (0, '000,000', '000,000'),
        (5, '#,#00', '05'),
        (1234, '00,000', '01,234'),
        (1234567, '00,000', '1,234,567'),
        (12.345, '0,000.00', '0,012.35'),
        (5, '000,000.00', '000,005.00'),
        (0.5, '0,000%', '0,050%'),
        (-12, '00,000', '-00,012'),
        (-12, '00,000;(00,000)', '(00,012)'),
        (1500, '00,000,', '00,002'),
        (12, '"$"00,000', '$00,012'),
        (12, '00,000.##', '00,012.'),

        # an unused '?' shows a space, and so does its thousands separator
        (1.5, '0.0?', '1.5 '),
        (12.25, '0.0?', '12.25'),
        (0, '0.??', '0.  '),
        (1234.5, '0.00??', '1234.50  '),
        (5, '??0', '  5'),
        (-1.5, '??0', '-  2'),
        (0.5, '?.0', ' .5'),
        (0.5, '#,##?.??', ' .5 '),
        (1.5, '0.?? "kg"', '1.5  kg'),
        (0.05, '?0%', ' 5%'),
        (12.25, '??,??0', '    12'),
        (0, '?,???', '     '),
        (5, '?,000', '  005'),
        (5, '?,##0', '  5'),
        (12.25, '0,???', '0, 12'),
        (1234.5, '??,???,??0', '     1,235'),
        (-1.5, '"$"?,??0.00', '-$    1.50'),

        # a section left empty after its ';' shows nothing
        (-5, '0;', ''),
        (-0.4, '0.0;', ''),
        (-5, '"x";', ''),
        (-5, ';', ''),
        (5, '0;;', '5'),
        (-5, '0;;', ''),
        (0, '0;;', ''),
        (0, '0;-0;', ''),
        (0, '0.00;;', ''),
        ('a', '0;;;', ''),
        (0, '0;-0;;@', ''),
        ('a', '0;-0;;@', 'a'),

        # colors are left out
        (-1234.5, '#,##0.00;[Red]-#,##0.00', '-1,234.50'),
        (1234.5, '[Blue]#,##0.00;[Red]-#,##0.00', '1,234.50'),
        (-5, '0;[RED](0)', '(5)'),
        (5, '[Magenta]0', '5'),
        (5, '[Color10]0', '5'),
        (5, '[color56]0', '5'),
        (0, '0;-0;[Green]"zero"', 'zero'),
        ('a', '0;-0;0;[Cyan]@', 'a'),
        (1.5, '[Red][h]:mm', '36:00'),
        (5, '[Red] 0', ' 5'),
        (5, '[Red ]0', '5'),
        (5, '[Color01]0', '5'),
        (5, '[Color 1]0', '5'),
        (5, '0[Red]', '5'),
        (-5, '[Red]0;[Red]0', '5'),
        (5, '[Red]0[Blue]', VALUE_ERROR),
        (5, '[Color0]0', VALUE_ERROR),
        (5, '[Color57]0', VALUE_ERROR),
        (5, '[Pink]0', VALUE_ERROR),

        # currency symbol and locale id, as Excel stores them in number formats
        (1234, '[$$-409]#,##0', '$1,234'),
        (-1234, '[$$-409]#,##0', '-$1,234'),
        (1234.5, '#,##0.00 [$€-407]', '1,234.50 €'),
        (5, '[$USD] 0', 'USD 5'),
        (5, '[$€-x-euro2] 0', '€ 5'),
        (45000, '[$-407]mmmm', VALUE_ERROR),
        (5, '[$£-809]0;[Red]-[$£-809]0', '£5'),
        (45000, '[$-409]d-mmm-yy', '15-Mar-23'),
        (45000, '[$-F409]dddd', 'Wednesday'),
        (0.75, '[$-409]h:mm AM/PM;@', '6:00 PM'),

        # scientific notation
        (12345.678, '0.00E+00', '1.23E+04'),
        (0.000123, '0.00E+00', '1.23E-04'),
        (-0.00045, '0.00E+00', '-4.50E-04'),
        (0, '0.00E+00', '0.00E+00'),
        (1E+100, '0.00E+00', '1.00E+100'),
        (12345.678, '0.0E-0', '1.2E4'),
        (0.000123, '0.0E-0', '1.2E-4'),
        (12345.678, '0.00e+00', '1.23e+04'),
        (12345.678, '0.00E+000', '1.23E+004'),
        (-5000000000, '0E-#0#', '-5E09'),
        (5, '0E-#', '5E0'),
        (99999, '0E+0', '1E+5'),
        (1E+15, '#.##E+00', '1.E+15'),
        (99999, '?.??E+00', '1.  E+05'),
        (12345.678, '##0.0E+0', '12.3E+3'),
        (1E-100, '##0.0E+0', '100.0E-102'),
        (0.5, '#,##0.00E+00', '5,000.00E-04'),
        (12345.678, '00.0E+00', '01.2E+04'),
        (5, '.00E+00', '.50E+01'),
        (0, '#0.0E+0', '00.0E+0'),
        (-0.00045, '0.00E+00;(0.00E+00)', '(4.50E-04)'),
        (-0.00045, '"x"0.0E+0', '-x4.5E-4'),
        (12345.678, '0.0"x"0E+0', '1.2x3E+4'),
        (12345.678, '0.0E+0"y"', '1.2E+4y'),
        (12345.678, '#,##0,E+0', '1E+4'),
        ('a', '0.0E+0;@', 'a'),
        (5, '0E+?', VALUE_ERROR),
        (5, '0E+', VALUE_ERROR),
        (5, 'E+0', VALUE_ERROR),
        (5, '0E+0E+0', VALUE_ERROR),
        (5, '0E+0 0', VALUE_ERROR),
        (12345, '0E+0,', '1E+4'),
        (5, '0.00%E+00', VALUE_ERROR),
        (5, '[Red]0E+0', VALUE_ERROR),
        (5, '0E+0;[Red]-0E+0', VALUE_ERROR),

        # format parse errors
        (0, '\\', VALUE_ERROR),
        (5, '0;;;;', VALUE_ERROR),
        (5, '@;', VALUE_ERROR),
        (0, 'a\\a', 'aa'),
        (0, '[', VALUE_ERROR),
        (0, '[h', VALUE_ERROR),
        (0, '[hm]', VALUE_ERROR),
        (0, '#@', VALUE_ERROR),
        (0, '#m', VALUE_ERROR),
        (0, 'm@', VALUE_ERROR),
        (0, '@;@', VALUE_ERROR),
        (0, '@;#', VALUE_ERROR),
        ('', '0.00*', VALUE_ERROR),
    )
)
def test_text(text_value, value_format, expected):
    assert text_func(text_value, value_format).lower() == expected.lower()


@pytest.mark.parametrize(
    'text, expected', (
        ('ABCD', 'ABCD'),
        ('AB CD', 'AB CD'),
        ('AB  CD', 'AB CD'),
        ('AB   CD   EF', 'AB CD EF'),
        ('  AB CD  ', 'AB CD'),
        ('   leading', 'leading'),
        ('trailing   ', 'trailing'),
        ('  AB  CD  ', 'AB CD'),
        ('   ', ''),
        ('\tAB\t', '\tAB\t'),
        ('\nAB\n', '\nAB\n'),
        ('\xa0AB\xa0', '\xa0AB\xa0'),
        (' \tAB\t ', '\tAB\t'),
        (1.234, '1.234'),
        (1, '1'),
        (True, 'TRUE'),
        (False, 'FALSE'),
        ('tRUe', 'tRUe'),
        (DIV0, DIV0),
    )
)
def test_trim(text, expected):
    assert trim(text) == expected


@pytest.mark.parametrize(
    'number, expected', (
        (65, 'A'),
        (32, ' '),
        (233, 'é'),
        (8364, '€'),
        (20013, '中'),
        (128512, '😀'),
        (131072, '\U00020000'),
        (0x10FFFD, '\U0010FFFD'),
        (65.7, 'A'),
        ('66', 'B'),
        (0, VALUE_ERROR),
        (-1, VALUE_ERROR),
        (0x110000, VALUE_ERROR),
        (0xD800, NA_ERROR),
        (0xDFFF, NA_ERROR),
        ('x', VALUE_ERROR),
        (DIV0, DIV0),
    )
)
def test_unichar(number, expected):
    assert unichar(number) == expected


@pytest.mark.parametrize(
    'text, expected', (
        ('A', 65),
        ('Alphabet', 65),
        ('é', 233),
        ('e\u0301', 101),
        ('€', 8364),
        ('中', 20013),
        ('😀', 128512),
        ('\ufeff', 65279),
        (1, 49),
        (True, 84),
        ('', VALUE_ERROR),
        (NA_ERROR, NA_ERROR),
    )
)
def test_unicode(text, expected):
    assert unicode(text) == expected


@pytest.mark.parametrize('number', (1, 65, 233, 8364, 55295, 57344, 128512, 0x10FFFF))
def test_unicode_of_unichar(number):
    assert unicode(unichar(number)) == number


@pytest.mark.parametrize(
    'text, expected', (
        ('aBcD', 'ABCD'),
        (1.234, '1.234'),
        (1, '1'),
        (True, 'TRUE'),
        (False, 'FALSE'),
        ('tRUe', 'TRUE'),
        (DIV0, DIV0),
    )
)
def test_upper(text, expected):
    assert upper(text) == expected


@pytest.mark.parametrize(
    'param, expected', (
        (0, 0),
        (2, 2),
        (2.1, 2.1),
        (-2.1, -2.1),
        ('-2.1', -2.1),
        ('3', 3),
        ('3.', 3),
        ('3.0', 3),
        ('.01', 0.01),
        ('1E5', 100000),
        ('1,234.5', 1234.5),
        ('12%', 0.12),
        ('-$12.50', -12.5),
        ('$', VALUE_ERROR),
        ('01,000', 1000),
        ('0,000', VALUE_ERROR),
        ('$5%', VALUE_ERROR),
        ('$1,000.5%', VALUE_ERROR),
        ('(5)', -5),
        (' ( 5 ) ', -5),
        ('($1,000.50)', -1000.5),
        ('$(5)', -5),
        ('(5%)', -0.05),
        ('(5)%', -0.05),
        ('(1.5E-2)', -0.015),
        ('(-5)', VALUE_ERROR),
        ('(+5)', VALUE_ERROR),
        ('()', VALUE_ERROR),
        ('((5))', VALUE_ERROR),
        ('(5', VALUE_ERROR),
        ('5)', VALUE_ERROR),
        ('$($5)', VALUE_ERROR),
        ('($5%)', VALUE_ERROR),
        ('(5%)%', VALUE_ERROR),
        ('$ 5', 5),
        ('- $ 1,000', -1000),
        ('$-12.50', -12.5),
        ('$ +5', 5),
        ('5 %', 0.05),
        ('- 5 %', -0.05),
        ('%5', 0.05),
        ('-%5', -0.05),
        ('% -5', -0.05),
        ('$ (5)', -5),
        ('%(5)', -0.05),
        ('(%5)', -0.05),
        ('(5 %)', -0.05),
        ('-$-5', VALUE_ERROR),
        ('- -5', VALUE_ERROR),
        ('%5%', VALUE_ERROR),
        ('$%5', VALUE_ERROR),
        ('5$', VALUE_ERROR),
        ('5-', VALUE_ERROR),
        ('%(-5)', VALUE_ERROR),
        ('1,0000', 10000),
        ('1000,000', 1000000),
        ('12,345,6789.5', 123456789.5),
        ('-$1,0000', -10000),
        ('(1,0000)', -10000),
        ('1,0000e3', 10000000),
        ('1,000,0', VALUE_ERROR),
        ('1,2,3', VALUE_ERROR),
        ('0,0000', VALUE_ERROR),
        ('1,,000', VALUE_ERROR),
        ('1.5,000', VALUE_ERROR),
        ('2024-03-05', 45356),
        ('3/5/2024', 45356),
        ('12:00', 0.5),
        ('00:00', 0),
        (' 6:00 PM ', 0.75),
        ('2024-03-05 18:00', 45356.75),
        ('3/5/2024 6:00 PM', 45356.75),
        ('1 1/2', 1.5),
        ('-1 1/4', -1.25),
        ('0 3/4', 0.75),
        (' 2 1/2 ', 2.5),
        ('10 5/8', 10.625),
        ('1 1/0', VALUE_ERROR),
        ('1 1/x', VALUE_ERROR),
        ('1 1/2/3', VALUE_ERROR),
        ('X 12:00', VALUE_ERROR),
        ('12:00 X', VALUE_ERROR),
        ('Jan', VALUE_ERROR),
        (None, 0),
        ('X', VALUE_ERROR),
        ('`1', VALUE_ERROR),
        ('nan', VALUE_ERROR),
        ('-inf', VALUE_ERROR),
        ('Infinity', VALUE_ERROR),
        ('1_000', VALUE_ERROR),
        (False, VALUE_ERROR),
        (True, VALUE_ERROR),
        (NA_ERROR, NA_ERROR),
        (DIV0, DIV0),
    )
)
def test_value(param, expected):
    assert value(param) == expected


@pytest.mark.parametrize(
    'param, expected', (
        ('A', 1),
        ('BB', 2),
        (3.0, 1),
        (True, 4),
        (False, 5),
        (None, 0),
        (NA_ERROR, NA_ERROR),
        (DIV0, DIV0),
        (0.00001, 7),
        (0.1 + 0.2, 3),
    )
)
def test_len_(param, expected):
    assert len_(param) == expected


@pytest.mark.parametrize(
    'value, expected', (
        # the examples of the Excel documentation
        ('this is a TITLE', 'This Is A Title'),
        ('2-way street', '2-Way Street'),
        ('76BudGet', '76Budget'),

        ("don't", "Don'T"),
        ('élan', 'Élan'),
        (12.5, '12.5'),
        (True, 'True'),
        (None, ''),
        (DIV0, DIV0),
        ((('a', 'b'), ), (('A', 'B'), )),
    )
)
def test_proper(value, expected):
    assert proper(value) == expected


@pytest.mark.parametrize(
    'value, number, expected', (
        ('ab', 3, 'ababab'),
        ('ab', 2.9, 'abab'),
        ('ab', 0, ''),
        ('ab', '2', 'abab'),
        ('ab', -1, VALUE_ERROR),
        ('ab', 'x', VALUE_ERROR),
        (1.5, 2, '1.51.5'),
        (None, 5, ''),
        ('a', 32767, 'a' * 32767),
        ('a', 32768, VALUE_ERROR),
        (DIV0, 2, DIV0),
        ('*', ((1, 2), ), (('*', '**'), )),
    )
)
def test_rept(value, number, expected):
    assert rept(value, number) == expected


@pytest.mark.parametrize(
    'args, expected', (
        ((', ', True, 'a', 'b'), 'a, b'),
        ((',', True, (('a', None), ('', 1.5), (True, 0)), 'z'), 'a,1.5,TRUE,0,z'),
        ((',', False, (('a', None), ('', 1.5)), 'z'), 'a,,,1.5,z'),
        ((((',', ';'), ), True, ((1, 2, 3, 4), )), '1,2;3,4'),
        ((None, True, 'a', 'b'), 'ab'),
        ((0, True, 'a', 'b'), 'a0b'),
        ((',', 1, 'a', None, 'b'), 'a,b'),
        ((',', 'false', 'a', None, 'b'), 'a,,b'),
        ((',', None, 'a', None, 'b'), 'a,,b'),
        ((',', 'x', 'a'), VALUE_ERROR),
        ((',', True, None), ''),
        ((',', True, 'a' * 20000, 'b' * 20000), VALUE_ERROR),
        ((',', True, 'a', ((1, NA_ERROR), )), NA_ERROR),
    )
)
def test_textjoin(args, expected):
    assert textjoin(*args) == expected


def test_clean():
    assert clean('a\nb\tc\x07 é') == 'abc é'
    assert clean(1.5) == '1.5'
    assert clean(DIV0) == DIV0
