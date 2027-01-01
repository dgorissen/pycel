# -*- coding: UTF-8 -*-
#
# Copyright 2011-2021 by Dirk Gorissen, Stephen Rauch and Contributors
# All rights reserved.
# This file is part of the Pycel Library, Licensed under GPLv3 (the 'License')
# You may not use this work except in compliance with the License.
# You may obtain a copy of the Licence at:
#   https://www.gnu.org/licenses/gpl-3.0.en.html

import pytest

import pycel.lib.engineering
from pycel.excelutil import (
    coerce_to_number,
    DIV0,
    EMPTY,
    ERROR_CODES,
    NA_ERROR,
    NUM_ERROR,
    VALUE_ERROR,
)
from pycel.lib import engineering
from pycel.lib.engineering import (
    bitand,
    bitlshift,
    bitor,
    bitrshift,
    bitxor,
    erf,
)
from pycel.lib.function_helpers import load_to_test_module

# dynamic load the lib functions from engineering and apply metadata
load_to_test_module(pycel.lib.engineering, __name__)

MAX_BASE_2 = engineering._SIZE_MASK[2]
MAX_BASE_8 = engineering._SIZE_MASK[8]
MAX_BASE_16 = engineering._SIZE_MASK[16]


def compare_result(expected, result):
    expected = coerce_to_number(expected)
    result = coerce_to_number(result)
    if isinstance(expected, (int, float)) and isinstance(result, (int, float)):
        return pytest.approx(expected) == result
    else:
        return expected == result


@pytest.mark.parametrize(
    'value, base, expected', (
        ('0', 2, '0.0'),
        (0, 8, '0.0'),
        (0, 16, '0.0'),
        ('111111111', 2, 511.0),
        ('7777777777', 8, '-1.0'),
        ('9999999999', 16, -439804651111.0),
        (3.5, 2, '#NUM!'),
        (3.5, 8, '#NUM!'),
        ('3.5', 16, '#NUM!'),
        ('1000000000', 2, '-512.0'),
        ('11111111111', 8, '#NUM!'),
        ('11111111111', 16, '#NUM!'),
        (-1, 2, '#NUM!'),
        (-1, 8, '#NUM!'),
        (-1, 16, '#NUM!'),
        (None, 2, '0.0'),
        (None, 8, '0.0'),
        (None, 16, '0.0'),
        ('xyzzy', 2, '#NUM!'),
        ('a', 8, '#NUM!'),
        ('f10000001f', 16, -64424509409),
        (True, 2, '#VALUE!'),
        (True, 8, '#VALUE!'),
        (True, 16, '#VALUE!'),
    )
)
def test_base2dec(value, base, expected):
    assert compare_result(expected, engineering._base2dec(value, base))

    mapped = {2: engineering.bin2dec, 8: engineering.oct2dec, 16: engineering.hex2dec}
    assert compare_result(expected, mapped[base](value))


@pytest.mark.parametrize(
    'value, base, expected', (
        ('', 2, 0),
        ('', 8, 0),
        ('', 16, 0),
        ('0x1F', 16, '#NUM!'),
        ('0X1F', 16, '#NUM!'),
        ('0b101', 2, '#NUM!'),
        ('0o17', 8, '#NUM!'),
        (' 1F', 16, '#NUM!'),
        ('1F ', 16, '#NUM!'),
        ('\t1', 2, '#NUM!'),
        ('+10', 8, '#NUM!'),
        ('-1', 16, '#NUM!'),
        ('1_0', 2, '#NUM!'),
        ('1_0', 16, '#NUM!'),
        ('\u0661', 16, '#NUM!'),
        ('ff', 16, 255),
    )
)
def test_base2dec_digits_only(value, base, expected):
    # Python's int() takes a sign, spaces, underscores, a 0x / 0b / 0o
    # prefix and non ASCII digits, Excel takes only the base's digits
    assert compare_result(expected, engineering._base2dec(value, base))
    for base_out in (2, 8, 16):
        expected_out = expected if isinstance(expected, str) else '0'
        if value == 'ff':
            expected_out = {2: '11111111', 8: '377', 16: 'FF'}[base_out]
        assert expected_out == engineering._base2base(
            value, base_in=base, base_out=base_out)


@pytest.mark.parametrize('value', tuple(ERROR_CODES))
def test_base2dec_errors(value):
    for base in (2, 8, 16):
        assert compare_result(value, engineering._base2dec(value, base))


@pytest.mark.parametrize(
    'value, base, expected', (
        (MAX_BASE_2, 2, '#NUM!'),
        (MAX_BASE_8, 8, '#NUM!'),
        (MAX_BASE_16, 16, '#NUM!'),
        (MAX_BASE_2 - 1, 2, '111111111'),
        (MAX_BASE_8 - 1, 8, '3777777777'),
        (MAX_BASE_16 - 1, 16, '7FFFFFFFFF'),
        (-MAX_BASE_2, 2, '1000000000'),
        (-MAX_BASE_8, 8, '4000000000'),
        (-MAX_BASE_16, 16, '8000000000'),
        (-MAX_BASE_2 - 1, 2, '#NUM!'),
        (-MAX_BASE_8 - 1, 8, '#NUM!'),
        (-MAX_BASE_16 - 1, 16, '#NUM!'),
        ('xyzzy', 2, '#VALUE!'),
        ('xyzzy', 8, '#VALUE!'),
        ('xyzzy', 16, '#VALUE!'),
        (True, 2, '#VALUE!'),
        (True, 8, '#VALUE!'),
        (True, 16, '#VALUE!'),
        (None, 8, '#NUM!'),
    )
)
def test_dec2base(value, base, expected):
    assert compare_result(expected, engineering._dec2base(value, base=base))

    mapped = {2: engineering.dec2bin, 8: engineering.dec2oct, 16: engineering.dec2hex}
    assert compare_result(expected, mapped[base](value))


@pytest.mark.parametrize(
    'value, base, places, expected', (
        (100, 2, 1, '#NUM!'),
        (100, 8, 1, '#NUM!'),
        (100, 16, 1, '#NUM!'),
        (None, 2, 3, '000'),
        (None, 8, 0, '#NUM!'),
        (None, 16, 1, '0'),
        (9, 2, 10, '0000001001'),
        (9, 2, 11, '#NUM!'),
        (9, 8, 11, '#NUM!'),
        (9, 16, 11, '#NUM!'),
        (-100, 2, 3, '1110011100'),
        (-100, 8, 1, '7777777634'),
        (-54, 16, 2, 'FFFFFFFFCA'),
        (-1, 2, 10, '1111111111'),
        (-1, 2, 0, '#NUM!'),
        (-1, 16, 11, '#NUM!'),
    )
)
def test_dec2base_places(value, base, places, expected):
    assert compare_result(expected,
                          engineering._dec2base(value, base=base, places=places))


@pytest.mark.parametrize(
    'value, expected', (
        ('1.5', '1'),
        ('1e1', 'A'),
        ('1,000', '3E8'),
        ('$10', 'A'),
        ('10%', '0'),
        ('-1.5', 'FFFFFFFFFF'),
        ('(5)', 'FFFFFFFFFB'),
        ('  -$5  ', 'FFFFFFFFFB'),
        (' 10', 'A'),
        ('+10', 'A'),
        ('-0.5', '0'),
        ('549755813887.9', '7FFFFFFFFF'),
        ('-549755813888.5', '8000000000'),
        ('549755813888', NUM_ERROR),
        ('1_0', VALUE_ERROR),
        ('0x10', VALUE_ERROR),
        ('TRUE', VALUE_ERROR),
        ('5-', VALUE_ERROR),
        ('1 000', VALUE_ERROR),
        ('nan', VALUE_ERROR),
        ('inf', VALUE_ERROR),
        ('1e308', VALUE_ERROR),
        ('1e400', VALUE_ERROR),
        (' ', VALUE_ERROR),
        ('', VALUE_ERROR),
    )
)
def test_dec2base_number_text(value, expected):
    # numeric text is read as in other numeric arguments, then truncated
    assert engineering.dec2hex(value) == expected


@pytest.mark.parametrize(
    'value, places, expected', (
        (10, '4', '000A'),
        (10, ' 4 ', '000A'),
        (10, '4.9', '000A'),
        (10, 4.9, '000A'),
        (10, '1e1', '000000000A'),
        (10, '$4', '000A'),
        (10, 1.5, 'A'),
        (255, 1.9, NUM_ERROR),
        (10, '(4)', NUM_ERROR),
        (10, '40%', NUM_ERROR),
        (10, 0.5, NUM_ERROR),
        (10, EMPTY, NUM_ERROR),
        (10, 'x', VALUE_ERROR),
        (10, '', VALUE_ERROR),
        (10, '1_0', VALUE_ERROR),
        (10, 'TRUE', VALUE_ERROR),
        (10, True, VALUE_ERROR),
        (10, False, VALUE_ERROR),
        (10, NA_ERROR, NA_ERROR),
        (-10, '1', 'FFFFFFFFF6'),
        (-10, 'x', VALUE_ERROR),
        (-10, True, VALUE_ERROR),
        (-10, 0, NUM_ERROR),
        (-10, -1, NUM_ERROR),
        (-10, 11, NUM_ERROR),
        (-10, NA_ERROR, NA_ERROR),
        # places is checked before number
        ('x', 0, NUM_ERROR),
        (1E15, 'x', VALUE_ERROR),
        (NA_ERROR, 'x', VALUE_ERROR),
        ('x', NA_ERROR, NA_ERROR),
        (1, ((1, 2),), VALUE_ERROR),
    )
)
def test_dec2base_places_arg(value, places, expected):
    assert engineering.dec2hex(value, places) == expected


@pytest.mark.parametrize(
    'func, value, places, expected', (
        ('hex2bin', '1', '2', '01'),
        ('hex2bin', '1', 'x', VALUE_ERROR),
        ('hex2bin', 'FFFFFFFFFF', True, VALUE_ERROR),
        ('hex2bin', 'FFFFFFFFFF', 'x', VALUE_ERROR),
        ('hex2bin', 'FFFFFFFFFF', 0, NUM_ERROR),
        ('hex2bin', 'FFFFFFFFFF', 11, NUM_ERROR),
        ('hex2bin', 'G', True, VALUE_ERROR),
        ('bin2hex', '1', '3', '001'),
        ('oct2hex', '1', '3.7', '001'),
        ('oct2bin', '7', '$3', '111'),
        ('hex2oct', 'A', NA_ERROR, NA_ERROR),
        ('bin2oct', '12', 'x', VALUE_ERROR),
        ('bin2oct', '12', 0, NUM_ERROR),
    )
)
def test_base2base_places_arg(func, value, places, expected):
    assert getattr(engineering, func)(value, places) == expected


@pytest.mark.parametrize('value', tuple(ERROR_CODES))
def test_dec2base_errors(value):
    for base in (2, 8, 16):
        assert compare_result(value, engineering._dec2base(value, base=base))


@pytest.mark.parametrize(
    'value, bases, expected', (
        ('111111111', (2, 8), '777'),
        ('111111111', (2, 16), '1FF'),
        ('7777777777', (8, 2), '1111111111'),
        ('7777777777', (8, 16), 'FFFFFFFFFF'),
        ('9999999999', (16, 2), '#NUM!'),
        ('9999999999', (16, 8), '#NUM!'),
        ('1000000000', (2, 8), '7777777000'),
        ('1000000000', (2, 16), 'FFFFFFFE00'),
        ('11111111111', (8, 2), '#NUM!'),
        ('11111111111', (8, 16), '#NUM!'),
        ('11111111111', (16, 2), '#NUM!'),
        ('11111111111', (16, 8), '#NUM!'),
        (None, (2, 8), '#NUM!'),
        (None, (2, 16), '#NUM!'),
        (None, (8, 2), '0'),
        (None, (8, 16), '0'),
        (None, (16, 2), '0'),
        (None, (16, 8), '0'),
        ('fffffffffe', (2, 8), '#NUM!'),
        ('fffffffffe', (2, 16), '#NUM!'),
        ('a', (8, 2), '#NUM!'),
        ('a', (8, 16), '#NUM!'),
        ('fffffffffe', (16, 2), '1111111110'),
        ('fffffffffe', (16, 8), '7777777776'),
    )
)
def test_base2base(value, bases, expected):
    base_in, base_out = bases
    assert compare_result(expected, engineering._base2base(
        value, base_in=base_in, base_out=base_out))

    mapped = {
        (2, 8): engineering.bin2oct,
        (2, 16): engineering.bin2hex,
        (8, 2): engineering.oct2bin,
        (8, 16): engineering.oct2hex,
        (16, 2): engineering.hex2bin,
        (16, 8): engineering.hex2oct,
    }
    assert compare_result(expected, mapped[bases](value))


@pytest.mark.parametrize(
    'value, expected', (
        (True, '#VALUE!'),
        (-1, '#NUM!'),
        ('-1', '#NUM!'),
        ('3.5', '#NUM!'),
        (3.5, '#NUM!'),
        ('0', '0'),
        (0, '0'),
    )
)
def test_base2base_all_bases(value, expected):
    for base_in in (2, 8, 16):
        for base_out in (2, 8, 16):
            if base_in != base_out:
                assert compare_result(
                    expected, engineering._base2base(
                        value, base_in=base_in, base_out=base_out))


@pytest.mark.parametrize('value', tuple(ERROR_CODES))
def test_base2base_errors(value):
    for base_in in (2, 8, 16):
        for base_out in (2, 8, 16):
            assert compare_result(value, engineering._base2base(
                value, base_in=base_in, base_out=base_out))


@pytest.mark.parametrize(
    'op_x, op_y, expected', (
        (32, 48, 32),
        (1, 2, 0),
        (DIV0, 1, DIV0),
        (1, DIV0, DIV0),
        ('er', 1, VALUE_ERROR),
        (2, 'ze', VALUE_ERROR),
        (NUM_ERROR, 1, NUM_ERROR),
        (1, NUM_ERROR, NUM_ERROR),
        (-1, 1, NUM_ERROR),
        (1, -1, NUM_ERROR),
        (2.0, 3, 2),
        (2**48 - 1, 1, 1),
        (1.5, 1, NUM_ERROR),
        (1, 1.5, NUM_ERROR),
        (1e-10, 1, NUM_ERROR),
        (2**48, 1, NUM_ERROR),
        (1, 2**48, NUM_ERROR),
    )
)
def test_bitand(op_x, op_y, expected):
    assert bitand(op_x, op_y) == expected


@pytest.mark.parametrize(
    'number, pos, expected', (
        (6, 1, 12),
        (6, -1, 3),
        (6, 0, 6),
        ('er', 1, VALUE_ERROR),
        (2, 'ze', VALUE_ERROR),
        (-1, 0, NUM_ERROR),
        (2**48, 0, NUM_ERROR),
        (6, 54, NUM_ERROR),
        (6, -54, NUM_ERROR),
        (1.5, 1, NUM_ERROR),
        (1, 1.5, 2),
        (6, -1.5, 3),
        (1, -1.9, 0),
        (7, 0.5, 7),
        (2**47 - 1, 1, 2**48 - 2),
        (2**46 - 1, 2, 2**48 - 4),
        (2**46, 2, NUM_ERROR),
        (3, 47, NUM_ERROR),
        (1, 48, NUM_ERROR),
        (1, 48.5, NUM_ERROR),
        (2**48 - 1, 1, NUM_ERROR),
        (1, 49, 0),
        (2**48 - 1, 53, 0),
        (1, 53.9, 0),
        (1, -53.9, 0),
        (0, 54, 0),
        (0, -60, 0),
        (0, 1000, 0),
        (0.5, 1, NUM_ERROR),
    )
)
def test_bitlshift(number, pos, expected):
    assert bitlshift(number, pos) == expected


@pytest.mark.parametrize(
    'op_x, op_y, expected', (
        (32, 16, 48),
        (1, 2, 3),
        (-1, 1, NUM_ERROR),
        (1, -1, NUM_ERROR),
        (2**48 - 1, 1, 2**48 - 1),
        (1.5, 1, NUM_ERROR),
        (1, 1.5, NUM_ERROR),
        (2**48, 1, NUM_ERROR),
        (1, 2**48, NUM_ERROR),
    )
)
def test_bitor(op_x, op_y, expected):
    assert bitor(op_x, op_y) == expected


@pytest.mark.parametrize(
    'number, pos, expected', (
        (6, 1, 3),
        (6, -1, 12),
        (6, 0, 6),
        ('er', 1, VALUE_ERROR),
        (2, 'ze', VALUE_ERROR),
        (-1, 0, NUM_ERROR),
        (2**48, 0, NUM_ERROR),
        (6, 54, NUM_ERROR),
        (6, -54, NUM_ERROR),
        (1.5, 1, NUM_ERROR),
        (3.0000000001, 1, NUM_ERROR),
        (1, 1.5, 0),
        (6, -1.5, 12),
        (1, -1.9, 2),
        (7, -0.5, 7),
        (2**48 - 1, 47, 1),
        (2**48 - 1, 49, 0),
        (1, -47, 2**47),
        (1, -48, NUM_ERROR),
        (5, -48, NUM_ERROR),
        (2**48 - 1, -49, 0),
        (1, -50, 0),
        (0, 60, 0),
    )
)
def test_bitrshift(number, pos, expected):
    assert bitrshift(number, pos) == expected


@pytest.mark.parametrize(
    'op_x, op_y, expected', (
        (16, 15, 31),
        (1, 3, 2),
        (-1, 1, NUM_ERROR),
        (1, -1, NUM_ERROR),
        (2**48 - 1, 1, 2**48 - 2),
        (1.5, 1, NUM_ERROR),
        (1, 1.5, NUM_ERROR),
        (2**48, 1, NUM_ERROR),
        (1, 2**48, NUM_ERROR),
    )
)
def test_bitxor(op_x, op_y, expected):
    assert bitxor(op_x, op_y) == expected


@pytest.mark.parametrize(
    'lower, upper, expected', (
        (1, None, 0.8427007929497149),
        (0, 1, 0.8427007929497149),
        (1, 0, -0.8427007929497149),
        (0.5, 1.5, 0.44560526866226426),
        ('1', None, 0.8427007929497149),
        ('a', None, VALUE_ERROR),
        (NUM_ERROR, 1, NUM_ERROR),
    )
)
def test_erf(lower, upper, expected):
    result = erf(lower) if upper is None else erf(lower, upper)
    if isinstance(expected, str):
        assert result == expected
    else:
        assert result == pytest.approx(expected, rel=1e-15)
