# -*- coding: UTF-8 -*-
#
# Copyright 2011-2019 by Dirk Gorissen, Stephen Rauch and Contributors
# All rights reserved.
# This file is part of the Pycel Library, Licensed under GPLv3 (the 'License')
# You may not use this work except in compliance with the License.
# You may obtain a copy of the Licence at:
#   https://www.gnu.org/licenses/gpl-3.0.en.html

import math

import numpy as np
import pytest
from openpyxl import Workbook

import pycel.excellib
from pycel.excelcompiler import ExcelCompiler
from pycel.excellib import (
    _numerics,
    abs_,
    atan2_,
    ceiling,
    ceiling_math,
    ceiling_precise,
    combin,
    conditional_format_ids,
    even,
    fact,
    factdouble,
    floor,
    floor_math,
    floor_precise,
    fv,
    gcd,
    int_,
    ipmt,
    irr,
    lcm,
    ln,
    log,
    mod,
    mround,
    nper,
    npv,
    odd,
    pmt,
    power,
    ppmt,
    product,
    pv,
    quotient,
    rand,
    randbetween,
    rate,
    round_,
    rounddown,
    roundup,
    search,
    sign,
    sum_,
    sumif,
    sumifs,
    sumproduct,
    sumsq,
    trunc,
)
from pycel.excelutil import (
    DIV0,
    ERROR_CODES,
    NA_ERROR,
    NAME_ERROR,
    NUM_ERROR,
    VALUE_ERROR,
    REF_ERROR,
    ERROR_CODES,
)
from pycel.lib.function_helpers import load_to_test_module


# dynamic load the lib functions from excellib and apply metadata
load_to_test_module(pycel.excellib, __name__)


def test_numerics():
    assert (1, 2, 3.1) == _numerics(1, '3', 2.0, pytest, 3.1, 'x')
    assert (1, 2, 3.1) == _numerics((1, '3', (2.0, pytest, 3.1), 'x'))


@pytest.mark.parametrize(
    'value, expected', (
        (1, 1),
        (-2, 2),
        (((2, -3, 4, -5), ), ((2, 3, 4, 5), )),
        (DIV0, DIV0),
        (NUM_ERROR, NUM_ERROR),
        (VALUE_ERROR, VALUE_ERROR),
    )
)
def test_abs_(value, expected):
    assert abs_(value) == expected


class TestCeilingFloor:
    data_columns = "floor floor_prec floor_math_m floor_math " \
                   "ceil ceil_prec ceil_math_m ceil_math " \
                   "number significance".split()
    data_values = (
        (0, 0, 0, 0, 0, 0, 0, 0, None, 1),
        (0, 0, 0, 0, 0, 0, 0, 0, 0, 1),
        (1, 1, 1, 1, 1, 1, 1, 1, 1, 1),
        (2, 2, 2, 2, 2, 2, 2, 2, 2, 1),
        (3, 3, 3, 3, 3, 3, 3, 3, 3, 1),
        (4, 4, 4, 4, 5, 5, 5, 5, 4.9, 1),
        (5, 5, 5, 5, 6, 6, 6, 6, 5.1, 1),
        ((VALUE_ERROR, ) * 8 + ("AA", 1)),
        ((VALUE_ERROR, ) * 8 + (1, "AA")),
        (-1, -1, 0, -1, 0, 0, -1, 0, -0.001, 1),
        (0, -1, 0, -1, -1, 0, -1, 0, -0.001, -1),
        (0, 0, 0, 0, 1, 1, 1, 1, 0.001, 1),
        (NUM_ERROR, 0, 0, 0, NUM_ERROR, 1, 1, 1, 0.001, -1),
        (1, 1, 1, 1, 1, 1, 1, 1, True, 1),
        (0, 0, 0, 0, 0, 0, 0, 0, False, 1),
        (1, 1, 1, 1, 1, 1, 1, 1, 1, True),
        (DIV0, 0, 0, 0, 0, 0, 0, 0, 1, False),
        ((DIV0, ) * 8 + (DIV0, 1)),
        ((DIV0, ) * 8 + (2.5, DIV0)),
        ((NAME_ERROR, ) * 8 + (NAME_ERROR, 1)),
        ((NAME_ERROR, ) * 8 + (2.5, NAME_ERROR)),
        (2, 2, 2, 2, 3, 3, 3, 3, 2.5, 1),
        (2, 2, 2, 2, 3, 3, 3, 3, 2.5, 1),
        (2, 2, 2, 2, 4, 4, 4, 4, 2.5, 2),
        (0, 0, 0, 0, 3, 3, 3, 3, 2.5, 3),
        (-2, -3, -2, -3, -3, -2, -3, -2, -2.5, -1),
        (-2, -4, -2, -4, -4, -2, -4, -2, -2.5, -2),
        (0, -3, 0, -3, -3, 0, -3, 0, -2.5, -3),
        (0, 0, 0, 0, 0, 0, 0, 0, 0, 0),
        (DIV0, 0, 0, 0, 0, 0, 0, 0, -2.5, 0),
        (-1, -1, -1, -1, -1, -1, -1, -1, -1, 1),
        (NUM_ERROR, 1, 1, 1, NUM_ERROR, 1, 1, 1, 1, -1),
        ((4.3, ) * 8 + (4.3, 0.1)),
        ((0.3, ) * 8 + (0.3, 0.1)),
        ((0.7, ) * 8 + (0.7, 0.1)),
        ((-4.3, ) * 8 + (-4.3, -0.1)),
        (4.2, 4.2, 4.2, 4.2, 4.3, 4.3, 4.3, 4.3, 4.25, 0.1),
    )

    data = {dc: dv for dc, dv in zip(data_columns, tuple(zip(*data_values)))}

    params = 'number, significance, result'
    inputs = data['number'], data['significance']

    @staticmethod
    @pytest.mark.parametrize(params, tuple(zip(*inputs, data['ceil'])))
    def test_ceiling(number, significance, result):
        assert ceiling(number, significance) == result

    @staticmethod
    @pytest.mark.parametrize(params, tuple(zip(*inputs, data['ceil_math'])))
    def test_ceiling_math(number, significance, result):
        assert ceiling_math(number, significance, False) == result

    @staticmethod
    @pytest.mark.parametrize(params, tuple(zip(*inputs, data['ceil_math_m'])))
    def test_ceiling_math_mode(number, significance, result):
        assert ceiling_math(number, significance, True) == result

    @staticmethod
    @pytest.mark.parametrize(params, tuple(zip(*inputs, data['ceil_prec'])))
    def test_ceiling_precise(number, significance, result):
        assert ceiling_precise(number, significance) == result

    @staticmethod
    @pytest.mark.parametrize(params, tuple(zip(*inputs, data['floor'])))
    def test_floor(number, significance, result):
        assert floor(number, significance) == result

    @staticmethod
    @pytest.mark.parametrize(params, tuple(zip(*inputs, data['floor_math'])))
    def test_floor_math(number, significance, result):
        assert floor_math(number, significance, False) == result

    @staticmethod
    @pytest.mark.parametrize(params, tuple(zip(*inputs, data['floor_math_m'])))
    def test_floor_math_mode(number, significance, result):
        assert floor_math(number, significance, True) == result

    @staticmethod
    @pytest.mark.parametrize(params, tuple(zip(*inputs, data['floor_prec'])))
    def test_floor_precise(number, significance, result):
        assert floor_precise(number, significance) == result


@pytest.mark.parametrize(
    'args, result', (
        (((True, 1, 0), (True, 2, 1), (True, 3, 0)), (1, 2)),
        (((False, 1, 0), (True, 2, 1), (True, 3, 0)), (2,)),
        (((False, 1, 0), (True, 2, 0), (True, 3, 0)), (2, 3)),
        (((False, 1, 0), (False, 2, 0), (True, 3, 0)), (3,)),
        (((False, 1, 0), (False, 2, 0), (False, 3, 0)), ()),
        ((), ()),
    )
)
def test_conditional_format_ids(args, result):
    assert conditional_format_ids(*args) == result


@pytest.mark.parametrize(
    '_sign, _odd, _even, value', (
        (-1, -101, -102, -100.1),
        (-1, -101, -102, '-100.1'),
        (-1, -101, -100, -100),
        (-1, -101, -100, -99.9),
        (0, 1, 0, 0),
        (1, 1, 2, 1),
        (1, 1, 2, 0.1),
        (1, 1, 2, '0.1'),
        (1, 3, 2, '2'),
        (1, 3, 4, 2.9),
        (1, 3, 4, 3),
        (1, 5, 4, 3.1),
        (1, 1, 2, True),
        (0, 1, 0, False),
        (VALUE_ERROR, ) * 3 + ('xyzzy', ),
        (VALUE_ERROR, ) * 4,
        (DIV0, ) * 4,
    )
)
def test_even_odd_sign(_sign, _odd, _even, value):
    assert sign(value) == _sign
    assert odd(value) == _odd
    assert even(value) == _even


@pytest.mark.parametrize(
    'result, number', (
        (1, None),
        (1, 0),
        (1, 1),
        (2, 2),
        (6, 3),
        (24, 4.9),
        (120, 5.1),
        (1, True),
        (1, False),
        (7.257415615308004e+306, 170),
        (7.257415615308004e+306, 170.9),
        (NUM_ERROR, 171),
        (NUM_ERROR, 1e20),
        (VALUE_ERROR, 'AA'),
        (NUM_ERROR, -1),
        (DIV0, DIV0),
    )
)
def test_fact(result, number):
    if isinstance(result, float):
        assert fact(number) == pytest.approx(result)
    else:
        assert fact(number) == result


@pytest.mark.parametrize(
    'result, number', (
        (1, None),
        (1, 0),
        (1, 1),
        (2, 2),
        (3, 3),
        (8, 4.9),
        (15, 5.1),
        (6332659870762850625, 33),
        (46620662575398912000, 34),
        (8.154414069380598e+307, 300),
        (8.154414069380598e+307, 300.5),
        (NUM_ERROR, 301),
        (NUM_ERROR, 1e20),
        (VALUE_ERROR, True),
        (VALUE_ERROR, False),
        (VALUE_ERROR, 'AA'),
        (1, -1),
        (1, '-1'),
        (1, -0.5),
        (NUM_ERROR, -1.0000001),
        (NUM_ERROR, -1.5),
        (NUM_ERROR, -2),
        (NUM_ERROR, -3),
        (DIV0, DIV0),
    )
)
def test_factdouble(result, number):
    if isinstance(result, float):
        assert factdouble(number) == pytest.approx(result)
    else:
        assert factdouble(number) == result


@pytest.mark.parametrize(
    'expected, args', (
        (1, (5, 2)),
        (12, (24, 36)),
        (12, (24.9, 36.9)),
        (12, ('24', 36)),
        (7, (7, )),
        (5, (0, 5)),
        (0, (0, 0)),
        (4, (((8, 12), (16, None)), )),
        (2, (((4, 'a'), (6, True)), )),
        (NUM_ERROR, (-1, 5)),
        (NUM_ERROR, (5, -0.5)),
        (NUM_ERROR, (((4, -2), ), )),
        (NUM_ERROR, (2 ** 53, 2)),
        (VALUE_ERROR, (True, 2)),
        (VALUE_ERROR, ('a', 2)),
        (DIV0, (DIV0, 2)),
        (NA_ERROR, (((4, NA_ERROR), ), )),
    )
)
def test_gcd(expected, args):
    assert gcd(*args) == expected


@pytest.mark.parametrize(
    'expected, args', (
        (10, (5, 2)),
        (72, (24, 36)),
        (72, (24.9, 36.9)),
        (7, (7, )),
        (0, (0, 5)),
        (24, (((8, 12), (6, None)), )),
        (NUM_ERROR, (-1, 5)),
        (NUM_ERROR, (((4, -2), ), )),
        (VALUE_ERROR, (False, 2)),
        (DIV0, (2, DIV0)),
    )
)
def test_lcm(expected, args):
    assert lcm(*args) == expected


@pytest.mark.parametrize(
    'expected, value',
    (
        (math.log(5), 5),
        (math.log(2), 2),
        (NUM_ERROR, None),
        (VALUE_ERROR, VALUE_ERROR),
        (DIV0, DIV0),
        (math.log(5), 5),
        (((math.log(5), math.log(6)), ), ((5, 6), )),
        (((math.log(5), math.log(6)), ), ((5, 6), )),
        # (((math.log(5), math.log(6)), ), np.array(((5, 6), ))),
        (NUM_ERROR, None),
        (VALUE_ERROR, VALUE_ERROR),
        (((math.log(2), VALUE_ERROR), ), ((2, VALUE_ERROR), )),
        (DIV0, DIV0),
        (((math.log(2), DIV0), ), ((2, DIV0), )),
    )
)
def test_ln(expected, value):
    assert ln(value) == expected


@pytest.mark.parametrize(
    'expected, value',
    (
        (math.log(5, 10), 5),
        (math.log(2, 10), 2),
        (NUM_ERROR, None),
        (VALUE_ERROR, VALUE_ERROR),
        (DIV0, DIV0),
        (math.log(5, 10), 5),
        (((math.log(5, 10), math.log(6, 10)), ), ((5, 6), )),
        (((math.log(5, 10), math.log(6, 10)), ), ((5, 6), )),
        # (((math.log(5), math.log(6)), ), np.array(((5, 6), ))),
        (NUM_ERROR, None),
        (VALUE_ERROR, VALUE_ERROR),
        (((math.log(2, 10), VALUE_ERROR), ), ((2, VALUE_ERROR), )),
        (DIV0, DIV0),
        (((math.log(2, 10), DIV0), ), ((2, DIV0), )),
    )
)
def test_log(expected, value):
    assert log(value) == expected


@pytest.mark.parametrize(
    'expected, value, base',
    (
        (3, 8, 2),
        (DIV0, 10, 1),
        (DIV0, 1, 1),
        (NUM_ERROR, 0, 1),
        (NUM_ERROR, 10, 0),
        (NUM_ERROR, 10, -2),
    )
)
def test_log_base(expected, value, base):
    assert log(value, base) == expected


lookup_vector = (('b', 'c', 'd'), )
lookup_result = ((1, 2, 3), )
lookup_rows = lookup_vector[0], lookup_result[0]
lookup_columns = tuple(zip(*lookup_rows))


class TestMod:

    def test_first_argument_validity(self):
        assert mod(VALUE_ERROR, 1) == VALUE_ERROR
        assert mod('x', 1) == VALUE_ERROR

    def test_second_argument_validity(self):
        assert mod(2, VALUE_ERROR) == VALUE_ERROR
        assert mod(2, 'x') == VALUE_ERROR
        assert mod(2, 0) == DIV0
        assert mod(2, None) == DIV0

    def test_output_value(self):
        assert 2 == mod(10, 4)
        assert mod(2.2, 1) == pytest.approx(0.2)
        assert mod(2, 1.1) == pytest.approx(0.9)


@pytest.mark.parametrize(
    'number, multiple, expected', (
        (10, 3, 9),
        (-10, -3, -9),
        (1.3, 0.2, 1.4),
        (2.5, 1, 3),
        (-2.5, -1, -3),
        (4.5, 3, 6),
        (1.5, 3, 3),
        (1.4, 3, 0),
        (7, 7, 7),
        (0.15, 0.1, 0.2),
        (4.35, 0.1, 4.4),
        (12345, 1000, 12000),
        (0, 5, 0),
        (0, -5, 0),
        (5, 0, 0),
        (5, -2, NUM_ERROR),
        (-10, 3, NUM_ERROR),
        ('10', '3', 9),
        ('x', 3, VALUE_ERROR),
        (10, 'x', VALUE_ERROR),
        (NA_ERROR, 3, NA_ERROR),
        (10, DIV0, DIV0),
    )
)
def test_mround(number, multiple, expected):
    assert mround(number, multiple) == expected


@pytest.mark.parametrize(
    'number, number_chosen, expected', (
        (8, 2, 28),
        (10, 3, 120),
        (5, 5, 1),
        (5, 0, 1),
        (0, 0, 1),
        (5.9, 2.9, 10),
        ('5', '2', 10),
        (True, 1, 1),
        (170, 170, 1),
        (171, 171, 1),
        (1029, 514, pytest.approx(1.4298206864989e+308)),
        (1030, 515, NUM_ERROR),
        (2 ** 31 - 2, 1, 2147483646),
        (2 ** 31 - 2, 2 ** 30, NUM_ERROR),
        (2 ** 31 - 1, 1, NUM_ERROR),
        (3, 4, NUM_ERROR),
        (3.9, 4, NUM_ERROR),
        (3, -0.5, NUM_ERROR),
        (-0.5, 0, NUM_ERROR),
        ('x', 1, VALUE_ERROR),
        (3, NA_ERROR, NA_ERROR),
    )
)
def test_combin(number, number_chosen, expected):
    assert combin(number, number_chosen) == expected


@pytest.mark.parametrize(
    'numerator, denominator, expected', (
        (5, 2, 2),
        (4.5, 3.1, 1),
        (-10, 3, -3),
        (-10, -3, 3),
        (1.9, 0.5, 3),
        (-0.5, 2, 0),
        ('10', '3', 3),
        (None, 2, 0),
        (5, 0, DIV0),
        (0, 0, DIV0),
        (1E+300, 1E-300, NUM_ERROR),
        (True, 1, VALUE_ERROR),
        (5, True, VALUE_ERROR),
        ('x', 2, VALUE_ERROR),
        (5, 'x', VALUE_ERROR),
        (NA_ERROR, 2, NA_ERROR),
        (5, DIV0, DIV0),
    )
)
def test_quotient(numerator, denominator, expected):
    assert quotient(numerator, denominator) == expected


@pytest.mark.parametrize(
    'data, expected', (
        ((0.1, ((-10000,), (3000,), (4200,), (6800,))), 1188.44),
        ((0.08, ((1, 3), (2, 4))), 8.02572628005743),
        (("a", ((-10000,), (3000,), (4200,), (6800,))), VALUE_ERROR),
        ((0.08, (8000, 9200, 10000, 12000, 14500)), 41922.06),
        ((0.07, (8000, "a", 10000, True, 14500)), 28047.34),
        # text that looks like a number is ignored in a range (#225)
        ((0.1, ((-100,), ("0",), (115,))), -100 / 1.1 + 115 / 1.1 ** 2),
        ((0.1, ((-100, "5", 115),)), -100 / 1.1 + 115 / 1.1 ** 2),
        ((0.08, (8000, 9200, 10000, 12000, 14500, -9000)), 40000 - 3749.47),
        ((NA_ERROR, (8000, 9200, 10000, 12000, 14500, -9000)), NA_ERROR),
        ((0.08, (8000, DIV0, 10000, 12000, 14500, -9000)), DIV0),
        ((0.08, (8000, NUM_ERROR, 10000, 12000, 14500, -9000)), NUM_ERROR),
        ((-1, 100), DIV0),
        ((-1, 0), DIV0),
        ((-1, ((-10000,), (3000,), (4200,), (6800,))), DIV0),
        ((-1, ((None,), (None,))), DIV0),
    )
)
def test_npv(data, expected):
    result = npv(*data)

    if isinstance(result, str):
        assert result == expected
    else:
        assert result == pytest.approx(expected, rel=1e-3)


def test_npv_ws(fixture_xls_copy):
    compiler = ExcelCompiler(fixture_xls_copy('npv.xlsx'))
    result = compiler.validate_serialized()
    assert result == {}


@pytest.mark.parametrize(
    'data, expected', (
        ((0, 0), NUM_ERROR),
        ((0, 0.0), NUM_ERROR),
        ((False, False), NUM_ERROR),
        (('0', '0'), NUM_ERROR),
        ((None, None), NUM_ERROR),
        ((0, 0.5), 0),
        ((0, 1), 0),
        ((1, 0), 1),
        ((1, 2), 1),
        ((2, 1), 2),
        ((2, -1), 0.5),
        ((-2, 1), -2),
        ((0.1, 0.1), 0.1 ** 0.1),
        ((True, 1), 1),
        (('x', 1), VALUE_ERROR),
        ((1, 'x'), VALUE_ERROR),
        ((NA_ERROR, 1), NA_ERROR),
        ((1, NA_ERROR), NA_ERROR),
        ((0, -1), DIV0),
        ((-1, 0.5), NUM_ERROR),
        ((10, 400), NUM_ERROR),
        ((10.0, 400), NUM_ERROR),
        ((1E+308, 2), NUM_ERROR),
        ((-2, 3), -8),
        ((1, DIV0), DIV0),
        ((DIV0, 1), DIV0),
        ((NA_ERROR, DIV0), NA_ERROR),
        ((DIV0, NA_ERROR), DIV0),
    )
)
def test_power(data, expected):
    result = power(*data)
    if isinstance(result, str):
        assert result == expected
    else:
        assert result == pytest.approx(expected, rel=1e-3)


@pytest.mark.parametrize(
    # Data are the cartesian product of rate: [-0.05, 0.0, 0.05], nper: [0, 5],
    # pmt: [500], fv: [1000], the_type: [0, 1].
    # Result was computed using Excel.
    'data, result', (
        ((-0.05, 0.0, 500.0, 1000.0, 0.0), -1000.0),
        ((-0.05, 0.0, 500.0, 1000.0, 1.0), -1000.0),
        ((-0.05, 5.0, 500.0, 1000.0, 0.0), -4215.909784),
        ((-0.05, 5.0, 500.0, 1000.0, 1.0), -4069.732066),
        ((0.0, 0.0, 500.0, 1000.0, 0.0), -1000.0),
        ((0.0, 0.0, 500.0, 1000.0, 1.0), -1000.0),
        ((0.0, 5.0, 500.0, 1000.0, 0.0), -3500.0),
        ((0.0, 5.0, 500.0, 1000.0, 1.0), -3500.0),
        ((0.05, 0.0, 500.0, 1000.0, 0.0), -1000.0),
        ((0.05, 0.0, 500.0, 1000.0, 1.0), -1000.0),
        ((0.05, 5.0, 500.0, 1000.0, 0.0), -2948.264502),
        ((0.05, 5.0, 500.0, 1000.0, 1.0), -3056.501419)
    )
)
def test_pv(data, result):
    assert math.isclose(pv(*data), result)


@pytest.mark.parametrize(
    'args, expected_product, expected_sumsq', (
        ((2, 3, 4), 24, 29),
        ((-1.5, 4), -6, 18.25),
        ((((2, None), ('x', 5), (True, '7')), ), 10, 29),
        ((0, 5), 0, 25),
        ((), 0, 0),
        ((None, 'x'), 0, 0),
        ((1E+200, 1E+200), NUM_ERROR, NUM_ERROR),
        ((10 ** 200, 10 ** 200), NUM_ERROR, NUM_ERROR),
        ((2, DIV0), DIV0, DIV0),
        ((((NA_ERROR, 1), ), 2), NA_ERROR, NA_ERROR),
    )
)
def test_product_sumsq(args, expected_product, expected_sumsq):
    assert product(*args) == expected_product
    assert sumsq(*args) == expected_sumsq


def test_pv_ws(fixture_xls_copy):
    compiler = ExcelCompiler(fixture_xls_copy('pv.xlsx'))
    result = compiler.validate_serialized()
    assert result == {}


def test_rand():
    values = {rand() for _ in range(100)}
    assert len(values) > 1
    assert all(0 <= value < 1 for value in values)


@pytest.mark.parametrize(
    'bottom, top, expected', (
        (1, 3, {1, 2, 3}),
        (-2, 0, {-2, -1, 0}),
        (4, 4, {4}),
        ('2', '3', {2, 3}),
        (None, 1, {0, 1}),
        # only the integers between bottom and top are returned
        (1.5, 3.5, {2, 3}),
        (-10.7, -9.2, {-10}),
        # and if there are none, bottom rounded up
        (1.1, 1.9, {2}),
        (10.9, 11.9, {11}),
        (-10.2, -10.1, {-10}),
    )
)
def test_randbetween(bottom, top, expected):
    assert {randbetween(bottom, top) for _ in range(200)} == expected


@pytest.mark.parametrize(
    'bottom, top, expected', (
        (2, 1, NUM_ERROR),
        (1.9, 1.1, NUM_ERROR),
        (True, 2, VALUE_ERROR),
        (1, True, VALUE_ERROR),
        ('x', 2, VALUE_ERROR),
        (1, 'x', VALUE_ERROR),
        (NA_ERROR, 2, NA_ERROR),
        (1, DIV0, DIV0),
    )
)
def test_randbetween_errors(bottom, top, expected):
    assert randbetween(bottom, top) == expected


def test_randbetween_array():
    assert randbetween(((1, 5),), ((1, 5),)) == ((1, 5),)


def test_rand_in_formulas():
    wb = Workbook()
    ws = wb.active
    ws['A1'] = '=RAND()'
    ws['A2'] = '=RANDBETWEEN(1,1000000000)'
    ws['A3'] = '=A1+A2'
    compiler = ExcelCompiler(excel=wb)

    total = compiler.evaluate('Sheet!A3')
    first = compiler.evaluate(('Sheet!A1', 'Sheet!A2'))
    assert 0 <= first[0] < 1
    assert 1 <= first[1] <= 1000000000
    assert total == sum(first)

    # the values are kept until recalculate() is called
    assert compiler.evaluate(('Sheet!A1', 'Sheet!A2')) == first
    compiler.recalculate()
    second = compiler.evaluate(('Sheet!A1', 'Sheet!A2'))
    assert second != first
    assert compiler.evaluate('Sheet!A3') == sum(second)


class TestRounding:
    data_columns = "rounddown roundup number digits ".split()
    data_values = (
        (3, 4, 3.2, 0),
        (76, 77, 76.9, 0),
        (3.141, 3.142, 3.14159, 3),
        (-3.1, -3.2, -3.14159, 1),
        (31400, 31500, 31415.92654, -2),
        (1.5, 1.5, 1.5, 60),
        (-2.5, -2.5, -2.5, 40),
        (1E+20, 1E+20, 1E+20, 10),
        (1E+300, 1E+300, 1E+300, 2),
        (0, 1E+308, 1.25, -308),
        (0, NUM_ERROR, 1.25, -400),
        (0, 0, None, -2),
        (0, 100, True, -2),
        (VALUE_ERROR, VALUE_ERROR, 3.2, 'X'),
        (VALUE_ERROR, VALUE_ERROR, 'X', 0),
        (VALUE_ERROR, VALUE_ERROR, 3.2, VALUE_ERROR),
        (VALUE_ERROR, VALUE_ERROR, VALUE_ERROR, 0),
    )

    data = {dc: dv for dc, dv in zip(data_columns, tuple(zip(*data_values)))}

    params = 'number, digits, result'
    inputs = data['number'], data['digits']

    @staticmethod
    @pytest.mark.parametrize(params, tuple(zip(*inputs, data['rounddown'])))
    def test_rounddown(number, digits, result):
        assert result == rounddown(number, digits)

    @staticmethod
    @pytest.mark.parametrize(params, tuple(zip(*inputs, data['roundup'])))
    def test_roundup(number, digits, result):
        assert result == roundup(number, digits)


@pytest.mark.parametrize(
    "find_text, within_text, start_num, expected",
    [
        # Scalar inputs, simple cases
        ("non-billable", "admin, non-billable, urgent", 1, 8),
        ("hello", "hello world", 1, 1),
        ("world", "hello world", 1, 7),
        ("x", "abc", 1, VALUE_ERROR),
        ("test", "this is a test", 1, 11),
        ("test", "this is a test", 12, VALUE_ERROR),
        ("", "hello", 1, 1),  # Empty find_text should match at position 1
        ("hello", "", 1, VALUE_ERROR),  # Empty within_text returns #VALUE!
        # Scalar inputs, case insensitivity
        ("HELLO", "hello world", 1, 1),
        ("World", "hello WORLD", 1, 7),
        # Scalar inputs, with start_num
        ("non", "admin, non-billable, urgent", 8, 8),
        ("urgent", "admin, non-billable, urgent", 15, 22),
        # Scalar inputs, invalid start_num
        ("hello", "hello world", 0, VALUE_ERROR),
        ("hello", "hello world", -1, VALUE_ERROR),
        ("hello", "hello world", "invalid", VALUE_ERROR),
        # Error handling with scalar inputs
        ("non-billable", DIV0, 1, DIV0),
        (DIV0, "admin, non-billable, urgent", 1, DIV0),
        ("non-billable", "admin, non-billable, urgent", DIV0, DIV0),
        (NA_ERROR, "admin, non-billable, urgent", 1, NA_ERROR),
        ("non-billable", NA_ERROR, 1, NA_ERROR),
        ("non-billable", "admin, non-billable, urgent", NA_ERROR, NA_ERROR),
        # Array inputs, find_text is array
        (["non-billable", "urgent"], "admin, non-billable, urgent", 1, (8, 22)),
        (["hello", "world"], "hello world", 1, (1, 7)),
        # Array inputs, within_text is array
        (
            "non-billable",
            ["admin, non-billable, urgent", "billable, urgent"],
            1,
            (8, VALUE_ERROR),
        ),
        ("urgent", ["admin, non-billable, urgent", "billable, urgent"], 1, (22, 11)),
        # Array inputs, both find_text and within_text are arrays with matching dimensions
        (
            ["non-billable", "urgent"],
            ["admin, non-billable, urgent", "billable, urgent"],
            1,
            (8, 11),
        ),
        (["hello", "world"], ["hello there", "my world"], 1, (1, 4)),
        # Array inputs, both find_text and within_text are arrays with mismatched dimensions
        (["non-billable", "urgent"], ["admin, non-billable, urgent"], 1, VALUE_ERROR),
        # 2D arrays with matching dimensions
        (
            [["hello", "world"], ["test", "example"]],
            [["hello there", "my world"], ["this is a test", "an example"]],
            1,
            ((1, 4), (11, 4)),
        ),
        # Mixed scalar and array inputs
        (["non-billable", "urgent"], "admin, non-billable, urgent", 1, (8, 22)),
        ("urgent", ["admin, non-billable, urgent", "billable, urgent"], 1, (22, 11)),
        # Edge cases with empty strings in arrays
        (["", "non-billable"], ["hello", "admin, non-billable"], 1, (1, 8)),
        ("non-billable", ["", "admin, non-billable"], 1, (VALUE_ERROR, 8)),
        # Error handling with array inputs
        (
            ["non-billable", DIV0],
            ["admin, non-billable, urgent", "billable, urgent"],
            1,
            (8, DIV0),
        ),
        ("non-billable", ["admin, non-billable, urgent", NA_ERROR], 1, (8, NA_ERROR)),
        # Start_num as array
        ("non-billable", "admin, non-billable, urgent", [1, 5], (8, 8)),
        # Start_num invalid in array context
        ("non-billable", "admin, non-billable, urgent", 0, VALUE_ERROR),
        # Start_num greater than length of within_text
        ("urgent", "admin, non-billable, urgent", 25, VALUE_ERROR),
        # Large start_num but within bounds
        ("urgent", "admin, non-billable, urgent", 20, 22),
        # Non-integer start_num
        ("non-billable", "admin, non-billable, urgent", 1.5, VALUE_ERROR),
        # Boolean inputs
        (True, "This is true", 1, 9),
        ("true", False, 1, VALUE_ERROR),
        # Numeric inputs treated as strings
        (123, "Test 123", 1, 6),
        ("123", 12345, 1, 1),
        # Error codes as inputs
        (REF_ERROR, "Some text", 1, REF_ERROR),
        ("Text", REF_ERROR, 1, REF_ERROR),
        (NAME_ERROR, NAME_ERROR, 1, NAME_ERROR),
    ],
)
def test_search(find_text, within_text, start_num, expected):
    result = search(find_text, within_text, start_num)
    assert result == expected


@pytest.mark.parametrize(
    'data, result', (
        ((12, 12), 12),
        ((12, 12, 12), 12),
        ((((1, 1, 2, 2, 2), ), 2), 6),
        ((((1, 2, 3, 4, 5), ), ">=3"), 12),
        ((((1, 2, 3, 4, 5), ), ">=3",
          ((100, 123, 12, 23, 633), )), 668),
        ((((1, 2, 3, 4, 5),), ">=3",
          ((100, 123, 12, 23, 633, 1),)), VALUE_ERROR),
        ((((1, 2, 3, 4, 5),), ">=3", ((100, 123, 12, 23),)), VALUE_ERROR),
        # an error cell that gets summed propagates instead of raising
        # a TypeError (issue #158)
        ((((1, 2, 3, 4, 5),), ">=3", ((100, 123, DIV0, 23, 633),)), DIV0),
        ((((1, 2, 3),), ">=1", ((10, 20, NA_ERROR),)), NA_ERROR),
        (([], [], 'JUNK'), IndexError),
    )
)
def test_sumif(data, result):
    if isinstance(result, type(Exception)):
        with pytest.raises(result):
            sumif(*data)
    else:
        assert sumif(*data) == result


@pytest.mark.parametrize(
    'data, result', (
        ((12, 12), VALUE_ERROR),
        ((12, 12, 12), 12),
        ((((1, 1, 2, 2, 2), ), ((1, 1, 2, 2, 2), ), 2), 6),
        ((((1, 2, 3, 4, 5), ), ((1, 2, 3, 4, 5), ), ">=3"), 12),
        ((((100, 123, 12, 23, 633), ),
          ((1, 2, 3, 4, 5), ), ">=3"), 668),
        ((((100, 123), (12, 23)), ((1, 2), (3, 4)), ">=3"), 35),
        ((((100, 123, 12, 23, None), ),
          ((1, 2, 3, 4, 5), ), ">=3"), 35),
        (('JUNK', ((), ), ((), ), ), VALUE_ERROR),
        ((((1, 2, 3, 4, 5), ),
          ((1, 2, 3, 4, 5), ), ">=3",
          ((1, 2, 3, 4, 5), ), "<=4"), 7),
        ((((1, 2, 3), ), ((1, 2, 3), )), VALUE_ERROR),
        ((((1, 2), ), ), VALUE_ERROR),
    )
)
def test_sumifs(data, result):
    if isinstance(result, type(Exception)):
        with pytest.raises(result):
            sumifs(*data)
    else:
        assert sumifs(*data) == result


@pytest.mark.parametrize(
    'args, result', (
        ((1, 2, 3, 4), 24),
        ((1, 2, 3, True), 0),
        ((((1, 2), (3, 4)), ((1, 3), (2, 4))), 29),
        ((((2 ** 31, -2 ** 31),), ((2 ** 32, 2 ** 32),)), 0),
        ((((3, 4), (8, 6), (1, 9)), ((2, 7), (6, 7), (5, 3))), 156),
        ((((1, 2), (3, None)), ((1, 3), (2, 4))), 13),
        ((((1, 2), (3, 4)), ((1, 3), (2, '4'))), 13),
        ((((1, 2), (3, 4)), ((1, 3), (2, True))), 13),
        ((((1, NAME_ERROR), (3, 4)), ((1, 3), (2, 4))), NAME_ERROR),
        ((((1, 2), (3, 4)), ((1, 3), (NAME_ERROR, 4))), NAME_ERROR),
        ((((1, 2, 3), (3, 4, 6)), ((1, 3), (2, 4))), VALUE_ERROR),
        ((((1, 2, 3),), ((1, 2, 3),), 5), VALUE_ERROR),
        ((1, 2, 3, None), VALUE_ERROR),
    )
)
def test_sumproduct(args, result):
    assert sumproduct(*args) == result


def test_sumproduct_numpy_float():
    result = sumproduct(((np.float64(1.5),),), ((2,),))
    assert result == 3
    assert not isinstance(result, np.generic)


@pytest.mark.parametrize('weight', (2 ** 31, 2 ** 32))
def test_sumproduct_large_weights(weight):
    # A weighted average of two identical values must equal that value.
    wb = Workbook()
    ws = wb.active
    ws.append([weight, 2 ** 32, '=SUMPRODUCT(A1:A2,B1:B2)/SUM(A1:A2)'])
    ws.append([weight, 2 ** 32])
    assert ExcelCompiler(excel=wb).evaluate('Sheet!C1') == 2 ** 32


@pytest.mark.parametrize(
    'formula, expected', (
        ('=C1', 80),
        ('=SUM(C1:C2)', 85),
        ('=AVERAGE(C1:C2)', 42.5),
        ('=MAX(C1:C2)', 80),
        ('=COUNT(C1:C2)', 2),
        ('=SUMIF(C1:C2,">0")', 85),
        ('=ISNUMBER(C1)', True),
        ('=ROUND(SUMPRODUCT(A1:A2,D1:D2),1)', 20.4),
        ('=ROUND(SLOPE(D1:D2,A1:A2),3)', 0.027),
    )
)
def test_sumproduct_result_in_formulas(formula, expected):
    """The result is a number to other functions, and not a numpy scalar"""
    wb = Workbook()
    ws = wb.active
    ws['A1'], ws['B1'], ws['D1'] = 10, 2, 0.5
    ws['A2'], ws['B2'], ws['D2'] = 20, 3, 0.77
    ws['C1'], ws['C2'] = '=SUMPRODUCT(A1:A2,B1:B2)', 5
    ws['E1'] = formula
    assert ExcelCompiler(excel=wb).evaluate('Sheet!E1') == expected


@pytest.mark.parametrize(
    'number, num_digits, result', (
        (2.5, -1, 0),
        (2.5, 0, 2),
        (2.5, 1, 2.5),
        (-2.5, -1, 0),
        (-2.5, 0, -2),
        (-2.5, 1, -2.5),
        (19.99, 2, 19.99),
        (-19.99, 2, -19.99),
        (0.29, 2, 0.29),
        (4.35, 2, 4.35),
        (-0.57, 2, -0.57),
        (1234.5, -2, 1200),
        (-1234.5, -2, -1200),
        (8.9, 0, 8),
        (-8.9, 0, -8),
        (0, 2, 0),
        (1.5, 400, 1.5),
        (123.456, 310, 123.456),
        (1E+300, 10, 1E+300),
        (1.25, -400, 0),
        (NUM_ERROR, 1, NUM_ERROR),
        (1, NUM_ERROR, NUM_ERROR),
    )
)
def test_trunc(number, num_digits, result):
    assert trunc(number, num_digits) == result


@pytest.mark.parametrize(
    'param1, param2, result', (
        (1, 1, math.pi / 4),
        (1, 0, 0),
        (0, 1, math.pi / 2),
        (0, 0, DIV0),
        (NA_ERROR, 1, NA_ERROR),
        (1, NA_ERROR, NA_ERROR),
        (DIV0, 1, DIV0),
        (1, DIV0, DIV0),
    )
)
def test_atan2_(param1, param2, result):
    assert atan2_(param1, param2) == result


@pytest.mark.parametrize(
    'value, expected', (
        (1, 1),
        (1.2, 1),
        (-1.2, -2),
        (((2.1, -3.9, 4.6, -5.3),), ((2, -4, 4, -6),)),
        (DIV0, DIV0),
        (NUM_ERROR, NUM_ERROR),
        (VALUE_ERROR, VALUE_ERROR),
    )
)
def test_int_(value, expected):
    assert int_(value) == expected


@pytest.mark.parametrize(
    'result, digits', (
        (0, -5),
        (10000, -4),
        (12000, -3),
        (12300, -2),
        (12350, -1),
        (12346, 0),
        (12345.7, 1),
        (12345.68, 2),
        (12345.679, 3),
        (12345.6789, 4),
    )
)
def test_round_(result, digits):
    assert result == round_(12345.6789, digits)
    assert result == round_(12345.6789, digits + (-0.9 if digits < 0 else 0.9))


@pytest.mark.parametrize(
    'number, digits, result', (
        (2.15, 1, 2.2),
        (2.149, 1, 2.1),
        (-1.475, 2, -1.48),
        (21.5, -1, 20),
        (626.3, -3, 1000),
        (1.98, -1, 0),
        (-50.55, -2, -100),
        (DIV0, 1, DIV0),
        (1, DIV0, DIV0),
        ('er', 1, VALUE_ERROR),
        (2.323, 'ze', VALUE_ERROR),
        (2.675, 2, 2.68),
        (2352.67, -2, 2400),
        ("2352.67", "-2", 2400),
        (1.5, 60, 1.5),
        (-2.5, 40, -2.5),
        (1E+20, 10, 1E+20),
        (123456789.123, 20, 123456789.123),
        (1E+300, 2, 1E+300),
        (1.25, -400, 0),
        (25, -1, 30),
        (-25, -1, -30),
        (250, -2, 300),
        (-250, -2, -300),
        (1050, -2, 1100),
        (15, -1, 20),
        (35, -1, 40),
        (1500, -3, 2000),
        (24.9, -1, 20),
        (2.5E+1, -1, 30),
        (np.float64(2.675), 2, 2.68),
        (12345678901234565, -1, 12345678901234570),
    )
)
def test_round_2(number, digits, result):
    assert result == round_(number, digits)


def test_sum_():
    assert 0 == sum_('abcd')
    assert 5 == sum_((2, None, 'x', 3))

    assert -0.1 == sum_((-0.1, None, 'x', True))

    assert VALUE_ERROR == sum_(VALUE_ERROR)
    assert VALUE_ERROR == sum_((2, VALUE_ERROR))

    assert DIV0 == sum_(DIV0)
    assert DIV0 == sum_((2, DIV0))


# a loan of 200000 over 30 years at 5 % per year, and other examples which
# have been compared with LibreOffice
@pytest.mark.parametrize(
    'function, args, expected', (
        (pmt, (0.05 / 12, 360, 200000), -1073.643246),
        (pmt, (0.05 / 12, 360, 200000, 0, 1), -1069.188295),
        (pmt, (0.05, 24, 10000, 500, 1), -700.8994837),
        (pmt, (0, 24, 10000, 200), -425),
        (pmt, ('5%', '10', 100), -12.95045750),
        (pmt, (0.05, 0, 100), NUM_ERROR),
        (pmt, ('x', 10, 100), VALUE_ERROR),
        (pmt, (DIV0, 10, 100), DIV0),
        (fv, (0.05, 10, -100), 1257.789254),
        (fv, (0.05, 10, -100, -1000, 1), 2949.573343),
        (fv, (0, 10, -100, -1000), 2000),
        (fv, (1, 2000, -100), NUM_ERROR),
        (nper, (0.01, -500, 10000), 22.42574188),
        (nper, (0, -500, 10000), 20),
        (nper, (0.05, -1, 1000), NUM_ERROR),
        (nper, (0, 0, 1000), NUM_ERROR),
        (ipmt, (0.05 / 12, 1, 360, 200000), -833.3333333),
        (ipmt, (0.05 / 12, 360, 360, 200000), -4.454951228),
        (ipmt, (0.05 / 12, 1, 360, 200000, 0, 1), 0),
        (ipmt, (0.05, 2, 24, 10000, 500, 1), -464.9550258),
        (ipmt, (0.05, 0, 24, 10000), NUM_ERROR),
        (ipmt, (0.05, 25, 24, 10000), NUM_ERROR),
        (ppmt, (0.05 / 12, 1, 360, 200000), -240.3099126),
        (ppmt, (0, 3, 10, 200), -20),
        (ppmt, (0.05, 25, 24, 10000), NUM_ERROR),
        (rate, (48, -200, 8000), 0.007701472),
        (rate, (4, 0, -100, 121), 0.048808848),
        (rate, (12, -100, 1200), 0),
        (rate, (5, 100, -450, 50, 1), 0.097632806),
        (rate, (360, -1000, 200000), 0.003655927953),
        (rate, (12, 100, 1000), NUM_ERROR),
        (rate, (0, -100, 1000), NUM_ERROR),
    )
)
def test_loan_functions(function, args, expected):
    if expected in ERROR_CODES:
        assert function(*args) == expected
    else:
        assert function(*args) == pytest.approx(expected, rel=1E-6, abs=1E-9)


@pytest.mark.parametrize('type_', (0, 1))
@pytest.mark.parametrize('interest', (0.004, 0, -0.02))
def test_loan_functions_are_consistent(interest, type_):
    payment = pmt(interest, 24, 10000, -500, type_)
    assert fv(interest, 24, payment, 10000, type_) == pytest.approx(-500)
    assert pv(interest, 24, payment, -500, type_) == pytest.approx(10000)
    assert nper(interest, payment, 10000, -500, type_) == pytest.approx(24)
    assert rate(24, payment, 10000, -500, type_) == pytest.approx(interest, abs=1E-9)

    # pay the loan back month by month
    balance = 10000
    for period in range(1, 25):
        interest_part = ipmt(interest, period, 24, 10000, -500, type_)
        assert interest_part + ppmt(
            interest, period, 24, 10000, -500, type_) == pytest.approx(payment)
        if type_ == 0:
            assert interest_part == pytest.approx(-balance * interest)
            balance = balance * (1 + interest) + payment
        else:
            if period > 1:
                assert interest_part * (1 + interest) == pytest.approx(-balance * interest)
            balance = (balance + payment) * (1 + interest)
    assert balance == pytest.approx(500)


@pytest.mark.parametrize(
    'args, expected', (
        # the examples of the Excel documentation
        ((((-70000, 12000, 15000, 18000, 21000), ), ), -0.021244848),
        ((((-70000, 12000, 15000, 18000, 21000, 26000), ), ), 0.086630948),
        ((((-70000, 12000, 15000), ), -0.1), -0.443506941),

        ((((-100, ), (None, ), ('x', ), (True, ), (110, )), None), 0.1),
        ((((-100, 110), ), '20%'), 0.1),
        ((((-1000, 200), ), ), -0.8),
        ((((-100, 1000), ), ), 9),
        ((((100, 110), ), ), NUM_ERROR),
        ((((3, -1.5, 7, 3), ), ), NUM_ERROR),
        ((((-100, 110), ), -1), NUM_ERROR),
        ((((-100, 110), ), 'x'), VALUE_ERROR),
        ((((-100, 110), ), DIV0), DIV0),
        ((((-100, NA_ERROR), ), ), NA_ERROR),
    )
)
def test_irr(args, expected):
    if expected in ERROR_CODES:
        assert irr(*args) == expected
    else:
        assert irr(*args) == pytest.approx(expected, rel=1E-6)
