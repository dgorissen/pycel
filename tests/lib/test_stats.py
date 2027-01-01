# -*- coding: UTF-8 -*-
#
# Copyright 2011-2021 by Dirk Gorissen, Stephen Rauch and Contributors
# All rights reserved.
# This file is part of the Pycel Library, Licensed under GPLv3 (the 'License')
# You may not use this work except in compliance with the License.
# You may obtain a copy of the Licence at:
#   https://www.gnu.org/licenses/gpl-3.0.en.html

import math

import pytest

import pycel.excellib
from pycel.excelcompiler import ExcelCompiler
from pycel.excellib import (
    sumif,
    sumifs,
)
from pycel.excelutil import (
    DIV0,
    EMPTY,
    ERROR_CODES,
    flatten,
    NA_ERROR,
    NAME_ERROR,
    NUM_ERROR,
    REF_ERROR,
    VALUE_ERROR,
)
from pycel.lib.function_helpers import load_to_test_module
from pycel.lib.stats import (
    average,
    averageif,
    averageifs,
    count,
    counta,
    countblank,
    countif,
    countifs,
    forecast,
    intercept,
    large,
    linest,
    max_,
    maxifs,
    median,
    min_,
    minifs,
    mode,
    mode_sngl,
    norm_dist,
    norm_inv,
    norm_s_dist,
    norm_s_inv,
    normdist,
    norminv,
    normsdist,
    normsinv,
    percentile,
    percentile_exc,
    percentile_inc,
    permut,
    quartile,
    quartile_exc,
    quartile_inc,
    rank,
    rank_avg,
    rank_eq,
    slope,
    small,
    stdev,
    stdev_p,
    stdev_s,
    stdevp,
    trend,
    var,
    var_p,
    var_s,
    varp,
)

# dynamic load the lib functions from excellib and apply metadata
load_to_test_module(pycel.excellib, __name__)
load_to_test_module(pycel.lib.stats, __name__)


def test_stats_ws(fixture_xls_copy):
    compiler = ExcelCompiler(fixture_xls_copy('stats.xlsx'))
    result = compiler.validate_serialized(tolerance=1e-6)
    assert result == {}


def assert_np_close(result, expected):
    for res, exp in zip(flatten(result), flatten(expected)):
        if res not in ERROR_CODES and exp not in ERROR_CODES:
            exp = pytest.approx(exp)
        if res != exp:
            assert result == expected


@pytest.mark.parametrize(
    'data, expected', (
        ((1, '3', 2.0, pytest, 3, 'x'), 2),
        (((1, '3', (2.0, pytest, 3), 'x'),), 2),
        (((-0.1, None, 'x', True),), -0.1),
        ((['x'],), DIV0),
        ((VALUE_ERROR,), VALUE_ERROR),
        (((2, VALUE_ERROR),), VALUE_ERROR),
        ((DIV0,), DIV0),
        (((2, DIV0),), DIV0),
    )
)
def test_average(data, expected):
    assert average(*data) == expected


@pytest.mark.parametrize(
    'data, expected', (
        ((12, 12), VALUE_ERROR),
        ((12, 12, 12), 12),
        ((((1, 1, 2, 2, 2), ), ((1, 1, 2, 2, 2), ), 2), 2),
        ((((1, 1, 2, 2, 2), ), ((1, 1, 2, 2, 2), ), 3), DIV0),
        ((((1, 2, 3, 4, 5), ), ((1, 2, 3, 4, 5), ), ">=3"), 4),
        ((((100, 123, 12, 23, 634), ),
          ((1, 2, 3, 4, 5), ), ">=3"), 223),
        ((((100, 123), (12, 23)), ((1, 2), (3, 4)), ">=3"), 35 / 2),
        ((((100, 123, 12, 23, None), ),
          ((1, 2, 3, 4, 5), ), ">=3"), 35 / 2),
        (('JUNK', ((), ), ((), ), ), VALUE_ERROR),
        ((((1, 2), ), ((1,), ), '', ((1, 2), ), ''), VALUE_ERROR),
        ((((1, 2, 3), ), 25, ((1, 2, 3), )), VALUE_ERROR),
        ((((1, 2), ), ), VALUE_ERROR),
        ((((1, 2, 3, 4, 5), ),
          ((1, 2, 3, 4, 5), ), ">=3",
          ((1, 2, 3, 4, 5), ), "<=4"), 7 / 2),
    )
)
def test_averageifs(data, expected):
    if isinstance(expected, type(Exception)):
        with pytest.raises(expected):
            averageifs(*data)
    else:
        assert averageifs(*data) == expected


def test_count():
    data = (
        0,
        1,
        1.1,
        '1.1',
        True,
        False,
        'A',
        'TRUE',
        'FALSE',
    )
    assert count(data, data[3], data[5], data[7])


@pytest.mark.parametrize(
    'value, is_counted, is_blank', (
        (0, 1, 0),
        ('x', 1, 0),
        (False, 1, 0),
        (DIV0, 1, 0),
        ('', 1, 1),
        (None, 0, 1),
    )
)
def test_counta_countblank(value, is_counted, is_blank):
    assert counta(value) == counta(((value, ), )) == is_counted
    assert counta(((value, 1), (value, None)), value, 2) == 3 * is_counted + 2
    assert countblank(value) == countblank(((value, ), )) == is_blank
    assert countblank(((value, 1), (value, None))) == 2 * is_blank + 1


@pytest.mark.parametrize(
    'value, criteria, expected', (
        (((7, 25, 13, 25), ), '>10', 3),
        (((7, 25, 13, 25), ), '<10', 1),
        (((7, 10, 13, 25), ), '>=10', 3),
        (((7, 10, 13, 25), ), '<=10', 2),
        (((7, 10, 13, 25), ), '<>10', 3),
        (((7, 'e', 13, 'e'), ), 'e', 2),
        (((7, 'e', 13, 'f'), ), '>e', 1),
        (((7, 25, 13, 25), ), 25, 2),
        (((7, 25, None, 25),), '<10', 1),
        (((7, 25, None, 25),), '>10', 2),
    )
)
def test_countif(value, criteria, expected):
    assert countif(value, criteria) == expected


class TestCountIfs:
    # more tests might be welcomed

    def test_countifs_regular(self):
        assert 1 == countifs(((7, 25, 13, 25), ), 25,
                             ((100, 102, 201, 20), ), ">100")

    def test_countifs_odd_args_len(self):
        assert countifs(((7, 25, 13, 25), ), 25, ((100, 102, 201, 20), )) == VALUE_ERROR

    def test_countifs_no_args(self):
        assert countifs() == VALUE_ERROR


@pytest.mark.parametrize(
    'Y, X, expected_slope, expected_intercept, expected_fit, input_x', (
        ([[1, 2, 3, 4]], [[2, 3, 4, 5]], 1, -1, 1.5, 2.5),
        ([[1, 2, 3, 4]], [[-2, -3, -4, -5]], -1, -1, 1.5, -2.5),
        ([[-1, -2, -3, -4]], [[2, 3, 4, 5]], -1, 1, -1.5, 2.5),
        (NUM_ERROR, [[2, 3, 4, 5]], NUM_ERROR, NUM_ERROR, NUM_ERROR, 2.5),
        ([[1, 2, 3, 4]], NAME_ERROR, NAME_ERROR, NAME_ERROR, NAME_ERROR, 2.5),
        ([[1, 2, 3, 4]], [[2, 3, 4, 5]], None, None, REF_ERROR, REF_ERROR),
        ([[1, 2, 3, 4]], [[2, 2, 2, 2]], DIV0, DIV0, DIV0, 2.5),
        ([[1, 2, 3, 4]], [[2, 3, 4, 5], [1, 2, 4, 8]], NA_ERROR, NA_ERROR, 1.5, ((2.5, 2),)),
        ([[1, 2, 3, 4]], [[2, 3, 4, 5], [1, 2, 4, 8]], NA_ERROR, NA_ERROR, REF_ERROR, ((2.5,),)),
    )
)
def test_forecast_intercept_slope_trend(
        Y, X, expected_slope, expected_intercept, expected_fit, input_x):
    def approx_with_error(result):
        if result in ERROR_CODES:
            return result
        else:
            return pytest.approx(result)

    if expected_fit is not None:
        expected = NA_ERROR if isinstance(input_x, tuple) else expected_fit
        assert forecast(input_x, Y, X) == approx_with_error(expected)
    if expected_intercept is not None:
        assert intercept(Y, X) == approx_with_error(expected_intercept)
    if expected_slope is not None:
        assert slope(Y, X) == approx_with_error(expected_slope)

    if expected_fit not in ERROR_CODES and not isinstance(input_x, tuple):
        assert trend(Y, X, [[input_x, input_x]])[0][0] == approx_with_error(expected_fit)
        assert trend(Y, X, [[input_x, input_x]])[0][1] == approx_with_error(expected_fit)

    if expected_fit == NA_ERROR:
        expected_fit = REF_ERROR
    if expected_fit == DIV0:
        expected_fit = sum(Y[0]) / len(Y[0])
    assert trend(Y, X, input_x) == approx_with_error(expected_fit)


@pytest.mark.parametrize(
    'Y, X, expected_slope, expected_intercept, expected_forecast', (
        # a pair with an empty cell, text or a logical value is ignored
        (((1, ), (2, ), (None, ), (4, )), ((2, ), (3, ), (9, ), (5, )), 1, -1, 1.5),
        (((1, ), (2, ), (3, ), (4, )), ((2, ), (3, ), (None, ), (5, )), 1, -1, 1.5),
        (((1, 2, 3, 'a'), ), ((2, 3, 4, 5), ), 1, -1, 1.5),
        (((1, 2, 3, 4), ), ((2, 3, 4, '5'), ), 1, -1, 1.5),
        (((1, 2, True, 4), ), ((2, 3, 4, 5), ), 1, -1, 1.5),
        (((None, 2, 3, 4), ), ((2, 'a', 4, 5), ), 1, -1, 1.5),
        # fewer than two pairs are left
        (((1, None), ), ((2, 3), ), DIV0, DIV0, DIV0),
        (((None, None), ), ((2, 3), ), DIV0, DIV0, DIV0),
        ((('a', 'b'), ), ((2, 3), ), DIV0, DIV0, DIV0),
        (1, 2, DIV0, DIV0, DIV0),
        # only the number of cells has to match, not the shape
        (((1, 2), (3, 4)), ((2, 3, 4, 5), ), 1, -1, 1.5),
        (((1, ), (2, ), (3, )), ((2, 3, 4), ), 1, -1, 1.5),
        (((1, 2, 3, None), ), ((2, 3, 4), ), NA_ERROR, NA_ERROR, NA_ERROR),
    )
)
def test_forecast_intercept_slope_ignored_pairs(
        Y, X, expected_slope, expected_intercept, expected_forecast):
    for result, expected in (
        (slope(Y, X), expected_slope),
        (intercept(Y, X), expected_intercept),
        (forecast(2.5, Y, X), expected_forecast),
    ):
        if expected in ERROR_CODES:
            assert result == expected
        else:
            assert result == pytest.approx(expected)


@pytest.mark.parametrize(
    'Y, X', (
        ([[1, 2, 3, 'a']], [[2, 3, 4, 5]]),
        ([[1, 2, 3, 4]], [[2, 3, 4, 'a']]),
    )
)
def test_trend_non_numeric(Y, X):
    assert trend(Y, X, 2.5) == VALUE_ERROR


class TestVariousIfsSizing:

    test_vector = tuple(range(1, 7)) + tuple('abcdef')
    test_vectors = ((test_vector, ), ) * 4 + (test_vector[0],) * 4

    conditions = '>3', '<=2', '<=c', '>d'
    data_columns = ('averageif', 'countif', 'sumif', 'averageifs',
                    'countifs', 'maxifs', 'minifs', 'sumifs')

    responses_list = (
        (5, 3, 15, 5, 3, 6, 4, 15),
        (1.5, 2, 3, 1.5, 2, 2, 1, 3),
        (DIV0, 3, 0, DIV0, 3, 0, 0, 0),
        (DIV0, 2, 0, DIV0, 2, 0, 0, 0),

        (DIV0, 0, 0, DIV0, 0, 0, 0, 0),
        (1, 1, 1, 1, 1, 1, 1, 1),
        (DIV0, 0, 0, DIV0, 0, 0, 0, 0),
        (DIV0, 0, 0, DIV0, 0, 0, 0, 0),
    )

    responses = dict(
        (dc, tuple((r, cond, tv) for r, cond, tv in zip(resp, conds, tvs)))
        for dc, resp, tvs, conds in zip(
            data_columns, zip(*responses_list), (test_vectors, ) * 8,
            ((conditions + conditions), ) * 8
        ))

    params = 'expected, criteria, values'

    @staticmethod
    @pytest.mark.parametrize(params, responses['averageif'])
    def test_averageif(expected, criteria, values):
        assert averageif(values, criteria) == expected
        assert averageif(values, criteria, values) == expected

    @staticmethod
    @pytest.mark.parametrize(params, responses['countif'])
    def test_countif(expected, criteria, values):
        assert countif(values, criteria) == expected

    @staticmethod
    @pytest.mark.parametrize(params, responses['sumif'])
    def test_sumif(expected, criteria, values):
        assert sumif(values, criteria) == expected
        assert sumif(values, criteria, values) == expected

    @staticmethod
    @pytest.mark.parametrize(params, responses['averageifs'])
    def test_averageifs(expected, criteria, values):
        assert averageifs(values, values, criteria) == expected

    @staticmethod
    @pytest.mark.parametrize(params, responses['countifs'])
    def test_countifs(expected, criteria, values):
        assert countifs(values, criteria) == expected

    @staticmethod
    @pytest.mark.parametrize(params, responses['maxifs'])
    def test_maxifs(expected, criteria, values):
        assert maxifs(values, values, criteria) == expected

    @staticmethod
    @pytest.mark.parametrize(params, responses['minifs'])
    def test_minifs(expected, criteria, values):
        assert minifs(values, values, criteria) == expected

    @staticmethod
    @pytest.mark.parametrize(params, responses['sumifs'])
    def test_sumifs(expected, criteria, values):
        assert sumifs(values, values, criteria) == expected

    def test_ifs_size_errors(self):
        criteria, v1 = self.responses['sumifs'][0][1:]
        v2 = (v1[0][:-1], )
        assert countifs(v1, criteria, v2, criteria) == VALUE_ERROR
        assert sumifs(v1, v1, criteria, v2, criteria) == VALUE_ERROR
        assert maxifs(v1, v1, criteria, v2, criteria) == VALUE_ERROR
        assert minifs(v1, v1, criteria, v2, criteria) == VALUE_ERROR
        assert averageifs(v1, v1, criteria, v2, criteria) == VALUE_ERROR


@pytest.mark.parametrize(
    'data, k, expected', (
        ([3, 1, 2], 0, NUM_ERROR),
        ([3, 1, 2], 1, 3),
        ([3, 1, 2], 2, 2),
        ([3, 1, 2], 3, 1),
        ([3, 1, 2], 4, NUM_ERROR),
        ([3, 1, 2], '2', 2),
        ([3, 1, 2], 1.1, 2),
        ([3, 1, 2], '1.1', 2),
        ([3, 1, 2], 0.1, NUM_ERROR),
        ([3, 1, 2], 3.1, NUM_ERROR),
        ([3, 1, 2], 'abc', VALUE_ERROR),
        ([3, 1, 2], True, 3),
        ([3, 1, 2], False, NUM_ERROR),
        ([3, 1, 2], 'True', VALUE_ERROR),
        ([3, 1, 2], REF_ERROR, REF_ERROR),
        ([3, 1, 2], EMPTY, VALUE_ERROR),
        (REF_ERROR, 2, REF_ERROR),
        (None, 2, NUM_ERROR),
        ('abc', 2, NUM_ERROR),
        (99, 1, 99),
        ('99', 1, 99),
        ('99.9', 1, 99.9),
        (['99', 9], 1, 9),
        (['99.9', 9], 2, NUM_ERROR),
        ([3, 1, 2], None, NUM_ERROR),
        ([3, 1, 2], 0, NUM_ERROR),
        ([3, 1, 2], 4, NUM_ERROR),
        ([3, 1, 'aa'], 2, 1),
        ([3, 1, 'aa'], 3, NUM_ERROR),
        ([3, 1, True], 1, 3),
        ([3, 1, True], 3, NUM_ERROR),
        ([3, 1, '2'], 2, 1),
        ([3, 1, REF_ERROR], 1, REF_ERROR),
    )
)
def test_large(data, k, expected):
    assert large(data, k) == expected


@pytest.mark.parametrize(
    'probability, expected', (
        (1E-20, -9.2623400897984076),
        (1E-10, -6.3613409024040562),
        (0.001, -3.0902323061678135),
        (0.02, -2.053748910631823),
        (0.1, -1.2815515655446004),
        (0.3, -0.52440051270804082),
        (0.5, 0),
        (0.7, 0.52440051270804066),
        (0.908789, 1.3333346730441),
        (0.975, 1.9599639845400539),
        (0.999999, 4.7534243088170878),
        (1 - 1E-12, 7.0344869100478352),
    )
)
def test_norm_s_inv(probability, expected):
    assert norm_s_inv(probability) == pytest.approx(expected, rel=1e-14, abs=1e-15)
    assert normsinv(probability) == pytest.approx(expected, rel=1e-14, abs=1e-15)


@pytest.mark.parametrize(
    'probability', (1E-300, 1E-100, 1E-15, 0.01, 0.25, 0.6, 0.95, 0.999))
def test_norm_s_inv_round_trip(probability):
    z = norm_s_inv(probability)
    assert 0.5 * math.erfc(-z / math.sqrt(2)) == pytest.approx(probability, rel=1e-13)


@pytest.mark.parametrize(
    'probability, mean, standard_dev, expected', (
        # the example in the Excel documentation
        (0.908789, 40, 1.5, 42.000002),
        (0.5, 40, 1.5, 40),
        ('0.5', 40, 1.5, 40),
        (0, 40, 1.5, NUM_ERROR),
        (1, 40, 1.5, NUM_ERROR),
        (-0.1, 40, 1.5, NUM_ERROR),
        (0.5, 40, 0, NUM_ERROR),
        (0.5, 40, -1.5, NUM_ERROR),
        ('x', 40, 1.5, VALUE_ERROR),
        (0.5, 'x', 1.5, VALUE_ERROR),
        (NA_ERROR, 40, 1.5, NA_ERROR),
        (0.5, 40, DIV0, DIV0),
    )
)
def test_norm_inv(probability, mean, standard_dev, expected):
    for function in (norm_inv, norminv):
        result = function(probability, mean, standard_dev)
        if isinstance(expected, str):
            assert result == expected
        else:
            assert result == pytest.approx(expected, rel=1e-7)


@pytest.mark.parametrize('probability, expected', (
    (0, NUM_ERROR), (1, NUM_ERROR), (2, NUM_ERROR), ('x', VALUE_ERROR), (DIV0, DIV0)))
def test_norm_s_inv_errors(probability, expected):
    assert norm_s_inv(probability) == expected
    assert normsinv(probability) == expected


@pytest.mark.parametrize(
    'z, expected', (
        (-37.5, 4.605353009581955e-308),
        (-30, 4.906713927148187e-198),
        (-10, 7.619853024160525e-24),
        (-3, 0.0013498980316300946),
        (-1E-10, 0.49999999996010575),
        (0, 0.5),
        (1E-10, 0.5000000000398942),
        (1, 0.8413447460685429),
        (1.96, 0.9750021048517795),
        (3, 0.9986501019683699),
        (40, 1.0),
    )
)
def test_norm_s_dist_cumulative(z, expected):
    assert norm_s_dist(z, True) == pytest.approx(expected, rel=1e-12)
    assert normsdist(z) == pytest.approx(expected, rel=1e-12)


@pytest.mark.parametrize(
    'z, expected', (
        (0, 0.3989422804014327),
        (1, 0.24197072451914337),
        (-2, 0.05399096651318806),
        (40, 0.0),
    )
)
def test_norm_s_dist_density(z, expected):
    assert norm_s_dist(z, False) == pytest.approx(expected, rel=1e-12)


@pytest.mark.parametrize(
    'x, mean, standard_dev, cumulative, expected', (
        # the examples in the Excel documentation
        (42, 40, 1.5, True, 0.9087887802741321),
        (42, 40, 1.5, False, 0.10934004978399575),
        (40, 40, 1.5, True, 0.5),
        (-5, 0, 2, True, 0.006209665325776132),
        (42, 40, 1.5, 1, 0.9087887802741321),
        (42, 40, 1.5, 0, 0.10934004978399575),
        ('42', 40, 1.5, True, 0.9087887802741321),
        (42, 40, 0, True, NUM_ERROR),
        (42, 40, -1.5, False, NUM_ERROR),
        ('x', 40, 1.5, True, VALUE_ERROR),
        (42, 40, 1.5, 'x', VALUE_ERROR),
        (NA_ERROR, 40, 1.5, True, NA_ERROR),
        (42, DIV0, 1.5, True, DIV0),
    )
)
def test_norm_dist(x, mean, standard_dev, cumulative, expected):
    for function in (norm_dist, normdist):
        result = function(x, mean, standard_dev, cumulative)
        if isinstance(expected, str):
            assert result == expected
        else:
            assert result == pytest.approx(expected, rel=1e-12)


def test_norm_s_dist_errors():
    assert norm_s_dist('x', True) == VALUE_ERROR
    assert norm_s_dist(1, NA_ERROR) == NA_ERROR
    assert normsdist(DIV0) == DIV0


@pytest.mark.parametrize(
    'X, Y, const, stats, expected', (
        ([[1, 2, 3]], [[2, 3, 4]], None, None, ((1, -1),)),
        ([[1, 2, 3]], [[2, 3, 4]], True, None, ((1, -1),)),
        ([[1, 2, 3]], [[2, 3, 4]], False, None, ((0.6896551724137928, 0),)),
        ([[1, 2, 3]], [[2, 3, 4]], True, False, ((1, -1),)),
        ([[1, 2, 3]], [[2, 3, 4]], False, False, ((0.6896551724137928, 0),)),
        ([[1, 2, 3]], [[2, 3, 4]], None, True, (
            (1, -1.0),
            (0, 0),
            (1.0, 0),
            ('#NUM!', 1),
            (2, 0),
        )),
        ([[1, 2, 3]], [[2, 3, 4]], True, True, (
            (1, -1.0),
            (0, 0),
            (1.0, 0),
            ('#NUM!', 1),
            (2, 0),
        )),
        ([[1, 2, 3]], [[2, 3, 4]], False, True, (
            (0.6896551724137928, 0),
            (0.05972588991616818, NA_ERROR),
            (0.9852216748768473, 0.32163376045133846),
            (133.33333333333348, 2),
            (13.79310344827585, 0.20689655172413793),
        )),
        ([[True, 2, 3]], [[2, 3, 4]], None, None, ((1, -1),)),
        ([['1', 2, 3]], [[2, 3, 4]], None, None, VALUE_ERROR),
        ([[1, 2, 3]], [[2, 3, '4']], None, None, VALUE_ERROR),
        ([[1, 2, 3]], [[2, 3, VALUE_ERROR]], None, None, VALUE_ERROR),
        ([[1, 2, 3]], [[2, 3, DIV0]], None, None, VALUE_ERROR),
        ([[NAME_ERROR, 2, 3]], [[2, 3, 4]], None, None, VALUE_ERROR),
        ([[1, 2, 3]], [[2, 3]], None, None, REF_ERROR),
        ([[1, 2, 3]], [[2, 2, 2]], None, None, ((0, 2),)),
        ([[1, 2, 3]], [[2, 2, 2], [3, 3, 3]], None, None, ((0, 0, 2),)),
        ([[1, 2, 3]], [[2, 2, 2], [3, 3, 3]], None, True, (
            (0, 0, 2),
            (0, 0, 0),
            (1, 0, NA_ERROR),
            (NUM_ERROR, 0, NA_ERROR),
            (2, 0, NA_ERROR),
        )),
    )
)
def test_linest(X, Y, const, stats, expected):
    assert_np_close(linest(X, Y, const, stats), expected)


@pytest.mark.parametrize(
    'data, max_expected, min_expected', (
        ('abcd', 0, 0),
        ((2, None, 'x', 3), 3, 2),
        ((-0.1, None, 'x', True), -0.1, -0.1),
        (VALUE_ERROR, VALUE_ERROR, VALUE_ERROR),
        ((2, VALUE_ERROR), VALUE_ERROR, VALUE_ERROR),
        (DIV0, DIV0, DIV0),
        ((2, DIV0), DIV0, DIV0),
    )
)
def test_max_min(data, max_expected, min_expected):
    assert max_(data) == max_expected
    assert min_(data) == min_expected


@pytest.mark.parametrize(
    'data, k, expected', (
        ([3, 1, 2], 0, NUM_ERROR),
        ([3, 1, 2], 1, 1),
        ([3, 1, 2], 2, 2),
        ([3, 1, 2], 3, 3),
        ([3, 1, 2], 4, NUM_ERROR),
        ([3, 1, 2], '2', 2),
        ([3, 1, 2], 1.1, 1),
        ([3, 1, 2], '1.1', 1),
        ([3, 1, 2], 1.9, 1),
        ([3, 1, 2], 2.5, 2),
        ([3, 1, 2], 0.1, NUM_ERROR),
        ([3, 1, 2], 0.99, NUM_ERROR),
        ([3, 1, 2], 3.1, NUM_ERROR),
        ([3, 1, 2], 'abc', VALUE_ERROR),
        ([3, 1, 2], True, 1),
        ([3, 1, 2], False, NUM_ERROR),
        ([3, 1, 2], 'True', VALUE_ERROR),
        ([3, 1, 2], REF_ERROR, REF_ERROR),
        ([3, 1, 2], EMPTY, VALUE_ERROR),
        (REF_ERROR, 2, REF_ERROR),
        (None, 2, NUM_ERROR),
        ('abc', 2, NUM_ERROR),
        (99, 1, 99),
        ('99', 1, 99),
        ('99.9', 1, 99.9),
        (['99', 999], 1, 999),
        (['99.9', 999], 2, NUM_ERROR),
        ([3, 1, 2], None, NUM_ERROR),
        ([3, 1, 2], 0, NUM_ERROR),
        ([3, 1, 2], 4, NUM_ERROR),
        ([3, 1, 'aa'], 2, 3),
        ([3, 1, 'aa'], 3, NUM_ERROR),
        ([3, 1, True], 1, 1),
        ([3, 1, True], 3, NUM_ERROR),
        ([3, 1, '2'], 2, 3),
        ([3, 1, REF_ERROR], 1, REF_ERROR),
    )
)
def test_small(data, k, expected):
    assert small(data, k) == expected


@pytest.mark.parametrize(
    'Y, X, new_X, expected', (
        ([[1, 2, 3, 4]], None, None, [[1, 2, 3, 4]]),
        ([[1, 2, 3, 4]], [[2, 3, 4, 5]], None, [[1, 2, 3, 4]]),
        ([[1, 2, 3, 4]], [[2, 3, 4, 5]], [[1, 2]], [[0, 1]]),
        ([[1, 2, 3, 4]], None, [[2, 3, 4, 5]], [[2, 3, 4, 5]]),
        ([[1, 2, 3, 4]], None, 3, 3),
        ([[1, 2, 3]], [[2, 2, 2], [3, 3, 3]], 1, REF_ERROR),
        ([[1, 2, 3]], [[2, 2, 2], [3, 3, 3]], None, ((2, 2, 2),)),
    )
)
def test_trend_shapes(Y, X, new_X, expected):
    import numpy as np

    expected = tuple(flatten(expected))
    result = np.array(trend(Y, X, new_X, True)).ravel()
    assert_np_close(result, expected)

    result = np.array(trend([[x] for x in Y[0]], X, new_X)).ravel()
    assert_np_close(result, expected)

    if X is not None and new_X is None:
        result = np.array(trend([[x] for x in Y[0]], np.array(X).transpose(), None)).ravel()
        assert_np_close(result, expected)


@pytest.mark.parametrize(
    'rng, criteria, expected', (
        # wildcard criteria only match text cells; numeric, boolean and
        # empty cells must not crash the match (issue #160)
        (((1, 'a', 'abc', None, 'ab'),), 'a*', 3),
        (((1, 'a', 'abc', None, 'ab'),), 'a?', 1),
        (((2, True, False, 'a?c'),), 'a?c', 1),
        (((2, True, False, 'a?c'),), 'a?d', 0),
        (((1.5, 'x*', 'yx'),), 'x*', 1),
        (((None, None, None),), 'a*', 0),
        (((1, 'a', 'abc', None, 'xyz'),), '<>a*', 3),
        (((1, 'a', 'abc', None, 'xyz'),), '<>*', 2),
    )
)
def test_countif_wildcard_mixed_types(rng, criteria, expected):
    assert countif(rng, criteria) == expected
    assert countifs(rng, criteria) == expected


@pytest.mark.parametrize(
    'func, op_range, expected', (
        # an error cell inside the aggregated range propagates
        # instead of raising / silently returning zero
        (sumifs, ((1, DIV0, 3),), DIV0),
        (averageifs, ((1, DIV0, 3),), DIV0),
        (maxifs, ((1, DIV0, 3),), DIV0),
        (minifs, ((1, DIV0, 3),), DIV0),
        (sumifs, ((1, 2, NA_ERROR),), NA_ERROR),
        (maxifs, ((1, 2, NA_ERROR),), NA_ERROR),
    )
)
def test_ifs_error_cells_propagate(func, op_range, expected):
    rng = ((1, 1, 1), )
    assert func(op_range, rng, 1) == expected


@pytest.mark.parametrize(
    'values, criteria, expected', (
        # values, criteria, (sumifs, averageifs, maxifs, minifs)
        ((10, True, False, '30', None, -3), '>0', (7, 3.5, 10, -3)),
        ((10, True, False, '30', None, -3), '<4', (10, 10, 10, 10)),
        ((10, True, False, '30', None, -3), '>1', (-3, -3, -3, -3)),
        ((10, True, False, '30', None, -3), 2, (0, DIV0, 0, 0)),
        ((True, False, None, 'a', '5', True), '>0', (0, DIV0, 0, 0)),
    )
)
def test_ifs_ignore_logical_values(values, criteria, expected):
    rng = ((1, 2, 3, 4, 5, 6), )
    results = tuple(
        func((values, ), rng, criteria)
        for func in (sumifs, averageifs, maxifs, minifs)
    )
    assert results == expected


def test_maxifs_odd_args_len():
    assert maxifs((1, 2), (1, 2)) == VALUE_ERROR


def test_minifs_odd_args_len():
    assert minifs((1, 2), (1, 2)) == VALUE_ERROR


@pytest.mark.parametrize(
    'number, number_chosen, expected', (
        (8, 2, 56),
        (10, 3, 720),
        (5, 5, 120),
        (5, 0, 1),
        (0, 0, 1),
        (5.9, 2.9, 20),
        ('5', '2', 20),
        (True, 1, 1),
        (170, 170, math.factorial(170)),
        (171, 171, NUM_ERROR),
        (1029, 514, NUM_ERROR),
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
def test_permut(number, number_chosen, expected):
    assert permut(number, number_chosen) == expected


@pytest.mark.parametrize(
    'data, expected', (
        ((1, 2, 3, 4, 5), 3),
        ((1, 2, 3, 4, 5, 6), 3.5),
        ((3, -1, 10), 3),
        ((7,), 7),
        ((((1, ), (None, ), ('x', ), ('9', ), (True, ), (4, )),), 2.5),
        ((), NUM_ERROR),
        ((((None, 'x', True), ),), NUM_ERROR),
        ((((2, DIV0), ),), DIV0),
        ((NA_ERROR, 1), NA_ERROR),
    )
)
def test_median(data, expected):
    assert median(*data) == expected


# the example of the Excel documentation for these functions
STRENGTHS = 1345, 1301, 1368, 1322, 1310, 1370, 1318, 1350, 1303, 1299


@pytest.mark.parametrize(
    'data, sample, population', (
        (STRENGTHS, 754.2666667, 678.84),
        (tuple((x, ) for x in STRENGTHS), 754.2666667, 678.84),
        (((2, None, 'x', '9', True, 4), ), 2, 1),
        ((0.1, 0.1, 0.1), 0, 0),
        ((1E+9 + 4, 1E+9 + 7, 1E+9 + 13, 1E+9 + 16), 30, 22.5),
        ((5, ), DIV0, 0),
        ((), DIV0, DIV0),
        ((None, 'x', True), DIV0, DIV0),
        ((1E+200, -1E+200), NUM_ERROR, NUM_ERROR),
        ((2, DIV0), DIV0, DIV0),
        ((NA_ERROR, 1), NA_ERROR, NA_ERROR),
    )
)
def test_variance(data, sample, population):
    def root(value):
        return value if value in ERROR_CODES else math.sqrt(value)

    for function in (var, var_s):
        assert function(data) == pytest.approx(sample)
    for function in (var_p, varp):
        assert function(data) == pytest.approx(population)
    for function in (stdev, stdev_s):
        assert function(data) == pytest.approx(root(sample))
    for function in (stdev_p, stdevp):
        assert function(data) == pytest.approx(root(population))


@pytest.mark.parametrize(
    'k, inclusive, exclusive', (
        (0, 1, NUM_ERROR),
        (0.1, 1.3, NUM_ERROR),
        (0.25, 1.75, 1.25),
        (0.3, 1.9, 1.5),
        (0.5, 2.5, 2.5),
        (0.8, 3.4, 4),
        (1, 4, NUM_ERROR),
        (-0.1, NUM_ERROR, NUM_ERROR),
        (1.1, NUM_ERROR, NUM_ERROR),
        ('50%', 2.5, 2.5),
        ('x', VALUE_ERROR, VALUE_ERROR),
        (DIV0, DIV0, DIV0),
    )
)
def test_percentile(k, inclusive, exclusive):
    data = ((3, None), (1, 'x'), (4, True), (2, '9'))
    for function in (percentile, percentile_inc):
        result = function(data, k)
        assert result == inclusive or result == pytest.approx(inclusive)
    result = percentile_exc(data, k)
    assert result == exclusive or result == pytest.approx(exclusive)


@pytest.mark.parametrize(
    'quart, inclusive, exclusive', (
        (0, 1, NUM_ERROR),
        (1, 1.75, 1.25),
        (1.9, 1.75, 1.25),
        (2, 2.5, 2.5),
        (3, 3.25, 3.75),
        (4, 4, NUM_ERROR),
        (5, NUM_ERROR, NUM_ERROR),
        (-0.5, NUM_ERROR, NUM_ERROR),
        (-1, NUM_ERROR, NUM_ERROR),
    )
)
def test_quartile(quart, inclusive, exclusive):
    data = ((3, 1), (4, 2))
    assert quartile(data, quart) == quartile_inc(data, quart) == inclusive
    assert quartile_exc(data, quart) == exclusive


@pytest.mark.parametrize(
    'function', (percentile, percentile_inc, percentile_exc, quartile, quartile_exc)
)
def test_percentile_errors_and_arrays(function):
    assert function(((None, 'x'), ), 0.5) == NUM_ERROR
    assert function(((1, NA_ERROR), ), 0.5) == NA_ERROR
    assert function(((7, ), ), 1.1 if function is percentile else 9) == NUM_ERROR
    data = ((1, 2, 3, 4, 5), )
    assert function(data, ((0.25, 1), )) == ((function(data, 0.25), function(data, 1)), )


@pytest.mark.parametrize(
    'number, order, first, average', (
        (7, 0, 1, 1),
        (3.5, 0, 2, 2.5),
        (1, 0, 5, 5),
        (1, 1, 1, 1),
        (3.5, 1, 3, 3.5),
        (7, True, 5, 5),
        ('7', None, 1, 1),
        (2.5, 0, NA_ERROR, NA_ERROR),
        ('x', 0, VALUE_ERROR, VALUE_ERROR),
        (DIV0, 0, DIV0, DIV0),
    )
)
def test_rank(number, order, first, average):
    ref = ((7, 'x'), (3.5, None), (3.5, True), (1, '9'), (2, ''))
    assert rank(number, ref, order) == rank_eq(number, ref, order) == first
    assert rank_avg(number, ref, order) == average


def test_rank_error_in_ref():
    assert rank(1, ((1, NUM_ERROR), )) == NUM_ERROR


@pytest.mark.parametrize(
    'args, expected', (
        ((((5.6, 4, 4, 3, 2, 4), ), ), 4),
        ((((1, 2, 2, 1), ), ), 1),
        ((((2, None, 'x', True, 1), ), 1), 1),
        ((((1, 2, 3), ), ), NA_ERROR),
        ((((None, 'x'), ), ), NA_ERROR),
        ((((1, 1, DIV0), ), ), DIV0),
    )
)
def test_mode(args, expected):
    assert mode(*args) == mode_sngl(*args) == expected
