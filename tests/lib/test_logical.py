# -*- coding: UTF-8 -*-
#
# Copyright 2011-2019 by Dirk Gorissen, Stephen Rauch and Contributors
# All rights reserved.
# This file is part of the Pycel Library, Licensed under GPLv3 (the 'License')
# You may not use this work except in compliance with the License.
# You may obtain a copy of the Licence at:
#   https://www.gnu.org/licenses/gpl-3.0.en.html

import pytest
from openpyxl import Workbook
from openpyxl.worksheet.formula import ArrayFormula

import pycel.lib.logical
from pycel.excelcompiler import ExcelCompiler
from pycel.excelutil import (
    DIV0,
    ERROR_CODES,
    in_array_formula_context,
    NA_ERROR,
    NAME_ERROR,
    NULL_ERROR,
    NUM_ERROR,
    REF_ERROR,
    VALUE_ERROR,
)
from pycel.lib.function_helpers import load_to_test_module
from pycel.lib.logical import (
    _clean_logicals,
    and_,
    if_,
    iferror,
    ifna,
    ifs,
    not_,
    or_,
    switch,
    xor_,
)


# dynamic load the lib functions from excellib and apply metadata
load_to_test_module(pycel.lib.logical, __name__)


def test_logical_ws(fixture_xls_copy):
    compiler = ExcelCompiler(fixture_xls_copy('logical.xlsx'))
    result = compiler.validate_serialized()
    assert result == {}


@pytest.mark.parametrize(
    'test_value, expected', (
        ((1, '3', 2.0, 3.1, ('x', True, None)),
         (1, 2, 3.1, True)),
        ((1, '3', 2.0, 3.1, ('x', VALUE_ERROR)),
         VALUE_ERROR),
        ((1, NA_ERROR, 2.0, 3.1, ('x', VALUE_ERROR)),
         NA_ERROR),
        (('1', ('x', 'y')),
         VALUE_ERROR),
        ((),
         VALUE_ERROR),
    )
)
def test_clean_logicals(test_value, expected):
    assert _clean_logicals(*test_value) == expected


@pytest.mark.parametrize(
    'expected, test_value', (
        (False, (False,)),
        (True, (True,)),
        (True, (1, '3', 2.0, 3.1, ('x', True))),
        (True, (1, '3', 2.0, 3.1, ('x', True, None))),
        (False, (1, '3', 2.0, 3.1, ('x', False))),
        (VALUE_ERROR, (1, '3', 2.0, 3.1, ('x', VALUE_ERROR))),
        (NA_ERROR, (1, NA_ERROR, 2.0, 3.1, ('x', VALUE_ERROR))),
        (VALUE_ERROR, ('1', ('x', 'y'))),
        (VALUE_ERROR, (),),
        (NA_ERROR, (NA_ERROR, 1),),
    )
)
def test_and_(expected, test_value):
    assert and_(*test_value) == expected


@pytest.mark.parametrize(
    'test_value, error_value, expected', (
        ('A', 2, 'A'),
        (NULL_ERROR, 2, 2),
        (DIV0, 2, 2),
        (VALUE_ERROR, 2, 2),
        (REF_ERROR, 2, 2),
        (NAME_ERROR, 2, 2),
        (NUM_ERROR, 2, 2),
        (NA_ERROR, 2, 2),
        (NA_ERROR, None, 0),
        (((1, VALUE_ERROR), (VALUE_ERROR, 1)), 2, ((1, 2), (2, 1))),
        (((1, VALUE_ERROR), (VALUE_ERROR, 1)), None, ((1, 0), (0, 1))),
    )
)
def test_iferror(test_value, error_value, expected):
    if isinstance(test_value, tuple):
        with in_array_formula_context('A1'):
            assert iferror(test_value, error_value) == expected
        expected = 0 if error_value is None else error_value

    assert iferror(test_value, error_value) == expected


@pytest.mark.parametrize(
    'test_value, na_value, expected', (
        ('A', 2, 'A'),
        (NULL_ERROR, 2, NULL_ERROR),
        (DIV0, 2, DIV0),
        (VALUE_ERROR, 2, VALUE_ERROR),
        (REF_ERROR, 2, REF_ERROR),
        (NAME_ERROR, 2, NAME_ERROR),
        (NUM_ERROR, 2, NUM_ERROR),
        (NA_ERROR, 2, 2),
        (NA_ERROR, None, 0),
        (((1, NA_ERROR), (NA_ERROR, 1)), 2, ((1, 2), (2, 1))),
        (((1, NA_ERROR), (NA_ERROR, 1)), None, ((1, 0), (0, 1))),
    )
)
def test_ifna(test_value, na_value, expected):
    if isinstance(test_value, tuple):
        with in_array_formula_context('A1'):
            assert ifna(test_value, na_value) == expected
        expected = 0 if na_value is None else na_value

    assert ifna(test_value, na_value) == expected


@pytest.mark.parametrize(
    'test_value, true_value, false_value, expected', (
        ('xyzzy', 3, 2, VALUE_ERROR),
        ('0', 2, 1, VALUE_ERROR),
        (True, 2, 1, 2),
        (False, 2, 1, 1),
        ('True', 2, 1, 2),
        ('False', 2, 1, 1),
        (None, 2, 1, 1),
        (NA_ERROR, 0, 0, NA_ERROR),
        (DIV0, 0, 0, DIV0),
        (1, VALUE_ERROR, 1, VALUE_ERROR),
        (0, VALUE_ERROR, 1, 1),
        (0, 1, VALUE_ERROR, VALUE_ERROR),
        (1, 1, VALUE_ERROR, 1),
        (((1, 0), (0, 1)), 1, VALUE_ERROR,
         ((1, VALUE_ERROR), (VALUE_ERROR, 1))),
        (((1, 0), (0, 1)), 0, ((1, 2), (3, 4)), ((0, 2), (3, 0))),
        (((1, 0), (0, 1)), ((1, 2), (3, 4)), 0, ((1, 0), (0, 4))),
        (((1, 0), (0, 1)), ((1, 2), (3, 4)), ((5, 6), (7, 8)),
         ((1, 6), (7, 4))),
        (1, ((1, 2), (3, 4)), ((5, 6), (7, 8)), ((1, 2), (3, 4))),
    )
)
def test_if_(test_value, true_value, false_value, expected):
    assert if_(test_value, true_value, false_value) == expected


@pytest.mark.parametrize('test_value', (False, 0, None, 'FALSE'))
def test_if_without_false_value(test_value):
    # `is`, since 0 == False
    assert if_(test_value, 1) is False


@pytest.mark.parametrize(
    'formula, expected', (
        ('=IF(A1>5,"big")&""', 'FALSE'),
        ('=IF(A1>5,"big")=FALSE', True),
        ('=IF(A1>5,"big",)', 0),
        ('=IF(A1<5,"small")', 'small'),
    )
)
def test_if_without_false_value_formula(formula, expected):
    wb = Workbook()
    wb.active['A1'] = 1
    wb.active['B1'] = formula
    assert ExcelCompiler(excel=wb).evaluate('Sheet!B1') == expected


@pytest.mark.parametrize(
    'formula, expected', (
        ('=MIN(IF(A1:A4>2,A1:A4))', 3),
        ('=MAX(IF(A1:A4>2,-A1:A4))', -3),
        ('=AVERAGE(IF(A1:A4>2,A1:A4))', 3.5),
        ('=COUNT(IF(A1:A4>2,1))', 2),
    )
)
def test_if_without_false_value_array_formula(formula, expected):
    # the FALSE for the other rows is ignored, where a 0 would count
    wb = Workbook()
    for row in range(1, 5):
        wb.active.cell(row, 1, row)
    wb.active['B1'] = ArrayFormula('B1', formula)
    assert ExcelCompiler(excel=wb).evaluate('Sheet!B1') == expected


@pytest.mark.parametrize(
    'expected, value', (
        (10, (True, 10, True, 20, False, 30)),
        (20, (False, 10, True, 20, True, 30)),
        (30, (False, 10, False, 20, True, 30)),
        (10, ("true", 10, True, 20)),
        (20, ("false", 10, True, 20)),
        (10, (2, 10, True, 20)),
        (20, (0, 10, True, 20)),
        (10, (2.1, 10, True, 20)),
        (20, (0.0, 10, True, 20)),
        (20, (None, 10, True, 20)),
        (10, (True, 10, "xyzzy", 20)),
        (VALUE_ERROR, ("xyzzy", 10, True, 20)),
        (DIV0, (DIV0, 10, True, 20)),
        (NA_ERROR, (False, 10, 0, 20, 'false', 30)),
        (NA_ERROR, (False, 10, True)),
        ((('A', DIV0), (NA_ERROR, 4)),
         (((1, DIV0), (0, 0)), 'A', ((0, 0), (0, 1)), ((1, 2), (3, 4)))
         ),
    )
)
def test_ifs(expected, value):
    if any(isinstance(v, tuple) for v in value):
        with in_array_formula_context('A1'):
            assert ifs(*value) == expected
    else:
        assert ifs(*value) == expected


@pytest.mark.parametrize(
    'expected, test_value', (
        (False, True),
        (False, 1),
        (False, 2.1),
        (False, 'true'),
        (False, 'True'),
        (False, True),

        (True, False),
        (True, None),
        (True, 0),
        (True, 0.0),
        (True, 'false'),
        (True, 'faLSe'),

        (VALUE_ERROR, VALUE_ERROR),
        (NA_ERROR, NA_ERROR),
        (VALUE_ERROR, '3'),
        (VALUE_ERROR, ('1', ('x', 'y'))),
        (VALUE_ERROR, (),),
        (((False, True), (True, False)), ((True, False), (0, 1))),
        (((NA_ERROR, VALUE_ERROR), (True, False)), ((NA_ERROR, 'x'), (None, 'true'))),
    )
)
def test_not_(expected, test_value):
    assert not_(test_value) == expected


def test_not_range():
    wb = Workbook()
    ws = wb.active
    for row, value in enumerate((True, False, True, False, False), start=1):
        ws.cell(row, 1, value)
    ws['B1'] = '=SUM(--NOT(A1:A5))'
    ws['B2'] = '=SUMPRODUCT(--NOT(A1:A5))'
    ws['B3'] = '=NOT(A1)'

    excel_compiler = ExcelCompiler(excel=wb)
    assert (3, 3, False) == excel_compiler.evaluate(('Sheet!B1', 'Sheet!B2', 'Sheet!B3'))


@pytest.mark.parametrize(
    'expected, test_value', (
        (False, (False,)),
        (True, (True,)),
        (True, (1, '3', 2.0, 3.1, ('x', True))),
        (True, (1, '3', 2.0, 3.1, ('x', False))),
        (False, (0, '3', 0.0, '3.1', ('x', False))),
        (VALUE_ERROR, (1, '3', 2.0, 3.1, ('x', VALUE_ERROR))),
        (NA_ERROR, (1, NA_ERROR, 2.0, 3.1, ('x', VALUE_ERROR))),
        (VALUE_ERROR, ('1', ('x', 'y'))),
        (VALUE_ERROR, (),),
    )
)
def test_or_(expected, test_value):
    assert or_(*test_value) == expected


@pytest.mark.parametrize(
    'expected, test_value', (
        (1, (False, False, 1)),
        (NA_ERROR, (False, True, 1)),
        (NA_ERROR, (True, False, 1)),
        (1, (True, True, 1)),
        (True, ('plugh', False, False, 1, 1, 'xyzzy', 'xyzzy', 'plugh', True)),
        (NA_ERROR, (-2, '-2', 1)),
        (NA_ERROR, (0, False, 1)),
        (NA_ERROR, (1, NA_ERROR, 2.0, 3.1)),
        (NA_ERROR, ('1', 'x', 'y')),
        (DIV0, (DIV0, 0)),
        (DIV0, (0, DIV0)),
        (DIV0, (0, 0, DIV0)),
        (DIV0, (0, 1, -1, DIV0)),
        (VALUE_ERROR, (0, 1, VALUE_ERROR, DIV0)),
        (VALUE_ERROR, (0,)),
        (VALUE_ERROR, (0, 0)),
    )
)
def test_switch(expected, test_value):
    assert switch(*test_value) == expected
    if NA_ERROR not in test_value and expected == NA_ERROR:
        assert switch(*test_value, 'Hi Mom!') == 'Hi Mom!'
    if test_value[0] not in ERROR_CODES and len(test_value) > 2:
        assert switch(test_value[0], *(['no-match'] * 200), *test_value[1:]) == expected


@pytest.mark.parametrize(
    'expected, test_value', (
        (False, (False,)),
        (True, (True,)),
        (False, (False, False)),
        (True, (False, True)),
        (True, (True, False)),
        (False, (False, False)),
        (False, (1, '3', 2.0, 3.1, ('x', True))),
        (True, (1, '3', 2.0, 3.1, ('x', False))),
        (False, (0, '3', 0.0, '3.1', ('x', False))),
        (VALUE_ERROR, (1, '3', 2.0, 3.1, ('x', VALUE_ERROR))),
        (NA_ERROR, (1, NA_ERROR, 2.0, 3.1, ('x', VALUE_ERROR))),
        (VALUE_ERROR, ('1', ('x', 'y'))),
        (VALUE_ERROR, (),),
    )
)
def test_xor_(expected, test_value):
    assert xor_(*test_value) == expected


@pytest.mark.parametrize(
    'expected, test_value', (
        (False, (True, True)),
        (True, (True, False)),
        (False, (True, False, True)),
        (True, (1, 0)),
        (False, (0, 0)),
        (True, (2.5, ('x', 0))),
    )
)
def test_xor_is_logical(expected, test_value):
    # Excel returns a logical: 1 and 0 are numbers to ISLOGICAL() and to &
    assert xor_(*test_value) is expected


@pytest.mark.parametrize(
    'formula, expected', (
        ('=XOR(TRUE,FALSE)', True),
        ('=XOR(TRUE,TRUE)', False),
        ('=XOR(TRUE,FALSE)&""', 'TRUE'),
        ('=XOR(TRUE,TRUE)&""', 'FALSE'),
        ('=ISLOGICAL(XOR(TRUE,FALSE))', True),
        ('=ISLOGICAL(XOR(1,1))', True),
    )
)
def test_xor_in_formula(formula, expected):
    wb = Workbook()
    ws = wb.active
    ws['A1'] = formula
    result = ExcelCompiler(excel=wb).evaluate(f'{ws.title}!A1')
    assert result == expected
    assert type(result) is type(expected)
