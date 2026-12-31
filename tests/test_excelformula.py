# -*- coding: UTF-8 -*-
#
# Copyright 2011-2019 by Dirk Gorissen, Stephen Rauch and Contributors
# All rights reserved.
# This file is part of the Pycel Library, Licensed under GPLv3 (the 'License')
# You may not use this work except in compliance with the License.
# You may obtain a copy of the Licence at:
#   https://www.gnu.org/licenses/gpl-3.0.en.html

import ast
import collections
import logging
import os
import pickle
from unittest import mock

import numpy as np
import pytest

from pycel.excelformula import (
    ASTNode,
    ExcelFormula,
    FormulaEvalError,
    FormulaParserError,
    Token,
    Tokenizer,
    UnknownFunction,
)
from pycel.excelutil import (
    AddressCell,
    DIV0,
    NAME_ERROR,
    NULL_ERROR,
    VALUE_ERROR,
)


FormulaTest = collections.namedtuple('FormulaTest', 'formula rpn python_code')


@pytest.fixture(scope='session')
def empty_eval_context():
    return ExcelFormula.build_eval_context(
        None, None, logging.getLogger('pycel_x'))


def stringify_rpn(e):
    return "|".join([str(x) for x in e])


range_inputs = [
    FormulaTest(
        '=$A1',
        '$A1',
        '_C_("A1")'),
    FormulaTest(
        '=$B$2',
        '$B$2',
        '_C_("B2")'),
    FormulaTest(
        '=SUM(B5:B15)',
        'B5:B15|SUM',
        'sum_(_R_("B5:B15"))'),
    FormulaTest(
        '=SUM(B5:B15,D5:D15)',
        'B5:B15|D5:D15|SUM',
        'sum_(_R_("B5:B15"), _R_("D5:D15"))'),
    FormulaTest(
        '=SUM(B5:B15 A7:D7)',
        'B5:B15|A7:D7| |SUM',
        'sum_(_R_(str(_REF_("B5:B15") & _REF_("A7:D7"))))'),
    FormulaTest(
        '=SUM( sheet1!A1:A2)',
        'sheet1!A1:A2|SUM',
        'sum_(_R_("sheet1!A1:A2"))'),
    FormulaTest(
        '=SUM(sheet1!A1:A2 )',
        'sheet1!A1:A2|SUM',
        'sum_(_R_("sheet1!A1:A2"))'),
    FormulaTest(
        '=SUM(sheet1! A1:A2)',
        'sheet1!A1:A2|SUM',
        'sum_(_R_("sheet1!A1:A2"))'),
    FormulaTest(
        '=SUM(sheet1 !A1:A2)',
        'sheet1!A1:A2|SUM',
        'sum_(_R_("sheet1!A1:A2"))'),
    FormulaTest(
        '=SUM(sheet1!A1 :A2)',
        'sheet1!A1:A2|SUM',
        'sum_(_R_("sheet1!A1:A2"))'),
    FormulaTest(
        '=SUM(sheet1!A1: A2)',
        'sheet1!A1:A2|SUM',
        'sum_(_R_("sheet1!A1:A2"))'),
    FormulaTest(
        '=SUM(sheet1!A1 : A2)',
        'sheet1!A1:A2|SUM',
        'sum_(_R_("sheet1!A1:A2"))'),
    FormulaTest(
        '=SUM((A:A,1:1))',
        'A:A|1:1|,|SUM',
        'sum_(_R_("A:A"), _R_("1:1"))'),
    FormulaTest(
        '=SUM((A:A A1:B1))',
        'A:A|A1:B1| |SUM',
        'sum_(_R_(str(_REF_("A:A") & _REF_("A1:B1"))))'),
    FormulaTest(
        '=SUM(D9:D11,E9:E11,F9:F11)',
        'D9:D11|E9:E11|F9:F11|SUM',
        'sum_(_R_("D9:D11"), _R_("E9:E11"), _R_("F9:F11"))'),
    FormulaTest(
        '=SUM((D9:D11,(E9:E11,F9:F11)))',
        'D9:D11|E9:E11|F9:F11|,|,|SUM',
        'sum_(_R_("D9:D11"), (_R_("E9:E11"), _R_("F9:F11")))'),
    FormulaTest(
        '=SUMIF(A1:A5, ">""", B1:B5)',
        'A1:A5|">"""|B1:B5|SUMIF',
        'sumif(_R_("A1:A5"), ">\\"", _R_("B1:B5"))'),
    FormulaTest(
        '={SUM(B2:D2*B3:D3)}',
        'B2:D2|B3:D3|*|SUM|ARRAYROW|ARRAY',
        '((sum_(_R_("B2:D2") * _R_("B3:D3")),),)'),
    FormulaTest(
        '=RIGHT({"A","B"},A2:B2)',
        '"A"|"B"|ARRAYROW|ARRAY|A2:B2|RIGHT',
        'right((("A", "B",),), _R_("A2:B2"))'),
    FormulaTest(
        '=LEFT({"A";"B"},B1:B2)',
        '"A"|ARRAYROW|"B"|ARRAYROW|ARRAY|B1:B2|LEFT',
        'left((("A",), ("B",),), _R_("B1:B2"))'),
    FormulaTest(
        '=MID({"A","B";"C","D"},A1:B2)',
        '"A"|"B"|ARRAYROW|"C"|"D"|ARRAYROW|ARRAY|A1:B2|MID',
        'mid((("A", "B",), ("C", "D",),), _R_("A1:B2"))'),
    FormulaTest(
        '=SUM(123 + SUM(456) + (45<6))+456+789',
        '123|456|SUM|+|45|6|<|+|SUM|456|+|789|+',
        '(sum_((123 + sum_(456)) + (45 < 6)) + 456) + 789'),
    FormulaTest(
        '=AVG(((((123 + 4 + AVG(A1:A2))))))',
        '123|4|+|A1:A2|AVG|+|AVG',
        'avg((123 + 4) + avg(_R_("A1:A2")))'),
]

basic_inputs = [
    FormulaTest(
        '=SUM((A:A 1:1))',
        'A:A|1:1| |SUM',
        'sum_(_R_(str(_REF_("A:A") & _REF_("1:1"))))'),
    FormulaTest(
        '=A1',
        'A1',
        '_C_("A1")'),
    FormulaTest(
        '=50',
        '50',
        '50'),
    FormulaTest(
        '=1+1',
        '1|1|+',
        '1 + 1'),
    FormulaTest(
        '=atan2(A1,B1)',
        'A1|B1|atan2',
        'atan2_(_C_("A1"), _C_("B1"))'),
    FormulaTest(
        '=5*log(sin()+2)',
        '5|sin|2|+|log|*',
        '5 * log(sin() + 2)'),
    FormulaTest(
        '=5*log(sin(3,7,9)+2)',
        '5|3|7|9|sin|2|+|log|*',
        '5 * log(sin(3, 7, 9) + 2)'),
    FormulaTest(
        '="x"="y"',
        '"x"|"y"|=',
        '"x" == "y"'),
    FormulaTest(
        '="x"=1',
        '"x"|1|=',
        '"x" == 1'),
    FormulaTest(
        '=3 +1-5',
        '3|1|+|5|-',
        '(3 + 1) - 5'),
    FormulaTest(
        '=3 + 4 * 5',
        '3|4|5|*|+',
        '3 + (4 * 5)'),
    FormulaTest(
        '=+3',
        '3',
        '3'),
    FormulaTest(
        '=PI()',
        'PI',
        'pi'),
    FormulaTest(
        '=_xlfn.FUNCTION(L45)',
        'L45|_xlfn.FUNCTION',
        'function(_C_("L45"))'),
    FormulaTest(
        '=FLOOR.MATH(L45)',
        'L45|FLOOR.MATH',
        'floor_math(_C_("L45"))'),
    FormulaTest(
        '=100%',
        '100|%',
        '100 / 100'),
    FormulaTest(
        '=100^100%',
        '100|100|%|^',
        '100 ** (100 / 100)'),
    FormulaTest(
        '=SUM(B5:B15,D5:D15)%',
        'B5:B15|D5:D15|SUM|%',
        'sum_(_R_("B5:B15"), _R_("D5:D15")) / 100'),
    FormulaTest(
        '=AND(G3, 1)',
        'G3|1|AND',
        'and_(_C_("G3"), 1)'),
    FormulaTest(
        '=OR(TRUE, TRUE(), FALSE, FALSE())',
        'TRUE|TRUE|FALSE|FALSE|OR',
        'or_(True, True, False, False)'),
    FormulaTest(
        '=--4',
        '4|-|-',
        '-(-4)'
    ),
    FormulaTest(
        '=-2^2',
        '2|-|2|^',
        '(-2) ** 2'
    ),
    FormulaTest(
        '=-A1^2',
        'A1|-|2|^',
        '(-_C_("A1")) ** 2'
    ),
]

whitespace_inputs = [
    FormulaTest(
        '=3 + 4 * 2 / ( 1 - 5 ) ^ 2 ^ 3',
        '3|4|2|*|1|5|-|2|^|3|^|/|+',
        '3 + ((4 * 2) / (((1 - 5) ** 2) ** 3))'),
    FormulaTest(
        '=1+3+5',
        '1|3|+|5|+',
        '(1 + 3) + 5'),
    FormulaTest(
        '=3 * 4 + 5',
        '3|4|*|5|+',
        '(3 * 4) + 5'),
    FormulaTest(
        '= (1,5 * (1 + B11 *B3 ^ B12) + 5) + 10 ',
        '1|5|,|1|B11|B3|B12|^|*|+|*|5|+|10|+',
        '(((1, 5) * (1 + (_C_("B11") * (_C_("B3") ** _C_("B12"))))) + 5) + 10',
    ),
    FormulaTest(
        '=f(,1)',
        '|1|f',
        'f(None, 1)',
    ),
    FormulaTest(
        '=f(1,,)',
        '1|||f',
        'f(1, None, None)',
    ),
]

if_inputs = [
    FormulaTest(
        '=IF("a"={"a","b";"c",#N/A;-1,TRUE}, "yes", "no") &'
        '   "  more ""test"" text"',
        '"a"|"a"|"b"|ARRAYROW|"c"|#N/A|ARRAYROW|1|-|TRUE|ARRAYROW|ARRAY|=|'
        '"yes"|"no"|IF|"  more ""test"" text"|&',
        'if_("a" == (("a", "b",), ("c", "#N/A",), (-1, True,),), "yes", "no")'
        ' & "  more \\"test\\" text"'),
    FormulaTest(
        '=IF(R13C3>DATE(2002,1,6),0,IF(ISERROR(R[41]C[2]),0,IF(R13C3>=R[41]C[2]'
        ',0, IF(AND(R[23]C[11]>=55,R[24]C[11]>=20),R53C3,0))))',
        'R13C3|2002|1|6|DATE|>|0|R[41]C[2]|ISERROR|0|R13C3|R[41]C[2]|>=|0|'
        'R[23]C[11]|55|>=|R[24]C[11]|20|>=|AND|R53C3|0|IF|IF|IF|IF',
        'if_(_C_("C13") > date(2002, 1, 6), 0, if_(iserror(_C_("C42")), 0, '
        'if_(_C_("C13") >= _C_("C42"), 0, if_(and_('
        '_C_("L24") >= 55, _C_("L25") >= 20), _C_("C53"), 0))))'),
    FormulaTest(
        '=IF(R[39]C[11]>65,R[25]C[42],ROUND((R[11]C[11]*IF(OR(AND('
        'R[39]C[11]>=55, R[40]C[11]>=20),AND(R[40]C[11]>=20,R11C3="YES")),'
        'R[44]C[11],R[43]C[11]))+(R[14]C[11] *IF(OR(AND(R[39]C[11]>=55,'
        'R[40]C[11]>=20),AND(R[40]C[11]>=20,R11C3="YES")), R[45]C[11],'
        'R[43]C[11])),0))',
        'R[39]C[11]|65|>|R[25]C[42]|R[11]C[11]|R[39]C[11]|55|>=|'
        'R[40]C[11]|20|>=|AND|R[40]C[11]|20|>=|R11C3|"YES"|=|AND|OR|'
        'R[44]C[11]|R[43]C[11]|IF|*|R[14]C[11]|R[39]C[11]|55|>=|'
        'R[40]C[11]|20|>=|AND|R[40]C[11]|20|>=|R11C3|"YES"|=|AND|OR|'
        'R[45]C[11]|R[43]C[11]|IF|*|+|0|ROUND|IF',
        'if_(_C_("L40") > 65, _C_("AQ26"), round_((_C_("L12") * if_(or_('
        'and_(_C_("L40") >= 55, _C_("L41") >= 20), and_(_C_("L41") >= 20, '
        '_C_("C11") == "YES")), _C_("L45"), _C_("L44"))) + (_C_("L15") * '
        'if_(or_(and_(_C_("L40") >= 55, _C_("L41") >= 20), and_(_C_("L41") '
        '>= 20, _C_("C11") == "YES")), _C_("L46"), _C_("L44"))), 0))'),
    FormulaTest(
        '=IF(AI119="","",E119)',
        'AI119|""|=|""|E119|IF',
        'if_(_C_("AI119") == "", "", _C_("E119"))'),
    FormulaTest(
        '=IF(P5=1.0,"NA",IF(P5=2.0,"A",IF(P5=3.0,"B",IF(P5=4.0,"C",'
        'IF(P5=5.0,"D",IF(P5=6.0,"E",IF(P5=7.0,"F",IF(P5=8.0,"G"))))))))',
        'P5|1.0|=|"NA"|P5|2.0|=|"A"|P5|3.0|=|"B"|P5|4.0|=|"C"|P5|5.0|=|'
        '"D"|P5|6.0|=|"E"|P5|7.0|=|"F"|P5|8.0|=|"G"|IF|IF|IF|IF|IF|IF|IF|IF',
        'if_(_C_("P5") == 1.0, "NA", if_(_C_("P5") == 2.0, "A", '
        'if_(_C_("P5") == 3.0, "B", if_(_C_("P5") == 4.0, "C", '
        'if_(_C_("P5") == 5.0, "D", if_(_C_("P5") == 6.0, "E", '
        'if_(_C_("P5") == 7.0, "F", if_(_C_("P5") == 8.0, "G"))))))))'),
]

fancy_reference_inputs = [
    FormulaTest(
        '=A8:index(B2,1)',
        'A8|B2|1|index|:',
        '_R_(str(_REF_("A8") ** index(_REF_("B2"), 1)))'),
    FormulaTest(
        '=A8:B8:index(B2,1)',
        'A8:B8|B2|1|index|:',
        '_R_(str(_REF_("A8:B8") ** index(_REF_("B2"), 1)))'),
    FormulaTest(
        '=index(B2,1):A8',
        'B2|1|index|A8|:',
        '_R_(str(index(_REF_("B2"), 1) ** _REF_("A8")))'),
    FormulaTest(
        '=index(B2,1):A8:B8',
        'B2|1|index|A8:B8|:',
        '_R_(str(index(_REF_("B2"), 1) ** _REF_("A8:B8")))'),
    FormulaTest(
        '=A8:index(B2,1):B2',
        'A8|B2|1|index|:|B2|:',
        '_R_(str((_REF_(str(_REF_("A8") ** index(_REF_("B2"), 1)))) ** '
        '_REF_("B2")))'),
    FormulaTest(
        '=INDIRECT("sheet1!$A$1:$B$2")',
        '"sheet1!$A$1:$B$2"|INDIRECT',
        'indirect("sheet1!$A$1:$B$2", True, "")'),
    FormulaTest(
        '=INDIRECT("sheet1!$A$1:$B$2", FALSE)',
        '"sheet1!$A$1:$B$2"|FALSE|INDIRECT',
        'indirect("sheet1!$A$1:$B$2", False, "")'),
    FormulaTest(
        '=SUM(sheet1!$A$1:$B$2)',
        'sheet1!$A$1:$B$2|SUM',
        'sum_(_R_("sheet1!A1:B2"))'),
    FormulaTest(
        '=[data.xls]sheet1!$A$1',
        '[data.xls]sheet1!$A$1',
        '_C_("[data.xls]sheet1!A1")'),
    FormulaTest(
        '=(propellor_charts!B22*(propellor_charts!E21+propellor_charts!D21*'
        '(engine_data!O16*D70+engine_data!P16)+propellor_charts!C21*'
        '(engine_data!O16*D70+engine_data!P16)^2+propellor_charts!B21*'
        '(engine_data!O16*D70+engine_data!P16)^3)^2)^(1/3)*'
        '(1*D70/5.33E-18)^(2/3)*0.0000000001*28.3495231*9.81/1000',
        'propellor_charts!B22|propellor_charts!E21|propellor_charts!D21|'
        'engine_data!O16|D70|*|engine_data!P16|+|*|+|propellor_charts!C21|'
        'engine_data!O16|D70|*|engine_data!P16|+|2|^|*|+|propellor_charts!B21|'
        'engine_data!O16|D70|*|engine_data!P16|+|3|^|*|+|2|^|*|1|3|/|^|1|D70|*|'
        '5.33E-18|/|2|3|/|^|*|0.0000000001|*|28.3495231|*|9.81|*|1000|/',
        '((((((_C_("propellor_charts!B22") * ((((_C_("propellor_charts!E21")'
        ' + (_C_("propellor_charts!D21") * ((_C_("engine_data!O16") '
        '* _C_("D70")) + _C_("engine_data!P16")))) + ('
        '_C_("propellor_charts!C21") * (((_C_("engine_data!O16") * _C_("D70"))'
        ' + _C_("engine_data!P16")) ** 2))) + (_C_("propellor_charts!B21") '
        '* (((_C_("engine_data!O16") * _C_("D70")) + _C_("engine_data!P16")'
        ') ** 3))) ** 2)) ** (1 / 3)) * (((1 * _C_("D70")) / 5.33E-18) ** '
        '(2 / 3))) * 0.0000000001) * 28.3495231) * 9.81) / 1000'),
    FormulaTest(
        '=IF(configurations!$G$22=3,sizing!$C$303,M14)',
        'configurations!$G$22|3|=|sizing!$C$303|M14|IF',
        'if_(_C_("configurations!G22") == 3, _C_("sizing!C303"), _C_("M14"))'),
    FormulaTest(
        '=TableX[[#This Row],[COL1]]&"-"&TableX[[#This Row],[COL2]]',
        'TableX[[#This Row],[COL1]]|"-"|&|TableX[[#This Row],[COL2]]|&',
        ''),
]

math_inputs = [
    FormulaTest(
        '=(3600/1000)*E40*(E8/E39)*(E15/E19)*LN(E54/(E54-E48))',
        '3600|1000|/|E40|*|E8|E39|/|*|E15|E19|/|*|E54|E54|E48|-|/|LN|*',
        '((((3600 / 1000) * _C_("E40")) * (_C_("E8") / _C_("E39"))) '
        '* (_C_("E15") / _C_("E19"))) * ln(_C_("E54") / (_C_("E54") '
        '- _C_("E48")))'),
    FormulaTest(
        '=0.000001042*E226^3-0.00004777*E226^2+0.0007646*E226-0.00075',
        '0.000001042|E226|3|^|*|0.00004777|E226|2|^|*|-|0.0007646|E226|*|'
        '+|0.00075|-',
        '(((0.000001042 * (_C_("E226") ** 3)) - (0.00004777 * '
        '(_C_("E226") ** 2))) + (0.0007646 * _C_("E226"))) - 0.00075'),
]

linest_inputs = [
    FormulaTest(
        '=LINEST(X5:X32,W5:W32^{1,2,3})',
        'X5:X32|W5:W32|1|2|3|ARRAYROW|ARRAY|^|LINEST',
        'linest(_R_("X5:X32"), _R_("W5:W32") ** ((1, 2, 3,),))'),
    FormulaTest(
        '=LINEST(G2:G17,E2:E17,FALSE)',
        'G2:G17|E2:E17|FALSE|LINEST',
        'linest(_R_("G2:G17"), _R_("E2:E17"), False)'),
    FormulaTest(
        '=LINEST(B32:(INDEX(B32:B119,MATCH(0,B32:B119,-1),1)),(F32:(INDEX('
        'B32:F119,MATCH(0,B32:B119,-1),5)))^{1,2,3,4})',
        'B32|B32:B119|0|B32:B119|1|-|MATCH|1|INDEX||:|F32|B32:F119|0|'
        'B32:B119|1|-|MATCH|5|INDEX||:|1|2|3|4|ARRAYROW|ARRAY|^|LINEST',
        'linest(_R_(str(_REF_("B32") ** (index(_REF_("B32:B119"),'
        ' match(0, _REF_("B32:B119"), -1), 1)))), (_R_(str(_REF_("F32") ** '
        '(index(_REF_("B32:F119"), match(0, _REF_("B32:B119"), -1), 5))))) ** '
        '((1, 2, 3, 4,),))'),
]

reference_inputs = [
    FormulaTest(
        '=ROW(4:7)',
        '4:7|ROW',
        'row(_REF_("4:7"))'),
    FormulaTest(
        '=ROW(D1:E1)',
        'D1:E1|ROW',
        'row(_REF_("D1:E1"))'),
    FormulaTest(
        '=COLUMN(D1:D2)',
        'D1:D2|COLUMN',
        'column(_REF_("D1:D2"))'),
    FormulaTest(
        '=ROW(D1:E2)',
        'D1:E2|ROW',
        'row(_REF_("D1:E2"))'),
    FormulaTest(
        '=ROW(B53:D54 C54:E54)',
        'B53:D54|C54:E54| |ROW',
        'row(_REF_("B53:D54") & _REF_("C54:E54"))'),
    FormulaTest(
        '=COLUMN(L45)',
        'L45|COLUMN',
        'column(_REF_("L45"))'),
    FormulaTest(
        '=OFFSET(L45,1,2,3,4)',
        'L45|1|2|3|4|OFFSET',
        'offset(_REF_("L45"), 1, 2, 3, 4)'),
    FormulaTest(
        '=OFFSET(L45:O50,1,2,,4)',
        'L45:O50|1|2||4|OFFSET',
        'offset(_REF_("L45:O50"), 1, 2, None, 4)'),
]


def dump_test_case(formula, python_code, rpn):
    escaped_python_code = python_code.replace('\\', r'\\')

    print('    FormulaTest(')
    print(f"        '{formula}',")
    print(f"        '{rpn}',")
    print(f"        '{escaped_python_code}'),")


def dump_parse(to_dump, ATestCell):
    cell = ATestCell('A', 1)

    print('[')
    for formula in to_dump:
        excel_formula = ExcelFormula(formula, cell=cell)
        parsed = excel_formula.rpn
        ast_root = excel_formula.ast
        result_rpn = "|".join(str(x) for x in parsed)
        try:
            result_python_code = ast_root.emit
        except:  # noqa: E722
            result_python_code = ''
        dump_test_case(formula, result_python_code, result_rpn)
    print(']')


test_names = (
    'range_inputs', 'basic_inputs', 'whitespace_inputs', 'if_inputs',
    'fancy_reference_inputs', 'math_inputs', 'linest_inputs',
    'reference_inputs',
)

test_data = []
for test_name in test_names:
    for i, test in enumerate(globals()[test_name]):
        test_data.append((f'{test_name}_{i + 1}', test[0], test[1], test[2]))


def dump_all_test_cases():
    for name in test_names:
        print(f'{name} = ', end='')
        dump_parse(t.formula for t in globals()[name])
        print()


@pytest.mark.parametrize('test_number, formula, rpn, python_code', test_data)
def test_tokenizer(test_number, formula, rpn, python_code):
    assert rpn == stringify_rpn(ExcelFormula(formula).rpn)


@pytest.mark.parametrize('test_number, formula, rpn, python_code', test_data)
def test_parse(test_number, formula, rpn, python_code, ATestCell):
    cell = ATestCell('A', 1)

    excel_formula = ExcelFormula(formula, cell=cell)
    parsed = excel_formula.rpn
    result_rpn = "|".join(str(x) for x in parsed)
    try:
        result_python_code = excel_formula.python_code
    except AttributeError as exc:
        # we have not mocked the excel table, so this test doesn't work
        if "no attribute 'table'" in str(exc):
            return
        raise

    assert result_python_code == excel_formula.ast.emit

    if (rpn, python_code) != (result_rpn, result_python_code):
        print("***Expected: ")
        dump_test_case(formula, python_code, rpn)

        print("***Result: ")
        dump_test_case(formula, result_python_code, result_rpn)

        print('--------------')

    assert result_python_code == python_code


def test_table_relative_address(ATestCell):
    cell = ATestCell('A', 1, sheet='s')

    excel_formula = ExcelFormula('=junk')
    assert '"#NAME?"' == excel_formula.ast.emit

    excel_formula = ExcelFormula('=junk', cell=cell)
    assert '"#NAME?"' == excel_formula.ast.emit

    excel_formula = ExcelFormula('=[col1]', cell=cell)
    assert '"#NAME?"' == excel_formula.ast.emit

    with mock.patch.object(cell, 'excel') as excel, \
            mock.patch.object(excel, 'table') as get_table, \
            mock.patch.object(excel, 'table_name_containing') as etnc:
        excel.defined_names = {}
        table = mock.Mock()
        table.ref = 'A1:B2'
        table.headerRowCount = 0
        table.totalsRowCount = 0
        table.tableColumns = [mock.Mock()]
        table.tableColumns[0].name = 'col1'

        get_table.return_value = table, 's'
        etnc.return_value = 'Table'

        excel_formula = ExcelFormula('=[col1]', cell=cell)
        assert '_R_("s!A1:A2")' == excel_formula.ast.emit


def test_multi_area_ranges(excel, ATestCell):
    cell = ATestCell('A', 1, excel=excel)

    with mock.patch.object(excel, '_defined_names', {
            'dname': (('$A$1', 's1'), ('$A$3:$A$4', 's2'))}):
        excel_formula = ExcelFormula('=sum(dname)', cell=cell)
        assert excel_formula.ast.emit == 'sum_(_C_("s1!A1"), _R_("s2!A3:A4"))'


@pytest.mark.parametrize(
    'spaced, formula', (
        ('=A1 : B2', '=A1:B2'),
        ('=A1  :  B2', '=A1:B2'),
        ('=A1 :\nB2', '=A1:B2'),
        ('=1 : 2', '=1:2'),
        ('=SUM(A : B)', '=SUM(A:B)'),
        ("='a sheet' ! A1 : B2", "='a sheet'!A1:B2"),
        ('=s!A1 : s!B2', '=s!A1:s!B2'),
        ('=SUM(OFFSET(A1,1,0) : B2)', '=SUM(OFFSET(A1,1,0):B2)'),
        ('=SUM(A1 : OFFSET(A1,1,0))', '=SUM(A1:OFFSET(A1,1,0))'),
        ('=SUM(A1 : B2 C1 : D2)', '=SUM(A1:B2 C1:D2)'),
    )
)
def test_whitespace_in_references(spaced, formula):
    def tokens(a_formula):
        return [(t.value, t.type, t.subtype) for t in Tokenizer(a_formula).items]

    assert tokens(spaced) == tokens(formula)


@pytest.mark.parametrize(
    'formula', (
        '=#REF! A1:B2',
        '=A1:B2 #REF!',
        '=(A1:B2) A1:B2',
        '="a :" & " !b"',
    )
)
def test_whitespace_not_in_references(formula):
    values = [t.value for t in Tokenizer(formula).items]
    assert any(' ' in value for value in values)


def test_str():
    excel_formula = ExcelFormula('=E54-E48')
    assert '=E54-E48' == str(excel_formula)

    assert '_C_("E54") - _C_("E48")' == excel_formula.python_code
    excel_formula.base_formula = None
    assert '_C_("E54") - _C_("E48")' == str(excel_formula)

    excel_formula._ast = None
    excel_formula._rpn = None
    excel_formula._python_code = None
    assert '' == str(excel_formula)


def test_descendants():

    excel_formula = ExcelFormula('=E54-E48')
    descendants = excel_formula.ast.descendants
    assert descendants == excel_formula.ast.descendants

    assert 2 == len(descendants)
    assert 'OPERAND' == descendants[0][0].type
    assert 'OPERAND' == descendants[1][0].type
    assert {'E48', 'E54'} == {
        descendants[0][0].value, descendants[1][0].value
    }


def test_ast_node():
    with pytest.raises(FormulaParserError):
        ASTNode.create(Token('a_value', None, None))

    node = ASTNode(Token('a_value', None, None))
    assert 'ASTNode<a_value>' == repr(node)
    assert 'a_value' == str(node)
    assert 'a_value' == node.emit


def test_if_args_error():
    eval_context = ExcelFormula.build_eval_context(lambda x: 1, lambda x: 1)

    assert 0 == eval_context(ExcelFormula('=if(1,0)'))
    assert VALUE_ERROR == eval_context(ExcelFormula('=if(#VALUE!,1)'))
    assert VALUE_ERROR == eval_context(ExcelFormula('=if(#VALUE!,1,0)'))
    assert VALUE_ERROR == eval_context(ExcelFormula('=if(1,#VALUE!,0)'))
    assert VALUE_ERROR == eval_context(ExcelFormula('=if(0,1,#VALUE!)'))


@pytest.mark.parametrize(
    'formula', (
        '=if(1',
        '=G11;',
        '=G11,',
        '=(G11;',
        '=;',
        '=,',
        '=-',
    )
)
def test_parser_error(formula):
    with pytest.raises(FormulaParserError):
        ExcelFormula(formula).ast


def test_needed_addresses():

    formula = '=(3600/1000)*E40*(E8/E39)*(E15/E19)*LN(E54/(E54-E48))'
    needed = sorted(('E40', 'E8', 'E39', 'E15', 'E19', 'E54', 'E48'))

    excel_formula = ExcelFormula(formula)

    assert needed == sorted(x.address for x in excel_formula.needed_addresses)
    assert needed == sorted(x.address for x in excel_formula.needed_addresses)

    assert () == ExcelFormula('').needed_addresses

    excel_formula = ExcelFormula('_REF_(_R_("S!A1"))',
                                 formula_is_python_code=True)
    assert excel_formula.needed_addresses == (AddressCell('S!A1'), )


@pytest.mark.parametrize(
    'result, formula', (
        (42, '=2 * 21'),
        (44, '=2 * 21 + A1 + a1:a2'),
        (1, '=1 + sin(0)'),
        (4.1415926, '=1 + PI()'),
    )
)
def test_build_eval_context(result, formula):
    eval_context = ExcelFormula.build_eval_context(lambda x: 1, lambda x: 1)
    assert eval_context(ExcelFormula(formula)) == pytest.approx(result)


def test_math_wrap():
    eval_context = ExcelFormula.build_eval_context(
        lambda x: None, lambda x: DIV0)

    assert 1 == eval_context(ExcelFormula('=1 + sin(A1)'))
    assert DIV0 == eval_context(ExcelFormula('=1 + sin(A1:B1)'))

    assert 1 == eval_context(ExcelFormula('=1 + abs(A1)'))
    assert DIV0 == eval_context(ExcelFormula('=1 + abs(A1:B1)'))


def test_compiled_python_cache():
    formula = ExcelFormula('=1 + 2')
    # first call does the calc, the second uses cached
    compiled_python = formula.compiled_python
    assert compiled_python == formula.compiled_python

    # rebuild from marshalled
    formula._compiled_python = None
    assert compiled_python == formula.compiled_python

    # invalidate the marshalled code, rebuild from source
    formula._compiled_python = None
    formula._marshalled_python = 'junk'
    assert compiled_python == formula.compiled_python


def test_compiled_python_error():
    formula = ExcelFormula('=1 + 2')
    formula._python_code = 'this will be a syntax error'
    with pytest.raises(FormulaParserError,
                       match='Failed to compile expression'):
        formula.compiled_python


def test_save_to_file(fixture_dir):
    formula = ExcelFormula('=1+2')
    filename = os.path.join(fixture_dir, 'formula_save_test.pickle')
    with open(filename, 'wb') as f:
        pickle.dump(formula, f)

    with open(filename, 'rb') as f:
        loaded_formula = pickle.load(f)

    os.unlink(filename)

    assert formula.python_code == loaded_formula.python_code


def test_init_from_python_code():
    excel_formula1 = ExcelFormula('=B32:B119 + P5')
    assert '_R_("B32:B119") + _C_("P5")' == \
        excel_formula1.python_code

    python_code = '=_R_("B32:B119") + _C_("P5")'
    excel_formula2 = ExcelFormula(python_code, formula_is_python_code=True)
    assert excel_formula1.needed_addresses == excel_formula2.needed_addresses


@pytest.mark.parametrize(
    'formula, result', (
        ('=(1=1.0)+("1"=1)+(1="1")', 1),
        ('=("1"="1") + ("x"=1)', 1),
        ('=if("x"<>"x", "a", "b")', 'b'),
    )
)
def test_string_number_compare(formula, result, empty_eval_context):
    assert empty_eval_context(ExcelFormula(formula)) == result


@pytest.mark.parametrize(
    'formula, result', (
        ('=TRUE%', 0.01),
        ('=FALSE%', 0),

        ('=TRUE+5', 6),
        ('=FALSE+5', 5),
        ('=TRUE*5', 5),
        ('=FALSE*5', 0),

        ('=TRUE&"xyzzy"', 'TRUExyzzy'),
        ('=FALSE&"xyzzy"', 'FALSExyzzy'),
    )
)
def test_bool_ops(formula, result):
    eval_ctx = ExcelFormula.build_eval_context(lambda x: None, None)
    assert eval_ctx(ExcelFormula(formula)) == result


@pytest.mark.parametrize(
    'formula, result', (
        ('=NOT(FALSE)', True),
        ('=NOT(TRUE)', False),
        ('=OR(FALSE, FALSE)', False),
        ('=OR(TRUE, FALSE)', True),
        ('=AND(TRUE, FALSE)', False),
        ('=AND(TRUE, TRUE)', True),
        ('=XOR(FALSE, FALSE)', False),
        ('=XOR(TRUE, FALSE)', True),
        ('=XOR(FALSE, TRUE)', True),
        ('=XOR(TRUE, TRUE)', False),
        ('=FALSE()', False),
        ('=TRUE()', True),
    )
)
def test_bool_funcs(formula, result):
    eval_ctx = ExcelFormula.build_eval_context(lambda x: None, None)
    assert eval_ctx(ExcelFormula(formula)) == result


@pytest.mark.parametrize(
    'formula, result', (
        ('=IF(FALSE, 0, 1)', 1),
        ('=IF(TRUE, 0, 1)', 0),
        ('=IF(0>1, 0, 1)', 1),
        ('=IF(1>0, 0, 1)', 0),
        ('=IF(A1<0, 0, 1)', 1),
        ('=IF(A1>0, 0, 1)', 0),
    )
)
def test_if_with_numpy(formula, result):
    eval_ctx = ExcelFormula.build_eval_context(lambda x: np.int_(3.0), None)
    assert eval_ctx(ExcelFormula(formula)) == result


@pytest.mark.parametrize(
    'formula, result', (
        ('=BITAND(1,2)', 0),
        ('=BITOR(1,2)', 3),
        ('=BITXOR(9, 5)', 12),
        ('=BITLSHIFT(6, 1)', 12),
        ('=BITRSHIFT(6, 1)', 3),
    )
)
def test_bit_funcs(formula, result):
    eval_ctx = ExcelFormula.build_eval_context(lambda x: None, None)
    assert eval_ctx(ExcelFormula(formula)) == result


@pytest.mark.parametrize(
    'formula, result', (
        ('=(A1=0) + (A1=1)', 1),
        ('=(A1<0)+(A1<=0)+(A1=0)+(A1>=0)+(A1>0)', 3),
    )
)
def test_empty_cell_logic_op(formula, result):
    eval_ctx = ExcelFormula.build_eval_context(lambda x: None, None)
    assert eval_ctx(ExcelFormula(formula)) == result


@pytest.mark.parametrize(
    'expected, formula', (
        (-1, '=-1'),
        (1, '=+1'),
        (1, '=-1+2'),
        (3, '=+1+2'),
        (-3, '=-1-2'),
        (-1, '=+1-2'),
        (-3, '=-(1+2)'),
        (3, '=+(1+2)'),
        (1, '=-(1-2)'),
        (-1, '=+(1-2)'),

        (3, '=+sum(+1, 2)'),
        (-3, '=-sum(1, +2)'),
        (1, '=+sum(-1, 2)'),
        (1, '=-sum(1, -2)'),
        (1, '=+sum(+1, "-2")'),
        (-1, '=-sum(1, "+2")'),
    )
)
def test_unary_ops(expected, formula, empty_eval_context):
    assert expected == empty_eval_context(ExcelFormula(formula))


@pytest.mark.parametrize(
    'formula, result', (
        ('=1+2+"4"', 7),
        ('=sum(1, 2, "4")', 3),
        ('=3&"A"', '3A'),
        ('=3.0&"A"', '3A'),
        ('=A1&"A"', '3A'),
        ('="0x"&"3e8000"', '0x3e8000'),
    )
)
def test_numerics_type_coercion(formula, result):
    eval_ctx = ExcelFormula.build_eval_context(lambda x: 3.0, None)
    assert eval_ctx(ExcelFormula(formula)) == result


@pytest.mark.parametrize(
    'formula, result', (
        ('=1="a"', False),
        ('=1=2', False),
        ('="a"="b"', False),
        ('=1=1', True),
        ('="A"="a"', True),
        ('="a"="A"', True),
    )
)
def test_string_compare(formula, result, empty_eval_context):
    assert empty_eval_context(ExcelFormula(formula)) == result


@pytest.mark.parametrize(
    'formula, result', (
        ('=2*3&"A"', '6A'),
        ('=1&"a"', '1a'),
        ('="1"&2', '12'),
        ('="a"&"b"', 'ab'),
        ('=1&1', '11'),
        ('="A"&"a"', 'Aa'),
        ('="a"&"A"', 'aA'),
    )
)
def test_string_concat(formula, result, empty_eval_context):
    assert empty_eval_context(ExcelFormula(formula)) == result


@pytest.mark.parametrize(
    'formula, result, cell', (
        ('=COLUMN(L45)', 12, None),
        ('=COLUMN(B:E)', ((2, 3, 4, 5),), None),
        ('=COLUMN(4:7)', range(1, 16385), None),
        ('=COLUMN(D1:E1)', ((4, 5),), None),
        ('=COLUMN(D1:D2)', ((4,),), None),
        ('=COLUMN(D1:E2)', ((4, 5),), None),
        ('=COLUMN()', 2, "ATestCell('B', 3)"),
        ('=COLUMN(B6:D9 C7:E8)', ((3, 4), ), None),
        ('=COLUMN(B6:D9 E7:F8)', NULL_ERROR, None),
    )
)
def test_column(formula, result, cell, empty_eval_context, ATestCell):
    if cell is not None:
        cell = eval(cell)
    assert empty_eval_context(ExcelFormula(formula, cell=cell)) == result


@pytest.mark.parametrize(
    'formula, result, cell', (
        ('=ROW(L45)', 45, None),
        ('=ROW(B:E)', range(1, 1048577), None),
        ('=ROW(4:7)', ((4,), (5,), (6,), (7,)), None),
        ('=ROW(D1:E1)', ((1,), ), None),
        ('=ROW(D1:D2)', ((1,), (2,)), None),
        ('=ROW(D1:E2)', ((1,), (2,)), None),
        ('=ROW()', 3, "ATestCell('B', 3)"),
        ('=ROW(B6:D9 C7:E8)', ((7,), (8,)), None),
        ('=ROW(B6:D9 E7:F8)', NULL_ERROR, None),
    )
)
def test_row(formula, result, cell, empty_eval_context, ATestCell):
    if cell is not None:
        cell = eval(cell)
    assert empty_eval_context(ExcelFormula(formula, cell=cell)) == result


@pytest.mark.parametrize(
    'formula, result', (
        ('=subtotal(01,A1:B3)', 'average(_SUBTOTAL_(_REF_("A1:B3")))'),
        ('=subtotal(02,A1:B3)', 'count(_SUBTOTAL_(_REF_("A1:B3")))'),
        ('=subtotal(03,A1:B3)', 'counta(_SUBTOTAL_(_REF_("A1:B3")))'),
        ('=subtotal(04,A1:B3)', 'max_(_SUBTOTAL_(_REF_("A1:B3")))'),
        ('=subtotal(05,A1:B3)', 'min_(_SUBTOTAL_(_REF_("A1:B3")))'),
        ('=subtotal(06,A1:B3)', 'product(_SUBTOTAL_(_REF_("A1:B3")))'),
        ('=subtotal(07,A1:B3)', 'stdev(_SUBTOTAL_(_REF_("A1:B3")))'),
        ('=subtotal(08,A1:B3)', 'stdevp(_SUBTOTAL_(_REF_("A1:B3")))'),
        ('=subtotal(09,A1:B3)', 'sum_(_SUBTOTAL_(_REF_("A1:B3")))'),
        ('=subtotal(10,A1:B3)', 'var(_SUBTOTAL_(_REF_("A1:B3")))'),
        ('=subtotal(11,A1:B3)', 'varp(_SUBTOTAL_(_REF_("A1:B3")))'),
        ('=subtotal(09,A1:B3,C1)', 'sum_(_SUBTOTAL_(_REF_("A1:B3"), _REF_("C1")))'),
        ('=subtotal(09,A1:B3 B2:C4)',
         'sum_(_SUBTOTAL_(_REF_("A1:B3") & _REF_("B2:C4")))'),
        ('=subtotal(09,A1+B1)',
         'sum_(_SUBTOTAL_(_C_("A1") + _C_("B1")))'),
        ('=subtotal(09,-A1)',
         'sum_(_SUBTOTAL_(-_C_("A1")))'),
        ('=subtotal(09,A1*2)',
         'sum_(_SUBTOTAL_(_C_("A1") * 2))'),
        ('=subtotal(09,A1&B1)',
         'sum_(_SUBTOTAL_(_C_("A1") & _C_("B1")))'),
        ('=subtotal(09,(A1:B2,C1:D2))',
         'sum_(_SUBTOTAL_((_REF_("A1:B2"), _REF_("C1:D2"))))'),
        ('=subtotal(09,(A1:B2 B2:C3,D1))',
         'sum_(_SUBTOTAL_(((_REF_("A1:B2") & _REF_("B2:C3")), _REF_("D1"))))'),
        ('=subtotal(09,Q_R_1!B1:B6)',
         'sum_(_SUBTOTAL_(_REF_("Q_R_1!B1:B6")))'),
        ('=subtotal(09,A_C_B!B1)',
         'sum_(_SUBTOTAL_(_REF_("A_C_B!B1")))'),
    )
)
def test_subtotal(formula, result):
    assert ExcelFormula(formula).ast.emit == result
    assert ExcelFormula(formula.replace('tal(', 'tal(1')).ast.emit == result


@pytest.mark.parametrize(
    'formula', (
        '=subtotal(0)',
        '=subtotal(12)',
        '=subtotal(100)',
        '=subtotal(112)',
    )
)
def test_subtotal_errors(formula):
    with pytest.raises(ValueError):
        ExcelFormula(formula).ast.emit


def test_plugins():
    with mock.patch('pycel.excelformula.ExcelFormula.default_modules', ()):
        eval_ctx = ExcelFormula.build_eval_context(None, None)
        with pytest.raises(UnknownFunction):
            eval_ctx(ExcelFormula('=sum({1,2,3})'))

    with mock.patch('pycel.excelformula.ExcelFormula.default_modules', ()):
        eval_ctx = ExcelFormula.build_eval_context(
            None, None, plugins=('pycel.excellib', ))
        assert eval_ctx(ExcelFormula('=sum({1,2,3})')) == 6

    with mock.patch('pycel.excelformula.ExcelFormula.default_modules', ()):
        eval_ctx = ExcelFormula.build_eval_context(
            None, None, plugins='pycel.excellib')
        assert eval_ctx(ExcelFormula('=sum({1,2,3})')) == 6

    with mock.patch('pycel.excelformula.ExcelFormula.default_modules',
                    ('pycel.excellib', )):
        eval_ctx = ExcelFormula.build_eval_context(None, None)
        assert eval_ctx(ExcelFormula('=sum({1,2,3})')) == 6


def test_unknown_name(empty_eval_context):
    assert NAME_ERROR == empty_eval_context(ExcelFormula('=CE'))


@pytest.mark.parametrize(
    'formula', (
        '=sum(A1)',
        '=sum(A1:B2)',
        '=a1=1',
        '=a1+"l"',
        '=1 - (1 / 0)',
    )
)
def test_div_zero(formula):
    eval_ctx = ExcelFormula.build_eval_context(
        lambda x: DIV0, lambda x: [[1, 1], [1, DIV0]],
        logging.getLogger('pycel_x'))
    assert eval_ctx(ExcelFormula(formula)) == DIV0


def test_error_logging(caplog):
    eval_ctx = ExcelFormula.build_eval_context(
        lambda x: DIV0, lambda x: [[1, 1], [1, DIV0]],
        logging.getLogger('pycel_x'))

    caplog.set_level(logging.INFO)
    assert 3 == eval_ctx(ExcelFormula('=iferror(1/0,3)'))
    assert 1 == len(caplog.records)
    assert "INFO" == caplog.records[0].levelname
    assert "1 Div 0" in caplog.records[0].message

    assert DIV0 == eval_ctx(ExcelFormula('=1/0'))
    assert 2 == len(caplog.records)
    assert "WARNING" == caplog.records[1].levelname

    message = """result = PYTHON_AST_OPERATORS[op](left_op, right_op)
ZeroDivisionError: division by zero
Eval: 1 / 0
Values: 1 Div 0"""
    assert message in caplog.records[1].message


@pytest.mark.parametrize(
    'formula, result', (
        ('=sum(A1)', VALUE_ERROR),
        ('=sum(A1:B2)', VALUE_ERROR),
        ('=a1=1', VALUE_ERROR),
        ('=a1+"l"', VALUE_ERROR),
        ('=iferror(1+"A",3)', 3),
        ('=iferror(1+"A",)', 0),
        ('=1+"A"', VALUE_ERROR),
    )
)
def test_value_error(formula, result):
    eval_ctx = ExcelFormula.build_eval_context(
        lambda x: VALUE_ERROR, lambda x: [[1, 1], [1, VALUE_ERROR]],
        logging.getLogger('pycel_x'))

    assert eval_ctx(ExcelFormula(formula)) == result


def test_eval_exception():
    eval_ctx = ExcelFormula.build_eval_context(
        lambda x: 1 + 'a', lambda x: [[1, 1], [1, DIV0]],
        logging.getLogger('pycel'))

    with pytest.raises(FormulaEvalError):
        eval_ctx(ExcelFormula('=a1'))


def test_lineno_on_error_reporting(empty_eval_context):
    excel_formula = ExcelFormula('')
    excel_formula._python_code = 'X'
    excel_formula.lineno = 6
    excel_formula.filename = 'a_file'

    msg = 'File "a_file", line 6,'
    with pytest.raises(UnknownFunction, match=msg):
        empty_eval_context(excel_formula)

    excel_formula._python_code = '(x)'
    excel_formula._compiled_python = None
    excel_formula._marshalled_python = None
    excel_formula.compiled_lambda = None
    excel_formula.lineno = 60

    with pytest.raises(UnknownFunction, match='File "a_file", line 60,'):
        empty_eval_context(excel_formula)


@pytest.mark.parametrize(
    'msg, formula', (
        ("Function XYZZY is not implemented. "
         "XYZZY is not a known Excel function", '=xyzzy()'),
        ("Function PLUGH is not implemented. "
         "PLUGH is not a known Excel function\n"
         "Function XYZZY is not implemented. "
         "XYZZY is not a known Excel function", '=xyzzy() + plugh()'),
        ('Function ARABIC is not implemented. '
         'ARABIC is in the "Math and trigonometry" group, '
         'and was introduced in Excel 2013',
         '=ARABIC()'),
    )
)
def test_unknown_function(msg, formula, empty_eval_context):
    compiled = ExcelFormula(formula)

    with pytest.raises(UnknownFunction, match=msg):
        empty_eval_context(compiled)

    # second time is needed to test cached msg
    with pytest.raises(UnknownFunction, match=msg):
        empty_eval_context(compiled)


def test_text_operand_backslash_is_literal(empty_eval_context):
    # issue #201: an Excel string has no escape sequences, so a trailing
    # backslash must not escape the emitted Python literal
    excel_formula = ExcelFormula(r'=CONCAT("\","x")')

    assert 'concat("\\\\", "x")' == excel_formula.python_code
    assert '\\x' == empty_eval_context(excel_formula)


@pytest.mark.parametrize('line_break', ('\n', '\r', '\r\n'))
def test_text_operand_with_line_break(empty_eval_context, line_break):
    # Alt+Enter puts a line break inside a string in Excel
    excel_formula = ExcelFormula(f'="a{line_break}b"&"c"')

    assert f'a{line_break}bc' == empty_eval_context(excel_formula)


def test_trailing_backslash_cannot_inject_code(empty_eval_context):
    # issue #201 PoC shape: everything after the trailing backslash
    # must stay inside the emitted string literal
    gadget = ('(b:={c.__name__:c for c in ().__class__.__base__'
              '.__subclasses__()})')
    excel_formula = ExcelFormula('=CONCAT("\\",",' + gadget + '))#")')

    tree = ast.parse(f"lambda: {excel_formula.python_code}")
    assert not [n for n in ast.walk(tree) if isinstance(n, ast.Attribute)]
    # the gadget is returned as literal text, not executed
    assert ('\\,(b:={c.__name__:c for c in ().__class__.__base__'
            '.__subclasses__()})))#' == empty_eval_context(excel_formula))


def test_dunder_attribute_access_rejected():
    # restricted builtins are hardening, not a boundary (issue #201):
    # the object-graph walk is refused at compile time
    with pytest.raises(FormulaParserError):
        ExcelFormula('x.__class__',
                     formula_is_python_code=True).compiled_python


if __name__ == '__main__':
    dump_parse()
