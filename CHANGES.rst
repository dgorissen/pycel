Changelog
#########

All notable changes to this project will be documented in this file.

The format is based on `Keep a Changelog <https://keepachangelog.com>`_,
and this project adheres to `Semantic Versioning <https://semver.org/spec/v2.0.0.html>`_.

.. keepachangelog headings

    [unreleased]
    ============
    Added
    -----
    Changed
    -------
    Deprecated
    ----------
    Removed
    -------
    Fixed
    -----
    Security
    --------


[unreleased]
============

Added
-----

* Added COUNTA(), COUNTBLANK(), PRODUCT() and SUMSQ().  SUBTOTAL() needs COUNTA() for the
  function numbers 3 and 103 and PRODUCT() for 6 and 106
* Added MEDIAN(), STDEV(), STDEV.S(), STDEV.P(), STDEVP(), VAR(), VAR.S(), VAR.P() and
  VARP() functions
* Added PMT(), IPMT(), PPMT(), FV(), NPER(), RATE() and IRR()
* Added SWITCH() function
* Added defined names as addresses for ExcelCompiler.evaluate() and
  ExcelCompiler.set_value() (#153)
* Added RANK(), RANK.EQ(), RANK.AVG(), PERCENTILE(), PERCENTILE.INC(), PERCENTILE.EXC(),
  QUARTILE(), QUARTILE.INC(), QUARTILE.EXC(), MODE() and MODE.SNGL()
* Added ERF() with the optional upper_limit argument
* Added PROPER(), REPT(), TEXTJOIN() and CLEAN()
* Added RAND() and RANDBETWEEN() (thanks @jiboncom).  As with TODAY() and NOW(), a
  value is kept until the cell is reset or ExcelCompiler.recalculate() is called

Changed
-------

* Allow continued calculations after UnknownFunction exception (thanks @igheorghita)
* Require networkx 3.4 or later, and remove the upper limit of networkx<2.7

Removed
-------

* Drop support for Python 3.6 to 3.10.  Python 3.11 or later is now required

Fixed
-----

* Fixed ``~`` before a wildcard, such as "a~*c", in COUNTIF(), MATCH(), VLOOKUP() and
  the other criteria and lookup functions, which looked for the ``~`` as well
* Fixed wildcards not matching text with a line break, and a criteria with a line
  break raising AttributeError
* Fixed a quoted string that spells an error code being treated as that error, also for
  a text cell or a saved text result (=ISERROR("#N/A") is FALSE) (#198, thanks @hunkyukang)
* Fixed LARGE() and SMALL() to ignore a cell with a number stored as text
* Fixed TEXT() returning #VALUE! for a format with a currency or locale tag, such as
  "[$€-407]#,##0" or "[$-409]d-mmm-yy"
* Fixed TEXT() to carry a fraction of a second that rounds up to 1 into the seconds,
  up to the date (59.96 seconds as "mm:ss.0" is "01:00.0", not "00:59.10")
* Fixed SUMIF(), SUMIFS(), AVERAGEIF(), AVERAGEIFS(), MAXIFS() and MINIFS() to ignore
  the logical values in the cells they sum, average or compare
* Fixed SLOPE(), INTERCEPT() and FORECAST() to ignore a pair in which a cell is empty,
  text or a logical value, instead of returning #VALUE!
* Fixed formulas with a line break inside a string failing to compile
* Fixed MATCH() with a match_type greater than 0 other than 1, such as 2 or 0.5,
  to search as match_type 1, as Excel does, instead of as match_type -1
* Fixed spaces next to the ':' or '!' of a reference, as in =SUM(Sheet1! A1 : A2),
  giving #NAME? or a parser error (#136, thanks @igheorghita)
* Fixed XOR() to return TRUE or FALSE instead of 1 or 0 (=XOR(TRUE,FALSE)&"" is "TRUE")
* Fixed SUMPRODUCT() for scalar case (thanks @igheorghita)
* Fixed formulas evaluating to None, and sums over them to 0, in a workbook with iterative
  calculation on and no saved results, such as one passed as ``ExcelCompiler(excel=workbook)``
* Fixed ISOWEEKNUM() and WEEKNUM(,21) to return 52 for the serial numbers 0 and 1
* Fixed TRIM() to strip leading and trailing spaces
* Fixed SMALL() to truncate a fractional k, as Excel does, instead of rounding
  it up (=SMALL(A1:A8,1.9) is the smallest value, not the second smallest)
* Fixed small and large numbers joined to text or passed to a text function to
  be written as Excel does (=0.00001&"" is "0.00001", =1E+20&"" is "1E+20")
* Fixed ExcelCompiler.value_tree_str() to apply its ``indent`` argument, which was ignored
* Fixed TEXT() to round .5 ties away from zero, as Excel does (TEXT(2.5,"0") is "3")
* Fixed TEXT() to round to 15 significant digits first, as Excel does, so that
  float noise no longer hides a tie (TEXT(0.285,"0%") is "29%")
* Fixed TEXT() raising IndexError for a number when the format only has a text
  section (TEXT(1.5,"@")); the number is shown as General, as Excel does
* Fixed TEXT() to show a space for an unused ``?`` digit placeholder, and for the
  thousands separator in front of it, instead of a zero (TEXT(1.5,"0.0?") is "1.5 ")
* Fixed TEXT() to show ``_`` and the character after it as one space, instead of
  both characters (TEXT(1234,"#,##0_);(#,##0)") is "1,234 ")
* Fixed TEXT() to show nothing for a format section left empty, such as the
  negative section of "0;" or the zero section of "0;-0;" (TEXT(-5,"0;") is ""),
  and to return #VALUE! for a format with more than four sections
* Fixed TEXT() to leave out a color such as ``[Red]`` or ``[Color10]`` instead of
  returning #VALUE! (TEXT(-1234.5,"#,##0.00;[Red]-#,##0.00") is "-1,234.50")
* Fixed TEXT() to read ``General`` as a number format instead of as date codes and
  letters (TEXT(1.5,"General") is "1.5", TEXT(-2,"General;(General)") is "(2)")
* Fixed TEXT() to show numbers in scientific notation such as ``0.00E+00`` or
  ``##0.0E+0`` instead of returning #VALUE! (TEXT(12345.678,"0.00E+00") is "1.23E+04")
* Fixed TEXT() day names (``ddd``, ``dddd``) before 1900-03-01 to match Excel and
  WEEKDAY(), which count the non-existent 1900-02-29 (TEXT(1,"dddd") is "Sunday"),
  and to return #VALUE! for a serial outside the date range (TEXT(-1,"dddd"))
* Fixed BIN2DEC(), OCT2DEC(), HEX2DEC() and the base to base conversions to
  return #NUM! for text with a sign, spaces, underscores or a 0x / 0b / 0o prefix,
  and 0 for empty text, as Excel does
* Fixed DEC2BIN(), DEC2OCT() and DEC2HEX() to read numeric text such as "1.5",
  "1,000", "$10" or "(5)" as a number, and the base conversions to return #VALUE!
  for a places that is TRUE, FALSE or not a number, and #NUM! for a places below 1
  or above 10 also when the number is negative
* Fixed arithmetic operators to return #NUM! when the result is not a finite number (=1E+308*10, =10^400, =(-1)^0.5)
* Fixed =0^0 and POWER(0,0) to return #NUM!, as Excel does, instead of 1 and #N/A
* Fixed FIND() to return #VALUE! for start_num out of range, and to truncate fractional start_num
* Fixed COUNTIF()/COUNTIFS() wildcard criteria to only match text cells instead
  of raising AttributeError on numeric or boolean cells (#160)
* Fixed COUNTIF(), SUMIF() and the other criteria functions to keep numbers and
  logical values apart, as Excel does: the criteria 1 or ">0" does not take a cell
  with TRUE, and the criteria TRUE does not take a cell with 1
* Fixed ``<>`` criteria with a wildcard, such as "<>a*", in COUNTIF(), SUMIFS() and
  the other criteria functions, which took the wildcard as a plain character
* Fixed COUNTIF(), SUMIF(), AVERAGEIF() and the other criteria functions to take
  an empty cell as the criteria 0, as Excel does, instead of raising ValueError
* Fixed SUMIFS()/AVERAGEIFS()/COUNTIFS()/MAXIFS()/MINIFS() to return #VALUE!
  for unpaired or missing criteria arguments instead of raising AssertionError
  (which is stripped under ``python -O``)
* Fixed SUMIFS()/AVERAGEIFS()/MAXIFS()/MINIFS() to propagate error cells found
  in the aggregated range instead of raising TypeError or returning 0 (#158)
* Fixed the comparison operators to compare numbers at 15 significant digits,
  as Excel does, so ``=0.1+0.2=0.3`` is TRUE
* Fixed SUMIFS()/COUNTIF()/COUNTIFS() and the other criteria functions to
  match a date written as text in the criteria, such as ">=3/15/2024"
* Fixed MATCH() to ignore empty cells in the lookup array, which corrupted the
  binary search for match_type 1 (#148)
* Fixed approximate matches in LOOKUP(), MATCH(), VLOOKUP() and HLOOKUP() to ignore
  errors and values of another type than the lookup value, which corrupted the
  binary search (=LOOKUP(2,1/(A1:A8="x"),B1:B8), =MATCH(1E+306,A1:A8))
* Fixed INDEX(), VLOOKUP() and HLOOKUP() to round a fractional row or column number
  down, as Excel does, instead of raising TypeError (=INDEX(A1:A8,5/2))
* Fixed OFFSET() to drop the fraction of rows, cols, height and width, as Excel
  does, instead of raising ValueError (=OFFSET(A1,3/2,0) is A2)
* Fixed validate_serialized() printing the same value twice in mismatch reports
* Fixed MATCH() with match_type 0 or -1, and an exact VLOOKUP() or HLOOKUP(), to
  skip empty cells, which compared as the number 0 (=MATCH(0,A1:A3,0) with A1 empty)
* Fixed the date functions to return #NUM! for dates after 9999-12-31, instead of
  a number or an exception, and WORKDAY() to stop there instead of hanging
  (WORKDAY(1,1E+20) is #NUM!)
* Fixed EDATE() month-end clamping, and fractional months and out-of-range results in EDATE() and EOMONTH()
* Fixed NPV() to return #DIV/0! for a rate of -1
* Fixed NPV() to ignore text in a range or array, including text that looks
  like a number, as Excel does (#225)
* Fixed YEARFRAC() basis 1 for a span of exactly one year that includes
  29 Feb, which returned 1.00137 instead of 1 (#224)
* Fixed YEARFRAC() to ignore the time of day of its dates, as Excel does
  (=YEARFRAC(1.75,361.25,2) is 1, not 0.99861)
* Fixed NOT() to work element-wise on ranges and arrays
* Fixed YEAR(), MONTH(), DAY(), WEEKDAY(), ISOWEEKNUM(), HOUR(), MINUTE() and SECOND()
  to work element-wise on ranges and arrays, instead of using only the first cell or
  raising TypeError (=SUMPRODUCT((MONTH(A1:A9)=3)*B1:B9))
* Fixed IF() to return FALSE instead of 0 when the condition is false and there is
  no third argument (=IF(1>5,"big")&"" is "FALSE")
* Fixed SUM(), MAX(), MIN(), AVERAGE(), COUNT(), NPV(), LARGE() and SMALL() to count a
  TRUE or FALSE that is typed or computed as an argument, as Excel does (=MAX(FALSE,-5)
  is 0, and so is =MAX(IF(A1>5,1),-5) when A1 is 1). A logical that comes from a cell
  or a range is still ignored (=MAX(A1,-5) is -5 when A1 is FALSE)
* Fixed RIGHT() to return an empty string for num_chars between 0 and 1
* Fixed FACT() and FACTDOUBLE() to return #NUM! when the result overflows a
  double, and FACTDOUBLE() to stop wrapping around in int64 from 34
* Fixed FACTDOUBLE() to return 1 from -1 up to 0 instead of #NUM!, as Excel does
  (FACTDOUBLE(-1) is 1, FACTDOUBLE(-1.5) is #NUM!)
* Fixed ROUND(), ROUNDDOWN() and ROUNDUP() raising decimal.InvalidOperation
  for a large num_digits (ROUND(1E+20,10)), and ROUNDUP() returning inf
  instead of #NUM! when the result overflows
* Fixed BITLSHIFT() and BITRSHIFT() returning numbers past 48 bits instead of
  #NUM! (BITLSHIFT(3,47)), #NUM! for 0 with a shift past 53, and a number
  instead of 0 for a left shift of 49 to 53, all as Excel does
* Fixed text that only Python reads as a number (``nan``, ``inf``, ``1_000``)
  being used as a number by operators, VALUE() and number arguments, which
  gave nan or inf, or raised OverflowError in LEFT(), instead of #VALUE!
* Fixed operators and number arguments to read text such as ``1,000``, ``12%``
  and ``-$12.50`` as a number like VALUE() and Excel do (="1,000"+1 is 1001),
  and VALUE() to return #VALUE! for ``0,000`` and for a currency sign with a
  percent sign (``$5%``), as Excel does
* Fixed ROUND() to round a tie away from zero for a negative num_digits
  (ROUND(25,-1) is 30, not 20), as Excel does
* Fixed TRUNC() dropping the last kept digit (TRUNC(19.99,2) is 19.99, not
  19.98) and raising OverflowError for a large num_digits (TRUNC(1.5,400))
* Fixed SUMPRODUCT() returning a negative number or zero for positive integer
  ranges when a product overflows a signed 64-bit integer (#274)
* Fixed SUMPRODUCT() of whole numbers being ignored by SUM(), AVERAGE(), MAX(),
  COUNT(), SUMIF() and ISNUMBER(), because the result was a numpy integer
* Fixed ROUND(), ROUNDUP(), ROUNDDOWN() and TRUNC() raising decimal.InvalidOperation
  with numpy 2 for the result of SUMPRODUCT(), SLOPE(), INTERCEPT(), FORECAST(),
  TREND() or LINEST()
* Fixed ExcelCompiler.to_file() and from_file() using the locale encoding for the
  yaml and json files.  On Windows, to_file() raised UnicodeEncodeError for a sheet
  name or text outside cp1252, such as Chinese, and wrote other non-ASCII text in a
  file that is not UTF-8.  The files are now always UTF-8

Security
--------

* Fixed CVE-2024-53924 / GHSA-pw67-xjhq-389w: a crafted formula in an
  untrusted workbook could execute arbitrary Python, because compiled
  formulas were ``exec``'d with the full set of Python builtins available.
  The compiled-formula namespace now exposes only a small allowlist of safe
  builtins (#165).


[1.0b30] - 2021-10-13
=====================

Changed
-------

- Better handle indirect cells in compiled workbooks
- Better handle numpy floats in compiled workbooks


[1.0b29] - 2021-09-13
=====================

Added
-----

- Add support for openpyxl >= 3.0.8


[1.0b28] - 2021-08-31
=====================

Added
-----

- Add support for networkx 2.6

Changed
-------

- Some minor improvements for Iterative Calculations


[1.0b27] - 2021-07-10
=====================

Added
-----

* Added CHOOSE() function
* Added COMBIN(), PERMUT() and QUOTIENT() functions
* Added FORECAST() function
* Added INTERCEPT() function
* Added IFNA() function
* Added ISBLANK() function
* Added ISLOGICAL() function
* Added ISNONTEXT() function
* Added N() function
* Added NA() function
* Added SLOPE() function
* Added SUBSTITUTE() function
* Added TEXT() function  (Thanks, Luckykarter)
* Added TREND() function
* Added Reference Form for INDEX()
* Added str_params to excel_helper()
* Added ExcelCompiler.validate_serialized()

Changed
-------

* Improve LINEST() compatibilty w/ Excel
* Improve TEXT() compatibilty w/ Excel
* Improve error and number handling in some Text functions
* Improve IFS() to support array context
* Missing references from INDIRECT() and OFFSET() resolve more often

Fixed
-----

* Fix #111, Incorrect implementation of YEARFRAC
* Fixed some exceptions in LINEST()
* Fix serialize ranges with formulas
* Fixed a minor bug in DATE()
* Fixed TIMEVALUE() parsing for elapsed times


[1.0b26] - 2021-06-18
=====================

Added
-----

* Python 3.9 now supported
* Add bitwise functions: bitand, bitor, bitxor, bitlshift and bitrshift (Thanks, bogdan-oprescu-nxp)
* Add PV function (Thanks, estandiaa-marain)

Changed
-------

* Allow plugins to be passed to the deserialization function from_file() (Thanks, nanaposo)

Removed
-------

* Drop support for Python 3.5

Fixed
-----
* Fix openpyxl >= 3.0.4 (Thanks, ckp95)
* Fix HLOOKUP row_index_num validation to use num rows (Thanks, nanaposo)
* Fix #86, tokenize.TokenError: ('EOF in multi-line statement',
* Fix #88, Handle calcPR in workbook (Thanks, andreif)
* Fix #89, NPV function fails when passed range of cashflows (Thanks, jpp-0)
* Fix #93, AssertionError during set_value(), by adding a better error message
* Fix #99, Pycel raises NotImplementedError on rectangular ranges (Thanks, rmorel)
* Fix #103, build_operator_operand_fixup() throws #VALUE error when concatenating AddressCell objects (Thanks, nboukraa)
* Fix #104, Insufficient coverage and testing after recent merges
* Fix #105, Incorrect RPN for expressions with consecutive negations (Thanks, victorjmarin)
* Fix #109, String concatenation fails for particular cases (Thanks, bogdan-oprescu-nxp)
* Fix issue in =IF() when comparing to numpy result
* Fix MID() and REPLACE() and LEN() in a CSE context
* Fix INDEX() error handling
* Fix error handling for lookup variants


[1.0b22] - 2019-10-17
=====================

Fixed
-----
* Fix #80, incompatible w/ networkx 2.4


[1.0b21] - 2019-10-13
=====================

Changed
-------

* Speed up compile
* Implement defined names in multicolon ranges
* Tokenize ':' when adjoining functions as infix operator
* Various changes in prep to improve references, including
* Add reference expansion to function helpers
* Add sheet to indirect() and ref_param=0 to offset()
* Implement is_address() helper
* Implement intersection and union for AddressCell

Fixed
-----
* Fix #77, empty arg in IFERROR()
* Fix #78, None compare and cleanup error handling for various IFS() funcs


[1.0b20] - 2019-09-22
=====================

Changed
-------

* Implement multi colon ranges
* Add support for missing (empty) function parameters

Fixed
-----
* Fix threading issue in iterative evaluator
* Fix range intersection with null result for ROW and COLUMN
* Fix #74 - Count not working for ranges


[1.0b19] - 2019-09-12
=====================

Changed
-------

* Implement INDIRECT & OFFSET
* Implement SMALL, LARGE & ROUNDDOWN  (Thanks, nanaposo)
* Add error message for unhandled missing function parameter

Fixed
-----
* Fix threading issue w/ CSE evaluator


[1.0b18] - 2019-09-07
=====================

Changed
-------

* Implement CEILING_MATH, CEILING_PRECISION, FLOOR_MATH & FLOOR_PRECISION
* Implement FACT & FACTDOUBLE
* Implement AVERAGEIF, MAXIFS, MINIFS
* Implement ODD, EVEN, ISODD, ISEVEN, SIGN

Fixed
-----
* Fix #67 - Evaluation with unbounded range
* Fix bugs w/ single cells for xIFS functions


[1.0b17] - 2019-09-02
=====================

Changed
-------
* Add Formula Support for Multi Area Ranges from defined names
* Allow ExcelCompiler init from openpyxl workbook
* Implement LOWER(), REPLACE(), TRIM() & UPPER()
* Implement DATEVALUE(), IFS() and ISERR()  (Thanks, int128t)

* Reorganized time and time utils and text functions
* Add excelutil.AddressMultiAreaRange.
* Add abs_coordinate() property to AddressRange and AddressCell
* Cleanup import statements

Fixed
-----
* Resolved tox version issue on travis
* Fix defined names with Multi Area Range


[1.0b16] - 2019-07-07
=====================

Changed
-------
* Add twelve date and time functions
* Serialize workbook filename and use it instead of the serialization filename (Thanks, nanaposo)


[1.0b15] - 2019-06-30
=====================

Changed
-------
* Implement AVERAGEIFS()
* Take Iterative Calc Parameter defaults from workbook

Fixed
-----
* #60, Binder Notebook Example not Working


[1.0b14] - 2019-06-16
=====================

Changed
-------
* Added method to evaluate the conditional format (formulas) for a cell or cells
* Added ExcelCompiler(..., cycles=True) to allow Excel iterative calculations


[1.0b13] - 2019-05-10
=====================

Changed
-------
* Implement VALUE()
* Improve compile performance reversion from CSE work

Fixed
-----
* #54, In normalize_year(), month % 12 can be 0 -> IllegalMonthError


[1.0b12] - 2019-04-22
=====================

Changed
-------
* Add library plugin support
* Improve evaluate of unbounded row/col (ie: A:B)
* Fix some regressions from 1.0b11


[1.0b11] - 2019-04-21
=====================

Added
-----

* Implement LEFT()
* Implement ISERROR()
* Implement FIND()
* Implement ISNUMBER()
* Implement SUMPRODUCT()
* Implement CEILING()
* Implement TRUNC() and FLOOR()
* Add support for LOG()
* Improve ABS(), INT() and ROUND()

* Add quoted_address() method to AddressRange and AddressCell
* Add public interface to get list of formula_cells()
* Add NotImplementedError for "linked" sheet names
* Add reference URL to function info
* Added considerable extensions to CSE Array Formula Support
    * Add CSE Array handling to excelformula and excelcompiler
    * Change Row, Column & Index to rectangular arrays only
    * Add in_array_formula_context
    * Add cse_array_wrapper() to allow calling functions in array context
    * Add error_string_wrapper() to check for excel errors
    * Move math_wrap() to function_helpers.
    * Handle Direct CSE Array in cell
    * Reorganize CSE Array Formula handling in excelwrapper
    * For CSE Arrays that are smaller than target fill w/ None
    * Trim oversize array results to fit target range
    * Improve needed addresses parser from python code
    * Improve _coerce_to_number() and _numerics() for CSE arrays
    * Remove formulas from excelwrapper._OpxRange()

Changed
-------

* Refactored ExcelWrapper, ExcelFormula & ExcelCompiler to allow...
* Refactored function_helpers to add decorators for excelizing library functions
* Improved various messages and exceptions in validate_calcs() and trim_graph()
* Improve Some NotImplementedError() messages
* Only build compiler eval context once

Fixed
-----

* Address Range Union and Intersection need sheet_name
* Fix function info for paired functions from same line
* Fix Range Intersection
* Fix Unary Minus on Empty cell
* Fix ISNA()
* Fix AddressCell create from tuple
* Power(0,-1) now returns DIV0
* Cleanup index()


[1.0b8] - 2019-03-20
====================

Added
-----

* Implement operators for Array Formulas
* Implement concatenate and concat
* Implement subtotal
* Add support for expanding array formulas
* Add support for table relative references
* Add function information methods

Changed
-------

* Improve messages for validate_calcs and not implemented functions

Fixed
-----
* Fix column and row for array formulas


[1.0b7] - 2019-03-10
====================

Added
-----

* Implement Array (CSE) Formulas

Fixed
-----

* Fix #45 - Unbounded Range Addresses (ie: A:B or 1:2) broken


[1.0b6] - 2019-03-03
====================

Fixed
-----

* Fix #42 - 'ReadOnlyWorksheet' object has no attribute 'iter_cols'
* Fix #43 - Fix error with leading/trailing whitespace


[1.0b5] - 2019-02-24
====================

Added
-----

* Implement XOR(), NOT(), TRUE(), FALSE()
* Improve error handling for AND(), OR()
* Implement POWER() function


[1.0b4] - 2019-02-17
====================

Changed
-------

* Move to openpyxl 2.6+

Removed
-------

* Remove support for Python 3.4


[1.0b3] - 2019-02-02
====================

Changed
-------

* Work around openpyxl returning datetimes
* Pin to openpyxl 2.5.12 to avoid bug in 2.5.14 (fixed in PR #315)


[1.0b2] - 2019-01-05
====================

Changed
-------

* Much work to better match Excel error processing
* Extend validate_calcs() to allow testing entire workbook
* Improvements to match(), including wildcard support
* Finished implementing match(), lookup(), vlookup() and hlookup()
* Implement COLUMN() and ROW()
* Implement % operator
* Implement len()
* Implement binary base number Excel functions (hex2dec, etc.)

Fixed
-----

* Fix PI()


[1.0b0] - 2018-12-25
=====================

Added
-----

* Converted to Python 3.4+
* Removed Windows Excel COM driver (openpyxl is used for all xlsx reading)
* Add support for defined names
* Add support for structured references
* Fix support for relative formulas
* set_value() and evaluate() support ranges and lists
* Add several more library functions
* Add AddressRange and AddressCell classes to encapsulate address calcs
* Add validate_calcs() to aid debugging excellib functions
* Add `build` feature which can limit recompile to only when excel file changes

Changed
-------

* Improved handling for #DIV0! and #VALUE!
* Tests run on Python 3.4, 3.5, 3.6, 3.7 (via tox)
* Heavily refactored ExcelCompiler
* Moved all formula evaluation, parsing, etc, code to ExcelFormula class
* Convert to using openpyxl tokenizer
* Converted prints to logging calls
* Convert to using pytest
* Add support for travis and codecov.io
* 100% unit test coverage (mostly)
* Add debuggable formula evaluation
* Cleanup generated Python code to make easier to read
* Add a text format (yaml or json) serialization format
* flake8 (pep8) checks added
* pip now handles which Python versions can be used
* Release to PyPI
* Docs updated

Removed
-------

* Python 2 no longer supported

Fixed
-----

* Numerous


[0.0.1] - (UNRELEASED)
======================

* Original version available from `Dirk Ggorissen's Pycel Github Page`_.
* Supports Python 2

.. _Dirk Ggorissen's Pycel Github Page: https://github.com/dgorissen/pycel/tree/33c1370d499c629476c5506c7da308713b5842dc
