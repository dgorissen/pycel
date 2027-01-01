# -*- coding: UTF-8 -*-
#
# Copyright 2011-2019 by Dirk Gorissen, Stephen Rauch and Contributors
# All rights reserved.
# This file is part of the Pycel Library, Licensed under GPLv3 (the 'License')
# You may not use this work except in compliance with the License.
# You may obtain a copy of the Licence at:
#   https://www.gnu.org/licenses/gpl-3.0.en.html

"""
Python equivalents of various excel functions
"""
import functools
import math
import random
import sys
from decimal import Decimal, ROUND_DOWN, ROUND_HALF_UP, ROUND_UP

import numpy as np

from pycel.excelutil import (
    coerce_to_number,
    coerce_to_string,
    DIV0,
    ERROR_CODES,
    flatten,
    handle_ifs,
    is_array_arg,
    is_number,
    list_like,
    NUM_ERROR,
    VALUE_ERROR,
)
from pycel.lib.function_helpers import (
    excel_helper,
    excel_math_func,
)


if sys.version_info >= (3, 8):  # pragma: no cover
    prod = math.prod
else:  # pragma: no cover
    # ::TODO:: remove when Pyton 3.7 is obsolete
    def prod(values):
        result = 1
        for value in values:
            result *= value
        return result


def _numerics(*args):
    # ignore non numeric cells
    args = tuple(flatten(args))
    error = next((x for x in args if x in ERROR_CODES), None)
    if error is not None:
        # return the first error in the list
        return error
    else:
        return tuple(
            x for x in args
            if isinstance(x, (int, float)) and not isinstance(x, bool)
        )


def _growth(rate, nper, type_):
    """The growth of a balance and of the payments of 1 over all periods"""
    if rate == 0:
        return 1, nper
    if rate > -1:
        # exact for a small rate too, where 1 + rate is rounded
        interest = math.expm1(nper * math.log1p(rate))
    else:
        interest = (1 + rate) ** nper - 1
    # a payment at the beginning of a period gets the interest of this period
    due = 1 + rate if type_ else 1
    return 1 + interest, due * interest / rate


def _financial(f):
    """Return the error of Excel if there is no result"""
    @functools.wraps(f)
    def wrapper(*args):
        try:
            result = f(*args)
        except (OverflowError, ValueError, ZeroDivisionError):
            return NUM_ERROR
        if isinstance(result, str):
            return result
        return NUM_ERROR if isinstance(result, complex) or not math.isfinite(result) else result
    return wrapper


def _solve_rate(balance, guess):
    """Find the interest rate for which the balance is zero (Newton's method)

    :param balance: function which returns the balance and its slope for a rate
    :param guess: the rate to start with
    """
    rate = guess
    if rate <= -1:
        return NUM_ERROR
    try:
        value, slope = balance(rate)
        for _ in range(100):
            # a rate can not be below -1, so stay above it
            step = change = min(value / slope, (rate + 1) / 2)
            while abs(change) >= 1E-10:
                try:
                    new_value, new_slope = balance(rate - change)
                    if abs(new_value) < abs(value):
                        break
                except OverflowError:
                    pass
                # this step went too far
                change /= 2
            else:
                # there is no better rate, but it can still be a wrong one
                return rate - change if abs(step) < 1E-6 else NUM_ERROR
            rate, value, slope = rate - change, new_value, new_slope
    except (OverflowError, ZeroDivisionError):
        pass
    return NUM_ERROR


@excel_math_func
def abs_(value1):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   ABS-function-3420200F-5628-4E8C-99DA-C99D7C87713C
    return abs(value1)


@excel_math_func
def atan2_(x_num, y_num):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   ATAN2-function-C04592AB-B9E3-4908-B428-C96B3A565033

    if x_num == y_num == 0:
        # Excel returns #DIV/0! when both arguments are 0, where
        # math.atan2(0, 0) returns 0.0
        return DIV0

    # swap arguments
    return math.atan2(y_num, x_num)


def _multiples(number, significance):
    """number / significance at the 15 significant digits Excel keeps

    Without this, binary floating point error turns =FLOOR(4.3, 0.1)
    into 4.2, since 4.3 / 0.1 is 42.99999999999999"""
    return float(f'{number / significance:.15g}')


def _times(significance, multiples):
    """significance * multiples at the 15 significant digits Excel keeps"""
    return float(f'{significance * multiples:.15g}')


@excel_math_func
def ceiling(number, significance):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   CEILING-function-0A5CD7C8-0720-4F0A-BD2C-C943E510899F
    if significance < 0 < number:
        return NUM_ERROR

    if number == 0 or significance == 0:
        return 0

    if number < 0 < significance:
        return _times(significance, int(_multiples(number, significance)))
    else:
        return _times(
            significance, math.ceil(_multiples(number, significance)))


@excel_math_func
def ceiling_math(number, significance=1, mode=0):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   ceiling-math-function-80f95d2f-b499-4eee-9f16-f795a8e306c8
    if significance == 0:
        return 0

    significance = abs(significance)
    if mode and number < 0:
        significance = -significance
    return _times(
        significance, math.ceil(_multiples(number, significance)))


@excel_math_func
def ceiling_precise(number, significance=1):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   ceiling-precise-function-f366a774-527a-4c92-ba49-af0a196e66cb
    if significance == 0:
        return 0

    significance = abs(significance)
    return _times(
        significance, math.ceil(_multiples(number, significance)))


def _valid_choice(number, number_chosen):
    """Whether number_chosen items can be taken from number, for COMBIN() and PERMUT()"""
    return 0 <= number < 2 ** 31 - 1 and 0 <= number_chosen < int(number) + 1


@excel_math_func
def combin(number, number_chosen):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   combin-function-12a3f276-0a21-423a-8de6-06990aaf638a
    if not _valid_choice(number, number_chosen):
        return NUM_ERROR
    number, chosen = int(number), int(number_chosen)
    result = 1
    for i in range(min(chosen, number - chosen)):
        result = result * (number - i) // (i + 1)
        if result > sys.float_info.max:
            return NUM_ERROR
    return result


def conditional_format_ids(*args):
    """helper function for getting conditional format ids"""
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   E09711A3-48DF-4BCB-B82C-9D8B8B22463D

    results = []
    for condition, dxf_id, stop_if_true in args:
        if condition:
            results.append(dxf_id)
            if stop_if_true:
                break
    return tuple(results)


@excel_math_func
def even(value):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   even-function-197b5f06-c795-4c1e-8696-3c3b8a646cf9
    return math.copysign(math.ceil(abs(value) / 2) * 2, value)


@excel_math_func
def fact(value):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   fact-function-ca8588c2-15f2-41c0-8e8c-c11bd471a4f3
    # 171! and up overflow a double, so Excel returns #NUM!
    if not 0 <= value < 171:
        return NUM_ERROR
    return math.factorial(int(value))


@excel_helper(cse_params=-1)
def factdouble(value):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   fact-function-ca8588c2-15f2-41c0-8e8c-c11bd471a4f3
    if isinstance(value, bool):
        return VALUE_ERROR
    value = coerce_to_number(value, convert_all=True)
    if isinstance(value, str):
        return VALUE_ERROR
    # 301!! and up overflow a double, so Excel returns #NUM!
    # Excel takes -1!! as 1, like 0!!, and returns #NUM! below -1
    if not -1 <= value < 301:
        return NUM_ERROR

    # multiply as Python ints: np.prod() wraps around in int64 from 34!!
    result = 1
    for factor in range(int(value), 0, -2):
        result *= factor
    return result


@excel_math_func
def floor(number, significance):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   FLOOR-function-14BB497C-24F2-4E04-B327-B0B4DE5A8886
    if significance < 0 < number:
        return NUM_ERROR

    if number == 0:
        return 0

    if significance == 0:
        return DIV0

    return _times(
        significance, math.floor(_multiples(number, significance)))


@excel_math_func
def floor_math(number, significance=1, mode=0):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   floor-math-function-c302b599-fbdb-4177-ba19-2c2b1249a2f5
    if significance == 0:
        return 0

    significance = abs(significance)
    if mode and number < 0:
        significance = -significance
    return _times(
        significance, math.floor(_multiples(number, significance)))


@excel_math_func
def floor_precise(number, significance=1):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   floor-precise-function-f769b468-1452-4617-8dc3-02f842a0702e
    if significance == 0:
        return 0

    significance = abs(significance)
    return _times(
        significance, math.floor(_multiples(number, significance)))


def _gcd_lcm_args(args):
    # GCD and LCM truncate their arguments to integers, and any argument
    # below zero or at or above 2**53 makes them return #NUM!
    values = []
    for arg in args:
        if list_like(arg):
            numbers = _numerics(arg)
            if isinstance(numbers, str):
                return numbers
            values.extend(numbers)
            continue
        if arg in ERROR_CODES:
            return arg
        if isinstance(arg, bool):
            return VALUE_ERROR
        number = coerce_to_number(arg, convert_all=True)
        if isinstance(number, str):
            return VALUE_ERROR
        values.append(number)
    if any(not 0 <= value < 2 ** 53 for value in values):
        return NUM_ERROR
    return [int(value) for value in values]


def gcd(*args):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   gcd-function-d5107a51-69e3-461f-8e4c-ddfc21b5073a
    values = _gcd_lcm_args(args)
    if isinstance(values, str):
        return values
    result = 0
    for value in values:
        result = math.gcd(result, value)
    return result


@excel_math_func
@_financial
def fv(rate, nper, pmt, pv=0, type_=0):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   fv-function-2eef9f44-a084-4c61-bdd8-4fe4bb1b71b3
    growth, payments = _growth(rate, nper, type_)
    return -(pv * growth + pmt * payments)


@excel_math_func
def int_(value1):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   INT-function-A6C4AF9E-356D-4369-AB6A-CB1FD9D343EF
    return math.floor(value1)


@excel_math_func
@_financial
def ipmt(rate, per, nper, pv, fv=0, type_=0):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   ipmt-function-5cce0ad6-8402-4a41-8d29-61a0b054cb6f
    if not 1 <= per <= nper:
        return NUM_ERROR
    if type_ and per == 1:
        # the first payment is made before there is any interest
        return 0

    # interest on the balance after the previous payment
    growth, payments = _growth(rate, per - 1, type_)
    balance = pv * growth + pmt(rate, nper, pv, fv, type_) * payments
    if type_:
        # this payment was made one period before the interest is due
        balance /= 1 + rate
    return -balance * rate


def irr(values, guess=0.1):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   irr-function-64925eaa-9988-495b-b290-3ad0c163c1bc
    cashflow = _numerics(values)
    if isinstance(cashflow, str):
        return cashflow
    guess = coerce_to_number(0.1 if guess is None else guess, convert_all=True)
    if isinstance(guess, str):
        return guess if guess in ERROR_CODES else VALUE_ERROR

    # without money that is paid and money that is received, there is no rate
    if not any(x < 0 for x in cashflow) or not any(x > 0 for x in cashflow):
        return NUM_ERROR

    def balance(rate):
        discount = 1 / (1 + rate)
        value = slope = 0
        for x in reversed(cashflow):
            slope = slope * discount + value
            value = value * discount + x
        return value, -slope * discount ** 2

    return _solve_rate(balance, guess)


def lcm(*args):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   lcm-function-7152b67a-8bb5-4075-ae5c-06ede5563c94
    values = _gcd_lcm_args(args)
    if isinstance(values, str):
        return values
    result = 1
    for value in values:
        if value == 0:
            return 0
        result = result * value // math.gcd(result, value)
    return result


@excel_math_func
def ln(arg):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   LN-function-81FE1ED7-DAC9-4ACD-BA1D-07A142C6118F
    return math.log(arg)


@excel_math_func
def log(number, base=10):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   LOG-function-4E82F196-1CA9-4747-8FB0-6C4A3ABB3280
    if number > 0 and base == 1:
        # log(1) is 0, so this divides by zero
        return DIV0
    return math.log(number, base)


@excel_math_func
def mod(number, divisor):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   MOD-function-9b6cd169-b6ee-406a-a97b-edf2a9dc24f3
    if divisor == 0:
        return DIV0

    return number % divisor


@excel_math_func
def mround(number, multiple):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   mround-function-c299c3b0-15a5-426d-aa4b-d2d5b3baf427
    if number == 0 or multiple == 0:
        return 0

    if (number < 0) != (multiple < 0):
        return NUM_ERROR

    # a tie rounds away from zero; number and multiple have the same sign
    return _times(multiple, math.floor(_multiples(number, multiple) + 0.5))


@excel_math_func
@_financial
def nper(rate, pmt, pv, fv=0, type_=0):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   nper-function-240535b5-6653-4d2d-bfcf-b6a38151d815
    if rate == 0:
        return -(pv + fv) / pmt
    payment = pmt * (1 + rate if type_ else 1)
    return math.log1p(-(pv + fv) * rate / (payment + pv * rate)) / math.log1p(rate)


@excel_helper(cse_params=None, err_str_params=-1, number_params=0)
def npv(rate, *args):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   NPV-function-8672CB67-2576-4D07-B67B-AC28ACF2A568

    if rate == -1:
        return DIV0

    rate += 1
    cashflow = []
    for arg in args:
        if isinstance(arg, tuple):
            # In a range or array only numbers count.  Text, even text
            # that looks like a number, and logical values are ignored.  (#225)
            cashflow.extend(x for x in flatten(arg)
                            if not isinstance(x, (str, bool)) and is_number(x))
        else:
            x = coerce_to_number(arg)
            if is_number(x) and not isinstance(x, bool):
                cashflow.append(x)
    return sum(x * rate ** -i for i, x in enumerate(cashflow, start=1))


@excel_math_func
def odd(value):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   odd-function-deae64eb-e08a-4c88-8b40-6d0b42575c98
    return math.copysign(math.ceil((abs(value) - 1) / 2) * 2 + 1, value)


@excel_math_func
def power(number, power):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   POWER-function-D3F2908B-56F4-4C3F-895A-07FB519C362A
    if number == power == 0:
        # Excel returns #NUM! for =POWER(0,0), as it does for =0^0
        return NUM_ERROR

    try:
        result = number ** power
        if isinstance(result, complex) or not math.isfinite(float(result)):
            # =POWER(-1,0.5) is a complex number in Python, and
            # =POWER(10,400) an int with 401 digits: Excel returns #NUM!,
            # as it does for the ^ operator
            return NUM_ERROR
        return result
    except ZeroDivisionError:
        return DIV0
    except OverflowError:
        return NUM_ERROR


@excel_math_func
@_financial
def pmt(rate, nper, pv, fv=0, type_=0):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   pmt-function-0214da64-9a63-4996-bc20-214433fa6441
    if nper == 0:
        return NUM_ERROR
    growth, payments = _growth(rate, nper, type_)
    return -(pv * growth + fv) / payments


@excel_math_func
@_financial
def ppmt(rate, per, nper, pv, fv=0, type_=0):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   ppmt-function-c370d9e3-7749-4ca4-beea-b06c6ac95e1b
    interest = ipmt(rate, per, nper, pv, fv, type_)
    if isinstance(interest, str):
        return interest
    return pmt(rate, nper, pv, fv, type_) - interest


@excel_math_func
def pv(rate, nper, pmt, fv=0, type_=0):
    #  Excel reference: https://support.microsoft.com/en-us/office/
    #   pv-function-23879d31-0e02-4321-be01-da16e8168cbd

    if rate != 0:
        val = pmt * (1 + rate * type_) * ((1 + rate) ** nper - 1) / rate
        return 1 / (1 + rate) ** nper * (-fv - val)
    else:
        return -fv - pmt * nper


def _finite(value):
    """A result that is too large for Excel is an error"""
    return value if abs(value) <= sys.float_info.max else NUM_ERROR


def product(*args):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   product-function-8e6b5b24-90ee-4650-aeec-80982a0512ce
    data = _numerics(*args)
    if isinstance(data, str):
        return data

    # if there are no numbers, return zero (is what excel does)
    return _finite(prod(data)) if data else 0


@excel_helper(cse_params=-1)
def quotient(numerator, denominator):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   quotient-function-9f7bf099-2a18-4282-8fa4-65290cc99dee
    if isinstance(numerator, bool) or isinstance(denominator, bool):
        return VALUE_ERROR
    numerator = coerce_to_number(numerator, convert_all=True)
    denominator = coerce_to_number(denominator, convert_all=True)
    if isinstance(numerator, str) or isinstance(denominator, str):
        return VALUE_ERROR
    if denominator == 0:
        return DIV0
    result = numerator / denominator
    return math.trunc(result) if math.isfinite(result) else NUM_ERROR


def rand():
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   rand-function-4cbfa695-8869-4788-8d90-021ea9f5be73
    return random.random()


@excel_helper(cse_params=-1)
def randbetween(bottom, top):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   randbetween-function-4cc7f0d1-87dc-4eb7-987f-a469ab381685
    if isinstance(bottom, bool) or isinstance(top, bool):
        return VALUE_ERROR
    bottom = coerce_to_number(bottom, convert_all=True)
    top = coerce_to_number(top, convert_all=True)
    if isinstance(bottom, str) or isinstance(top, str):
        return VALUE_ERROR
    if bottom > top:
        return NUM_ERROR
    low = math.ceil(bottom)
    # with no integer between bottom and top, Excel returns bottom rounded up
    return random.randint(low, max(low, math.floor(top)))


@excel_math_func
def rate(nper, pmt, pv, fv=0, type_=0, guess=0.1):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   rate-function-9f665657-4a7e-4bb7-a030-83fc59e748ce
    if nper <= 0:
        return NUM_ERROR

    def balance(rate):
        # the present value of all payments, and its slope
        discount, payments = _growth(rate, -nper, 0)
        payments *= -1
        discount_slope = -nper * discount / (1 + rate)
        if abs(rate) < 1E-6:
            # the slope for a rate of 0, the exact formula is not accurate here
            payments_slope = -nper * (nper + 1) / 2
        else:
            payments_slope = -(discount_slope + payments) / rate
        if type_:
            payments_slope = payments_slope * (1 + rate) + payments
            payments *= 1 + rate
        return (pv + pmt * payments + fv * discount,
                pmt * payments_slope + fv * discount_slope)

    return _solve_rate(balance, guess)


@excel_math_func
def round_(number, num_digits=0):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   ROUND-function-c018c5d8-40fb-4053-90b1-b3e7f61a213c

    # Excel rounds a tie away from zero for any num_digits, so unlike the
    # python round() this does not round half to even for num_digits < 0
    return _round(number, num_digits, rounding=ROUND_HALF_UP)


def _round(number, num_digits, rounding):
    num_digits = int(num_digits)
    if isinstance(number, np.generic):
        # the repr of a numpy 2 float, from SLOPE() etc., is not a number
        number = number.item()
    value = Decimal(repr(number))
    if -value.as_tuple().exponent <= num_digits:
        # no digits past num_digits, and quantize() would need more
        # precision than the decimal context has for a large num_digits
        return float(number)
    quant = Decimal(f'1E{"+-"[num_digits >= 0]}{abs(num_digits)}')
    result = float(value.quantize(quant, rounding=rounding))
    return NUM_ERROR if math.isinf(result) else result


@excel_math_func
def rounddown(number, num_digits):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   ROUNDDOWN-function-2EC94C73-241F-4B01-8C6F-17E6D7968F53
    return _round(number, num_digits, rounding=ROUND_DOWN)


@excel_math_func
def roundup(number, num_digits):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   ROUNDUP-function-F8BC9B23-E795-47DB-8703-DB171D0C42A7
    return _round(number, num_digits, rounding=ROUND_UP)


def search(find_text, within_text, start_num=1):
    # Define the search function for single pair of inputs
    def search_single(find_str, within_str, s):
        s = coerce_to_number(s)
        if s in ERROR_CODES:
            return s
        if not isinstance(s, int) or s < 1:
            return VALUE_ERROR

        # Coerce inputs to strings
        find_str = coerce_to_string(find_str)
        if find_str in ERROR_CODES:
            return find_str

        within_str = coerce_to_string(within_str)
        if within_str in ERROR_CODES:
            return within_str

        # Perform case-insensitive search
        pos = within_str.lower().find(find_str.lower(), s - 1)
        if pos == -1:
            return VALUE_ERROR  # Not found
        else:
            return pos + 1  # 1-based

    # Recursive function to handle arrays and scalars uniformly
    def search_recursive(find, within, start):
        if list_like(find) and list_like(within) and list_like(start):
            if len(find) != len(within) or len(find) != len(start):
                return VALUE_ERROR
            return tuple(
                search_recursive(f, w, s) for f, w, s in zip(find, within, start)
            )
        elif list_like(find) and list_like(within):
            if len(find) != len(within):
                return VALUE_ERROR
            return tuple(search_recursive(f, w, start) for f, w in zip(find, within))
        elif list_like(find) and list_like(start):
            if len(find) != len(start):
                return VALUE_ERROR
            return tuple(search_recursive(f, within, s) for f, s in zip(find, start))
        elif list_like(within) and list_like(start):
            if len(within) != len(start):
                return VALUE_ERROR
            return tuple(search_recursive(find, w, s) for w, s in zip(within, start))
        elif list_like(find):
            return tuple(search_recursive(f, within, start) for f in find)
        elif list_like(within):
            return tuple(search_recursive(find, w, start) for w in within)
        elif list_like(start):
            return tuple(search_recursive(find, within, s) for s in start)
        else:
            return search_single(find, within, start)

    # Apply
    return search_recursive(find_text, within_text, start_num)


@excel_math_func
def sign(value):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   sign-function-109c932d-fcdc-4023-91f1-2dd0e916a1d8
    return -1 if value < 0 else int(bool(value))


def sum_(*args):
    data = _numerics(*args)
    if isinstance(data, str):
        return data

    # if no non numeric cells, return zero (is what excel does)
    return sum(data)


def sumif(rng, criteria, sum_range=None):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   SUMIF-function-169b8c99-c05c-4483-a712-1697a653039b

    # WARNING:
    # - The following is not currently implemented:
    #  The sum_range argument does not have to be the same size and shape as
    #  the range argument. The actual cells that are added are determined by
    #  using the upper leftmost cell in the sum_range argument as the
    #  beginning cell, and then including cells that correspond in size and
    #  shape to the range argument.

    if sum_range is None:
        sum_range = rng
    return sumifs(sum_range, rng, criteria)


def sumifs(sum_range, *args):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   SUMIFS-function-C9E748F5-7EA7-455D-9406-611CEBCE642B
    if not list_like(sum_range):
        sum_range = ((sum_range, ), )

    coords = handle_ifs(args, sum_range)

    # A returned string is an error code
    if isinstance(coords, str):
        return coords

    numerics = _numerics(sum_range[r][c] for r, c in coords)
    # _numerics returns the first error code found in the range
    if isinstance(numerics, str):
        return numerics

    return sum(numerics)


def sumproduct(*args):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   SUMPRODUCT-function-16753E75-9F68-4874-94AC-4D2145A2FD2E

    # find any errors
    error = next((i for i in flatten(args) if i in ERROR_CODES), None)
    if error:
        return error

    # verify array sizes match
    sizes = set()
    for arg in args:
        if not isinstance(arg, tuple):
            if all(not isinstance(arg, tuple) for arg in args):
                # the all scalers case is valid.
                values = (
                    x if isinstance(x, (float, int, type(None))) and not isinstance(x, bool) else 0
                    for x in args
                )
                try:
                    return prod(values)
                except TypeError:
                    pass
            return VALUE_ERROR
        assert is_array_arg(arg)
        sizes.add((len(arg), len(arg[0])))
    if len(sizes) != 1:
        return VALUE_ERROR

    def number_or_zero(value):
        if isinstance(value, float):
            return float(value)  # Return a Python number even for a numpy float.
        return value if isinstance(value, int) and not isinstance(value, bool) else 0

    # Multiply as Python numbers, as in the scalar case. With integer
    # ranges, np.prod() can wrap around before we add the products.
    ranges = (flatten(arg, number_or_zero) for arg in args)
    return sum(prod(cells) for cells in zip(*ranges))


def sumsq(*args):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   sumsq-function-e3313c02-51cc-4963-aae6-31442d9ec307
    data = _numerics(*args)
    if isinstance(data, str):
        return data
    return _finite(sum(x * x for x in data))


@excel_math_func
def trunc(number, num_digits=0):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   TRUNC-function-8B86A64C-3127-43DB-BA14-AA5CEB292721
    return _round(number, num_digits, rounding=ROUND_DOWN)


# Older mappings for excel functions that match Python built-in and keywords
x_abs = abs_
xatan2 = atan2_
x_int = int_
x_round = round_
xsum = sum_
