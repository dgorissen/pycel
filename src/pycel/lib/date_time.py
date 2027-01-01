# -*- coding: UTF-8 -*-
#
# Copyright 2011-2019 by Dirk Gorissen, Stephen Rauch and Contributors
# All rights reserved.
# This file is part of the Pycel Library, Licensed under GPLv3 (the 'License')
# You may not use this work except in compliance with the License.
# You may obtain a copy of the Licence at:
#   https://www.gnu.org/licenses/gpl-3.0.en.html

"""
Python equivalents of Date and Time library functions
"""

import calendar
import datetime as dt
import functools
import math

import dateutil.parser

from pycel.excelutil import (
    coerce_to_number,
    ERROR_CODES,
    flatten,
    is_number,
    NUM_ERROR,
    VALUE_ERROR,
)
from pycel.lib.function_helpers import (
    excel_helper,
)


DATE_ZERO = dt.datetime(1899, 12, 30)
DATE_MAX = dt.datetime(9999, 12, 31)  # last legal value
DATE_MAX_INT = (DATE_MAX - DATE_ZERO).days + 1  # first illegal value
SECOND = 1 / 24 / 60 / 60
MICROSECOND = SECOND / 1E6
LEAP_1900_SERIAL_NUMBER = 60  # magic number for non-existent 1900/02/29
LEAP_1900_TUPLE = 1900, 2, 29

TIME_CHARS = set('0123456789')
SECS_CHARS = TIME_CHARS | {'.'}


def _is_serial_number(value):
    """Whether a number is in Excel's date range, which ends with 9999-12-31"""
    return 0 <= value < DATE_MAX_INT


def serial_number_wrapper(f):
    """Validations and conversions for date-time serial numbers"""
    @functools.wraps(f)
    @excel_helper(cse_params=0, number_params=0)
    def wrapped(date_serial_number):
        if not _is_serial_number(date_serial_number):
            return NUM_ERROR
        return f(date_serial_number)
    return wrapped


def time_value_wrapper(f):
    """Validations and conversions for date values"""
    @functools.wraps(f)
    @excel_helper(cse_params=0, err_str_params=None)
    def wrapped(a_timevalue):
        if isinstance(a_timevalue, str):
            try:
                a_timevalue = float(a_timevalue)
            except ValueError:
                a_timevalue = timevalue(a_timevalue)
            if a_timevalue in ERROR_CODES:
                return a_timevalue
        if a_timevalue is None:
            a_timevalue = 0
        elif not _is_serial_number(a_timevalue):
            return NUM_ERROR
        return f(a_timevalue)
    return wrapped


def date_from_int(datestamp):

    if datestamp == LEAP_1900_SERIAL_NUMBER:
        # excel thinks 1900 is a leap year
        return LEAP_1900_TUPLE

    if datestamp == 0:
        # excel thinks Jan 1900 starts at day 0
        return 1900, 1, 0

    date = DATE_ZERO + dt.timedelta(days=datestamp)
    if datestamp < LEAP_1900_SERIAL_NUMBER:
        date += dt.timedelta(days=1)

    return date.year, date.month, date.day


def time_from_serialnumber_with_microseconds(serialnumber):
    at_hours = (serialnumber + MICROSECOND / 1.5) * 24
    hours = math.floor(at_hours)
    at_mins = (at_hours - hours) * 60
    mins = math.floor(at_mins)
    at_secs = (at_mins - mins) * 60
    secs = math.floor(at_secs)
    microseconds = (at_secs - secs) * 1E6
    return hours % 24, mins, secs, int(microseconds - 0.5)


def time_from_serialnumber(serialnumber):
    at_hours = (serialnumber + MICROSECOND) * 24
    hours = math.floor(at_hours)
    at_mins = (at_hours - hours) * 60
    mins = math.floor(at_mins)
    secs = int(round((at_mins - mins) * 60 - 1.1E-6, 0))
    if secs == 60:
        # rounded up to the next minute, which can be the next hour or day
        secs = 0
        hours, mins = divmod(hours * 60 + mins + 1, 60)
    return hours % 24, mins, secs


def is_leap_year(year):
    if not is_number(year):
        raise TypeError(f"{year} must be a number")
    if year <= 0:
        raise TypeError(f"{year} must be strictly positive")

    # Watch out, 1900 is a leap according to Excel =>
    # https://support.microsoft.com/en-us/kb/214326
    return year % 4 == 0 and year % 100 != 0 or year % 400 == 0 or year == 1900


def max_days_in_month(month, year):
    if month == 2 and is_leap_year(year):
        return 29

    return calendar.monthrange(year, month)[1]


def normalize_year(y, m, d):
    """taking into account negative month and day values"""
    if not (1 <= m <= 12):
        y_plus = math.floor((m - 1) / 12)
        y += y_plus
        m -= y_plus * 12

    if d <= 0:
        y, m, _ = normalize_year(y, m - 1, 1)
        d += max_days_in_month(m, y)
        y, m, d = normalize_year(y, m, d)

    else:
        days_in_month = max_days_in_month(m, y)
        if d > days_in_month:
            m += 1
            d -= days_in_month
            y, m, d = normalize_year(y, m, d)

    return y, m, d


def yearfrac_basis_0(beg, end):
    # https://github.com/dgorissen/pycel/issues/111
    y1, m1, d1 = beg
    y2, m2, d2 = end

    # Change day-of-month for purposes of calculation.
    if d1 == 31:
        d1 = 30
        if d2 == 31:
            d2 = 30

    elif d1 == 30 and d2 == 31:
        # Note: If d2==31, it STAYS 31 if d1 < 30.
        d2 = 30

    # Special fixes for February:
    elif m1 == 2 and d1 == calendar.monthrange(y1, m1)[1]:
        d1 = 30
        if m2 == 2 and d2 == calendar.monthrange(y2, m2)[1]:
            d2 = 30

    return ((d2 + m2 * 30 + y2 * 360) - (d1 + m1 * 30 + y1 * 360)) / 360


def yearfrac_basis_1(beg, end):
    # http://svn.finmath.net/finmath%20lib/trunk/src/main/java/net/
    #   finmath/time/daycount/DayCountConvention_ACT_ACT_YEARFRAC.java
    delta = date(*end) - date(*beg)

    # Excel treats the span as one year or less when the end date is no
    # later than the same month and day of the following year.  Testing
    # delta <= 365 instead sent spans like 2024-01-01 to 2025-01-01
    # (366 days, including 29 Feb) to the multi-year average.  (#224)
    if beg[0] == end[0] or (
            end[0] == beg[0] + 1 and end[1:] <= beg[1:]):
        if (is_leap_year(beg[0]) and date(*beg) <= date(beg[0], 2, 29) or
            is_leap_year(end[0]) and date(*end) >= date(end[0], 2, 29) or
                is_leap_year(beg[0]) and is_leap_year(end[0])):
            denom = 366
        else:
            denom = 365
    else:
        year_range = range(beg[0], end[0] + 1)
        nb = 0

        for y in year_range:
            nb += 366 if is_leap_year(y) else 365

        denom = nb / len(year_range)

    return delta / denom


class DateTimeFormatter:
    """Using the Excel Formatting language, format a date time, one token at a time

    class TextFormat contains code to tokenize the format string
    """

    # Excel reference: https://support.microsoft.com/en-us/office/
    # review-guidelines-for-customizing-a-number-format-c0a1d1fa-d3f4-4018-96b7-9c9354dd99f5

    FORMAT_DATETIME_CONVERSIONS = {
        'yyyy': lambda d: d._strftime('%Y'),
        'yy': lambda d: d._strftime('%y'),
        'mmmmm': lambda d: d._strftime('%b')[0],
        'mmmm': lambda d: d._strftime('%B'),
        'mmm': lambda d: d._strftime('%b'),
        'mm': lambda d: "{:02d}".format(d.month),
        'm': lambda d: str(d.month),
        'dddd': lambda d: calendar.day_name[d._weekday],
        'ddd': lambda d: calendar.day_abbr[d._weekday],
        'dd': lambda d: "{:02d}".format(d.day),
        'd': lambda d: str(d.day),
        'hh': lambda d: "{:02d}".format(d.hour),
        'h': lambda d: str(d.hour),
        'HH': lambda d: d._strftime('%I'),  # 12 Hour (AM/PM)
        'H': lambda d: str(int(d._strftime('%I'))),  # 12 Hour (AM/PM)
        'MM': lambda d: "{:02d}".format(d.minute),
        'M': lambda d: str(d.minute),
        'ss': lambda d: "{:02d}".format(d.second),
        's': lambda d: str(d.second),
        '.': lambda d: ".",
        '.0': lambda d: ".{:01d}".format(min(round(d.microsecond / 100000), 9)),
        '.00': lambda d: ".{:02d}".format(min(round(d.microsecond / 10000), 99)),
        '.000': lambda d: ".{:03d}".format(min(round(d.microsecond / 1000), 999)),
        '[h]': lambda d: str(d._elapsed('h')),
        '[m]': lambda d: str(d._elapsed('m')),
        '[s]': lambda d: str(d._elapsed('s')),
        'am/pm': lambda d: d._strftime('%p'),
        'a/p': lambda d: d._strftime('%p')[0].lower(),
        'A/P': lambda d: d._strftime('%p')[0].upper(),
        'A/p': lambda d: 'A' if d._strftime('%p').lower() == 'am' else 'p',
        'a/P': lambda d: 'a' if d._strftime('%p').lower() == 'am' else 'P',
    }

    def FORMAT_DATETIME_CONVERSION_LOOKUP(FORMAT_DATETIME_CONVERSIONS):
        return {
            'e': lambda code: FORMAT_DATETIME_CONVERSIONS['yyyy'],
            'y': lambda code: FORMAT_DATETIME_CONVERSIONS[{
                1: 'yy',
                2: 'yy'
            }.get(len(code), 'yyyy')],
            'm': lambda code: FORMAT_DATETIME_CONVERSIONS[{
                1: 'm',
                2: 'mm',
                3: 'mmm',
                4: 'mmmm',
                5: 'mmmmm',
            }.get(len(code), 'mmmm')],
            'd': lambda code: FORMAT_DATETIME_CONVERSIONS[{
                1: 'd',
                2: 'dd',
                3: 'ddd',
            }.get(len(code), 'dddd')],
            'h': lambda code: FORMAT_DATETIME_CONVERSIONS[{
                1: 'h',
            }.get(len(code), 'hh')],
            'H': lambda code: FORMAT_DATETIME_CONVERSIONS[{
                1: 'H',
            }.get(len(code), 'HH')],
            'M': lambda code: FORMAT_DATETIME_CONVERSIONS[{
                1: 'M',
            }.get(len(code), 'MM')],
            's': lambda code: FORMAT_DATETIME_CONVERSIONS[{
                1: 's',
            }.get(len(code), 'ss')],
            '.': lambda code: FORMAT_DATETIME_CONVERSIONS[code],
            'a': lambda code: FORMAT_DATETIME_CONVERSIONS[code],
            'A': lambda code: FORMAT_DATETIME_CONVERSIONS[code],
            '[': lambda code: FORMAT_DATETIME_CONVERSIONS[code],
        }
    FORMAT_DATETIME_CONVERSION_LOOKUP = FORMAT_DATETIME_CONVERSION_LOOKUP(
        FORMAT_DATETIME_CONVERSIONS)

    def format(self, format_str):
        """Format datetime using a single token from a custom format"""
        try:
            return self.FORMAT_DATETIME_CONVERSION_LOOKUP[format_str[0]](format_str)(self)
        except (KeyError, ValueError, AttributeError):
            return VALUE_ERROR

    def __init__(self, serial_number, time=None):
        """Init formatter using a datetime serial number

        Use the .new() method to init from a date time string or serial number

        :param serial_number: An Excel datetime serial number
        :param time: An optional datetime.time object instance
        """
        if 0 <= serial_number < DATE_MAX_INT:
            # only if the serial number is not OOR can we do date conversion
            self.time = time
            datestamp = int(serial_number)
            self.year, self.month, self.day = date_from_int(datestamp)
            if time is None:
                self.hour, self.minute, self.second, self.microsecond = \
                    time_from_serialnumber_with_microseconds(serial_number)
            else:
                assert serial_number == datestamp
                serial_number += dt.timedelta(
                    hours=time.hour, minutes=time.minute, seconds=time.second
                ).total_seconds() * SECOND
                self.hour = time.hour
                self.minute = time.minute
                self.second = time.second
                self.microsecond = time.microsecond

        self.serial_number = serial_number
        self._cached_datetime = None

    @classmethod
    def new(cls, excel_date_time):
        """Create a cls instance if the parameter is convertible to an excel date time

        :param excel_date_time: An excel datatype that might be a valid date/time
        :return: cls instance if convertible, else None
        """
        if isinstance(excel_date_time, bool):
            return None

        try:
            serial_number = float(excel_date_time)
            time = None
        except (ValueError, TypeError):
            if not isinstance(excel_date_time, str):
                return None

            try:
                time = dateutil.parser.parse(
                    excel_date_time, parserinfo=DateutilParserInfo()).time()
                serial_number = datevalue(excel_date_time)
            except (TypeError, ValueError):
                # if we get here, then dateutil can't parse date, try for just a time
                time = None
                serial_number = timevalue(excel_date_time)

            if isinstance(serial_number, str):
                # failed to convert
                return None

        if serial_number < 0 or DATE_MAX_INT <= serial_number:
            return None
        return cls(serial_number, time)

    def round_seconds(self, digits):
        """Round to the digits shown after the seconds, which can carry up to the day

        :param digits: number of digits in the fraction of a second, 1 to 3
        :return: cls instance with the rounded date and time
        """
        if not hasattr(self, 'hour'):
            # out of the date range, there is no time to round
            return self

        unit = 10 ** (6 - digits)
        rounded = dt.timedelta(
            hours=self.hour, minutes=self.minute, seconds=self.second,
            microseconds=round(self.microsecond / unit) * unit)
        datestamp = int(self.serial_number) + rounded.days
        if self.hour == 0 and self.serial_number % 1 > 0.5:
            # less than a microsecond before midnight, the time is already 0:00
            datestamp += 1
        return type(self)(datestamp, (dt.datetime.min + rounded).time())

    def _strftime(self, format):
        return self._datetime.strftime(format)

    @property
    def _weekday(self):
        # Monday is 0. Excel counts the non-existent 1900-02-29, so before
        # 1900-03-01 its day names are one day behind the real calendar:
        # serial 1 (1900-01-01) is a Sunday and serial 0 a Saturday.
        if not 0 <= self.serial_number < DATE_MAX_INT:
            # out of the date range, like the other date codes
            raise ValueError
        return (math.floor(self.serial_number) + 5) % 7

    @property
    def _datetime(self):
        if self._cached_datetime is None:
            try:
                self._cached_datetime = dt.datetime(
                    self.year, self.month, self.day, self.hour,
                    self.minute, self.second, self.microsecond)
            except ValueError:
                if (self.year, self.month, self.day) == (1900, 1, 0):
                    # any valid day in January 1900
                    self._cached_datetime = dt.datetime(
                        self.year, self.month, self.day + 7, self.hour,
                        self.minute, self.second, self.microsecond)
                elif (self.year, self.month, self.day) == (1900, 2, 29):
                    # any valid day in February 1900
                    self._cached_datetime = dt.datetime(
                        self.year, self.month, self.day - 7, self.hour,
                        self.minute, self.second, self.microsecond)
                else:  # pragma: no cover
                    # this should not be a possibility
                    assert False
        return self._cached_datetime

    def _elapsed(self, units):
        if hasattr(self, 'hour'):
            elapsed = int(self.serial_number) * 24 + self.hour
            if units == 'm':
                elapsed = elapsed * 60 + self.minute
            elif units == 's':
                elapsed = (elapsed * 60 + self.minute) * 60 + self.second
        else:
            elapsed = self.serial_number * 24
            if units == 'm':
                elapsed *= 60
            elif units == 's':
                elapsed *= 60 * 60

        return int(elapsed)


@excel_helper(number_params=-1)
def date(year, month_, day):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   DATE-function-e36c0c8c-4104-49da-ab83-82328b832349

    # Excel drops the fractions, adds 1900 to years below 1900 and moves
    # extra months into the year before it checks the year.  The day is
    # then an offset from the first of that month, so DATE(2024, 3, 0) is
    # the last day of February and DATE(10000, 0, 1) is 9999-12-01.
    year, month_, day = math.floor(year), math.floor(month_), math.floor(day)
    if year < 1900:
        year += 1900

    year, month_ = divmod(year * 12 + month_ - 1, 12)
    if not (1900 <= year <= 9999):
        return NUM_ERROR

    result = (dt.datetime(year, month_ + 1, 1) - DATE_ZERO).days + day - 1
    if year == 1900 and month_ < 2:
        # January and February 1900 come before Excel's 1900-02-29
        result -= 1

    if not (0 <= result < DATE_MAX_INT):
        return NUM_ERROR
    return result


# def datedif(value):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   datedif-function-25dba1a4-2812-480b-84dd-8b32a451b35c


class DateutilParserInfo(dateutil.parser.parserinfo):
    """Hook into dateutil parser and fix number strings and 1900/02/29"""

    def __init__(self):
        super().__init__()
        self.is_leap_day_1900 = False

    def validate(self, res):
        if res.day is None or res.month is None:
            return False
        if (res.year, res.month, res.day) == LEAP_1900_TUPLE:
            self.is_leap_day_1900 = True
        return super().validate(res)


def datevalue(value):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   datevalue-function-df8b07d4-7761-4a93-bc33-b7471bbff252
    parserinfo = DateutilParserInfo()
    try:
        a_date = dateutil.parser.parse(value, parserinfo=parserinfo).date()
    except (TypeError, ValueError):
        if parserinfo.is_leap_day_1900:
            return LEAP_1900_SERIAL_NUMBER
        elif value in ERROR_CODES:
            return value
        else:
            return VALUE_ERROR

    serial_number = (a_date - DATE_ZERO.date()).days
    if serial_number <= LEAP_1900_SERIAL_NUMBER:
        serial_number -= 1
        if serial_number < 1:
            return VALUE_ERROR
    return serial_number


@serial_number_wrapper
def day(serial_number):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   day-function-8a7d1cbb-6c7d-4ba1-8aea-25c134d03101
    return date_from_int(math.floor(serial_number))[2]


def _date_serial(value):
    """A date argument as a whole serial number: numbers or date text"""
    if isinstance(value, str):
        number = coerce_to_number(value, convert_all=True)
        value = datevalue(value) if isinstance(number, str) else number
        if value in ERROR_CODES:
            return value
    elif value is None:
        value = 0
    if not _is_serial_number(value):
        return NUM_ERROR
    return math.floor(value)


@excel_helper(cse_params=-1)
def days(end_date, start_date):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   days-function-57740535-d549-4395-8728-0f07bff0b9df
    end_date = _date_serial(end_date)
    if end_date in ERROR_CODES:
        return end_date
    start_date = _date_serial(start_date)
    if start_date in ERROR_CODES:
        return start_date
    return end_date - start_date


@excel_helper(cse_params=-1)
def days360(start_date, end_date, method=False):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   days360-function-b9a509fd-49ef-407e-94df-0cbda5718c2a
    if isinstance(method, str):
        if method.upper() in ('TRUE', 'FALSE'):
            method = method.upper() == 'TRUE'
        else:
            method = coerce_to_number(method)
            if isinstance(method, str):
                return VALUE_ERROR
    start_date = _date_serial(start_date)
    if start_date in ERROR_CODES:
        return start_date
    end_date = _date_serial(end_date)
    if end_date in ERROR_CODES:
        return end_date

    start_y, start_m, start_d = date_from_int(start_date)
    end_y, end_m, end_d = date_from_int(end_date)
    if method:
        # European method: the 31st of a month becomes the 30th
        start_d = min(start_d, 30)
        end_d = min(end_d, 30)
    else:
        # U.S. (NASD) method, as Excel does it: a start date on the last
        # day of a month becomes the 30th, and an end date on the 31st
        # becomes the 30th if the start date is then the 30th
        if start_d == max_days_in_month(start_m, start_y):
            start_d = 30
        if end_d == 31 and start_d == 30:
            end_d = 30
    months = (end_y - start_y) * 12 + end_m - start_m
    return months * 30 + end_d - start_d


@excel_helper(err_str_params=-1)
def edate(start_date, months):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   edate-function-3c920eb2-6e66-44e7-a1f5-753ae47ee4f5
    return months_inc(start_date, months)


@excel_helper(err_str_params=-1)
def eomonth(start_date, months):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   eomonth-function-7314ffa1-2bc9-4005-9d66-f49db127d628
    return months_inc(start_date, months, eomonth=True)


def months_inc(start_date, months, eomonth=False):
    if isinstance(start_date, bool) or isinstance(months, bool):
        return VALUE_ERROR
    start_date = _date_serial(start_date)
    if start_date in ERROR_CODES:
        return start_date
    months = coerce_to_number(months, convert_all=True)
    if isinstance(months, str):
        return VALUE_ERROR
    y, m, d = date_from_int(start_date)
    # Excel truncates fractional months
    y, m = divmod(y * 12 + m - 1 + int(months), 12)
    m += 1
    if not 1900 <= y <= 9999:
        return NUM_ERROR
    # Excel stays in the target month, using its real length (Feb 1900 has 28 days)
    last_day = calendar.monthrange(y, m)[1]
    return date(y, m, last_day if eomonth else min(d, last_day))


@time_value_wrapper
def hour(serial_number):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   hour-function-a3afa879-86cb-4339-b1b5-2dd2d7310ac7
    return time_from_serialnumber(serial_number)[0]


@serial_number_wrapper
def isoweeknum(serial_number):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   isoweeknum-function-1c2d0afe-d25b-4ab1-8894-8d0520e90e0e
    return _iso_week_number(math.floor(serial_number))


def _iso_week_number(serial_number):
    # an ISO week belongs to the year that has its Thursday;
    # serial number 2 is a Monday
    thursday = serial_number - (serial_number - 2) % 7 + 3
    if thursday < 1:
        # serial numbers 0 and 1 are in the last week of 1899
        return 52
    jan_1 = date(date_from_int(thursday)[0], 1, 1)
    return (thursday - jan_1) // 7 + 1


@time_value_wrapper
def minute(serial_number):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   minute-function-af728df0-05c4-4b07-9eed-a84801a60589
    return time_from_serialnumber(serial_number)[1]


@serial_number_wrapper
def month(serial_number):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   month-function-579a2881-199b-48b2-ab90-ddba0eba86e8
    return date_from_int(math.floor(serial_number))[1]


def _is_weekend(serial_number):
    # serial number 1 is a Sunday
    return (serial_number - 1) % 7 in (0, 6)


def _holiday_serials(holidays):
    """The whole serial numbers of the holidays, or an error"""
    serials = set()
    for holiday in flatten(holidays):
        if holiday is None:
            continue
        if isinstance(holiday, str) or not is_number(holiday):
            return holiday if holiday in ERROR_CODES else VALUE_ERROR
        if not _is_serial_number(holiday):
            return NUM_ERROR
        serials.add(math.floor(holiday))
    return serials


def _weekdays_to(serial_number):
    """The number of Monday to Friday days from serial number 1 up to and
    including serial_number"""
    weeks, days = divmod(serial_number, 7)
    # days 1 to 6 of a week are Sunday to Friday
    return weeks * 5 + max(days - 1, 0)


@excel_helper(cse_params=(0, 1), number_params=(0, 1))
def networkdays(start_date, end_date, holidays=None):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   networkdays-function-48e717bf-a7a3-495f-969e-5005e3eb18e7
    if not (_is_serial_number(start_date) and _is_serial_number(end_date)):
        return NUM_ERROR
    holidays = _holiday_serials(holidays)
    if holidays in ERROR_CODES:
        return holidays

    start_date, end_date = math.floor(start_date), math.floor(end_date)
    sign = 1
    if start_date > end_date:
        start_date, end_date, sign = end_date, start_date, -1
    count = _weekdays_to(end_date) - _weekdays_to(start_date - 1)
    count -= sum(start_date <= holiday <= end_date and not _is_weekend(holiday)
                 for holiday in holidays)
    return sign * count


# def networkdays.intl(value):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   networkdays-intl-function-a9b26239-4f20-46a1-9ab8-4e925bfd5e28


def now():
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   now-function-3337fd29-145a-4347-b2e6-20c904739c46
    delta = dt.datetime.now() - DATE_ZERO
    return delta.days + delta.seconds * SECOND


@time_value_wrapper
def second(serial_number):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   second-function-740d1cfc-553c-4099-b668-80eaa24e8af1
    return time_from_serialnumber(serial_number)[2]


# def time(value):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   time-function-9a5aff99-8f7d-4611-845e-747d0b8d5457


def timevalue(value):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   timevalue-function-0b615c12-33d8-4431-bf3d-f3eb6d186645
    if not isinstance(value, str):
        return VALUE_ERROR

    if value in ERROR_CODES:
        return value

    fields = value.lower().replace(':', ' ').split()
    colons = value.count(':')
    have_secs = True
    if colons == 1:
        if '.' in fields[1][:-1]:
            # a decimal is seconds
            fields.insert(0, '0')
        else:
            if fields[1][-1] == '.':
                fields[1] = fields[1][:-1]
            fields.insert(2, '0')
            have_secs = False
    elif colons != 2:
        return VALUE_ERROR

    # validate characters present
    if set(fields[0]) - TIME_CHARS or set(fields[1]) - TIME_CHARS or set(fields[2]) - SECS_CHARS:
        return VALUE_ERROR

    try:
        time_tuple = list(map(float, fields[:3]))
    except ValueError:
        return VALUE_ERROR
    if time_tuple[0] > 23 or \
            time_tuple[1] > (59 if have_secs else 9999) or \
            time_tuple[2] >= 10000:
        return VALUE_ERROR
    if time_tuple[0] == 12 and len(fields) == 4:
        time_tuple[0] = 0
    serial_number = ((
        time_tuple[0] * 60 + time_tuple[1]) * 60 + time_tuple[2]) / 86400

    if len(fields) == 4:
        if fields[3][0] == 'p':
            serial_number += 0.5
        elif fields[3][0] != 'a':
            return VALUE_ERROR

    return serial_number


def today():
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   today-function-5eb3078d-a82c-4736-8930-2f51a028fdd9
    return (dt.date.today() - DATE_ZERO.date()).days


# return_type -> (day numbered first, number it gets), Sunday is day 0
WEEKDAY_RETURN_TYPES = {
    1: (0, 1), 2: (1, 1), 3: (1, 0),
    11: (1, 1), 12: (2, 1), 13: (3, 1), 14: (4, 1),
    15: (5, 1), 16: (6, 1), 17: (0, 1),
}


@excel_helper(cse_params=0, number_params=-1)
def weekday(serial_number, return_type=1):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   weekday-function-60e44483-2ed1-439f-8bd0-e404c190949a
    if not _is_serial_number(serial_number) or return_type not in WEEKDAY_RETURN_TYPES:
        return NUM_ERROR
    first_day, first_number = WEEKDAY_RETURN_TYPES[return_type]
    return (math.floor(serial_number) - 1 - first_day) % 7 + first_number


# return_type -> day the week starts on, Sunday is day 0
WEEKNUM_RETURN_TYPES = {
    1: 0, 2: 1, 11: 1, 12: 2, 13: 3, 14: 4, 15: 5, 16: 6, 17: 0,
}


@excel_helper(number_params=-1)
def weeknum(serial_number, return_type=1):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   weeknum-function-e5c43a03-b4ab-426c-b411-b18c13c75340
    return_type = int(return_type)
    if not _is_serial_number(serial_number) or (
            return_type != 21 and return_type not in WEEKNUM_RETURN_TYPES):
        return NUM_ERROR
    serial_number = math.floor(serial_number)
    if return_type == 21:
        return _iso_week_number(serial_number)

    # the week with January 1st is week 1, and a week starts on first_day
    first_day = WEEKNUM_RETURN_TYPES[return_type]
    jan_1 = date(date_from_int(serial_number)[0], 1, 1)
    jan_1_offset = (jan_1 - 1 - first_day) % 7
    return (serial_number - jan_1 + jan_1_offset) // 7 + 1


@excel_helper(cse_params=(0, 1), number_params=(0, 1))
def workday(start_date, days, holidays=None):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   workday-function-f764a5b7-05fc-4494-9486-60d494efbf33
    if not _is_serial_number(start_date):
        return NUM_ERROR
    holidays = _holiday_serials(holidays)
    if holidays in ERROR_CODES:
        return holidays

    result = math.floor(start_date)
    days = int(days)
    step = 1 if days > 0 else -1
    for _ in range(abs(days)):
        result += step
        while _is_weekend(result) or result in holidays:
            result += step
        if not _is_serial_number(result):
            return NUM_ERROR
    return result


# def workday.intl(value):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   workday-intl-function-a378391c-9ba7-4678-8a39-39611a9bf81d


@serial_number_wrapper
def year(serial_number):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   year-function-c64f017a-1354-490d-981f-578e8ec8d3b9
    return date_from_int(math.floor(serial_number))[0]


@excel_helper(cse_params=-1, err_str_params=2, number_params=None)
def yearfrac(start_date, end_date, basis=0):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   YEARFRAC-function-3844141e-c76d-4143-82b6-208454ddc6a8
    if isinstance(basis, (bool, str)):
        return VALUE_ERROR
    basis = 0 if basis is None else int(basis)
    if basis not in {0, 1, 2, 3, 4}:
        return NUM_ERROR

    if start_date in ERROR_CODES:
        return start_date

    if end_date in ERROR_CODES:
        return end_date

    try:
        if not (0 <= start_date < DATE_MAX_INT and 0 <= end_date < DATE_MAX_INT):
            return NUM_ERROR
    except TypeError:
        return VALUE_ERROR

    start_date, end_date = math.floor(start_date), math.floor(end_date)
    if start_date > end_date:  # switch dates if start_date > end_date
        start_date, end_date = end_date, start_date

    y1, m1, d1 = date_from_int(start_date)
    y2, m2, d2 = date_from_int(end_date)

    if basis == 0:  # US 30/360
        result = yearfrac_basis_0((y1, m1, d1), (y2, m2, d2))

    elif basis == 1:  # Actual/actual
        result = yearfrac_basis_1((y1, m1, d1), (y2, m2, d2))

    elif basis == 2:  # Actual/360
        result = (end_date - start_date) / 360

    elif basis == 3:  # Actual/365
        result = (end_date - start_date) / 365

    else:  # basis == 4:  # Eurobond 30/360
        d2 = min(d2, 30)
        d1 = min(d1, 30)

        day_count = 360 * (y2 - y1) + 30 * (m2 - m1) + (d2 - d1)
        result = day_count / 360

    return result
