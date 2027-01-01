# -*- coding: UTF-8 -*-
#
# Copyright 2011-2019 by Dirk Gorissen, Stephen Rauch and Contributors
# All rights reserved.
# This file is part of the Pycel Library, Licensed under GPLv3 (the 'License')
# You may not use this work except in compliance with the License.
# You may obtain a copy of the Licence at:
#   https://www.gnu.org/licenses/gpl-3.0.en.html

"""
Python equivalents of text excel functions (lower, upper, etc.)
"""
import collections
import itertools as it
import locale
import re
from decimal import Decimal, ROUND_HALF_UP
from enum import Enum
from typing import Iterable, List

from pycel.excelutil import (
    coerce_to_number,
    coerce_to_string,
    ERROR_CODES,
    flatten,
    is_python_only_number,
    NA_ERROR,
    number_text_to_float,
    VALUE_ERROR,
)
from pycel.lib.date_time import DateTimeFormatter, datevalue, timevalue
from pycel.lib.function_helpers import excel_helper

RE_MULTI_SPACE = re.compile(' +')

# the most characters a cell can contain
MAX_CELL_LENGTH = 32767


class TextFormat:
    Element = collections.namedtuple('Element', 'position code next_code char')
    Token = collections.namedtuple('Token', 'token type position')
    Tokenized = collections.namedtuple(
        'Tokenized', 'tokens types decimal thousands percents scale exponent',
        defaults=(None,))

    FORMAT_MISC = set("$+(:^\'{<=-/)!&~}> ")
    FORMAT_NUMBER = set('0#?.,%')
    FORMAT_PLACEHOLDER = set('#0?')
    DIGITS = set('0123456789')
    # an unused '?' shows a space, so that decimal points line up
    NUMBER_TOKEN_MATCH = {'#': None, '0': '0', '?': ' '}
    # a color like [Red] or [Color10] only changes how a cell looks
    RE_COLOR = re.compile(
        r'\[(black|blue|cyan|green|magenta|red|white|yellow|'
        r'color\s*0*(?:[1-9]|[1-4][0-9]|5[0-6]))\s*\]', re.IGNORECASE)
    # [$symbol-localeid]: the currency symbol shows, the locale id (in hex) does not
    RE_LOCALE = re.compile(r'\[\$([^-\]]*)(?:-([^\]]*))?\]')
    # no id, an English one (ending in 09), or a system date or time (F400, F800)
    RE_ENGLISH = re.compile(r'([0-9a-f]*[048c]09|0?9|f[48]00)?', re.IGNORECASE)

    class TokenType(Enum):
        STRING = 1
        NUMBER = 2
        DATETIME = 3
        AM_PM = 4
        REPLACE = 5
        EXPONENT = 6
        GENERAL = 7

    FORMAT_TYPES = {
        TokenType.DATETIME, TokenType.GENERAL, TokenType.NUMBER, TokenType.REPLACE}

    def __init__(self, format: str):
        self.format = format
        try:
            self.tokenized_formats = tuple(self._tokenize_format(format))
        except ValueError:
            self.tokenized_formats = VALUE_ERROR

        self.thousands_format = ',' if locale.setlocale(locale.LC_NUMERIC) == 'C' else 'n'

    @classmethod
    def _find_am_pm(cls, element, format, stream):
        if element.code == 'a' and element.next_code in 'm/':
            if element.next_code == 'm':
                to_match = 'am/pm'
            else:
                to_match = 'a/p'
            matched = format[element.position:element.position + len(to_match)]
            if matched.lower() == to_match:
                for i in range(len(to_match) - 1):
                    next(stream)
                return matched if to_match == 'a/p' else to_match
        return None

    @classmethod
    def _find_locale(cls, format, position):
        tag = cls.RE_LOCALE.match(format, position)
        # names of months and days are only known in English (language id 09)
        if tag and (tag.group(1) or cls.RE_ENGLISH.fullmatch(tag.group(2) or '')):
            return tag
        return None

    @classmethod
    def _get_matching_codes(cls, element, stream, eos_allowed=True):
        elements = [element]
        while elements[-1].code == elements[-1].next_code:
            elements.append(next(stream))

        if not eos_allowed and elements[-1].next_code is None:
            raise ValueError

        return "".join(e.code for e in elements)

    def _tokenize_format(self, format: str) -> Iterable[Tokenized]:
        """Break up the tokens by type and section"""

        tokens = []
        sections = 1
        last_date = None
        have_decimal = False
        have_thousands = False
        percents = 0
        # commas after the last digit placeholder each divide the value by 1000
        scale = 0
        pending_scale = 0
        last_scale_comma = None
        have_color = False
        # scientific notation, like E+00: (E or e, sign, exponent placeholders)
        exponent = None
        any_color = any_exponent = False

        # amend cls.Token stream to ease code production
        stream = iter(self.Element(i, *e) for i, e in enumerate(
            zip(format.lower(), list(format[1:].lower()) + [None], format)))

        for element in stream:
            if element.char == '"':
                tokens.append(self.Token(''.join(
                    e.char for e in it.takewhile(lambda x: x.code != '"', stream)),
                    self.TokenType.STRING, element.position))

            elif element.char == '\\':
                if element.next_code is None:
                    raise ValueError
                tokens.append(self.Token(
                    next(stream).char, self.TokenType.STRING, element.position))

            elif element.char == ';':
                sections += 1
                if sections > 4:
                    raise ValueError
                yield self._finalize_tokenize(
                    tokens, have_decimal, have_thousands, percents, scale + pending_scale,
                    exponent)
                tokens = []
                have_decimal = False
                have_thousands = False
                percents = 0
                scale = 0
                pending_scale = 0
                last_scale_comma = None
                have_color = False
                exponent = None

            elif element.char == '@':
                tokens.append(self.Token(element.char, self.TokenType.REPLACE, element.position))

            elif format.lower().startswith('general', element.position):
                if any(t.type == self.TokenType.GENERAL for t in tokens):
                    raise ValueError
                for _ in range(len('general') - 1):
                    next(stream)
                tokens.append(self.Token('general', self.TokenType.GENERAL, element.position))

            elif exponent is not None and element.code in self.FORMAT_NUMBER:
                # Excel ignores a comma after the exponent, but not other digits
                if element.code != ',':
                    raise ValueError

            elif element.code == 'e' and element.next_code in ('+', '-') and any(
                    t.type == self.TokenType.NUMBER for t in tokens):
                sign = next(stream).char
                digits = ''
                position = element.position + 2
                while position < len(format) and format[position] in '0#':
                    digits += format[position]
                    position += 1
                if not digits or exponent is not None:
                    raise ValueError
                for _ in digits:
                    next(stream)
                exponent = (element.char, sign, digits)
                any_exponent = True
                tokens.append(self.Token(
                    element.char, self.TokenType.EXPONENT, element.position))

            elif element.code in self.FORMAT_NUMBER and not (
                    last_date and (
                        (last_date[0].token[0] == 's' or last_date[0].token == '[s]') and
                        element.code == '.' or element.code == ',')):

                need_emit = True
                if element.code == ',':
                    need_emit = False
                    prev_code = format[element.position - 1] if element.position else None
                    follows_digit = prev_code in self.FORMAT_PLACEHOLDER
                    if last_scale_comma == element.position - 1:
                        follows_digit = True
                    if follows_digit and element.next_code not in self.FORMAT_PLACEHOLDER:
                        # scaling comma, unless more digits of this part follow
                        pending_scale += 1
                        last_scale_comma = element.position
                    elif (have_decimal or have_thousands or
                            element.position == 0 or element.next_code is None or
                            format[element.position - 1] not in self.FORMAT_PLACEHOLDER or
                            format[element.position + 1] not in self.FORMAT_PLACEHOLDER):
                        # just a regular comma, not 1000's indicator
                        if element.position == 0 or (
                                format[element.position - 1] not in self.FORMAT_PLACEHOLDER):
                            tokens.append(self.Token(
                                element.code, self.TokenType.STRING, element.position))
                    else:
                        have_thousands = True

                elif element.code == '.':
                    if have_decimal:
                        need_emit = False
                        tokens.append(self.Token(
                            element.code, self.TokenType.STRING, element.position))
                    else:
                        have_decimal = True

                elif element.code == '%':
                    percents += 1
                    need_emit = False
                    tokens.append(self.Token(
                        element.code, self.TokenType.STRING, element.position))

                if need_emit:
                    if element.code == '.':
                        # commas right before the decimal point still scale
                        scale += pending_scale
                    pending_scale = 0
                    tokens.append(self.Token(self._get_matching_codes(element, stream),
                                             self.TokenType.NUMBER, element.position))

            elif element.code == '[' and self.RE_COLOR.match(format, element.position):
                # TEXT() leaves the color out, but a section has at most one
                if have_color:
                    raise ValueError
                have_color = any_color = True
                color = self.RE_COLOR.match(format, element.position)
                for _ in range(color.end() - element.position - 1):
                    next(stream)

            elif element.code == '[' and element.next_code == '$' and (
                    self._find_locale(format, element.position)):
                tag = self._find_locale(format, element.position)
                for _ in range(tag.end() - element.position - 1):
                    next(stream)
                if tag.group(1):
                    tokens.append(self.Token(
                        tag.group(1), self.TokenType.STRING, element.position))

            elif element.code == '[' and element.next_code in set('hms'):
                element = next(stream)
                tokens.append(self.Token(
                    f'[{self._get_matching_codes(element, stream, eos_allowed=False)[0]}]',
                    self.TokenType.DATETIME, element.position
                ))
                last_date = tokens[-1], len(tokens)
                if next(stream).code != ']':
                    raise ValueError

            elif element.code in DateTimeFormatter.FORMAT_DATETIME_CONVERSION_LOOKUP:
                am_pm = self._find_am_pm(element, format, stream)
                if am_pm is not None:
                    tokens.append(self.Token(am_pm, self.TokenType.AM_PM, element.position))
                elif element.code == 'a':
                    tokens.append(self.Token(
                        element.code, self.TokenType.STRING, element.position))
                else:
                    code = self._get_matching_codes(element, stream)
                    # Search previous actual token not punctuation
                    if code in {'m', 'mm'} and last_date and last_date[0].token[0] in 'hs[':
                        # this is minutes not months
                        code = code.upper()

                    elif code[0] == 's' and last_date and last_date[0].token in {'m', 'mm'}:
                        # the previous minutes not months
                        prev = last_date[1] - 1
                        tokens[prev] = self.Token(
                            tokens[prev].token.upper(), tokens[prev].type, tokens[prev].position)

                    elif code == '.' and element.next_code == '0':
                        # if we are here with '.', then this is subseconds: ss.000
                        code += self._get_matching_codes(next(stream), stream)

                    tokens.append(self.Token(code, self.TokenType.DATETIME, element.position))
                last_date = tokens[-1], len(tokens)

            elif element.code == '*':
                if element.next_code is None:
                    raise ValueError
                # we don't support filling, so drop the character following '*'
                next(stream)

            elif element.code == '_':
                if element.next_code in (None, '"'):
                    raise ValueError
                # '_' leaves room for the width of the next character: one space
                next(stream)
                tokens.append(self.Token(' ', self.TokenType.STRING, element.position))

            else:
                tokens.append(self.Token(element.char, self.TokenType.STRING, element.position))

        # Excel's TEXT() does not take a color in a format with an exponent
        if any_color and any_exponent:
            raise ValueError

        # a section left empty after its ';' is still a section: it shows nothing
        if tokens or sections > 1:
            yield self._finalize_tokenize(
                tokens, have_decimal, have_thousands, percents, scale + pending_scale,
                exponent)

    @classmethod
    def _finalize_tokenize(cls, tokens: List[Token], decimal, thousands, percents, scale,
                           exponent=None) -> Tokenized:
        if exponent is not None:
            if percents:
                raise ValueError
            # the value is scaled by the exponent, so commas do not divide it
            scale = 0
        types = {token.type for token in tokens}
        if cls.TokenType.AM_PM in types:
            # replace with the 12 hours version of hours
            tokens = [t if t.token[0] != 'h' else cls.Token(t.token.upper(), t.type, t.position)
                      for t in tokens]
            types.remove(cls.TokenType.AM_PM)
            types.add(cls.TokenType.DATETIME)
        if len(types.intersection(cls.FORMAT_TYPES)) > 1:
            raise ValueError
        return cls.Tokenized(
            tuple(tokens), frozenset(types), decimal, thousands, percents, scale, exponent)

    def format_value(self, data) -> str:
        tokenized_formats = self.tokenized_formats
        if isinstance(tokenized_formats, str):
            return tokenized_formats

        # check for only one string replace field, and in the last field if present
        string_replace_token_count = sum(int(self.TokenType.REPLACE in tokens.types)
                                         for tokens in tokenized_formats)
        if string_replace_token_count and (
                string_replace_token_count > 1 or
                self.TokenType.REPLACE not in tokenized_formats[-1].types):
            return VALUE_ERROR

        # (attempt to) convert the data into a date (serial number) or number
        convertor = DateTimeFormatter.new(data)
        if convertor is not None:
            # The data was a convertable date
            data = convertor.serial_number
        elif data is None:
            data = 0
        else:
            data = coerce_to_number(data)

        # Process strings first
        if isinstance(data, str):
            # '@' is not required in the fourth field to use the field
            if string_replace_token_count or len(tokenized_formats) == 4:
                tokens, token_types = tokenized_formats[-1][:2]
                return ''.join(data if t.type == self.TokenType.REPLACE else t.token
                               for t in tokens)
            else:
                # if no specific string formatter, then pass through
                return data

        if not tokenized_formats:
            return '-' if data < 0 else ''

        if self.TokenType.REPLACE in tokenized_formats[-1].types:
            # remove the string formatter on the end if present
            tokenized_formats = tokenized_formats[:-1]
            if not tokenized_formats:
                # with only a text section, numbers are shown as General
                return self._general_converter(data)

        if data == 0 and len(tokenized_formats) > 2:
            tokenized_format = tokenized_formats[2]
        elif data < 0 and len(tokenized_formats) > 1:
            tokenized_format = tokenized_formats[1]
        else:
            tokenized_format = tokenized_formats[0]

        if data < 0 and self.TokenType.DATETIME not in tokenized_format.types:
            data = -data
            # With a single section Excel only shows the minus sign when the
            # value is not zero once rounded: TEXT(-0.004,"0.00") is "0.00"
            # (fractions are not supported, so leave those as they were)
            if len(tokenized_formats) < 2 and not (
                    self.TokenType.NUMBER in tokenized_format.types and
                    not any(t.token == '/' for t in tokenized_format.tokens) and
                    tokenized_format.exponent is None and
                    self._round(data, tokenized_format)[0] == 0):
                amended_tokens = (
                    self.Token('-', self.TokenType.STRING, -1), *tokenized_format.tokens)
                tokenized_format = tokenized_format._replace(tokens=amended_tokens)

        format_tokens, format_types = tokenized_format[:2]
        if self.TokenType.DATETIME in format_types:
            if convertor is None:
                convertor = DateTimeFormatter(data)
            fractions = [len(token.token) - 1 for token in format_tokens
                         if token.type == self.TokenType.DATETIME and
                         token.token in ('.0', '.00', '.000')]
            if fractions:
                convertor = convertor.round_seconds(max(fractions))
            tokens = tuple(token.token if token.type == self.TokenType.STRING
                           else convertor.format(token.token)
                           for token in format_tokens)
            if any(t in ERROR_CODES for t in tokens):
                return VALUE_ERROR
            else:
                return ''.join(tokens)
        elif self.TokenType.NUMBER in format_types:
            return self._number_converter(data, tokenized_format)
        elif self.TokenType.GENERAL in format_types:
            return ''.join(
                self._general_converter(data) if t.type == self.TokenType.GENERAL else t.token
                for t in format_tokens)
        else:
            # return the format directly
            return ''.join(t.token for t in tokenized_format.tokens)

    @staticmethod
    def _general_converter(number_value) -> str:
        """Format a number the way Excel's General format shows it (11 characters)"""
        if abs(number_value) < 2.2250738585072014e-308:
            # Excel treats subnormal numbers as zero
            return '0'
        sign = '-' if number_value < 0 else ''
        # Excel works with the value rounded to 15 significant digits
        value = Decimal('%.14e' % abs(number_value))
        exponent = value.adjusted()
        significant = len(value.normalize().as_tuple().digits)

        # Fixed notation for 1E-4 up to 11 integer digits, and for smaller
        # numbers whose digits all fit in 9 decimal places (0.000000002)
        if -4 <= exponent <= 10 or (
                -9 <= exponent < -4 and significant - exponent - 1 <= 9):
            decimals = max(9 - max(exponent, 0), 0)
            text = '{:f}'.format(value.quantize(
                Decimal(1).scaleb(-decimals), rounding=ROUND_HALF_UP))
            if '.' in text:
                text = text.rstrip('0').rstrip('.')
            if len(text) <= 11:
                return sign + text

        # Scientific notation: 6 significant digits, 5 with 3-digit exponents
        digits = 6 if abs(exponent) < 99 else 5
        mantissa = value.scaleb(-exponent).quantize(
            Decimal(1).scaleb(1 - digits), rounding=ROUND_HALF_UP)
        if mantissa >= 10:
            mantissa = mantissa.scaleb(-1)
            exponent += 1
        # there are always decimals here, so only trailing zeros are stripped
        mantissa = '{:f}'.format(mantissa).rstrip('0').rstrip('.')
        return '{}{}E{}{:02d}'.format(
            sign, mantissa, '-' if exponent < 0 else '+', abs(exponent))

    def _round(self, number_value, tokenized: Tokenized):
        """Round the way the number is displayed, returns (rounded, decimals)"""
        number_value *= 100 ** tokenized.percents
        decimals = 0
        if tokenized.decimal:
            number_format = ''.join(
                t.token for t in tokenized.tokens if t.type == self.TokenType.NUMBER)
            decimals = len(number_format.split('.', 1)[1])
        # Excel rounds half away from zero (TEXT(0.125,"0.00") = "0.13")
        # and works with 15 significant digits, so 1.005 * 100 is 100.5
        number_value = Decimal('%.15g' % number_value)
        if tokenized.scale:
            # each trailing comma divides by 1000: TEXT(1234567,"#,##0,") = "1,235"
            number_value = number_value.scaleb(-3 * tokenized.scale)
        if tokenized.decimal:
            rounded = number_value.quantize(
                Decimal(1).scaleb(-decimals), rounding=ROUND_HALF_UP)
        else:
            rounded = number_value.to_integral_value(ROUND_HALF_UP)
        return rounded, decimals

    def _number_converter(self, number_value, tokenized: Tokenized):
        if tokenized.exponent is not None:
            return self._scientific_converter(number_value, tokenized)
        number_value, decimals = self._round(number_value, tokenized)
        return self._render_number(number_value, decimals, tokenized)

    def _scientific_converter(self, number_value, tokenized: Tokenized):
        """Format a number in scientific notation, like 0.00E+00 or ##0.0E+0"""
        e_char, sign, exponent_digits = tokenized.exponent
        tokens = tokenized.tokens
        split = next(  # pragma: no branch (the caller checked there is an exponent)
            i for i, t in enumerate(tokens) if t.type == self.TokenType.EXPONENT)
        mantissa_tokens, tail_tokens = tokens[:split], tokens[split + 1:]

        integer_tokens = tuple(it.takewhile(lambda t: t.token != '.', mantissa_tokens))
        integers = sum(len(t.token) for t in integer_tokens
                       if t.type == self.TokenType.NUMBER)
        decimals = 0
        if tokenized.decimal:
            number_format = ''.join(
                t.token for t in mantissa_tokens if t.type == self.TokenType.NUMBER)
            decimals = len(number_format.split('.', 1)[1])
        quantum = Decimal(1).scaleb(-decimals)

        value = Decimal(repr(number_value))
        if value:
            # with several integer placeholders the exponent is a multiple of
            # their count: TEXT(12345,"##0.0E+0") is "12.3E+3"
            if integers:
                exponent = value.adjusted() // integers * integers
            else:
                exponent = value.adjusted() + 1
            mantissa = value.scaleb(-exponent).quantize(quantum, rounding=ROUND_HALF_UP)
            if mantissa >= 10 ** integers:
                exponent += max(integers, 1)
                mantissa = value.scaleb(-exponent).quantize(quantum, rounding=ROUND_HALF_UP)
        else:
            # zero shows every integer placeholder as 0: TEXT(0,"#0.0E+0") is "00.0E+0"
            exponent = 0
            mantissa = value.quantize(quantum)
            mantissa_tokens = tuple(
                self.Token('0' * len(t.token), t.type, t.position)
                if t.type == self.TokenType.NUMBER and i < len(integer_tokens) else t
                for i, t in enumerate(mantissa_tokens))

        exponent_sign = '-' if exponent < 0 else sign.replace('-', '')
        # the exponent's digits fill its placeholders from the right, like an
        # integer: an unused 0 shows a zero, an unused # shows nothing
        digits = str(abs(exponent))[::-1]
        exponent_text = ''.join(
            digits[i] if i < len(digits) else self.NUMBER_TOKEN_MATCH[code] or ''
            for i, code in enumerate(exponent_digits[::-1]))[::-1]
        exponent_text = digits[len(exponent_digits):][::-1] + exponent_text
        return '{}{}{}{}{}'.format(
            self._render_number(mantissa, decimals, tokenized._replace(
                tokens=mantissa_tokens, exponent=None)),
            e_char, exponent_sign, exponent_text,
            ''.join(t.token for t in tail_tokens))

    def _render_number(self, number_value, decimals, tokenized: Tokenized):
        thousands = self.thousands_format if tokenized.thousands else ''

        tokens_iter = iter(tokenized.tokens)
        left_side_tokens = tuple(it.takewhile(lambda t: t.token != '.', tokens_iter))
        right_side_tokens = tuple(tokens_iter)

        if tokenized.decimal:
            # Decimal does not accept the '#' flag. That flag only matters
            # when there are no decimal digits, where it keeps the point
            # (".0f" renders "1", while "#.0f" renders "1.").
            rendered = f'{number_value:{thousands}.{decimals}f}'
            if '.' not in rendered:
                rendered += '.'
            left_side, right_side = rendered.split('.')
            right_side = right_side.rstrip('0')
        else:
            left_side = f'{int(number_value):{thousands}}'
            right_side = None
        left_side = left_side.lstrip('0')

        # the padding '0' and '?' placeholders are grouped too:
        # TEXT(12,"0,000") = "0,012" and TEXT(12,"?,??0") = "   12"
        separator = format(1000, thousands)[1:-3] if thousands else ''
        left = tuple(self._number_token_converter(
            left_side_tokens, left_side, left_side=True, separator=separator))
        if tokenized.decimal:
            right_side = "".join(self._number_token_converter(right_side_tokens, right_side))
            return f'{"".join(left[::-1])}.{right_side}'
        else:
            return ''.join(left[::-1])

    def _number_token_converter(self, tokens, number, left_side=False, separator=''):
        digits_iter = iter(number[::-1] if left_side else number)
        result = []
        filler = []
        position = 0
        for token in (tokens[::-1] if left_side else tokens):
            if token.type == self.TokenType.STRING:
                filler.extend(iter(token.token[::-1] if left_side else token.token))
            else:
                result.extend(filler)
                filler = []
                for i in range(len(token.token)):
                    c = next(digits_iter, None)
                    if c is not None and c not in self.DIGITS:
                        # a thousands separator does not use up a placeholder
                        result.append(c)
                        c = next(digits_iter, None)
                    if c is None:
                        c = self.NUMBER_TOKEN_MATCH[token.token[0]]
                        if c is not None and separator and position and position % 3 == 0:
                            # a padding '?' turns its separator into a space
                            result.append(separator if c == '0' else ' ')
                    if c is not None:
                        result.append(c)
                    position += 1
        result.extend(digits_iter)
        result.extend(filler)
        return result


# def asc(text):
# Excel reference: https://support.microsoft.com/en-us/office/
#   asc-function-0b6abf1c-c663-4004-a964-ebc00b723266


# def bahttext(text):
# Excel reference: https://support.microsoft.com/en-us/office/
#   bahttext-function-5ba4d0b4-abd3-4325-8d22-7a92d59aab9c


# CHAR() and CODE() use the Windows ANSI character set (code page 1252),
# where 128 is the euro sign. The five bytes it leaves undefined map to the
# control characters with the same number.
def _char_1252(number):
    try:
        return bytes((number, )).decode('cp1252')
    except UnicodeDecodeError:
        return chr(number)


@excel_helper(cse_params=0, number_params=0)
def char(number):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   char-function-bbd249c8-b36e-4a91-8017-1c133f9b837a
    number = int(number)
    if not 1 <= number <= 255:
        return VALUE_ERROR
    return _char_1252(number)


@excel_helper(cse_params=0, str_params=0)
def clean(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   clean-function-26f3d7c5-475f-4a9c-90e5-4b8ba987ba41
    return ''.join(x for x in text if x >= ' ')


@excel_helper(cse_params=0, str_params=0)
def code(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   code-function-c32b692b-2ed0-4a04-bdd9-75640144b928
    if not text:
        return VALUE_ERROR
    first = text[0]
    if ord(first) < 256 and _char_1252(ord(first)) == first:
        return ord(first)
    try:
        return first.encode('cp1252')[0]
    except UnicodeEncodeError:
        # Excel shows a character outside the character set as ?
        return ord('?')


def concat(*args):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   concat-function-9b1a9a3f-94ff-41af-9736-694cbd6b4ca2
    return concatenate(*tuple(flatten(args)))


def concatenate(*args):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   CONCATENATE-function-8F8AE884-2CA8-4F7A-B093-75D702BEA31D
    if tuple(flatten(args)) != args:
        return VALUE_ERROR

    error = next((x for x in args if x in ERROR_CODES), None)
    if error:
        return error

    return ''.join(coerce_to_string(a) for a in args)


# def dbcs(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   dbcs-function-a4025e73-63d2-4958-9423-21a24794c9e5


# def dollar(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   dollar-function-a6cd05d9-9740-4ad3-a469-8109d18ff611


@excel_helper(cse_params=(0, 1), str_params=(0, 1))
def exact(text1, text2):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   exact-function-d3087698-fc15-4a15-9631-12575cf29926
    if text1 == text2:
        return True
    return False


@excel_helper(cse_params=(0, 1, 2), number_params=2, str_params=(0, 1))
def find(find_text, within_text, start_num=1):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   FIND-FINDB-functions-C7912941-AF2A-4BDF-A553-D0D89B0A0628
    start_num = int(start_num)
    if not 1 <= start_num <= len(within_text):
        return VALUE_ERROR
    found = within_text.find(find_text, start_num - 1)
    if found == -1:
        return VALUE_ERROR
    else:
        return found + 1


# def findb(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   find-findb-functions-c7912941-af2a-4bdf-a553-d0d89b0a0628


# def fixed(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   fixed-function-ffd5723c-324c-45e9-8b96-e41be2a8274a


# def jis(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   jis-function-b72fb1a7-ba52-448a-b7d3-d2610868b7e2


@excel_helper(cse_params=(0, 1), number_params=1, str_params=0)
def left(text, num_chars=1):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   LEFT-LEFTB-functions-9203D2D2-7960-479B-84C6-1EA52B99640C
    if num_chars < 0:
        return VALUE_ERROR
    else:
        return str(text)[:int(num_chars)]


# def leftb(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   left-leftb-functions-9203d2d2-7960-479b-84c6-1ea52b99640c


@excel_helper(cse_params=0)
def len_(arg):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   len-lenb-functions-29236f94-cedc-429d-affd-b5e33d2c67cb
    return len(coerce_to_string(arg))


# def lenb(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   len-lenb-functions-29236f94-cedc-429d-affd-b5e33d2c67cb


@excel_helper(cse_params=0, str_params=0)
def lower(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   lower-function-3f21df02-a80c-44b2-afaf-81358f9fdeb4
    return text.lower()


@excel_helper(cse_params=-1, number_params=(1, 2), str_params=0)
def mid(text, start_num, num_chars):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   MID-MIDB-functions-d5f9e25c-d7d6-472e-b568-4ecb12433028

    if start_num < 1 or num_chars < 0:
        return VALUE_ERROR

    start_num = int(start_num) - 1

    return str(text)[start_num:start_num + int(num_chars)]


# def midb(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   mid-midb-functions-d5f9e25c-d7d6-472e-b568-4ecb12433028


# def numbervalue(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   numbervalue-function-1b05c8cf-2bfa-4437-af70-596c7ea7d879


# def phonetic(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   phonetic-function-9a329dac-0c0f-42f8-9a55-639086988554


@excel_helper(cse_params=0, str_params=0)
def proper(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   proper-function-52a5a283-e8b2-49be-8506-b2887b889f94
    # title() also starts a new word after a digit or an apostrophe
    return text.title()


@excel_helper(cse_params=-1, number_params=(1, 2), str_params=(0, 3))
def replace(old_text, start_num, num_chars, new_text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   replace-replaceb-functions-8d799074-2425-4a8a-84bc-82472868878a
    start_num = int(start_num) - 1
    num_chars = int(num_chars)
    if start_num < 0 or num_chars < 0:
        return VALUE_ERROR
    return f'{old_text[:start_num]}{new_text}{old_text[start_num + num_chars:]}'


# def replaceb(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   replace-replaceb-functions-8d799074-2425-4a8a-84bc-82472868878a


@excel_helper(cse_params=(0, 1), number_params=1, str_params=0)
def rept(text, number_times):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   rept-function-04c4d778-e712-43b4-9c15-d656582bb061
    number_times = int(number_times)
    if number_times < 0 or len(text) * number_times > MAX_CELL_LENGTH:
        return VALUE_ERROR
    return text * number_times


@excel_helper(cse_params=(0, 1), number_params=1, str_params=0)
def right(text, num_chars=1):
    # Excel reference:  https://support.microsoft.com/en-us/office/
    #   RIGHT-RIGHTB-functions-240267EE-9AFA-4639-A02B-F19E1786CF2F

    if num_chars < 0:
        return VALUE_ERROR

    num_chars = int(num_chars)
    if num_chars == 0:
        return ''
    else:
        return str(text)[-num_chars:]


# def rightb(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   right-rightb-functions-240267ee-9afa-4639-a02b-f19e1786cf2f


# def search(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   search-searchb-functions-9ab04538-0e55-4719-a72e-b6f54513b495


# def searchb(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   search-searchb-functions-9ab04538-0e55-4719-a72e-b6f54513b495


@excel_helper(cse_params=-1, str_params=(0, 1, 2))
def substitute(text, old_text, new_text, instance_num=None):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   substitute-function-6434944e-a904-4336-a9b0-1e58df3bc332
    if instance_num is None:
        if old_text == '':
            # Excel leaves the text as is when there is nothing to look for
            return text
        return text.replace(old_text, new_text)

    if isinstance(instance_num, bool):
        return VALUE_ERROR

    try:
        instance_num = int(instance_num)
    except ValueError:
        return VALUE_ERROR

    if instance_num <= 0:
        return VALUE_ERROR

    if old_text == '':
        return text

    start = 0
    while instance_num > 1:
        new_start = text[start:].find(old_text)
        if new_start == -1:
            return text
        instance_num -= 1
        start += new_start + len(old_text)
    replaced = text[start:].replace(old_text, new_text, 1)
    return f'{text[:start]}{replaced}'


# def t(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   t-function-fb83aeec-45e7-4924-af95-53e073541228


@excel_helper(cse_params=0, str_params=1)
def text(text_value, value_format):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   text-function-20d5ac4d-7b94-49fd-bb38-93d29371225c
    if isinstance(text_value, bool):
        text_value = 'TRUE' if text_value else 'FALSE'
    return TextFormat(value_format).format_value(text_value)


@excel_helper(cse_params=1)
def textjoin(delimiter, ignore_empty, *args):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   textjoin-function-357b449a-ec91-49d0-80c3-0e8fc845691c
    if isinstance(ignore_empty, str):
        ignore_empty = {'TRUE': True, 'FALSE': False}.get(
            ignore_empty.upper(), coerce_to_number(ignore_empty))
        if isinstance(ignore_empty, str):
            return VALUE_ERROR

    texts = tuple(coerce_to_string(x) for x in flatten(args))
    if ignore_empty:
        texts = tuple(x for x in texts if x)

    # if there are several delimiters, they are used in turn
    delimiters = tuple(coerce_to_string(x) for x in flatten(delimiter))
    result = ''
    for i, item in enumerate(texts):
        if i > 0:
            result += delimiters[(i - 1) % len(delimiters)]
        result += item
    return result if len(result) <= MAX_CELL_LENGTH else VALUE_ERROR


@excel_helper(cse_params=0, str_params=0)
def trim(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   trim-function-410388fa-c5df-49c6-b16c-9e5630b479f9
    return RE_MULTI_SPACE.sub(' ', text.strip(' '))


@excel_helper(cse_params=0, number_params=0)
def unichar(number):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   unichar-function-ffeb64f5-f131-44c6-b332-5cd72f0659b8
    number = int(number)
    if not 1 <= number <= 0x10FFFF:
        return VALUE_ERROR
    if 0xD800 <= number <= 0xDFFF:
        # a lone surrogate is not a character
        return NA_ERROR
    return chr(number)


@excel_helper(cse_params=0, str_params=0)
def unicode(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   unicode-function-adb74aaa-a2a5-4dde-aff6-966e4e81f16f
    if not text:
        return VALUE_ERROR
    return ord(text[0])


@excel_helper(cse_params=0, str_params=0)
def upper(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   upper-function-c11f29b3-d1a3-4537-8df6-04d0049963d6
    return text.upper()


@excel_helper(cse_params=0)
def value(text):
    # Excel reference: https://support.microsoft.com/en-us/office/
    #   VALUE-function-257D0108-07DC-437D-AE1C-BC2D3953D8C2
    if isinstance(text, bool):
        return VALUE_ERROR
    if text is None:
        return 0
    if isinstance(text, str) and is_python_only_number(text):
        return VALUE_ERROR
    try:
        return float(text)
    except ValueError:
        pass
    result = number_text_to_float(text)
    if result is None and isinstance(text, str):
        fraction = RE_FRACTION.fullmatch(text)
        if fraction:
            # a whole number and a fraction, not a date: '-1 1/4' is -1.25
            result = _fraction_to_float(*fraction.groups())
        else:
            result = _date_time_text_to_serial(text)
    return VALUE_ERROR if result is None else result


RE_FRACTION = re.compile(r'\s*(-?)(\d+) +(\d+)/(\d+)\s*')


def _fraction_to_float(sign, whole, numerator, denominator):
    if int(denominator) == 0:
        return None
    result = int(whole) + int(numerator) / int(denominator)
    return -result if sign else result


def _date_time_text_to_serial(text):
    """Serial number of a date and/or time text, as VALUE() reads it

    e.g. '2024-03-05' is 45356, '12:00' is 0.5 and '2024-03-05 18:00'
    is 45356.75. Anything else is None"""
    text = text.strip()
    if ':' in text:
        date_text, _, time_text = text.rpartition(' ')
        if date_text and ':' not in time_text:
            # the time has an AM/PM marker after a blank: '1/2/2024 6:00 PM'
            date_text, _, time_part = date_text.rpartition(' ')
            time_text = f'{time_part} {time_text}'
        time = timevalue(time_text)
        if isinstance(time, str):
            return None
        if not date_text:
            return time
        date = _date_text_to_serial(date_text)
        return None if date is None else date + time
    return _date_text_to_serial(text)


def _date_text_to_serial(text):
    if not re.search(r'[-/]', text):
        # dates have a - or / in them
        return None
    date = datevalue(text)
    return None if isinstance(date, str) else date


# Older mappings for excel functions that match Python built-in and keywords
x_len = len_
