"""Currencies: the ISO 4217 codes with their decimals, how files write them and how a report shows them.

A mark is what a text, cell format or column name says about its currency: a code, or a symbol that several
currencies share ($, kr, ¥, Rs) – then the reader of the notes decides, the server does not guess.
"""
from __future__ import annotations

import re
from typing import Annotated

from pydantic import AfterValidator

_CODES = {
    0: "BIF CLP DJF GNF ISK JPY KMF KRW PYG RWF UGX VND VUV XAF XOF XPF",
    2: """AED AFN ALL AMD AOA ARS AUD AWG AZN BAM BBD BDT BGN BMD BND BOB BRL BSD BTN BWP BYN BZD CAD CDF CHF CNY COP CRC
          CUP CVE CZK DKK DOP DZD EGP ERN ETB EUR FJD FKP GBP GEL GHS GIP GMD GTQ GYD HKD HNL HTG HUF IDR ILS INR IRR JMD
          KES KGS KHR KPW KYD KZT LAK LBP LKR LRD LSL MAD MDL MGA MKD MMK MNT MOP MRU MUR MVR MWK MXN MYR MZN NAD NGN NIO
          NOK NPR NZD PAB PEN PGK PHP PKR PLN QAR RON RSD RUB SAR SBD SCR SDG SEK SGD SHP SLE SOS SRD SSP STN SVC SYP SZL
          THB TJS TMT TOP TRY TTD TWD TZS UAH USD UYU UZS VED VES WST XCD XCG YER ZAR ZMW ZWG""",
    3: "BHD IQD JOD KWD LYD OMR TND",
}  # in use in 2026, plus BGN (until 2025, still in many files)
DECIMALS = {code: n for n, codes in _CODES.items() for code in codes.split()}
SYMBOLS = {  # symbols of exactly one currency; the report shows all others with their code. $ alone is the US dollar
    "EUR": "€", "USD": "$", "GBP": "£", "PLN": "zł", "CZK": "Kč", "HUF": "Ft", "INR": "₹", "TRY": "₺", "RUB": "₽", "UAH": "₴",
    "KRW": "₩", "ILS": "₪", "VND": "₫", "PHP": "₱", "NGN": "₦", "KZT": "₸", "GEL": "₾", "AZN": "₼", "PYG": "₲", "CRC": "₡",
    "GHS": "₵", "THB": "฿", "MNT": "₮", "AMD": "֏", "BDT": "৳"}
SHARED = {  # symbol → currencies that use it, the most common first
    "$": ("USD", "CAD", "AUD", "NZD", "HKD", "SGD", "TWD", "MXN", "ARS", "CLP", "COP", "UYU", "DOP", "CUP", "BSD", "BBD", "BZD",
          "BMD", "BND", "FJD", "GYD", "JMD", "KYD", "LRD", "NAD", "SBD", "SRD", "TTD", "XCD"),
    "kr": ("SEK", "NOK", "DKK", "ISK"), "¥": ("JPY", "CNY"), "Rs": ("INR", "PKR", "LKR", "NPR", "MUR", "SCR")}
# Spellings that hardly mean anything else. All others count in texts only in a column named as an amount (clean.py) and in
# column names only next to an amount or in brackets (util.py): SEK are also seconds, NOK faulty parts, SVC-1001 an article
TRUSTED = {*"EUR USD GBP CHF DKK PLN CZK HUF JPY CNY KRW AUD NZD HKD SGD BRL MXN ZAR TWD THB UAH RUB IDR MYR VND KWD".split(),
           "kr", "kr.", "zł", "Kč", "Rs", "Rs.", "SFr.", "RMB", "円", "元", "원"}
WORDS = {"ALL", "BOB", "COP", "CUP", "GEL", "MAD", "PEN", "SOS", "TOP", "TRY"}  # words: in column names only in brackets
_SPELLINGS = {
    **{code: code for code in DECIMALS}, **{symbol: code for code, symbol in SYMBOLS.items()}, **{s: s for s in SHARED},
    "kr.": "kr", "Kr": "kr", "Kr.": "kr", "Rs.": "Rs", "US$": "USD", "CA$": "CAD", "C$": "CAD", "A$": "AUD", "AU$": "AUD",
    "NZ$": "NZD", "HK$": "HKD", "S$": "SGD", "SG$": "SGD", "NT$": "TWD", "MX$": "MXN", "R$": "BRL", "CN¥": "CNY", "JP¥": "JPY",
    "RMB": "CNY", "Fr": "CHF", "Fr.": "CHF", "SFr.": "CHF", "RM": "MYR", "Rp": "IDR", "TL": "TRY", "lei": "RON", "￥": "¥",
    "円": "JPY", "元": "CNY", "원": "KRW"}
SIGNS = "".join(s for s in _SPELLINGS if not s[0].isalpha())
ENGLISH = re.compile(r"[-(]*((US|CA?|AU?|NZ|HK|SG?|NT|MX)?\$|[£¥￥₹₩₪₱₦฿])")  # in front: $1,234 – but USD 1.234 is common in German
_TOKEN = re.compile(rf"[^\W\d_]+[$¥.]?|[{SIGNS}]")  # looked up afterwards: a pattern of 200 spellings took minutes
_UNITS = {"k", "K", "T", "Tsd", "m", "M", "Mio", "mn", "bn", "Mrd"}  # Revenue k$
# Language of a cell format like [$kr-41D] or [$$-en-CA]: tells the currencies of a shared symbol apart
_LANGUAGES = {"USD": "409 en-us", "CAD": "1009 c0c en-ca fr-ca", "AUD": "c09 en-au", "NZD": "1409 en-nz", "HKD": "c04 3c09 zh-hk en-hk",
              "SGD": "1004 4809 zh-sg en-sg", "TWD": "404 zh-tw", "MXN": "80a es-mx", "ARS": "2c0a es-ar", "CLP": "340a es-cl",
              "COP": "240a es-co", "SEK": "41d sv-se", "NOK": "414 814 nb-no nn-no", "DKK": "406 da-dk", "ISK": "40f is-is",
              "JPY": "411 ja-jp", "CNY": "804 zh-cn", "INR": "4009 439 en-in hi-in", "PKR": "420 ur-pk"}
_BY_LANGUAGE = {language: code for code, languages in _LANGUAGES.items() for language in languages.split()}
_BRACKET = re.compile(r"\[\$([^\]-]*)(?:-([^\]]*))?\]")  # [$€-407] → €, but [$-409] is only the language of a date


def _known(code: str) -> str:
    if code not in DECIMALS:
        raise ValueError(f"'{code[:10]}' is not a currency code in use (ISO 4217, like EUR, USD or CHF)")
    return code


Currency = Annotated[str, AfterValidator(_known)]


def _split(token: str) -> list[str]:
    """Currencies in a token: 'CHF' of 'CHF.', both of 'USD$', '$' of 'k$', nothing of 'X$'."""
    if token in _SPELLINGS:
        return [token]
    head, last = token[:-1], token[-1]
    found = [head] if head in _SPELLINGS else []
    return [*found, last] if last in "$¥" and (found or head in _UNITS) else found


def spellings(text: str) -> list[str]:
    """All currencies in a text, as they are written there."""
    return [s for token in _TOKEN.findall(text) for s in _split(token)]


def without(text: str) -> str:
    """Text without its currencies."""
    def rest(m: re.Match) -> str:
        token = m[0]
        for s in _split(token):
            token = token.replace(s, "", 1)
        return token
    return _TOKEN.sub(rest, text)


def marks(found: list[str]) -> set[str]:
    """Marks of the spellings in one text: 'CAD $5' → CAD, '$5' → $."""
    codes = {_SPELLINGS[s] for s in found}
    return {m for m in codes if not codes & set(SHARED.get(m, ()))}


def merged(found: set[str]) -> set[str]:
    """Marks of a whole column: $ next to USD is the same currency; next to another dollar it may not be."""
    return found - {"$"} if "USD" in found else found


def in_format(code: str) -> set[str]:
    """Marks of a cell format: '[$$-409]#,##0.00' → USD, '"$"#,##0.00' → $, '[$kr-41D]' → SEK."""
    def plain(m: re.Match) -> str:
        by_language = _BY_LANGUAGE.get((m[2] or "").lower())
        return f" {by_language} " if by_language in SHARED.get(_SPELLINGS.get(m[1]), ()) else m[1]
    return merged(marks(spellings(_BRACKET.sub(plain, code))))


def fits(mark: str, currency: str) -> bool:
    return currency == mark or currency in SHARED.get(mark, ())


def choices(mark: str) -> str:
    """What a shared symbol leaves open: ' ($ may be USD, CAD, AUD, NZD … – ask the user if unclear)'; otherwise nothing."""
    codes = SHARED.get(mark, ())
    return f" ({mark} may be {', '.join(codes[:4])}{' …' if len(codes) > 4 else ''} – ask the user if unclear)" if codes else ""


def shown(mark: str | None, currency: str) -> tuple[str, int]:
    """(symbol, decimals) for amounts with this mark in their column name, in a report in this currency."""
    code = currency if not mark or fits(mark, currency) else "USD" if mark == "$" else mark
    return SYMBOLS.get(code, code), DECIMALS.get(code, 2)
