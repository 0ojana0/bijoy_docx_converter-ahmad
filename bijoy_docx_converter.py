#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Bijoy (SutonnyMJ) -> Unicode converter for Word (.docx) files.
© Ahmad Juhaer (using Claude AI)
"""

import sys
import os
import glob
import re
import subprocess
import importlib

# ---------------------------------------------------------------------------
# 0. Auto-install python-docx if it is not available
# ---------------------------------------------------------------------------

def _ensure_python_docx():
    try:
        import docx  # noqa: F401
        return
    except ImportError:
        pass
    print("python-docx not found - trying to install it automatically ...")
    attempts = [
        [sys.executable, "-m", "pip", "install", "python-docx"],
        [sys.executable, "-m", "pip", "install", "--user", "python-docx"],
        [sys.executable, "-m", "pip", "install", "--break-system-packages",
         "python-docx"],
    ]
    for cmd in attempts:
        try:
            subprocess.check_call(cmd, stdout=subprocess.DEVNULL,
                                  stderr=subprocess.DEVNULL)
            importlib.invalidate_caches()
            import docx  # noqa: F401
            print("python-docx installed OK.")
            return
        except Exception:
            continue
    msg = ("Could not install python-docx automatically.\n"
           "Please run:  pip install python-docx   and try again.")
    try:  # show a popup when double-clicked (no console visible)
        import tkinter as tk
        from tkinter import messagebox
        tk.Tk().withdraw()
        messagebox.showerror("Missing dependency", msg)
    except Exception:
        pass
    sys.exit(msg)


_ensure_python_docx()

from docx import Document                     # noqa: E402
from docx.oxml.ns import qn                   # noqa: E402
from lxml import etree                        # noqa: E402

# ---------------------------------------------------------------------------
# 1. Configuration
# ---------------------------------------------------------------------------

UNICODE_FONT = "Nikosh"        # change to Kalpurush / SolaimanLipi if you prefer

# Fonts treated as Bijoy/ANSI. Anything whose name ends with "MJ" also counts
# (SutonnyMJ, SolaimanMJ, SulekhaMJ, ...). All other fonts are SKIPPED.
BIJOY_FONTS = {"sutonnymj"}
BIJOY_SUFFIX = "mj"

# ---------------------------------------------------------------------------
# 2. Bijoy -> Unicode engine (bundled, zero-dependency)
# ---------------------------------------------------------------------------

def mb_substr(s, start, length=None, encoding="UTF-8"):
    if length is None:
        return s[start:]
    return s[start:start + length]


preConversionMap = {
    ' +': ' ',
    'yy': 'y',
    'vv': 'v',
    '\u00ad\u00ad': '\u00ad',
    'y&': 'y',
    '\u201e&': '\u201e',
    '\u2021u': 'u\u2021',
    'wu': 'uw',
    ' ,': ',',
    ' \\|': '\\|',
    '\\\\ ': '',
    ' \\\\': '',
    '\\\\': '',
    '\n +': '\n',
    ' +\n': '\n',
    '\n\n\n\n\n': '\n\n',
    '\n\n\n\n': '\n\n',
    '\n\n\n': '\n\n'
}

conversionMap = {
    # Vowels
    'Av': 'আ', 'A': 'অ', 'B': 'ই', 'C': 'ঈ', 'D': 'উ', 'E': 'ঊ',
    'F': 'ঋ', 'G': 'এ', 'H': 'ঐ', 'I': 'ও', 'J': 'ঔ',
    # Consonants
    'K': 'ক', 'L': 'খ', 'M': 'গ', 'N': 'ঘ', 'O': 'ঙ', 'P': 'চ',
    'Q': 'ছ', 'R': 'জ', 'S': 'ঝ', 'T': 'ঞ', 'U': 'ট', 'V': 'ঠ',
    'W': 'ড', 'X': 'ঢ', 'Y': 'ণ', 'Z': 'ত', '_': 'থ', '`': 'দ',
    'a': 'ধ', 'b': 'ন', 'c': 'প', 'd': 'ফ', 'e': 'ব', 'f': 'ভ',
    'g': 'ম', 'h': 'য', 'i': 'র', 'j': 'ল', 'k': 'শ', 'l': 'ষ',
    'm': 'স', 'n': 'হ', 'o': '\u09DC', 'p': '\u09DD', 'q': '\u09DF', 'r': 'ৎ',
    's': 'ং', 't': 'ঃ', 'u': 'ঁ',
    # Numbers
    '0': '০', '1': '১', '2': '২', '3': '৩', '4': '৪',
    '5': '৫', '6': '৬', '7': '৭', '8': '৮', '9': '৯',
    # Kars
    '\u2022': 'ঙ্',
    'v': 'া', 'w': 'ি', 'x': 'ী', 'y': 'ু', 'z': 'ু',
    '\u201c': 'ু', '\u2013': 'ু',
    '~': 'ূ', '\u0192': 'ূ', '\u201a': 'ূ',
    '\u201e\u201e': 'ৃ', '\u201e': 'ৃ', '\u2026': 'ৃ',
    '\u2020': 'ে', '\u2021': 'ে',
    '\u02c6': 'ৈ', '\u2030': 'ৈ',
    '\u0160': 'ৗ',
    '\\|': '।',
    '\\&': '্\u200c',
    # Jukto Okkhor (conjunct glyphs)
    '\\^': '্ব',
    '\u2018': '্তু', '\u2019': '্থ',
    '\u2039': '্ক', '\u0152': '্ক্র',
    '\u201d': 'চ্', '\u2014': '্ত',
    '\u02dc': 'দ্', '\u2122': 'দ্',
    '\u0161': 'ন্', '\u203a': 'ন্',
    '\u0153': '্ন', '\u0178': '্ব',
    '\u00a1': '্ব', '\u00a2': '্ভ', '\u00a3': '্ভ্র',
    '\u00a4': 'ম্', '\u00a5': '্ম', '\u00a6': '্ব', '\u00a7': '্ম',
    '\u00a8': '্য', '\u00a9': 'র্', '\u00aa': '্র', '\u00ab': '্র',
    '\u00ac': '্ল', '\u00ad': '্ল', '\u00ae': 'ষ্', '\u00af': 'স্',
    '\u00b0': 'ক্ক', '\u00b1': 'ক্ট', '\u00b2': 'ক্ষ্ণ', '\u00b3': 'ক্ত',
    '\u00b4': 'ক্ম', '\u00b5': 'ক্র', '\u00b6': 'ক্ষ', '\u00b7': 'ক্স',
    '\u00b8': 'গু', '\u00b9': 'জ্ঞ', '\u00ba': 'গ্দ', '\u00bb': 'গ্ধ',
    '\u00bc': 'ঙ্ক', '\u00bd': 'ঙ্গ', '\u00be': 'জ্জ', '\u00bf': '্ত্র',
    '\u00c0': 'জ্ঝ', '\u00c1': 'জ্ঞ', '\u00c2': 'ঞ্চ', '\u00c3': 'ঞ্ছ',
    '\u00c4': 'ঞ্জ', '\u00c5': 'ঞ্ঝ', '\u00c6': 'ট্ট', '\u00c7': 'ড্ড',
    '\u00c8': 'ণ্ট', '\u00c9': 'ণ্ঠ', '\u00ca': 'ণ্ড', '\u00cb': 'ত্ত',
    '\u00cc': 'ত্থ',
    '\u00cd': 'ত',   # always follows an explicit halant glyph (ন্/স্)
    '\u00ce': 'ত্র', '\u00cf': 'দ্দ',
    '\u00d0': '-', '\u00d1': '-',
    '\u00d2': '"', '\u00d3': '"', '\u00d4': "'", '\u00d5': "'",
    '\u00d6': '্র', '\u00d7': 'দ্ধ', '\u00d8': 'দ্ব', '\u00d9': 'দ্ম',
    '\u00da': 'ন্ঠ', '\u00db': 'ন্ড', '\u00dc': 'ন্ধ', '\u00dd': 'ন্স',
    '\u00de': 'প্ট', '\u00df': 'প্ত', '\u00e0': 'প্প', '\u00e1': 'প্স',
    '\u00e2': 'ব্জ', '\u00e3': 'ব্দ', '\u00e4': 'ব্ধ', '\u00e5': 'ভ্র',
    '\u00e6': 'ু',   # post-র form of u-kar (গুরু/শুরু...)
    '\u00e7': 'ম্ফ', '\u00e8': '্ন', '\u00e9': 'ল্ক', '\u00ea': 'ল্গ',
    '\u00eb': 'ল্ট', '\u00ec': 'ল্ড', '\u00ed': 'ল্প', '\u00ee': 'ল্ফ',
    '\u00ef': 'শু', '\u00ff': 'ক্ষ',
    '\u00f0': 'শ্চ', '\u00f1': 'শ্ছ', '\u00f2': 'ষ্ণ', '\u00f3': 'ষ্ট',
    '\u00f4': 'ষ্ঠ', '\u00f5': 'ষ্ফ', '\u00f6': 'স্খ', '\u00f7': 'স্ট',
    '\u00f8': '্ল', '\u00f9': 'স্ফ', '\u00fa': '্প', '\u00fb': 'হু',
    '\u00fc': 'হৃ', '\u00fd': 'হ্ন', '\u00fe': 'হ্ম'
}

proConversionMap = {'্্': '্'}

postConversionMap = {
    '\uf0b7': '\u2022',
    '\uf065': '\u2022',
    '০ঃ': '০:', '১ঃ': '১:', '২ঃ': '২:', '৩ঃ': '৩:', '৪ঃ': '৪:',
    '৫ঃ': '৫:', '৬ঃ': '৬:', '৭ঃ': '৭:', '৮ঃ': '৮:', '৯ঃ': '৯:',
    ' ঃ': ' :', '\nঃ': '\n:', ']ঃ': ']:', '\\[ঃ': '\\[:',
    '  ': ' ',
    'অা': 'আ',
    '্\u200c্\u200c': '্\u200c'
}


def IsBanglaDigit(c):
    return '০' <= c <= '৯'


def IsBanglaPreKar(c):
    return c in ('ি', 'ৈ', 'ে')


def IsBanglaPostKar(c):
    return c in ('া', 'ো', 'ৌ', 'ৗ', 'ু', 'ূ', 'ী', 'ৃ')


def IsBanglaKar(c):
    return IsBanglaPreKar(c) or IsBanglaPostKar(c)


def IsBanglaBanjonborno(c):
    return c in (
        'ক', 'খ', 'গ', 'ঘ', 'ঙ', 'চ', 'ছ', 'জ', 'ঝ', 'ঞ', 'ট', 'ঠ', 'ড',
        'ঢ', 'ণ', 'ত', 'থ', 'দ', 'ধ', 'ন', 'প', 'ফ', 'ব', 'ভ', 'ম', 'য',
        'র', 'ল', 'শ', 'ষ', 'স', 'হ', '\u09DC', '\u09DD', '\u09DF', 'ৎ', 'ং', 'ঃ', 'ঁ')


def IsBanglaSoroborno(c):
    return c in ('অ', 'আ', 'ই', 'ঈ', 'উ', 'ঊ', 'ঋ', 'ঌ', 'এ', 'ঐ', 'ও', 'ঔ')


def IsBanglaNukta(c):
    return c == 'ঁ'


def IsBanglaHalant(c):
    return c == '্'


def IsSpace(c):
    return c in (' ', '\t', '\n', '\r')


def _at(s, i):
    if 0 <= i < len(s):
        return s[i]
    return ''


def _move_reph(s):
    """Move a Bangla reph (র + halant, appended after its base cluster by
    Bijoy) to the start of the cluster it belongs to."""
    out = []
    i = 0
    n = len(s)
    while i < n:
        if s[i] == 'র' and _at(s, i + 1) == '্' and _at(s, i - 1) != '্':
            j = 1
            while True:
                left = i - j
                if left < 0:
                    break
                if IsBanglaBanjonborno(_at(s, left)) and _at(s, left - 1) == '্':
                    j += 2
                elif j == 1 and IsBanglaKar(_at(s, left)):
                    j += 1
                else:
                    break
            if j >= 1 and (i - j) >= 0 and IsBanglaBanjonborno(_at(s, i - j)):
                pop_count = j
                cluster = ''.join(out[-pop_count:]) if pop_count else ''
                del out[len(out) - pop_count:]
                out.append('র')
                out.append('্')
                out.append(cluster)
                i += 2
                continue
        out.append(s[i])
        i += 1
    return ''.join(out)


def _swap_halant_after_kar(s):
    """Vowel-kar/Nukta + Halant + Consonant -> Halant + Consonant + Vowel-kar."""
    out = list(s)
    i = 1
    while i < len(out) - 1:
        if out[i] == '্' and (IsBanglaKar(out[i - 1]) or IsBanglaNukta(out[i - 1])):
            out[i - 1], out[i], out[i + 1] = out[i], out[i + 1], out[i - 1]
            i += 2
            continue
        i += 1
    return ''.join(out)


def _swap_ra_halant_kar(s):
    """RA + Halant + Kar (no halant before RA) -> Kar + RA + Halant."""
    out = list(s)
    i = 1
    while i < len(out) - 1:
        if (out[i] == '্' and out[i - 1] == 'র'
                and (i - 2 < 0 or out[i - 2] != '্')
                and IsBanglaKar(out[i + 1])):
            out[i - 1], out[i], out[i + 1] = out[i + 1], out[i - 1], out[i]
            i += 2
            continue
        i += 1
    return ''.join(out)


def _move_pre_kars(s):
    """Walk pre-kars (ি ৈ ে) past the following consonant cluster so they sit
    in correct Unicode post-consonant order; combine ে+া -> ো, ে+ৗ -> ৌ."""
    out = []
    i = 0
    n = len(s)
    while i < n:
        c = s[i]
        if IsBanglaPreKar(c) and i + 1 < n and not IsSpace(s[i + 1]):
            j = 1
            while (i + j) < n - 1 and IsBanglaBanjonborno(_at(s, i + j)):
                if _at(s, i + j + 1) == '্':
                    j += 2
                else:
                    break
            tail_idx = i + j + 1
            l = 0
            if c == 'ে' and _at(s, tail_idx) == 'া':
                pre_repr = 'ো'
                l = 1
            elif c == 'ে' and _at(s, tail_idx) == 'ৗ':
                pre_repr = 'ৌ'
                l = 1
            else:
                pre_repr = c
            cluster = s[i + 1:i + j + 1]
            out.append(cluster)
            out.append(pre_repr)
            i += j + l + 1
            continue
        out.append(c)
        i += 1
    return ''.join(out)


def _move_nukta_after_kar(s):
    out = list(s)
    i = 0
    while i < len(out) - 1:
        if IsBanglaNukta(out[i]) and IsBanglaPostKar(out[i + 1]):
            out[i], out[i + 1] = out[i + 1], out[i]
            i += 2
            continue
        i += 1
    return ''.join(out)


def reArrangeUnicodeConvertedText(str_):
    str_ = _move_reph(str_)
    str_ = doCharMap(str_, proConversionMap)
    str_ = _swap_halant_after_kar(str_)
    str_ = _swap_ra_halant_kar(str_)
    str_ = _move_pre_kars(str_)
    str_ = _move_nukta_after_kar(str_)
    return str_


def doCharMap(text, charMap):
    for k, v in charMap.items():
        text = re.sub(k, v, text)
    return text


# Patterns we never want to remap as Bijoy: URLs, emails.
_PROTECTED_RE = re.compile(
    r'https?://\S+'
    r'|ftp://\S+'
    r'|www\.[^\s,;()<>"\'\u0980-\u09ff]+'
    r'|[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}'
)

_SENTINEL_BASE = 0xE800  # Private Use Area (above the Symbol-font bullets)


def _protect_ascii_runs(text):
    spans = []

    def stash(m):
        idx = len(spans)
        spans.append(m.group(0))
        return chr(_SENTINEL_BASE + idx)

    masked = _PROTECTED_RE.sub(stash, text)

    def restore(s):
        out = s
        for idx, original in enumerate(spans):
            out = out.replace(chr(_SENTINEL_BASE + idx), original)
        return out

    return masked, restore


def convertBijoyToUnicode(srcString):
    srcString, restore = _protect_ascii_runs(srcString)
    srcString = doCharMap(srcString, preConversionMap)
    srcString = doCharMap(srcString, conversionMap)
    srcString = reArrangeUnicodeConvertedText(srcString)
    srcString = doCharMap(srcString, postConversionMap)
    srcString = restore(srcString)
    return srcString


# ---------------------------------------------------------------------------
# 3. Normalizer - repairs structurally-invalid sequences left after mapping.
#
#    Every rule below only fires on character sequences that CANNOT occur in
#    valid Bangla (a kar never follows a space, a word never begins with
#    ঁ ং ঃ ঙ ঞ ণ ৎ or a hasanta, a hasanta is never followed by a space,
#    two kars never sit on one consonant, ...), so correct words are never
#    touched. Unknown/ambiguous breakage is deliberately left alone for
#    manual fixing.
# ---------------------------------------------------------------------------

_C  = r'\u0995-\u09B9\u09DC-\u09DF'        # consonants ক..হ ড় ঢ় য়
_K  = r'\u09BE-\u09CC\u09D7'               # vowel signs (kars)
_PK = r'\u09BF\u09C7\u09C8'                # pre-base kars: ি ে ৈ
_V  = r'\u0985-\u0994'                     # independent vowels অ..ঔ
_H  = '\u09CD'                             # hasanta
_R  = '\u09B0'                             # র
_SP = r'[ \u00A0]'                         # space / no-break space
_BL = _V + _C + _K + '\u0981\u0982\u0983'  # "any Bangla letter/sign"
_B  = r'\s\u0964,;:!?)\]"\u2019\u201d।'    # word boundary

_CLUSTER = '[' + _C + '](?:' + _H + '[' + _C + '])*'   # consonant cluster

# --- space-repair rules (all target impossible sequences; safe) -------------
# (a) stranded pre-kar: kar + pre-kar + space + cluster
#     'মানুে ষর'->'মানুষের', 'মুি ক্তযুদ্ধ'->'মুক্তিযুদ্ধ', 'আধুি নক'->'আধুনিক'
_rx_strand_prekar = re.compile(
    '([' + _K + '])([' + _PK + '])' + _SP + '+(' + _CLUSTER + ')')
# (b) orphan pre-kar at word start straight before a cluster (run-split
#     leftovers): 'েকৗশল' -> 'কৌশল' -> 'কৌশল' after composition
_rx_orphan_prekar = re.compile(
    '(^|[^\u0980-\u09FF])([' + _PK + '])(' + _CLUSTER + ')')
# (c) dangling reph split off by a space: 'পূণ র্ ' -> 'পূণর্ ' (then rule (m))
_rx_sp_reph = re.compile(
    '([' + _C + '][' + _K + ']?)' + _SP + '+(' + _R + _H + ')(?=[' + _B + ']|$)')
# (d) reph stranded after comma/semicolon: 'আদশ,র্ ' -> 'আদর্শ, '
_rx_punct_reph = re.compile(
    '([' + _C + '])([' + _K + ']?)([,;])' + _R + _H + '(?=[' + _B + ']|$)')
# (e) hasanta + space + consonant/kar/hasanta:
#     'চূড়ান্ ত'->'চূড়ান্ত', 'দস্ িত'->'দস্িত', 'আত্মস্ ্থ'->'আত্মস্থ'
_rx_h_sp = re.compile(_H + _SP + '+([' + _C + _K + _H + '])')
# (f) space + hasanta (also covers " ্য", " ্র"): 'গুরুত ্ব' -> 'গুরুত্ব'
_rx_sp_h = re.compile('([' + _C + _K + '\u0981\u200c])' + _SP + '+' + _H)
# (g) space + kar (" া", " ী", " ু", " ূ", " ৃ", ...): 'বন্ধ ু' -> 'বন্ধু'
_rx_sp_kar = re.compile('([' + _C + _K + '\u0981\u200c])' + _SP + '+([' + _K + '])')
# (h) space + never-word-initial letter (ঙ ঞ ণ ৎ ং ঃ ঁ):
#     'আনষু ঙ্গিক' -> 'আনষুঙ্গিক'
_rx_sp_nwi = re.compile('([' + _BL + '])' + _SP + '+([ঙঞণৎ\u0982\u0983\u0981])')
# (i) space before dari: 'থাকবে ।' -> 'থাকবে।'
_rx_sp_dari = re.compile('([' + _BL + '])' + _SP + '+(\u0964)')

# --- structural rules (from the original normalizer) ------------------------
_rx_dbl_h     = re.compile(_H + _H + '+')
_rx_h_kar_c   = re.compile(_H + '([' + _K + '])([' + _C + '])')
_rx_dbl_kar   = re.compile('([' + _K + '])([' + _K + '])([' + _C + '])')
_rx_h_kar_end = re.compile(_H + '([' + _K + '])(?=[' + _B + ']|$)')
_rx_end_reph  = re.compile(
    '([' + _C + '])([' + _K + ']?)' + _R + _H + '(?=[' + _B + ']|$)')


def _compose(t):
    """Canonical compositions the reorder rules can expose."""
    t = t.replace('\u09C7\u09BE', '\u09CB')   # ে + া -> ো
    t = t.replace('\u09C7\u09D7', '\u09CC')   # ে + ৗ -> ৌ
    return t


def normalize(t):
    # 1. space repair - join words the source split at impossible positions
    t = _rx_strand_prekar.sub(lambda m: m.group(1) + m.group(3) + m.group(2), t)
    t = _rx_orphan_prekar.sub(lambda m: m.group(1) + m.group(3) + m.group(2), t)
    t = _compose(t)
    t = _rx_sp_reph.sub(lambda m: m.group(1) + m.group(2), t)
    t = _rx_punct_reph.sub(
        lambda m: _R + _H + m.group(1) + m.group(2) + m.group(3), t)
    # relocate any word-final reph NOW, before the hasanta-space rule below
    # could glue its trailing '্' onto the next word ('পূণর্ অ' -> 'পূর্ণ অ')
    t = _rx_end_reph.sub(lambda m: _R + _H + m.group(1) + m.group(2), t)
    t = _rx_h_sp.sub(lambda m: _H + m.group(1), t)
    t = _rx_sp_h.sub(lambda m: m.group(1) + _H, t)
    t = _rx_sp_kar.sub(lambda m: m.group(1) + m.group(2), t)
    t = _rx_sp_nwi.sub(lambda m: m.group(1) + m.group(2), t)
    t = _rx_sp_dari.sub(lambda m: m.group(1) + m.group(2), t)
    # 2. structural repair
    t = _rx_dbl_h.sub(_H, t)                                          # ্্ -> ্
    t = _rx_h_kar_c.sub(lambda m: _H + m.group(2) + m.group(1), t)    # ্কারC -> ্Cকার
    t = _rx_dbl_kar.sub(lambda m: m.group(1) + m.group(3) + m.group(2), t)
    t = _rx_h_kar_end.sub(lambda m: m.group(1), t)                    # ্কার(end) -> কার
    t = _rx_end_reph.sub(lambda m: _R + _H + m.group(1) + m.group(2), t)
    t = _compose(t)
    return t


# ---------------------------------------------------------------------------
# 4. Word-document handling
# ---------------------------------------------------------------------------

def _style_font(style):
    """Walk a style inheritance chain and return the first explicit font."""
    seen = set()
    while style is not None and id(style) not in seen:
        seen.add(id(style))
        try:
            if style.font.name:
                return style.font.name
        except Exception:
            return None
        style = style.base_style
    return None


def effective_font(run, paragraph):
    """Font that actually applies to a run: direct run formatting first, then
    the character style, then the paragraph style chain."""
    f = run.font.name
    if f:
        return f
    try:
        if run.style is not None and run.style.style_id != 'DefaultParagraphFont':
            f = _style_font(run.style)
            if f:
                return f
    except Exception:
        pass
    return _style_font(paragraph.style)


def is_bijoy_font(name):
    if not name:
        return None                       # unknown -> decide from content
    n = name.strip().lower()
    return n in BIJOY_FONTS or n.endswith(BIJOY_SUFFIX)


# Distinctive Bijoy glyphs (non-ASCII conversionMap keys). If the font cannot
# be resolved at all, a run is only converted when it contains at least one of
# these, so plain-English runs are never mangled.
_BIJOY_HINT_RE = re.compile('[' + re.escape(''.join(
    sorted({ch for key in conversionMap for ch in key if ord(ch) > 127})
)) + ']')


def should_convert(run, paragraph):
    if not run.text or not run.text.strip():
        return False
    verdict = is_bijoy_font(effective_font(run, paragraph))
    if verdict is None:
        return bool(_BIJOY_HINT_RE.search(run.text))
    return verdict


_W_T = qn('w:t')
_W_RPR = qn('w:rPr')


def _text_only(run):
    """True when the run contains nothing but text (no tabs, breaks,
    drawings, field chars ...), so it is safe to merge."""
    return all(child.tag in (_W_T, _W_RPR) for child in run._element)


def _rpr_key(run):
    rPr = run._element.find(_W_RPR)
    return etree.tostring(rPr) if rPr is not None else b''


def merge_equal_runs(paragraph):
    """Merge adjacent runs with identical formatting. Word often splits one
    word across several runs (spell-check bookkeeping); converting the pieces
    separately breaks kar/conjunct reordering, so we glue them back first."""
    runs = paragraph.runs
    i = 0
    while i + 1 < len(runs):
        a, b = runs[i], runs[i + 1]
        if _text_only(a) and _text_only(b) and _rpr_key(a) == _rpr_key(b):
            a.text = a.text + b.text
            b._element.getparent().remove(b._element)
            runs = paragraph.runs
            continue
        i += 1


def convert_text(t):
    if not t or not t.strip():
        return t
    try:
        return normalize(convertBijoyToUnicode(t).rstrip('\n'))
    except Exception:
        return t


def set_font(run):
    run.font.name = UNICODE_FONT
    rPr = run._element.get_or_add_rPr()
    rF = rPr.find(qn('w:rFonts'))
    if rF is None:
        rF = rPr.makeelement(qn('w:rFonts'), {})
        rPr.insert(0, rF)
    for a in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:bidi'):
        rF.set(qn(a), UNICODE_FONT)


# seam repair helpers ---------------------------------------------------------
# Word often puts a word's pieces into different runs, sometimes with a
# whitespace-only run in between; per-run conversion cannot see across those
# boundaries, so a few impossible sequences survive right on the seam.
_rx_seam_start = re.compile('^[' + _K + _H + 'ঙঞণৎ\u0982\u0983\u0964]')
_rx_seam_a_end = re.compile('[' + _BL + _H + '\u200c]$')
_rx_seam_cluster = re.compile('^(' + _CLUSTER + ')')
_rx_seam_ck_end = re.compile('([' + _C + '][' + _K + ']?)$')
_rx_seam_kar_reph = re.compile('^([' + _K + '])' + _R + _H + '(?=[' + _B + ']|$)')
_BOUNDARY_CHARS = ' \t\u00A0\u0964,;:!?)]"\u2019\u201d।'


def fix_run_seams(paragraph, converted_ids):
    """Repair broken sequences sitting on a run boundary. Only pairs of
    converted runs are touched; whitespace-only runs between them are treated
    as part of the seam. Every rewrite targets a sequence that cannot occur
    in valid Bangla, so correct text is never altered."""
    runs = paragraph.runs
    idx = [i for i, r in enumerate(runs) if r.text and r.text.strip()]
    for k in range(len(idx) - 1):
        i, j = idx[k], idx[k + 1]
        a, b = runs[i], runs[j]
        if not (id(a._element) in converted_ids and
                id(b._element) in converted_ids):
            continue
        gap = runs[i + 1:j]
        # only bridge gaps made purely of spaces (never tabs/newlines)
        if any(set(g.text or '') - {' ', '\u00A0'} for g in gap):
            continue
        a_t = a.text.rstrip(' \u00A0')
        b_t = b.text.lstrip(' \u00A0')
        if not a_t or not b_t:
            continue
        had_space = (a_t != a.text or b_t != b.text or
                     any(g.text for g in gap))

        def _join(new_a, new_b):
            a.text = new_a
            for g in gap:
                if g.text:
                    g.text = ''
            b.text = new_b

        # 1. letter/hasanta | (space) | kar / hasanta / ঙঞণৎংঃ / দাড়ি
        #    'অভিন'+' '+'্ন' -> 'অভিন্ন',  'শিক্ষ'+' '+'া' -> 'শিক্ষা'
        if had_space and _rx_seam_a_end.search(a_t) and \
                _rx_seam_start.match(b_t):
            _join(a_t, b_t)
            continue
        # 2. hasanta | (space) | consonant:  'আত্মস্'+' '+'থ' -> 'আত্মস্থ'
        if had_space and a_t.endswith(_H) and re.match('[' + _C + ']', b_t):
            _join(a_t, b_t)
            continue
        # 3. orphan pre-kar at the end of run A directly before run B's
        #    consonant cluster: 'ে'+'কৗশল...' -> ''+'কৌশল...'
        #    (only when the pre-kar does NOT follow a consonant, i.e. it
        #    cannot belong to a valid preceding syllable like 'কে'|'ন')
        m = _rx_seam_cluster.match(b_t)
        if (a_t[-1] in 'িেৈ' and m and
                (len(a_t) < 2 or not re.match('[' + _C + ']', a_t[-2]))):
            pk = a_t[-1]
            _join(a_t[:-1], _compose(m.group(1) + pk + b_t[m.end():]))
            continue
        # 4. reph split across the seam: '...চচা' + 'র্, ...' -> '...চ' + 'র্চা, ...'
        ma = _rx_seam_ck_end.search(a_t)
        if (ma and not had_space and b_t.startswith(_R + _H) and
                (len(b_t) == 2 or b_t[2] in _BOUNDARY_CHARS)):
            _join(a_t[:ma.start()], _R + _H + ma.group(1) + b_t[2:])
            continue
        # 5. kar + reph split across the seam:
        #    '...চচ' + 'ার্, ...' -> '...চ' + 'র্চা, ...'
        mb = _rx_seam_kar_reph.match(b_t)
        if (mb and not had_space and re.search('[' + _C + ']$', a_t)):
            _join(a_t[:-1], _R + _H + a_t[-1] + mb.group(1) + b_t[mb.end():])
            continue


def do_paras(paras):
    for p in paras:
        merge_equal_runs(p)
        converted_ids = set()
        for run in p.runs:
            if should_convert(run, p):
                run.text = convert_text(run.text)
                set_font(run)
                converted_ids.add(id(run._element))
        if len(converted_ids) > 1:
            fix_run_seams(p, converted_ids)


def do_tables(tables):
    for tbl in tables:
        for row in tbl.rows:
            for cell in row.cells:
                do_paras(cell.paragraphs)
                do_tables(cell.tables)


def convert_doc(path):
    doc = Document(path)
    do_paras(doc.paragraphs)
    do_tables(doc.tables)
    for s in doc.sections:
        for hf in (s.header, s.footer, s.first_page_header,
                   s.first_page_footer, s.even_page_header,
                   s.even_page_footer):
            try:
                do_paras(hf.paragraphs)
                do_tables(hf.tables)
            except Exception:
                pass
    out = os.path.splitext(path)[0] + "_unicode.docx"
    doc.save(out)
    return out


# ---------------------------------------------------------------------------
# 5. Entry point
# ---------------------------------------------------------------------------

def main():
    files = [f for a in sys.argv[1:] for f in glob.glob(a)]
    if not files:
        import tkinter as tk
        from tkinter import filedialog, messagebox
        tk.Tk().withdraw()
        files = filedialog.askopenfilenames(
            title="Bijoy Word file(s) select korun",
            filetypes=[("Word documents", "*.docx")])
        if not files:
            return
        done, failed = [], []
        for f in files:
            try:
                done.append(os.path.basename(convert_doc(f)))
            except Exception as e:
                failed.append("%s  (%s)" % (os.path.basename(f), e))
        msg = ""
        if done:
            msg += ("Converted:\n\n" + "\n".join(done) +
                    "\n\n(saved next to the original)")
        if failed:
            msg += "\n\nFAILED:\n" + "\n".join(failed)
        messagebox.showinfo("Done", msg)
    else:
        for f in files:
            try:
                print("saved:", convert_doc(f))
            except Exception as e:
                print("FAILED:", f, "-", e)


if __name__ == "__main__":
    main()
