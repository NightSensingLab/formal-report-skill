"""
LaTeX -> Presentation MathML -> Word OMML (<m:oMath>) converter.

Uses `latex2mathml` if installed, otherwise uses a clean built-in recursive-descent
LaTeX math parser producing Presentation MathML, then transforms MathML into native
Microsoft Word OMML via Office's built-in MML2OMML.XSL stylesheet.
"""

from __future__ import annotations

import os
import re
from pathlib import Path
from typing import List, Optional, Tuple
from lxml import etree

MATHML_NS = "http://www.w3.org/1998/Math/MathML"
OMML_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# Candidate paths for Microsoft Office's MML2OMML.XSL (Windows & macOS)
_XSL_CANDIDATES = [
    r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL",
    r"C:\Program Files (x86)\Microsoft Office\root\Office16\MML2OMML.XSL",
    r"C:\Program Files\Microsoft Office\Office16\MML2OMML.XSL",
    r"C:\Program Files (x86)\Microsoft Office\Office16\MML2OMML.XSL",
    r"C:\Program Files\Microsoft Office\root\Office15\MML2OMML.XSL",
    "/Applications/Microsoft Word.app/Contents/Resources/MML2OMML.XSL",
]

_CACHED_XSLT: Optional[etree.XSLT] = None


def find_mml2omml_xsl() -> Optional[Path]:
    env_path = os.environ.get("MML2OMML_XSL")
    if env_path and Path(env_path).is_file():
        return Path(env_path)
    for candidate in _XSL_CANDIDATES:
        p = Path(candidate)
        if p.is_file():
            return p
    return None


def _get_xslt() -> Optional[etree.XSLT]:
    global _CACHED_XSLT
    if _CACHED_XSLT is not None:
        return _CACHED_XSLT
    xsl_path = find_mml2omml_xsl()
    if xsl_path is None:
        return None
    xsl_doc = etree.parse(str(xsl_path))
    _CACHED_XSLT = etree.XSLT(xsl_doc)
    return _CACHED_XSLT


# ---------------------------------------------------------------------------
# Built-in LaTeX -> Presentation MathML parser
# ---------------------------------------------------------------------------

GREEK_LOWER = {
    "alpha": "\u03b1", "beta": "\u03b2", "gamma": "\u03b3", "delta": "\u03b4",
    "epsilon": "\u03f5", "varepsilon": "\u03b5", "zeta": "\u03b6", "eta": "\u03b7",
    "theta": "\u03b8", "vartheta": "\u03d1", "iota": "\u03b9", "kappa": "\u03ba",
    "lambda": "\u03bb", "mu": "\u03bc", "nu": "\u03bd", "xi": "\u03be",
    "pi": "\u03c0", "varpi": "\u03d6", "rho": "\u03c1", "varrho": "\u03f1",
    "sigma": "\u03c3", "varsigma": "\u03c2", "tau": "\u03c4", "upsilon": "\u03c5",
    "phi": "\u03d5", "varphi": "\u03c6", "chi": "\u03c7", "psi": "\u03c8",
    "omega": "\u03c9",
}

GREEK_UPPER = {
    "Gamma": "\u0393", "Delta": "\u0394", "Theta": "\u0398", "Lambda": "\u039b",
    "Xi": "\u039e", "Pi": "\u03a0", "Sigma": "\u03a3", "Upsilon": "\u03a5",
    "Phi": "\u03a6", "Psi": "\u03a8", "Omega": "\u03a9",
}

SYMBOLS_MI = {
    "infty": "\u221e",
    "partial": "\u2202",
    "nabla": "\u2207",
    "hbar": "\u210f",
    "ell": "\u2113",
    "Re": "\u211c",
    "Im": "\u2111",
    "emptyset": "\u2205",
    "varnothing": "\u2205",
}

OPERATORS = {
    "times": "\u00d7", "cdot": "\u22c5", "div": "\u00f7", "pm": "\u00b1", "mp": "\u2213",
    "leq": "\u2264", "le": "\u2264", "geq": "\u2265", "ge": "\u2265",
    "neq": "\u2260", "ne": "\u2260", "approx": "\u2248", "equiv": "\u2261", "sim": "\u223c",
    "propto": "\u221d", "ll": "\u226a", "gg": "\u226b",
    "in": "\u2208", "notin": "\u2209", "subset": "\u2282", "subseteq": "\u2286",
    "supset": "\u2283", "supseteq": "\u2287", "cup": "\u222a", "cap": "\u2229",
    "forall": "\u2200", "exists": "\u2203", "neg": "\u00ac", "land": "\u2227", "lor": "\u2228",
    "to": "\u2192", "rightarrow": "\u2192", "leftarrow": "\u2190", "leftrightarrow": "\u2194",
    "Rightarrow": "\u21d2", "Leftarrow": "\u21d0", "Leftrightarrow": "\u21d4",
    "mapsto": "\u21a6", "iff": "\u27fa",
    "circ": "\u2218", "oplus": "\u2295", "otimes": "\u2297", "perp": "\u22a5", "parallel": "\u2225",
    "angle": "\u2220", "degree": "\u00b0", "prime": "\u2032",
    "cdots": "\u22ef", "ldots": "\u2026", "dots": "\u2026", "vdots": "\u22ee", "ddots": "\u22f1",
    "mid": "|", "colon": ":",
}

BIG_OPERATORS = {
    "sum": "\u2211",
    "prod": "\u220f",
    "coprod": "\u2210",
    "int": "\u222b",
    "iint": "\u222c",
    "iiint": "\u222d",
    "oint": "\u222e",
    "bigcup": "\u22c3",
    "bigcap": "\u22c2",
    "bigoplus": "\u2295",
    "bigotimes": "\u2297",
}

FUNCTIONS = {
    "sin", "cos", "tan", "cot", "sec", "csc",
    "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh",
    "log", "ln", "lg", "exp", "lim", "limsup", "liminf",
    "max", "min", "sup", "inf", "arg", "det", "dim", "ker",
    "deg", "gcd", "Pr", "mod", "rank", "tr", "diag", "var", "cov", "sgn",
}

ACCENTS = {
    "hat": "\u005e",
    "widehat": "\u005e",
    "bar": "\u00af",
    "overline": "\u00af",
    "tilde": "\u007e",
    "widetilde": "\u007e",
    "vec": "\u2192",
    "dot": "\u02d9",
    "ddot": "\u00a8",
    "check": "\u02c7",
    "acute": "\u00b4",
    "grave": "\u0060",
}

DELIM_MAP = {
    "(": "(", ")": ")", "[": "[", "]": "]", "|": "|", ".": "",
    "{": "{", "}": "}",
    "\\{": "{", "\\}": "}",
    "\\|": "\u2016", "\\vert": "|", "\\Vert": "\u2016",
    "\\langle": "\u27e8", "\\rangle": "\u27e9",
    "\\lfloor": "\u230a", "\\rfloor": "\u230b",
    "\\lceil": "\u2308", "\\rceil": "\u2309",
}

SPACES = {
    ",": "\u2009", ";": "\u2005", ":": "\u2005", "!": "",
    "quad": "\u2001", "qquad": "\u2001\u2001", " ": "\u00a0",
}

TOKEN_RE = re.compile(
    r"""
    (?P<cmd>\\[a-zA-Z]+|\\[^a-zA-Z\s])
    | (?P<num>\d+(?:\.\d+)?)
    | (?P<ws>\s+)
    | (?P<char>.)
    """,
    re.VERBOSE,
)


def _m(tag: str, text: Optional[str] = None, **attrib: str) -> etree._Element:
    el = etree.Element(f"{{{MATHML_NS}}}{tag}", **attrib)
    if text is not None:
        el.text = text
    return el


def _tokenize(latex: str) -> List[Tuple[str, str]]:
    tokens: List[Tuple[str, str]] = []
    for m in TOKEN_RE.finditer(latex.strip()):
        kind = m.lastgroup
        val = m.group()
        if kind == "ws":
            continue
        tokens.append((kind, val))
    return tokens


class _LatexParser:
    def __init__(self, tokens: List[Tuple[str, str]]):
        self.tokens = tokens
        self.pos = 0

    def peek(self) -> Optional[Tuple[str, str]]:
        return self.tokens[self.pos] if self.pos < len(self.tokens) else None

    def next(self) -> Tuple[str, str]:
        tok = self.tokens[self.pos]
        self.pos += 1
        return tok

    def parse_sequence(self, stop_tokens: Tuple[str, ...] = ()) -> etree._Element:
        items: List[etree._Element] = []
        while self.pos < len(self.tokens):
            kind, val = self.tokens[self.pos]
            if val in stop_tokens:
                break
            if kind == "cmd" and val in ("\\right", "\\end"):
                break
            items.append(self.parse_atom_with_scripts())
        if len(items) == 1:
            return items[0]
        row = _m("mrow")
        for it in items:
            row.append(it)
        return row

    def parse_group(self) -> etree._Element:
        tok = self.peek()
        if tok is None:
            return _m("mrow")
        if tok == ("char", "{"):
            self.next()
            inner = self.parse_sequence(stop_tokens=("}",))
            if self.peek() == ("char", "}"):
                self.next()
            return inner
        return self.parse_atom()

    def parse_raw_text_group(self) -> str:
        tok = self.peek()
        if tok is None:
            return ""
        if tok != ("char", "{"):
            return self.next()[1]
        self.next()  # consume '{'
        depth = 1
        parts: List[str] = []
        while self.pos < len(self.tokens) and depth > 0:
            kind, val = self.next()
            if val == "{":
                depth += 1
                parts.append(val)
            elif val == "}":
                depth -= 1
                if depth > 0:
                    parts.append(val)
            elif kind == "cmd" and val == "\\ ":
                parts.append(" ")
            elif kind == "cmd" and val in ("\\_", "\\%", "\\&", "\\#", "\\$", "\\{", "\\}"):
                parts.append(val[1:])
            else:
                parts.append(val)
        return "".join(parts)

    def parse_atom_with_scripts(self) -> etree._Element:
        base = self.parse_atom()
        sub: Optional[etree._Element] = None
        sup: Optional[etree._Element] = None
        is_big_op = (
            base.tag == f"{{{MATHML_NS}}}mo"
            and (base.text or "") in set(BIG_OPERATORS.values()) | {"lim", "max", "min", "sup", "inf"}
        )

        # Handle optional \limits / \nolimits
        force_underover: Optional[bool] = None
        while self.peek() is not None:
            kind, val = self.peek()
            if kind == "cmd" and val == "\\limits":
                self.next()
                force_underover = True
            elif kind == "cmd" and val == "\\nolimits":
                self.next()
                force_underover = False
            elif val == "_" and sub is None:
                self.next()
                sub = self.parse_group()
            elif val == "^" and sup is None:
                self.next()
                sup = self.parse_group()
            elif val == "'":
                self.next()
                primes = "\u2032"
                while self.peek() == ("char", "'"):
                    self.next()
                    primes += "\u2032"
                p_el = _m("mo", primes)
                if sup is None:
                    sup = p_el
                else:
                    row = _m("mrow")
                    row.append(sup)
                    row.append(p_el)
                    sup = row
            else:
                break

        use_underover = force_underover if force_underover is not None else (
            is_big_op and (base.text not in ("\u222b", "\u222c", "\u222d", "\u222e"))
        )

        if sub is not None and sup is not None:
            el = _m("munderover" if use_underover else "msubsup")
            el.extend([base, sub, sup])
            return el
        if sub is not None:
            el = _m("munder" if use_underover else "msub")
            el.extend([base, sub])
            return el
        if sup is not None:
            el = _m("mover" if use_underover else "msup")
            el.extend([base, sup])
            return el
        return base

    def parse_atom(self) -> etree._Element:
        tok = self.peek()
        if tok is None:
            return _m("mrow")
        kind, val = self.next()

        if kind == "num":
            return _m("mn", val)

        if kind == "char":
            if val == "{":
                inner = self.parse_sequence(stop_tokens=("}",))
                if self.peek() == ("char", "}"):
                    self.next()
                return inner
            if val in "+-=<>*/!,;:()[]|":
                return _m("mo", val)
            return _m("mi", val)

        # Command token
        cmd = val[1:]

        if cmd in ("frac", "dfrac", "tfrac"):
            num = self.parse_group()
            den = self.parse_group()
            el = _m("mfrac")
            el.extend([num, den])
            return el

        if cmd == "sqrt":
            # Optional [n]
            if self.peek() == ("char", "["):
                self.next()
                idx = self.parse_sequence(stop_tokens=("]",))
                if self.peek() == ("char", "]"):
                    self.next()
                rad = self.parse_group()
                el = _m("mroot")
                el.extend([rad, idx])
                return el
            rad = self.parse_group()
            el = _m("msqrt")
            el.append(rad)
            return el

        if cmd in ACCENTS:
            body = self.parse_group()
            el = _m("mover", accent="true")
            el.extend([body, _m("mo", ACCENTS[cmd])])
            return el

        if cmd == "underline":
            body = self.parse_group()
            el = _m("munder", accentunder="true")
            el.extend([body, _m("mo", "\u005f")])
            return el

        if cmd in ("text", "textrm", "mbox"):
            txt = self.parse_raw_text_group()
            return _m("mtext", txt)

        if cmd in ("mathrm", "operatorname"):
            inner = self.parse_group()
            _apply_variant(inner, "normal")
            return inner

        if cmd in ("mathbf", "boldsymbol", "bm"):
            inner = self.parse_group()
            _apply_variant(inner, "bold")
            return inner

        if cmd == "mathit":
            inner = self.parse_group()
            _apply_variant(inner, "italic")
            return inner

        if cmd == "mathbb":
            inner = self.parse_group()
            _apply_variant(inner, "double-struck")
            return inner

        if cmd == "mathcal":
            inner = self.parse_group()
            _apply_variant(inner, "script")
            return inner

        if cmd == "left":
            ldelim = self._read_delimiter()
            body = self.parse_sequence()
            rdelim = ""
            if self.peek() == ("cmd", "\\right"):
                self.next()
                rdelim = self._read_delimiter()
            row = _m("mrow")
            if ldelim:
                row.append(_m("mo", ldelim, stretchy="true", fence="true"))
            row.append(body)
            if rdelim:
                row.append(_m("mo", rdelim, stretchy="true", fence="true"))
            return row

        if cmd == "begin":
            env = self.parse_raw_text_group().strip()
            return self._parse_environment(env)

        if cmd in GREEK_LOWER:
            return _m("mi", GREEK_LOWER[cmd])
        if cmd in GREEK_UPPER:
            return _m("mi", GREEK_UPPER[cmd], mathvariant="normal")
        if cmd in SYMBOLS_MI:
            return _m("mi", SYMBOLS_MI[cmd])
        if cmd in BIG_OPERATORS:
            return _m("mo", BIG_OPERATORS[cmd], largeop="true", movablelimits="true")
        if cmd in OPERATORS:
            return _m("mo", OPERATORS[cmd])
        if cmd in FUNCTIONS:
            return _m("mo", cmd, mathvariant="normal")
        if cmd in SPACES:
            return _m("mtext", SPACES[cmd]) if SPACES[cmd] else _m("mrow")
        if cmd in ("{", "}", "%", "&", "#", "$", "_"):
            return _m("mo", cmd) if cmd in ("{", "}") else _m("mtext", cmd)
        if cmd in ("displaystyle", "textstyle", "scriptstyle", "nonumber", "notag"):
            return _m("mrow")

        # Fallback: emit literal text so nothing crashes
        return _m("mi", cmd)

    def _read_delimiter(self) -> str:
        tok = self.peek()
        if tok is None:
            return ""
        _, val = self.next()
        return DELIM_MAP.get(val, val.lstrip("\\"))

    def _parse_environment(self, env: str) -> etree._Element:
        rows: List[List[etree._Element]] = []
        current_row: List[etree._Element] = []
        while self.pos < len(self.tokens):
            tok = self.peek()
            if tok == ("cmd", "\\end"):
                self.next()
                self.parse_raw_text_group()
                break
            cell = self.parse_sequence(stop_tokens=("&", "\\\\"))
            current_row.append(cell)
            nxt = self.peek()
            if nxt == ("char", "&"):
                self.next()
            elif nxt == ("cmd", "\\\\"):
                self.next()
                rows.append(current_row)
                current_row = []
        if current_row:
            rows.append(current_row)

        table = _m("mtable")
        for r in rows:
            mtr = _m("mtr")
            for c in r:
                mtd = _m("mtd")
                mtd.append(c)
                mtr.append(mtd)
            table.append(mtr)

        fence_map = {
            "pmatrix": ("(", ")"),
            "bmatrix": ("[", "]"),
            "Bmatrix": ("{", "}"),
            "vmatrix": ("|", "|"),
            "Vmatrix": ("\u2016", "\u2016"),
            "cases": ("{", ""),
        }
        if env in fence_map:
            l_d, r_d = fence_map[env]
            row = _m("mrow")
            if l_d:
                row.append(_m("mo", l_d, stretchy="true", fence="true"))
            row.append(table)
            if r_d:
                row.append(_m("mo", r_d, stretchy="true", fence="true"))
            return row
        return table


def _apply_variant(el: etree._Element, variant: str) -> None:
    if el.tag in (f"{{{MATHML_NS}}}mi", f"{{{MATHML_NS}}}mn", f"{{{MATHML_NS}}}mo"):
        el.set("mathvariant", variant)
    for child in el:
        _apply_variant(child, variant)


def latex_to_mathml(latex: str, display: str = "block") -> str:
    """Convert LaTeX math string to Presentation MathML XML string."""
    # Prefer latex2mathml if installed
    try:
        import latex2mathml.converter  # type: ignore
        return latex2mathml.converter.convert(latex, display=display)
    except Exception:
        pass

    tokens = _tokenize(latex)
    parser = _LatexParser(tokens)
    body = parser.parse_sequence()
    math_el = _m("math", display=display)
    math_el.append(body)
    return etree.tostring(math_el, encoding="unicode")


def latex_to_omml(latex: str, display: str = "block") -> Optional[etree._Element]:
    """Convert LaTeX math string into a native Word <m:oMath> lxml element."""
    xslt = _get_xslt()
    if xslt is None:
        return None
    mml_str = latex_to_mathml(latex, display=display)
    mml_tree = etree.fromstring(mml_str.encode("utf-8"))
    omml_tree = xslt(mml_tree)
    root = omml_tree.getroot()
    if root is None:
        return None
    # Ensure Cambria Math + pure black color on math runs
    for r in root.findall(f".//{{{OMML_NS}}}r"):
        rPr = r.find(f"{{{W_NS}}}rPr")
        if rPr is None:
            rPr = etree.Element(f"{{{W_NS}}}rPr")
            r.insert(0, rPr)
        if rPr.find(f"{{{W_NS}}}rFonts") is None:
            rf = etree.SubElement(rPr, f"{{{W_NS}}}rFonts")
            rf.set(f"{{{W_NS}}}ascii", "Cambria Math")
            rf.set(f"{{{W_NS}}}hAnsi", "Cambria Math")
        if rPr.find(f"{{{W_NS}}}color") is None:
            col = etree.SubElement(rPr, f"{{{W_NS}}}color")
            col.set(f"{{{W_NS}}}val", "000000")
    return root
