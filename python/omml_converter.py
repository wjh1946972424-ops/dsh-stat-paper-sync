"""Lightweight, dependency-free LaTeX -> Word native OMML (m:oMath) converter.

Designed for statistics, econometrics, and empirical research formulas:
subscripts/superscripts, fractions, square roots, sums/integrals/products,
Greek letters, accents (hat/bar/tilde/vec), relations, and grouped delimiters.
"""

from __future__ import annotations

from lxml import etree

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = f"{{{M_NS}}}"
W = f"{{{W_NS}}}"

SYMBOLS: dict[str, str] = {
    # Lowercase Greek
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ",
    "epsilon": "ϵ", "varepsilon": "ε", "zeta": "ζ", "eta": "η",
    "theta": "θ", "vartheta": "ϑ", "iota": "ι", "kappa": "κ",
    "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ",
    "pi": "π", "rho": "ρ", "varrho": "ϱ", "sigma": "σ",
    "tau": "τ", "upsilon": "υ", "phi": "ϕ", "varphi": "φ",
    "chi": "χ", "psi": "ψ", "omega": "ω",
    # Uppercase Greek
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ",
    "Xi": "Ξ", "Pi": "Π", "Sigma": "Σ", "Upsilon": "Υ",
    "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
    # Operators & relations
    "pm": "±", "mp": "∓", "times": "×", "div": "÷", "cdot": "·", "cdots": "⋯",
    "ldots": "…", "dots": "…", "ast": "∗", "star": "⋆", "circ": "∘",
    "le": "≤", "leq": "≤", "ge": "≥", "geq": "≥", "neq": "≠", "ne": "≠",
    "approx": "≈", "equiv": "≡", "sim": "∼", "simeq": "≃", "propto": "∝",
    "in": "∈", "notin": "∉", "subset": "⊂", "subseteq": "⊆", "supset": "⊃",
    "cup": "∪", "cap": "∩", "emptyset": "∅", "forall": "∀", "exists": "∃",
    "to": "→", "rightarrow": "→", "leftarrow": "←", "Rightarrow": "⇒",
    "Leftarrow": "⇐", "leftrightarrow": "↔", "Leftrightarrow": "⇔", "mapsto": "↦",
    "infty": "∞", "partial": "∂", "nabla": "∇", "ell": "ℓ",
    "quad": "  ", "qquad": "    ", ",": " ", ";": " ", "!": "",
}

NARY_OPS: dict[str, str] = {
    "sum": "∑",
    "prod": "∏",
    "int": "∫",
    "iint": "∬",
    "oint": "∮",
    "bigcup": "⋃",
    "bigcap": "⋂",
}

ACCENTS: dict[str, str] = {
    "hat": "\u0302",
    "widehat": "\u0302",
    "bar": "\u0304",
    "overline": "\u0304",
    "tilde": "\u0303",
    "widetilde": "\u0303",
    "vec": "\u20D7",
    "dot": "\u0307",
    "ddot": "\u0308",
}

PLAIN_FUNCS = {
    "sin", "cos", "tan", "log", "ln", "exp", "min", "max", "arg",
    "argmin", "argmax", "lim", "sup", "inf", "det", "tr", "diag",
    "Var", "Cov", "Corr", "Pr", "E", "SE", "AUC", "RMSE", "MAE",
}


def _m(tag: str, **attrs: str) -> etree._Element:
    el = etree.Element(f"{M}{tag}")
    for k, v in attrs.items():
        el.set(f"{M}{k}", v)
    return el


def _run(text: str, *, plain: bool = False, bold: bool = False) -> etree._Element:
    r = _m("r")
    if plain or bold:
        rpr = _m("rPr")
        if plain and bold:
            rpr.append(_m("sty", val="b"))
        elif plain:
            rpr.append(_m("sty", val="p"))
        elif bold:
            rpr.append(_m("sty", val="bi"))
        r.append(rpr)
    wrpr = etree.SubElement(r, f"{W}rPr")
    rfonts = etree.SubElement(wrpr, f"{W}rFonts")
    rfonts.set(f"{W}ascii", "Cambria Math")
    rfonts.set(f"{W}hAnsi", "Cambria Math")
    t = _m("t")
    if text.startswith(" ") or text.endswith(" "):
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    r.append(t)
    return r


def _wrap_e(nodes: list[etree._Element]) -> etree._Element:
    e = _m("e")
    for n in nodes:
        e.append(n)
    return e


class _LatexParser:
    def __init__(self, src: str) -> None:
        s = src.strip()
        if s.startswith("$$") and s.endswith("$$"):
            s = s[2:-2].strip()
        elif s.startswith("$") and s.endswith("$"):
            s = s[1:-1].strip()
        elif s.startswith(r"\[") and s.endswith(r"\]"):
            s = s[2:-2].strip()
        self.s = s
        self.i = 0
        self.n = len(s)

    def _skip_ws(self) -> None:
        while self.i < self.n and self.s[self.i].isspace():
            self.i += 1

    def _peek(self) -> str:
        return self.s[self.i] if self.i < self.n else ""

    def _read_command(self) -> str:
        assert self.s[self.i] == "\\"
        self.i += 1
        if self.i >= self.n:
            return ""
        if not self.s[self.i].isalpha():
            ch = self.s[self.i]
            self.i += 1
            return ch
        start = self.i
        while self.i < self.n and self.s[self.i].isalpha():
            self.i += 1
        return self.s[start:self.i]

    def _read_braced_raw(self) -> str:
        self._skip_ws()
        if self._peek() != "{":
            if self.i < self.n:
                ch = self.s[self.i]
                self.i += 1
                return ch
            return ""
        self.i += 1
        depth = 1
        start = self.i
        while self.i < self.n and depth > 0:
            ch = self.s[self.i]
            if ch == "\\" and self.i + 1 < self.n:
                self.i += 2
                continue
            if ch == "{":
                depth += 1
            elif ch == "}":
                depth -= 1
            self.i += 1
        return self.s[start : self.i - 1]

    def _read_arg(self) -> list[etree._Element]:
        self._skip_ws()
        if self._peek() == "{":
            self.i += 1
            nodes = self.parse_seq(stop_chars="}")
            if self._peek() == "}":
                self.i += 1
            return nodes
        atom = self._parse_atom()
        return [atom] if atom is not None else []

    def _parse_atom(self) -> etree._Element | None:
        self._skip_ws()
        if self.i >= self.n:
            return None
        ch = self.s[self.i]

        if ch == "{":
            self.i += 1
            nodes = self.parse_seq(stop_chars="}")
            if self._peek() == "}":
                self.i += 1
            if len(nodes) == 1:
                return nodes[0]
            # Wrap multi-node group inside a transparent m:e? Return first or box via m:box
            box = _m("box")
            box.append(_wrap_e(nodes))
            return box

        if ch == "\\":
            cmd = self._read_command()
            if cmd == "frac" or cmd == "dfrac" or cmd == "tfrac":
                num = self._read_arg()
                den = self._read_arg()
                f = _m("f")
                num_el = _m("num")
                for n in num:
                    num_el.append(n)
                den_el = _m("den")
                for n in den:
                    den_el.append(n)
                f.append(num_el)
                f.append(den_el)
                return f

            if cmd == "sqrt":
                deg_nodes: list[etree._Element] | None = None
                self._skip_ws()
                if self._peek() == "[":
                    self.i += 1
                    deg_nodes = self.parse_seq(stop_chars="]")
                    if self._peek() == "]":
                        self.i += 1
                body = self._read_arg()
                rad = _m("rad")
                radpr = _m("radPr")
                if deg_nodes is None:
                    radpr.append(_m("degHide", val="1"))
                rad.append(radpr)
                deg = _m("deg")
                if deg_nodes:
                    for n in deg_nodes:
                        deg.append(n)
                rad.append(deg)
                rad.append(_wrap_e(body))
                return rad

            if cmd in NARY_OPS:
                sub_nodes: list[etree._Element] | None = None
                sup_nodes: list[etree._Element] | None = None
                for _ in range(2):
                    self._skip_ws()
                    if self._peek() == "_":
                        self.i += 1
                        sub_nodes = self._read_arg()
                    elif self._peek() == "^":
                        self.i += 1
                        sup_nodes = self._read_arg()
                    else:
                        break
                nary = _m("nary")
                npr = _m("naryPr")
                npr.append(_m("chr", val=NARY_OPS[cmd]))
                npr.append(_m("limLoc", val="undOvr" if cmd in {"sum", "prod"} else "subSup"))
                if sub_nodes is None:
                    npr.append(_m("subHide", val="1"))
                if sup_nodes is None:
                    npr.append(_m("supHide", val="1"))
                nary.append(npr)
                sub = _m("sub")
                for n in (sub_nodes or []):
                    sub.append(n)
                sup = _m("sup")
                for n in (sup_nodes or []):
                    sup.append(n)
                nary.append(sub)
                nary.append(sup)
                nary.append(_m("e"))
                return nary

            if cmd in ACCENTS:
                body = self._read_arg()
                acc = _m("acc")
                apr = _m("accPr")
                apr.append(_m("chr", val=ACCENTS[cmd]))
                acc.append(apr)
                acc.append(_wrap_e(body))
                return acc

            if cmd in {"text", "mathrm", "operatorname", "textrm"}:
                raw = self._read_braced_raw()
                return _run(raw, plain=True)

            if cmd in {"mathbf", "boldsymbol", "bm"}:
                raw = self._read_braced_raw()
                return _run(raw, plain=(cmd == "mathbf"), bold=True)

            if cmd == "left":
                self._skip_ws()
                beg = self.s[self.i] if self.i < self.n else "("
                if beg == "\\" and self.i + 1 < self.n:
                    self.i += 1
                    beg = self.s[self.i]
                self.i += 1
                inner = self.parse_seq(stop_right=True)
                end = ")"
                if self.s[self.i : self.i + 6] == r"\right":
                    self.i += 6
                    self._skip_ws()
                    if self.i < self.n:
                        end = self.s[self.i]
                        if end == "\\" and self.i + 1 < self.n:
                            self.i += 1
                            end = self.s[self.i]
                        self.i += 1
                d = _m("d")
                dpr = _m("dPr")
                if beg != ".":
                    dpr.append(_m("begChr", val=beg))
                else:
                    dpr.append(_m("begChr", val=""))
                if end != ".":
                    dpr.append(_m("endChr", val=end))
                else:
                    dpr.append(_m("endChr", val=""))
                d.append(dpr)
                d.append(_wrap_e(inner))
                return d

            if cmd in SYMBOLS:
                return _run(SYMBOLS[cmd], plain=True)

            if cmd in PLAIN_FUNCS:
                return _run(cmd, plain=True)

            return _run(cmd, plain=True)

        # Numbers or plain ASCII operators
        if ch.isdigit() or ch in "+-=<>(),.[]:|/;!":
            start = self.i
            if ch.isdigit():
                while self.i < self.n and (self.s[self.i].isdigit() or self.s[self.i] == "."):
                    self.i += 1
                return _run(self.s[start:self.i], plain=True)
            self.i += 1
            return _run(ch, plain=True)

        # Single variable letter
        self.i += 1
        return _run(ch, plain=False)

    def parse_seq(self, stop_chars: str = "", stop_right: bool = False) -> list[etree._Element]:
        out: list[etree._Element] = []
        while self.i < self.n:
            self._skip_ws()
            if self.i >= self.n:
                break
            if stop_chars and self.s[self.i] in stop_chars:
                break
            if stop_right and self.s.startswith(r"\right", self.i):
                break
            atom = self._parse_atom()
            if atom is None:
                break

            # Attach trailing subscript / superscript if present
            sub_nodes: list[etree._Element] | None = None
            sup_nodes: list[etree._Element] | None = None
            for _ in range(2):
                self._skip_ws()
                if self.i < self.n and self.s[self.i] == "_":
                    self.i += 1
                    sub_nodes = self._read_arg()
                elif self.i < self.n and self.s[self.i] == "^":
                    self.i += 1
                    sup_nodes = self._read_arg()
                else:
                    break

            if sub_nodes is not None and sup_nodes is not None:
                el = _m("sSubSup")
                el.append(_wrap_e([atom]))
                sub = _m("sub")
                for n in sub_nodes:
                    sub.append(n)
                sup = _m("sup")
                for n in sup_nodes:
                    sup.append(n)
                el.append(sub)
                el.append(sup)
                out.append(el)
            elif sub_nodes is not None:
                el = _m("sSub")
                el.append(_wrap_e([atom]))
                sub = _m("sub")
                for n in sub_nodes:
                    sub.append(n)
                el.append(sub)
                out.append(el)
            elif sup_nodes is not None:
                el = _m("sSup")
                el.append(_wrap_e([atom]))
                sup = _m("sup")
                for n in sup_nodes:
                    sup.append(n)
                el.append(sup)
                out.append(el)
            else:
                out.append(atom)
        return out


def latex_to_omath(latex: str) -> etree._Element:
    """Convert a LaTeX math string into an `<m:oMath>` lxml element."""
    parser = _LatexParser(latex)
    nodes = parser.parse_seq()
    omath = etree.Element(f"{M}oMath", nsmap={"m": M_NS, "w": W_NS})
    for n in nodes:
        omath.append(n)
    return omath
