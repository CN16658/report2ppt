"""Convert a LaTeX expression to native PowerPoint Office Math; CLI writes a test PPTX."""
import argparse
import os
import re
import shutil
import subprocess
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import BadZipFile, ZipFile

from lxml import etree as ET

M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


class ConversionError(ValueError):
    pass


def math_node(name, *children, val=None):
    element = ET.Element(f"{{{M}}}{name}")
    if val is not None:
        element.set(f"{{{M}}}val", val)
    element.extend(children)
    return element


def math_run(text):
    child = math_node("t")
    child.text = text
    return math_node("r", child)


SYMBOLS = dict(zip(
    "alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi omicron pi rho sigma tau upsilon phi chi psi omega".split(),
    "αβγδεζηθικλμνξοπρστυϕχψω"))
SYMBOLS.update(dict(zip("Gamma Delta Theta Lambda Xi Pi Sigma Upsilon Phi Psi Omega".split(), "ΓΔΘΛΞΠΣΥΦΨΩ")))
SYMBOLS.update(dict(varepsilon="ε", vartheta="ϑ", varphi="φ", varrho="ϱ", varpi="ϖ",
                    varsigma="ς", partial="∂", nabla="∇", infty="∞", times="×", cdot="·",
                    le="≤", leq="≤", ge="≥", geq="≥", neq="≠", pm="±", approx="≈",
                    equiv="≡", to="→", in_="∈", ldots="…", cdots="⋯", vdots="⋮", ddots="⋱"))
SYMBOLS["in"] = SYMBOLS.pop("in_")
NARY = {r"\sum": "∑", r"\prod": "∏", r"\int": "∫", r"\iint": "∬", r"\oint": "∮"}
MATRICES = {"matrix": None, "pmatrix": "()", "bmatrix": "[]", "Bmatrix": "{}",
            "vmatrix": "||", "Vmatrix": "‖‖"}
TOKEN = re.compile(r"\\[a-zA-Z]+|\\[\s\S]|[\s\S]")


class CommonMath:
    """Lossless subset for common formulas. Reject unknown markup for image fallback."""
    def __init__(self, source):
        self.tokens = [t for t in TOKEN.findall(source) if not t.isspace()]
        self.pos = 0

    def peek(self):
        return self.tokens[self.pos] if self.pos < len(self.tokens) else None

    def take(self, expected=None):
        token = self.peek()
        if token is None or expected is not None and token != expected:
            raise ConversionError(f"Expected {expected or 'an argument'}, found {token!r}")
        self.pos += 1
        return token

    def sequence(self, stops=()):
        result = []
        while self.peek() is not None and self.peek() not in stops:
            result.extend(self.term())
        return result

    def argument(self):
        if self.peek() == "{":
            self.take()
            result = self.sequence(("}",))
            self.take("}")
            return result
        return self.atom()

    def limits(self):
        scripts = {}
        while self.peek() in ("^", "_"):
            kind = self.take()
            if kind in scripts:
                raise ConversionError("Duplicate superscript or subscript")
            scripts[kind] = self.argument()
        return scripts

    def term(self):
        if self.peek() in NARY:
            symbol = NARY[self.take()]
            limits = self.limits()
            props = math_node("naryPr", math_node("chr", val=symbol),
                              math_node("limLoc", val="subSup" if symbol in "∫∬∮" else "undOvr"),
                              math_node("subHide", val=str(int("_" not in limits))),
                              math_node("supHide", val=str(int("^" not in limits))))
            # Only bind an unambiguous operand. Following terms remain in reading order.
            operand = []
            if self.peek() not in (None, "}", "&", r"\\", r"\end", "=", "+", "-", ")", "]", ","):
                operand = self.term()
            return [math_node("nary", props, math_node("sub", *limits.get("_", [])),
                              math_node("sup", *limits.get("^", [])), math_node("e", *operand))]
        base = self.argument()
        scripts = self.limits()
        if not scripts:
            return base
        name = "sSubSup" if len(scripts) == 2 else ("sSup" if "^" in scripts else "sSub")
        children = [math_node("e", *base)]
        for token, tag in (("_", "sub"), ("^", "sup")):
            if token in scripts:
                children.append(math_node(tag, *scripts[token]))
        return [math_node(name, *children)]

    def env_name(self):
        self.take("{")
        letters = []
        while self.peek() != "}":
            letters.append(self.take())
        self.take("}")
        return "".join(letters)

    def matrix(self):
        env = self.env_name()
        if env not in MATRICES:
            raise ConversionError(f"Unsupported environment {env}")
        rows, row = [], []
        while True:
            row.append(math_node("e", *self.sequence(("&", r"\\", r"\end"))))
            sep = self.take()
            if sep == "&":
                continue
            rows.append(row)
            row = []
            if sep == r"\end":
                break
        if self.env_name() != env or len({len(row) for row in rows}) != 1:
            raise ConversionError("Mismatched matrix environment or column count")
        mat = math_node("m", *(math_node("mr", *row) for row in rows))
        delimiters = MATRICES[env]
        if not delimiters:
            return [mat]
        props = math_node("dPr", math_node("begChr", val=delimiters[0]),
                          math_node("endChr", val=delimiters[1]))
        return [math_node("d", props, math_node("e", mat))]

    def atom(self):
        token = self.take()
        if token in (r"\frac", r"\dfrac", r"\tfrac"):
            return [math_node("f", math_node("num", *self.argument()), math_node("den", *self.argument()))]
        if token == r"\sqrt":
            degree = []
            if self.peek() == "[":
                self.take()
                degree = self.sequence(("]",))
                self.take("]")
            return [math_node("rad", math_node("radPr", math_node("degHide", val="0" if degree else "1")),
                              math_node("deg", *degree), math_node("e", *self.argument()))]
        if token in ("(", "[", r"\left"):
            if token == r"\left":
                opening = self.take()
                body = self.sequence((r"\right",))
                self.take(r"\right")
                closing = self.take()
            else:
                opening = token
                closing = ")" if token == "(" else "]"
                body = self.sequence((closing,))
                self.take(closing)
            delimiters = {"(": "(", ")": ")", "[": "[", "]": "]", "|": "|", ".": "",
                          r"\{": "{", r"\}": "}", r"\langle": "⟨", r"\rangle": "⟩",
                          r"\Vert": "‖", r"\|": "‖"}
            if opening not in delimiters or closing not in delimiters:
                raise ConversionError("Unsupported paired delimiter")
            props = math_node("dPr", math_node("begChr", val=delimiters[opening]),
                              math_node("endChr", val=delimiters[closing]))
            return [math_node("d", props, math_node("e", *body))]
        if token == r"\begin":
            return self.matrix()
        if token in (r"\mathbf", r"\boldsymbol", r"\mathrm", r"\mathit"):
            elements = self.argument()
            style = {r"\mathbf": "b", r"\boldsymbol": "bi", r"\mathrm": "p", r"\mathit": "i"}[token]
            for node in elements:
                for run in node.iter(f"{{{M}}}r"):
                    if run.find(f"{{{M}}}rPr") is None:
                        run.insert(0, math_node("rPr", math_node("sty", val=style)))
            return elements
        if token.startswith("\\"):
            cmd = token[1:]
            if cmd in SYMBOLS:
                return [math_run(SYMBOLS[cmd])]
            if cmd in (",", ";", "!", ":", " "):
                return [] if cmd == "!" else [math_run("\u2009")]
            if cmd in ("sin", "cos", "tan", "log", "ln", "exp", "max", "min", "det"):
                run = math_run(cmd)
                run.insert(0, math_node("rPr", math_node("sty", val="p")))
                return [run]
            if cmd in ("{", "}", "%", "_", "#", "&"):
                return [math_run(cmd)]
            raise ConversionError(f"Unsupported control sequence {token}")
        if token in "{}&_^$#%~":
            raise ConversionError(f"Unexpected token {token!r}")
        return [math_run("−" if token == "-" else token)]


def _pandoc(expr):
    exe = shutil.which("pandoc")
    if not exe:
        raise ConversionError("pandoc unavailable")
    with TemporaryDirectory() as folder:
        target = Path(folder) / "formula.docx"
        proc = subprocess.run([exe, "-f", "latex", "-t", "docx", "--sandbox", "--fail-if-warnings",
                               "-o", str(target)], input=r"\[" + expr + r"\]", text=True,
                              encoding="utf-8", errors="replace", capture_output=True, timeout=30)
        if proc.returncode:
            raise ConversionError(proc.stderr.strip() or "pandoc conversion failed")
        with ZipFile(target) as package:
            root = ET.fromstring(package.read("word/document.xml"))
        equations = list(root.iter(f"{{{M}}}oMath"))
        if len(equations) != 1:
            raise ConversionError("Expected exactly one equation from pandoc")
        return equations[0]


def _office(expr):
    from latex2mathml.converter import convert
    override = os.environ.get("MML2OMML_XSL")
    candidates = [Path(override)] if override else []
    for key in ("ProgramW6432", "ProgramFiles", "ProgramFiles(x86)"):
        if os.environ.get(key):
            base = Path(os.environ[key]) / "Microsoft Office"
            for pattern in ("root/Office*/MML2OMML.XSL", "Office*/MML2OMML.XSL"):
                candidates.extend(base.glob(pattern))
    candidates.append(Path("/Applications/Microsoft Word.app/Contents/Resources/MML2OMML.XSL"))
    path = next((p for p in candidates if p.is_file()), None)
    if path is None:
        raise ConversionError("Office MML2OMML.XSL unavailable")
    try:
        serialized = convert(expr)
    except Exception as exc:
        # latex2mathml parser exceptions do not share a library base class.
        raise ConversionError(f"MathML conversion failed: {type(exc).__name__}: {exc}") from exc
    mathml = ET.fromstring(serialized.encode())
    result = ET.XSLT(ET.parse(str(path)))(mathml).getroot()
    if result is None or result.tag != f"{{{M}}}oMath":
        raise ConversionError("Office transform returned no equation")
    return result


def _builtin(expr):
    return math_node("oMath", *CommonMath(expr).sequence())


def convert_latex(source):
    """Return an m:oMath element and backend name, or raise ConversionError."""
    expr = source.strip()
    for left, right in (("$$", "$$"), ("$", "$"), (r"\[", r"\]"), (r"\(", r"\)")):
        if expr.startswith(left) and expr.endswith(right):
            expr = expr[len(left):-len(right)].strip()
            break
    if not expr:
        raise ConversionError("Empty formula")
    failures = []
    for backend in (_pandoc, _office, _builtin):
        try:
            equation = backend(expr)
            texts = [n.text or "" for n in equation.iter(f"{{{M}}}t")]
            if not texts or re.search(r"\\[A-Za-z]+", "".join(texts)):
                raise ConversionError("Empty equation or unconverted LaTeX command")
            for fraction in equation.iter(f"{{{M}}}f"):
                for tag in ("num", "den"):
                    part = fraction.find(f"{{{M}}}{tag}")
                    if part is None or not len(part):
                        raise ConversionError("Fraction has a missing argument")
            return equation, backend.__name__.lstrip("_")
        except (ValueError, ImportError, OSError, BadZipFile, KeyError, ET.Error, subprocess.SubprocessError) as exc:
            failures.append(f"{backend.__name__[1:]}: {exc}")
    raise ConversionError(" | ".join(failures))


def append_equation(paragraph, equation, size_pt, color):
    """Style and append a complete Office Math zone to a python-pptx paragraph."""
    rgb = str(color).lstrip("#").upper()
    def drawing_props():
        props = ET.Element(f"{{{A}}}rPr", sz=str(round(size_pt * 100)))
        fill = ET.SubElement(props, f"{{{A}}}solidFill")
        ET.SubElement(fill, f"{{{A}}}srgbClr", val=rgb)
        ET.SubElement(props, f"{{{A}}}latin", typeface="Cambria Math")
        return props

    for run in equation.iter(f"{{{M}}}r"):
        text = run.find(f"{{{M}}}t")
        if text is None:
            continue
        for old in list(run):
            if old.tag in (f"{{{W}}}rPr", f"{{{A}}}rPr"):
                run.remove(old)
        run.insert(run.index(text), drawing_props())
    for control in equation.iter(f"{{{M}}}ctrlPr"):
        for child in list(control):
            control.remove(child)
        control.append(drawing_props())
    # Default properties also size structural glyphs with no dedicated control run.
    from pptx.dml.color import RGBColor
    from pptx.util import Pt
    paragraph.font.size = Pt(size_pt)
    paragraph.font.color.rgb = RGBColor.from_string(rgb)
    wrapper = ET.Element(f"{{{A14}}}m", nsmap={"a14": A14, "m": M})
    wrapper.append(equation)
    paragraph._p.insert_element_before(wrapper, "a:endParaRPr")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    parser.add_argument("--latex", action="append", help="repeat for one equation per slide")
    args = parser.parse_args()
    from pptx import Presentation
    from pptx.enum.text import MSO_AUTO_SIZE, MSO_ANCHOR, PP_ALIGN
    from pptx.util import Inches
    deck = Presentation()
    deck.slide_width, deck.slide_height = Inches(13.333), Inches(7.5)
    examples = args.latex or [r"E=\frac{1}{n}\sum_{i=1}^{n}(x_i-\mu)^2",
                              r"A=\begin{bmatrix}\alpha&\beta\\0&1\end{bmatrix}",
                              r"\mathbf{v}_{i}^{2}=\int_{0}^{1}{x^2}\,dx"]
    for expr in examples:
        equation, backend = convert_latex(expr)
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        shape = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(11.33), Inches(3.5))
        shape.text_frame.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT
        shape.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = shape.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        append_equation(p, equation, 26, "#164FA2")
        print(backend, expr)
    deck.save(args.output)


if __name__ == "__main__":
    main()

