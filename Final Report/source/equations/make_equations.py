"""Typeset the report's numbered equations with LaTeX.

Each equation is compiled on its own with pdflatex (standalone class, 12 pt, Times-compatible
newtx fonts, so it matches the report's Times New Roman body text), which crops the page tightly
to the equation. The result is saved as eqN.pdf and eqN.svg (vector) and eqN.png (1200 dpi).

The equation numbers are not part of the images: the report places each image centred on the
line and sets the number as ordinary text at the right margin.

Run from this folder:   python make_equations.py
Needs pdflatex (MiKTeX or TeX Live) and pdftoppm and pdftocairo (Poppler).
"""
import pathlib
import subprocess

HERE = pathlib.Path(__file__).resolve().parent

PREAMBLE = r"""\documentclass[12pt,border=1.5pt]{standalone}
\usepackage{amsmath}
\usepackage{newtxtext,newtxmath}
\begin{document}
$\displaystyle
%s
$
\end{document}
"""

EQUATIONS = {
    # (1) net generation in operating year t
    "eq1": r"G_t = \mathrm{MW} \times 8760 \times \mathrm{CF} \times (1-d)^{\,t-1}",
    # (2) realized price: contract price during the PPA, merchant price after it
    "eq2": r"""p_t =
\begin{cases}
P_0\,(1+e)^{\,t-1}, & t \le T_{\mathrm{PPA}} \\[4pt]
M\,(1+i)^{\,t-1},   & t > T_{\mathrm{PPA}}
\end{cases}""",
    # (3) operating cash flow before tax
    "eq3": r"\mathrm{EBITDA}_t = G_t\,p_t\,(1-\rho_t) \;-\; \mathrm{OM}\,(1+i)^{\,t-1}\,\mathrm{kW}",
    # (4) after-tax free cash flow
    "eq4": r"\mathrm{FCF}_t = (1-\tau)\,\mathrm{EBITDA}_t \;+\; \tau\,m_t\,K\,\mathrm{kW} \;+\; \mathrm{PTC}_t \;-\; \mathrm{Capex}_t",
    # (5) closed-form break-even installed cost
    "eq5": r"""\begin{gathered}
K^{*} = \frac{A}{F\cdot\mathrm{kW}},
\qquad
A = \sum_{t=1}^{30}\frac{(1-\tau)\,\mathrm{EBITDA}_t + \mathrm{PTC}_t}{(1+r)^{t}} \\[8pt]
F = \theta\,(1+r) + (1-\theta) \;-\; \tau\sum_{t}\frac{m_t}{(1+r)^{t}}
\end{gathered}""",
    # (6) one-factor experience curve and learning rate
    "eq6": r"c(n) = a\,n^{\,b}, \qquad \mathrm{LR} = 1 - 2^{\,b}",
    # (7) installed cost of a new GeoBlock after N cumulative wells
    "eq7": r"""\begin{gathered}
C(N) = C_{\mathrm{ref}}\left[\,\frac{s}{1+g}\left(\frac{N}{N_{\mathrm{ref}}}\right)^{b_s}
 + (1-s)\left(\frac{N}{N_{\mathrm{ref}}}\right)^{b_p}\right] \\[8pt]
b_s = \log_2\!\left(1-\mathrm{LR}\right), \qquad b_p = \log_2\!\left(1-\mathrm{LR}_p\right)
\end{gathered}""",
    # (8) wells to break-even when only the subsurface share learns (LR_p = 0, g = 0)
    "eq8": r"N^{*} = N_{\mathrm{ref}}\left[\frac{K^{*} - (1-s)\,C_{\mathrm{ref}}}{s\,C_{\mathrm{ref}}}\right]^{1/b_s}",
}


def build(name: str, body: str) -> None:
    tex = HERE / f"{name}.tex"
    tex.write_text(PREAMBLE % body, encoding="utf-8")
    subprocess.run(
        ["pdflatex", "-interaction=nonstopmode", "-halt-on-error", tex.name],
        cwd=HERE, check=True, stdout=subprocess.DEVNULL,
    )
    subprocess.run(
        ["pdftoppm", "-r", "1200", "-png", "-singlefile", f"{name}.pdf", name],
        cwd=HERE, check=True,
    )
    # vector copy for Word, which keeps it sharp at any zoom and in the exported PDF
    subprocess.run(["pdftocairo", "-svg", f"{name}.pdf", f"{name}.svg"], cwd=HERE, check=True)
    for ext in (".aux", ".log"):
        (HERE / f"{name}{ext}").unlink(missing_ok=True)
    print("built", name)


if __name__ == "__main__":
    for name, body in EQUATIONS.items():
        build(name, body)
