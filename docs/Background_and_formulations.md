# Background and formulations

This page gives the physics behind the energy scales and backgrounds in EX3ms, and every formula the macro writes into the Fit_ sheet. That covers the backgrounds, peak shapes, fit measures and peak areas. For each one it names the editions that have it (A = adv, S = std, P = pub) and the cells that hold its parameters.

The formulas were checked against the cell formulas of EX3ms 9.10. 9.11 changes only file import and batch handling; a diff of the 9.10 and 9.11 code shows no change to any background or peak formula.

[README](../README.md) · [Workflow](Workflow.md) · [Installation guide](Installation_guide.md) · [Cheat sheet](Cheat_sheet.md) · [Advanced usage](Advanced_usage.md) · Instruction guides: [pub](../pub/Instruction_guide.md), [std](../std/Instruction_guide.md), [adv](../adv/Instruction_guide.md)

## Contents

1. [Energy scales](#energy-scales)
2. [Why spectra have a background](#why-spectra-have-a-background)
3. [Backgrounds](#backgrounds)
   - [Static and active](#static-and-active)
   - [Static background objective](#static-background-objective)
   - [Iterative Shirley](#iterative-shirley)
   - [Tougaard](#tougaard)
   - [Polynomial, edge steps and edge polynomial](#polynomial-edge-steps-and-edge-polynomial)
   - [Active Shirley (SVSC)](#active-shirley-svsc)
   - [Peak-Shirley](#peak-shirley)
   - [Slope](#slope)
   - [Narrow Shirley](#narrow-shirley)
   - [Convolution Tougaard](#convolution-tougaard)
   - [Background cells by mode](#background-cells-by-mode)
4. [Peak shapes](#peak-shapes)
5. [Fit measures](#fit-measures)
6. [Peak areas](#peak-areas)
7. [Things to know](#things-to-know)
8. [References](#references)

## Energy scales

**XPS and UPS.** A photon of energy $h\nu$ removes an electron bound with energy $E_B$ below the Fermi level. The analyser measures the electron's kinetic energy $E_K$ relative to its own vacuum level. Sample and analyser share a Fermi level, so the analyser work function $\phi$ enters, not the sample's. An insulating sample charges up and shifts every peak by the same amount. The Graph_ sheet therefore uses

$$E_B = h\nu - E_K - \phi - \Delta_{\mathrm{char}}$$

with $h\nu$ in **B2**, $\phi$ in **B3** and the charge shift $\Delta_{\mathrm{char}}$ in **B4**. Calibrate with B4 against a known line, such as C 1s at 284.6 eV or Au 4f7/2 at 84.0 eV (`cali`, `auto{84.0}`; see [Workflow](Workflow.md#4-calibrate-identify-and-compare-on-the-graph_-sheet)). Keep $h\nu$ close to its true value even when B4 absorbs the calibration, because $h\nu$ also sets the kinetic energy used in the sensitivity-factor correction ([Peak areas](#peak-areas)).

The Fit_ sheet works on binding energy, so higher BE means lower kinetic energy. Its data rows run from the upper fit limit (B17) at the top down to the lower limit (B16).

**XAS.** The x-axis is the photon energy (`PE/eV`, "Ab" mode in the code). B2 then holds a photon-energy shift. Edges are modelled with the error-function, arctangent and edge-polynomial backgrounds. In the formulas below, "low-energy end" means low BE for XPS and low photon energy for XAS. The end levels swap cells between the two modes, which is noted where it matters.

**AES.** `AE/eV` sheets stay on kinetic energy and show dN/dE. They are not fitted.

## Why spectra have a background

An electron leaving the solid can lose energy to plasmons, interband transitions and other excitations before it escapes. Each loss moves it to a lower kinetic energy, which is a higher apparent binding energy. Every photoemission peak therefore carries a tail of inelastically scattered electrons on its high-BE side. Below the peak (lower BE) there are few such electrons; above it the level is higher. The rise is a step whose height scales with the peak area.

- **Shirley** assumes each electron in the peak adds a constant amount of background at all higher BE. The background at $E$ is then proportional to the peak intensity integrated from the low-BE end up to $E$.
- **Tougaard** uses an energy-loss cross-section $K(T)$, with $T$ the energy lost. The background at $E$ is the spectrum at lower BE convolved with $K(T)$. Its universal form is $K(T) \propto T/(C + T^2)^2$.
- **Active backgrounds** (Herrera-Gomez et al.) build the step from the fitted peaks rather than from the data, and refit it with the peaks. The background is then consistent with the peak model, not with noise or with peaks outside the model.
- **Narrow Shirley** lets the step stop rising a short distance $T_w$ above each peak and then decay. A real loss tail has finite width, so this avoids carrying the full step to the end of a wide window.
- **Slope** adds a term that keeps rising linearly above the peak. It suits spectra whose background keeps climbing after the step.

XAS backgrounds have a different origin: a pre-edge slope from lower-energy absorption, and an edge step where a new absorption channel opens. These are modelled with polynomials and with error-function or arctangent steps.

## Backgrounds

![The six main backgrounds of EX3ms 9.11 on a measured Au 4f spectrum](../images/backgrounds.png)

*Measured Au 4f (Avantage multi-channel example, detector 4, hν = 650 eV), BE shifted so that Au 4f7/2 is at 84.0 eV. The curves were computed with the formulas on this page. scipy minimised the same χ² that Solver uses, so the numbers differ slightly from a Solver run. In the Narrow panel, Tw ran to the edge of this 25 eV window and sd stayed at its lower limit; see [Narrow Shirley in practice](#narrow-shirley-in-practice). Script: `_work/figures/make_backgrounds.py`.*

### Static and active

The background type is chosen in **A1:C1** (A1 the family, then `BG`, `ABG` or a second family). In the last cell:

- **`BG` (static).** The background is fitted to the data first, on its own (target B11), and fixed. The peaks are then fitted on top of it (target B14).
- **`ABG` (active).** The background parameters are Solver variables together with the peaks (target B14). For the peak-driven backgrounds (Shirley + ABG, Polynomial-Shirley, Peak-Shirley, Slope + Shirley and Narrow + Shirley), the background is a convolution of the fitted peak intensity $P$ with a kernel. It is recalculated on every Solver trial. The other active backgrounds (Tougaard, Shirley + Tougaard, Poly-Tougaard, polynomial, AsLS, Victoreen, steps, offset) do not use the peaks; Solver fits their parameters together with the peaks.

In the sums below, $\Delta E$ is the energy step of the fit range (helper `BG_StepE`). $E' \le E$ means lower BE (lower photon energy in XAS). $I_{\mathrm{hi}}$ and $I_{\mathrm{lo}}$ are the levels at the high- and low-energy ends: C2 and C3 on a BE sheet, C3 and C2 in XAS ("Ab") mode.

### Static background objective

*(A, S, P)* Every static background is first solved on its own, minimising **B11**:

$$r_i = \frac{(I_i - B_i)^2}{I_i}\ \text{(squares)}\quad\text{or}\quad r_i = \frac{\lvert I_i - B_i\rvert}{I_i}\ \text{(absolute, A only)},\qquad B_{11} = \tfrac12\left[\bar r_{\,1..n_s} + \bar r_{\,N-n_s+1..N}\right]$$

Only the two end windows of $n_s$ points each enter: $n_s$ = CW10 (Avg points; 0 = whole range). $r_i$ sits in column 100 (CV), and CW11 chooses squares or absolute. When the data minimum is ≤ 0, the division by $I_i$ is dropped.

### Iterative Shirley

*(A, S, P)* `Shirley` `BG`. This is the Proctor–Sherwood iteration with trapezoid integrals. It is anchored at $I_{\mathrm{base}}$ (low-BE end) and $I_{\mathrm{end}}$ (high-BE end); the anchors swap in XAS mode.

$$k = \frac{I_{\mathrm{end}} - I_{\mathrm{base}}}{\int_{\mathrm{range}} (I - I_{\mathrm{base}} - B_{\mathrm{rel}})\,dE},\qquad B_{\mathrm{rel}}^{\mathrm{new}}(E) = k \int_{E_{\mathrm{base}}}^{E} (I - I_{\mathrm{base}} - B_{\mathrm{rel}})\,dE',\qquad B = B_{\mathrm{rel}} + I_{\mathrm{base}}$$

| Cell | Meaning |
|:--|:--|
| B2 | tolerance (1e-4) |
| B3 | maximum iterations (100) |
| B4 | final $k$ |
| B5 | iterations used |

### Tougaard

*(A, S, P)* `Tougaard` `BG`. This is a one-step Tougaard background on the measured spectrum $J$. $\mathcal{B}$ is iterated until the background meets the data at the high-BE end:

$$B_n = \mathcal{B}\sum_{q \ge n} J_q\,\frac{T_{nq}\,\Delta E}{(C + C' T_{nq}^2)^2 + D\,T_{nq}^2} + J_p,\qquad T_{nq} = E_n - E_q \ge 0$$

| Cell | Meaning |
|:--|:--|
| B5 | $\mathcal{B}$ (start 2866 eV², replaced by the iterated value; bold = fixed) |
| B6 | $C$ (1643 eV²) |
| B7 | $D$ (1) |
| A6 label | sets $C' = \pm 1$. $C' = -1$ gives the polymer form $(C - T^2)^2$ |

The integrand uses $J$, not $J - B$, and the offset $J_p$ is added. Both differ from the textbook form.

### Polynomial, edge steps and edge polynomial

*(A, S, P)*

$$x = \frac{2E - (E_s + E_e)}{E_e - E_s},\qquad B_{\mathrm{poly}} = a_0 + a_1 x + a_2 x^2 + a_3 x^3$$

$$B_{\mathrm{erf}} = a_0 + (1-r)\,s\,(E - E_0) + r\,h\,\frac{1 + \operatorname{erf}\left[(E - E_0)/(\sqrt{2}\,w/2.35)\right]}{2}$$

$$B_{\mathrm{atan}} = a_0 + (1-r)\,s\,(E - E_0) + r\,h\left[\tfrac12 + \tfrac{1}{3.14}\arctan\frac{E - E_0}{\sqrt{2}\,w/2.35}\right]$$

$$B_{\mathrm{Vic}} = a_0 + a_1\Delta + a_2\Delta^2 + a_3\Delta^3 + a_4\Delta^4,\qquad \Delta = E - E_{\mathrm{pre}}$$

| Background | Cells |
|:--|:--|
| Polynomial | $a_0$–$a_3$ in B2:B5 ($a_3$ bold, so fixed, by default); $x$ in column 99. Only the two end windows ($n_s$ points each) enter the objective |
| Erf, arctangent | B2 $a_0$, B3 $h$, B4 $E_0$, B5 $w$, B6 $s$, B7 $r$; $E_0$ inside the range, $0 \le r \le 1$, $\lvert s\rvert \le 1$ |
| "Victoreen" | a plain polynomial in $\Delta$; $E_{\mathrm{pre}}$ in B8, $\Delta$ in column 98. B7 and B9 are not used |

$w$ is a Gaussian FWHM, so the Lorentzian derivative of the arctangent step is about $1.2\,w$ wide. The "Victoreen" background is not the true $C\lambda^3 - D\lambda^4$ form, which is commented out in the code.

### Active Shirley (SVSC)

*(A, S, P)* `Shirley` `ABG`. The same step kernel is the Shirley base of Polynomial-Shirley (active: A only) and Slope (A only). Herrera-Gomez et al. 2025, eq. 3:

$$B(E) = I_{\mathrm{lo}} + s\,\Delta E \sum_{E' \le E} P(E'), \qquad s = \frac{I_{\mathrm{hi}} - I_{\mathrm{lo}}}{\Delta E \sum P} \ge 0$$

The code writes the equivalent ratio form, $I_{\mathrm{lo}} + (I_{\mathrm{hi}} - I_{\mathrm{lo}})\sum_{E' \le E} P / \sum P$.

| Cell | Meaning |
|:--|:--|
| C2, C3 | end levels, fitted, each within ± C5 % of the data at its end of the range |
| C4 | $s_{\mathrm{SVSC}} = \lvert C2 - C3\rvert / (\Delta E\,\lvert\Sigma P\rvert)$ in eV⁻¹, rewritten after each fit (fixed) |
| C5 | % limit (fixed) |

Since 9.10, $s \ge 0$ is enforced as $I_{\mathrm{hi}} \ge I_{\mathrm{lo}}$: C2 ≥ C3 on a BE sheet, C3 ≥ C2 in XAS mode. The constraint is skipped when both cells are bold, or when the ± % limits make it infeasible.

### Peak-Shirley

*(A only)* `Shirley` `Peak`. Always active. Each peak gets its own SVSC step with its own $s_i$:

$$B(E) = I_{\mathrm{lo}} + \sum_i s_i\,\Delta E \sum_{E' \le E} P_i(E'), \qquad 0 \le s_i \le 1\ \mathrm{eV^{-1}}$$

$s_i$ is in row 10 of each peak column and is fitted. A new fit starts each $s_i$ at $\lvert C2 - C3\rvert/(\Delta E\,\lvert\Sigma P\rvert)$, or at 0.05 if that exceeds 1 or $\Sigma P = 0$. The per-peak terms sit in columns 101…(100 + j), and column C adds them to $I_{\mathrm{lo}}$. C2 and C3 are fitted too, with the ± C5 % limits and the $s \ge 0$ coupling.

### Slope

*(A only)* `Slope` `Shirley` `ABG`. The slope term is the running sum of the SVSC step, which is a convolution with a ramp kernel:

$$B(E) = I_{\mathrm{lo}} + s'\,\Delta E \sum_{E_{\min} < E' \le E} P(E') + k_{\mathrm{slope}}\,\Delta E^2 \sum_{E'' \le E}\,\sum_{E' \le E''} P(E') \;\approx\; I_{\mathrm{lo}} + s' \int_{-\infty}^{E} P\,dE' + k_{\mathrm{slope}} \int_{-\infty}^{E} (E - E')\,P(E')\,dE'$$

The code fits C2, C3 and the Shirley fraction B8. B2:B7, C4 and C5 are fixed. Then $s' = B_8\,s$ (shown in C4) and

$$k_{\mathrm{slope}} = \frac{(1 - B_8)\,(I_{\mathrm{hi}} - I_{\mathrm{lo}})}{\Delta E^2 \sum_{E''} \sum_{E' \le E''} P(E')}$$

$k_{\mathrm{slope}}$ is shown in B7 (eV⁻², signed) after the fit, with A7 labelled `k_slope eV-2`. The Shirley sum starts above $E_{\min}$ because the step's low-end value is subtracted. Column 99 holds the Shirley step. A static pre-fit (B6 and B8 varied, B7 fixed) runs on every `BG` fit, but in `ABG` mode only on a new fit.

### Narrow Shirley

*(A only)* `Narrow` `Shirley` `BG`/`ABG`. Herrera-Gomez et al. 2025, eqs. 4–5:

$$B_{\mathrm{NS}}(E) = s_{\mathrm{NS}}\,\Delta E \sum_{E'} P(E')\,S(E - E'), \qquad S(T) = \begin{cases} 0 & T < 0 \\ 1 & 0 \le T \le T_w \\ \exp\left[-\left(\dfrac{T - T_w}{s_d}\right)^{2}\right] & T > T_w \end{cases}$$

$s_{\mathrm{NS}}$ (B6, eV⁻¹), $T_w$ (C8, eV) and $s_d$ (C9, eV) are shared by all NS peaks. Because the convolution is linear, the step is still placed under each peak.

- **Active:** $P$ is the sum of the first C10 peaks (C10 = NS pks; 0 = all).
- **Static:** $P = \max(I - I(E_{\min}), 0)$, the data above its low-energy end level.

A new fit starts with $T_w = s_d$ = range/5 and $s_{\mathrm{NS}}$ from the step size. C10 is kept after the fit.

### Convolution Tougaard

*(A only, 9.10)* In active narrow-Shirley mode, the Tougaard term is the convolution of the fitted peaks with the Tougaard cross-section (column 102):

$$B_T(E) = B\,\Delta E \sum_{E' < E} P(E')\,\frac{T}{(C + T^2)^2 + D\,T^2}, \qquad T = E - E'$$

$B$ = C2 (eV², fitted, ≥ 0, fixed if bold). $C$ = C3 and $D$ = C4 are both fixed, and reset to 1643 and 1 on every run unless bold. A new active fit starts $B$ at B4 × C6 (the raw-data Tougaard $B$ times the pre-fit ratio), then sets C6 = 1. 2866 is only the fallback. The total active narrow-Shirley background is

$$B(E) = B_{\mathrm{NS}}(E) + B_T(E) + r_P\,(b_0 + b_1 x + b_2 x^2 + b_3 x^3)$$

with $r_P$ = C7, $b_0$…$b_3$ = B7…B10 and $x$ the range normalised to −1…1 (column 98).

Static NS mode uses $B_{\mathrm{NS}} + r_T\,[T_{\mathrm{raw}}(E) - T_{\mathrm{raw}}(E_{\min})]$ + the polynomial term. Here $r_T$ = C6, and the raw-data Tougaard is offset to zero at the low-energy end. In static mode the NS, Tougaard and polynomial cells are fitted only in the background-only pre-fit (target B11); the main fit varies only the peaks.

### Background cells by mode

| Mode (A1:C1) | Editions | Fitted | Fixed or derived |
|:--|:--|:--|:--|
| Shirley / BG | A S P | — (iteration) | B2 tol, B3 max it., B4 $k$, B5 iterations |
| Tougaard / BG | A S P | B5 $\mathcal{B}$ (iterated) | B6 $C$, B7 $D$ |
| Shirley / ABG | A S P | C2, C3 (± C5 %; high end ≥ low end) | C4 $\lvert s_{\mathrm{SVSC}}\rvert$, C5 % limit |
| Shirley / Peak | A | row 10 $s_i$ per peak (0–1 eV⁻¹), C2, C3 (± C5 %, $s \ge 0$) | B2:B10, C4, C5 |
| Slope / Shirley / ABG | A | C2, C3, B8 Shirley fraction (0–1) | B2:B7, C4, C5; after the fit B7 = $k_{\mathrm{slope}}$, C4 = B8 × $s$ |
| Narrow / Shirley / ABG | A | B6 $s_{\mathrm{NS}}$ (0–1 eV⁻¹), C8 $T_w$ (0–range), C9 $s_d$ (ΔE–range), B7:B10 polynomial, C7 $r_P$ (0–1), C2 Tougaard $B$ (≥ 0) | C3 $C$, C4 $D$, C5 norm, C10 NS pks, C6 = 1 |
| Narrow / Shirley / BG | A | the same cells and C6 $r_T$ (0–1), in the background-only pre-fit only | C3, C4, C5, C10 |

The helper columns are shown in the [sheet layout](../images/sheet_layout.svg): column 98 normalised $x$, 99 polynomial $x$ / NS $P$ / slope step, 100 residual term, 101 $B_{\mathrm{NS}}$ or the per-peak Shirley terms, 102 Tougaard.

## Peak shapes

![Peak forms of EX3ms at FWHM1 = 1 eV](../images/peak_shapes.png)

*Each curve is the cell formula as written by the 9.11 code, with FWHM1 = 1 eV and x0 = 0. On a BE sheet, positive u is higher BE. Script: `_work/figures/make_peak_shapes.py`.*

Type the form in **row 11** of the peak column. Notation: $u = x - x_0$, $\sigma = w/2.35$, $w$ = FWHM1 (row 4), $w_2$ = FWHM2 (row 5), $A$ = row 6, $\eta$ = row 7, $\alpha$ = row 8. Most forms use 3.14 for π and 2.35 for $2\sqrt{2\ln 2}$; only Form V uses exact π and ln 2.

$$G:\ y = \frac{A}{\sqrt{2\cdot 3.14}\,\sigma}\,e^{-u^2/2\sigma^2}\qquad L:\ y = \frac{A\,w/(2\cdot 3.14)}{u^2 + (w/2)^2}\qquad GL:\ y = \eta\,L + (1-\eta)\,G$$

$$TG,\ TGL:\ y = y_{G\ \mathrm{or}\ GL}\left[1 + \operatorname{erf}\left(\alpha\,\frac{u}{\sqrt{2}\,\sigma}\right)\right]\qquad EG:\ y = \frac{A\alpha}{2}\,e^{\alpha(-u + \alpha\sigma^2/2)}\operatorname{erfc}\left(\frac{-u + \alpha\sigma^2}{\sqrt{2}\,\sigma}\right)$$

$$V:\ f = (f_G^5 + 2.69269 f_G^4 f_L + 2.42843 f_G^3 f_L^2 + 4.47163 f_G^2 f_L^3 + 0.07842 f_G f_L^4 + f_L^5)^{1/5},\quad \eta = 1.36603\tfrac{f_L}{f} - 0.47719\left(\tfrac{f_L}{f}\right)^2 + 0.11116\left(\tfrac{f_L}{f}\right)^3$$

with $y_V = A\left[\eta\,\dfrac{f/2\pi}{u^2 + (f/2)^2} + (1-\eta)\,\dfrac{2}{f}\sqrt{\dfrac{\ln 2}{\pi}}\,e^{-4\ln 2\,u^2/f^2}\right]$ (Thompson–Cox–Hastings), $f_G$ = FWHM1 and $f_L$ = FWHM2.

$$SL:\ y = \frac{2A}{w + w_2}\,\frac{(w_i/2)^2}{u^2 + (w_i/2)^2}\qquad F:\ y = A\,\frac{(\alpha w/2 + u)^2}{u^2 + (w/2)^2}\qquad CN,\ SN:\ y = A\cos(2\cdot 3.14\,u/w),\ A\sin(2\cdot 3.14\,u/w)$$

For SL, $w_i = w$ for $u \le 0$ and $w_2$ for $u > 0$. The two forms below are read from the 9.11 cell formulas (Excel `LOG` is base 10):

$$LN:\ y = \frac{A}{w\sqrt{2\cdot 3.14}}\exp\left[-\frac{(\log_{10} u)^2}{2w^2}\right]\ (u > 0),\qquad y = \frac{A}{w\sqrt{2\cdot 3.14}}\exp\left[-\frac{2^2}{2w^2}\right]\ (u \le 0)$$

$$DSL:\ y = L\ (u \le 0),\qquad y = \frac{A\,w}{2\cdot 3.14}\,\Gamma(1-\alpha)\,\frac{\cos\left[\tfrac{3.14\,\alpha}{2} + (1-\alpha)\arctan(u/w)\right]}{\left[u^2 + (w/2)^2\right]^{(1-\alpha)/2}}\ (u > 0)$$

| Form | Editions | Row 6 means | Parameters (CW16 count) | Note |
|:--|:--|:--|:--|:--|
| G, L | A S P | area | 3 | |
| GL | A S P | area | 4 | Always the sum form; the CY9 "GL form" cell is only a label |
| TG, TGL | A S P | area | 4, 5 | $\alpha$ (0–3) skews the peak without changing its area |
| EG | A S P | area | 4 | Exponential tail on the high-x side (lmfit ExponentialGaussian) |
| V | A S P | area | 4 | $f_G$ = FWHM1, $f_L$ = FWHM2 (default $w/2$); row 7 unused |
| SL | A S P | height × $(w+w_2)/2$ | 4 | Area = $(\pi/2)A$; FWHM2 is reset to FWHM1 when the formulas are rewritten |
| LN | A S P | scale | 4 | $w$ is a log₁₀ width, so the maximum is at $x_0 + 1$ eV; no $1/(x - x_0)$ factor; constant for $x \le x_0$ |
| F | A S P | asymptotic level | 4 | The area diverges; set CY9 = Fano to drop the CW10 end points from χ² |
| DSL | A S P | area of the Lorentzian half | 4 | Doniach–Šunjić tail for $x > x_0$ |
| DS | A | scale | 4 | Uses $(1 + u/w)$, which gives #NUM! for $u < -w$; std and pub treat DS as L |
| CN, SN | A | amplitude | 3 | $w$ is the period |

Row 7 is forced to 0 for G, TG, EG and LN, and to 1 for L, DS, DSL, SL, F and V.

## Fit measures

$O$ = data, $E$ = peaks + background, $R = O - E$, $N$ = points in the fit range, $p$ = CW16 (number of peak parameters only).

$$B_{14} = \sum_i \frac{(O_i - E_i)^2}{O_i},\qquad \chi^{2*} = \frac{B_{14}}{N - p},\qquad \mathrm{Abbe} = \frac{\tfrac12\sum (R_{i+1} - R_i)^2}{\sum R_i^2},\qquad R = \frac{\sum R_i}{\sum O_i}$$

$$\bar R^2 = 1 - \frac{\sum R_i^2}{\sum (O_i - \bar O)^2}\cdot\frac{N - 2}{N - 2 - p}$$

| Cell | Measure | Editions |
|:--|:--|:--|
| B14 | Neyman-type χ², the Solver target. No σ and no degrees of freedom. The division by $O_i$ is dropped when the data minimum is ≤ 0 | A S P |
| B26 | $\chi^{2*}$; counts peak parameters only, also in ABG mode | A S P |
| B27 | Abbe criterion, ≈ 1 for uncorrelated residuals, small for a systematic misfit | A |
| B28 | R-factor (fractional misfit); sums signed residuals | A |
| B29 | adjusted R², with the mean $\bar O$ (CW18) taken over all data rows, not just the fit range | A |

In adv, CW11 = `absolute` uses $\lvert O - E\rvert / O$, and A14 = `Solve Abbe` makes B14 = 1 − Abbe.

**Ratio and BE-difference links.** Amplitude ratios (row 19) and BE differences (row 20) enter Solver as fixed numbers. FitCurve re-solves until each is met within a2 (B2 = 1e-4 with Shirley, otherwise 0.01), or until CW17 passes (10). With Shirley the loop usually runs to the limit. The check divides by the group's first peak, while the constraint uses the peak with the largest ratio.

## Peak areas

$$\mathrm{S.Area} = \frac{\mathrm{P.Area}}{\mathrm{RSF}},\qquad \mathrm{N.Area} = \frac{\mathrm{P.Area}}{\mathrm{RSF_{corr}}},\qquad \mathrm{RSF_{corr}} = f_n\left[1 + P\,\beta\,\tfrac12\left(3\cos^2\theta - 1\right)\right]\mathrm{RSF}\;KE^{m}\;\mathrm{CAE}\left[\frac{a^2}{a^2 + (KE/\mathrm{CAE})^2}\right]^{b}$$

The factors, in order: angular asymmetry, inelastic mean free path ($\propto KE^m$), and analyser transmission at pass energy CAE.

| Symbol | Cell |
|:--|:--|
| P. Area | row 15 = $A$ (row 6). It is the true area only for G, L, GL, TG, TGL, EG and V |
| S. Area, N. Area | rows 16, 17 |
| RSF | row 14 (from the database, corrected by cross-section at your photon energy) |
| RSF_corr | row 24 |
| $f_n$ | CW15: 0.01, 2e-4, 1e-4 for gratings 1–3; 1e-3 for Al Kα |
| $P$ | CY10: −0.5 unpolarised, 1 polarised |
| $\beta$ | row 12 |
| $KE$ | row 3 |
| $m$, CAE, $a$, $b$, $\theta$ | B21, B19, B22, B23, B24 (θ in degrees) |

XAS and `ME/eV` data use RSF_corr = 1.

T.I., S.I. and N.I. (rows 21–23) repeat the three areas by trapezoid integration of each peak column. Each segment is taken in absolute value, so negative lobes (CN, SN, F, DS) add instead of cancelling.

## Things to know

Most fitting problems found in the 9 series came from how Solver treats the sheet, not from the background equations.

### Solver

- **Text in the variable range stops the fit silently.** Solver returns code 13 and changes nothing, and the macro does not report it. Keep labels out of B:C and the peak block. Through 9.08 the labels in column D did exactly this, so no active-background fit ran; 9.09 fixed it (`ABG_Vars`). The Shape row shows "Gauss" or "Lorentz" only after a fit. The macro turns it back into 0, 0.5 (GL, TGL) or 1 before solving.
- **Code 20 means conflicting limits.** For example, a peak BE typed as 4568 instead of 456.8, against 451–471 eV limits and a BE-difference link, made every fit on that sheet infeasible.
- **"Fix this cell" constraints are worth testing.** Many of them (SolverAdd with Relation 2) pass the cell itself rather than its value: B2:B10 in Shirley + ABG, B2:B7 in slope, B2:B5 and C3:C5 in active NS, and bold cells. If Solver stores that as a reference, the constraint reads Bk = Bk and does not fix the cell. C4/C5 and $s_i$ use the value and are safe.
- **Formula cells in the variable range become constants during the solve**, without an error. Derived cells (C4 $s$, B7 $k_{\mathrm{slope}}$) are therefore rewritten after every fit.
- Solver return codes seen in testing: 0 or 1 = solved, 13 = error in model (text in the variable range), 20 = bounds allow no freedom.

### Excel formulas

- Excel applies a leading minus before `^`: `EXP(-(x)^2)` is $e^{+x^2}$. The NS kernel is written `EXP(-1*(...)^2)` for that reason. Keep this in mind if you edit a formula by hand.
- Excel's `LOG` is base 10, so the LN form's width is a log₁₀ width, and its maximum sits 1 eV above $x_0$.
- SL, LN and DSL split at the $x_0$ that held when the formulas were written, not at the current $x_0$ during the Solver run. If a peak moves far during a fit, the split point stays behind until the macro rewrites the peak formulas.
- The DSL halves meet at $x_0$ only when $\Gamma(1-\alpha)\cos(\pi\alpha/2) = (w/2)^{-(1+\alpha)}$, for example $\alpha = 0$ and $w = 2$ eV. Otherwise the curve steps at $x_0$, as the figure shows for $w$ = 1 eV.
- The range guards on $\alpha$ and $\eta$ are written as chained comparisons and never fire. $\eta$ is still bounded by the shape limits CY6/CY7; check $\alpha$ by eye.
- `debugf` rewrites the corrected RSF (row 24) with $P = -0.5$ written into the formula, not the CY10 reference used when the Fit_ sheet is built. On polarised (synchrotron) data, check row 24 after `debugf`.

### Static and active, new fit and refit

- Only NS and Slope have a background-only pre-fit. In active mode it runs only for a new fit (CW8 ≤ 0), and a refit keeps the previous active parameters. In static mode it runs on every fit. Changing A1:C1 starts a new fit.
- Static modes build $P$ from the data. Active modes convolve the fitted peaks and refit the background with the peaks.
- Peak-Shirley is always active and gives each peak its own $s_i$. It does not use the single-$s$ formula of Shirley + ABG.
- The iterative Shirley stop test uses the signed mean change, so positive and negative changes can cancel. At the iteration limit the last iterate is kept without a warning.

### Narrow Shirley in practice

- With the 9.09 raw-data Tougaard, the Tougaard term already held the whole step and took it over from the NS through $r_T$. The 9.10 convolution Tougaard removes that overlap.
- Test on a Ti 2p window (451–471 eV, 8 peaks) with the 9.10 formulas: Solver fitted $B$ from 3,182 to 5,625 eV², χ² fell from 9,414 to 8,038, and the NS carried most of the step.
- On a 20 eV window, $T_w$ ran to the range edge and $s_d$ stayed at its lower limit (ΔE). The NS then equals an ordinary Shirley. $T_w$ and $s_d$ need a window that extends past where the background stops rising. The Au 4f figure above shows the same behaviour on a 25 eV window.
- NS pks (C10) is a setting, not a fitted value. Put satellites and plasmons last and set C10 to the number of photoemission peaks before them.

### Updating

Re-import the module into `PERSONAL.XLSB` after each release ([Installation guide](Installation_guide.md)). std and pub have no narrow-Shirley, slope, Peak-Shirley or active Polynomial-Shirley backgrounds.

The 9.09/9.10 background changes were checked by re-solving copies of a saved fit sheet with Solver and by numerical comparison with the convolution forms. The full macro was not run end to end in that test.

## References

| Reference | Used for | Status |
|:--|:--|:--|
| A. Herrera-Gomez et al., *J. Phys. Chem. C* **129**, 22624 (2025) | SVSC parameter $s$ (eq. 3), narrow Shirley (eqs. 4–5), Peak-Shirley, active-background approach | cited in the code |
| P. Thompson, D. E. Cox, J. B. Hastings, *J. Appl. Cryst.* **20**, 79 (1987) | pseudo-Voigt peak (Form V) | cited in the code |
| ISO 14976, surface chemical analysis — data transfer format (VAMAS) | VAMAS reader | cited in the code |
| D. A. Shirley, *Phys. Rev. B* **5**, 4709 (1972) | original Shirley background | standard source, check before citing |
| A. Proctor, P. M. A. Sherwood, *Anal. Chem.* **54**, 13 (1982) | iterated (Proctor–Sherwood) Shirley | standard source, check before citing |
| S. Tougaard, *Surf. Interface Anal.* **25**, 137 (1997) | universal cross-section with $B$, $C$, $D$ | standard source, check before citing |
| A. M. Salvi, J. E. Castle, *J. Electron Spectrosc. Relat. Phenom.* **95**, 45 (1998) | SVSC (Shirley–Végh–Salvi–Castle) background | standard source, check before citing |
| A. Herrera-Gomez et al., *Surf. Interface Anal.* **46**, 897 (2014) | slope background and active-background method | standard source, check before citing |
| [lmfit built-in models](https://lmfit.github.io/lmfit-py/builtin_models.html) | names and forms of the peak models, `lmfit` export | documentation |
