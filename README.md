# CST macros for the ECC-357 lab

CST Studio Suite (Microwave Studio) macros for the ECC-357 *Transmission Line, Waveguide and Antenna Design* lab.
Each macro designs one experiment, builds the model in CST's history list, sets ports, boundaries and monitors,
runs the time-domain solver and writes a text report with the analytical and simulated results.
Where a lab record was available, the model shape, sweep and monitors follow it, and the report prints the
record's numbers next to the simulated ones.

> **Status:** the macros have been checked statically (`tools/check_macros.py`) but have **not been run in CST yet**.
> Expect to paste a few CST error messages back and fix those lines one at a time.

## Experiments

| File | Experiment | Matched to a lab record |
|---|---|---|
| `Exp01_Coax.mcr` | Coaxial line | yes (er 4, a 1.7 mm, b 5 mm, 40 mm, 1-10 GHz) |
| `Exp02a_Stripline.mcr` | Stripline | no |
| `Exp02b_Microstrip.mcr` | Microstrip line | partly (sweep, board shape) |
| `Exp02c_CPW.mcr` | Coplanar waveguide | no |
| `Exp03_RectWaveguide.mcr` | Rectangular waveguide | no |
| `Exp04_CircWaveguide.mcr` | Circular waveguide | yes (tube shape, 0.5-5 GHz, 2.75 GHz surface current) |
| `Exp05_Dipole.mcr` | Dipole antenna | yes (copper, 1.5 m, 8 mm gap, 10-150 MHz) |
| `Exp06_RectPatch.mcr` | Rectangular patch | yes (2-3 GHz, farfield 2.4 GHz) |
| `Exp07_CircPatch.mcr` | Circular patch | yes (0-50 GHz, farfield 28.5 GHz); 9000-cell mesh limiter |
| `Exp08_CircPatchArray.mcr` | 2x1 circular patch array | shape and sweep only; 9000-cell mesh limiter |
| `Exp09_RectPatchArray.mcr` | Rectangular patch array | no |
| `Exp10_CircPatchArray.mcr` | Circular patch array (manual values) | no |

`macros/alt/Exp01_Coax_manual-values.mcr` is the earlier coax version built from the manual's values
(a = 1 mm, er = 2.2, 300 mm, 1 GHz) with loss extraction. See [docs/records.md](docs/records.md) for what was
read from each record and what was estimated.

## How to run

1. In CST: *File > New Project > Microwave & RF/Optical*, pick any template, finish the wizard.
   Leave the project **empty** and save it (the text report is written next to the project).
2. Copy the `.mcr` file into CST's macro folder, or open it in the macro editor (*Home > Macros*).
3. Run it. The macro asks for confirmation, builds the model, solves, and writes the report.
4. Run one macro per project. A second macro in the same project overlaps the first model.

## If CST reports an error

CST's Basic dialect is stricter than full VBA. Parse errors show up one at a time:
paste the message and the line it points to, fix that line, rerun. Typical causes already handled:
reserved words used as names (`Imp`, `aS`), `Dim` in the middle of a procedure, string expressions passed `ByRef`.

Likely remaining trouble spots: monitor and port command text, the VSWR curve calls (`Result1D`, `.AddToTree`),
result tree names such as `1D Results\S-Parameters\S1,1`.

Exp 1 builds a PEC background (`SetBackgroundPEC`). If CST rejects that line, set `usePecBg = False`
at the top of `Sub Main` to use a thin PEC shell instead.

## Mesh-cell limit (student licence)

`Exp07` and `Exp08` call `EnforceMeshLimit(9000#)` before the solver. It coarsens the hexahedral mesh until the
model has at most 9000 cells and reports the result. If the cells cannot be counted automatically it applies a
coarse 4-steps-per-wavelength mesh. Change the number in the call to use another limit.

## Checks without CST

```
python tools/check_macros.py
```

Looks for reserved-word names, mid-procedure `Dim`, duplicate declarations, a single `Sub Main`, balanced `If`
blocks and CRLF line endings. It runs on every push through `.github/workflows/check.yml`.

## Repository layout

```
macros/        the .mcr macros (CRLF line endings, enforced by .gitattributes)
macros/alt/    alternative versions
docs/          notes on the lab records and assumptions
tools/         static checker
```

Lab records from other students are not part of this repository (`records/` and `*.pdf` are git-ignored).
