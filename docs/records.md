# Lab records and assumptions

Shapes follow the model pictures in the records; sweeps, monitors and printed reference values follow the plots.
Nothing has been run in CST. The records show plots and pictures but almost no dimensions, so some values are
estimates (marked below).

| Macro | Record | Shape and surroundings | Values |
|---|---|---|---|
| `Exp01_Coax` | coax record | dielectric cylinder and inner conductor in a square box, PEC background, full-face ports | er 4, a 1.7 mm, b 5 mm (from Z0 = 32.36 ohm, wave impedance 188.37 ohm), 40 mm (z = -20..20), 1-10 GHz, port-mode plots at 5.5 GHz |
| `Exp02b_Microstrip` | microstrip record | FR-4 board, thin strip, ground, two end ports, open space | manual's er/h/W, 40 x 30 mm board (estimate), 1-10 GHz |
| `Exp04_CircWaveguide` | circular waveguide record | cylindrical tube with wall, two ports | a = 2 cm, 0.5-5 GHz, surface current at 2.75 GHz |
| `Exp05_Dipole` | dipole record | two copper rods with a gap, discrete port, open space | 1.5 m, gap 8 mm, 10-150 MHz, monitors at 150 MHz; wire radius 10 mm (estimate from the picture) |
| `Exp06_RectPatch` | rectangular patch record | olive board twice the patch size, inset notch, finite ground (open below) | er 2.2, h 1.6 mm (estimate from the -0.32 dB radiation efficiency), patch from the design equations at 2.4 GHz, 2-3 GHz |
| `Exp07_CircPatch` | circular patch record | mint board, yellow patch, straight strip to the board edge, finite ground | r 2.08 mm, 6 x 6 mm, h 0.6 mm, er 2.2 lossless (from the picture), 0-50 GHz, strip 0.32 mm (estimate) |
| `Exp08_CircPatchArray` | circular array record | pink FR-4 board, two circles with inset feeds, T-bus, input stub to the board edge | manual dimensions (the record lists none), 1-10 GHz |

## Reference values printed by the macros

* Coax: Z0 32.3603 ohm, wave impedance 188.367 ohm, beta 230.54 1/m at 5.5 GHz; S11 between -59 and -71 dB.
* Circular waveguide: S11 between -55 and -105 dB over 0.5-5 GHz; surface current maximum 10.8159 A/m at 2.75 GHz.
* Dipole: S11 minimum -15.42 dB at 93.02 MHz; at 150 MHz e-field maximum 1925.05 V/m, surface current 0.643782 A/m,
  main lobe 2.66 dBi with 61.5 degree width.
* Rectangular patch: S11 minimum about -11.6 dB near 2.48 GHz; farfield at 2.4 GHz 6.754 dBi, rad. efficiency -0.3183 dB,
  total efficiency -4.179 dB.
* Circular patch: S11 minimum -33.70 dB at 26.45 GHz; farfield at 28.5 GHz 6.196 dBi, rad. efficiency 0.0491 dB,
  total efficiency -0.6924 dB.
* Circular array: S11 about -14.7 dB at 1 GHz, minimum -15.9 dB at 6.02 GHz, sharp rise to -0.5 dB at 7.5 GHz.

## Tuning

If a patch dip lands away from the record, scale the patch length or radius: a 1 % change in size moves the
resonance about 1 %.
