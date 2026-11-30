# Changelog

## Unreleased
- Repository set up: macros, `.gitignore`, `.gitattributes` (CRLF for `.mcr`), static checker, CI workflow.

## Macro history
- Fixed the first CST parse errors: `Imp` reserved word (`zimp`), `aS`/`As` clash (`alS`, `alA`, `beA`, `beS`),
  `Dim` in the middle of `Sub Main` in the array macros.
- Exp 1, 2b, 4, 5, 6, 7, 8 set up to follow the lab records (shape, sweep, monitors, reference values in the report).
- String parameters in the helper library passed `ByVal`.
- Exp 7 and Exp 8: 9000-cell mesh limiter.
