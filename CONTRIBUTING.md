# Contributing

The VBA code lives as text files in `Source/`: one `.bas` per module, one `.cls` per class and one
`.frm` (+ `.frx`) per form. `build/build.ps1` builds the add-in from them and `build/export.ps1`
brings back the changes made in the VBA editor. See `build/README.md`.

## Before a pull request

0. Check the sources: `python tests/lint_vba.py` (Python 3 alone). It finds a missing line
   continuation, which Excel imports without a word and then refuses to compile.
1. Build: `powershell -ExecutionPolicy Bypass -File build\build.ps1`.
2. Run every self test on the built add-in:
   `powershell -ExecutionPolicy Bypass -File build\selftest.ps1 -Addin dist\XLRisk.xlam`.
   It takes several minutes. While working on one version add `-Group "Version 1.3"`.
3. Run the reference scripts in `tests/reference/` with Python 3 (they need no packages).
4. If you touched the manual or the examples: `python docs/build_manual.py` and
   `python examples/build_examples.py` (they need `openpyxl`; the manual also `Pillow`).
5. Update `CHANGELOG.md`, the manual (`docs/build_manual.py`), the README and the count of self tests.

A change needs a self test. The tests compare against exact values: a moment of a distribution,
a published value, a result computed outside Excel.

## How VBA bites here

These cost hours in version 1.3. They are not in the manuals.

- **VBA compiles a procedure the first time it runs**, not when the file is imported. A procedure
  that is never called can hold a compile error for years. When Excel calls a user defined function
  that does not compile, the cell shows `#NAME!` and nothing else. Run every procedure at least
  once: the self tests are the place.
- **A variable named `Scale` does not compile** in a standard module, and the error only appears
  when the procedure first runs. Other words that VBA uses as statements (`Width`, `Print`, `Line`...)
  may behave the same: that was not tested. If a function answers `#NAME!` and exists, look for a
  reserved word in its declarations.
- **Module level variables go before the first procedure.** A `Public x As Long` written after a
  procedure declares nothing, and the module that uses `x` answers "Variable not defined" only
  when it runs.
- **`Workbook` has no `Evaluate` method.** It is a method of `Application`, `Worksheet` and `Chart`.
  The call fails with error 438 at run time, not at compile time, when the variable is of type
  `Workbook` and compile on demand is on.
- **A function that returns `CVErr` has to be declared `As Variant`.** Declared `As Double`, the
  assignment raises error 13 inside VBA. Excel shows `#VALUE!` in the cell, so nobody notices,
  but from VBA (`Worksheet.Evaluate`, as Swap Functions does) it is an unhandled error.
- **A `Range` is not always what `Evaluate` returns.** A reference to empty cells comes back as an
  array of empty values; count numbers, never elements.
- **A pointer saved in the file is a dangling address in the next session.** The ribbon pointer is
  stored with the id of the process that owns it; do not use it from any other.
- **Message boxes stop a script.** The engine tells the user through `Inform` (`UserInterface`), which
  the self tests silence. A new `MsgBox` in the engine is a script that never ends.
- Keep the VBA files as Windows-1252 text with CRLF line endings (`.gitattributes` keeps the bytes
  exactly as committed): write ASCII only, and check the line endings if a tool rewrites a file.

## Style

- Comments and names explain why, in the tone of the existing code. User messages in English; the
  manual and the examples are in Spanish.
- Public functions that Excel can call are worksheet functions: give them a description in
  `FunctionDescriptions` and add them to `RiskFunctionList` or `ResultFunctionList`.
- Every number shown to the user comes from a test or from a reference script.
