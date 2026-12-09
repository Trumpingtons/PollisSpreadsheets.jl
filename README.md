# PollisSpreadsheets.jl

Julia functions in spreadsheet formulas: in Excel for Mac, through the add-in Pollis in Excel.

PollisSpreadsheets runs a small web server in your Julia session, and an Office add-in, Pollis in Excel, calls it from Excel for Mac:

- `=JL.EVAL("using LinearAlgebra")` runs Julia code.
- `=JL.CALL("eigvals"; A1:B2)` passes a range to a Julia function as a matrix and spills its result.
- `@excel function f(x, y) ... end` makes your own function a worksheet function, `=JL.F(A1; B1)`, with help in the formula bar.
- Tables of Tables.jl come back with a header row; `range_table` reads a range with one.

The separator of arguments is `;` or `,`, as Excel's settings say.

## Installation

```julia
using Pkg
Pkg.Registry.add(url = "https://github.com/Trumpingtons/PollisRegistry.git")
Pkg.add("PollisSpreadsheets")
```

## Quick start

```julia
using PollisSpreadsheets
serve()            # Julia answers Excel at http://localhost:2700
install_excel()    # puts Pollis in Excel into Excel for Mac
```

Quit and reopen Excel, open Pollis in Excel with Add-ins on the Home tab, and type `=JL.EVAL("sqrt(2)")` in a cell.

## Documentation

The vignette, `vignette/PollisSpreadsheets.tex`, describes the functions, the startup file, tables and the limits. In Pollis, Compose › Spreadsheets › Create a Julia Excel Add-On does each step.

The design follows CallFromExcel.jl by Philip Swannell, which brings Julia to Excel for Windows.

## Licence

MIT.
