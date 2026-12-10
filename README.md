# PollisSpreadsheets.jl

Julia in spreadsheets: functions in the formulas of Excel for Mac and LibreOffice Calc, and Google Sheets written and read from Julia.

**Excel for Mac.** A small web server in your Julia session answers the add-in Pollis in Excel:

- `=JL.EVAL("using LinearAlgebra")` runs Julia code; `=JL.CALL("eigvals"; A1:B2)` passes a range as a matrix and spills the result.
- `@excel function f(x, y) ... end` makes `=JL.F(A1; B1)`, with help in the formula bar.

**LibreOffice Calc.** The same server answers Pollis in Calc, Basic functions that `install_calc` adds to LibreOffice: `=JL_EVAL("sqrt(2)")`, `=JL_CALL("eigvals"; A1:B2)` and `=JL_F(A1; B1)`.

**Google Sheets.** Through Google's Sheets API, after a sign-in with your own OAuth client (type Desktop app):

- `write_gsheet`, `append_gsheet` and `read_gsheet` move Tables.jl tables; `write_cells` and `read_cells` move ranges and formulas, which Google computes at once.
- `add_named_range`, `format_cells`, `color_scale`, `freeze_rows` and `add_chart` leave names, formats and charts.

## Installation

```julia
using Pkg
Pkg.Registry.add(url = "https://github.com/Trumpingtons/PollisRegistry.git")
Pkg.add("PollisSpreadsheets")
```

## Quick start

```julia
using PollisSpreadsheets
serve(); install_excel()   # then reopen Excel and open Pollis in Excel from Add-ins
install_calc()             # with LibreOffice quit

google_signin()            # GOOGLE_CLIENT_ID and GOOGLE_CLIENT_SECRET in ENV
id = create_gsheet("Results")
write_gsheet(id, (x = [1, 2], y = [3.5, 4.5]))
read_gsheet(id)
```

## Documentation

The vignette, `vignette/PollisSpreadsheets.tex`, describes the functions and their limits. In Pollis: Compose › Spreadsheets › Create a Julia Excel Add-On, Create a Julia LibreOffice Calc Add-On, and Write and Import Google Sheets.

The Excel design follows CallFromExcel.jl by Philip Swannell, for Excel for Windows.

## Licence

MIT.
