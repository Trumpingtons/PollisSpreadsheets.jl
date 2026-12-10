"""
    PollisSpreadsheets

Julia functions in spreadsheet formulas, in Excel for Mac. `serve()` starts a small web server in the Julia
session; the add-in Pollis in Excel, put into Excel by `install_excel()`, calls it from the worksheet
functions `=JL.EVAL`, `=JL.CALL` and those registered with [`excel`](@ref) or [`@excel`](@ref).
"""
module PollisSpreadsheets

using HTTP, JSON3, Tables
using PrecompileTools: @setup_workload, @compile_workload
using Base64: base64encode
using Dates
using Random: RandomDevice
using SHA: sha256

export serve, stop, excel, @excel, install_excel, uninstall_excel, install_calc, uninstall_calc, range_table
export google_signin, google_signout, create_gsheet, gsheet_url, gsheet_info, write_gsheet, append_gsheet, write_cells,
	read_gsheet, read_cells, add_named_range, format_cells, color_scale, freeze_rows, add_chart

"""The port the server listens on by default."""
const DEFAULT_PORT = 2700

const ADDIN = joinpath(dirname(@__DIR__), "addin")
const WEB = joinpath(ADDIN, "web")
const ADDIN_ID = "82489170-3b89-4692-a89a-2a6881ca0489"
const ADDIN_FILE = "pollis-in-excel.xml"

# ---------------------------------------------------------------- registered functions

"""A Julia function shown in Excel as `=JL.<name>(...)`."""
struct ExcelFunction
	f::Any
	description::String
	args::Vector{String}
end

const FUNCTIONS = Dict{String,ExcelFunction}()
const OWN = ("EVAL", "CALL")

"""
    excel(f, name; description = "", args = nothing) -> String

Registers `f` as the worksheet function `=JL.<NAME>`, with a description and the names of its arguments
for Excel's formula bar (by default those of `f`'s first method). Excel sees it the next time it loads the
add-in, after it is quit and opened again. Returns the name in Excel, such as `"JL.TRIPLE"`.

```julia
excel(x -> 3x, "triple"; description = "Three times x.")
```
"""
function excel(f, name::AbstractString; description::AbstractString="", args=nothing)
	id = uppercase(name)
	occursin(r"^[A-Z][A-Z0-9_.]*$", id) ||
		throw(ArgumentError("`$name` can't be an Excel name: it may hold only letters, digits, `_` and `.`, and must start with a letter."))
	id in OWN && throw(ArgumentError("JL.$id is one of the add-in's own functions."))
	names = args === nothing ? argument_names(f) : collect(String, args)
	FUNCTIONS[id] = ExcelFunction(f, String(description), names)
	"JL.$id"
end

function argument_names(f)
	ms = methods(f)
	isempty(ms) && return String[]
	m = first(ms)
	names = Base.method_argnames(m)[2:end]
	[s === Symbol("#unused#") || s === Symbol("") ? "arg$i" : String(s) for (i, s) in enumerate(names)]
end

"""
    @excel function f(x, y) ... end
    @excel "Description for the formula bar." function f(x, y) ... end
    @excel f(x) = ...

Defines the function and registers it as `=JL.F(x, y)`, with the names of its arguments, as
[`excel`](@ref) does.
"""
macro excel(args...)
	description, definition = if length(args) == 2 && args[1] isa AbstractString
		args[1], args[2]
	elseif length(args) == 1
		"", args[1]
	else
		throw(ArgumentError("use: @excel [\"description\"] function f(x, y) ... end"))
	end
	definition isa Expr && definition.head in (:function, :(=)) ||
		throw(ArgumentError("@excel takes a function definition"))
	signature = definition.args[1]
	while signature isa Expr && signature.head === :where
		signature = signature.args[1]
	end
	signature isa Expr && signature.head === :call && signature.args[1] isa Symbol ||
		throw(ArgumentError("@excel takes a function with a name, such as `function f(x) ... end`"))
	name = signature.args[1]
	positional = filter(a -> !(a isa Expr && a.head === :parameters), signature.args[2:end])
	names = [macro_argument_name(a, i) for (i, a) in enumerate(positional)]
	quote
		$(esc(definition))
		$(excel)($(esc(name)), $(String(name)); description=$description, args=$names)
	end
end

macro_argument_name(a::Symbol, i) = String(a)
function macro_argument_name(a::Expr, i)
	a.head in (:kw, :...) && return macro_argument_name(a.args[1], i)
	a.head === :(::) && length(a.args) == 2 && return macro_argument_name(a.args[1], i)
	"arg$i"
end

# ---------------------------------------------------------------- values from and to Excel

"""
Turns a value from Excel into Julia: a range comes as rows, and a range of numbers becomes a
`Matrix{Float64}`, a single cell a scalar, an empty cell `missing`. Excel holds every number as a
`Float64`, whole numbers too.
"""
function from_excel(x)
	if x isa AbstractVector
		rows = [[from_excel(v) for v in row] for row in x]
		m = permutedims(reduce(hcat, rows))
		size(m) == (1, 1) && return m[1, 1]
		all(v -> v isa Real && !(v isa Bool), m) && return Float64.(m)
		return m
	end
	x isa AbstractString && isempty(x) && return missing
	x isa Integer && !(x isa Bool) && return Float64(x)
	x isa AbstractString && return String(x)
	x
end

cell(x::Bool) = x
cell(x::Real) = isfinite(x) ? Float64(x) : string(x)
cell(x::AbstractString) = String(x)
cell(::Nothing) = ""
cell(::Missing) = ""
cell(x::Symbol) = String(x)
cell(x) = repr(x)

const SCALARS = Union{Number,AbstractString,Missing,Nothing,Symbol}

"""
Turns a Julia result into the rows Excel spills: a vector becomes a column, a matrix its rows, a
table (any table of Tables.jl, such as a NamedTuple of vectors) a header row and its rows.
"""
function to_excel(x)
	if x isa AbstractMatrix
		isempty(x) && return [Any[""]]
		return [Any[cell(x[i, j]) for j in axes(x, 2)] for i in axes(x, 1)]
	elseif !(x isa AbstractVector{<:SCALARS}) && !(x isa Tuple) && Tables.istable(x)
		columns = Tables.columntable(x)
		header = Any[String(k) for k in keys(columns)]
		isempty(header) && return [Any[""]]
		n = length(first(values(columns)))
		return vcat([header], [Any[cell(c[i]) for c in values(columns)] for i in 1:n])
	elseif x isa AbstractVector || x isa Tuple
		isempty(x) && return [Any[""]]
		return [Any[cell(v)] for v in x]
	end
	[Any[cell(x)]]
end

"""
    range_table(m)

A table, a NamedTuple of vectors, from a range of the sheet whose first row holds the names of its
columns, as `JL.CALL` passes it.

```julia
range_table(Any["city" "population"; "Oxford" 162100.0; "Bruges" 118000.0])
# (city = ["Oxford", "Bruges"], population = [162100.0, 118000.0])
```
"""
function range_table(m::AbstractMatrix)
	size(m, 1) >= 1 || throw(ArgumentError("a range with a header row is needed"))
	names = Tuple(Symbol(string(v)) for v in m[1, :])
	columns = Tuple(identity.(m[2:end, j]) for j in axes(m, 2))
	NamedTuple{names}(columns)
end

# ---------------------------------------------------------------- the server's state and requests

mutable struct State
	server::Any
	port::Int
	mod::Module
end

const STATE = State(nothing, DEFAULT_PORT, Main)

base_url(port=STATE.port) = "http://localhost:$port"

function evaluate(code::AbstractString, mod::Module=STATE.mod)
	result = nothing
	for ex in Meta.parseall(code).args
		ex isa LineNumberNode && continue
		result = Base.invokelatest(Core.eval, mod, ex)
	end
	result
end

"""
The function a cell names: one registered with `excel`, or a Julia name such as `eigvals` or
`LinearAlgebra.eigvals`. A name that starts with a module not loaded yet loads it first, as
`import LinearAlgebra` would.
"""
function resolve(name::AbstractString, mod::Module=STATE.mod)
	id = uppercase(name)
	haskey(FUNCTIONS, id) && return FUNCTIONS[id].f
	parts = split(name, '.')
	if length(parts) > 1 && all(Base.isidentifier, parts)
		root = Symbol(parts[1])
		if !isdefined(mod, root)
			Base.identify_package(String(root)) === nothing &&
				throw(ArgumentError("$root is not installed in the active Julia environment ($(Base.active_project()))."))
			Base.invokelatest(Core.eval, mod, Expr(:import, Expr(:., root)))
		end
	end
	evaluate(name, mod)
end

call(name::AbstractString, args) = Base.invokelatest(resolve(name), map(from_excel, args)...)

"""
What one call of a cell gives: its value as the rows Excel spills, or the error Julia gave.
"""
function outcome(f)
	try
		(ok=true, value=to_excel(f()))
	catch e
		e = e isa LoadError ? e.error : e
		@debug "Pollis in Excel: Julia error" exception = (e, catch_backtrace())
		(ok=false, error=sprint(showerror, e))
	end
end

answer(f) = JSON3.write(outcome(f))

"""
One call of a batch: `code` for `JL.EVAL`, or `name` and `args` for `JL.CALL` and the registered functions.
"""
run_call(c) = haskey(c, :code) ? evaluate(c.code) : call(c.name, get(c, :args, ()))

"""
The answers to the calls Excel made in one recalculation, sent together by the add-in, in their order: one
call's error leaves the others' answers as they are.
"""
batch_answers(calls) = JSON3.write((answers=[outcome(() -> run_call(c)) for c in calls],))

# ---------------------------------------------------------------- the add-in's files

function metadata()
	result = (type="any", dimensionality="matrix")
	options = (requiresAddress=true,)
	own = [
		(id="EVAL", name="EVAL", description="Evaluates Julia code and returns its value.",
			parameters=[(name="code", description="Julia code as text, such as \"sqrt(2)\".", type="any")],
			result=result, options=options),
		(id="CALL", name="CALL", description="Calls a Julia function with values or ranges of the sheet.",
			parameters=[(name="function", description="The name of a Julia function, such as \"eigvals\".", type="string"),
				(name="arguments", description="Values or ranges, each passed as an argument.", type="any",
					dimensionality="matrix", optional=true, repeating=true)],
			result=result, options=options),
	]
	user = [(id=id, name=id, description=f.description,
		parameters=[(name=a, description=a, type="any", dimensionality="matrix") for a in f.args],
		result=result, options=options) for (id, f) in sort!(collect(FUNCTIONS); by=first)]
	JSON3.write((functions=vcat(own, user),))
end

function functions_js()
	registered = [(id=id, arity=length(f.args)) for (id, f) in sort!(collect(FUNCTIONS); by=first)]
	read(joinpath(WEB, "functions.js"), String) * "\nassociateUserFunctions($(JSON3.write(registered)));\n"
end

const TYPES = Dict(".html" => "text/html; charset=utf-8", ".js" => "text/javascript; charset=utf-8",
	".json" => "application/json", ".png" => "image/png", ".xml" => "text/xml")

respond(status, type, body) = HTTP.Response(status, ["Content-Type" => type, "Cache-Control" => "no-store"], body)

body_bytes(req) = req.body isa AbstractVector{UInt8} ? req.body : hasproperty(req.body, :data) ? req.body.data : UInt8[]

function handle(req::HTTP.Request)
	target = HTTP.URI(req.target).path
	if req.method == "POST"
		body = JSON3.read(body_bytes(req))
		target == "/eval" && return respond(200, TYPES[".json"], answer(() -> evaluate(body.code)))
		target == "/call" && return respond(200, TYPES[".json"], answer(() -> call(body.name, body.args)))
		target == "/batch" && return respond(200, TYPES[".json"], batch_answers(body.calls))
	elseif target == "/functions.json"
		return respond(200, TYPES[".json"], metadata())
	elseif target == "/functions.js"
		return respond(200, TYPES[".js"], functions_js())
	elseif target == "/status"
		return respond(200, TYPES[".json"], JSON3.write((julia=string(VERSION), functions=sort!(collect(keys(FUNCTIONS))))))
	else
		file = normpath(joinpath(WEB, lstrip(target, '/')))
		if startswith(file, WEB) && isfile(file)
			return respond(200, get(TYPES, splitext(file)[2], "application/octet-stream"), read(file))
		end
	end
	respond(404, "text/plain", "Not found: $target")
end

function handle_safely(req::HTTP.Request)
	try
		handle(req)
	catch e
		respond(500, "text/plain", sprint(showerror, e))
	end
end

# ---------------------------------------------------------------- the warm-up

"""
Practice requests, of each kind Excel sends, with no side effect in the module cells evaluate code in.
"""
const PRACTICE = [
	("/eval", (code="1 + 1",)),
	("/call", (name="+", args=[[[1, 2], [3, 4]], 2.5])),
	("/batch", (calls=[(code="sqrt(2)",), (name="+", args=[[["a"]], 1]), (name="*", args=[[[1.5, 2]], [[3], [4]]])],)),
]

"""
Passes the practice requests through the server's code, so that Excel's first calls do not wait while
Julia compiles it.
"""
function warm_up()
	for (target, body) in PRACTICE
		handle(HTTP.Request("POST", target, ["Content-Type" => "application/json"], JSON3.write(body)))
	end
	for target in ("/functions.json", "/functions.js", "/status")
		handle(HTTP.Request("GET", target))
	end
	nothing
end

# ---------------------------------------------------------------- the startup file

const STARTUP_TEMPLATE = """
# The startup file of Pollis in Excel: Julia code run when the server starts, before Excel calls it.
# It belongs to the server, not to a workbook: every workbook open in Excel calls the same server.
# Load here the packages the workbooks use, and register your own functions, so every cell finds
# them, whatever order Excel calculates the cells in.

using LinearAlgebra

@excel "Adds two values or ranges, element by element." function add(x, y)
	x .+ y
end
"""

"""
Runs a startup file in `mod`, after writing the template there if the file is not there yet.
"""
function run_startup(file::AbstractString, mod::Module)
	if !isfile(file)
		mkpath(dirname(file))
		write(file, STARTUP_TEMPLATE)
		@info "Pollis in Excel: wrote a startup file at $file"
	end
	Base.invokelatest(Core.eval, mod, :(using PollisSpreadsheets))
	Base.include(mod, file)
	file
end

# ---------------------------------------------------------------- serving

"""
    serve(; port = 2700, startup = ENV["POLLIS_EXCEL_STARTUP"], mod = Main)

Starts the server Excel calls, in the background, so the Julia session stays free: code that cells
evaluate runs in `mod`, and functions defined there are what `JL.CALL` finds. `startup` names a startup
file run first, with the packages to load and the functions to register; a template is written there
if it is missing. Practice requests then pass through the server's code, so that Excel's first calls do
not wait while Julia compiles it. A server already running is stopped first.
"""
function serve(; port::Integer=DEFAULT_PORT, startup=get(ENV, "POLLIS_EXCEL_STARTUP", nothing), mod::Module=Main)
	stop()
	STATE.port = port
	STATE.mod = mod
	startup === nothing || run_startup(startup, mod)
	# Again at each start, as the packages the startup file loads may have made Julia compile it afresh
	warm_up()
	STATE.server = HTTP.serve!(handle_safely, "127.0.0.1", port)
	@info "Pollis in Excel: Julia answers Excel at $(base_url())"
	nothing
end

"""
    stop()

Stops the server, if one is running.
"""
function stop()
	STATE.server === nothing && return nothing
	close(STATE.server)
	STATE.server = nothing
	nothing
end

# ---------------------------------------------------------------- the add-in in Excel

"""The folder Excel for Mac loads add-ins in development from."""
addin_folder() = joinpath(homedir(), "Library", "Containers", "com.microsoft.Excel", "Data", "Documents", "wef")

function manifest(port=STATE.port)
	replace(read(joinpath(ADDIN, "manifest.template.xml"), String), "{{BASE}}" => base_url(port), "{{ID}}" => ADDIN_ID)
end

"""
    install_excel(; port = 2700) -> String

Puts the add-in Pollis in Excel into Excel for Mac, for the server on `port`, and returns its file. Quit
and reopen Excel, then open it with Add-ins on the Home tab. macOS only: Excel for Windows loads its
add-ins in development from a shared folder instead.
"""
function install_excel(; port::Integer=STATE.port)
	Sys.isapple() || throw(ErrorException("install_excel puts the add-in into Excel for Mac; on other systems, load addin/manifest.template.xml as Excel's documentation describes."))
	folder = addin_folder()
	mkpath(folder)
	file = joinpath(folder, ADDIN_FILE)
	write(file, manifest(port))
	file
end

"""
    uninstall_excel() -> Bool

Takes the add-in out of Excel for Mac; true if it was there. Excel drops it once it is quit and reopened.
"""
function uninstall_excel()
	file = joinpath(addin_folder(), ADDIN_FILE)
	isfile(file) || return false
	rm(file)
	true
end

include("calc.jl")
include("google.jl")

# ---------------------------------------------------------------- precompiling

# The server's code compiled with the package, so that it is ready when Excel first calls; code is evaluated in
# this module here, as Main cannot be changed while a package precompiles
@setup_workload begin
	@compile_workload begin
		mod = STATE.mod
		STATE.mod = @__MODULE__
		try
			warm_up()
		finally
			STATE.mod = mod
		end
	end
end

end
