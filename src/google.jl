# ---------------------------------------------------------------- Google Sheets
# Google Sheets through its web API (Sheets API v4), with HTTP.jl: a sign-in with Google's OAuth 2.0 for desktop
# applications, kept in a file only its owner can read and renewed on its own; values written and read as Tables.jl
# tables, matrices or single cells; named ranges, formats, colour scales, frozen rows and charts.

"""The addresses of Google's services, as references so that tests can point them at a local server."""
const SHEETS_API = Ref("https://sheets.googleapis.com/v4/spreadsheets")
const GOOGLE_AUTH = Ref("https://accounts.google.com/o/oauth2/v2/auth")
const GOOGLE_TOKEN = Ref("https://oauth2.googleapis.com/token")
const GOOGLE_REVOKE = Ref("https://oauth2.googleapis.com/revoke")
const GOOGLE_SCOPE = "https://www.googleapis.com/auth/spreadsheets"

"""The file the sign-in is kept in: the client ID and the refresh token, readable by its owner only."""
const TOKEN_FILE = Ref(joinpath(homedir(), ".pollis", "google", "token.json"))

mutable struct GoogleSession
	access::String
	expires::Float64
	secret::String
end
const SESSION = GoogleSession("", 0.0, "")

url_base64(bytes) = rstrip(replace(base64encode(bytes), '+' => '-', '/' => '_'), '=')

function open_in_browser(url::AbstractString)
	try
		if Sys.isapple()
			run(`open $url`; wait = false)
		elseif Sys.iswindows()
			run(`rundll32 url.dll,FileProtocolHandler $url`; wait = false)
		else
			run(`xdg-open $url`; wait = false)
		end
	catch
	end
end

"""Opens an address in the browser; a reference, so that tests can follow the sign-in without one."""
const OPEN_BROWSER = Ref{Function}(open_in_browser)

function client_secret()
	secret = isempty(SESSION.secret) ? get(ENV, "GOOGLE_CLIENT_SECRET", "") : SESSION.secret
	isempty(secret) && error("Google Sheets: no client secret. Set ENV[\"GOOGLE_CLIENT_SECRET\"] (Pollis sets it from the Credentials line of Write and Import Google Sheets), or pass client_secret to google_signin.")
	secret
end

function token_request(form::Dict)
	response = HTTP.request("POST", GOOGLE_TOKEN[], ["Content-Type" => "application/x-www-form-urlencoded"],
		HTTP.URIs.escapeuri(form); status_exception = false)
	reply = JSON3.read(body_bytes(response))
	if response.status != 200
		message = get(reply, :error_description, get(reply, :error, "status $(response.status)"))
		error("Google Sheets: the sign-in failed: $message")
	end
	reply
end

function keep_access(reply)
	SESSION.access = String(reply.access_token)
	SESSION.expires = time() + get(reply, :expires_in, 3600)
end

read_token_file() = isfile(TOKEN_FILE[]) ? JSON3.read(read(TOKEN_FILE[], String)) : nothing

function write_token_file(client_id, refresh_token)
	folder = dirname(TOKEN_FILE[])
	mkpath(folder)
	Sys.iswindows() || chmod(folder, 0o700)
	write(TOKEN_FILE[], JSON3.write((client_id = client_id, refresh_token = refresh_token, scope = GOOGLE_SCOPE)))
	Sys.iswindows() || chmod(TOKEN_FILE[], 0o600)
end

"""An access token for the Sheets API: the one held, or a new one from the refresh token of the sign-in."""
function access_token()
	SESSION.expires - 60 > time() && return SESSION.access
	saved = read_token_file()
	saved === nothing && error("Google Sheets: not signed in. Run google_signin() first.")
	reply = try
		token_request(Dict("client_id" => String(saved.client_id), "client_secret" => client_secret(),
			"refresh_token" => String(saved.refresh_token), "grant_type" => "refresh_token"))
	catch e
		e isa ErrorException && occursin("sign-in failed", e.msg) ?
			error("Google Sheets: the sign-in has expired or was withdrawn. Run google_signin() again. ($(e.msg))") : rethrow()
	end
	keep_access(reply)
	SESSION.access
end

"""
    google_signin(; client_id = ENV["GOOGLE_CLIENT_ID"], client_secret = ENV["GOOGLE_CLIENT_SECRET"], force = false)

Signs in to Google for the Sheets API. The first time, it opens Google's sign-in page in the browser, where you
choose your account and allow access to your spreadsheets; Google then sends the browser back to a page this
Julia session serves on your own computer (`http://127.0.0.1`), with a code exchanged for a refresh token. The
refresh token is kept in `~/.pollis/google/token.json`, readable by you only, so later runs, in this session or
another, sign in without the browser. `force = true` signs in again in the browser. The client ID and secret
come from an OAuth client of type Desktop app of your own Google Cloud project.
"""
function google_signin(; client_id::AbstractString = get(ENV, "GOOGLE_CLIENT_ID", ""),
		client_secret::AbstractString = get(ENV, "GOOGLE_CLIENT_SECRET", ""), force::Bool = false, timeout::Real = 300)
	isempty(client_id) && error("Google Sheets: no client ID. Set ENV[\"GOOGLE_CLIENT_ID\"] (Pollis sets it from the Credentials line of Write and Import Google Sheets), or pass client_id.")
	isempty(client_secret) || (SESSION.secret = String(client_secret))
	saved = read_token_file()
	if !force && saved !== nothing && String(saved.client_id) == client_id
		try
			access_token()
			println("Signed in to Google Sheets, with the sign-in kept in ", TOKEN_FILE[])
			return nothing
		catch
		end
	end
	verifier = url_base64(rand(RandomDevice(), UInt8, 48))
	state = url_base64(rand(RandomDevice(), UInt8, 16))
	answer = Channel{Dict{String,String}}(1)
	page(text) = HTTP.Response(200, ["Content-Type" => "text/html; charset=utf-8"],
		"<!doctype html><meta charset=\"utf-8\"><title>Google Sheets</title><body style=\"font-family:sans-serif;margin:3em\"><p>$text</p></body>")
	function receive(req::HTTP.Request)
		query = HTTP.URIs.queryparams(HTTP.URI(req.target))
		(haskey(query, "code") || haskey(query, "error")) || return HTTP.Response(404, "")
		isready(answer) || put!(answer, query)
		haskey(query, "error") ? page("Google refused the sign-in: $(query["error"]). You can close this tab.") :
			page("Signed in to Google Sheets from Julia. You can close this tab.")
	end
	server, port = nothing, 0
	for p in 8085:8185
		try
			server = HTTP.serve!(receive, "127.0.0.1", p)
			port = p
			break
		catch
		end
	end
	server === nothing && error("Google Sheets: no free port between 8085 and 8185 for the sign-in to come back to.")
	redirect = "http://127.0.0.1:$port"
	try
		url = GOOGLE_AUTH[] * "?" * HTTP.URIs.escapeuri(Dict("client_id" => client_id, "redirect_uri" => redirect,
			"response_type" => "code", "scope" => GOOGLE_SCOPE, "access_type" => "offline", "prompt" => "consent",
			"code_challenge" => url_base64(sha256(verifier)), "code_challenge_method" => "S256", "state" => state))
		println("Sign in to Google in the browser. If it does not open, open this address:\n", url)
		OPEN_BROWSER[](url)
		timedwait(() -> isready(answer), timeout) == :ok || error("Google Sheets: no sign-in within $timeout seconds.")
		query = take!(answer)
		haskey(query, "error") && error("Google Sheets: Google refused the sign-in: $(query["error"])")
		get(query, "state", "") == state || error("Google Sheets: the sign-in came back with another state; try again.")
		reply = token_request(Dict("code" => query["code"], "client_id" => client_id, "client_secret" => client_secret,
			"redirect_uri" => redirect, "grant_type" => "authorization_code", "code_verifier" => verifier))
		haskey(reply, :refresh_token) || error("Google Sheets: Google sent no refresh token; run google_signin(force = true).")
		write_token_file(client_id, String(reply.refresh_token))
		keep_access(reply)
	finally
		close(server)
	end
	println("Signed in to Google Sheets, with the sign-in kept in ", TOKEN_FILE[])
	nothing
end

"""
    google_signout()

Withdraws the sign-in at Google and deletes the file it was kept in. Returns true if there was one.
"""
function google_signout()
	saved = read_token_file()
	saved === nothing && return false
	try
		HTTP.request("POST", GOOGLE_REVOKE[], ["Content-Type" => "application/x-www-form-urlencoded"],
			HTTP.URIs.escapeuri(Dict("token" => String(saved.refresh_token))); status_exception = false)
	catch
	end
	rm(TOKEN_FILE[]; force = true)
	SESSION.access, SESSION.expires = "", 0.0
	true
end

# ---------------------------------------------------------------- requests

"""A request to the Sheets API: its reply as JSON, or Google's message as an error."""
function sheets_request(method::AbstractString, path::AbstractString; query = nothing, body = nothing)
	url = SHEETS_API[] * path
	query === nothing || (url *= "?" * HTTP.URIs.escapeuri(query))
	headers = ["Authorization" => "Bearer " * access_token(), "Content-Type" => "application/json"]
	response = HTTP.request(method, url, headers, body === nothing ? UInt8[] : JSON3.write(body); status_exception = false)
	bytes = body_bytes(response)
	reply = isempty(bytes) ? JSON3.read("{}") : JSON3.read(bytes)
	if response.status >= 300
		problem = get(reply, :error, nothing)
		message = problem === nothing ? "status $(response.status)" : "$(get(problem, :message, "")) ($(get(problem, :status, response.status)))"
		error("Google Sheets: $message")
	end
	reply
end

"""The ID of a spreadsheet, from its ID or its address in the browser."""
function spreadsheet_id(spreadsheet::AbstractString)
	m = match(r"/spreadsheets/d/([A-Za-z0-9_-]+)", spreadsheet)
	m === nothing ? String(strip(spreadsheet)) : String(m.captures[1])
end

"""
    gsheet_url(spreadsheet)

The address of a spreadsheet in the browser.
"""
gsheet_url(spreadsheet::AbstractString) = "https://docs.google.com/spreadsheets/d/$(spreadsheet_id(spreadsheet))/edit"

escape_path(s) = HTTP.URIs.escapeuri(s)

# ---------------------------------------------------------------- ranges in A1 notation

"""A sheet name as A1 notation writes it: in single quotes, a quote doubled."""
quote_sheet(name::AbstractString) = "'" * replace(name, "'" => "''") * "'"

"""A range split into its sheet (or nothing) and its cells (or nothing, for a whole sheet)."""
function split_range(range::AbstractString)
	m = match(r"^(?:'((?:[^']|'')+)'|([^!]+))!(.*)$", range)
	if m !== nothing
		sheet = m.captures[1] === nothing ? String(m.captures[2]) : replace(String(m.captures[1]), "''" => "'")
		cells = String(m.captures[3])
		return sheet, isempty(cells) ? nothing : cells
	end
	quoted = match(r"^'((?:[^']|'')+)'$", range)
	quoted === nothing || return replace(String(quoted.captures[1]), "''" => "'"), nothing
	occursin(r"^\$?[A-Za-z]{0,3}\$?\d*(:\$?[A-Za-z]{0,3}\$?\d*)?$", range) && !isempty(range) ? (nothing, String(range)) : (String(range), nothing)
end

"""The index of a column from its letters, counted from 1: A is 1, Z 26, AA 27."""
column_index(letters::AbstractString) = foldl((n, c) -> 26n + (uppercase(c) - 'A' + 1), letters; init = 0)

"""The letters of a column from its index, counted from 1."""
function column_letters(n::Integer)
	letters = Char[]
	while n > 0
		n, r = divrem(n - 1, 26)
		pushfirst!(letters, 'A' + r)
	end
	String(letters)
end

"""The row and column of one end of a range, counted from 1, each nothing when the end leaves it out (as in A:A or 2:2)."""
function cell_position(ref::AbstractString)
	m = match(r"^\$?([A-Za-z]*)\$?(\d*)$", ref)
	m === nothing && throw(ArgumentError("`$ref` is not a cell in A1 notation, such as B2"))
	column = isempty(m.captures[1]) ? nothing : column_index(m.captures[1])
	row = isempty(m.captures[2]) ? nothing : parse(Int, m.captures[2])
	row, column
end

"""The first and last row and column of the cells of a range, counted from 1, each nothing when left open."""
function range_bounds(cells::AbstractString)
	ends = split(cells, ':')
	first_row, first_column = cell_position(ends[1])
	last_row, last_column = length(ends) == 1 ? (first_row, first_column) : cell_position(ends[2])
	(first_row, first_column, last_row, last_column)
end

# ---------------------------------------------------------------- sheets of a spreadsheet

function spreadsheet_sheets(id)
	reply = sheets_request("GET", "/" * id; query = Dict("fields" => "sheets.properties"))
	[s.properties for s in reply.sheets]
end

function sheet_properties(id, sheet)
	sheets = spreadsheet_sheets(id)
	sheet === nothing && return first(sheets)
	k = findfirst(p -> p.title == sheet, sheets)
	k === nothing && return nothing
	sheets[k]
end

function sheet_or_error(id, sheet)
	p = sheet_properties(id, sheet)
	p === nothing && error("Google Sheets: the spreadsheet has no sheet named $sheet")
	p
end

"""A range of A1 notation as the API's GridRange: its sheet's ID and its rows and columns counted from 0, the ends excluded."""
function grid_range(id, range::AbstractString)
	sheet, cells = split_range(range)
	properties = sheet_or_error(id, sheet)
	grid = Dict{String,Any}("sheetId" => properties.sheetId)
	if cells !== nothing
		first_row, first_column, last_row, last_column = range_bounds(cells)
		first_row === nothing || (grid["startRowIndex"] = first_row - 1)
		last_row === nothing || (grid["endRowIndex"] = last_row)
		first_column === nothing || (grid["startColumnIndex"] = first_column - 1)
		last_column === nothing || (grid["endColumnIndex"] = last_column)
	end
	grid
end

batch_update(id, requests) = sheets_request("POST", "/$id:batchUpdate"; body = Dict("requests" => requests))

"""Makes a sheet at least `rows` by `columns`, adding it if it is not there; Google refuses values written beyond a sheet's grid."""
function ensure_grid(id, sheet, rows::Integer, columns::Integer)
	properties = sheet_properties(id, sheet)
	if properties === nothing
		batch_update(id, [Dict("addSheet" => Dict("properties" => Dict("title" => sheet,
			"gridProperties" => Dict("rowCount" => max(rows, 1000), "columnCount" => max(columns, 26)))))])
		return sheet
	end
	grid = properties.gridProperties
	if grid.rowCount < rows || grid.columnCount < columns
		batch_update(id, [Dict("updateSheetProperties" => Dict("properties" => Dict("sheetId" => properties.sheetId,
				"gridProperties" => Dict("rowCount" => max(grid.rowCount, rows), "columnCount" => max(grid.columnCount, columns))),
			"fields" => "gridProperties(rowCount,columnCount)"))])
	end
	String(properties.title)
end

# ---------------------------------------------------------------- values from Julia to the sheet and back

"""A Julia value as a cell of the Sheets API: numbers as numbers, dates as text Google reads as dates, nothing as empty."""
sheet_value(x::Bool) = x
sheet_value(x::Real) = isfinite(x) ? x : ""
sheet_value(::Missing) = ""
sheet_value(::Nothing) = ""
sheet_value(x::AbstractString) = String(x)
sheet_value(x::Dates.Date) = Dates.format(x, "yyyy-mm-dd")
sheet_value(x::Dates.DateTime) = Dates.format(x, "yyyy-mm-dd HH:MM:SS")
sheet_value(x) = string(x)

"""The rows of a Tables.jl table, its header first when `header`, as the Sheets API takes them."""
function table_rows(table; header::Bool = true)
	columns = Tables.columns(table)
	names = Tables.columnnames(columns)
	vectors = [Tables.getcolumn(columns, n) for n in names]
	n = isempty(vectors) ? 0 : length(first(vectors))
	rows = Vector{Any}[Any[sheet_value(v[i]) for v in vectors] for i in 1:n]
	header ? pushfirst!(rows, Any[String(Symbol(name)) for name in names]) : rows
end

"""The rows of a scalar, a vector (a column) or a matrix."""
cell_rows(x::AbstractMatrix) = Vector{Any}[Any[sheet_value(x[i, j]) for j in axes(x, 2)] for i in axes(x, 1)]
cell_rows(x::AbstractVector) = Vector{Any}[Any[sheet_value(v)] for v in x]
cell_rows(x) = Vector{Any}[Any[sheet_value(x)]]

"""A column read from a sheet as the narrowest type of its values: whole numbers as Int, numbers as Float64, empty cells as missing."""
function narrow(values::AbstractVector)
	present = filter(!ismissing, values)
	isempty(present) && return Vector{Missing}(missing, length(values))
	element = if all(v -> v isa Bool, present)
		Bool
	elseif all(v -> v isa Integer && !(v isa Bool), present)
		Int
	elseif all(v -> v isa Real && !(v isa Bool), present)
		Float64
	elseif all(v -> v isa AbstractString, present)
		String
	else
		Any
	end
	element === Any && return Any[v for v in values]
	length(present) == length(values) ? element[v for v in values] : Union{Missing,element}[v for v in values]
end

cell_value(x) = x isa AbstractString ? (isempty(x) ? missing : String(x)) : x isa Integer && !(x isa Bool) ? Int(x) : x

function read_values(id, range; formulas::Bool = false)
	query = Dict("valueRenderOption" => formulas ? "FORMULA" : "UNFORMATTED_VALUE",
		"dateTimeRenderOption" => "FORMATTED_STRING", "majorDimension" => "ROWS")
	reply = sheets_request("GET", "/$id/values/" * escape_path(range); query)
	rows = haskey(reply, :values) ? [Any[cell_value(x) for x in row] for row in reply.values] : Vector{Any}[]
	width = isempty(rows) ? 0 : maximum(length, rows)
	[j <= length(row) ? row[j] : missing for row in rows, j in 1:width]
end

whole_range(sheet, cell) = quote_sheet(sheet) * "!" * cell

# ---------------------------------------------------------------- spreadsheets

"""
    create_gsheet(title = "Untitled spreadsheet"; sheets = ["Sheet1"], locale = "en_US") -> String

Creates a spreadsheet in your Google Drive, with sheets of these names, and returns its ID; `gsheet_url` gives
its address in the browser. The locale sets how Google Sheets reads formulas, numbers and dates written into
it: with "en_US", formulas separate their arguments with commas and numbers have a decimal point.
"""
function create_gsheet(title::AbstractString = "Untitled spreadsheet"; sheets = ["Sheet1"], locale::AbstractString = "en_US")
	body = Dict("properties" => Dict("title" => title, "locale" => locale),
		"sheets" => [Dict("properties" => Dict("title" => String(s))) for s in sheets])
	String(sheets_request("POST", ""; body).spreadsheetId)
end

"""
    gsheet_info(spreadsheet)

The title of a spreadsheet, its address, its sheets (name, rows, columns, frozen rows) and its named ranges.
"""
function gsheet_info(spreadsheet::AbstractString)
	id = spreadsheet_id(spreadsheet)
	reply = sheets_request("GET", "/" * id; query = Dict("fields" => "properties.title,spreadsheetUrl,sheets.properties,namedRanges"))
	titles = Dict(s.properties.sheetId => String(s.properties.title) for s in reply.sheets)
	named = Dict{String,String}()
	for r in get(reply, :namedRanges, [])
		g = r.range
		first_cell = column_letters(get(g, :startColumnIndex, 0) + 1) * string(get(g, :startRowIndex, 0) + 1)
		last_cell = (haskey(g, :endColumnIndex) ? column_letters(g.endColumnIndex) : "") * (haskey(g, :endRowIndex) ? string(g.endRowIndex) : "")
		named[String(r.name)] = whole_range(titles[get(g, :sheetId, 0)], first_cell * ":" * last_cell)
	end
	sheets = [(name = String(s.properties.title), rows = s.properties.gridProperties.rowCount,
		columns = s.properties.gridProperties.columnCount,
		frozen_rows = get(s.properties.gridProperties, :frozenRowCount, 0)) for s in reply.sheets]
	(title = String(reply.properties.title), url = String(reply.spreadsheetUrl), sheets = sheets, named_ranges = named)
end

"""
    write_gsheet(spreadsheet, table; sheet = first sheet, cell = "A1", header = true, parse = true) -> String
    write_gsheet(spreadsheet, "name" => table, ...; parse = true)

Writes a Tables.jl table into a sheet, with a header row of its column names, from `cell` on, and returns the
range written. A sheet that is not there is added, and one too small made larger. With `parse = true`, values
are read as if typed into Google Sheets: text starting with = is a formula, and dates and numbers given as text
become dates and numbers; `parse = false` keeps every value as given. Pairs write each table into its own sheet.
"""
function write_gsheet(spreadsheet::AbstractString, table; sheet::Union{Nothing,AbstractString} = nothing,
		cell::AbstractString = "A1", header::Bool = true, parse::Bool = true)
	write_rows(spreadsheet_id(spreadsheet), sheet, cell, table_rows(table; header), parse)
end

function write_gsheet(spreadsheet::AbstractString, tables::Pair...; parse::Bool = true)
	[write_gsheet(spreadsheet, last(p); sheet = String(first(p)), parse) for p in tables]
end

function write_rows(id, sheet, cell, rows, parse; chunk::Integer = 5000)
	first_row, first_column, _, _ = range_bounds(cell)
	(first_row === nothing || first_column === nothing) && throw(ArgumentError("`$cell` must name one cell, such as A1"))
	width = isempty(rows) ? 1 : maximum(length, rows)
	name = sheet === nothing ? String(sheet_or_error(id, nothing).title) : String(sheet)
	name = ensure_grid(id, name, first_row + length(rows) - 1, first_column + width - 1)
	option = Dict("valueInputOption" => parse ? "USER_ENTERED" : "RAW")
	for start in 1:chunk:max(length(rows), 1)
		part = rows[start:min(start + chunk - 1, length(rows))]
		top = first_row + start - 1
		range = whole_range(name, column_letters(first_column) * string(top) * ":" *
			column_letters(first_column + width - 1) * string(top + max(length(part), 1) - 1))
		sheets_request("PUT", "/$id/values/" * escape_path(range); query = option,
			body = Dict("range" => range, "majorDimension" => "ROWS", "values" => part))
	end
	whole_range(name, column_letters(first_column) * string(first_row) * ":" *
		column_letters(first_column + width - 1) * string(first_row + max(length(rows), 1) - 1))
end

"""
    append_gsheet(spreadsheet, table; sheet = first sheet, header = false, parse = true) -> String

Adds the rows of a Tables.jl table under the last row of a sheet's table, and returns the range they went into.
"""
function append_gsheet(spreadsheet::AbstractString, table; sheet::Union{Nothing,AbstractString} = nothing,
		header::Bool = false, parse::Bool = true)
	id = spreadsheet_id(spreadsheet)
	name = sheet === nothing ? String(sheet_or_error(id, nothing).title) : String(sheet)
	rows = table_rows(table; header)
	range = whole_range(name, "A1")
	reply = sheets_request("POST", "/$id/values/" * escape_path(range) * ":append";
		query = Dict("valueInputOption" => parse ? "USER_ENTERED" : "RAW", "insertDataOption" => "INSERT_ROWS"),
		body = Dict("range" => range, "majorDimension" => "ROWS", "values" => rows))
	String(reply.updates.updatedRange)
end

"""
    write_cells(spreadsheet, range, values; parse = true) -> String

Writes a value, a vector (as a column) or a matrix into a range, from its first cell on, such as a formula:
`write_cells(id, "Sheet1!H2", "=AVERAGE(D2:D154)")`. Google Sheets computes formulas at once.
"""
function write_cells(spreadsheet::AbstractString, range::AbstractString, values; parse::Bool = true)
	id = spreadsheet_id(spreadsheet)
	sheet, cells = split_range(range)
	cells === nothing && throw(ArgumentError("`$range` must name a cell, such as Sheet1!A1"))
	write_rows(id, sheet, String(first(split(cells, ':'))), cell_rows(values), parse)
end

"""
    read_gsheet(spreadsheet; sheet = first sheet, range = whole sheet, header = true)

Reads a sheet, or a range of it, as a Tables.jl table (a NamedTuple of vectors): the first row gives the column
names, empty cells are missing, and each column takes the narrowest type of its values.
"""
function read_gsheet(spreadsheet::AbstractString; sheet::Union{Nothing,AbstractString} = nothing,
		range::Union{Nothing,AbstractString} = nothing, header::Bool = true)
	id = spreadsheet_id(spreadsheet)
	name = sheet === nothing ? String(sheet_or_error(id, nothing).title) : String(sheet)
	full = range === nothing ? quote_sheet(name) : (occursin('!', range) ? range : whole_range(name, range))
	cells = read_values(id, full)
	isempty(cells) && return NamedTuple()
	names = header ? [ismissing(x) ? "" : string(x) for x in cells[1, :]] : ["column_$j" for j in axes(cells, 2)]
	body = header ? cells[2:end, :] : cells
	symbols = Symbol[]
	for (j, n) in enumerate(names)
		base = isempty(n) ? "column_$j" : n
		candidate, k = base, 1
		while Symbol(candidate) in symbols
			k += 1
			candidate = "$(base)_$k"
		end
		push!(symbols, Symbol(candidate))
	end
	NamedTuple{Tuple(symbols)}(Tuple(narrow(body[:, j]) for j in axes(body, 2)))
end

"""
    read_cells(spreadsheet, range; formulas = false) -> Matrix

Reads a range as a matrix of the narrowest type of its values, empty cells as missing. With `formulas = true`,
the cells that hold formulas give the formulas, not their values.
"""
function read_cells(spreadsheet::AbstractString, range::AbstractString; formulas::Bool = false)
	cells = read_values(spreadsheet_id(spreadsheet), range; formulas)
	reshape(narrow(vec(cells)), size(cells))
end

# ---------------------------------------------------------------- names, formats and charts

"""
    add_named_range(spreadsheet, name, range)

Names a range, such as `add_named_range(id, "Temperature", "readings!D2:D154")`, for formulas to use.
"""
function add_named_range(spreadsheet::AbstractString, name::AbstractString, range::AbstractString)
	id = spreadsheet_id(spreadsheet)
	batch_update(id, [Dict("addNamedRange" => Dict("namedRange" => Dict("name" => name, "range" => grid_range(id, range))))])
	nothing
end

"""A colour of hexadecimal digits, such as "1F4E79", as the API's colour of fractions."""
function sheet_color(hex::AbstractString)
	h = lstrip(hex, '#')
	length(h) == 6 || throw(ArgumentError("`$hex` is not a colour such as \"1F4E79\""))
	Dict("red" => parse(Int, h[1:2]; base = 16) / 255, "green" => parse(Int, h[3:4]; base = 16) / 255,
		"blue" => parse(Int, h[5:6]; base = 16) / 255)
end

"""
    format_cells(spreadsheet, range; bold, italic, color, background, number_format, number_type = "NUMBER",
        align, border)

Formats a range: bold or italic text, its colour and the cells' background (colours such as "1F4E79"), a number
format such as "0.0" (with `number_type` "DATE" for one such as "d mmm yyyy"), the alignment ("LEFT", "CENTER",
"RIGHT") and a border round the range, of a colour. Only what is given changes.
"""
function format_cells(spreadsheet::AbstractString, range::AbstractString; bold = nothing, italic = nothing,
		color = nothing, background = nothing, number_format = nothing, number_type::AbstractString = "NUMBER",
		align = nothing, border = nothing)
	id = spreadsheet_id(spreadsheet)
	grid = grid_range(id, range)
	format = Dict{String,Any}()
	fields = String[]
	text = Dict{String,Any}()
	bold === nothing || (text["bold"] = bold)
	italic === nothing || (text["italic"] = italic)
	color === nothing || (text["foregroundColor"] = sheet_color(color))
	isempty(text) || (format["textFormat"] = text; append!(fields, "userEnteredFormat.textFormat." .* collect(keys(text))))
	background === nothing || (format["backgroundColor"] = sheet_color(background); push!(fields, "userEnteredFormat.backgroundColor"))
	number_format === nothing || (format["numberFormat"] = Dict("type" => number_type, "pattern" => number_format);
		push!(fields, "userEnteredFormat.numberFormat"))
	align === nothing || (format["horizontalAlignment"] = uppercase(align); push!(fields, "userEnteredFormat.horizontalAlignment"))
	requests = Any[]
	isempty(fields) || push!(requests, Dict("repeatCell" => Dict("range" => grid, "cell" => Dict("userEnteredFormat" => format),
		"fields" => join(sort!(fields), ","))))
	if border !== nothing
		line = Dict("style" => "SOLID_MEDIUM", "color" => sheet_color(border))
		push!(requests, Dict("updateBorders" => Dict("range" => grid, "top" => line, "bottom" => line, "left" => line, "right" => line)))
	end
	isempty(requests) || batch_update(id, requests)
	nothing
end

"""
    color_scale(spreadsheet, range; low = "FFFFFF", high = "E8A33D", mid = nothing)

A conditional format that colours each cell of a range by its value, from `low` at the smallest to `high` at the
largest, through `mid` at the median when given; Google Sheets keeps it up to date as the values change.
"""
function color_scale(spreadsheet::AbstractString, range::AbstractString; low = "FFFFFF", high = "E8A33D", mid = nothing)
	id = spreadsheet_id(spreadsheet)
	rule = Dict{String,Any}("minpoint" => Dict("type" => "MIN", "color" => sheet_color(low)),
		"maxpoint" => Dict("type" => "MAX", "color" => sheet_color(high)))
	mid === nothing || (rule["midpoint"] = Dict("type" => "PERCENTILE", "value" => "50", "color" => sheet_color(mid)))
	batch_update(id, [Dict("addConditionalFormatRule" => Dict("index" => 0,
		"rule" => Dict("ranges" => [grid_range(id, range)], "gradientRule" => rule)))])
	nothing
end

"""
    freeze_rows(spreadsheet, sheet; rows = 1, columns = 0)

Keeps the first rows (and columns) of a sheet in view as the rest scrolls, such as its header row.
"""
function freeze_rows(spreadsheet::AbstractString, sheet::AbstractString; rows::Integer = 1, columns::Integer = 0)
	id = spreadsheet_id(spreadsheet)
	properties = sheet_or_error(id, sheet)
	batch_update(id, [Dict("updateSheetProperties" => Dict("properties" => Dict("sheetId" => properties.sheetId,
			"gridProperties" => Dict("frozenRowCount" => rows, "frozenColumnCount" => columns)),
		"fields" => "gridProperties(frozenRowCount,frozenColumnCount)"))])
	nothing
end

const BASIC_CHARTS = Dict(:scatter => "SCATTER", :line => "LINE", :column => "COLUMN", :bar => "BAR", :area => "AREA")

"""
    add_chart(spreadsheet; type = :scatter, x, y, anchor, title = "", xtitle = "", ytitle = "", header = true,
        bucket = nothing) -> Int

Adds a chart drawn from ranges of the sheet, whose top left corner sits at the cell `anchor`, and returns its ID.
`type` is :scatter, :line, :column, :bar or :area, with `x` the range of the horizontal axis and `y` one range or
a vector of ranges, one series each; or :histogram, with `y` the values and `bucket` the width of a bin (Google
Sheets chooses one when it is nothing). With `header = true`, the first cell of each range is its name.
"""
function add_chart(spreadsheet::AbstractString; type::Symbol = :scatter, x = nothing, y, anchor::AbstractString,
		title::AbstractString = "", xtitle::AbstractString = "", ytitle::AbstractString = "", header::Bool = true,
		bucket = nothing)
	id = spreadsheet_id(spreadsheet)
	ys = y isa AbstractString ? [y] : collect(y)
	spec = Dict{String,Any}("title" => title)
	if type === :histogram
		histogram = Dict{String,Any}("series" => [Dict("data" => Dict("sourceRange" => Dict("sources" => [grid_range(id, r)]))) for r in ys],
			"legendPosition" => "NO_LEGEND")
		bucket === nothing || (histogram["bucketSize"] = bucket)
		spec["histogramChart"] = histogram
	else
		haskey(BASIC_CHARTS, type) || throw(ArgumentError("type must be :scatter, :line, :column, :bar, :area or :histogram"))
		x === nothing && throw(ArgumentError("a $type chart needs x, the range of its horizontal axis"))
		spec["basicChart"] = Dict("chartType" => BASIC_CHARTS[type], "legendPosition" => length(ys) > 1 ? "BOTTOM_LEGEND" : "NO_LEGEND",
			"axis" => [Dict("position" => "BOTTOM_AXIS", "title" => xtitle), Dict("position" => "LEFT_AXIS", "title" => ytitle)],
			"domains" => [Dict("domain" => Dict("sourceRange" => Dict("sources" => [grid_range(id, x)])))],
			"series" => [Dict("series" => Dict("sourceRange" => Dict("sources" => [grid_range(id, r)])), "targetAxis" => "LEFT_AXIS") for r in ys],
			"headerCount" => header ? 1 : 0)
	end
	corner = grid_range(id, anchor)
	position = Dict("overlayPosition" => Dict("anchorCell" => Dict("sheetId" => corner["sheetId"],
		"rowIndex" => get(corner, "startRowIndex", 0), "columnIndex" => get(corner, "startColumnIndex", 0)),
		"widthPixels" => 600, "heightPixels" => 371))
	reply = batch_update(id, [Dict("addChart" => Dict("chart" => Dict("spec" => spec, "position" => position)))])
	Int(reply.replies[1].addChart.chart.chartId)
end
