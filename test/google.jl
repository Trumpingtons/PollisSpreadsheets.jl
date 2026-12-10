# Google Sheets, against a stand-in for Google's sign-in and Sheets API served on this computer: the requests this
# package sends, the sign-in's round trip and its PKCE check, the renewal of the access token and the values each way.
using PollisSpreadsheets, Test, HTTP, JSON3, Dates
using PollisSpreadsheets: column_index, column_letters, split_range, range_bounds, spreadsheet_id, url_base64, narrow,
	table_rows, sheet_color, SHEETS_API, GOOGLE_AUTH, GOOGLE_TOKEN, GOOGLE_REVOKE, TOKEN_FILE, OPEN_BROWSER, SESSION, body_bytes
using SHA: sha256

@testset "A1 notation" begin
	@test [column_index(c) for c in ("A", "Z", "AA", "AZ", "BA", "ZZ", "AAA")] == [1, 26, 27, 52, 53, 702, 703]
	@test [column_letters(n) for n in (1, 26, 27, 52, 53, 702, 703)] == ["A", "Z", "AA", "AZ", "BA", "ZZ", "AAA"]
	@test split_range("'my ''own'' sheet'!B2:C3") == ("my 'own' sheet", "B2:C3")
	@test split_range("readings!A:A") == ("readings", "A:A")
	@test split_range("B2") == (nothing, "B2")
	@test split_range("readings") == ("readings", nothing)
	@test split_range("'air quality'") == ("air quality", nothing)
	@test range_bounds("B2:D10") == (2, 2, 10, 4)
	@test range_bounds("A:A") == (nothing, 1, nothing, 1)
	@test range_bounds("\$C\$5") == (5, 3, 5, 3)
	@test spreadsheet_id("https://docs.google.com/spreadsheets/d/1AbC-d_9/edit#gid=0") == "1AbC-d_9"
	@test spreadsheet_id(" 1AbC-d_9 ") == "1AbC-d_9"
	@test gsheet_url("1AbC-d_9") == "https://docs.google.com/spreadsheets/d/1AbC-d_9/edit"
end

@testset "values each way" begin
	# RFC 7636, appendix B: the code challenge of its example code verifier
	@test url_base64(sha256("dBjftJeZ4CVP-mB92K27uhbUJU1p1r_wW1gFWFOEjXk")) == "E9Melhoa2OwvFrEMTJguCHaoeK1t8URWbuGJSstw-cM"
	@test narrow(Any[1, 2, missing]) isa Vector{Union{Missing,Int}}
	@test narrow(Any[1, 2.5]) == [1.0, 2.5] && narrow(Any[1, 2.5]) isa Vector{Float64}
	@test narrow(Any["a", missing]) isa Vector{Union{Missing,String}}
	@test narrow(Any[true, false]) isa Vector{Bool}
	@test narrow(Any[1, "a"]) isa Vector{Any}
	@test table_rows((day = [Date(1973, 5, 1), Date(1973, 5, 2)], ozone = [41, missing], wind = [7.4, NaN])) ==
		[Any["day", "ozone", "wind"], Any["1973-05-01", 41, 7.4], Any["1973-05-02", "", ""]]
	@test table_rows((a = [1],); header = false) == [Any[1]]
	@test sheet_color("1F4E79") == Dict("red" => 31 / 255, "green" => 78 / 255, "blue" => 121 / 255)
end

# ---------------------------------------------------------------- a stand-in for Google

mutable struct MockSheet
	id::Int
	title::String
	rows::Int
	columns::Int
	frozen::Int
	cells::Dict{Tuple{Int,Int},Any}
end
mutable struct MockSpreadsheet
	title::String
	sheets::Vector{MockSheet}
	named::Vector{Any}
	requests::Vector{Any}
end
const BOOKS = Dict{String,MockSpreadsheet}()
const SEEN = Dict{String,Any}()
const CHALLENGE = Ref("")

mock_json(status, x) = HTTP.Response(status, ["Content-Type" => "application/json"], JSON3.write(x))
mock_error(status, message) = mock_json(status, Dict("error" => Dict("code" => status, "message" => message, "status" => "INVALID_ARGUMENT")))
sheet_json(s) = Dict("properties" => Dict("sheetId" => s.id, "title" => s.title,
	"gridProperties" => Dict("rowCount" => s.rows, "columnCount" => s.columns, "frozenRowCount" => s.frozen)))

function find_sheet(book, name)
	name === nothing && return book.sheets[1]
	k = findfirst(s -> s.title == name, book.sheets)
	k === nothing ? nothing : book.sheets[k]
end

typed(x) = x isa AbstractString && (n = tryparse(Float64, x)) !== nothing ? (isinteger(n) ? Int(n) : n) : x

function mock_google(req::HTTP.Request)
	uri = HTTP.URI(req.target)
	query = HTTP.URIs.queryparams(uri)
	body = body_bytes(req)
	if uri.path == "/auth"
		CHALLENGE[] = query["code_challenge"]
		SEEN["auth"] = query
		return HTTP.Response(302, ["Location" => query["redirect_uri"] * "?code=granted&state=" * query["state"]], "")
	elseif uri.path == "/token"
		form = HTTP.URIs.queryparams(String(copy(body)))
		push!(get!(SEEN, "token", Any[]), form)
		form["client_secret"] == "test-secret" || return mock_json(401, Dict("error" => "invalid_client"))
		if form["grant_type"] == "authorization_code"
			url_base64(sha256(form["code_verifier"])) == CHALLENGE[] || return mock_json(400, Dict("error" => "invalid_grant", "error_description" => "PKCE"))
			return mock_json(200, Dict("access_token" => "access-1", "expires_in" => 3599, "refresh_token" => "refresh-1"))
		end
		form["refresh_token"] == "refresh-1" || return mock_json(400, Dict("error" => "invalid_grant", "error_description" => "Token has been expired or revoked."))
		return mock_json(200, Dict("access_token" => "access-2", "expires_in" => 3599))
	elseif uri.path == "/revoke"
		SEEN["revoke"] = String(copy(body))
		return HTTP.Response(200, "")
	end
	HTTP.header(req, "Authorization") in ("Bearer access-1", "Bearer access-2") || return mock_error(401, "Request had invalid authentication credentials.")
	data = isempty(body) ? nothing : JSON3.read(body)
	if uri.path == "/v4/spreadsheets" && req.method == "POST"
		id = "book$(length(BOOKS) + 1)"
		sheets = [MockSheet(k - 1, String(s.properties.title), 1000, 26, 0, Dict()) for (k, s) in enumerate(data.sheets)]
		SEEN["locale"] = get(data.properties, :locale, "")
		BOOKS[id] = MockSpreadsheet(String(data.properties.title), sheets, [], [])
		return mock_json(200, Dict("spreadsheetId" => id, "spreadsheetUrl" => "https://docs.google.com/spreadsheets/d/$id/edit"))
	end
	m = match(r"^/v4/spreadsheets/([A-Za-z0-9]+)(.*)$", uri.path)
	m === nothing && return mock_error(404, "Not found")
	book = get(BOOKS, m.captures[1], nothing)
	book === nothing && return mock_error(404, "Requested entity was not found.")
	rest = String(m.captures[2])
	if rest == ":batchUpdate"
		replies = Any[]
		for r in data.requests
			push!(book.requests, r)
			if haskey(r, :addSheet)
				p = r.addSheet.properties
				push!(book.sheets, MockSheet(length(book.sheets), String(p.title), p.gridProperties.rowCount, p.gridProperties.columnCount, 0, Dict()))
				push!(replies, Dict("addSheet" => sheet_json(book.sheets[end])))
			elseif haskey(r, :updateSheetProperties)
				p = r.updateSheetProperties.properties
				s = book.sheets[findfirst(s -> s.id == p.sheetId, book.sheets)]
				g = p.gridProperties
				haskey(g, :rowCount) && (s.rows = g.rowCount; s.columns = g.columnCount)
				haskey(g, :frozenRowCount) && (s.frozen = g.frozenRowCount)
				push!(replies, Dict())
			elseif haskey(r, :addNamedRange)
				push!(book.named, r.addNamedRange.namedRange)
				push!(replies, Dict())
			elseif haskey(r, :addChart)
				push!(replies, Dict("addChart" => Dict("chart" => Dict("chartId" => 700 + length(book.requests)))))
			else
				push!(replies, Dict())
			end
		end
		return mock_json(200, Dict("replies" => replies))
	elseif rest == ""
		return mock_json(200, Dict("properties" => Dict("title" => book.title), "spreadsheetUrl" => "https://docs.google.com/spreadsheets/d/$(m.captures[1])/edit",
			"sheets" => [sheet_json(s) for s in book.sheets], "namedRanges" => book.named))
	end
	v = match(r"^/values/([^:/]+)(:append)?$", replace(rest, "%3A" => "\u1"))
	v === nothing && return mock_error(404, "Not found")
	range = replace(HTTP.URIs.unescapeuri(replace(String(v.captures[1]), "\u1" => "%3A")), "\u1" => ":")
	name, cells = split_range(range)
	sheet = find_sheet(book, name)
	sheet === nothing && return mock_error(400, "Unable to parse range: $range")
	if req.method == "GET"
		used = isempty(sheet.cells) ? (0, 0) : (maximum(first, keys(sheet.cells)), maximum(last, keys(sheet.cells)))
		r1, c1, r2, c2 = cells === nothing ? (1, 1, used...) : range_bounds(cells)
		r2 = something(r2, used[1]); c2 = something(c2, used[2]); r1 = something(r1, 1); c1 = something(c1, 1)
		rows = [Any[get(sheet.cells, (i, j), "") for j in c1:c2] for i in r1:r2]
		formulas = query["valueRenderOption"] == "FORMULA"
		rows = [Any[x isa AbstractString && startswith(x, "=") && !formulas ? 0 : x for x in row] for row in rows]
		foreach(row -> while !isempty(row) && row[end] == ""; pop!(row); end, rows)
		while !isempty(rows) && isempty(rows[end]); pop!(rows); end
		return mock_json(200, Dict("range" => range, "values" => rows))
	end
	parse_input = query["valueInputOption"] == "USER_ENTERED"
	SEEN["input"] = query["valueInputOption"]
	if v.captures[2] !== nothing
		top = isempty(sheet.cells) ? 1 : maximum(first, keys(sheet.cells)) + 1
		sheet.rows = max(sheet.rows, top + length(data.values) - 1)
	else
		top, left, _, _ = range_bounds(cells)
		(top + length(data.values) - 1 > sheet.rows || left + maximum(length, data.values; init = 0) - 1 > sheet.columns) &&
			return mock_error(400, "Range ($range) exceeds grid limits. Max rows: $(sheet.rows), max columns: $(sheet.columns)")
	end
	left = v.captures[2] !== nothing ? 1 : range_bounds(cells)[2]
	for (i, row) in enumerate(data.values), (j, x) in enumerate(row)
		value = parse_input ? typed(x) : x
		value == "" ? delete!(sheet.cells, (top + i - 1, left + j - 1)) : (sheet.cells[(top + i - 1, left + j - 1)] = value)
	end
	written = PollisSpreadsheets.whole_range(sheet.title, "A$top:" * column_letters(maximum(length, data.values)) * string(top + length(data.values) - 1))
	mock_json(200, Dict("updates" => Dict("updatedRange" => written)))
end

@testset "Google Sheets, against a stand-in for Google" begin
	port = 27013
	server = HTTP.serve!(mock_google, "127.0.0.1", port)
	saved = (SHEETS_API[], GOOGLE_AUTH[], GOOGLE_TOKEN[], GOOGLE_REVOKE[], TOKEN_FILE[], OPEN_BROWSER[])
	SHEETS_API[] = "http://127.0.0.1:$port/v4/spreadsheets"
	GOOGLE_AUTH[] = "http://127.0.0.1:$port/auth"
	GOOGLE_TOKEN[] = "http://127.0.0.1:$port/token"
	GOOGLE_REVOKE[] = "http://127.0.0.1:$port/revoke"
	TOKEN_FILE[] = joinpath(mktempdir(), "google", "token.json")
	OPEN_BROWSER[] = url -> @async HTTP.get(url; status_exception = false)  # the browser: follows Google's redirect to the sign-in's page
	SESSION.access, SESSION.expires, SESSION.secret = "", 0.0, ""
	try
		@test_throws ErrorException create_gsheet("x")  # not signed in
		@test_throws ErrorException google_signin(; client_id = "")
		google_signin(; client_id = "test-client", client_secret = "test-secret", timeout = 30)
		@test SEEN["auth"]["code_challenge_method"] == "S256" && SEEN["auth"]["access_type"] == "offline"
		@test startswith(SEEN["auth"]["redirect_uri"], "http://127.0.0.1:")
		@test SEEN["token"][end]["grant_type"] == "authorization_code"
		@test JSON3.read(read(TOKEN_FILE[], String)).refresh_token == "refresh-1"
		Sys.iswindows() || @test filemode(TOKEN_FILE[]) & 0o777 == 0o600
		@test SESSION.access == "access-1"

		# the access token runs out: the refresh token brings a new one, without the browser
		SESSION.expires = 0.0
		id = create_gsheet("Air quality"; sheets = ["readings"])
		@test SEEN["token"][end]["grant_type"] == "refresh_token" && SESSION.access == "access-2"
		@test id == "book1" && SEEN["locale"] == "en_US"
		@test write_gsheet(id, (time = String[], ozone = Float64[]); sheet = "log") == "'log'!A1:B1"  # the header row only
		@test append_gsheet(id, (time = ["1973-05-01 12:00:00"], ozone = [41.5]); sheet = "log") == "'log'!A2:B2"

		days = 1200  # more rows than a new sheet's grid of 1000: the grid is made larger first
		table = (day = Date(1973, 5, 1) .+ Day.(0:days - 1), ozone = [isodd(i) ? i : missing for i in 1:days], station = fill("Roosevelt Island", days))
		@test write_gsheet(id, table; sheet = "readings") == "'readings'!A1:C1201"
		@test SEEN["input"] == "USER_ENTERED"
		back = read_gsheet(id; sheet = "readings")
		@test keys(back) == (:day, :ozone, :station)
		@test isequal(back.ozone[1:4], [1, missing, 3, missing])  # whole numbers back as Int, empty cells as missing
		@test eltype(back.ozone) == Union{Missing,Int}
		@test back.day[1] == "1973-05-01" && length(back.day) == days
		@test write_gsheet(id, "summary" => (month = [5, 6], days = [31, 30]); parse = false) == ["'summary'!A1:B3"]
		@test SEEN["input"] == "RAW"
		@test [s.name for s in gsheet_info(id).sheets] == ["readings", "log", "summary"]
		@test append_gsheet(id, (month = [7],); sheet = "summary") == "'summary'!A4:A4"
		@test read_gsheet(id; sheet = "summary").month == [5, 6, 7]
		@test write_cells(id, "summary!D2", "=AVERAGE(B2:B3)") == "'summary'!D2:D2"
		@test read_cells(id, "summary!D2"; formulas = true) == fill("=AVERAGE(B2:B3)", 1, 1)
		@test read_cells(id, "summary!A2:B3") == [5 31; 6 30]
		@test_throws ErrorException read_gsheet(id; sheet = "no such sheet")

		add_named_range(id, "Ozone", "readings!B2:B1201")
		@test gsheet_info(id).named_ranges == Dict("Ozone" => "'readings'!B2:B1201")
		format_cells(id, "readings!A1:C1"; bold = true, background = "1F4E79", color = "FFFFFF", border = "1F4E79")
		repeat = BOOKS[id].requests[end - 1].repeatCell
		@test repeat.fields == "userEnteredFormat.backgroundColor,userEnteredFormat.textFormat.bold,userEnteredFormat.textFormat.foregroundColor"
		@test (repeat.range.sheetId, repeat.range.startRowIndex, repeat.range.endRowIndex, repeat.range.startColumnIndex, repeat.range.endColumnIndex) == (0, 0, 1, 0, 3)
		@test haskey(BOOKS[id].requests[end], :updateBorders)
		color_scale(id, "readings!B2:B1201"; mid = "FFFFFF")
		@test BOOKS[id].requests[end].addConditionalFormatRule.rule.gradientRule.midpoint.value == "50"
		freeze_rows(id, "readings")
		@test gsheet_info(id).sheets[1].frozen_rows == 1
		chart = add_chart(id; type = :scatter, x = "readings!A1:A1201", y = "readings!B1:B1201", anchor = "readings!E2", title = "Ozone")
		@test chart isa Int
		spec = BOOKS[id].requests[end].addChart.chart
		@test spec.spec.basicChart.chartType == "SCATTER" && spec.spec.basicChart.headerCount == 1
		@test (spec.position.overlayPosition.anchorCell.rowIndex, spec.position.overlayPosition.anchorCell.columnIndex) == (1, 4)
		add_chart(id; type = :histogram, y = "readings!B2:B1201", anchor = "readings!E22", bucket = 10)
		@test BOOKS[id].requests[end].addChart.chart.spec.histogramChart.bucketSize == 10
		@test_throws ArgumentError add_chart(id; type = :pie, y = "readings!B2:B3", anchor = "readings!E2")

		@test google_signout()
		@test !isfile(TOKEN_FILE[]) && occursin("refresh-1", SEEN["revoke"])
		@test !google_signout()
	finally
		SHEETS_API[], GOOGLE_AUTH[], GOOGLE_TOKEN[], GOOGLE_REVOKE[], TOKEN_FILE[], OPEN_BROWSER[] = saved
		SESSION.access, SESSION.expires, SESSION.secret = "", 0.0, ""
		close(server)
	end
end
