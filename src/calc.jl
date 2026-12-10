# ---------------------------------------------------------------- the add-on in LibreOffice Calc
# Pollis in Calc: Julia functions in the formulas of LibreOffice Calc, through the same server as Pollis in Excel.
# install_calc() writes Basic modules into the Standard library of LibreOffice's profile, the one library whose functions
# Calc's formulas call reliably: PollisInCalc (JL_EVAL, JL_CALL, and HTTP and JSON in Basic) and PollisInCalcRegistered,
# a function JL_NAME for each function registered with @excel. The user's own modules are left as they are. A folder can
# be made a trusted location, where saved spreadsheets may call macros under LibreOffice's default security.

const CALC_PREFIX = "PollisInCalc"
const CALC_MODULE = joinpath(ADDIN, "calc", "Functions.bas")
const TRUSTED_RECORD = "pollis-in-calc-trusted.txt"

"""The folder of LibreOffice's user profile on this computer."""
function libreoffice_profile()
	folder = Sys.isapple() ? joinpath(homedir(), "Library", "Application Support", "LibreOffice", "4", "user") :
		Sys.iswindows() ? joinpath(ENV["APPDATA"], "LibreOffice", "4", "user") :
		joinpath(get(ENV, "XDG_CONFIG_HOME", joinpath(homedir(), ".config")), "libreoffice", "4", "user")
	isdir(folder) || error("LibreOffice's profile is not at $folder: open LibreOffice once, then quit it.")
	folder
end

"""Whether LibreOffice is running: it rewrites its libraries and settings when it quits, undoing changes made meanwhile."""
function libreoffice_running()
	Sys.iswindows() && return occursin("soffice", read(`tasklist`, String))
	success(pipeline(`pgrep -x soffice`; stdout = devnull, stderr = devnull))
end

xml_text(s) = replace(s, "&" => "&amp;", "<" => "&lt;", ">" => "&gt;", "\"" => "&quot;", "'" => "&apos;")

function module_xml(name, code)
	"""<?xml version="1.0" encoding="UTF-8"?>
	<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">
	<script:module xmlns:script="http://openoffice.org/2000/script" script:name="$name" script:language="StarBasic" script:moduleType="normal">$(xml_text(code))</script:module>
	"""
end

"""The module PollisInCalcRegistered: a Basic function JL_NAME for each function registered with `@excel`, with its arguments."""
function registered_module()
	lines = ["REM The functions registered with @excel, written by install_calc(): each calls its Julia function.", "Option Explicit", ""]
	for (id, f) in sort!(collect(FUNCTIONS); by = first)
		basic = replace(id, '.' => '_')
		n = min(length(f.args), 9)
		push!(lines, "REM $(isempty(f.description) ? id : replace(f.description, '\n' => ' '))")
		push!(lines, "Function JL_$basic(" * join(["Optional a$k As Variant" for k in 1:n], ", ") * ") As Variant")
		push!(lines, "\tJL_$basic = CallJulia(\"$id\", Arguments(" * join(["a$k" for k in 1:n], ", ") * "))")
		push!(lines, "End Function", "")
	end
	join(lines, "\n")
end

"""The modules listed in a library's script.xlb."""
library_modules(xlb) = [String(m[1]) for m in eachmatch(r"<library:element library:name=\"([^\"]+)\"/>", read(xlb, String))]

"""Lists exactly `modules` in a library's script.xlb, keeping its header."""
function list_modules!(xlb, modules)
	text = replace(read(xlb, String), r"\s*<library:element library:name=\"[^\"]+\"/>" => "", r"<library:library([^>]*)/>" => s"<library:library\1>\n</library:library>")
	elements = join(["\n <library:element library:name=\"$m\"/>" for m in modules])
	write(xlb, replace(text, r"\n?</library:library>" => elements * "\n</library:library>"; count = 1))
end

"""Takes the modules of Pollis in Calc out of the Standard library."""
function remove_calc_modules(standard)
	xlb = joinpath(standard, "script.xlb")
	ours = filter(startswith(CALC_PREFIX), library_modules(xlb))
	foreach(m -> rm(joinpath(standard, "$m.xba"); force = true), ours)
	list_modules!(xlb, filter(!startswith(CALC_PREFIX), library_modules(xlb)))
	ours
end

"""A folder as the file URL LibreOffice keeps for a trusted location."""
function file_url(folder::AbstractString)
	path = rstrip(abspath(folder), ['/', '\\'])
	Sys.iswindows() && (path = "/" * replace(path, '\\' => '/'))
	"file://" * HTTP.URIs.escapepath(path)
end

const SECURE_URLS = r"<item oor:path=\"/org.openoffice.Office.Common/Security/Scripting\"><prop oor:name=\"SecureURL\"[^>]*>(.*?)</prop></item>\n?"s

"""The trusted locations of LibreOffice's settings, as written in registrymodifications.xcu."""
function trusted_locations(xcu)
	isfile(xcu) || return String[]
	m = match(SECURE_URLS, read(xcu, String))
	m === nothing ? String[] : [String(x[1]) for x in eachmatch(r"<it>(.*?)</it>", m[1])]
end

"""Writes the trusted locations of LibreOffice's settings, keeping the rest of registrymodifications.xcu."""
function set_trusted_locations!(xcu, urls)
	text = replace(read(xcu, String), SECURE_URLS => "")
	isempty(urls) && return write(xcu, text)  # no trusted location: no entry, as before one was added
	item = "<item oor:path=\"/org.openoffice.Office.Common/Security/Scripting\"><prop oor:name=\"SecureURL\" oor:op=\"fuse\"><value>" *
		join("<it>$u</it>" for u in urls) * "</value></prop></item>\n"
	write(xcu, replace(text, "</oor:items>" => item * "</oor:items>"; count = 1))
end

function install_calc_into(profile::AbstractString; port::Integer, trust)
	standard = joinpath(profile, "basic", "Standard")
	isfile(joinpath(standard, "script.xlb")) || error("LibreOffice's Standard library is not at $standard: open LibreOffice once, then quit it.")
	remove_calc_modules(standard)
	modules = [CALC_PREFIX => replace(read(CALC_MODULE, String), "{{PORT}}" => string(port)),
		CALC_PREFIX * "Registered" => registered_module()]
	for (name, code) in modules
		write(joinpath(standard, "$name.xba"), module_xml(name, code))
	end
	list_modules!(joinpath(standard, "script.xlb"), vcat(library_modules(joinpath(standard, "script.xlb")), first.(modules)))
	trusted = nothing
	if trust !== nothing
		mkpath(trust)
		xcu = joinpath(profile, "registrymodifications.xcu")
		isfile(xcu) || error("LibreOffice's settings are not at $xcu: open LibreOffice once, then quit it.")
		trusted = xml_text(file_url(trust))
		urls = trusted_locations(xcu)
		if !(trusted in urls)  # recorded only when added here, so that uninstall_calc leaves a location the user had
			set_trusted_locations!(xcu, vcat(urls, trusted))
			write(joinpath(profile, TRUSTED_RECORD), trusted)
		end
	end
	(standard = standard, trusted = trusted)
end

function uninstall_calc_from(profile::AbstractString)
	standard = joinpath(profile, "basic", "Standard")
	removed = isfile(joinpath(standard, "script.xlb")) ? remove_calc_modules(standard) : String[]
	record = joinpath(profile, TRUSTED_RECORD)
	if isfile(record)
		xcu = joinpath(profile, "registrymodifications.xcu")
		trusted = strip(read(record, String))
		isfile(xcu) && set_trusted_locations!(xcu, filter(!=(trusted), trusted_locations(xcu)))
		rm(record)
	end
	!isempty(removed)
end

"""
    install_calc(; port = 2700, trust = nothing) -> String

Puts the add-on Pollis in Calc into LibreOffice: Basic modules in the Standard library of LibreOffice's profile, with the
worksheet functions `JL_EVAL`, `JL_CALL` and a function `JL_NAME` for each function registered with `@excel`, which call
the server on `port`. Run it with LibreOffice quit, after the functions are registered (as `serve` registers those of
the startup file), and again after registering more. `trust`, a folder, is made a trusted location of LibreOffice, so
that spreadsheets saved there call the functions under LibreOffice's default macro security; it is made if missing.
Returns the folder of the Standard library.
"""
function install_calc(; port::Integer = STATE.port, trust::Union{Nothing,AbstractString} = nothing)
	libreoffice_running() && error("Quit LibreOffice first: it rewrites its libraries and settings when it quits.")
	result = install_calc_into(libreoffice_profile(); port, trust)
	println("Installed Pollis in Calc: JL_EVAL, JL_CALL and ", length(FUNCTIONS), " registered functions, in LibreOffice's Standard library",
		trust === nothing ? "" : "; trusted location: $trust")
	result.standard
end

"""
    uninstall_calc() -> Bool

Takes the add-on Pollis in Calc out of LibreOffice: its modules from the Standard library, and the trusted location
`install_calc` added. Run it with LibreOffice quit. True if the modules were there.
"""
function uninstall_calc()
	libreoffice_running() && error("Quit LibreOffice first: it rewrites its libraries and settings when it quits.")
	uninstall_calc_from(libreoffice_profile())
end
