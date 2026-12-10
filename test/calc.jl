# The add-on Pollis in Calc, put into and taken out of a LibreOffice profile made in a temporary folder: the modules of the
# Standard library, the user's own modules kept, the registered functions, the port, and the trusted locations.
using PollisSpreadsheets, Test
using PollisSpreadsheets: install_calc_into, uninstall_calc_from, library_modules, trusted_locations, file_url, FUNCTIONS, TRUSTED_RECORD

function fake_profile()
	profile = mktempdir()
	standard = mkpath(joinpath(profile, "basic", "Standard"))
	write(joinpath(standard, "script.xlb"), """
	<?xml version="1.0" encoding="UTF-8"?>
	<!DOCTYPE library:library PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "library.dtd">
	<library:library xmlns:library="http://openoffice.org/2000/library" library:name="Standard" library:readonly="false" library:passwordprotected="false">
	 <library:element library:name="Module1"/>
	</library:library>
	""")
	write(joinpath(standard, "Module1.xba"), "the user's own module")
	write(joinpath(profile, "registrymodifications.xcu"), """
	<?xml version="1.0" encoding="UTF-8"?>
	<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
	<item oor:path="/org.openoffice.Office.Common/Misc"><prop oor:name="FirstRun" oor:op="fuse"><value>false</value></prop></item>
	<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="SecureURL" oor:op="fuse"><value><it>file:///Users/someone/Trusted</it></value></prop></item>
	</oor:items>
	""")
	profile
end

@testset "Pollis in Calc" begin
	empty!(FUNCTIONS)
	excel(x -> 3x, "TRIPLE"; description = "Three times x.", args = ["x"])
	excel((x, y) -> x .+ y, "STATS.ADD"; args = ["x", "y"])

	@test file_url("/Users/someone/Pollis Cabinet/calc/") == "file:///Users/someone/Pollis%20Cabinet/calc"

	profile = fake_profile()
	standard = joinpath(profile, "basic", "Standard")
	xcu = joinpath(profile, "registrymodifications.xcu")
	folder = joinpath(profile, "Pollis Cabinet", "calc")
	result = install_calc_into(profile; port = 2701, trust = folder)
	@test library_modules(joinpath(standard, "script.xlb")) == ["Module1", "PollisInCalc", "PollisInCalcRegistered"]
	@test read(joinpath(standard, "Module1.xba"), String) == "the user's own module"
	code = read(joinpath(standard, "PollisInCalc.xba"), String)
	@test occursin("http://localhost:2701", code) && !occursin("{{PORT}}", code)
	@test occursin("script:name=\"PollisInCalc\"", code)
	@test occursin("Function JL_EVAL(Optional code As Variant) As Variant", code)
	@test occursin("&quot;", code) && !occursin("\"\"\"\"", code)  # the Basic code as XML text
	registered = read(joinpath(standard, "PollisInCalcRegistered.xba"), String)
	@test occursin("Function JL_TRIPLE(Optional a1 As Variant) As Variant", registered)
	@test occursin("JL_TRIPLE = CallJulia(&quot;TRIPLE&quot;, Arguments(a1))", registered)
	@test occursin("Function JL_STATS_ADD(Optional a1 As Variant, Optional a2 As Variant) As Variant", registered)
	@test isdir(folder)
	@test trusted_locations(xcu) == ["file:///Users/someone/Trusted", file_url(folder)]
	@test occursin("<prop oor:name=\"FirstRun\"", read(xcu, String))
	@test count("Security/Scripting", read(xcu, String)) == 1

	# installed again: the modules replaced, not repeated, and the trusted location not added twice
	install_calc_into(profile; port = 2700, trust = folder)
	@test library_modules(joinpath(standard, "script.xlb")) == ["Module1", "PollisInCalc", "PollisInCalcRegistered"]
	@test occursin("http://localhost:2700", read(joinpath(standard, "PollisInCalc.xba"), String))
	@test trusted_locations(xcu) == ["file:///Users/someone/Trusted", file_url(folder)]

	@test uninstall_calc_from(profile)
	@test library_modules(joinpath(standard, "script.xlb")) == ["Module1"]
	@test !isfile(joinpath(standard, "PollisInCalc.xba")) && isfile(joinpath(standard, "Module1.xba"))
	@test trusted_locations(xcu) == ["file:///Users/someone/Trusted"]
	@test !isfile(joinpath(profile, TRUSTED_RECORD))
	@test !uninstall_calc_from(profile)
	PollisSpreadsheets.set_trusted_locations!(xcu, String[])
	@test !occursin("Security/Scripting", read(xcu, String))
	PollisSpreadsheets.set_trusted_locations!(xcu, ["file:///Users/someone/Trusted"])

	# a location the user had already trusted stays when the add-on is taken out
	own = mktempdir()
	PollisSpreadsheets.set_trusted_locations!(xcu, vcat(trusted_locations(xcu), file_url(own)))
	install_calc_into(profile; port = 2700, trust = own)
	uninstall_calc_from(profile)
	@test trusted_locations(xcu) == ["file:///Users/someone/Trusted", file_url(own)]
	empty!(FUNCTIONS)
end
