using PollisSpreadsheets, Test, HTTP, JSON3
using PollisSpreadsheets: from_excel, to_excel, metadata, functions_js, FUNCTIONS, body_bytes, manifest

@testset "values from Excel" begin
	@test from_excel([[1, 2], [3, 4]]) == [1.0 2.0; 3.0 4.0]
	@test from_excel([[1, 2], [3, 4]]) isa Matrix{Float64}
	@test from_excel([[5]]) === 5.0
	@test from_excel(7) === 7.0
	@test from_excel("") === missing
	@test from_excel(true) === true
	m = from_excel([["city", "population"], ["Oxford", 162100]])
	@test m == Any["city" "population"; "Oxford" 162100.0]
end

@testset "values to Excel" begin
	@test to_excel([1, 3]) == [Any[1.0], Any[3.0]]
	@test to_excel([1 2; 3 4]) == [Any[1.0, 2.0], Any[3.0, 4.0]]
	@test to_excel((city=["Oxford", "Bruges"], population=[162100, 118000])) ==
		[Any["city", "population"], Any["Oxford", 162100.0], Any["Bruges", 118000.0]]
	@test to_excel([(a=1, b="x"), (a=2, b="y")]) == [Any["a", "b"], Any[1.0, "x"], Any[2.0, "y"]]
	@test to_excel(nothing) == [Any[""]]
	@test to_excel(missing) == [Any[""]]
	@test to_excel(Inf) == [Any["Inf"]]
	@test to_excel(1 + 2im) == [Any["1 + 2im"]]
	@test to_excel(:x) == [Any["x"]]
	@test to_excel(Float64[]) == [Any[""]]
end

@testset "range_table" begin
	t = range_table(Any["x" "y"; 1.0 2.0; 3.0 4.0])
	@test t == (x=[1.0, 3.0], y=[2.0, 4.0])
	@test eltype(t.x) == Float64
end

@testset "registering functions" begin
	empty!(FUNCTIONS)
	@test excel(x -> 3x, "triple"; description="Three times x.") == "JL.TRIPLE"
	@test FUNCTIONS["TRIPLE"].args == ["x"]
	@test FUNCTIONS["TRIPLE"].description == "Three times x."
	@test_throws ArgumentError excel(identity, "eval")
	@test_throws ArgumentError excel(identity, "two words")
	@test_throws ArgumentError excel(identity, "1st")

	@excel "Hypotenuse of a right triangle." function hypotenuse(a, b::Real)
		sqrt(a^2 + b^2)
	end
	@test hypotenuse(3, 4) == 5
	@test FUNCTIONS["HYPOTENUSE"].args == ["a", "b"]
	@test FUNCTIONS["HYPOTENUSE"].description == "Hypotenuse of a right triangle."
	@excel halve(x) = x / 2
	@test FUNCTIONS["HALVE"].args == ["x"]

	functions = JSON3.read(metadata()).functions
	@test [f.id for f in functions] == ["EVAL", "CALL", "HALVE", "HYPOTENUSE", "TRIPLE"]
	@test [p.name for p in functions[4].parameters] == ["a", "b"]
	@test occursin("""associateUserFunctions([{"id":"HALVE","arity":1},{"id":"HYPOTENUSE","arity":2},{"id":"TRIPLE","arity":1}]);""", functions_js())
end

@testset "the manifest" begin
	xml = manifest(2701)
	@test occursin("http://localhost:2701/functions.json", xml)
	@test !occursin("{{", xml)
end

module Sheet end

@testset "the server" begin
	empty!(FUNCTIONS)
	excel((x, y) -> x .+ y, "add")
	port = 27012
	before = names(Sheet; all=true)
	serve(; port=port, mod=Sheet)
	@test names(Sheet; all=true) == before
	post(path, body) = JSON3.read(body_bytes(HTTP.post("http://127.0.0.1:$port$path", ["Content-Type" => "application/json"], JSON3.write(body))))
	try
		@test post("/eval", (code="1 + 1",)).value == [[2.0]]
		@test post("/eval", (code="using LinearAlgebra",)).ok
		@test post("/call", (name="eigvals", args=[[[2, 1], [1, 2]]])).value == [[1.0], [3.0]]
		@test post("/call", (name="ADD", args=[[[1], [2]], [[2], [1]]])).value == [[3.0], [3.0]]
		@test !isdefined(Sheet, :Statistics)
		@test post("/call", (name="Statistics.mean", args=[[[1], [2], [6]]])).value == [[3.0]]
		@test isdefined(Sheet, :Statistics)
		missing_package = post("/call", (name="NotAPackage.f", args=[]))
		@test !missing_package.ok
		@test occursin("NotAPackage is not installed", missing_package.error)
		undefined = post("/eval", (code="not_defined_here",))
		@test !undefined.ok
		@test occursin("UndefVarError", undefined.error)
		batch = post("/batch", (calls=[(code="2 + 3",), (name="ADD", args=[[[1, 2]], [[10, 20]]]), (code="not_defined_here",), (name="eigvals", args=[[[4, 0], [0, 9]]])],)).answers
		@test [a.ok for a in batch] == [true, true, false, true]
		@test batch[1].value == [[5.0]]
		@test batch[2].value == [[11.0, 22.0]]
		@test occursin("UndefVarError", batch[3].error)
		@test batch[4].value == [[4.0], [9.0]]
		@test post("/batch", (calls=[],)).answers == []
		status = JSON3.read(body_bytes(HTTP.get("http://127.0.0.1:$port/status")))
		@test status.functions == ["ADD"]
		@test HTTP.get("http://127.0.0.1:$port/taskpane.html").status == 200
		@test HTTP.get("http://127.0.0.1:$port/../Project.toml"; status_exception=false).status == 404
	finally
		stop()
	end
end

@testset "the startup file" begin
	empty!(FUNCTIONS)
	file = joinpath(mktempdir(), "excel", "startup.jl")
	sheet = Module(:StartupSheet)
	PollisSpreadsheets.run_startup(file, sheet)
	@test isfile(file)
	@test haskey(FUNCTIONS, "ADD")
	@test FUNCTIONS["ADD"].args == ["x", "y"]
	@test isdefined(sheet, :LinearAlgebra)
end
include("calc.jl")
include("google.jl")
