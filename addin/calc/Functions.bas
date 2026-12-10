REM Pollis in Calc: Julia functions in the formulas of LibreOffice Calc.
REM Each function sends its call to the server of PollisSpreadsheets.jl, serve() in the Julia REPL, with LibreOffice's own
REM HTTP (its Universal Content Broker), as the add-in Pollis in Excel does with fetch, and gives the answer to the cell:
REM a single value, or an array of values for a range entered as an array formula (Ctrl+Shift+Enter).
REM install_calc() writes this module into the Standard library of LibreOffice's profile, with the port of the server
REM written into SERVER, and the functions registered with @excel in a module after it.
Option Explicit

Private Const SERVER As String = "http://localhost:{{PORT}}"
Private Const ADVICE As String = "Julia: no answer from the server of PollisSpreadsheets at http://localhost:{{PORT}}. Start it in the Julia REPL: using PollisSpreadsheets; serve()"

REM The JSON being read, and the place reached in it
Private json As String
Private at As Long

REM =JL_EVAL("sqrt(2)"): evaluates Julia code and gives its value.
Function JL_EVAL(Optional code As Variant) As Variant
	If IsMissing(code) Then
		JL_EVAL = "Julia: JL_EVAL needs Julia code as text, such as JL_EVAL(""sqrt(2)"")"
		Exit Function
	End If
	JL_EVAL = Ask("/eval", "{""code"":" & JsonText(CStr(code)) & "}")
End Function

REM =JL_CALL("eigvals"; A1:B2): calls a Julia function with values or ranges of the sheet, up to nine.
Function JL_CALL(Optional name As Variant, Optional a1 As Variant, Optional a2 As Variant, Optional a3 As Variant, _
		Optional a4 As Variant, Optional a5 As Variant, Optional a6 As Variant, Optional a7 As Variant, _
		Optional a8 As Variant, Optional a9 As Variant) As Variant
	If IsMissing(name) Then
		JL_CALL = "Julia: JL_CALL needs the name of a Julia function, such as JL_CALL(""eigvals""; A1:B2)"
		Exit Function
	End If
	JL_CALL = CallJulia(CStr(name), Arguments(a1, a2, a3, a4, a5, a6, a7, a8, a9))
End Function

REM The arguments given, as a JSON list: Calc leaves the others missing.
Function Arguments(Optional a1 As Variant, Optional a2 As Variant, Optional a3 As Variant, Optional a4 As Variant, _
		Optional a5 As Variant, Optional a6 As Variant, Optional a7 As Variant, Optional a8 As Variant, _
		Optional a9 As Variant) As String
	Dim list As String
	list = ""
	If Not IsMissing(a1) Then list = list & "," & JsonValue(a1)
	If Not IsMissing(a2) Then list = list & "," & JsonValue(a2)
	If Not IsMissing(a3) Then list = list & "," & JsonValue(a3)
	If Not IsMissing(a4) Then list = list & "," & JsonValue(a4)
	If Not IsMissing(a5) Then list = list & "," & JsonValue(a5)
	If Not IsMissing(a6) Then list = list & "," & JsonValue(a6)
	If Not IsMissing(a7) Then list = list & "," & JsonValue(a7)
	If Not IsMissing(a8) Then list = list & "," & JsonValue(a8)
	If Not IsMissing(a9) Then list = list & "," & JsonValue(a9)
	Arguments = "[" & Mid(list, 2) & "]"
End Function

REM A call of the function name, registered with @excel or any Julia name, with the arguments of a JSON list.
Function CallJulia(name As String, arguments As String) As Variant
	CallJulia = Ask("/call", "{""name"":" & JsonText(name) & ",""args"":" & arguments & "}")
End Function

REM The answer of the server to a request, as the cell shows it; its advice when it does not answer.
Private Function Ask(path As String, body As String) As Variant
	Dim reply As String
	On Error GoTo NoServer
	reply = Post(path, body)
	On Error GoTo 0
	Ask = Answer(reply)
	Exit Function
NoServer:
	Ask = ADVICE
End Function

REM Sends body to the server's path by HTTP POST, and gives the text of its reply.
Private Function Post(path As String, body As String) As String
	Dim broker As Object, content As Object, source As Object, sink As Object, writer As Object, reader As Object
	Dim command As New com.sun.star.ucb.Command
	Dim argument As New com.sun.star.ucb.PostCommandArgument2
	Dim text As String
	broker = createUnoService("com.sun.star.ucb.UniversalContentBroker")
	content = broker.queryContent(broker.createContentIdentifier(SERVER & path))
	source = createUnoService("com.sun.star.io.Pipe")
	writer = createUnoService("com.sun.star.io.TextOutputStream")
	writer.setOutputStream(source)
	writer.setEncoding("UTF-8")
	writer.writeString(body)
	writer.closeOutput()
	sink = createUnoService("com.sun.star.io.Pipe")
	argument.Source = source
	argument.Sink = sink
	argument.MediaType = "application/json"
	argument.Referer = ""
	command.Name = "post"
	command.Handle = -1
	command.Argument = argument
	content.execute(command, 0, Nothing)
	sink.closeOutput()
	reader = createUnoService("com.sun.star.io.TextInputStream")
	reader.setInputStream(sink)
	reader.setEncoding("UTF-8")
	text = ""
	Do While Not reader.isEOF()
		text = text & reader.readString(Array(), False)
	Loop
	reader.closeInput()
	Post = text
End Function

REM ---------------------------------------------------------------- values from Calc to JSON

REM A value of a cell, or a range (a two-dimensional array), as JSON: a range as its rows, an empty cell as "".
Private Function JsonValue(v As Variant) As String
	Dim i As Long, j As Long, rows As String, row As String
	If IsArray(v) Then
		rows = ""
		For i = LBound(v, 1) To UBound(v, 1)
			row = ""
			For j = LBound(v, 2) To UBound(v, 2)
				row = row & "," & JsonValue(v(i, j))
			Next j
			rows = rows & ",[" & Mid(row, 2) & "]"
		Next i
		JsonValue = "[" & Mid(rows, 2) & "]"
	ElseIf IsEmpty(v) Or IsNull(v) Then
		JsonValue = """"""
	ElseIf VarType(v) = 8 Then
		JsonValue = JsonText(v)
	ElseIf VarType(v) = 11 Then
		If v Then
			JsonValue = "true"
		Else
			JsonValue = "false"
		End If
	Else
		JsonValue = JsonNumber(v)
	End If
End Function

REM A number as JSON, with a decimal point whatever the locale (Str's, not CStr's). Str gives at most 15 digits, as all
REM of LibreOffice's conversions do: when they do not give the same number back, its exact decimal expansion is sent.
Private Function JsonNumber(x As Variant) As String
	Dim text As String
	text = Trim(Str(x))
	If Left(text, 1) = "." Then text = "0" & text
	If Left(text, 2) = "-." Then text = "-0" & Mid(text, 2)
	If Val(text) = x Then
		JsonNumber = text
	Else
		JsonNumber = ExactNumber(CDbl(x))
	End If
End Function

REM The decimal expansion of x = m * 2^k (m an integer below 2^53), worked out in limbs of seven digits, and cut after
REM 25 significant digits: Julia rounds it back to x, as the part cut off is far below half the last bit of x.
Private Function ExactNumber(x As Double) As String
	Dim y As Double, k As Long, limbs() As Double, n As Long, i As Long, factor As Double, carry As Double, t As Double
	Dim digits As String, sign As String, places As Long, first As Long
	sign = ""
	If x < 0 Then sign = "-"
	y = Abs(x)
	k = 0
	Do While y >= 9007199254740992#
		y = y / 2
		k = k + 1
	Loop
	Do While y <> Int(y)
		y = y * 2
		k = k - 1
	Loop
	n = 0
	ReDim limbs(0 To 0)
	Do
		ReDim Preserve limbs(0 To n)
		limbs(n) = Remainder(y)
		y = (y - limbs(n)) / 10000000#
		n = n + 1
	Loop While y > 0
	If k >= 0 Then factor = 2 Else factor = 5
	For i = 1 To Abs(k)
		carry = 0
		For n = 0 To UBound(limbs)
			t = limbs(n) * factor + carry
			limbs(n) = Remainder(t)
			carry = (t - limbs(n)) / 10000000#
		Next n
		If carry > 0 Then
			ReDim Preserve limbs(0 To UBound(limbs) + 1)
			limbs(UBound(limbs)) = carry
		End If
	Next i
	digits = Trim(Str(limbs(UBound(limbs))))
	For n = UBound(limbs) - 1 To 0 Step -1
		digits = digits & Right("000000" & Trim(Str(limbs(n))), 7)
	Next n
	If k < 0 Then
		places = -k
		If Len(digits) <= places Then digits = String(places - Len(digits) + 1, "0") & digits
		digits = Left(digits, Len(digits) - places) & "." & Right(digits, places)
		first = 1
		Do While Mid(digits, first, 1) = "0" Or Mid(digits, first, 1) = "."
			first = first + 1
		Loop
		If Len(digits) > first + 25 Then digits = Left(digits, first + 25)
	End If
	ExactNumber = sign & digits
End Function

REM The last seven digits of a whole number below 2^53, exactly.
Private Function Remainder(v As Double) As Double
	Dim q As Double, r As Double
	q = Int(v / 10000000#)
	r = v - q * 10000000#
	If r < 0 Then r = r + 10000000#
	If r >= 10000000# Then r = r - 10000000#
	Remainder = r
End Function

REM Text as a JSON string.
Private Function JsonText(s As String) As String
	Dim out As String, k As Long, c As String, n As Long
	out = ""
	For k = 1 To Len(s)
		c = Mid(s, k, 1)
		n = Asc(c)
		If c = """" Then
			out = out & "\"""
		ElseIf c = "\" Then
			out = out & "\\"
		ElseIf n < 32 Then
			out = out & "\u" & Right("000" & Hex(n), 4)
		Else
			out = out & c
		End If
	Next k
	JsonText = """" & out & """"
End Function

REM ---------------------------------------------------------------- the server's answer to Calc

REM The value the cell shows: one value, or the rows of an array; the error Julia gave, as text.
Private Function Answer(text As String) As Variant
	Dim reply As Variant, rows As Variant, row As Variant, cells() As Variant
	Dim i As Long, j As Long, width As Long
	json = text
	at = 1
	reply = ParseValue()
	If Not Field(reply, "ok") Then
		Answer = "Julia: " & Field(reply, "error")
		Exit Function
	End If
	rows = Field(reply, "value")
	width = 1
	For i = 0 To UBound(rows)
		row = rows(i)
		If UBound(row) + 1 > width Then width = UBound(row) + 1
	Next i
	If UBound(rows) = 0 And width = 1 Then
		row = rows(0)
		Answer = row(0)
		Exit Function
	End If
	ReDim cells(0 To UBound(rows), 0 To width - 1)
	For i = 0 To UBound(rows)
		row = rows(i)
		For j = 0 To width - 1
			If j <= UBound(row) Then
				cells(i, j) = row(j)
			Else
				cells(i, j) = ""
			End If
		Next j
	Next i
	Answer = cells
End Function

REM The value of key in an object of ParseValue, a list of pairs.
Private Function Field(pairs As Variant, key As String) As Variant
	Dim k As Long, pair As Variant
	For k = 0 To UBound(pairs)
		pair = pairs(k)
		If pair(0) = key Then
			Field = pair(1)
			Exit Function
		End If
	Next k
	Field = ""
End Function

REM ---------------------------------------------------------------- JSON read: objects as lists of pairs (key, value), arrays as arrays

Private Function ParseValue() As Variant
	Dim c As String, nothingThere As Variant
	SkipSpace()
	c = Mid(json, at, 1)
	If c = "{" Then
		ParseValue = ParseObject()
	ElseIf c = "[" Then
		ParseValue = ParseArray()
	ElseIf c = """" Then
		ParseValue = ParseString()
	ElseIf c = "t" Then
		at = at + 4
		ParseValue = True
	ElseIf c = "f" Then
		at = at + 5
		ParseValue = False
	ElseIf c = "n" Then
		at = at + 4
		ParseValue = nothingThere
	Else
		ParseValue = ParseNumber()
	End If
End Function

Private Function ParseObject() As Variant
	Dim pairs() As Variant, n As Long, key As String, c As String
	n = 0
	at = at + 1
	SkipSpace()
	If Mid(json, at, 1) = "}" Then
		at = at + 1
		ParseObject = Array()
		Exit Function
	End If
	Do
		SkipSpace()
		key = ParseString()
		SkipSpace()
		at = at + 1
		ReDim Preserve pairs(0 To n)
		pairs(n) = Array(key, ParseValue())
		n = n + 1
		SkipSpace()
		c = Mid(json, at, 1)
		at = at + 1
		If c <> "," Then Exit Do
	Loop
	ParseObject = pairs
End Function

Private Function ParseArray() As Variant
	Dim items() As Variant, n As Long, c As String
	n = 0
	at = at + 1
	SkipSpace()
	If Mid(json, at, 1) = "]" Then
		at = at + 1
		ParseArray = Array()
		Exit Function
	End If
	Do
		ReDim Preserve items(0 To n)
		items(n) = ParseValue()
		n = n + 1
		SkipSpace()
		c = Mid(json, at, 1)
		at = at + 1
		If c <> "," Then Exit Do
	Loop
	ParseArray = items
End Function

Private Function ParseString() As String
	Dim out As String, quote As Long, slash As Long, c As String
	out = ""
	at = at + 1
	Do
		quote = InStr(at, json, """")
		slash = InStr(at, json, "\")
		If slash = 0 Or quote < slash Then
			out = out & Mid(json, at, quote - at)
			at = quote + 1
			Exit Do
		End If
		out = out & Mid(json, at, slash - at)
		c = Mid(json, slash + 1, 1)
		at = slash + 2
		If c = "n" Then
			out = out & Chr(10)
		ElseIf c = "t" Then
			out = out & Chr(9)
		ElseIf c = "r" Then
			out = out & Chr(13)
		ElseIf c = "b" Then
			out = out & Chr(8)
		ElseIf c = "f" Then
			out = out & Chr(12)
		ElseIf c = "u" Then
			out = out & Chr(CLng("&H" & Mid(json, at, 4)))
			at = at + 4
		Else
			out = out & c
		End If
	Loop
	ParseString = out
End Function

Private Function ParseNumber() As Double
	Dim start As Long
	start = at
	Do While at <= Len(json) And InStr("+-0123456789.eE", Mid(json, at, 1)) > 0
		at = at + 1
	Loop
	ParseNumber = Val(Mid(json, start, at - start))
End Function

Private Sub SkipSpace()
	Do While at <= Len(json) And InStr(" " & Chr(9) & Chr(10) & Chr(13), Mid(json, at, 1)) > 0
		at = at + 1
	Loop
End Sub
