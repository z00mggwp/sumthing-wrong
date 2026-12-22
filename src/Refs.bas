' Reads cell references in a formula, as in =SUM(B2:$B$9)*$Prices.C4
Option Explicit

' "B" = 1. Gives 0 for something that is no column
Function ColumnNumber(ByVal s As String) As Long
	Dim i As Integer, c As Integer, n As Long
	For i = 1 To Len(s)
		c = Asc(UCase(Mid(s, i, 1))) - 64
		If c < 1 Or c > 26 Then
			ColumnNumber = 0
			Exit Function
		End If
		n = n * 26 + c
	Next
	If n > 16384 Then n = 0
	ColumnNumber = n
End Function

Function ColumnName(ByVal n As Long) As String
	Dim s As String
	Do While n > 0
		s = Chr(65 + (n - 1) Mod 26) & s
		n = (n - 1) \ 26
	Loop
	ColumnName = s
End Function

Function IsWord(ByVal c As String) As Boolean
	Dim a As Long
	IsWord = False
	If c = "" Then Exit Function
	a = Asc(c)
	IsWord = (a >= 48 And a <= 57) Or (a >= 65 And a <= 90) Or (a >= 97 And a <= 122) Or a = 95 Or a = 36 Or a > 127 Or a < 0
End Function

Function OnlyDigits(ByVal s As String) As Boolean
	Dim i As Long, a As Long
	OnlyDigits = False
	If s = "" Then Exit Function
	For i = 1 To Len(s)
		a = Asc(Mid(s, i, 1))
		If a < 48 Or a > 57 Then Exit Function
	Next
	OnlyDigits = True
End Function

' Is this word a cell? Then its column and row, both from 1, and whether they have a $
Function ReadCell(ByVal s As String, nCol As Long, nRow As Long, bCol As Boolean, bRow As Boolean) As Boolean
	Dim i As Integer, sCol As String
	ReadCell = False
	bCol = (Left(s, 1) = "$")
	If bCol Then s = Mid(s, 2)
	i = 1
	Do While i <= Len(s)
		If Not (UCase(Mid(s, i, 1)) >= "A" And UCase(Mid(s, i, 1)) <= "Z") Then Exit Do
		i = i + 1
	Loop
	If i = 1 Or i > 4 Then Exit Function
	sCol = Left(s, i - 1)
	s = Mid(s, i)
	bRow = (Left(s, 1) = "$")
	If bRow Then s = Mid(s, 2)
	If Len(s) > 7 Then Exit Function
	If Not OnlyDigits(s) Then Exit Function
	nCol = ColumnNumber(sCol)
	nRow = CLng(s)
	ReadCell = nCol > 0 And nRow > 0
End Function

' The formula with each cell written as its distance from (nCol, nRow). Two formulas that were
' copied from each other become equal. With bBack the other way round.
Function Relative(ByVal s As String, ByVal nCol As Long, ByVal nRow As Long) As String
	Dim i As Long, j As Long, sOut As String, sWord As String, c As String
	Dim nC As Long, nR As Long, bC As Boolean, bR As Boolean
	i = 1
	Do While i <= Len(s)
		c = Mid(s, i, 1)
		If c = """" Or c = "'" Then
			j = InStr(i + 1, s, c)
			If j = 0 Then j = Len(s)
			sOut = sOut & Mid(s, i, j - i + 1)
			i = j + 1
		ElseIf IsWord(c) Then
			j = i
			Do While IsWord(Mid(s, j, 1))
				j = j + 1
			Loop
			sWord = Mid(s, i, j - i)
			c = Mid(s, j, 1)
			If c <> "." And c <> "(" Then
				If ReadCell(sWord, nC, nR, bC, bR) Then
					sWord = Chr(1) & IIf(bC, "A" & nC, "R" & (nC - nCol)) & "," & IIf(bR, "A" & nR, "R" & (nR - nRow)) & Chr(2)
				End If
			End If
			sOut = sOut & sWord
			i = j
		Else
			sOut = sOut & c
			i = i + 1
		End If
	Loop
	Relative = sOut
End Function

' The opposite of Relative: the formula as it is written in (nCol, nRow)
Function Absolute(ByVal s As String, ByVal nCol As Long, ByVal nRow As Long) As String
	Dim i As Long, j As Long, sOut As String, aPart, n As Long
	i = 1
	Do
		j = InStr(i, s, Chr(1))
		If j = 0 Then Exit Do
		sOut = sOut & Mid(s, i, j - i)
		i = InStr(j, s, Chr(2))
		aPart = Split(Mid(s, j + 1, i - j - 1), ",")
		n = CLng(Mid(aPart(0), 2))
		If Left(aPart(0), 1) = "A" Then
			sOut = sOut & "$" & ColumnName(n)
		Else
			sOut = sOut & ColumnName(n + nCol)
		End If
		n = CLng(Mid(aPart(1), 2))
		If Left(aPart(1), 1) = "A" Then
			sOut = sOut & "$" & n
		Else
			sOut = sOut & (n + nRow)
		End If
		i = i + 1
	Loop
	Absolute = sOut & Mid(s, i)
End Function

' All cells and ranges of a formula: Array(sheet name or "", first column, first row, last column, last row), from 0
Function AllRefs(ByVal s As String) As Variant
	Dim aOut(), n As Long, i As Long, j As Long, sWord As String, c As String, sSheet As String
	Dim nC As Long, nR As Long, bC As Boolean, bR As Boolean, bRange As Boolean, aLast
	ReDim aOut(0 To 63)
	i = 1
	Do While i <= Len(s) And n < 64
		c = Mid(s, i, 1)
		If c = """" Then
			j = InStr(i + 1, s, c)
			If j = 0 Then j = Len(s)
			i = j + 1
			bRange = False
		ElseIf c = "'" Then
			j = InStr(i + 1, s, c)
			If j = 0 Then j = Len(s)
			If Mid(s, j + 1, 1) = "." Then
				sSheet = Mid(s, i + 1, j - i - 1)
				j = j + 1
			End If
			i = j + 1
		ElseIf IsWord(c) Then
			j = i
			Do While IsWord(Mid(s, j, 1))
				j = j + 1
			Loop
			sWord = Mid(s, i, j - i)
			c = Mid(s, j, 1)
			i = j
			If c = "." Then
				If Left(sWord, 1) = "$" Then sWord = Mid(sWord, 2)
				If Not OnlyDigits(sWord) Then sSheet = sWord
				i = j + 1
			ElseIf c <> "(" And ReadCell(sWord, nC, nR, bC, bR) Then
				If bRange And n > 0 Then
					aLast = aOut(n - 1)
					aLast(3) = nC - 1
					aLast(4) = nR - 1
					aOut(n - 1) = aLast
				Else
					aOut(n) = Array(sSheet, nC - 1, nR - 1, nC - 1, nR - 1)
					n = n + 1
				End If
				sSheet = ""
				bRange = (c = ":")
				If bRange Then i = j + 1
			Else
				sSheet = ""
				bRange = False
			End If
		Else
			If c <> "$" Then
				sSheet = ""
				bRange = False
			End If
			i = i + 1
		End If
	Loop
	If n = 0 Then
		AllRefs = Array()
	Else
		ReDim Preserve aOut(0 To n - 1)
		AllRefs = aOut
	End If
End Function
