' Looks for cells that make a sheet calculate something else than you think.
Option Explicit

' From FormulaResult and NumberFormat. Their own names, such as ERROR, are words of Basic
Private Const IN_ERROR = 4
Private Const AS_DATE = 2
Private Const AS_PERCENT = 128
Private Const AS_TEXT = 256

' One thing that was found is an array:
' 0 kind, 1 place as text, 2 title, 3 reason, 4 what the repair does or "",
' 5 sheet, 6 first column, 7 first row, 8 last column, 9 last row (from 0), 10 new formula or ""
Private aFound()
Private nFound As Long
Private oDocument
Private nErrorsBehind As Long
Private nErrorsFirst As Long

Private Sub Add(sKind As String, nSheet As Long, c1 As Long, r1 As Long, c2 As Long, r2 As Long, _
		sTitle As String, sWhy As String, sFix As String, sFormula As String)
	Dim sPlace As String
	' In one line, Basic would take the next line into the If as well
	If nFound > UBound(aFound) Then
		ReDim Preserve aFound(0 To 2 * nFound)
	End If
	sPlace = ColumnName(c1 + 1) & (r1 + 1)
	If c1 <> c2 Or r1 <> r2 Then sPlace = sPlace & ":" & ColumnName(c2 + 1) & (r2 + 1)
	aFound(nFound) = Array(sKind, sPlace, sTitle, sWhy, sFix, nSheet, c1, r1, c2, r2, sFormula)
	nFound = nFound + 1
End Sub

Function Find(oDoc) As Variant
	Dim i As Long, a
	oDocument = oDoc
	ReDim aFound(0 To 63)
	nFound = 0
	nErrorsBehind = 0
	nErrorsFirst = 0
	UseLocale(oDoc)
	If Not oDoc.isAutomaticCalculationEnabled() Then
		Add("manual", 0, 0, 0, 0, 0, "Nothing is calculated again", _
			"AutoCalculate is off. The results stay as they are when you change a number.", "Switches AutoCalculate on", "")
	End If
	For i = 0 To oDoc.Sheets.Count - 1
		OneSheet(oDoc.Sheets.getByIndex(i), i)
	Next
	' With a single first error it is clear who is to blame for the others
	If nErrorsFirst = 1 And nErrorsBehind > 0 Then
		For i = 0 To nFound - 1
			If aFound(i)(0) = "error" Then
				a = aFound(i)
				a(3) = a(3) & " " & IIf(nErrorsBehind = 1, "One more cell shows", nErrorsBehind & " more cells show") & " an error because of this one."
				aFound(i) = a
			End If
		Next
	End If
	If nFound = 0 Then
		Find = Array()
	Else
		ReDim Preserve aFound(0 To nFound - 1)
		Find = aFound
	End If
End Function

' A text that begins with = looks like a formula here, but its value is the same text
Private Function IsFormula(ByVal s As String, vValue) As Boolean
	IsFormula = (Left(s, 1) = "=" Or Left(s, 2) = "{=")
	If VarType(vValue) = 8 Then
		If vValue = s Then IsFormula = False
	End If
End Function

' Functions that pass over a text without a word
Private Function Adds(ByVal sFormula As String) As Boolean
	Dim s
	Adds = False
	If InStr(sFormula, "(") = 0 Then Exit Function
	For Each s In Array("SUM(", "AVERAGE(", "MIN(", "MAX(", "COUNT(", "PRODUCT(", "MEDIAN(", "SUMIF(", "SUMIFS(", "SUBTOTAL(")
		If InStr(sFormula, s) > 0 Then
			Adds = True
			Exit Function
		End If
	Next
End Function

Private Sub OneSheet(oSheet, ByVal nSheet As Long)
	Dim oCursor, oUsed, aValue, aFormula, nCols As Long, nRows As Long, c As Long, r As Long
	Dim aRef, i As Long, k As Long, s As String
	oCursor = oSheet.createCursor()
	oCursor.gotoEndOfUsedArea(False)
	nCols = oCursor.RangeAddress.EndColumn
	nRows = oCursor.RangeAddress.EndRow
	oUsed = oSheet.getCellRangeByPosition(0, 0, nCols, nRows)
	aValue = oUsed.getDataArray()
	aFormula = oUsed.getFormulaArray()

	' Which rows are hidden, by a filter or by hand
	Dim aHidden(0 To nRows + 1) As Integer, oRange, bHidden As Boolean, nNext As Long
	For Each oRange In oSheet.getCellRangeByPosition(0, 0, 0, nRows).queryVisibleCells().getRangeAddresses()
		For r = nNext To oRange.StartRow - 1
			aHidden(r) = 1
			bHidden = True
		Next
		nNext = oRange.EndRow + 1
	Next
	For r = nNext To nRows
		aHidden(r) = 1
		bHidden = True
	Next

	' Which cells are added up somewhere: one mark for each cell that a sum in this sheet covers
	Dim aSummed(0 To nCols) As String, aSpan(), nSpan As Long
	ReDim aSpan(0 To 63)
	For r = 0 To nRows
		For c = 0 To nCols
			s = aFormula(r)(c)
			If InStr(s, "(") > 1 Then
				If IsFormula(s, aValue(r)(c)) And Adds(s) Then
					For Each aRef In AllRefs(s)
						If aRef(0) = "" Or aRef(0) = oSheet.Name Then
							If nSpan > UBound(aSpan) Then
								ReDim Preserve aSpan(0 To 2 * nSpan)
							End If
							aSpan(nSpan) = aRef
							nSpan = nSpan + 1
						End If
					Next
					OneSum(oSheet, nSheet, c, r, s, aValue, aFormula, aHidden, bHidden, nRows)
				End If
			End If
		Next
	Next
	Errors(oUsed, oSheet, nSheet)

	For c = 0 To nCols
		OneColumn(oSheet, nSheet, c, nRows, aValue, aFormula, aSpan, nSpan)
	Next
End Sub

' =SUM(B2:B9): does it reach all numbers, and does it add rows that you do not see?
Private Sub OneSum(oSheet, nSheet As Long, c As Long, r As Long, s As String, aValue, aFormula, aHidden, bHidden As Boolean, nRows As Long)
	Dim aRef, a, nLast As Long, i As Long, n As Long, sNew As String
	aRef = AllRefs(s)
	If UBound(aRef) <> 0 Then Exit Sub
	a = aRef(0)
	If a(0) <> "" And a(0) <> oSheet.Name Then Exit Sub
	If a(1) = c And a(3) = c And a(2) < a(4) And a(4) < r - 1 And Left(s, 5) = "=SUM(" And InStr(s, ")") = Len(s) Then
		nLast = a(4)
		Do While nLast + 1 < r
			If VarType(aValue(nLast + 1)(c)) <> 5 Then Exit Do
			If IsFormula(aFormula(nLast + 1)(c), aValue(nLast + 1)(c)) Then Exit Do
			nLast = nLast + 1
		Loop
		If nLast > a(4) Then
			If VarType(aValue(a(4))(c)) = 5 And Not IsFormula(aFormula(a(4))(c), aValue(a(4))(c)) Then
				sNew = Left(s, Len(s) - 1 - Len(CStr(a(4) + 1))) & (nLast + 1) & ")"
				Add("short", nSheet, c, r, c, r, "The sum stops too early", _
					"It adds the numbers down to row " & (a(4) + 1) & ", but there are more, down to row " & (nLast + 1) & ".", _
					"Makes it " & sNew, sNew)
			End If
		End If
	End If
	If bHidden And InStr(s, "SUBTOTAL(") = 0 And InStr(s, "SUMIF") = 0 And a(2) < a(4) Then
		For i = a(2) To IIf(a(4) < nRows, a(4), nRows)
			n = n + aHidden(i)
		Next
		If n > 0 Then
			Add("hidden", nSheet, c, r, c, r, "This also counts hidden rows", _
				"It includes " & IIf(n = 1, "one row that is", n & " rows that are") & " hidden or filtered out. For the visible rows only, use SUBTOTAL(109; ...) instead of SUM.", "", "")
		End If
	End If
End Sub

Private Sub OneColumn(oSheet, nSheet As Long, c As Long, nRows As Long, aValue, aFormula, aSpan, nSpan As Long)
	Dim r As Long, i As Long, k As Long, s As String, sF As String, d As Double, bIso As Boolean, bUse As Boolean
	Dim nHow As Integer, nOther As Integer, bOther As Boolean, nType As Integer, sTitle As String
	Dim aRel(0 To nRows + 4) As String, bFormulas As Boolean, nDirty As Long, sBefore As String, nMoves As Long

	r = 0
	Do While r <= nRows
		nType = VarType(aValue(r)(c))
		sF = aFormula(r)(c)
		If aRel(r + 1) = "" Then nMoves = 0
		If nType = 5 And Left(sF, 1) <> "=" And Left(sF, 1) <> "{" Then
			' A number that somebody typed
		ElseIf nType = 8 And IsPlainWord(sF) Then
			' A usual text
		ElseIf IsFormula(sF, aValue(r)(c)) Then
			If Left(sF, 1) = "=" Then
				' Moved by two, so that there is always something above and below
				' Mostly it is the formula above with the next row number, and that is quick to see
				aRel(r + 2) = ""
				If nMoves > 0 Then
					If Join(Split(sBefore, CStr(r)), CStr(r + 1)) = sF Then
						If UBound(Split(sBefore, CStr(r))) = nMoves Then aRel(r + 2) = aRel(r + 1)
					End If
				End If
				If aRel(r + 2) = "" Then
					aRel(r + 2) = Relative(sF, c + 1, r + 1)
					' How many cells of the formula are in this same row, if all others have a $
					nMoves = UBound(Split(aRel(r + 2), ",R0" & Chr(2)))
					If UBound(Split(aRel(r + 2), ",R")) <> nMoves Then nMoves = 0
				End If
				sBefore = sF
				bFormulas = True
			End If
		ElseIf nType = 8 Then
			s = aValue(r)(c)
			If Left(s, 1) = "=" And Len(s) > 2 Then
				If IsWord(Mid(s, 2, 1)) Or Mid(s, 2, 1) = "(" Then
					Add("shown", nSheet, c, r, c, r, "A formula that is only text", _
						"You see the formula and not its result. The cell had the format Text when it was typed in.", "Calculates it", "")
				End If
			ElseIf s <> "" Then
				nHow = ReadNumber(s, d)
				If nHow > 0 Then
					' All texts like this one below it
					i = r
					bOther = (nHow = 2)
					Do While i < nRows
						If VarType(aValue(i + 1)(c)) <> 8 Or IsFormula(aFormula(i + 1)(c), aValue(i + 1)(c)) Then Exit Do
						nOther = ReadNumber(aValue(i + 1)(c), d)
						If nOther = 0 Then Exit Do
						If nOther = 2 Then bOther = True
						i = i + 1
					Loop
					' Numbers can be text on purpose. It matters when somebody adds them, or when the others are numbers.
					bUse = NextToNumber(aValue, c, r, i, nRows)
					For k = 0 To nSpan - 1
						If bUse Then Exit For
						If aSpan(k)(1) <= c And aSpan(k)(3) >= c And aSpan(k)(2) <= i And aSpan(k)(4) >= r Then bUse = True
					Next
					If bUse Then
						sTitle = IIf(i = r, "A number that is only text", (i - r + 1) & " numbers that are only text")
						Add("text", nSheet, c, r, c, i, sTitle, "SUM and other functions skip " & IIf(i = r, "it", "them") & " without a word." & _
							IIf(bOther, " Point and comma are used as in another country.", ""), "Turns " & IIf(i = r, "it into a number", "them into numbers"), "")
					End If
					r = i
				ElseIf LooksLikeDate(s, bIso) Then
					If NextToNumber(aValue, c, r, r, nRows) Then
						Add("date", nSheet, c, r, c, r, "A date that is only text", _
							"The cells beside it are real dates or numbers. This one is sorted and calculated wrongly." & _
							IIf(bIso, "", " Type it again: only you know which part is the day."), IIf(bIso, "Turns it into a date", ""), "")
					End If
				ElseIf s <> Clean(s) And nDirty < 200 Then
					nDirty = nDirty + 1
					s = Clean(s)
					If s <> "" Then
						For i = 0 To nRows
							If VarType(aValue(i)(c)) = 8 Then
								If aValue(i)(c) = s Then
									Add("space", nSheet, c, r, c, r, "A space that you do not see", _
										"This is not the same as """ & Left(s, 40) & """ in " & ColumnName(c + 1) & (i + 1) & ", because of a space at its start or end. Lookups and filters treat them as two things.", _
										"Removes the space", "")
									Exit For
								End If
							End If
						Next
					End If
				End If
			End If
		End If
		r = r + 1
	Loop
	If Not bFormulas Then Exit Sub

	' The one that is not like its neighbours
	For r = 1 To nRows - 1
		i = r + 2
		If aRel(i - 1) <> "" And aRel(i - 1) = aRel(i + 1) And aRel(i) <> aRel(i - 1) Then
			If aRel(i - 2) = aRel(i - 1) Or aRel(i + 2) = aRel(i - 1) Then
				s = Absolute(aRel(i - 1), c + 1, r + 1)
				If aRel(i) <> "" Then
					Add("other", nSheet, c, r, c, r, "A formula unlike its neighbours", _
						"The cells above and below calculate in the same way, this one does not: " & Left(aFormula(r)(c), 80), "Makes it " & Left(s, 80), s)
				ElseIf VarType(aValue(r)(c)) = 5 Then
					Add("typed", nSheet, c, r, c, r, "A typed number between formulas", _
						"The cells above and below calculate. This one stays " & aFormula(r)(c) & ", whatever you change.", "Makes it " & Left(s, 80), s)
				End If
			End If
		End If
	Next
End Sub

' Begins and ends with a letter, so it is no number, date or formula and has no space around it
Private Function IsPlainWord(ByVal s As String) As Boolean
	Dim a As Long
	IsPlainWord = False
	If s = "" Then Exit Function
	a = Asc(UCase(Left(s, 1)))
	If a < 65 Or a > 90 Then Exit Function
	a = Asc(UCase(Right(s, 1)))
	IsPlainWord = (a >= 65 And a <= 90)
End Function

Private Function NextToNumber(aValue, c As Long, r1 As Long, r2 As Long, nRows As Long) As Boolean
	NextToNumber = False
	If r1 > 0 Then
		If VarType(aValue(r1 - 1)(c)) = 5 Then NextToNumber = True
	End If
	If r2 < nRows Then
		If VarType(aValue(r2 + 1)(c)) = 5 Then NextToNumber = True
	End If
End Function

' Only the first cell of a chain of errors is worth a look
Private Sub Errors(oUsed, oSheet, nSheet As Long)
	Dim oArea, oCell, r As Long, c As Long, aRef, oOther, bBehind As Boolean, n As Long, nCode As Long, aText
	For Each oArea In oUsed.queryFormulaCells(IN_ERROR).getRangeAddresses()
		For c = oArea.StartColumn To oArea.EndColumn
			For r = oArea.StartRow To oArea.EndRow
				n = n + 1
				If n > 5000 Then Exit Sub
				oCell = oSheet.getCellByPosition(c, r)
				nCode = oCell.getError()
				bBehind = False
				If nCode <> 522 And nCode <> 523 Then
					For Each aRef In AllRefs(oCell.Formula)
						oOther = oSheet
						If aRef(0) <> "" Then
							If oDocument.Sheets.hasByName(aRef(0)) Then oOther = oDocument.Sheets.getByName(aRef(0))
						End If
						If oOther.getCellRangeByPosition(aRef(1), aRef(2), aRef(3), aRef(4)).queryFormulaCells(IN_ERROR).Count > 0 Then
							bBehind = True
							Exit For
						End If
					Next
				End If
				If bBehind Then
					nErrorsBehind = nErrorsBehind + 1
				Else
					nErrorsFirst = nErrorsFirst + 1
					aText = InWords(nCode)
					Add("error", nSheet, c, r, c, r, aText(0), aText(1), "", "")
				End If
			Next
		Next
	Next
End Sub

Private Function InWords(nCode As Long) As Variant
	Select Case nCode
	Case 532
		InWords = Array("Divided by nothing", "It divides by a cell that is empty or 0.")
	Case 519
		InWords = Array("Calculates with a text", "One of its cells has a text where a number should be.")
	Case 524
		InWords = Array("Its cells are gone", "It used a cell, row or sheet that was deleted. Undo that, or write the formula again.")
	Case 525
		InWords = Array("Has a word that Calc does not know", "A function or name is misspelled, or a text has no quotation marks.")
	Case 32767
		InWords = Array("Found nothing", "What it looks up is not in the list. Look for spaces and for numbers that are text.")
	Case 522, 523
		InWords = Array("Goes round in a circle", "It uses its own result, directly or through other cells.")
	Case 502, 503
		InWords = Array("A number that does not work here", "A function got a number that it cannot use, such as the root of -1.")
	Case 508, 509, 510, 511
		InWords = Array("The formula is not complete", "A bracket, a sign or a value is missing.")
	Case Else
		InWords = Array("Shows an error", "Calc gives the error number " & nCode & ".")
	End Select
End Function

' Repairs one thing. The whole repair is one step for Undo.
Function Repair(oDoc, a) As Boolean
	Dim oSheet, oCell, r As Long, d As Double, nHow As Integer, oFormats, nFormat As Long, aPart, bIso As Boolean
	Dim oLocale
	Repair = False
	If a(4) = "" Then Exit Function
	If a(0) = "manual" Then
		oDoc.enableAutomaticCalculation(True)
		oDoc.calculateAll()
		Repair = True
		Exit Function
	End If
	oSheet = oDoc.Sheets.getByIndex(a(5))
	If oSheet.isProtected() Then Exit Function
	UseLocale(oDoc)
	oFormats = oDoc.getNumberFormats()
	oLocale = oDoc.StyleFamilies.getByName("CellStyles").getByName("Default").CharLocale
	oDoc.getUndoManager().enterUndoContext("Repair " & a(1))
	For r = a(7) To a(9)
		oCell = oSheet.getCellByPosition(a(6), r)
		nFormat = -1
		If (oFormats.getByKey(oCell.NumberFormat).Type And AS_TEXT) <> 0 Then nFormat = 0
		Select Case a(0)
		Case "text"
			nHow = ReadNumber(oCell.String, d)
			If nHow > 0 Then
				If nHow = 3 Then nFormat = oFormats.getStandardFormat(AS_PERCENT, oLocale)
				If nFormat >= 0 Then oCell.NumberFormat = nFormat
				oCell.Value = d
			End If
		Case "date"
			If LooksLikeDate(oCell.String, bIso) Then
				aPart = Split(Clean(oCell.String), "-")
				oCell.NumberFormat = oFormats.getStandardFormat(AS_DATE, oLocale)
				oCell.Formula = "=DATE(" & CInt(aPart(0)) & ";" & CInt(aPart(1)) & ";" & CInt(aPart(2)) & ")"
				oCell.Value = oCell.Value
			End If
		Case "space"
			oCell.String = Clean(oCell.String)
		Case "shown"
			If nFormat >= 0 Then oCell.NumberFormat = nFormat
			oCell.FormulaLocal = oCell.String
		Case Else
			oCell.Formula = a(10)
		End Select
	Next
	oDoc.getUndoManager().leaveUndoContext()
	Repair = True
End Function
