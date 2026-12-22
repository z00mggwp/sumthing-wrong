' The window with the list
Option Explicit

Private oWindow
Private oTheDoc
Private aList

Sub Main
	Dim oDoc
	oDoc = ThisComponent
	If IsNull(oDoc) Then Exit Sub
	If Not HasUnoInterfaces(oDoc, "com.sun.star.lang.XServiceInfo") Then Exit Sub
	If Not oDoc.supportsService("com.sun.star.sheet.SpreadsheetDocument") Then Exit Sub
	oTheDoc = oDoc
	BasicLibraries.loadLibrary("SumThing")
	DialogLibraries.loadLibrary("SumThing")
	oWindow = CreateUnoDialog(DialogLibraries.SumThing.Window1)
	Refresh(0)
	oWindow.execute()
	oWindow.dispose()
	oWindow = Nothing
End Sub

Sub CheckAgain
	Refresh(0)
End Sub

Private Sub Refresh(ByVal nPick As Long)
	Dim i As Long, n As Long, aLine(), a
	aList = Find(oTheDoc)
	n = UBound(aList) + 1
	With oWindow.getControl("List").Model
		.StringItemList = Array()
		If n > 0 Then
			ReDim aLine(0 To n - 1)
			For i = 0 To n - 1
				a = aList(i)
				If a(0) = "manual" Then
					aLine(i) = a(2)
				ElseIf oTheDoc.Sheets.Count > 1 Then
					aLine(i) = oTheDoc.Sheets.getByIndex(a(5)).Name & "." & a(1) & "    " & a(2)
				Else
					aLine(i) = a(1) & "    " & a(2)
				End If
			Next
			.StringItemList = aLine
		End If
	End With
	If n = 0 Then
		oWindow.getControl("Head").Text = "Nothing wrong found"
		oWindow.getControl("Why").Text = "No numbers that are text, no broken or odd formulas, no sums that stop too early. Whether the formulas calculate what you want, only you can tell."
		oWindow.getControl("Fix").Model.Enabled = False
		oWindow.getControl("FixAll").Model.Enabled = False
		oWindow.getControl("FixAll").Model.Label = "Repair ~all like this"
		Exit Sub
	End If
	oWindow.getControl("Head").Text = IIf(n = 1, "1 thing to look at", n & " things to look at")
	If nPick > n - 1 Then nPick = n - 1
	oWindow.getControl("List").selectItemPos(nPick, True)
	Picked
End Sub

' Goes to the cell and explains it
Sub Picked
	Dim n As Long, a, i As Long, nSame As Long, oSheet
	n = oWindow.getControl("List").getSelectedItemPos()
	If n < 0 Or n > UBound(aList) Then Exit Sub
	a = aList(n)
	oWindow.getControl("Why").Text = a(3) & IIf(a(4) = "", "", Chr(10) & Chr(10) & "Repair: " & a(4) & ".")
	For i = 0 To UBound(aList)
		If aList(i)(0) = a(0) And aList(i)(4) <> "" Then nSame = nSame + 1
	Next
	oWindow.getControl("Fix").Model.Enabled = (a(4) <> "")
	oWindow.getControl("FixAll").Model.Enabled = (nSame > 1)
	oWindow.getControl("FixAll").Model.Label = IIf(nSame > 1, "Repair ~all " & nSame & " like this", "Repair ~all like this")
	If a(0) = "manual" Then Exit Sub
	oSheet = oTheDoc.Sheets.getByIndex(a(5))
	If oSheet.IsVisible Then
		oTheDoc.CurrentController.select(oSheet.getCellRangeByPosition(a(6), a(7), a(8), a(9)))
	End If
End Sub

Sub FixOne
	Dim n As Long
	n = oWindow.getControl("List").getSelectedItemPos()
	If n < 0 Then Exit Sub
	If Not Repair(oTheDoc, aList(n)) Then MsgBox("This sheet is protected. Take the protection off under Tools > Protect Sheet, then try again.", 48, "Sum Thing Wrong")
	Refresh(n)
End Sub

Sub FixSame
	Dim n As Long, i As Long, sKind As String, bAll As Boolean
	n = oWindow.getControl("List").getSelectedItemPos()
	If n < 0 Then Exit Sub
	sKind = aList(n)(0)
	bAll = True
	oTheDoc.getUndoManager().enterUndoContext("Repair all like this")
	For i = 0 To UBound(aList)
		If aList(i)(0) = sKind And aList(i)(4) <> "" Then
			If Not Repair(oTheDoc, aList(i)) Then bAll = False
		End If
	Next
	oTheDoc.getUndoManager().leaveUndoContext()
	If Not bAll Then MsgBox("Some sheets are protected and stayed as they were.", 48, "Sum Thing Wrong")
	Refresh(0)
End Sub
