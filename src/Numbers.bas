' Is a text really a number, and which one?
Option Explicit

Private sDecimal As String
Private sGroup As String

' Which signs the document uses: 1.234,56 or 1,234.56
Sub UseLocale(oDoc)
	Dim oItem
	oItem = CreateUnoService("com.sun.star.i18n.LocaleData").getLocaleItem( _
		oDoc.StyleFamilies.getByName("CellStyles").getByName("Default").CharLocale)
	sDecimal = oItem.decimalSeparator
	sGroup = oItem.thousandSeparator
End Sub

' Without spaces around it, also not the invisible ones from web pages
Function Clean(ByVal s As String) As String
	If InStr(s, Chr(160)) > 0 Then s = Join(Split(s, Chr(160)), " ")
	Clean = Trim(s)
End Function

Private Function Plain(ByVal s As String, ByVal sDec As String, ByVal sGrp As String, d As Double) As Boolean
	Dim i As Integer, sFraction As String, aGroup, sAll As String
	Plain = False
	i = InStr(s, sDec)
	If i > 0 Then
		sFraction = Mid(s, i + 1)
		s = Left(s, i - 1)
		If Not OnlyDigits(sFraction) Then Exit Function
	End If
	If sGrp <> "" Then
		aGroup = Split(s, sGrp)
	Else
		aGroup = Array(s)
	End If
	For i = 0 To UBound(aGroup)
		If Not OnlyDigits(aGroup(i)) Then Exit Function
		If i > 0 And Len(aGroup(i)) <> 3 Then Exit Function
		sAll = sAll & aGroup(i)
	Next
	If UBound(aGroup) > 0 And Len(aGroup(0)) > 3 Then Exit Function
	' 007 is a code and not a number, and 16 digits do not fit
	If Len(sAll) > 1 And Left(sAll, 1) = "0" Then Exit Function
	If Len(sAll) > 15 Then Exit Function
	d = Val(sAll & "." & sFraction & "0")
	Plain = True
End Function

' 0: no number, 1: a number, 2: a number with the point and comma of another country, 3: percent
Function ReadNumber(ByVal s As String, d As Double) As Integer
	Dim bMinus As Boolean, bPercent As Boolean, sSigns As String, nHow As Integer
	ReadNumber = 0
	If Len(s) = 0 Or Len(s) > 40 Then Exit Function
	s = Clean(s)
	sSigns = "$" & Chr(163) & Chr(165) & Chr(8364) & Chr(8378)
	If Left(s, 1) = "-" Then
		bMinus = True
		s = Trim(Mid(s, 2))
	ElseIf Left(s, 1) = "+" Then
		s = Mid(s, 2)
	End If
	If s = "" Then Exit Function
	If InStr(sSigns, Left(s, 1)) > 0 Then s = Trim(Mid(s, 2))
	If s = "" Then Exit Function
	If InStr(sSigns, Right(s, 1)) > 0 Then s = Trim(Left(s, Len(s) - 1))
	If Right(s, 1) = "%" Then
		bPercent = True
		s = Trim(Left(s, Len(s) - 1))
	End If
	If s = "" Then Exit Function
	If Plain(s, sDecimal, sGroup, d) Then
		nHow = 1
	ElseIf Plain(s, IIf(sDecimal = ",", ".", ","), IIf(sDecimal = ",", ",", "."), d) Then
		nHow = 2
	Else
		Exit Function
	End If
	If bPercent Then
		d = d / 100
		nHow = 3
	End If
	If bMinus Then d = -d
	ReadNumber = nHow
End Function

' 2026-01-31, 31.1.2026 or 1/31/26. bIso: only the first, which means one day in all countries
Function LooksLikeDate(ByVal s As String, bIso As Boolean) As Boolean
	Dim aPart, sSign, i As Integer
	LooksLikeDate = False
	s = Clean(s)
	If Len(s) < 6 Or Len(s) > 10 Then Exit Function
	For Each sSign In Array("-", ".", "/")
		aPart = Split(s, sSign)
		If UBound(aPart) = 2 Then
			For i = 0 To 2
				If Not OnlyDigits(aPart(i)) Then Exit Function
			Next
			If Len(aPart(1)) > 2 Then Exit Function
			If Len(aPart(0)) = 4 Then
				If Len(aPart(2)) > 2 Then Exit Function
			ElseIf Len(aPart(0)) > 2 Or (Len(aPart(2)) <> 2 And Len(aPart(2)) <> 4) Then
				Exit Function
			End If
			bIso = (sSign = "-" And Len(s) = 10 And Len(aPart(0)) = 4)
			If bIso Then bIso = (CInt(aPart(1)) >= 1 And CInt(aPart(1)) <= 12 And CInt(aPart(2)) >= 1 And CInt(aPart(2)) <= 31)
			LooksLikeDate = True
			Exit Function
		End If
	Next
End Function
