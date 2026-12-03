Attribute VB_Name = "Mod_FFMConverter"
Option Explicit

' =====================================================================
'  FFM CONVERTER - NAKO
'  1. PreparerFeuilleFFM : cree la feuille "FFM Converter" avec la
'     zone de texte FFM et le bouton Convertir (a executer une fois).
'  2. ConvertirFFM       : collez le FFM dans la zone de texte puis
'     cliquez sur Convertir -> tableau ULD / MAWB / Origine /
'     Destination / Pieces / Poids / Code.
'  Le code fixe (colonne G) se modifie dans la cellule H14.
'  Formats reconnus : CIMP FFM/2 (lignes 1/, 10/, 12/, 4/) et
'  FFM/8 (1/ + ULD/ + AWB colles, ex. 065-12345678HKGLGG/S12K304...).
' =====================================================================

Public Sub PreparerFeuilleFFM()
    Dim ws As Worksheet, shp As Shape, btn As Button
    Dim titres As Variant, i As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("FFM Converter")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
        ws.Name = "FFM Converter"
    End If

    For Each shp In ws.Shapes
        If shp.Name = "txtFFM" Or shp.Name = "btnConvert" Then shp.Delete
    Next shp
    ws.Cells.Clear

    ws.Range("A1").Value = "NAKO - FFM Converter"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14

    Set shp = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, 10, 32, 520, 210)
    With shp
        .Name = "txtFFM"
        .Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Line.ForeColor.RGB = RGB(110, 110, 110)
    End With

    Set btn = ws.Buttons.Add(545, 32, 115, 42)
    With btn
        .Name = "btnConvert"
        .OnAction = "ConvertirFFM"
        .Caption = "Convertir"
        .Font.Bold = True
    End With

    With ws.Range("A14").Resize(1, 8)
        .Font.Bold = True
        .Font.Color = RGB(31, 56, 100)
    End With
    ws.Range("A14").Value = "Vol / Date :"
    ws.Range("D14").Value = "Route :"
    ws.Range("G14").Value = "Code fixe :"
    ws.Range("H14").Value = "CAINAO"

    titres = Array("ULD", "MAWB", "Origine", "Destination", "Pieces", "Poids", "Code")
    For i = 0 To UBound(titres)
        With ws.Cells(17, i + 1)
            .Value = titres(i)
            .Font.Bold = True
            .Interior.Color = RGB(31, 56, 100)
            .Font.Color = vbWhite
        End With
    Next i

    ws.Columns("A:G").ColumnWidth = 16
    ws.Range("A18").Select
    MsgBox "Feuille prete : collez le FFM dans la zone de texte puis cliquez sur Convertir.", vbInformation
End Sub

Public Sub ConvertirFFM()
    Dim ws As Worksheet, raw As String, lignes() As String
    Dim vol As String, dte As String, org As String, dst As String
    Dim curUld As String, curDst As String, fmtA As Boolean
    Dim i As Long, n As Long, r As Long, k As Long, kk As Long, p As Long
    Dim f() As String, toks() As String, ln As String, awb As String
    Dim aOrg As String, aDst As String, q As String, qty As String
    Dim pieces As String, poids As String, wcode As String
    Dim aps As String, nbAp As Long, codeFixe As String, totP As Double
    Dim res() As String

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("FFM Converter")
    On Error GoTo 0
    If ws Is Nothing Then MsgBox "Executez d'abord la macro PreparerFeuilleFFM.", vbExclamation: Exit Sub

    raw = GetTextBoxText(ws)
    If Len(Trim$(raw)) = 0 Then MsgBox "Collez le message FFM dans la zone de texte.", vbExclamation: Exit Sub

    codeFixe = Trim$(CStr(ws.Range("H14").Value))

    raw = Replace(raw, vbCr, vbLf)
    raw = Replace(raw, vbCrLf, vbLf)
    lignes = Split(raw, vbLf)

    ReDim res(1 To 5000, 1 To 7)

    vol = "": dte = "": org = "": dst = ""
    curUld = "LOOSE": curDst = "": totP = 0: n = 0

    fmtA = CommencePar(lignes, "10/") Or CommencePar(lignes, "12/")

    For i = LBound(lignes) To UBound(lignes)
        ln = Trim$(lignes(i))
        If Len(ln) > 0 Then
            f = Split(ln, "/")
            If Len(ln) = 3 And EstAeroport(ln) And Len(dst) = 0 And Len(vol) > 0 Then
                dst = ln
            ElseIf f(0) = "1" And UBound(f) >= 2 Then
                vol = f(1)
                If IsNumeric(f(2)) And UBound(f) >= 3 Then
                    dte = f(2) & f(3)
                    k = 4
                Else
                    dte = f(2)
                    k = 3
                End If
                If Len(dte) >= 9 And IsNumeric(Right$(dte, 4)) Then dte = Left$(dte, 5) & " " & Right$(dte, 4)
                aps = "": nbAp = 0
                For k = k To UBound(f)
                    If EstAeroport(f(k)) Then
                        aps = aps & f(k) & " "
                        nbAp = nbAp + 1
                    End If
                Next k
                If nbAp >= 2 Then
                    org = Trim$(Left$(aps, 3))
                    dst = Trim$(Mid$(aps, 5, 3))
                ElseIf nbAp = 1 Then
                    If fmtA Then dst = Trim$(aps) Else org = Trim$(aps)
                End If
            ElseIf f(0) = "FLT" And UBound(f) >= 5 Then
                vol = f(1) & " " & f(2)
                dte = f(3): org = f(4): dst = f(5)
            ElseIf fmtA Then
                Select Case f(0)
                    Case "10", "11"
                        If UBound(f) >= 1 Then
                            If EstULD(f(1)) Then
                                curUld = f(1)
                                curDst = ""
                                If UBound(f) >= 3 Then
                                    If EstAeroport(f(3)) Then curDst = f(3)
                                End If
                            End If
                        End If
                    Case "12"
                        If UBound(f) >= 2 Then
                            awb = ChercherAWB(f(2))
                            If Len(awb) > 0 Then
                                pieces = "": wcode = "": poids = ""
                                If UBound(f) >= 3 Then pieces = f(3)
                                If UBound(f) >= 4 Then wcode = f(4)
                                If UBound(f) >= 5 Then poids = f(5)
                                If EstAeroport(wcode) Then wcode = ""
                                If EstAeroport(poids) Then poids = ""
                                n = n + 1
                                res(n, 1) = f(1): res(n, 2) = awb
                                res(n, 3) = org
                                res(n, 4) = ChercherAeroport(f, 3, curDst, dst)
                                res(n, 5) = pieces: res(n, 6) = poids: res(n, 7) = codeFixe
                                totP = totP + Val(pieces)
                            End If
                        End If
                    Case "4"
                        awb = ChercherAWB(ln)
                        If Len(awb) > 0 Then
                            n = n + 1
                            res(n, 1) = "LOOSE": res(n, 2) = awb
                            res(n, 3) = org
                            res(n, 4) = ChercherAeroport(f, 2, "", dst)
                            If UBound(f) >= 2 Then res(n, 5) = f(2)
                            If UBound(f) >= 4 Then res(n, 6) = f(4)
                            res(n, 7) = codeFixe
                            totP = totP + Val(res(n, 5))
                        End If
                End Select
            Else
                If f(0) = "ULD" And UBound(f) >= 1 Then
                    If EstULD(f(1)) Then
                        curUld = f(1)
                        curDst = ""
                        If UBound(f) >= 4 Then
                            If EstAeroport(f(4)) Then curDst = f(4)
                        End If
                    ElseIf UBound(f) >= 2 Then
                        If EstULD(f(1) & f(2)) Then
                            curUld = f(1) & f(2)
                            curDst = ""
                            If UBound(f) >= 4 Then
                                If EstAeroport(f(4)) Then curDst = f(4)
                            End If
                        End If
                    End If
                ElseIf f(0) = "AWB" And UBound(f) >= 3 Then
                    awb = ChercherAWB(ln)
                    If Len(awb) > 0 Then
                        pieces = "": poids = ""
                        If UBound(f) >= 4 Then pieces = f(4)
                        If UBound(f) >= 3 Then poids = f(3)
                        n = n + 1
                        res(n, 1) = curUld: res(n, 2) = awb
                        res(n, 3) = org
                        res(n, 4) = IIf(Len(curDst) > 0, curDst, dst)
                        res(n, 5) = pieces: res(n, 6) = poids: res(n, 7) = codeFixe
                        totP = totP + Val(pieces)
                    End If
                ElseIf Mid$(ln, 1, 1) Like "#" Then
                    awb = ChercherAWB(ln)
                    If Len(awb) > 0 Then
                        p = InStr(ln, awb)
                        aOrg = "": aDst = ""
                        q = Mid$(ln, p + Len(awb))
                        If q Like "[A-Z][A-Z][A-Z][A-Z][A-Z][A-Z]*" Then
                            aOrg = Left$(q, 3)
                            aDst = Mid$(q, 4, 3)
                            q = Mid$(q, 7)
                        ElseIf q Like "[A-Z][A-Z][A-Z]*" Then
                            aDst = Left$(q, 3)
                            q = Mid$(q, 4)
                        End If
                        pieces = "": poids = ""
                        toks = Split(q, "/")
                        qty = ""
                        If UBound(toks) >= 1 Then qty = toks(1)
                        kk = InStr(qty, "K")
                        If kk >= 2 Then
                            k = kk + 1
                            Do While k <= Len(qty) And Mid$(qty, k, 1) Like "#"
                                poids = poids & Mid$(qty, k, 1)
                                k = k + 1
                            Loop
                            k = kk - 1
                            Do While k >= 1 And Mid$(qty, k, 1) Like "#"
                                k = k - 1
                            Loop
                            pieces = Mid$(qty, k + 1, kk - 1 - k)
                        End If
                        n = n + 1
                        res(n, 1) = curUld: res(n, 2) = awb
                        res(n, 3) = IIf(Len(aOrg) > 0, aOrg, org)
                        res(n, 4) = IIf(Len(aDst) > 0, aDst, IIf(Len(curDst) > 0, curDst, dst))
                        res(n, 5) = pieces: res(n, 6) = poids: res(n, 7) = codeFixe
                        totP = totP + Val(pieces)
                    End If
                End If
            End If
        End If
    Next i

    ws.Range("A18:G5000").ClearContents
    ws.Range("B14:E14").ClearContents
    ws.Range("B14").Value = vol & IIf(Len(dte) > 0, "  " & dte, "")
    ws.Range("E14").Value = IIf(Len(org) > 0, org & " > ", "") & dst

    If n = 0 Then
        MsgBox "Aucun AWB detecte dans le message. Verifiez le contenu du FFM.", vbExclamation
        Exit Sub
    End If

    For r = 1 To n
        For k = 1 To 7
            ws.Cells(17 + r, k).Value = res(r, k)
        Next k
    Next r

    ws.Range(ws.Cells(18, 1), ws.Cells(17 + n, 7)).Borders.LineStyle = xlContinuous
    MsgBox n & " ligne(s) extraite(s) - " & totP & " piece(s) au total.", vbInformation
End Sub

Private Function GetTextBoxText(ws As Worksheet) As String
    On Error Resume Next
    GetTextBoxText = ws.Shapes("txtFFM").TextFrame2.TextRange.Text
    If Len(GetTextBoxText) = 0 Then GetTextBoxText = ws.Shapes("txtFFM").DrawingObject.Text
End Function

Private Function CommencePar(lignes() As String, pref As String) As Boolean
    Dim i As Long
    For i = LBound(lignes) To UBound(lignes)
        If Left$(Trim$(lignes(i)), Len(pref)) = pref Then
            CommencePar = True
            Exit Function
        End If
    Next i
End Function

Private Function ChercherAWB(ByVal s As String) As String
    Dim j As Long, n As Long, w As String, apres As String
    n = Len(s)
    For j = 1 To n - 11
        If Mid$(s, j, 1) Like "#" Then
            If j = 1 Or Not Mid$(s, j - 1, 1) Like "#" Then
                w = Mid$(s, j, 12)
                If w Like "###-########" Then
                    apres = ""
                    If j + 12 <= n Then apres = Mid$(s, j + 12, 1)
                    If Not apres Like "#" Then
                        ChercherAWB = w
                        Exit Function
                    End If
                End If
            End If
        End If
    Next j
    For j = 1 To n - 10
        If Mid$(s, j, 1) Like "#" Then
            If j = 1 Or (Not Mid$(s, j - 1, 1) Like "#" And Mid$(s, j - 1, 1) <> "-") Then
                w = Mid$(s, j, 11)
                If w Like "###########" Then
                    apres = ""
                    If j + 11 <= n Then apres = Mid$(s, j + 11, 1)
                    If Not apres Like "#" Then
                        ChercherAWB = Left$(w, 3) & "-" & Mid$(w, 5, 8)
                        Exit Function
                    End If
                End If
            End If
        End If
    Next j
End Function

Private Function EstULD(ByVal s As String) As Boolean
    EstULD = (Len(s) = 9 And s Like "[A-Z][A-Z][A-Z]####[A-Z0-9][A-Z0-9]") _
          Or (Len(s) = 10 And s Like "[A-Z][A-Z][A-Z]#####[A-Z0-9][A-Z0-9]")
End Function

Private Function EstAeroport(ByVal s As String) As Boolean
    EstAeroport = (Len(s) = 3 And s Like "[A-Z][A-Z][A-Z]")
End Function

Private Function ChercherAeroport(f() As String, ByVal debut As Long, ByVal def1 As String, ByVal def2 As String) As String
    Dim k As Long
    ChercherAeroport = ""
    For k = debut To UBound(f)
        If EstAeroport(f(k)) Then
            ChercherAeroport = f(k)
            Exit Function
        End If
    Next k
    If Len(def1) > 0 Then
        ChercherAeroport = def1
    Else
        ChercherAeroport = def2
    End If
End Function
