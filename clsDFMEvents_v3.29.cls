VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsDFMEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ============================================================================
' DFM Excel v3.29 -
' : / 1&2 / &(/0)
' ============================================================================
Option Explicit

Public WithEvents App As Application

Private Sub App_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    Dim ws As Worksheet
    On Error Resume Next
    If Not gSpotlightEnabled Then Exit Sub
    If Not TypeOf Sh Is Worksheet Then Exit Sub
    Set ws = Sh
    Application.ScreenUpdating = False
    ws.Calculate
    Application.ScreenUpdating = True
End Sub

Private Sub App_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Dim ws As Worksheet
    Dim c As Long, maxCol As Long, r As Long
    Dim upFml As String, dnFml As String, useR1C1 As String
    Dim isUpSeq As Boolean, isDnSeq As Boolean
    Dim cell As Range
    Dim stVal As Variant, edVal As Variant, durVal As Variant
    Dim isWorkdayMode As Boolean, dNum As Long
    
    On Error GoTo ExitEvt
    If Not TypeOf Sh Is Worksheet Then Exit Sub
    Set ws = Sh
    
    ' 1. 1/2
    If Target.Columns.Count = ws.Columns.Count And Target.Row > 1 Then
        maxCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
        If maxCol > 200 Then maxCol = 200
        Application.EnableEvents = False
        For c = 1 To maxCol
            upFml = CStr(ws.Cells(Target.Row - 1, c).Formula)
            If Target.Row + Target.Rows.Count <= ws.Rows.Count Then dnFml = CStr(ws.Cells(Target.Row + Target.Rows.Count, c).Formula) Else dnFml = ""
            isUpSeq = IsDynamicSeqFormula(upFml)
            isDnSeq = IsDynamicSeqFormula(dnFml)
            
            If isUpSeq Or (upFml = "=1" And isDnSeq) Then
                If isUpSeq Then
                    useR1C1 = CStr(ws.Cells(Target.Row - 1, c).FormulaR1C1)
                Else
                    useR1C1 = CStr(ws.Cells(Target.Row + Target.Rows.Count, c).FormulaR1C1)
                End If
                For r = Target.Row To Target.Row + Target.Rows.Count - 1
                    If Trim(CStr(ws.Cells(r, c).Formula)) = "" Then
                        ws.Cells(r, c).FormulaR1C1 = useR1C1
                        ws.Cells(r, c).HorizontalAlignment = xlCenter
                        ws.Cells(r, c).VerticalAlignment = xlCenter
                    End If
                Next r
            End If
        Next c
        Application.EnableEvents = True
        Exit Sub
    End If
    
    ' 2. (E) / (F) / (G)/ + 0
    ' 1.5 ST(B2) / ET(B3) / RT(B4) 3-way automatic linkage on Master & Set Up schedules
    If CStr(ws.Range("A2").Value) = "ST" And CStr(ws.Range("A3").Value) = "ET" And CStr(ws.Range("A4").Value) = "RT" Then
        If Target.Cells.CountLarge = 1 And Target.Column = 2 And Target.Row >= 2 And Target.Row <= 4 Then
            Application.EnableEvents = False
            Application.ScreenUpdating = False
            Excel_SyncHeaderSTETRT ws, Target.Row
            ws.Calculate
            Application.ScreenUpdating = True
            Application.EnableEvents = True
            Exit Sub
        End If
    End If

    If CStr(ws.Range("E6").Value) = U("\u8BA1\u5212\u5F00\u59CB") And CStr(ws.Range("F6").Value) = U("\u8BA1\u5212\u7ED3\u675F") And (CStr(ws.Range("G6").Value) = U("\u8BA1\u5212\u5468\u671F") Or CStr(ws.Range("G6").Value) = U("\u5929\u6570")) Then

        isWorkdayMode = (Trim(CStr(ws.Range("L2").Value)) = U("\u5DE5\u4F5C\u65E5") Or Trim(CStr(ws.Range("M2").Value)) = U("\u5DE5\u4F5C\u65E5"))
        If Target.Cells.CountLarge <= 20 Then
            Application.EnableEvents = False
            For Each cell In Target.Cells
                If cell.Row >= 8 Then
                    If cell.Column = 7 Then
                        ' G() -> F() 0
                        stVal = ws.Cells(cell.Row, 5).Value
                        durVal = cell.Value
                        If IsDate(stVal) And IsNumeric(durVal) And Not IsEmpty(durVal) Then
                            dNum = CLng(Val(durVal))
                            If dNum >= 1 Then
                                If isWorkdayMode Then
                                    ws.Cells(cell.Row, 6).Value = AddCNWorkdays(ws.Parent, CDate(stVal), dNum)
                                Else
                                    ws.Cells(cell.Row, 6).Value = CDate(stVal) + dNum - 1
                                End If
                                ws.Cells(cell.Row, 6).NumberFormat = U("m\u6708d\u65E5")
                            ElseIf dNum <= 0 Then
                                ' 0
                                cell.Value = 0
                            End If
                        End If
                    ElseIf cell.Column = 6 Then
                        ' F() -> G()
                        stVal = ws.Cells(cell.Row, 5).Value
                        edVal = cell.Value
                        If IsDate(stVal) And IsDate(edVal) Then
                            If CDate(edVal) < CDate(stVal) Then
                                ws.Cells(cell.Row, 7).Value = 0
                            ElseIf isWorkdayMode Then
                                ws.Cells(cell.Row, 7).Value = CountCNWorkdays(ws.Parent, CDate(stVal), CDate(edVal))
                            Else
                                ws.Cells(cell.Row, 7).Value = CLng(CDate(edVal) - CDate(stVal)) + 1
                            End If
                        ElseIf IsEmpty(edVal) Then
                            ws.Cells(cell.Row, 7).Value = 0
                        End If
                    ElseIf cell.Column = 5 Then
                        ' E() ->
                        stVal = cell.Value
                        edVal = ws.Cells(cell.Row, 6).Value
                        durVal = ws.Cells(cell.Row, 7).Value
                        If IsDate(stVal) Then
                            If IsDate(edVal) And CDate(edVal) >= CDate(stVal) Then
                                If isWorkdayMode Then
                                    ws.Cells(cell.Row, 7).Value = CountCNWorkdays(ws.Parent, CDate(stVal), CDate(edVal))
                                Else
                                    ws.Cells(cell.Row, 7).Value = CLng(CDate(edVal) - CDate(stVal)) + 1
                                End If
                            ElseIf IsNumeric(durVal) And CLng(Val(durVal)) >= 1 Then
                                dNum = CLng(Val(durVal))
                                If isWorkdayMode Then
                                    ws.Cells(cell.Row, 6).Value = AddCNWorkdays(ws.Parent, CDate(stVal), dNum)
                                Else
                                    ws.Cells(cell.Row, 6).Value = CDate(stVal) + dNum - 1
                                End If
                                ws.Cells(cell.Row, 6).NumberFormat = U("m\u6708d\u65E5")
                            End If
                        End If
                    End If
                End If
            Next cell
            Application.EnableEvents = True
        End If
    End If
ExitEvt:
    Application.EnableEvents = True
End Sub

Private Function IsDynamicSeqFormula(ByVal fml As String) As Boolean
    If Left(fml, 1) <> "=" Then Exit Function
    If InStr(1, fml, "ROW()-", vbTextCompare) > 0 Then
        IsDynamicSeqFormula = True
    ElseIf InStr(1, fml, "COUNT($", vbTextCompare) > 0 And InStr(1, fml, ")+1", vbTextCompare) > 0 Then
        IsDynamicSeqFormula = True
    ElseIf InStr(1, fml, "MATCH(9E+307", vbTextCompare) > 0 Then
        IsDynamicSeqFormula = True
    End If
End Function

Private Function U(ByVal s As String) As String
    Dim i As Long, n As Long, res As String, ch As String
    n = Len(s)
    i = 1
    Do While i <= n
        ch = Mid$(s, i, 1)
        If ch = "\" And i + 5 <= n Then
            If Mid$(s, i + 1, 1) = "u" Then
                res = res & ChrW$(CLng("&H" & Mid$(s, i + 2, 4)))
                i = i + 6
            Else
                res = res & ch
                i = i + 1
            End If
        Else
            res = res & ch
            i = i + 1
        End If
    Loop
    U = res
End Function

