Attribute VB_Name = "AOI_DFM_Excel_Toolbox"
' ============================================================================
' FPD/AOI DFM - Excel Universal Edition (v3.29 Apple UI & Genuine Ribbon Sync)
' v3.29 (2026-12-18): Harden Excel_BatchImportPicGrid (frame shadow off, huge-selection guard, full-width separators) + Sync genuine v3.27 customUI14.xml (+btnExBatchPicGrid large icon, all 8 groups 3-row flush)
' v3.28 (2026-12-18): Sync PPT Batch Import Pic Grid (Excel_BatchImportPicGrid) - multi-select images, RxC equal W/H layout, optional last-row center (A/B), no border/shadow, clickable transparent backing group
' : Microsoft Excel 2010 / 2013 / 2016 / 2019 / 2021 / 365 & WPS
' : GBK ( Windows )
' : (.bas)(clsDFMEvents.cls)
' ============================================================================
Option Explicit

Public gSpotlightEnabled As Boolean
Private gEventHandler As clsDFMEvents

' --- ---
Private Const C_NAVY As Long = 2039069          ' RGB(15, 41, 66) -
Private Const C_TECH_BLUE As Long = 14905600    ' RGB(29, 111, 232) - /
Private Const C_SPOTLIGHT As Long = 15661285    ' RGB(209, 242, 225)
                                                ' (=13498367 RGB(255,247,205) / =16577258)
Private Const C_SLATE_BG As Long = 16250357     ' RGB(245, 245, 247) -
Private Const C_BORDER_MD As Long = 14078417    ' RGB(238, 244, 251) -
Private Const C_BORDER_LT As Long = 15395557    ' RGB(229, 229, 234) - Apple Hairline
Private Const C_DIFF_BG As Long = 15593215      ' RGB(255, 238, 237) -
Private Const C_DIFF_TXT As Long = 3161087      ' RGB(215, 0, 21) -
Private Const C_WARN_BG As Long = 15267583      ' RGB(254, 243, 195) -
Private Const C_WARN_TXT As Long = 38399       ' RGB(217, 119, 6) -
' [Tunable] FONT_MAIN function
Private Const PIC_MARGIN As Double = 0#         ' 0=100%
Private Const PIC_FILL_CELL As Boolean = True   ' True= / False=
Private Const ID_DEFAULT_TOL As Long = 32       ' (15~60)
Private Const ID_FEATHER_RANGE As Long = 26     ' ()
Private Const ID_MAX_DIM As Long = 1400         ' ()
Private Const C_GANTT_PLAN As Long = 14905600   ' 1- RGB(59, 130, 246)
Private Const C_GANTT_DONE As Long = 5883700    ' 2- RGB(34, 197, 94)
Private Const C_GANTT_PROG As Long = 38399    ' 2- RGB(250, 204, 21)
Private Const C_GANTT_PEND As Long = 3161087    ' 2- RGB(239, 68, 68)
Private Const C_WEEKEND_BG As Long = 15132410   ' (/) RGB(250, 230, 230)
Private Const UNDO_SNAP_NAME As String = "__DFM_UNDO_SNAP__"
Private Const UNDO_MAX_CELLS As Long = 300000   ' Excel(Ctrl+Z)
' [Tunable] DELAY_RESP_CATEGORIES function
Private Const AUTO_FIT_AFTER_ACTION As Boolean = False   ' ()
Private Const AUTO_FIT_MAX_COL_W As Double = 55#        ' ()
Private Const AUTO_FIT_ROW_PAD As Double = 4#           ' ()
Private Const MILESTONE_STEP_PT As Double = 82#        ' ()
Private gUndoWbName As String
Private gUndoSheetName As String
Private gUndoActionLabel As String
Private gUndoReady As Boolean
Private gInUndoSuppress As Boolean

' --- Windows GDI+ API ( 64/32 Office & WPS) ---
#If VBA7 Then
    Private Type GdiplusStartupInput
        GdiplusVersion As Long
        DebugEventCallback As LongPtr
        SuppressBackgroundThread As Long
        SuppressExternalCodecs As Long
    End Type
    Private Type GdipBitmapData
        Width As Long
        Height As Long
        Stride As Long
        PixelFormat As Long
        Scan0 As LongPtr
        Reserved As LongPtr
    End Type
    Private Type GdipRectL
        Left As Long
        Top As Long
        Width As Long
        Height As Long
    End Type
    Private Type GdipGUID
        Data1 As Long
        Data2 As Integer
        Data3 As Integer
        Data4(0 To 7) As Byte
    End Type

    Private Declare PtrSafe Function GdiplusStartup Lib "gdiplus" ( _
        ByRef token As LongPtr, ByRef inputbuf As GdiplusStartupInput, Optional ByVal outputbuf As LongPtr = 0) As Long
    Private Declare PtrSafe Sub GdiplusShutdown Lib "gdiplus" (ByVal token As LongPtr)
    Private Declare PtrSafe Function GdipCreateBitmapFromFile Lib "gdiplus" ( _
        ByVal filename As LongPtr, ByRef bitmap As LongPtr) As Long
    Private Declare PtrSafe Function GdipCreateBitmapFromScan0 Lib "gdiplus" ( _
        ByVal Width As Long, ByVal Height As Long, ByVal Stride As Long, _
        ByVal format As Long, ByVal Scan0 As LongPtr, ByRef bitmap As LongPtr) As Long
    Private Declare PtrSafe Function GdipGetImageGraphicsContext Lib "gdiplus" ( _
        ByVal image As LongPtr, ByRef graphics As LongPtr) As Long
    Private Declare PtrSafe Function GdipSetInterpolationMode Lib "gdiplus" ( _
        ByVal graphics As LongPtr, ByVal interpolationMode As Long) As Long
    Private Declare PtrSafe Function GdipDrawImageRectRectI Lib "gdiplus" ( _
        ByVal graphics As LongPtr, ByVal image As LongPtr, _
        ByVal dstx As Long, ByVal dsty As Long, ByVal dstwidth As Long, ByVal dstheight As Long, _
        ByVal srcx As Long, ByVal srcy As Long, ByVal srcwidth As Long, ByVal srcheight As Long, _
        ByVal srcUnit As Long, Optional ByVal imageAttributes As LongPtr = 0, _
        Optional ByVal callback As LongPtr = 0, Optional ByVal callbackData As LongPtr = 0) As Long
    Private Declare PtrSafe Function GdipDeleteGraphics Lib "gdiplus" (ByVal graphics As LongPtr) As Long
    Private Declare PtrSafe Function GdipDisposeImage Lib "gdiplus" (ByVal image As LongPtr) As Long
    Private Declare PtrSafe Function GdipGetImageWidth Lib "gdiplus" (ByVal image As LongPtr, ByRef Width As Long) As Long
    Private Declare PtrSafe Function GdipGetImageHeight Lib "gdiplus" (ByVal image As LongPtr, ByRef Height As Long) As Long
    Private Declare PtrSafe Function GdipBitmapLockBits Lib "gdiplus" ( _
        ByVal bitmap As LongPtr, ByRef rect As GdipRectL, ByVal flags As Long, _
        ByVal format As Long, ByRef lockedBitmapData As GdipBitmapData) As Long
    Private Declare PtrSafe Function GdipBitmapUnlockBits Lib "gdiplus" ( _
        ByVal bitmap As LongPtr, ByRef lockedBitmapData As GdipBitmapData) As Long
    Private Declare PtrSafe Function GdipSaveImageToFile Lib "gdiplus" ( _
        ByVal image As LongPtr, ByVal filename As LongPtr, _
        ByRef clsidEncoder As GdipGUID, ByVal encoderParams As LongPtr) As Long
    Private Declare PtrSafe Sub CopyMemFromPtr Lib "kernel32" Alias "RtlMoveMemory" ( _
        ByRef Destination As Any, ByVal Source As LongPtr, ByVal Length As LongPtr)
    Private Declare PtrSafe Sub CopyMemToPtr Lib "kernel32" Alias "RtlMoveMemory" ( _
        ByVal Destination As LongPtr, ByRef Source As Any, ByVal Length As LongPtr)
#Else
    Private Type GdiplusStartupInput
        GdiplusVersion As Long
        DebugEventCallback As Long
        SuppressBackgroundThread As Long
        SuppressExternalCodecs As Long
    End Type
    Private Type GdipBitmapData
        Width As Long
        Height As Long
        Stride As Long
        PixelFormat As Long
        Scan0 As Long
        Reserved As Long
    End Type
    Private Type GdipRectL
        Left As Long
        Top As Long
        Width As Long
        Height As Long
    End Type
    Private Type GdipGUID
        Data1 As Long
        Data2 As Integer
        Data3 As Integer
        Data4(0 To 7) As Byte
    End Type

    Private Declare Function GdiplusStartup Lib "gdiplus" ( _
        ByRef token As Long, ByRef inputbuf As GdiplusStartupInput, Optional ByVal outputbuf As Long = 0) As Long
    Private Declare Sub GdiplusShutdown Lib "gdiplus" (ByVal token As Long)
    Private Declare Function GdipCreateBitmapFromFile Lib "gdiplus" ( _
        ByVal filename As Long, ByRef bitmap As Long) As Long
    Private Declare Function GdipCreateBitmapFromScan0 Lib "gdiplus" ( _
        ByVal Width As Long, ByVal Height As Long, ByVal Stride As Long, _
        ByVal format As Long, ByVal Scan0 As Long, ByRef bitmap As Long) As Long
    Private Declare Function GdipGetImageGraphicsContext Lib "gdiplus" ( _
        ByVal image As Long, ByRef graphics As Long) As Long
    Private Declare Function GdipSetInterpolationMode Lib "gdiplus" ( _
        ByVal graphics As Long, ByVal interpolationMode As Long) As Long
    Private Declare Function GdipDrawImageRectRectI Lib "gdiplus" ( _
        ByVal graphics As Long, ByVal image As Long, _
        ByVal dstx As Long, ByVal dsty As Long, ByVal dstwidth As Long, ByVal dstheight As Long, _
        ByVal srcx As Long, ByVal srcy As Long, ByVal srcwidth As Long, ByVal srcheight As Long, _
        ByVal srcUnit As Long, Optional ByVal imageAttributes As Long = 0, _
        Optional ByVal callback As Long = 0, Optional ByVal callbackData As Long = 0) As Long
    Private Declare Function GdipDeleteGraphics Lib "gdiplus" (ByVal graphics As Long) As Long
    Private Declare Function GdipDisposeImage Lib "gdiplus" (ByVal image As Long) As Long
    Private Declare Function GdipGetImageWidth Lib "gdiplus" (ByVal image As Long, ByRef Width As Long) As Long
    Private Declare Function GdipGetImageHeight Lib "gdiplus" (ByVal image As Long, ByRef Height As Long) As Long
    Private Declare Function GdipBitmapLockBits Lib "gdiplus" ( _
        ByVal bitmap As Long, ByRef rect As GdipRectL, ByVal flags As Long, _
        ByVal format As Long, ByRef lockedBitmapData As GdipBitmapData) As Long
    Private Declare Function GdipBitmapUnlockBits Lib "gdiplus" ( _
        ByVal bitmap As Long, ByRef lockedBitmapData As GdipBitmapData) As Long
    Private Declare Function GdipSaveImageToFile Lib "gdiplus" ( _
        ByVal image As Long, ByVal filename As Long, _
        ByRef clsidEncoder As GdipGUID, ByVal encoderParams As Long) As Long
    Private Declare Sub CopyMemFromPtr Lib "kernel32" Alias "RtlMoveMemory" ( _
        ByRef Destination As Any, ByVal Source As Long, ByVal Length As Long)
    Private Declare Sub CopyMemToPtr Lib "kernel32" Alias "RtlMoveMemory" ( _
        ByVal Destination As Long, ByRef Source As Any, ByVal Length As Long)
#End If


' ============================================================================
' Universal Unicode Decoder (100% Pure 7-bit ASCII Source)
' Compatible with Simplified Chinese (GBK), Traditional Chinese Taiwan (Big5),
' Windows UTF-8 Beta, English, and macOS/WPS with ZERO mojibake!
' ============================================================================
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

Private Function FONT_MAIN() As String
    FONT_MAIN = U("\u5FAE\u8F6F\u96C5\u9ED1")
End Function

Private Function DELAY_RESP_CATEGORIES() As String
    DELAY_RESP_CATEGORIES = U("\u5BA2\u6237\u9700\u6C42\u53D8\u66F4,\u8BBE\u8BA1\u53D8\u66F4/\u6F0F\u9879,\u4F9B\u5E94\u94FE/\u91C7\u8D2D\u5EF6\u671F,\u88C5\u914D/\u8C03\u8BD5\u5F02\u5E38,\u8F6F\u4EF6/\u7B97\u6CD5\u8054\u8C03,\u54C1\u8D28/\u6765\u6599\u4E0D\u826F,\u5185\u90E8\u8D44\u6E90/\u6392\u671F,\u5916\u90E8\u73AF\u5883/\u7269\u6D41")
End Function

Public Sub Auto_Open()
    InitDFMEventListener
End Sub

Private Sub InitDFMEventListener()
    On Error Resume Next
    If gEventHandler Is Nothing Then
        Set gEventHandler = New clsDFMEvents
        Set gEventHandler.App = Application
    End If
End Sub

' ============================================================================
' 0. Excel Ctrl+Z /
' ============================================================================
Private Sub SaveUndoSnapshot(ByVal ws As Worksheet, ByVal actionLabel As String)
    Dim wb As Workbook, snap As Worksheet, oldSnap As Worksheet
    Dim prevSelAddr As String, prevActiveAddr As String
    Dim hasRngSel As Boolean
    Dim prevScreen As Boolean
    
    On Error GoTo ErrSnap
    If gInUndoSuppress Then Exit Sub
    If ws Is Nothing Then Exit Sub
    If ws.UsedRange.Cells.CountLarge > UNDO_MAX_CELLS Then
        gUndoReady = False
        Exit Sub
    End If
    
    Set wb = ws.Parent
    prevScreen = Application.ScreenUpdating
    hasRngSel = False
    On Error Resume Next
    If TypeOf Selection Is Range Then
        If Selection.Parent.Name = ws.Name Then
            prevSelAddr = Selection.Address
            prevActiveAddr = ActiveCell.Address
            hasRngSel = True
        End If
    End If
    On Error GoTo ErrSnap
    
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    
    ' Excel xlSheetVeryHidden Visible (2)/(3)/(4)
    On Error Resume Next
    Set oldSnap = wb.Worksheets(UNDO_SNAP_NAME)
    If Not oldSnap Is Nothing Then
        oldSnap.Visible = xlSheetVisible
        oldSnap.Delete
        Set oldSnap = Nothing
    End If
    On Error GoTo ErrSnap
    
    ws.Copy After:=wb.Sheets(wb.Sheets.Count)
    Set snap = wb.Sheets(wb.Sheets.Count)
    snap.Name = UNDO_SNAP_NAME
    snap.Visible = xlSheetVeryHidden
    
    ws.Activate
    If hasRngSel And Len(prevSelAddr) > 0 Then
        On Error Resume Next
        ws.Range(prevSelAddr).Select
        If Len(prevActiveAddr) > 0 Then ws.Range(prevActiveAddr).Activate
        On Error GoTo ErrSnap
    End If
    
    gUndoWbName = wb.Name
    gUndoSheetName = ws.Name
    gUndoActionLabel = actionLabel
    gUndoReady = True
    
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = prevScreen
    Exit Sub
ErrSnap:
    ' Sheet
    On Error Resume Next
    If Not snap Is Nothing Then
        If snap.Name <> ws.Name Then
            snap.Visible = xlSheetVisible
            snap.Delete
        End If
    End If
    On Error GoTo 0
    gUndoReady = False
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = prevScreen
End Sub

Public Sub Excel_ManualAutoFitSheet()
    Dim ws As Worksheet
    Dim modeStr As String, modeVal As Long
    Dim isSchedule As Boolean
    Dim firstCol As Long, lastCol As Long, colIdx As Long
    Dim firstRow As Long, lastRow As Long, rowIdx As Long
    Dim vW As Variant, vH As Variant
    Dim newW As Double, newH As Double
    
    On Error GoTo ErrHandler
    If ActiveSheet Is Nothing Or TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set ws = ActiveSheet
    If ws.ProtectContents Then
        MsgBox U("\u5F53\u524D\u5DE5\u4F5C\u8868\u5DF2\u53D7\u4FDD\u62A4\uFF0C\u65E0\u6CD5\u8C03\u6574\u884C\u9AD8\u5217\u5BBD\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    modeStr = InputBox(U("\u8BF7\u9009\u62E9\u8868\u683C\u81EA\u9002\u5E94\u7F29\u653E\u6A21\u5F0F\uFF08\u76F4\u63A5\u56DE\u8F66=\u9ED8\u8BA4\u7D27\u51D1\uFF09\uFF1A") & vbCrLf & _
                       U("  1 = \u7D27\u51D1\u81EA\u9002\u5E94\uFF08\u9ED8\u8BA4\uFF0C\u7B49\u540C\u5168\u9009\u53CC\u51FB\uFF09") & vbCrLf & _
                       U("  2 = \u9002\u5EA6\u653E\u5927\uFF08\u5217\u5BBD +2.5\u3001\u884C\u9AD8 +6\u78C5\uFF0C\u9605\u8BFB\u66F4\u8212\u5C55\uFF09") & vbCrLf & _
                       U("  3 = \u9002\u5EA6\u7F29\u5C0F\uFF08\u5217\u5BBD \u00D70.88\u3001\u884C\u9AD8 \u00D70.88\uFF0C\u4E00\u5C4F\u770B\u66F4\u591A\uFF09"), _
                       U("DFM \u5DE5\u5177\u7BB1 - \u81EA\u9002\u5E94\u884C\u9AD8\u5217\u5BBD / \u7F29\u653E"), "1")
    If StrPtr(modeStr) = 0 Then Exit Sub
    modeVal = Val(Trim(modeStr))
    If modeVal < 1 Or modeVal > 3 Then modeVal = 1
    
    SaveUndoSnapshot ws, U("\u81EA\u9002\u5E94\u7F29\u653E")
    Application.ScreenUpdating = False
    
    ' ---
    DFM_AutoFitSheet ws
    
    ' 2() 3() 42
    If modeVal = 2 Or modeVal = 3 Then
        isSchedule = (CStr(ws.Range("E6").Value) = U("\u8BA1\u5212\u5F00\u59CB") And CStr(ws.Range("I6").Value) = U("\u8BA1\u5212"))
        If isSchedule Then
            firstCol = 1: lastCol = 9
            firstRow = 8: lastRow = ws.Cells(ws.Rows.Count, 9).End(xlUp).Row
        Else
            firstCol = ws.UsedRange.Column
            lastCol = firstCol + ws.UsedRange.Columns.Count - 1
            firstRow = ws.UsedRange.Row
            lastRow = firstRow + ws.UsedRange.Rows.Count - 1
        End If
        
        For colIdx = firstCol To lastCol
            vW = ws.Columns(colIdx).ColumnWidth
            If IsNumeric(vW) Then
                If modeVal = 2 Then
                    newW = CDbl(vW) + 2.5
                Else
                    newW = CDbl(vW) * 0.88
                End If
                If newW < 4# Then newW = 4#
                If newW > 80# Then newW = 80#
                ws.Columns(colIdx).ColumnWidth = newW
            End If
        Next colIdx
        
        If (lastRow - firstRow + 1) <= 600 And lastRow >= firstRow Then
            For rowIdx = firstRow To lastRow
                vH = ws.Rows(rowIdx).RowHeight
                If IsNumeric(vH) Then
                    If modeVal = 2 Then
                        newH = CDbl(vH) + 6#
                    Else
                        newH = CDbl(vH) * 0.88
                    End If
                    If newH < 13# Then newH = 13#
                    If newH > 409# Then newH = 409#
                    ws.Rows(rowIdx).RowHeight = newH
                End If
            Next rowIdx
        End If
        RegisterUndoAction
    End If
    
    Application.ScreenUpdating = True
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u81EA\u9002\u5E94\u7F29\u653E\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub DFM_AutoFitSheet(Optional ByVal targetWs As Worksheet = Nothing, Optional ByVal forceRun As Boolean = True)
    Dim ws As Worksheet
    Dim prevScreen As Boolean
    Dim isSchedule As Boolean
    Dim firstCol As Long, lastCol As Long, firstRow As Long, lastRow As Long
    Dim c As Long, r As Long, mCol As Range, fCell As Range
    Dim cellTxt As String, estCharsPerLine As Double, needLines As Long, curH As Double, targetH As Double
    Dim totW As Double, fSize As Double, wLen As Double, ci As Long, chCode As Long

    On Error GoTo ExitFit
    If Not forceRun And Not AUTO_FIT_AFTER_ACTION Then Exit Sub

    If targetWs Is Nothing Then
        If ActiveSheet Is Nothing Then Exit Sub
        If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
        Set ws = ActiveSheet
    Else
        Set ws = targetWs
    End If

    If ws.ProtectContents Then Exit Sub
    If ws.UsedRange.Cells.CountLarge = 1 And IsEmpty(ws.UsedRange.Cells(1, 1).Value) Then Exit Sub

    prevScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False

    isSchedule = (CStr(ws.Range("E6").Value) = U("\u8BA1\u5212\u5F00\u59CB") And CStr(ws.Range("I6").Value) = U("\u8BA1\u5212"))
    If isSchedule Then
        ws.Range("A:I").EntireColumn.AutoFit
        For c = 1 To 9
            If ws.Columns(c).ColumnWidth > 52 Then ws.Columns(c).ColumnWidth = 52
        Next c
        lastRow = ws.Cells(ws.Rows.Count, 9).End(xlUp).Row
        If lastRow >= 8 Then
            ws.Rows("8:" & lastRow).WrapText = True
            ws.Rows("8:" & lastRow).EntireRow.AutoFit
            For r = 8 To lastRow
                targetH = ws.Rows(r).RowHeight + 6#
                If targetH > 409# Then targetH = 409#
                ws.Rows(r).RowHeight = targetH
            Next r
        End If
    Else
        firstCol = ws.UsedRange.Column
        lastCol = firstCol + ws.UsedRange.Columns.Count - 1
        firstRow = ws.UsedRange.Row
        lastRow = firstRow + ws.UsedRange.Rows.Count - 1
        ' Clamp dirty UsedRange to actual populated cells to prevent 1M-row hang
        On Error Resume Next
        Set fCell = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
        If Not fCell Is Nothing Then
            If fCell.Row < lastRow Then lastRow = fCell.Row
        End If
        Set fCell = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
        If Not fCell Is Nothing Then
            If fCell.Column < lastCol Then lastCol = fCell.Column
        End If
        On Error GoTo ExitFit
        If lastRow < firstRow Then lastRow = firstRow
        If lastCol < firstCol Then lastCol = firstCol

        ws.Range(ws.Columns(firstCol), ws.Columns(lastCol)).EntireColumn.AutoFit
        For c = firstCol To lastCol
            If ws.Columns(c).ColumnWidth > 52 Then ws.Columns(c).ColumnWidth = 52
            If ws.Columns(c).ColumnWidth < 6 Then ws.Columns(c).ColumnWidth = 6
        Next c

        ws.Range(ws.Rows(firstRow), ws.Rows(lastRow)).WrapText = True
        ws.Range(ws.Rows(firstRow), ws.Rows(lastRow)).EntireRow.AutoFit

        ' Anti-clipping compensation for wrapped & merged cells (+6pt padding, CJK-aware)
        For r = firstRow To lastRow
            targetH = ws.Rows(r).RowHeight + 6#
            For c = firstCol To lastCol
                If ws.Cells(r, c).MergeCells Then
                    If ws.Cells(r, c).MergeArea.Row = r And ws.Cells(r, c).MergeArea.Column = c Then
                        If Not IsError(ws.Cells(r, c).MergeArea.Cells(1, 1).Value) Then
                            cellTxt = Trim(CStr(ws.Cells(r, c).MergeArea.Cells(1, 1).Value))
                            If Len(cellTxt) > 0 Then
                                totW = 0
                                For Each mCol In ws.Cells(r, c).MergeArea.Columns
                                    totW = totW + ws.Columns(mCol.Column).ColumnWidth
                                Next mCol
                                fSize = 10#
                                On Error Resume Next
                                If IsNumeric(ws.Cells(r, c).Font.Size) Then fSize = CDbl(ws.Cells(r, c).Font.Size)
                                On Error GoTo ExitFit
                                wLen = 0#
                                For ci = 1 To Len(cellTxt)
                                    chCode = AscW(Mid$(cellTxt, ci, 1))
                                    If chCode < 0 Or chCode > 255 Then wLen = wLen + 1.85 Else wLen = wLen + 1#
                                Next ci
                                estCharsPerLine = totW * 0.92
                                If estCharsPerLine < 6 Then estCharsPerLine = 6
                                needLines = Int(wLen / estCharsPerLine) + 1 + (Len(cellTxt) - Len(Replace(cellTxt, vbLf, "")))
                                If ws.Cells(r, c).MergeArea.Rows.Count = 1 Then
                                    curH = needLines * (fSize * 1.45) + 8#
                                    If curH > targetH Then targetH = curH
                                End If
                            End If
                        End If
                    End If
                End If
            Next c
            If targetH > 409# Then targetH = 409#
            ws.Rows(r).RowHeight = targetH
        Next r
    End If

    RegisterUndoAction

ExitFit:
    Application.ScreenUpdating = prevScreen
End Sub
Private Sub RegisterUndoAction()
    On Error Resume Next
    If gInUndoSuppress Or Not gUndoReady Then Exit Sub
    Application.OnUndo Text:=U("\u64A4\u9500 DFM\uFF1A") & gUndoActionLabel, Procedure:="'" & ThisWorkbook.Name & "'!Excel_UndoLastAction"
End Sub

Public Sub Excel_UndoLastAction()
    Dim wb As Workbook, ws As Worksheet, snap As Worksheet
    Dim shp As Shape
    Dim lastLabel As String
    
    On Error GoTo ErrUndo
    If Not gUndoReady Or Len(gUndoWbName) = 0 Or Len(gUndoSheetName) = 0 Then
        MsgBox U("\u5F53\u524D\u6CA1\u6709\u53EF\u64A4\u9500\u7684 DFM \u5DE5\u5177\u7BB1\u64CD\u4F5C\u8BB0\u5F55\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    Set wb = Workbooks(gUndoWbName)
    Set ws = wb.Worksheets(gUndoSheetName)
    Set snap = wb.Worksheets(UNDO_SNAP_NAME)
    lastLabel = gUndoActionLabel
    
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    
    ' (#REF!)
    ws.Activate
    For Each shp In ws.Shapes
        shp.Delete
    Next shp
    ws.Cells.UnMerge
    ws.Cells.Clear
    ws.Cells.FormatConditions.Delete
    
    snap.Visible = xlSheetVisible
    snap.Cells.Copy Destination:=ws.Cells
    Application.CutCopyMode = False
    snap.Delete
    
    ws.Activate
    gUndoReady = False
    gUndoActionLabel = ""
    
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = U("DFM \u5DE5\u5177\u7BB1\uFF1A\u5DF2\u64A4\u9500\u300C") & lastLabel & U("\u300D\u64CD\u4F5C\u3002")
    Exit Sub
ErrUndo:
    gUndoReady = False
    Application.CutCopyMode = False
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox U("\u64A4\u9500\u8FD8\u539F\u5931\u8D25\uFF08\u53EF\u80FD\u76EE\u6807\u5DE5\u4F5C\u7C3F\u6216\u5DE5\u4F5C\u8868\u5DF2\u5173\u95ED\uFF09\uFF1A") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub



' ============================================================================
' 1. 99.9999% Zero-Blind-Spot Dual-Layer Audit Compare Engine (v3.27)
' ============================================================================
Private Function GetExactCellRaw(ByRef cell As Range, ByRef hasStrike As Boolean) As String
    Dim v As Variant
    hasStrike = False
    On Error Resume Next
    If cell.MergeCells Then
        v = cell.MergeArea.Cells(1, 1).Value2
        If cell.MergeArea.Cells(1, 1).Font.Strikethrough = True Then hasStrike = True
    Else
        v = cell.Value2
        If cell.Font.Strikethrough = True Then hasStrike = True
    End If
    On Error GoTo 0
    If IsError(v) Then
        GetExactCellRaw = "#ERR:" & CStr(v)
    ElseIf IsEmpty(v) Or IsNull(v) Then
        GetExactCellRaw = ""
    ElseIf VarType(v) = vbDouble Or VarType(v) = vbSingle Or VarType(v) = vbCurrency Or VarType(v) = vbDecimal Then
        GetExactCellRaw = CStr(CDbl(Format$(CDbl(v), "0.############")))
    Else
        GetExactCellRaw = CStr(v)
    End If
End Function

Private Function GetCellMetaSig(ByRef cell As Range) As String
    Dim tgt As Range, dispTxt As String, fmtStr As String, cmtTxt As String
    Dim v As Variant, typeTag As String
    On Error Resume Next
    If cell.MergeCells Then Set tgt = cell.MergeArea.Cells(1, 1) Else Set tgt = cell
    v = tgt.Value2
    If IsError(v) Then
        typeTag = "ERR"
    ElseIf IsEmpty(v) Or IsNull(v) Then
        typeTag = "EMPTY"
    ElseIf VarType(v) = vbString Then
        typeTag = "STR"
    ElseIf VarType(v) = vbBoolean Then
        typeTag = "BOOL"
    Else
        typeTag = "NUM"
    End If
    fmtStr = CStr(tgt.NumberFormat)
    If fmtStr = "General" Or fmtStr = "@" Or fmtStr = U("G/\u901A\u7528\u683C\u5F0F") Then fmtStr = ""
    dispTxt = ""
    If typeTag = "NUM" Then
        dispTxt = Trim$(CStr(tgt.Text))
        If InStr(dispTxt, "#") > 0 Then dispTxt = ""
    End If
    cmtTxt = ""
    If Not tgt.Comment Is Nothing Then
        cmtTxt = Trim$(Replace(Replace(tgt.Comment.Text, vbCrLf, " "), vbLf, " "))
    End If
    On Error GoTo 0
    GetCellMetaSig = typeTag & "|" & fmtStr & "|" & dispTxt & "|" & cmtTxt
End Function

Private Function DescribeMetaDiff(ByVal m1 As String, ByVal m2 As String) As String
    Dim p1 As Variant, p2 As Variant, d As String
    p1 = Split(m1, "|"): p2 = Split(m2, "|")
    d = ""
    If p1(0) <> p2(0) Then d = d & U("[\u6587\u672C/\u6570\u503C\u7C7B\u578B\u4E0D\u540C]")
    If p1(2) <> p2(2) Then
        d = d & U("[\u663E\u793A\u683C\u5F0F/\u5E01\u79CD/\u767E\u5206\u6BD4\u4E0D\u540C:") & p1(2) & " vs " & p2(2) & "]"
    ElseIf p1(1) <> p2(1) Then
        d = d & U("[\u5355\u5143\u683C\u683C\u5F0F\u4E0D\u540C]")
    End If
    If p1(3) <> p2(3) Then d = d & U("[\u6279\u6CE8\u5185\u5BB9\u4E0D\u540C]")
    DescribeMetaDiff = d
End Function

Private Function NormalizeCompareKey(ByRef cell As Range, ByVal strictMode As Boolean) As String
    Dim dummyStrike As Boolean
    NormalizeCompareKey = NormalizeTextKey(GetExactCellRaw(cell, dummyStrike), strictMode)
End Function

Private Function NormalizeTextKey(ByVal rawTxt As String, ByVal strictMode As Boolean) As String
    Dim s As String
    Dim linesArr As Variant
    Dim k As Long, ln As String, res As String
    
    If rawTxt = "" Then
        NormalizeTextKey = ""
        Exit Function
    End If
    
    s = rawTxt
    s = Replace(s, vbCrLf, vbLf)
    s = Replace(s, vbCr, vbLf)
    s = Replace(s, ChrW(160), " ")
    s = Replace(s, ChrW(12288), " ")
    s = Replace(s, vbTab, " ")
    s = Replace(s, ChrW(&H200B), "")
    s = Replace(s, ChrW(&H200C), "")
    s = Replace(s, ChrW(&H200D), "")
    s = Replace(s, ChrW(&HFEFF), "")
    s = Replace(s, ChrW(&HAD), "")
    
    If strictMode Then
        Do While Left$(s, 1) = " " Or Left$(s, 1) = vbLf
            s = Mid$(s, 2)
        Loop
        Do While Right$(s, 1) = " " Or Right$(s, 1) = vbLf
            s = Left$(s, Len(s) - 1)
        Loop
        NormalizeTextKey = s
    Else
        s = Replace(s, ChrW(&HFF08), "(")
        s = Replace(s, ChrW(&HFF09), ")")
        s = Replace(s, ChrW(&HFF1A), ":")
        s = Replace(s, ChrW(&HFF0C), ",")
        s = Replace(s, ChrW(&HFF1B), ";")
        linesArr = Split(s, vbLf)
        res = ""
        For k = LBound(linesArr) To UBound(linesArr)
            ln = Trim$(CStr(linesArr(k)))
            Do While InStr(ln, "  ") > 0
                ln = Replace(ln, "  ", " ")
            Loop
            If ln <> "" Then
                If res <> "" Then res = res & vbLf
                res = res & ln
            End If
        Next k
        NormalizeTextKey = UCase$(res)
    End If
End Function

Private Function GetRawCellDisplay(ByRef cell As Range) As String
    Dim dummyStrike As Boolean
    GetRawCellDisplay = GetExactCellRaw(cell, dummyStrike)
End Function

Private Function ClassifyMicroDiff(ByVal raw1 As String, ByVal raw2 As String, ByVal strike1 As Boolean, ByVal strike2 As Boolean, Optional ByVal meta1 As String = "", Optional ByVal meta2 As String = "") As String
    Dim r1Clean As String, r2Clean As String
    Dim tags As String
    tags = ""
    If strike1 <> strike2 Then tags = tags & U("[\u5220\u9664\u7EBF\u4E0D\u540C]")
    If meta1 <> meta2 Then tags = tags & DescribeMetaDiff(meta1, meta2)
    If raw1 = raw2 Then
        If tags = "" Then tags = U("\u683C\u5F0F/\u5143\u6570\u636E\u5FAE\u5DEE\u5F02")
        ClassifyMicroDiff = tags
        Exit Function
    End If
    r1Clean = Replace(Replace(raw1, vbCrLf, vbLf), vbCr, vbLf)
    r2Clean = Replace(Replace(raw2, vbCrLf, vbLf), vbCr, vbLf)
    If r1Clean = r2Clean Then
        ClassifyMicroDiff = tags & U("\u4EC5\u6362\u884C\u7B26CRLF/LF\u4E0D\u540C")
        Exit Function
    End If
    If UCase$(r1Clean) = UCase$(r2Clean) Then
        tags = tags & U("\u5927\u5C0F\u5199\u4E0D\u540C(\u8B66\u60D5\u5355\u4F4D\u5982mW/MW!)")
    Else
        Dim p1 As String, p2 As String
        p1 = Replace(Replace(Replace(Replace(Replace(r1Clean, ChrW(&HFF08), "("), ChrW(&HFF09), ")"), ChrW(&HFF1A), ":"), ChrW(&HFF0C), ","), ChrW(&HFF1B), ";")
        p2 = Replace(Replace(Replace(Replace(Replace(r2Clean, ChrW(&HFF08), "("), ChrW(&HFF09), ")"), ChrW(&HFF1A), ":"), ChrW(&HFF0C), ","), ChrW(&HFF1B), ";")
        If p1 = p2 Then
            tags = tags & U("\u4EC5\u5168\u89D2/\u534A\u89D2\u6807\u70B9\u4E0D\u540C")
        ElseIf UCase$(p1) = UCase$(p2) Then
            tags = tags & U("\u6807\u70B9+\u5927\u5C0F\u5199\u4E0D\u540C(\u8B66\u60D5\u5355\u4F4D)")
        ElseIf InStr(raw1, ChrW(&H200B)) > 0 Or InStr(raw2, ChrW(&H200B)) > 0 Then
            tags = tags & U("\u542B\u96F6\u5BBD\u9690\u5F62\u5B57\u7B26")
        Else
            tags = tags & U("\u7A7A\u683C/\u6362\u884C/\u5168\u534A\u89D2\u5FAE\u5DEE\u5F02")
        End If
    End If
    ClassifyMicroDiff = tags
End Function

Private Function ExtractNumberSignature(ByVal s As String) As String
    Dim i As Long, ch As String, inNum As Boolean, outStr As String
    outStr = ""
    inNum = False
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch >= "0" And ch <= "9") Or ch = "." Or ch = "%" Or ch = ChrW(&HB1) Then
            outStr = outStr & ch
            inNum = True
        ElseIf (ch = "+" Or ch = "-") And i < Len(s) And Mid$(s, i + 1, 1) >= "0" And Mid$(s, i + 1, 1) <= "9" Then
            outStr = outStr & ch
            inNum = True
        Else
            If inNum Then
                outStr = outStr & "|"
                inNum = False
            End If
        End If
    Next i
    ExtractNumberSignature = outStr
End Function

Private Function ExtractRiskLogicSignature(ByVal s As String) As String
    Dim uStr As String, outStr As String
    Dim toks1 As Variant, toks2 As Variant, t As Variant
    Dim cnt As Long, pos As Long
    uStr = UCase$(s)
    toks1 = Array( _
        U("\u4E0D"), U("\u975E"), U("\u65E0"), U("\u672A"), U("\u7981\u6B62"), U("\u4E0D\u5F97"), U("\u4E25\u7981"), _
        U("\u5FC5\u987B"), U("\u4EC5"), U("\u514D"), U("\u53D6\u6D88"), U("\u4F5C\u5E9F"), U("\u9664\u5916"), U("\u4E0D\u542B"), _
        U("\u8FDD\u7EA6"), U("\u8D54\u507F"), U("\u7F5A\u6B3E"), U("\u8D23\u4EFB"), U("\u7EC8\u6B62"), U("\u89E3\u9664"), _
        U("\u81F3\u5C11"), U("\u4E0D\u8D85\u8FC7"), U("\u4E0D\u5C11\u4E8E"), U("\u2264"), U("\u2265"), "<=", ">=", "<", ">")
    toks2 = Array( _
        "NOT ", "NO ", "MUST", "SHALL", "EXCEPT", "EXCLUDE", "VOID", "PENALTY", "MAX", "MIN", _
        "UM", "MM", "CM", "NM", "KV", "MV", "MW", "KW", "HZ", "KHZ", "MHZ", "GHZ", _
        "GB", "TB", "MB", "MS", "US", "FPS", "PPM", "PA", "KPA", "MPA", "USD", "RMB", "CNY", U("\u2103"), U("\u4E07"))
    outStr = ""
    For Each t In toks1
        cnt = 0: pos = 1
        Do
            pos = InStr(pos, uStr, CStr(t))
            If pos = 0 Then Exit Do
            cnt = cnt + 1: pos = pos + Len(CStr(t))
        Loop
        If cnt > 0 Then outStr = outStr & CStr(t) & ":" & cnt & ";"
    Next t
    For Each t In toks2
        cnt = 0: pos = 1
        Do
            pos = InStr(pos, uStr, CStr(t))
            If pos = 0 Then Exit Do
            cnt = cnt + 1: pos = pos + Len(CStr(t))
        Loop
        If cnt > 0 Then outStr = outStr & CStr(t) & ":" & cnt & ";"
    Next t
    ExtractRiskLogicSignature = outStr
End Function

Private Function DetectHighRiskChange(ByVal raw1 As String, ByVal raw2 As String, Optional ByVal meta1 As String = "", Optional ByVal meta2 As String = "") As String
    Dim reasons As String
    reasons = ""
    If ExtractNumberSignature(raw1) <> ExtractNumberSignature(raw2) Then
        reasons = reasons & U("\u6570\u503C/\u516C\u5DEE\u53D8\u66F4")
    End If
    If ExtractRiskLogicSignature(raw1) <> ExtractRiskLogicSignature(raw2) Then
        If reasons <> "" Then reasons = reasons & "+"
        reasons = reasons & U("\u9650\u5B9A\u8BCD/\u7B26\u53F7/\u5355\u4F4D/\u6761\u6B3E\u53D8\u66F4")
    End If
    If meta1 <> "" And meta2 <> "" And meta1 <> meta2 Then
        Dim p1 As Variant, p2 As Variant
        p1 = Split(meta1, "|"): p2 = Split(meta2, "|")
        If p1(2) <> p2(2) Then
            If reasons <> "" Then reasons = reasons & "+"
            reasons = reasons & U("\u663E\u793A\u683C\u5F0F/\u5E01\u79CD/\u767E\u5206\u6BD4\u53D8\u66F4")
        End If
    End If
    DetectHighRiskChange = reasons
End Function

Private Function FindFirstDiffPos(ByVal s1 As String, ByVal s2 As String) As Long
    Dim minLen As Long, k As Long
    minLen = IIf(Len(s1) < Len(s2), Len(s1), Len(s2))
    For k = 1 To minLen
        If Mid$(s1, k, 1) <> Mid$(s2, k, 1) Then
            FindFirstDiffPos = k
            Exit Function
        End If
    Next k
    If Len(s1) <> Len(s2) Then FindFirstDiffPos = minLen + 1 Else FindFirstDiffPos = 0
End Function

Private Sub HighlightInlineDiffPair(ByRef cLeft As Range, ByRef cRight As Range, ByVal strictMode As Boolean, Optional ByVal isHighRisk As Boolean = False)
    Dim s1 As String, s2 As String
    Dim arr1 As Variant, arr2 As Variant
    Dim n1 As Long, n2 As Long, idx As Long
    Dim pos1 As Long, pos2 As Long
    Dim l1 As String, l2 As String, c1Cmp As String, c2Cmp As String
    Dim minL As Long, pref As Long, suff As Long, maxSuff As Long, d1 As Long, d2 As Long
    Dim bgCol As Long, isStr1 As Boolean, isStr2 As Boolean
    
    On Error Resume Next
    bgCol = IIf(isHighRisk, RGB(255, 232, 232), RGB(255, 243, 243))
    cLeft.Interior.Color = bgCol
    cRight.Interior.Color = bgCol
    cLeft.Font.Name = FONT_MAIN: cLeft.Font.Size = 9.5
    cRight.Font.Name = FONT_MAIN: cRight.Font.Size = 9.5
    cLeft.Font.Color = C_NAVY: cLeft.Font.Bold = False: cLeft.Font.Underline = xlUnderlineStyleNone
    cRight.Font.Color = C_NAVY: cRight.Font.Bold = False: cRight.Font.Underline = xlUnderlineStyleNone
    
    isStr1 = (VarType(cLeft.Value2) = vbString) And (Not cLeft.HasFormula)
    isStr2 = (VarType(cRight.Value2) = vbString) And (Not cRight.HasFormula)
    
    If Not isStr1 Then
        cLeft.Font.Color = C_DIFF_TXT: cLeft.Font.Bold = True
    End If
    If Not isStr2 Then
        cRight.Font.Color = C_DIFF_TXT: cRight.Font.Bold = True
    End If
    If (Not isStr1) And (Not isStr2) Then
        On Error GoTo 0
        Exit Sub
    End If
    
    s1 = CStr(cLeft.Value2): s2 = CStr(cRight.Value2)
    If Len(s1) = 0 Or Len(s2) = 0 Or Len(s1) > 4000 Or Len(s2) > 4000 Then
        cLeft.Font.Color = C_DIFF_TXT: cLeft.Font.Bold = True
        cRight.Font.Color = C_DIFF_TXT: cRight.Font.Bold = True
        On Error GoTo 0
        Exit Sub
    End If
    
    arr1 = Split(s1, vbLf): arr2 = Split(s2, vbLf)
    n1 = UBound(arr1) - LBound(arr1) + 1
    n2 = UBound(arr2) - LBound(arr2) + 1
    
    If n1 > 1 And n1 = n2 Then
        pos1 = 1: pos2 = 1
        For idx = LBound(arr1) To UBound(arr1)
            l1 = CStr(arr1(idx)): l2 = CStr(arr2(idx))
            c1Cmp = IIf(strictMode, l1, UCase$(l1))
            c2Cmp = IIf(strictMode, l2, UCase$(l2))
            If c1Cmp <> c2Cmp Then
                minL = IIf(Len(l1) < Len(l2), Len(l1), Len(l2))
                pref = 0
                Do While pref < minL
                    If Mid$(c1Cmp, pref + 1, 1) <> Mid$(c2Cmp, pref + 1, 1) Then Exit Do
                    pref = pref + 1
                Loop
                maxSuff = minL - pref: suff = 0
                Do While suff < maxSuff
                    If Mid$(c1Cmp, Len(l1) - suff, 1) <> Mid$(c2Cmp, Len(l2) - suff, 1) Then Exit Do
                    suff = suff + 1
                Loop
                d1 = Len(l1) - pref - suff: d2 = Len(l2) - pref - suff
                If isStr1 And d1 > 0 Then
                    With cLeft.Characters(Start:=pos1 + pref, Length:=d1).Font
                        .Color = C_DIFF_TXT: .Bold = True: .Underline = xlUnderlineStyleSingle
                    End With
                End If
                If isStr2 And d2 > 0 Then
                    With cRight.Characters(Start:=pos2 + pref, Length:=d2).Font
                        .Color = C_DIFF_TXT: .Bold = True: .Underline = xlUnderlineStyleSingle
                    End With
                End If
            End If
            pos1 = pos1 + Len(l1) + 1: pos2 = pos2 + Len(l2) + 1
        Next idx
        On Error GoTo 0
        Exit Sub
    End If
    
    c1Cmp = IIf(strictMode, s1, UCase$(s1))
    c2Cmp = IIf(strictMode, s2, UCase$(s2))
    minL = IIf(Len(s1) < Len(s2), Len(s1), Len(s2))
    pref = 0
    Do While pref < minL
        If Mid$(c1Cmp, pref + 1, 1) <> Mid$(c2Cmp, pref + 1, 1) Then Exit Do
        pref = pref + 1
    Loop
    maxSuff = minL - pref: suff = 0
    Do While suff < maxSuff
        If Mid$(c1Cmp, Len(s1) - suff, 1) <> Mid$(c2Cmp, Len(s2) - suff, 1) Then Exit Do
        suff = suff + 1
    Loop
    d1 = Len(s1) - pref - suff: d2 = Len(s2) - pref - suff
    If isStr1 Then
        If d1 > 0 Then
            With cLeft.Characters(Start:=pref + 1, Length:=d1).Font
                .Color = C_DIFF_TXT: .Bold = True: .Underline = xlUnderlineStyleSingle
            End With
        Else
            cLeft.Font.Color = C_DIFF_TXT: cLeft.Font.Bold = True
        End If
    End If
    If isStr2 Then
        If d2 > 0 Then
            With cRight.Characters(Start:=pref + 1, Length:=d2).Font
                .Color = C_DIFF_TXT: .Bold = True: .Underline = xlUnderlineStyleSingle
            End With
        Else
            cRight.Font.Color = C_DIFF_TXT: cRight.Font.Bold = True
        End If
    End If
    On Error GoTo 0
End Sub

Private Function CalcTextSimilarity(ByVal s1 As String, ByVal s2 As String) As Double
    Dim l1 As Long, l2 As Long, i As Long
    Dim d1 As Object, bg As String
    Dim interCnt As Long, totCnt As Long
    
    l1 = Len(s1): l2 = Len(s2)
    If l1 < 3 Or l2 < 3 Then CalcTextSimilarity = 0#: Exit Function
    If l1 > l2 * 2.5 Or l2 > l1 * 2.5 Then CalcTextSimilarity = 0#: Exit Function
    If l1 > 400 Then s1 = Left$(s1, 400): l1 = 400
    If l2 > 400 Then s2 = Left$(s2, 400): l2 = 400
    
    Set d1 = CreateObject("Scripting.Dictionary")
    For i = 1 To l1 - 1
        bg = Mid$(s1, i, 2)
        If d1.Exists(bg) Then d1(bg) = d1(bg) + 1 Else d1(bg) = 1
    Next i
    interCnt = 0
    For i = 1 To l2 - 1
        bg = Mid$(s2, i, 2)
        If d1.Exists(bg) Then
            If d1(bg) > 0 Then
                interCnt = interCnt + 1: d1(bg) = d1(bg) - 1
            End If
        End If
    Next i
    totCnt = (l1 - 1) + (l2 - 1)
    If totCnt > 0 Then CalcTextSimilarity = (2# * interCnt) / totCnt Else CalcTextSimilarity = 0#
End Function

Private Sub RenderDiffReportBanner(ByRef rptWs As Worksheet, ByVal titleTxt As String, ByVal kpiSummary As String, ByVal proofLine As String, ByVal colCount As Long)
    rptWs.Range(rptWs.Cells(1, 1), rptWs.Cells(1, colCount)).Merge
    rptWs.Cells(1, 1).Value = titleTxt
    With rptWs.Cells(1, 1)
        .Font.Name = FONT_MAIN: .Font.Size = 13: .Font.Bold = True
        .Font.Color = C_NAVY: .Interior.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
    End With
    rptWs.Rows(1).RowHeight = 28
    
    rptWs.Range(rptWs.Cells(2, 1), rptWs.Cells(2, colCount)).Merge
    rptWs.Cells(2, 1).Value = kpiSummary
    With rptWs.Cells(2, 1)
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Bold = True
        .Font.Color = C_TECH_BLUE: .Interior.Color = RGB(240, 247, 255)
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
    End With
    rptWs.Rows(2).RowHeight = 22
    
    rptWs.Range(rptWs.Cells(3, 1), rptWs.Cells(3, colCount)).Merge
    rptWs.Cells(3, 1).Value = proofLine
    With rptWs.Cells(3, 1)
        .Font.Name = FONT_MAIN: .Font.Size = 8.5: .Font.Bold = True
        .Font.Color = RGB(27, 138, 61): .Interior.Color = RGB(236, 250, 240)
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
    End With
    rptWs.Rows(3).RowHeight = 20
    rptWs.Rows(4).RowHeight = 6
End Sub

Private Sub AddCellJumpLink(ByRef rptWs As Worksheet, ByVal rptRow As Long, ByVal rptCol As Long, ByRef targetWs As Worksheet, ByVal targetRow As Long, ByVal targetCol As Long)
    Dim addr As String
    On Error Resume Next
    rptWs.Cells(rptRow, rptCol).Value = targetRow
    If targetWs.Parent Is rptWs.Parent Then
        addr = "'" & Replace(targetWs.Name, "'", "''") & "'!" & targetWs.Cells(targetRow, targetCol).Address(False, False)
        rptWs.Hyperlinks.Add Anchor:=rptWs.Cells(rptRow, rptCol), Address:="", SubAddress:=addr, TextToDisplay:=CStr(targetRow)
    End If
    On Error GoTo 0
End Sub

Private Sub AddReviewDropdown(ByRef rng As Range)
    On Error Resume Next
    rng.Validation.Delete
    rng.Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Formula1:=U("\u5F85\u590D\u6838,\u5DF2\u786E\u8BA4\u65E0\u8BEF,\u9700\u4FEE\u6539\u5408\u540C/\u89C4\u683C,\u5DF2\u5173\u95ED")
    On Error GoTo 0
End Sub

Private Function AskCompareMode(ByVal titleTxt As String, ByRef strictMode As Boolean, ByRef skipHeader As Boolean) As Boolean
    Dim ans As String
    ans = InputBox( _
        U("\u8BF7\u9009\u62E9\u5BA1\u8BA1\u7CBE\u5EA6\u4E0E\u8868\u5934\u5904\u7406\uFF08\u8F93\u5165\u6570\u5B57 1~4\uFF09\uFF1A") & vbCrLf & _
        U("  1 = \u3010\u53CC\u5C42\u96F6\u6F0F\u68C0\u5BA1\u8BA1 \u00B7 \u8DF3\u8FC7\u9996\u884C\u8868\u5934\u3011\uFF08\u63A8\u8350\uFF1A\u5B9E\u8D28+\u5FAE\u5DEE\u5F02+\u5E01\u79CD\u683C\u5F0F+\u6279\u6CE8\u5168\u6355\u83B7\uFF09") & vbCrLf & _
        U("  2 = \u3010\u53CC\u5C42\u96F6\u6F0F\u68C0\u5BA1\u8BA1 \u00B7 \u5305\u542B\u9996\u884C\u3011\uFF08\u4ECE\u9009\u4E2D\u7B2C1\u884C\u5F00\u59CB\u5168\u90E8\u5BA1\u8BA1\uFF09") & vbCrLf & _
        U("  3 = \u3010\u4E25\u683C\u9010\u5B57\u8282 \u00B7 \u8DF3\u8FC7\u9996\u884C\u8868\u5934\u3011\uFF08\u4EFB\u4F551\u4E2A\u5B57\u7B26\u4E0D\u540C\u5747\u89C6\u4E3A\u4FEE\u6539\uFF09") & vbCrLf & _
        U("  4 = \u3010\u4E25\u683C\u9010\u5B57\u8282 \u00B7 \u5305\u542B\u9996\u884C\u3011\uFF08\u5168\u8868\u6700\u9AD8\u4E25\u82DB\u5EA6\u9010\u5B57\u6BD4\u5BF9\uFF09"), _
        titleTxt, "1")
    ans = Trim$(ans)
    If ans = "" Then AskCompareMode = False: Exit Function
    strictMode = (ans = "3" Or ans = "4")
    skipHeader = (ans = "1" Or ans = "3")
    AskCompareMode = True
End Function

Public Sub Excel_CompareTwoColsRowByRow()
    Dim col1 As Range, col2 As Range
    Dim ws1 As Worksheet, ws2 As Worksheet, rptWs As Worksheet
    Dim r1End As Long, r2End As Long, cnt1 As Long, cnt2 As Long, maxCnt As Long
    Dim offsetStart As Long, k As Long, row1 As Long, row2 As Long
    Dim v1 As String, v2 As String, raw1 As String, raw2 As String, m1 As String, m2 As String
    Dim st1 As Boolean, st2 As Boolean
    Dim highRiskCnt As Long, modCnt As Long, onlyLCnt As Long, onlyRCnt As Long, microCnt As Long, exactCnt As Long
    Dim outCol As Long, rptRow As Long, diffPos As Long
    Dim strictMode As Boolean, skipHeader As Boolean
    Dim writeTag As Boolean, makeReport As Boolean, sameSheet As Boolean
    Dim c1 As Range, c2 As Range
    Dim riskReason As String, microReason As String
    Dim msgHint As String, kpiTxt As String, proofTxt As String
    Dim totalRows As Long, checkSum As Long
    Dim col1Let As String, col2Let As String
    
    On Error GoTo ErrHandler
    If Not ResolveTwoSelectedColumns(col1, col2) Then Exit Sub
    Set ws1 = col1.Worksheet
    Set ws2 = col2.Worksheet
    sameSheet = (ws1 Is ws2)
    
    If Not AskCompareMode(U("DFM \u4E24\u5217\u9010\u884C\u5BA1\u8BA1\u627E\u4E0D\u540C (v3.27 99.9999%\u96F6\u6F0F\u68C0)"), strictMode, skipHeader) Then Exit Sub
    
    r1End = GetEffectiveLastRow(ws1, col1)
    r2End = GetEffectiveLastRow(ws2, col2)
    cnt1 = r1End - col1.Row + 1
    cnt2 = r2End - col2.Row + 1
    maxCnt = IIf(cnt1 > cnt2, cnt1, cnt2)
    If maxCnt < 1 Then Exit Sub
    
    offsetStart = IIf(skipHeader And maxCnt > 1, 1, 0)
    totalRows = maxCnt - offsetStart
    
    writeTag = False
    If sameSheet Then
        writeTag = (MsgBox( _
            U("\u662F\u5426\u5728\u53F3\u4FA7\u7A7A\u767D\u5217\u8F93\u51FA\u3010\u9010\u884C\u5BA1\u8BA1\u7ED3\u679C\u3011\u6807\u6CE8\uFF1F") & vbCrLf & _
            U("\u9009\u300C\u662F\u300D\u8F93\u51FA\u53EF\u7B5B\u9009\u7684\u98CE\u9669\u7B49\u7EA7\u6807\u6CE8\u5217\uFF0C\u9009\u300C\u5426\u300D\u4EC5\u9AD8\u4EAE\u539F\u8868\u3002"), _
            vbYesNo + vbQuestion, U("DFM \u5DE5\u5177\u7BB1")) = vbYes)
    End If
    makeReport = (MsgBox( _
        U("\u662F\u5426\u540C\u65F6\u751F\u6210\u72EC\u7ACB\u7684\u3010\u9010\u884C\u6BD4\u5BF9\u96F6\u6F0F\u68C0\u5BA1\u8BA1\u8868\u3011\u5DE5\u4F5C\u8868\uFF1F") & vbCrLf & _
        U("\uFF08\u9AD8\u5371\u7F6E\u9876 + \u5B57\u7B26\u7EA7\u6807\u7EA2 + \u884C\u53F7\u8DF3\u8F6C\u8D85\u94FE\u63A5 + \u590D\u6838\u7B7E\u5B57\u4E0B\u62C9 + \u95ED\u73AF\u6821\u9A8C\uFF0C\u63A8\u8350\u9009\u300C\u662F\u300D\uFF09"), _
        vbYesNo + vbQuestion, U("DFM \u5DE5\u5177\u7BB1")) = vbYes)
    
    SaveUndoSnapshot ws1, U("\u4E24\u5217\u9010\u884C\u627E\u4E0D\u540C")
    Application.ScreenUpdating = False
    
    ws1.Range(ws1.Cells(col1.Row + offsetStart, col1.Column), ws1.Cells(col1.Row + maxCnt - 1, col1.Column)).Interior.ColorIndex = xlColorIndexNone
    ws2.Range(ws2.Cells(col2.Row + offsetStart, col2.Column), ws2.Cells(col2.Row + maxCnt - 1, col2.Column)).Interior.ColorIndex = xlColorIndexNone
    
    If writeTag Then
        outCol = ws1.Cells(col1.Row, ws1.Columns.Count).End(xlToLeft).Column + 1
        If outCol <= col1.Column Then outCol = col1.Column + 1
        If outCol <= col2.Column Then outCol = col2.Column + 1
        ws1.Cells(col1.Row, outCol).Value = U("\u9010\u884C\u5BA1\u8BA1\u7ED3\u679C")
        ws1.Cells(col1.Row, outCol).Font.Bold = True
        ws1.Cells(col1.Row, outCol).Interior.Color = C_SLATE_BG
    End If
    
    Dim recTier() As Long, recR1() As Long, recR2() As Long
    Dim recType() As String, recRaw1() As String, recRaw2() As String, recNote() As String
    Dim recCnt As Long
    ReDim recTier(1 To totalRows): ReDim recR1(1 To totalRows): ReDim recR2(1 To totalRows)
    ReDim recType(1 To totalRows): ReDim recRaw1(1 To totalRows): ReDim recRaw2(1 To totalRows): ReDim recNote(1 To totalRows)
    recCnt = 0
    
    highRiskCnt = 0: modCnt = 0: onlyLCnt = 0: onlyRCnt = 0: microCnt = 0: exactCnt = 0
    For k = offsetStart To maxCnt - 1
        row1 = col1.Row + k
        row2 = col2.Row + k
        Set c1 = ws1.Cells(row1, col1.Column)
        Set c2 = ws2.Cells(row2, col2.Column)
        raw1 = GetExactCellRaw(c1, st1): raw2 = GetExactCellRaw(c2, st2)
        m1 = GetCellMetaSig(c1): m2 = GetCellMetaSig(c2)
        v1 = NormalizeTextKey(raw1, strictMode): v2 = NormalizeTextKey(raw2, strictMode)
        
        If v1 <> v2 Then
            If v1 = "" Then
                onlyRCnt = onlyRCnt + 1
                c2.Interior.Color = C_WARN_BG
                If writeTag Then ws1.Cells(row1, outCol).Value = U("\u4EC5\u53F3\u5217\u6709(\u65B0\u589E)"): ws1.Cells(row1, outCol).Font.Color = C_WARN_TXT
                recCnt = recCnt + 1: recTier(recCnt) = 4: recR1(recCnt) = row1: recR2(recCnt) = row2
                recType(recCnt) = U("\u4EC5\u53F3\u5217\u6709(\u65B0\u589E)"): recRaw1(recCnt) = "": recRaw2(recCnt) = raw2
                recNote(recCnt) = U("\u5DE6\u5217\u4E3A\u7A7A") & IIf(st2, U(" [\u542B\u5220\u9664\u7EBF]"), "")
            ElseIf v2 = "" Then
                onlyLCnt = onlyLCnt + 1
                c1.Interior.Color = C_DIFF_BG
                If writeTag Then ws1.Cells(row1, outCol).Value = U("\u4EC5\u5DE6\u5217\u6709(\u5220\u51CF)"): ws1.Cells(row1, outCol).Font.Color = C_DIFF_TXT
                recCnt = recCnt + 1: recTier(recCnt) = 3: recR1(recCnt) = row1: recR2(recCnt) = row2
                recType(recCnt) = U("\u4EC5\u5DE6\u5217\u6709(\u5220\u51CF)"): recRaw1(recCnt) = raw1: recRaw2(recCnt) = ""
                recNote(recCnt) = U("\u53F3\u5217\u4E3A\u7A7A") & IIf(st1, U(" [\u542B\u5220\u9664\u7EBF]"), "")
            Else
                riskReason = DetectHighRiskChange(raw1, raw2, m1, m2)
                diffPos = FindFirstDiffPos(v1, v2)
                If riskReason <> "" Then
                    highRiskCnt = highRiskCnt + 1
                    c1.Interior.Color = RGB(255, 224, 224): c2.Interior.Color = RGB(255, 224, 224)
                    If writeTag Then
                        ws1.Cells(row1, outCol).Value = U("\u3010\u9AD8\u5371\u3011") & riskReason
                        ws1.Cells(row1, outCol).Interior.Color = C_DIFF_TXT: ws1.Cells(row1, outCol).Font.Color = RGB(255, 255, 255): ws1.Cells(row1, outCol).Font.Bold = True
                    End If
                    recCnt = recCnt + 1: recTier(recCnt) = 1: recR1(recCnt) = row1: recR2(recCnt) = row2
                    recType(recCnt) = U("\u9AD8\u5371\u53D8\u52A8"): recRaw1(recCnt) = raw1: recRaw2(recCnt) = raw2
                    recNote(recCnt) = riskReason & U(" (\u7B2C") & diffPos & U("\u5B57\u8D77)")
                Else
                    modCnt = modCnt + 1
                    c1.Interior.Color = RGB(255, 238, 238): c2.Interior.Color = RGB(255, 238, 238)
                    If writeTag Then ws1.Cells(row1, outCol).Value = U("\u5185\u5BB9\u4FEE\u6539(\u7B2C") & diffPos & U("\u5B57\u8D77)"): ws1.Cells(row1, outCol).Font.Color = C_DIFF_TXT
                    recCnt = recCnt + 1: recTier(recCnt) = 2: recR1(recCnt) = row1: recR2(recCnt) = row2
                    recType(recCnt) = U("\u6587\u5B57\u4FEE\u6539"): recRaw1(recCnt) = raw1: recRaw2(recCnt) = raw2
                    recNote(recCnt) = U("\u7B2C ") & diffPos & U(" \u5B57\u8D77\u4E0D\u540C (\u5DE6") & Len(v1) & U("/\u53F3") & Len(v2) & ")"
                End If
            End If
        ElseIf (raw1 <> raw2) Or (st1 <> st2) Or (m1 <> m2) Then
            microCnt = microCnt + 1
            microReason = ClassifyMicroDiff(raw1, raw2, st1, st2, m1, m2)
            c1.Interior.Color = RGB(235, 248, 255): c2.Interior.Color = RGB(235, 248, 255)
            If writeTag Then ws1.Cells(row1, outCol).Value = U("\u5FAE\u5DEE\u5F02:") & microReason: ws1.Cells(row1, outCol).Font.Color = C_TECH_BLUE
            recCnt = recCnt + 1: recTier(recCnt) = 5: recR1(recCnt) = row1: recR2(recCnt) = row2
            recType(recCnt) = U("\u5FAE\u5DEE\u5F02\u00B7\u9700\u590D\u6838"): recRaw1(recCnt) = raw1: recRaw2(recCnt) = raw2
            recNote(recCnt) = microReason
        Else
            exactCnt = exactCnt + 1
            If writeTag Then ws1.Cells(row1, outCol).Value = U("\u5B8C\u5168\u4E00\u81F4"): ws1.Cells(row1, outCol).Font.Color = RGB(134, 134, 139)
        End If
    Next k
    
    checkSum = exactCnt + highRiskCnt + modCnt + onlyLCnt + onlyRCnt + microCnt
    col1Let = Split(ws1.Cells(1, col1.Column).Address(True, False), "$")(0)
    col2Let = Split(ws2.Cells(1, col2.Column).Address(True, False), "$")(0)
    proofTxt = U("  \u3010\u96F6\u6F0F\u68C0\u95ED\u73AF\u6821\u9A8C\u3011 [") & ws1.Name & "]" & col1Let & (col1.Row + offsetStart) & ":" & col1Let & (col1.Row + maxCnt - 1) & _
               " vs [" & ws2.Name & "]" & col2Let & (col2.Row + offsetStart) & ":" & col2Let & (col2.Row + maxCnt - 1) & _
               U("  |  \u6838\u5BF9=") & checkSum & "/" & totalRows & _
               IIf(checkSum = totalRows, U(" (100%\u95ED\u73AF\u5E73\u8861\u00B7\u6F0F\u68C0=0)"), U(" (\u8B66\u544A:\u5B58\u5728\u5DEE\u989D)")) & _
               "  |  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    
    If makeReport Then
        Set rptWs = CreateUniqueSheet(ActiveWorkbook, U("\u9010\u884C\u5BA1\u8BA1\u5DEE\u5F02\u8868"))
        rptWs.Range("A5:G5").Value = Array(U("\u98CE\u9669\u5206\u7EA7"), U("\u5DE6\u884C(\u70B9\u51FB\u8DF3\u8F6C)"), U("\u53F3\u884C(\u70B9\u51FB\u8DF3\u8F6C)"), U("\u5DE6\u5217\u5185\u5BB9(\u7EA2\u5B57\u4E3A\u53D8\u66F4\u5904)"), U("\u53F3\u5217\u5185\u5BB9(\u7EA2\u5B57\u4E3A\u53D8\u66F4\u5904)"), U("\u5DEE\u5F02\u5B9A\u4F4D\u4E0E\u98CE\u9669\u8BF4\u660E"), U("\u590D\u6838\u786E\u8BA4"))
        With rptWs.Range("A5:G5")
            .Font.Name = FONT_MAIN: .Font.Size = 10: .Font.Bold = True
            .Font.Color = RGB(255, 255, 255): .Interior.Color = C_NAVY
            .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        End With
        rptWs.Rows(5).RowHeight = 24
        rptRow = 6
        
        Dim tPass As Long, rIdx As Long
        For tPass = 1 To 5
            For rIdx = 1 To recCnt
                If recTier(rIdx) = tPass Then
                    rptWs.Cells(rptRow, 1).Value = recType(rIdx)
                    AddCellJumpLink rptWs, rptRow, 2, ws1, recR1(rIdx), col1.Column
                    AddCellJumpLink rptWs, rptRow, 3, ws2, recR2(rIdx), col2.Column
                    rptWs.Cells(rptRow, 4).Value = recRaw1(rIdx)
                    rptWs.Cells(rptRow, 5).Value = recRaw2(rIdx)
                    rptWs.Cells(rptRow, 6).Value = recNote(rIdx)
                    rptWs.Cells(rptRow, 7).Value = U("\u5F85\u590D\u6838")
                    If tPass = 1 Then
                        rptWs.Cells(rptRow, 1).Interior.Color = C_DIFF_TXT: rptWs.Cells(rptRow, 1).Font.Color = RGB(255, 255, 255): rptWs.Cells(rptRow, 1).Font.Bold = True
                        HighlightInlineDiffPair rptWs.Cells(rptRow, 4), rptWs.Cells(rptRow, 5), strictMode, True
                    ElseIf tPass = 2 Then
                        rptWs.Cells(rptRow, 1).Interior.Color = C_DIFF_BG: rptWs.Cells(rptRow, 1).Font.Color = C_DIFF_TXT: rptWs.Cells(rptRow, 1).Font.Bold = True
                        HighlightInlineDiffPair rptWs.Cells(rptRow, 4), rptWs.Cells(rptRow, 5), strictMode, False
                    ElseIf tPass = 3 Then
                        rptWs.Cells(rptRow, 1).Interior.Color = C_DIFF_BG: rptWs.Cells(rptRow, 1).Font.Color = C_DIFF_TXT: rptWs.Cells(rptRow, 1).Font.Bold = True
                        rptWs.Cells(rptRow, 4).Interior.Color = RGB(255, 243, 243)
                    ElseIf tPass = 4 Then
                        rptWs.Cells(rptRow, 1).Interior.Color = C_WARN_BG: rptWs.Cells(rptRow, 1).Font.Color = C_WARN_TXT: rptWs.Cells(rptRow, 1).Font.Bold = True
                        rptWs.Cells(rptRow, 5).Interior.Color = RGB(255, 250, 235)
                    Else
                        rptWs.Cells(rptRow, 1).Interior.Color = RGB(235, 248, 255): rptWs.Cells(rptRow, 1).Font.Color = C_TECH_BLUE: rptWs.Cells(rptRow, 1).Font.Bold = True
                        HighlightInlineDiffPair rptWs.Cells(rptRow, 4), rptWs.Cells(rptRow, 5), True, False
                    End If
                    rptRow = rptRow + 1
                End If
            Next rIdx
        Next tPass
        
        kpiTxt = U("  \u603B\u884C\uFF1A") & totalRows & U("  |  \u5B57\u8282+\u683C\u5F0F\u5B8C\u5168\u4E00\u81F4\uFF1A") & exactCnt & _
                 U("  |  \u9AD8\u5371\u53D8\u52A8(\u7F6E\u9876)\uFF1A") & highRiskCnt & U("  |  \u6587\u5B57\u4FEE\u6539\uFF1A") & modCnt & _
                 U("  |  \u5220\u51CF\uFF1A") & onlyLCnt & U("  |  \u65B0\u589E\uFF1A") & onlyRCnt & _
                 U("  |  \u5FAE\u5DEE\u5F02(\u5927\u5C0F\u5199/\u5E01\u79CD/\u6279\u6CE8)\uFF1A") & microCnt
        RenderDiffReportBanner rptWs, U("\u9010\u884C\u6BD4\u5BF9\u96F6\u6F0F\u68C0\u5BA1\u8BA1\u8868\uFF08") & ws1.Name & " vs " & ws2.Name & U("\uFF09"), kpiTxt, proofTxt, 7
        
        If rptRow = 6 Then
            rptWs.Cells(6, 1).Value = U("\u4E24\u5217 100% \u5B57\u8282\u7EA7+\u683C\u5F0F\u7EA7\u5B8C\u5168\u4E00\u81F4\uFF0C\u65E0\u4EFB\u4F55\u5DEE\u5F02\u6216\u5FAE\u5DEE\u5F02\uFF01")
            rptWs.Range("A6:G6").Merge
            rptWs.Cells(6, 1).Font.Color = RGB(52, 199, 89): rptWs.Cells(6, 1).Font.Bold = True
        Else
            rptWs.Range("A6:C" & (rptRow - 1)).Font.Name = FONT_MAIN: rptWs.Range("A6:C" & (rptRow - 1)).Font.Size = 9.5
            rptWs.Range("F6:G" & (rptRow - 1)).Font.Name = FONT_MAIN: rptWs.Range("F6:G" & (rptRow - 1)).Font.Size = 9.5
            rptWs.Range("A6:C" & (rptRow - 1)).HorizontalAlignment = xlCenter
            rptWs.Range("G6:G" & (rptRow - 1)).HorizontalAlignment = xlCenter
            rptWs.Range("A6:G" & (rptRow - 1)).VerticalAlignment = xlCenter
            rptWs.Range("D6:E" & (rptRow - 1)).WrapText = True
            AddReviewDropdown rptWs.Range("G6:G" & (rptRow - 1))
            ApplyAppleExcelBorders rptWs.Range("A5:G" & (rptRow - 1)), True
            rptWs.Range("A5:G" & (rptRow - 1)).AutoFilter
        End If
        rptWs.Columns("A").ColumnWidth = 15
        rptWs.Columns("B:C").ColumnWidth = 12
        rptWs.Columns("D:E").ColumnWidth = 44
        rptWs.Columns("F").ColumnWidth = 32
        rptWs.Columns("G").ColumnWidth = 13
        If rptRow > 6 Then rptWs.Rows("6:" & (rptRow - 1)).AutoFit
        rptWs.Activate
        rptWs.Cells(6, 1).Select
        ActiveWindow.FreezePanes = True
    End If
    
    Application.ScreenUpdating = True
    msgHint = ""
    If totalRows >= 10 And (highRiskCnt + modCnt + onlyLCnt + onlyRCnt) > totalRows * 0.7 Then
        msgHint = vbCrLf & vbCrLf & U("\u3010\u4E13\u5BB6\u63D0\u793A\u3011\u9010\u884C\u5DEE\u5F02\u7387 > 70%\uFF0C\u82E5\u5B58\u5728\u63D2\u884C/\u5220\u884C/\u6392\u5E8F\u53D8\u52A8\uFF0C\u8BF7\u6539\u7528\u3010\u4E24\u5217\u4E71\u5E8F\u6BD4\u3011\uFF01")
    End If
    MsgBox U("\u4E24\u5217\u9010\u884C\u96F6\u6F0F\u68C0\u5BA1\u8BA1\u5B8C\u6210\uFF01") & vbCrLf & _
           U("  - \u5B57\u8282+\u683C\u5F0F\u5B8C\u5168\u4E00\u81F4\uFF1A") & exactCnt & U(" \u884C") & vbCrLf & _
           U("  - \u9AD8\u5371\u53D8\u52A8\uFF08\u6570\u5B57/\u5355\u4F4D/\u5426\u5B9A\u8BCD/\u5E01\u79CD\uFF09\uFF1A") & highRiskCnt & U(" \u884C") & vbCrLf & _
           U("  - \u666E\u901A\u6587\u5B57\u4FEE\u6539\uFF1A") & modCnt & U(" \u884C") & vbCrLf & _
           U("  - \u4EC5\u5DE6\u5217\u6709(\u5220\u51CF)\uFF1A") & onlyLCnt & U(" \u884C") & vbCrLf & _
           U("  - \u4EC5\u53F3\u5217\u6709(\u65B0\u589E)\uFF1A") & onlyRCnt & U(" \u884C") & vbCrLf & _
           U("  - \u5FAE\u5DEE\u5F02(\u5927\u5C0F\u5199/\u683C\u5F0F/\u6279\u6CE8/\u9690\u5F62\u7B26)\uFF1A") & microCnt & U(" \u884C") & vbCrLf & _
           U("  - \u6570\u5B66\u95ED\u73AF\u6821\u9A8C\uFF1A") & checkSum & "/" & totalRows & IIf(checkSum = totalRows, U(" (100% \u96F6\u6F0F\u68C0)"), U(" (\u5F02\u5E38)")) & msgHint, vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u4E24\u5217\u627E\u4E0D\u540C\u6267\u884C\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_CompareTwoColsSet()
    Dim col1 As Range, col2 As Range
    Dim ws1 As Worksheet, ws2 As Worksheet, rptWs As Worksheet
    Dim dict1 As Object, dict2 As Object, raw1Map As Object, raw2Map As Object
    Dim row1Map As Object, row2Map As Object, strike1Map As Object, strike2Map As Object
    Dim meta1Map As Object, meta2Map As Object
    Dim var1Flag As Object, var2Flag As Object
    Dim onlyLKeys As Object, onlyRKeys As Object, pairedL As Object, pairedR As Object
    Dim r1 As Long, r2 As Long, s1 As Long, s2 As Long, i As Long
    Dim key As String, rawTxt As String, metaTxt As String, bestRKey As String, riskReason As String, microReason As String
    Dim stFlag As Boolean
    Dim lNonEmpty As Long, rNonEmpty As Long
    Dim exactMatchL As Long, microMatchL As Long, onlyLeftCells As Long, onlyRightCells As Long
    Dim freqDiffL As Long, freqDiffR As Long, fuzzyPairCnt As Long, highRiskPairCnt As Long
    Dim exactMatchR As Long, microMatchR As Long
    Dim strictMode As Boolean, skipHeader As Boolean, makeReport As Boolean
    Dim rptRow As Long, c1Cnt As Long, c2Cnt As Long
    Dim kVar As Variant, rVar As Variant
    Dim sim As Double, bestSim As Double
    Dim passIdx As Long, minThresh As Double
    Dim kpiTxt As String, proofTxt As String
    Dim lAccounted As Long, rAccounted As Long
    Dim col1Let As String, col2Let As String
    
    On Error GoTo ErrHandler
    If Not ResolveTwoSelectedColumns(col1, col2) Then Exit Sub
    Set ws1 = col1.Worksheet
    Set ws2 = col2.Worksheet
    
    If Not AskCompareMode(U("DFM \u4E24\u5217\u4E71\u5E8F\u96F6\u6F0F\u68C0\u5BA1\u8BA1 (v3.27 99.9999%\u96F6\u6F0F\u68C0)"), strictMode, skipHeader) Then Exit Sub
    
    r1 = GetEffectiveLastRow(ws1, col1)
    r2 = GetEffectiveLastRow(ws2, col2)
    s1 = col1.Row + IIf(skipHeader And r1 > col1.Row, 1, 0)
    s2 = col2.Row + IIf(skipHeader And r2 > col2.Row, 1, 0)
    
    makeReport = (MsgBox( _
        U("\u662F\u5426\u540C\u65F6\u751F\u6210\u72EC\u7ACB\u7684\u3010\u4E71\u5E8F\u6BD4\u5BF9\u96F6\u6F0F\u68C0\u5BA1\u8BA1\u8868\u3011\u5DE5\u4F5C\u8868\uFF1F") & vbCrLf & _
        U("\uFF08\u9AD8\u5371\u7F6E\u9876 + \u4E24\u8F6E\u9AD8\u7F6E\u4FE1\u914D\u5BF9 + \u5FAE\u5DEE\u5F02\u4E0E\u540C\u5217\u53D8\u4F53\u5168\u6355\u83B7 + \u8DF3\u8F6C\u8D85\u94FE\u63A5\uFF0C\u63A8\u8350\u9009\u300C\u662F\u300D\uFF09"), _
        vbYesNo + vbQuestion, U("DFM \u5DE5\u5177\u7BB1")) = vbYes)
    
    Set dict1 = CreateObject("Scripting.Dictionary")
    Set dict2 = CreateObject("Scripting.Dictionary")
    Set raw1Map = CreateObject("Scripting.Dictionary")
    Set raw2Map = CreateObject("Scripting.Dictionary")
    Set row1Map = CreateObject("Scripting.Dictionary")
    Set row2Map = CreateObject("Scripting.Dictionary")
    Set strike1Map = CreateObject("Scripting.Dictionary")
    Set strike2Map = CreateObject("Scripting.Dictionary")
    Set meta1Map = CreateObject("Scripting.Dictionary")
    Set meta2Map = CreateObject("Scripting.Dictionary")
    Set var1Flag = CreateObject("Scripting.Dictionary")
    Set var2Flag = CreateObject("Scripting.Dictionary")
    Set onlyLKeys = CreateObject("Scripting.Dictionary")
    Set onlyRKeys = CreateObject("Scripting.Dictionary")
    Set pairedL = CreateObject("Scripting.Dictionary")
    Set pairedR = CreateObject("Scripting.Dictionary")
    
    SaveUndoSnapshot ws1, U("\u4E24\u5217\u4E71\u5E8F\u6BD4\u5BF9")
    Application.ScreenUpdating = False
    
    If r1 >= s1 Then ws1.Range(ws1.Cells(s1, col1.Column), ws1.Cells(r1, col1.Column)).Interior.ColorIndex = xlColorIndexNone
    If r2 >= s2 Then ws2.Range(ws2.Cells(s2, col2.Column), ws2.Cells(r2, col2.Column)).Interior.ColorIndex = xlColorIndexNone
    
    lNonEmpty = 0: rNonEmpty = 0
    For i = s1 To r1
        rawTxt = GetExactCellRaw(ws1.Cells(i, col1.Column), stFlag)
        metaTxt = GetCellMetaSig(ws1.Cells(i, col1.Column))
        key = NormalizeTextKey(rawTxt, strictMode)
        If key <> "" Then
            lNonEmpty = lNonEmpty + 1
            If dict1.Exists(key) Then
                dict1(key) = dict1(key) + 1
                If rawTxt <> CStr(raw1Map(key)) Or stFlag <> CBool(strike1Map(key)) Or metaTxt <> CStr(meta1Map(key)) Then
                    var1Flag(key) = True
                End If
            Else
                dict1(key) = 1: raw1Map(key) = rawTxt: row1Map(key) = i
                strike1Map(key) = stFlag: meta1Map(key) = metaTxt
            End If
        End If
    Next i
    For i = s2 To r2
        rawTxt = GetExactCellRaw(ws2.Cells(i, col2.Column), stFlag)
        metaTxt = GetCellMetaSig(ws2.Cells(i, col2.Column))
        key = NormalizeTextKey(rawTxt, strictMode)
        If key <> "" Then
            rNonEmpty = rNonEmpty + 1
            If dict2.Exists(key) Then
                dict2(key) = dict2(key) + 1
                If rawTxt <> CStr(raw2Map(key)) Or stFlag <> CBool(strike2Map(key)) Or metaTxt <> CStr(meta2Map(key)) Then
                    var2Flag(key) = True
                End If
            Else
                dict2(key) = 1: raw2Map(key) = rawTxt: row2Map(key) = i
                strike2Map(key) = stFlag: meta2Map(key) = metaTxt
            End If
        End If
    Next i
    
    For Each kVar In dict1.Keys
        key = CStr(kVar)
        If Not dict2.Exists(key) Then onlyLKeys(key) = True
    Next kVar
    For Each rVar In dict2.Keys
        key = CStr(rVar)
        If Not dict1.Exists(key) Then onlyRKeys(key) = True
    Next rVar
    
    fuzzyPairCnt = 0: highRiskPairCnt = 0
    If onlyLKeys.Count > 0 And onlyRKeys.Count > 0 And (CDbl(onlyLKeys.Count) * CDbl(onlyRKeys.Count) <= 1000000#) Then
        For passIdx = 1 To 2
            minThresh = IIf(passIdx = 1, 0.85, 0.6)
            For Each kVar In onlyLKeys.Keys
                key = CStr(kVar)
                If Not pairedL.Exists(key) Then
                    bestSim = 0#: bestRKey = ""
                    For Each rVar In onlyRKeys.Keys
                        If Not pairedR.Exists(CStr(rVar)) Then
                            sim = CalcTextSimilarity(key, CStr(rVar))
                            If sim > bestSim Then bestSim = sim: bestRKey = CStr(rVar)
                        End If
                    Next rVar
                    If bestSim >= minThresh And bestRKey <> "" Then
                        riskReason = DetectHighRiskChange(CStr(raw1Map(key)), CStr(raw2Map(bestRKey)), CStr(meta1Map(key)), CStr(meta2Map(bestRKey)))
                        If riskReason <> "" Then highRiskPairCnt = highRiskPairCnt + 1
                        pairedL(key) = bestRKey & "|" & Format$(bestSim * 100, "0") & "|" & riskReason
                        pairedR(bestRKey) = key
                        fuzzyPairCnt = fuzzyPairCnt + 1
                    End If
                End If
            Next kVar
        Next passIdx
    End If
    
    exactMatchL = 0: microMatchL = 0: onlyLeftCells = 0: onlyRightCells = 0: freqDiffL = 0: freqDiffR = 0
    exactMatchR = 0: microMatchR = 0
    
    For i = s1 To r1
        rawTxt = GetExactCellRaw(ws1.Cells(i, col1.Column), stFlag)
        metaTxt = GetCellMetaSig(ws1.Cells(i, col1.Column))
        key = NormalizeTextKey(rawTxt, strictMode)
        If key <> "" Then
            If Not dict2.Exists(key) Then
                onlyLeftCells = onlyLeftCells + 1
                If pairedL.Exists(key) Then
                    If Split(CStr(pairedL(key)), "|")(2) <> "" Then
                        ws1.Cells(i, col1.Column).Interior.Color = C_DIFF_BG
                    Else
                        ws1.Cells(i, col1.Column).Interior.Color = RGB(243, 236, 255)
                    End If
                Else
                    ws1.Cells(i, col1.Column).Interior.Color = C_DIFF_BG
                End If
            ElseIf dict1(key) <> dict2(key) Then
                freqDiffL = freqDiffL + 1
                ws1.Cells(i, col1.Column).Interior.Color = RGB(224, 240, 255)
            ElseIf (rawTxt <> CStr(raw2Map(key))) Or (stFlag <> CBool(strike2Map(key))) Or (metaTxt <> CStr(meta2Map(key))) Or var1Flag.Exists(key) Or var2Flag.Exists(key) Then
                microMatchL = microMatchL + 1
                ws1.Cells(i, col1.Column).Interior.Color = RGB(235, 248, 255)
            Else
                exactMatchL = exactMatchL + 1
            End If
        End If
    Next i
    For i = s2 To r2
        rawTxt = GetExactCellRaw(ws2.Cells(i, col2.Column), stFlag)
        metaTxt = GetCellMetaSig(ws2.Cells(i, col2.Column))
        key = NormalizeTextKey(rawTxt, strictMode)
        If key <> "" Then
            If Not dict1.Exists(key) Then
                onlyRightCells = onlyRightCells + 1
                If pairedR.Exists(key) Then
                    Dim pKeyL As String
                    pKeyL = CStr(pairedR(key))
                    If Split(CStr(pairedL(pKeyL)), "|")(2) <> "" Then
                        ws2.Cells(i, col2.Column).Interior.Color = C_DIFF_BG
                    Else
                        ws2.Cells(i, col2.Column).Interior.Color = RGB(243, 236, 255)
                    End If
                Else
                    ws2.Cells(i, col2.Column).Interior.Color = C_WARN_BG
                End If
            ElseIf dict1(key) <> dict2(key) Then
                freqDiffR = freqDiffR + 1
                ws2.Cells(i, col2.Column).Interior.Color = RGB(224, 240, 255)
            ElseIf (rawTxt <> CStr(raw1Map(key))) Or (stFlag <> CBool(strike1Map(key))) Or (metaTxt <> CStr(meta1Map(key))) Or var1Flag.Exists(key) Or var2Flag.Exists(key) Then
                microMatchR = microMatchR + 1
                ws2.Cells(i, col2.Column).Interior.Color = RGB(235, 248, 255)
            Else
                exactMatchR = exactMatchR + 1
            End If
        End If
    Next i
    
    lAccounted = exactMatchL + microMatchL + freqDiffL + onlyLeftCells
    rAccounted = exactMatchR + microMatchR + freqDiffR + onlyRightCells
    col1Let = Split(ws1.Cells(1, col1.Column).Address(True, False), "$")(0)
    col2Let = Split(ws2.Cells(1, col2.Column).Address(True, False), "$")(0)
    proofTxt = U("  \u3010\u96F6\u6F0F\u68C0\u95ED\u73AF\u6821\u9A8C\u3011 \u5DE6[") & ws1.Name & "]" & col1Let & s1 & ":" & col1Let & r1 & U(" \u6838\u5BF9=") & lAccounted & "/" & lNonEmpty & _
               U("  |  \u53F3[") & ws2.Name & "]" & col2Let & s2 & ":" & col2Let & r2 & U(" \u6838\u5BF9=") & rAccounted & "/" & rNonEmpty & _
               IIf(lAccounted = lNonEmpty And rAccounted = rNonEmpty, U("  |  100%\u95ED\u73AF\u5E73\u8861(\u6F0F\u68C0=0)"), U("  |  \u8B66\u544A:\u5B58\u5728\u5DEE\u989D")) & _
               "  |  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    
    If makeReport Then
        Set rptWs = CreateUniqueSheet(ActiveWorkbook, U("\u4E71\u5E8F\u5BA1\u8BA1\u5DEE\u5F02\u8868"))
        rptWs.Range("A5:I5").Value = Array(U("\u98CE\u9669\u5206\u7EA7"), U("\u5DE6\u5217\u5185\u5BB9(\u65E7\u7248)"), U("\u53F3\u5217\u5185\u5BB9(\u65B0\u7248)"), U("\u5DE6\u6B21"), U("\u53F3\u6B21"), U("\u5DE6\u884C(\u8DF3\u8F6C)"), U("\u53F3\u884C(\u8DF3\u8F6C)"), U("\u98CE\u9669/\u5DEE\u5F02\u8BF4\u660E"), U("\u590D\u6838\u786E\u8BA4"))
        With rptWs.Range("A5:I5")
            .Font.Name = FONT_MAIN: .Font.Size = 10: .Font.Bold = True
            .Font.Color = RGB(255, 255, 255): .Interior.Color = C_NAVY
            .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        End With
        rptWs.Rows(5).RowHeight = 24
        rptRow = 6
        
        Dim pInfo As Variant, matchedR As String, pctStr As String, pRisk As String
        For Each kVar In pairedL.Keys
            key = CStr(kVar)
            pInfo = Split(CStr(pairedL(key)), "|")
            matchedR = CStr(pInfo(0)): pctStr = CStr(pInfo(1)): pRisk = CStr(pInfo(2))
            If pRisk <> "" Then
                rptWs.Cells(rptRow, 1).Value = U("\u9AD8\u5371\u4FEE\u6539(") & pctStr & "%)"
                rptWs.Cells(rptRow, 2).Value = raw1Map(key)
                rptWs.Cells(rptRow, 3).Value = raw2Map(matchedR)
                rptWs.Cells(rptRow, 4).Value = CLng(dict1(key))
                rptWs.Cells(rptRow, 5).Value = CLng(dict2(matchedR))
                AddCellJumpLink rptWs, rptRow, 6, ws1, CLng(row1Map(key)), col1.Column
                AddCellJumpLink rptWs, rptRow, 7, ws2, CLng(row2Map(matchedR)), col2.Column
                rptWs.Cells(rptRow, 8).Value = pRisk
                rptWs.Cells(rptRow, 9).Value = U("\u5F85\u590D\u6838")
                rptWs.Cells(rptRow, 1).Interior.Color = C_DIFF_TXT: rptWs.Cells(rptRow, 1).Font.Color = RGB(255, 255, 255): rptWs.Cells(rptRow, 1).Font.Bold = True
                HighlightInlineDiffPair rptWs.Cells(rptRow, 2), rptWs.Cells(rptRow, 3), strictMode, True
                rptRow = rptRow + 1
            End If
        Next kVar
        
        For Each kVar In pairedL.Keys
            key = CStr(kVar)
            pInfo = Split(CStr(pairedL(key)), "|")
            matchedR = CStr(pInfo(0)): pctStr = CStr(pInfo(1)): pRisk = CStr(pInfo(2))
            If pRisk = "" Then
                rptWs.Cells(rptRow, 1).Value = U("\u7591\u4F3C\u4FEE\u6539(") & pctStr & "%)"
                rptWs.Cells(rptRow, 2).Value = raw1Map(key)
                rptWs.Cells(rptRow, 3).Value = raw2Map(matchedR)
                rptWs.Cells(rptRow, 4).Value = CLng(dict1(key))
                rptWs.Cells(rptRow, 5).Value = CLng(dict2(matchedR))
                AddCellJumpLink rptWs, rptRow, 6, ws1, CLng(row1Map(key)), col1.Column
                AddCellJumpLink rptWs, rptRow, 7, ws2, CLng(row2Map(matchedR)), col2.Column
                rptWs.Cells(rptRow, 8).Value = U("\u6587\u5B57\u8868\u8FF0\u53D8\u66F4(\u76F8\u4F3C\u5EA6") & pctStr & "%)"
                rptWs.Cells(rptRow, 9).Value = U("\u5F85\u590D\u6838")
                rptWs.Cells(rptRow, 1).Interior.Color = RGB(245, 240, 255): rptWs.Cells(rptRow, 1).Font.Color = RGB(137, 68, 171): rptWs.Cells(rptRow, 1).Font.Bold = True
                HighlightInlineDiffPair rptWs.Cells(rptRow, 2), rptWs.Cells(rptRow, 3), strictMode, False
                rptRow = rptRow + 1
            End If
        Next kVar
        
        For Each kVar In dict1.Keys
            key = CStr(kVar)
            If dict2.Exists(key) Then
                c1Cnt = CLng(dict1(key)): c2Cnt = CLng(dict2(key))
                If c1Cnt <> c2Cnt Then
                    rptWs.Cells(rptRow, 1).Value = U("\u9891\u6B21\u4E0D\u4E00\u81F4")
                    rptWs.Cells(rptRow, 2).Value = raw1Map(key)
                    rptWs.Cells(rptRow, 3).Value = raw2Map(key)
                    rptWs.Cells(rptRow, 4).Value = c1Cnt
                    rptWs.Cells(rptRow, 5).Value = c2Cnt
                    AddCellJumpLink rptWs, rptRow, 6, ws1, CLng(row1Map(key)), col1.Column
                    AddCellJumpLink rptWs, rptRow, 7, ws2, CLng(row2Map(key)), col2.Column
                    rptWs.Cells(rptRow, 8).Value = U("\u91CD\u590D\u6B21\u6570\u5DEE\u503C\uFF1A") & (c2Cnt - c1Cnt)
                    rptWs.Cells(rptRow, 9).Value = U("\u5F85\u590D\u6838")
                    rptWs.Cells(rptRow, 1).Interior.Color = RGB(232, 243, 255): rptWs.Cells(rptRow, 1).Font.Color = C_TECH_BLUE: rptWs.Cells(rptRow, 1).Font.Bold = True
                    rptRow = rptRow + 1
                End If
            End If
        Next kVar
        
        For Each kVar In onlyLKeys.Keys
            key = CStr(kVar)
            If Not pairedL.Exists(key) Then
                rptWs.Cells(rptRow, 1).Value = U("\u4EC5\u5DE6\u5217\u6709(\u5220\u51CF)")
                rptWs.Cells(rptRow, 2).Value = raw1Map(key)
                rptWs.Cells(rptRow, 3).Value = ""
                rptWs.Cells(rptRow, 4).Value = CLng(dict1(key))
                rptWs.Cells(rptRow, 5).Value = 0
                AddCellJumpLink rptWs, rptRow, 6, ws1, CLng(row1Map(key)), col1.Column
                rptWs.Cells(rptRow, 7).Value = "-"
                rptWs.Cells(rptRow, 8).Value = U("\u53F3\u5217\u672A\u627E\u5230\u5339\u914D\u9879") & IIf(CBool(strike1Map(key)), U(" [\u542B\u5220\u9664\u7EBF]"), "")
                rptWs.Cells(rptRow, 9).Value = U("\u5F85\u590D\u6838")
                rptWs.Cells(rptRow, 1).Interior.Color = C_DIFF_BG: rptWs.Cells(rptRow, 1).Font.Color = C_DIFF_TXT: rptWs.Cells(rptRow, 1).Font.Bold = True
                rptWs.Cells(rptRow, 2).Interior.Color = RGB(255, 243, 243)
                rptRow = rptRow + 1
            End If
        Next kVar
        
        For Each rVar In onlyRKeys.Keys
            key = CStr(rVar)
            If Not pairedR.Exists(key) Then
                rptWs.Cells(rptRow, 1).Value = U("\u4EC5\u53F3\u5217\u6709(\u65B0\u589E)")
                rptWs.Cells(rptRow, 2).Value = ""
                rptWs.Cells(rptRow, 3).Value = raw2Map(key)
                rptWs.Cells(rptRow, 4).Value = 0
                rptWs.Cells(rptRow, 5).Value = CLng(dict2(key))
                rptWs.Cells(rptRow, 6).Value = "-"
                AddCellJumpLink rptWs, rptRow, 7, ws2, CLng(row2Map(key)), col2.Column
                rptWs.Cells(rptRow, 8).Value = U("\u5DE6\u5217\u672A\u627E\u5230\u5339\u914D\u9879") & IIf(CBool(strike2Map(key)), U(" [\u542B\u5220\u9664\u7EBF]"), "")
                rptWs.Cells(rptRow, 9).Value = U("\u5F85\u590D\u6838")
                rptWs.Cells(rptRow, 1).Interior.Color = C_WARN_BG: rptWs.Cells(rptRow, 1).Font.Color = C_WARN_TXT: rptWs.Cells(rptRow, 1).Font.Bold = True
                rptWs.Cells(rptRow, 3).Interior.Color = RGB(255, 250, 235)
                rptRow = rptRow + 1
            End If
        Next rVar
        
        For Each kVar In dict1.Keys
            key = CStr(kVar)
            If dict2.Exists(key) Then
                If CLng(dict1(key)) = CLng(dict2(key)) Then
                    If (CStr(raw1Map(key)) <> CStr(raw2Map(key))) Or (CBool(strike1Map(key)) <> CBool(strike2Map(key))) Or (CStr(meta1Map(key)) <> CStr(meta2Map(key))) Or var1Flag.Exists(key) Or var2Flag.Exists(key) Then
                        microReason = ClassifyMicroDiff(CStr(raw1Map(key)), CStr(raw2Map(key)), CBool(strike1Map(key)), CBool(strike2Map(key)), CStr(meta1Map(key)), CStr(meta2Map(key)))
                        If var1Flag.Exists(key) Or var2Flag.Exists(key) Then microReason = microReason & U(" [\u540C\u5217\u91CD\u590D\u9879\u542B\u5FAE\u53D8\u4F53]")
                        rptWs.Cells(rptRow, 1).Value = U("\u5FAE\u5DEE\u5F02\u00B7\u9700\u590D\u6838")
                        rptWs.Cells(rptRow, 2).Value = raw1Map(key)
                        rptWs.Cells(rptRow, 3).Value = raw2Map(key)
                        rptWs.Cells(rptRow, 4).Value = CLng(dict1(key))
                        rptWs.Cells(rptRow, 5).Value = CLng(dict2(key))
                        AddCellJumpLink rptWs, rptRow, 6, ws1, CLng(row1Map(key)), col1.Column
                        AddCellJumpLink rptWs, rptRow, 7, ws2, CLng(row2Map(key)), col2.Column
                        rptWs.Cells(rptRow, 8).Value = microReason
                        rptWs.Cells(rptRow, 9).Value = U("\u5F85\u590D\u6838")
                        rptWs.Cells(rptRow, 1).Interior.Color = RGB(235, 248, 255): rptWs.Cells(rptRow, 1).Font.Color = C_TECH_BLUE: rptWs.Cells(rptRow, 1).Font.Bold = True
                        HighlightInlineDiffPair rptWs.Cells(rptRow, 2), rptWs.Cells(rptRow, 3), True, False
                        rptRow = rptRow + 1
                    End If
                End If
            End If
        Next kVar
        
        kpiTxt = U("  \u5B57\u8282+\u683C\u5F0F\u4E00\u81F4\uFF1A") & exactMatchL & U("\u683C  |  \u9AD8\u5371\u4FEE\u6539(\u7F6E\u9876)\uFF1A") & highRiskPairCnt & _
                 U("\u7EC4  |  \u666E\u901A\u4FEE\u6539\uFF1A") & (fuzzyPairCnt - highRiskPairCnt) & U("\u7EC4  |  \u7EAF\u5220\u51CF\uFF1A") & (onlyLKeys.Count - fuzzyPairCnt) & _
                 U("  |  \u7EAF\u65B0\u589E\uFF1A") & (onlyRKeys.Count - fuzzyPairCnt) & U("  |  \u5FAE\u5DEE\u5F02(\u542B\u5E01\u79CD/\u6279\u6CE8)\uFF1A") & microMatchL
        RenderDiffReportBanner rptWs, U("\u4E71\u5E8F\u6BD4\u5BF9\u96F6\u6F0F\u68C0\u5BA1\u8BA1\u8868\uFF08") & ws1.Name & " vs " & ws2.Name & U("\uFF09"), kpiTxt, proofTxt, 9
        
        If rptRow = 6 Then
            rptWs.Cells(6, 1).Value = U("\u4E24\u5217 100% \u5B57\u8282\u7EA7+\u683C\u5F0F\u7EA7+\u9891\u6B21\u5B8C\u5168\u4E00\u81F4\uFF0C\u65E0\u4EFB\u4F55\u5DEE\u5F02\u6216\u5FAE\u5DEE\u5F02\uFF01")
            rptWs.Range("A6:I6").Merge
            rptWs.Cells(6, 1).Font.Color = RGB(52, 199, 89): rptWs.Cells(6, 1).Font.Bold = True
        Else
            rptWs.Range("A6:A" & (rptRow - 1)).Font.Name = FONT_MAIN: rptWs.Range("A6:A" & (rptRow - 1)).Font.Size = 9.5
            rptWs.Range("D6:I" & (rptRow - 1)).Font.Name = FONT_MAIN: rptWs.Range("D6:I" & (rptRow - 1)).Font.Size = 9.5
            rptWs.Range("A6:A" & (rptRow - 1)).HorizontalAlignment = xlCenter
            rptWs.Range("D6:G" & (rptRow - 1)).HorizontalAlignment = xlCenter
            rptWs.Range("I6:I" & (rptRow - 1)).HorizontalAlignment = xlCenter
            rptWs.Range("A6:I" & (rptRow - 1)).VerticalAlignment = xlCenter
            rptWs.Range("B6:C" & (rptRow - 1)).WrapText = True
            AddReviewDropdown rptWs.Range("I6:I" & (rptRow - 1))
            ApplyAppleExcelBorders rptWs.Range("A5:I" & (rptRow - 1)), True
            rptWs.Range("A5:I" & (rptRow - 1)).AutoFilter
        End If
        rptWs.Columns("A").ColumnWidth = 17
        rptWs.Columns("B:C").ColumnWidth = 40
        rptWs.Columns("D:G").ColumnWidth = 9
        rptWs.Columns("H").ColumnWidth = 28
        rptWs.Columns("I").ColumnWidth = 13
        If rptRow > 6 Then rptWs.Rows("6:" & (rptRow - 1)).AutoFit
        rptWs.Activate
        rptWs.Cells(6, 1).Select
        ActiveWindow.FreezePanes = True
    End If
    
    Application.ScreenUpdating = True
    MsgBox U("\u4E24\u5217\u4E71\u5E8F\u96F6\u6F0F\u68C0\u5BA1\u8BA1\u5B8C\u6210\uFF01") & vbCrLf & _
           U("  - \u5B57\u8282+\u683C\u5F0F\u5B8C\u5168\u5339\u914D\uFF1A") & exactMatchL & U(" \u683C") & vbCrLf & _
           U("  - \u9AD8\u5371\u4FEE\u6539\uFF08\u6570\u5B57/\u5355\u4F4D/\u5426\u5B9A\u8BCD/\u5E01\u79CD\uFF09\uFF1A") & highRiskPairCnt & U(" \u7EC4") & vbCrLf & _
           U("  - \u666E\u901A\u7591\u4F3C\u4FEE\u6539\uFF08\u7D2B\u5E95\u914D\u5BF9\uFF09\uFF1A") & (fuzzyPairCnt - highRiskPairCnt) & U(" \u7EC4") & vbCrLf & _
           U("  - \u7EAF\u5220\u51CF\uFF08\u7EA2\u5E95\uFF09\uFF1A") & (onlyLKeys.Count - fuzzyPairCnt) & U(" \u9879") & vbCrLf & _
           U("  - \u7EAF\u65B0\u589E\uFF08\u9EC4\u5E95\uFF09\uFF1A") & (onlyRKeys.Count - fuzzyPairCnt) & U(" \u9879") & vbCrLf & _
           U("  - \u9891\u6B21\u4E0D\u4E00\u81F4\uFF08\u84DD\u5E95\uFF09\uFF1A\u5DE6 ") & freqDiffL & U(" / \u53F3 ") & freqDiffR & vbCrLf & _
           U("  - \u5FAE\u5DEE\u5F02(\u5927\u5C0F\u5199/\u5E01\u79CD/\u6279\u6CE8/\u9690\u5F62\u7B26)\uFF1A") & microMatchL & U(" \u683C") & vbCrLf & _
           U("  - \u6570\u5B66\u95ED\u73AF\u6821\u9A8C\uFF1A\u5DE6") & lAccounted & "/" & lNonEmpty & U(" \u00B7 \u53F3") & rAccounted & "/" & rNonEmpty & _
           IIf(lAccounted = lNonEmpty And rAccounted = rNonEmpty, U(" (100% \u96F6\u6F0F\u68C0)"), U(" (\u5F02\u5E38)")), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u4E71\u5E8F\u6BD4\u5BF9\u6267\u884C\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_CheckAndBlockDuplicates()
    Dim rng As Range, cell As Range
    Dim dict As Object
    Dim key As String, colLetter As String
    Dim dupCnt As Long
    Dim addRule As Boolean
    
    On Error GoTo ErrHandler
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set rng = Intersect(Selection, ActiveSheet.UsedRange)
    If rng Is Nothing Then Set rng = Selection
    
    Set dict = CreateObject("Scripting.Dictionary")
    SaveUndoSnapshot ActiveSheet, U("\u67E5\u91CD\u9632\u91CD")
    Application.ScreenUpdating = False
    
    rng.Interior.ColorIndex = xlColorIndexNone
    rng.Font.ColorIndex = xlColorIndexAutomatic
    rng.Font.Bold = False
    rng.Font.Underline = xlUnderlineStyleNone
    
    For Each cell In rng
        key = NormalizeCompareKey(cell, False)
        If key <> "" Then
            If dict.Exists(key) Then dict(key) = dict(key) + 1 Else dict(key) = 1
        End If
    Next cell
    
    dupCnt = 0
    For Each cell In rng
        key = NormalizeCompareKey(cell, False)
        If key <> "" Then
            If dict(key) > 1 Then
                dupCnt = dupCnt + 1
                cell.Interior.Color = C_DIFF_BG
                cell.Font.Color = C_DIFF_TXT
                cell.Font.Bold = True
            End If
        End If
    Next cell
    Application.ScreenUpdating = True
    
    addRule = (MsgBox(U("\u5DF2\u6807\u7EA2\u91CD\u590D\u5355\u5143\u683C ") & dupCnt & U(" \u4E2A\u3002") & vbCrLf & _
                      U("\u662F\u5426\u540C\u65F6\u4E3A\u9009\u4E2D\u533A\u57DF\u5F00\u542F\u3010\u7981\u6B62\u5F55\u5165\u91CD\u590D\u9879\u3011\u6821\u9A8C\uFF1F"), vbYesNo + vbQuestion, U("DFM \u5DE5\u5177\u7BB1")) = vbYes)
    If addRule Then
        colLetter = Split(rng.Cells(1, 1).Address(True, False), "$")(0)
        On Error Resume Next
        rng.Validation.Delete
        rng.Validation.Add Type:=xlValidateCustom, AlertStyle:=xlValidAlertStop, _
            Formula1:="=COUNTIF($" & colLetter & ":$" & colLetter & "," & colLetter & rng.Row & ")=1"
        rng.Validation.ErrorTitle = U("DFM \u5DE5\u5177\u7BB1\u9632\u91CD\u63D0\u9192")
        rng.Validation.ErrorMessage = U("\u8BE5\u5217\u5DF2\u5B58\u5728\u76F8\u540C\u5185\u5BB9\uFF0C\u7981\u6B62\u91CD\u590D\u5F55\u5165\uFF01")
        On Error GoTo ErrHandler
        MsgBox U("\u5DF2\u5F00\u542F\u3010\u62D2\u7EDD\u5F55\u5165\u91CD\u590D\u9879\u3011\u6570\u636E\u6821\u9A8C\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    End If
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u67E5\u91CD\u4E0E\u9632\u91CD\u6267\u884C\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_ClearCompareHighlight()
    Dim rng As Range
    On Error GoTo ErrHandler
    If TypeName(Selection) <> "Range" Then Exit Sub
    If Selection.Cells.CountLarge = 1 Then
        Set rng = ActiveSheet.UsedRange
    Else
        Set rng = Selection
    End If
    SaveUndoSnapshot ActiveSheet, U("\u6E05\u9664\u9AD8\u4EAE")
    Application.ScreenUpdating = False
    rng.Interior.ColorIndex = xlColorIndexNone
    Application.ScreenUpdating = True
    MsgBox U("\u5DF2\u6E05\u9664\u9009\u4E2D\u533A\u57DF\u7684\u6BD4\u5BF9\u9AD8\u4EAE\u5E95\u8272\u4E0E\u8B66\u793A\u6587\u5B57\u989C\u8272\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u6E05\u9664\u9AD8\u4EAE\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

' ============================================================================
' 2. / / / ()
' ============================================================================
Public Sub Excel_EmbedPicsToCells()
    Dim ws As Worksheet
    Dim shp As Shape, sr As ShapeRange
    Dim tgt As Range
    Dim cnt As Long
    Dim onlySelected As Boolean
    
    On Error GoTo ErrHandler
    Set ws = ActiveSheet
    onlySelected = False
    On Error Resume Next
    If TypeName(Selection) = "Picture" Then
        Set sr = ws.Shapes.Range(Array(Selection.Name))
        onlySelected = True
    Else
        Set sr = Selection.ShapeRange
        If Not sr Is Nothing Then
            If sr.Count >= 1 Then onlySelected = True
        End If
    End If
    On Error GoTo ErrHandler
    
    SaveUndoSnapshot ActiveSheet, U("\u56FE\u5165\u5355\u5143\u683C")
    Application.ScreenUpdating = False
    cnt = 0
    If onlySelected And Not sr Is Nothing Then
        For Each shp In sr
            If shp.Type = msoPicture Or shp.Type = msoLinkedPicture Then
                Set tgt = shp.TopLeftCell
                If tgt.MergeCells Then Set tgt = tgt.MergeArea
                FitPictureIntoCell shp, tgt, PIC_MARGIN
                cnt = cnt + 1
            End If
        Next shp
    Else
        For Each shp In ws.Shapes
            If shp.Type = msoPicture Or shp.Type = msoLinkedPicture Then
                Set tgt = shp.TopLeftCell
                If tgt.MergeCells Then Set tgt = tgt.MergeArea
                FitPictureIntoCell shp, tgt, PIC_MARGIN
                cnt = cnt + 1
            End If
        Next shp
    End If
    Application.ScreenUpdating = True
    MsgBox U("\u5DF2\u5C06 ") & cnt & U(" \u5F20\u56FE\u7247\u96F6\u8FB9\u8DDD\u5B8C\u5168\u5D4C\u5165\u5355\u5143\u683C\uFF0C\u5E76\u9501\u5B9A\u300C\u5927\u5C0F\u548C\u4F4D\u7F6E\u968F\u5355\u5143\u683C\u800C\u53D8\u300D(xlMoveAndSize)\uFF01") & vbCrLf & _
           U("\u73B0\u5728\u624B\u52A8\u62C9\u9AD8\u884C\u9AD8\u6216\u62C9\u5BBD\u5217\u5BBD\uFF0C\u56FE\u7247\u5C06 100% \u540C\u6B65\u8D34\u5408\u53D8\u5316\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u56FE\u7247\u5D4C\u5165\u5355\u5143\u683C\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Sub FitPictureIntoCell(ByRef shp As Shape, ByRef cell As Range, ByVal margin As Double)
    Dim availW As Double, availH As Double
    Dim ratioW As Double, ratioH As Double, ratio As Double
    
    availW = cell.Width - margin * 2#
    availH = cell.Height - margin * 2#
    If availW < 4# Then availW = 4#
    If availH < 4# Then availH = 4#
    
    If PIC_FILL_CELL Then
        ' 100%
        shp.LockAspectRatio = msoFalse
        shp.Left = cell.Left + margin
        shp.Top = cell.Top + margin
        shp.Width = availW
        shp.Height = availH
    Else
        shp.LockAspectRatio = msoTrue
        ratioW = availW / shp.Width
        ratioH = availH / shp.Height
        ratio = IIf(ratioW < ratioH, ratioW, ratioH)
        shp.Width = shp.Width * ratio
        shp.Left = cell.Left + (cell.Width - shp.Width) / 2#
        shp.Top = cell.Top + (cell.Height - shp.Height) / 2#
    End If
    ' xlMoveAndSize (1) =
    shp.Placement = xlMoveAndSize
End Sub

Public Sub Excel_BatchInsertPicsFromFolder()
    Dim fd As Object
    Dim folderPath As String, picPath As String, baseName As String
    Dim rng As Range, cell As Range, dstCell As Range
    Dim shp As Shape
    Dim exts As Variant, extIdx As Long
    Dim insCnt As Long
    
    On Error GoTo ErrHandler
    If TypeName(Selection) <> "Range" Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u5305\u542B\u56FE\u7247\u540D\u79F0/\u6599\u53F7\u7684\u5355\u5143\u683C\u533A\u57DF\uFF08\u56FE\u7247\u5C06\u81EA\u52A8\u63D2\u5165\u53F3\u4FA7\u76F8\u90BB\u5355\u5143\u683C\uFF09\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    Set fd = Application.FileDialog(4)
    fd.Title = U("\u8BF7\u9009\u62E9\u5B58\u653E\u56FE\u7247\u7684\u6587\u4EF6\u5939")
    If fd.Show <> -1 Then Exit Sub
    folderPath = fd.SelectedItems(1)
    If Right(folderPath, 1) <> "\" Then folderPath = folderPath & "\"
    
    Set rng = Intersect(Selection, ActiveSheet.UsedRange)
    If rng Is Nothing Then Set rng = Selection
    exts = Array(".png", ".jpg", ".jpeg", ".bmp")
    
    SaveUndoSnapshot ActiveSheet, U("\u6279\u91CF\u63D2\u56FE")
    Application.ScreenUpdating = False
    insCnt = 0
    For Each cell In rng
        baseName = Trim(CStr(cell.Text))
        If baseName <> "" Then
            picPath = ""
            For extIdx = 0 To UBound(exts)
                If Dir(folderPath & baseName & exts(extIdx)) <> "" Then
                    picPath = folderPath & baseName & exts(extIdx)
                    Exit For
                End If
            Next extIdx
            If picPath <> "" Then
                Set dstCell = cell.Offset(0, 1)
                If dstCell.MergeCells Then Set dstCell = dstCell.MergeArea
                Set shp = ActiveSheet.Shapes.AddPicture(picPath, msoFalse, msoTrue, dstCell.Left, dstCell.Top, -1, -1)
                FitPictureIntoCell shp, dstCell, PIC_MARGIN
                insCnt = insCnt + 1
            End If
        End If
    Next cell
    Application.ScreenUpdating = True
    MsgBox U("\u6279\u91CF\u63D2\u56FE\u5B8C\u6210\uFF01\u5171\u6210\u529F\u5339\u914D\u5E76\u94FA\u6EE1\u5D4C\u5165 ") & insCnt & U(" \u5F20\u56FE\u7247\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u6279\u91CF\u63D2\u56FE\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub


Public Sub Excel_BatchImportPicGrid()
    Dim ws As Worksheet
    Dim fd As FileDialog
    Dim fCount As Long, i As Long
    Dim files() As String
    Dim defGrid As String, ans As String
    Dim rows As Long, cols As Long, actualRows As Long
    Dim lastRowCenter As Boolean
    Dim fx As Double, fy As Double, fw As Double, fh As Double
    Dim gapX As Double, gapY As Double, cellW As Double, cellH As Double
    Dim lastRowIdx As Long, itemsInLastRow As Long
    Dim r As Long, c As Long, rowW As Double, rowOffsetX As Double
    Dim cellLeft As Double, cellTop As Double
    Dim frameBox As Shape, picShp As Shape, grp As Shape
    Dim allNames() As String
    Dim seqTag As String
    
    On Error GoTo ErrHandler
    If ActiveSheet Is Nothing Or TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set ws = ActiveSheet
    
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = U("\u9009\u62E9\u8981\u6279\u91CF\u5BFC\u5165\u7684\u56FE\u7247\uFF08\u53EF\u591A\u9009\uFF0C\u4E25\u683C\u7B49\u9AD8\u7B49\u5BBD\u6392\u7248\uFF09")
        .AllowMultiSelect = True
        .Filters.Clear
        .Filters.Add U("\u56FE\u7247\u6587\u4EF6"), "*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.tif;*.tiff;*.webp"
        If .Show <> -1 Then Exit Sub
        fCount = .SelectedItems.Count
        If fCount = 0 Then Exit Sub
        ReDim files(1 To fCount)
        For i = 1 To fCount
            files(i) = .SelectedItems(i)
        Next i
    End With
    
    defGrid = ExcelSuggestGridSpec(fCount)
    ans = InputBox( _
        U("\u5DF2\u9009\u62E9 ") & fCount & U(" \u5F20\u56FE\u7247\uFF0C\u8BF7\u8F93\u5165\u6392\u7248\u77E9\u9635\uFF08\u884Cx\u5217\uFF0C\u5982 1x1 / 2x2 / 2x3 / 3x3\uFF09\uFF1A") & vbCrLf & _
        U("\u00B7 \u9ED8\u8BA4\u6A21\u5F0FA\uFF1A\u672B\u884C\u4E0D\u6EE1\u683C\u65F6\u5DE6\u5BF9\u9F50\uFF08\u76F4\u63A5\u56DE\u8F66\uFF09") & vbCrLf & _
        U("\u00B7 \u6A21\u5F0FB\uFF1A\u5728\u672B\u5C3E\u52A0 C \u6216 B \u5373\u53EF\u672B\u884C\u5C45\u4E2D\uFF08\u5982 2x3C\uFF09") & vbCrLf & _
        U("\u00B7 \u63D0\u793A\uFF1A\u63D0\u524D\u6846\u9009\u5355\u5143\u683C\u533A\u57DF\u53EF\u6309\u9009\u533A\u5B9A\u754C\uFF0C\u5355\u683C\u6216\u6574\u5217\u5219\u6309\u6807\u51C6\u753B\u5E45\u6392\u5E03"), _
        U("DFM Excel \u6279\u91CF\u5BFC\u56FE\u6392\u7248 (v3.29)"), defGrid)
    If Trim(ans) = "" Then Exit Sub
    If Not ExcelParseGridSpec(ans, rows, cols, lastRowCenter) Then
        MsgBox U("\u683C\u5F0F\u65E0\u6548\uFF0C\u8BF7\u8F93\u5165\u5982 2x2\u30012x3 \u6216 2x3C\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    If TypeName(Selection) = "Range" Then
        fx = Selection.Left
        fy = Selection.Top
        If Selection.Cells.CountLarge > 1 And Selection.Width >= 80# And Selection.Height >= 60# _
           And Selection.Width <= 1800# And Selection.Height <= 1200# Then
            fw = Selection.Width
            fh = Selection.Height
        Else
            fw = 520#
            fh = 340#
        End If
    Else
        fx = 30#: fy = 30#: fw = 520#: fh = 340#
    End If
    
    actualRows = Int((fCount + cols - 1) / cols)
    If actualRows > rows Then rows = actualRows
    gapX = IIf(fw < 220#, 6#, 10#)
    gapY = IIf(fh < 160#, 6#, 10#)
    cellW = (fw - (cols - 1) * gapX) / cols
    cellH = (fh - (rows - 1) * gapY) / rows
    If cellW < 24# Then cellW = 24#
    If cellH < 24# Then cellH = 24#
    
    SaveUndoSnapshot ws, U("\u6279\u91CF\u5BFC\u56FE\u6392\u7248")
    Application.ScreenUpdating = False
    
    seqTag = Format(Timer * 100, "0")
    Set frameBox = ws.Shapes.AddShape(msoShapeRectangle, fx, fy, fw, fh)
    With frameBox
        .Name = "DFM_ExlPicFrame_" & seqTag
        .Fill.Visible = msoTrue
        .Fill.Solid
        .Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Fill.Transparency = 1#
        .Line.Visible = msoFalse
        .Shadow.Visible = msoFalse
    End With
    
    ReDim allNames(1 To fCount + 1)
    allNames(1) = frameBox.Name
    lastRowIdx = Int((fCount - 1) / cols)
    itemsInLastRow = fCount - lastRowIdx * cols
    
    For i = 1 To fCount
        r = Int((i - 1) / cols)
        c = (i - 1) Mod cols
        If lastRowCenter And r = lastRowIdx And itemsInLastRow < cols Then
            rowW = itemsInLastRow * cellW + (itemsInLastRow - 1) * gapX
            rowOffsetX = (fw - rowW) / 2#
        Else
            rowOffsetX = 0#
        End If
        cellLeft = fx + rowOffsetX + c * (cellW + gapX)
        cellTop = fy + r * (cellH + gapY)
        
        Set picShp = ws.Shapes.AddPicture(files(i), msoFalse, msoTrue, cellLeft, cellTop, -1, -1)
        With picShp
            .Name = "DFM_ExlPic_" & i & "_" & seqTag
            .LockAspectRatio = msoFalse
            .Width = cellW
            .Height = cellH
            .Left = cellLeft
            .Top = cellTop
            .Line.Visible = msoFalse
            .Shadow.Visible = msoFalse
            .Placement = xlMoveAndSize
        End With
        allNames(i + 1) = picShp.Name
    Next i
    
    Set grp = ws.Shapes.Range(allNames).Group
    grp.Name = "DFM_ExcelPicGrid_" & seqTag
    grp.Placement = xlMoveAndSize
    grp.Select
    
    Application.ScreenUpdating = True
    RegisterUndoAction
    MsgBox U("\u5DF2\u5B8C\u6210 ") & fCount & U(" \u5F20\u56FE\u7247\u7684 ") & rows & "x" & cols & U(" \u4E25\u683C\u7B49\u9AD8\u7B49\u5BBD\u6392\u7248\uFF08\u65E0\u6846\u7EBF\u9634\u5F71\uFF0C\u5DF2\u7EC4\u5408\u53EF\u6574\u4F53\u62D6\u62FD\u7F29\u653E\uFF09\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u6279\u91CF\u5BFC\u56FE\u6392\u7248\u5F02\u5E38: ") & Err.Description & vbCrLf & _
           U("\u63D0\u793A\uFF1A\u82E5\u4F7F\u7528 Office 2013\uFF0C\u8BF7\u907F\u514D\u9009\u62E9 .webp \u683C\u5F0F\uFF0C\u5EFA\u8BAE\u4F7F\u7528 PNG / JPG / BMP\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Function ExcelSuggestGridSpec(ByVal n As Long) As String
    If n <= 1 Then
        ExcelSuggestGridSpec = "1x1"
    ElseIf n = 2 Then
        ExcelSuggestGridSpec = "1x2"
    ElseIf n = 3 Then
        ExcelSuggestGridSpec = "1x3"
    ElseIf n = 4 Then
        ExcelSuggestGridSpec = "2x2"
    ElseIf n <= 6 Then
        ExcelSuggestGridSpec = "2x3"
    Else
        ExcelSuggestGridSpec = "3x3"
    End If
End Function

Private Function ExcelParseGridSpec(ByVal s As String, ByRef outRows As Long, ByRef outCols As Long, ByRef outCenterLast As Boolean) As Boolean
    Dim clean As String, parts As Variant
    clean = UCase(Trim(s))
    outCenterLast = False
    If Right(clean, 1) = "C" Or Right(clean, 1) = "B" Then
        outCenterLast = True
        clean = Trim(Left(clean, Len(clean) - 1))
    ElseIf Right(clean, 1) = "A" Then
        outCenterLast = False
        clean = Trim(Left(clean, Len(clean) - 1))
    End If
    clean = Replace(clean, "*", "X")
    clean = Replace(clean, U("\uFF0A"), "X")
    clean = Replace(clean, U("\u00D7"), "X")
    clean = Replace(clean, U("\uFF38"), "X")
    clean = Replace(clean, U("\uFF58"), "X")
    clean = Replace(clean, ",", "X")
    clean = Replace(clean, U("\uFF0C"), "X")
    clean = Replace(clean, " ", "X")
    Do While InStr(clean, "XX") > 0
        clean = Replace(clean, "XX", "X")
    Loop
    parts = Split(clean, "X")
    If UBound(parts) = 1 Then
        outRows = CLng(Val(parts(0)))
        outCols = CLng(Val(parts(1)))
    ElseIf UBound(parts) = 0 And Val(parts(0)) > 0 Then
        outRows = 1
        outCols = CLng(Val(parts(0)))
    Else
        ExcelParseGridSpec = False
        Exit Function
    End If
    If outRows < 1 Then outRows = 1
    If outCols < 1 Then outCols = 1
    If outRows > 10 Then outRows = 10
    If outCols > 10 Then outCols = 10
    ExcelParseGridSpec = True
End Function

Public Sub Excel_ExportSelectedPics()
    Dim fd As Object
    Dim outDir As String, fileName As String
    Dim ws As Worksheet
    Dim shp As Shape
    Dim chtObj As ChartObject
    Dim cnt As Long
    
    On Error GoTo ErrHandler
    Set ws = ActiveSheet
    Set fd = Application.FileDialog(4)
    fd.Title = U("\u8BF7\u9009\u62E9\u56FE\u7247\u5BFC\u51FA\u4FDD\u5B58\u76EE\u5F55")
    If fd.Show <> -1 Then Exit Sub
    outDir = fd.SelectedItems(1)
    If Right(outDir, 1) <> "\" Then outDir = outDir & "\"
    
    Application.ScreenUpdating = False
    cnt = 0
    For Each shp In ws.Shapes
        If shp.Type = msoPicture Or shp.Type = msoLinkedPicture Then
            cnt = cnt + 1
            fileName = ""
            If shp.TopLeftCell.Column > 1 Then
                fileName = SanitizeFileName(Trim(CStr(shp.TopLeftCell.Offset(0, -1).Text)))
            End If
            If fileName = "" Then fileName = "Pic_" & Format(cnt, "000") & "_" & Replace(shp.TopLeftCell.Address(False, False), "$", "")
            
            shp.CopyPicture Appearance:=xlScreen, Format:=xlPicture
            Set chtObj = ws.ChartObjects.Add(0, 0, shp.Width + 2, shp.Height + 2)
            chtObj.Activate
            chtObj.Chart.Paste
            chtObj.Chart.Export outDir & fileName & ".png", "PNG"
            chtObj.Delete
        End If
    Next shp
    Application.ScreenUpdating = True
    MsgBox U("\u56FE\u7247\u5BFC\u51FA\u5B8C\u6210\uFF01\u5171\u5BFC\u51FA ") & cnt & U(" \u5F20 PNG \u56FE\u7247\u81F3\uFF1A") & vbCrLf & outDir, vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u5BFC\u51FA\u56FE\u7247\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

' --- 2.4 PNG ---
Public Sub Excel_RemovePicBackground()
    ProcessIDPhotoCore False
End Sub

' --- 2.5 ////RGB + 1/2/2 ---
Public Sub Excel_ReplacePicBackground()
    ProcessIDPhotoCore True
End Sub

Private Sub ProcessIDPhotoCore(ByVal replaceBg As Boolean)
    Dim ws As Worksheet
    Dim srcPath As String, outPath As String, savePath As String
    Dim isTempSrc As Boolean
    Dim insLeft As Double, insTop As Double
    Dim selShp As Shape, dupShp As Shape, newShp As Shape
    Dim chtObj As ChartObject
    Dim fd As FileDialog
    Dim colorChoice As String, sizeChoice As String, tolStr As String
    Dim newR As Long, newG As Long, newB As Long
    Dim isGradBlue As Boolean
    Dim bgTag As String, sizeTag As String
    Dim targetRatio As Double, targetMmW As Double, targetMmH As Double
    Dim tol As Long
    Dim parts() As String
    Dim ok As Boolean
    Dim outDir As String, ts As String
    
    On Error GoTo ErrHandler
    Set ws = ActiveSheet
    isTempSrc = False
    
    ' 1.
    Set selShp = GetSelectedPictureShape()
    If Not selShp Is Nothing Then
        srcPath = Environ("TEMP") & "\dfm_id_src_" & Format(Now, "hhmmss") & ".png"
        insLeft = selShp.Left + selShp.Width + 16
        insTop = selShp.Top
        
        Application.ScreenUpdating = False
        Set dupShp = selShp.Duplicate
        dupShp.ScaleHeight 1#, msoTrue
        dupShp.ScaleWidth 1#, msoTrue
        Set chtObj = ws.ChartObjects.Add(0, 0, dupShp.Width, dupShp.Height)
        chtObj.Chart.ChartArea.Border.LineStyle = xlNone
        chtObj.Chart.ChartArea.Fill.Visible = msoFalse
        dupShp.CopyPicture Appearance:=xlScreen, Format:=xlPicture
        chtObj.Activate
        chtObj.Chart.Paste
        chtObj.Chart.Export filename:=srcPath, FilterName:="PNG"
        chtObj.Delete
        dupShp.Delete
        Application.ScreenUpdating = True
        isTempSrc = True
    Else
        Set fd = Application.FileDialog(msoFileDialogFilePicker)
        fd.Title = IIf(replaceBg, U("\u8BF7\u9009\u62E9\u9700\u8981\u6362\u5E95\u7684\u8BC1\u4EF6\u7167/\u4EBA\u50CF\u56FE\u7247"), U("\u8BF7\u9009\u62E9\u9700\u8981\u6263\u9664\u80CC\u666F\u7684\u56FE\u7247"))
        fd.AllowMultiSelect = False
        fd.Filters.Clear
        fd.Filters.Add U("\u56FE\u7247\u6587\u4EF6"), "*.jpg;*.jpeg;*.png;*.bmp"
        If fd.Show <> -1 Then Exit Sub
        srcPath = fd.SelectedItems(1)
        insLeft = ActiveCell.Left
        insTop = ActiveCell.Top
    End If
    
    ' 2.
    newR = 255: newG = 255: newB = 255
    isGradBlue = False
    targetRatio = 0#: targetMmW = 0#: targetMmH = 0#
    bgTag = U("\u900F\u660E\u5E95"): sizeTag = U("\u539F\u5C3A\u5BF8")
    
    If replaceBg Then
        colorChoice = InputBox( _
            U("\u8BF7\u9009\u62E9\u8BC1\u4EF6\u7167\u76EE\u6807\u80CC\u666F\u989C\u8272\uFF08\u8F93\u5165\u6570\u5B57 1~5\uFF09\uFF1A") & vbCrLf & _
            U("  1 = \u6807\u51C6\u7EA2\u5E95\uFF08\u8BC1\u4EF6\u7EA2 #D92626\uFF09") & vbCrLf & _
            U("  2 = \u6807\u51C6\u84DD\u5E95\uFF08\u7ECF\u5178\u84DD #438EDB\uFF09") & vbCrLf & _
            U("  3 = \u7EAF\u767D\u5E95\uFF08\u7B7E\u8BC1/\u7B80\u5386 #FFFFFF\uFF09") & vbCrLf & _
            U("  4 = \u5546\u52A1\u6E10\u53D8\u84DD\uFF08\u4E0A\u6DF1\u4E0B\u6D45\u9AD8\u7EA7\u611F\uFF09") & vbCrLf & _
            U("  5 = \u81EA\u5B9A\u4E49 RGB\uFF08\u5982\u8F93\u5165 240,248,255\uFF09"), _
            U("DFM \u8BC1\u4EF6\u7167\u6362\u5E95 - \u7B2C1\u6B65\uFF1A\u9009\u62E9\u5E95\u8272"), "2")
        colorChoice = Trim(colorChoice)
        If colorChoice = "" Then GoTo CleanExit
        
        Select Case colorChoice
            Case "1"
                newR = 217: newG = 38: newB = 38: bgTag = U("\u7EA2\u5E95")
            Case "2"
                newR = 67: newG = 142: newB = 219: bgTag = U("\u84DD\u5E95")
            Case "3"
                newR = 255: newG = 255: newB = 255: bgTag = U("\u767D\u5E95")
            Case "4"
                newR = 67: newG = 142: newB = 219: isGradBlue = True: bgTag = U("\u6E10\u53D8\u84DD")
            Case "5"
                colorChoice = InputBox(U("\u8BF7\u8F93\u5165\u81EA\u5B9A\u4E49\u80CC\u666F RGB \u503C\uFF08\u9017\u53F7\u5206\u9694\uFF0C\u8303\u56F4 0~255\uFF09\uFF1A"), U("\u81EA\u5B9A\u4E49\u80CC\u666F\u8272"), "240,248,255")
                If Trim(colorChoice) = "" Then GoTo CleanExit
                parts = Split(Replace(colorChoice, U("\uFF0C"), ","), ",")
                If UBound(parts) < 2 Then
                    MsgBox U("RGB \u683C\u5F0F\u65E0\u6548\uFF0C\u8BF7\u4F7F\u7528\u5982 240,248,255 \u7684\u683C\u5F0F\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
                    GoTo CleanExit
                End If
                newR = ClampByte(CLng(Val(parts(0))))
                newG = ClampByte(CLng(Val(parts(1))))
                newB = ClampByte(CLng(Val(parts(2))))
                bgTag = U("\u81EA\u5B9A\u4E49\u5E95")
            Case Else
                If InStr(colorChoice, ",") > 0 Or InStr(colorChoice, U("\uFF0C")) > 0 Then
                    parts = Split(Replace(colorChoice, U("\uFF0C"), ","), ",")
                    If UBound(parts) >= 2 Then
                        newR = ClampByte(CLng(Val(parts(0))))
                        newG = ClampByte(CLng(Val(parts(1))))
                        newB = ClampByte(CLng(Val(parts(2))))
                        bgTag = U("\u81EA\u5B9A\u4E49\u5E95")
                    End If
                Else
                    newR = 67: newG = 142: newB = 219: bgTag = U("\u84DD\u5E95")
                End If
        End Select
        
        sizeChoice = InputBox( _
            U("\u8BF7\u9009\u62E9\u8BC1\u4EF6\u7167\u8F93\u51FA\u89C4\u683C\uFF08\u8F93\u5165\u6570\u5B57 1~4\uFF09\uFF1A") & vbCrLf & _
            U("  1 = \u4FDD\u6301\u539F\u56FE\u6BD4\u4F8B\u4E0E\u5C3A\u5BF8") & vbCrLf & _
            U("  2 = \u6807\u51C6 1\u5BF8\uFF0825\u00D735 mm\uFF0C\u81EA\u52A8\u5C45\u4E2D\u88C1\u526A\uFF09") & vbCrLf & _
            U("  3 = \u5C0F 2\u5BF8\uFF0833\u00D748 mm\uFF0C\u62A4\u7167/\u7B7E\u8BC1\uFF09") & vbCrLf & _
            U("  4 = \u6807\u51C6 2\u5BF8\uFF0835\u00D749 mm\uFF0C\u81EA\u52A8\u5C45\u4E2D\u88C1\u526A\uFF09"), _
            U("DFM \u8BC1\u4EF6\u7167\u6362\u5E95 - \u7B2C2\u6B65\uFF1A\u9009\u62E9\u5C3A\u5BF8"), "2")
        sizeChoice = Trim(sizeChoice)
        If sizeChoice = "" Then GoTo CleanExit
        Select Case sizeChoice
            Case "2"
                targetMmW = 25#: targetMmH = 35#: targetRatio = 25# / 35#: sizeTag = U("1\u5BF8")
            Case "3"
                targetMmW = 33#: targetMmH = 48#: targetRatio = 33# / 48#: sizeTag = U("\u5C0F2\u5BF8")
            Case "4"
                targetMmW = 35#: targetMmH = 49#: targetRatio = 35# / 49#: sizeTag = U("2\u5BF8")
            Case Else
                targetMmW = 0#: targetMmH = 0#: targetRatio = 0#: sizeTag = U("\u539F\u5C3A\u5BF8")
        End Select
    End If
    
    ' 3.
    tolStr = InputBox( _
        U("\u8BF7\u8F93\u5165\u80CC\u666F\u6263\u9664\u5BB9\u5DEE\uFF08\u63A8\u8350 20~50\uFF0C\u9ED8\u8BA4 ") & ID_DEFAULT_TOL & U("\uFF09\uFF1A") & vbCrLf & _
        U("\u00B7 \u7EAF\u8272\u68DA\u62CD\u80CC\u666F\u5EFA\u8BAE 25~35") & vbCrLf & _
        U("\u00B7 \u5899\u9762\u6709\u8F7B\u5FAE\u9634\u5F71\u5EFA\u8BAE 38~52"), _
        U("DFM \u667A\u80FD\u62A0\u56FE - \u5BB9\u5DEE\u8BBE\u7F6E"), CStr(ID_DEFAULT_TOL))
    If Trim(tolStr) = "" Then GoTo CleanExit
    tol = CLng(Val(tolStr))
    If tol < 8 Then tol = 8
    If tol > 95 Then tol = 95
    
    ' 4. GDI+
    ts = Format(Now, "yyyymmdd_hhmmss")
    outPath = Environ("TEMP") & "\dfm_id_out_" & ts & ".png"
    Application.StatusBar = U("DFM \u5DE5\u5177\u7BB1\uFF1A\u6B63\u5728\u667A\u80FD\u62A0\u9664\u80CC\u666F\u5E76\u67D4\u5316\u53D1\u4E1D\u8FB9\u7F18\uFF0C\u8BF7\u7A0D\u5019...")
    
    ok = GdipProcessBackground(srcPath, outPath, replaceBg, newR, newG, newB, isGradBlue, targetRatio, tol)
    Application.StatusBar = False
    If Not ok Then
        MsgBox U("\u56FE\u50CF\u5904\u7406\u5931\u8D25\uFF0C\u8BF7\u786E\u8BA4\u56FE\u7247\u683C\u5F0F\u4E3A\u6807\u51C6 JPG / PNG / BMP \u4E14\u672A\u635F\u574F\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        GoTo CleanExit
    End If
    
    SaveUndoSnapshot ws, IIf(replaceBg, U("\u8BC1\u4EF6\u7167\u6362\u5E95"), U("\u6263\u9664\u80CC\u666F"))
    ' 5.
    Set newShp = ws.Shapes.AddPicture(outPath, msoFalse, msoTrue, insLeft, insTop, -1, -1)
    If targetMmW > 0# And targetMmH > 0# Then
        newShp.LockAspectRatio = msoFalse
        newShp.Width = targetMmW * 72# / 25.4
        newShp.Height = targetMmH * 72# / 25.4
    ElseIf Not selShp Is Nothing Then
        newShp.LockAspectRatio = msoTrue
        newShp.Width = selShp.Width
    ElseIf newShp.Width > 220 Then
        newShp.LockAspectRatio = msoTrue
        newShp.Width = 180
    End If
    newShp.LockAspectRatio = msoFalse
    newShp.Placement = xlMoveAndSize
    newShp.Select
    
    ' 6. PNG OneDrive https
    If MsgBox(U("\u5904\u7406\u5B8C\u6210\u5E76\u5DF2\u63D2\u5165\u8868\u683C\uFF01") & vbCrLf & _
              U("\u89C4\u683C\uFF1A") & bgTag & " / " & sizeTag & U("\uFF08\u5BB9\u5DEE ") & tol & U("\uFF09") & vbCrLf & vbCrLf & _
              U("\u662F\u5426\u540C\u65F6\u5C06\u9AD8\u6E05\u6210\u54C1 PNG \u4FDD\u5B58\u5230\u672C\u5730\u6587\u4EF6\u5939\uFF1F"), vbYesNo + vbQuestion, U("DFM \u8BC1\u4EF6\u7167\u5DE5\u5177")) = vbYes Then
        outDir = GetSafeLocalSaveDir()
        savePath = outDir & U("\\u8BC1\u4EF6\u7167_") & bgTag & "_" & sizeTag & "_" & ts & ".png"
        FileCopy outPath, savePath
        MsgBox U("\u9AD8\u6E05 PNG \u5DF2\u4FDD\u5B58\u81F3\uFF1A") & vbCrLf & savePath, vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    End If
    
CleanExit:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    If ok Then RegisterUndoAction
    On Error Resume Next
    If isTempSrc And Len(srcPath) > 0 Then Kill srcPath
    If Len(outPath) > 0 Then Kill outPath
    Exit Sub
ErrHandler:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox U("\u56FE\u7247\u80CC\u666F\u5904\u7406\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
    Resume CleanExit
End Sub

Private Function GetSelectedPictureShape() As Shape
    Dim sr As ShapeRange
    On Error Resume Next
    If TypeName(Selection) = "Picture" Then
        Set GetSelectedPictureShape = ActiveSheet.Shapes(Selection.Name)
        Exit Function
    End If
    Set sr = Selection.ShapeRange
    If Not sr Is Nothing Then
        If sr.Count >= 1 Then
            If sr(1).Type = msoPicture Or sr(1).Type = msoLinkedPicture Then
                Set GetSelectedPictureShape = sr(1)
            End If
        End If
    End If
End Function

Private Function GetSafeLocalSaveDir() As String
    Dim p As String
    On Error Resume Next
    p = ActiveWorkbook.Path
    If Len(p) > 0 And LCase(Left(p, 4)) <> "http" Then
        GetSafeLocalSaveDir = p
    Else
        GetSafeLocalSaveDir = CreateObject("WScript.Shell").SpecialFolders("Desktop")
        If Len(GetSafeLocalSaveDir) = 0 Then GetSafeLocalSaveDir = Environ("USERPROFILE") & "\Desktop"
    End If
End Function

Private Function ClampByte(ByVal v As Long) As Long
    If v < 0 Then
        ClampByte = 0
    ElseIf v > 255 Then
        ClampByte = 255
    Else
        ClampByte = v
    End If
End Function

' --- GDI+ + + ---
Private Function GdipProcessBackground( _
    ByVal srcPath As String, ByVal outPath As String, _
    ByVal replaceBg As Boolean, _
    ByVal newR As Long, ByVal newG As Long, ByVal newB As Long, _
    ByVal isGradBlue As Boolean, ByVal targetRatio As Double, ByVal tol As Long) As Boolean
    
    Dim gsi As GdiplusStartupInput
    Dim bmpData As GdipBitmapData
    Dim rct As GdipRectL
    Dim pngClsid As GdipGUID
    #If VBA7 Then
        Dim token As LongPtr, srcBmp As LongPtr, workBmp As LongPtr, gfx As LongPtr
    #Else
        Dim token As Long, srcBmp As Long, workBmp As Long, gfx As Long
    #End If
    
    Dim srcW As Long, srcH As Long
    Dim cropX As Long, cropY As Long, cropW As Long, cropH As Long
    Dim w As Long, h As Long, totalPix As Long, totalBytes As Long
    Dim buf() As Byte
    Dim mask() As Byte
    Dim q() As Long
    Dim qHead As Long, qTail As Long
    Dim x As Long, y As Long, idx As Long, p As Long
    Dim nx As Long, ny As Long, nIdx As Long, np As Long
    Dim sumR As Double, sumG As Double, sumB As Double, cnt As Long
    Dim bgR As Double, bgG As Double, bgB As Double
    Dim dBg As Double, dStep As Double, stepTol As Double, tolExt As Double
    Dim curR As Long, curG As Long, curB As Long
    Dim pR As Long, pG As Long, pB As Long
    Dim alphaVal As Double, fR As Double, fG As Double, fB As Double
    Dim tR As Double, tG As Double, tB As Double, rowRatio As Double
    Dim dxArr(0 To 3) As Long, dyArr(0 To 3) As Long, k As Long
    Dim maxEdge As Long
    
    On Error GoTo ErrCleanup
    GdipProcessBackground = False
    
    gsi.GdiplusVersion = 1
    If GdiplusStartup(token, gsi, 0) <> 0 Then Exit Function
    If GdipCreateBitmapFromFile(StrPtr(srcPath), srcBmp) <> 0 Then GoTo ErrCleanup
    
    GdipGetImageWidth srcBmp, srcW
    GdipGetImageHeight srcBmp, srcH
    If srcW < 4 Or srcH < 4 Then GoTo ErrCleanup
    
    ' 1.
    cropX = 0: cropY = 0: cropW = srcW: cropH = srcH
    If targetRatio > 0# Then
        If (CDbl(srcW) / CDbl(srcH)) > targetRatio Then
            cropW = CLng(CDbl(srcH) * targetRatio)
            If cropW < 4 Then cropW = 4
            cropX = (srcW - cropW) \ 2
        Else
            cropH = CLng(CDbl(srcW) / targetRatio)
            If cropH < 4 Then cropH = 4
            cropY = CLng(CDbl(srcH - cropH) * 0.25)
        End If
    End If
    
    w = cropW: h = cropH
    maxEdge = IIf(w > h, w, h)
    If maxEdge > ID_MAX_DIM Then
        w = CLng(CDbl(w) * ID_MAX_DIM / maxEdge)
        h = CLng(CDbl(h) * ID_MAX_DIM / maxEdge)
    End If
    If w < 4 Then w = 4
    If h < 4 Then h = 4
    
    ' PixelFormat32bppARGB = &H26200A
    If GdipCreateBitmapFromScan0(w, h, 0, &H26200A, 0, workBmp) <> 0 Then GoTo ErrCleanup
    If GdipGetImageGraphicsContext(workBmp, gfx) <> 0 Then GoTo ErrCleanup
    GdipSetInterpolationMode gfx, 7 ' HighQualityBicubic
    GdipDrawImageRectRectI gfx, srcBmp, 0, 0, w, h, cropX, cropY, cropW, cropH, 2
    GdipDeleteGraphics gfx: gfx = 0
    GdipDisposeImage srcBmp: srcBmp = 0
    
    ' 2. 32bppARGB VBA
    rct.Left = 0: rct.Top = 0: rct.Width = w: rct.Height = h
    If GdipBitmapLockBits(workBmp, rct, 3, &H26200A, bmpData) <> 0 Then GoTo ErrCleanup
    
    totalPix = w * h
    totalBytes = bmpData.Stride * h
    ReDim buf(0 To totalBytes - 1)
    CopyMemFromPtr buf(0), bmpData.Scan0, totalBytes
    
    ' 3.
    sumR = 0: sumG = 0: sumB = 0: cnt = 0
    For x = 0 To w - 1
        For y = 0 To IIf(h > 3, 2, h - 1)
            p = y * bmpData.Stride + x * 4
            sumB = sumB + buf(p): sumG = sumG + buf(p + 1): sumR = sumR + buf(p + 2)
            cnt = cnt + 1
        Next y
    Next x
    For y = 0 To CLng(h * 0.6)
        For x = 0 To 1
            p = y * bmpData.Stride + x * 4
            sumB = sumB + buf(p): sumG = sumG + buf(p + 1): sumR = sumR + buf(p + 2)
            cnt = cnt + 1
            p = y * bmpData.Stride + (w - 1 - x) * 4
            sumB = sumB + buf(p): sumG = sumG + buf(p + 1): sumR = sumR + buf(p + 2)
            cnt = cnt + 1
        Next x
    Next y
    bgB = sumB / cnt: bgG = sumG / cnt: bgR = sumR / cnt
    
    ' ---
    sumR = 0: sumG = 0: sumB = 0: cnt = 0
    For x = 0 To w - 1
        p = x * 4
        dBg = ColorDistWeighted(buf(p), buf(p + 1), buf(p + 2), bgB, bgG, bgR)
        If dBg <= 45# Then
            sumB = sumB + buf(p): sumG = sumG + buf(p + 1): sumR = sumR + buf(p + 2)
            cnt = cnt + 1
        End If
    Next x
    If cnt > w \ 4 Then
        bgB = sumB / cnt: bgG = sumG / cnt: bgR = sumR / cnt
    End If
    
    ' 4. 4- BFS /
    ReDim mask(0 To totalPix - 1)
    ReDim q(0 To totalPix - 1)
    qHead = 0: qTail = 0
    stepTol = 18#
    tolExt = CDbl(tol) * 1.45
    
    ' ---
    For x = 0 To w - 1
        p = x * 4
        If ColorDistWeighted(buf(p), buf(p + 1), buf(p + 2), bgB, bgG, bgR) <= tol Then
            mask(x) = 2
            q(qTail) = x
            qTail = qTail + 1
        End If
    Next x
    ' ---
    For y = 1 To h - 1
        idx = y * w
        p = y * bmpData.Stride
        If mask(idx) = 0 Then
            If ColorDistWeighted(buf(p), buf(p + 1), buf(p + 2), bgB, bgG, bgR) <= tol Then
                mask(idx) = 2: q(qTail) = idx: qTail = qTail + 1
            End If
        End If
        idx = y * w + (w - 1)
        p = y * bmpData.Stride + (w - 1) * 4
        If mask(idx) = 0 Then
            If ColorDistWeighted(buf(p), buf(p + 1), buf(p + 2), bgB, bgG, bgR) <= tol Then
                mask(idx) = 2: q(qTail) = idx: qTail = qTail + 1
            End If
        End If
    Next y
    
    dxArr(0) = 1: dyArr(0) = 0
    dxArr(1) = -1: dyArr(1) = 0
    dxArr(2) = 0: dyArr(2) = 1
    dxArr(3) = 0: dyArr(3) = -1
    
    Do While qHead < qTail
        idx = q(qHead)
        qHead = qHead + 1
        y = idx \ w
        x = idx - y * w
        p = y * bmpData.Stride + x * 4
        curB = buf(p): curG = buf(p + 1): curR = buf(p + 2)
        
        For k = 0 To 3
            nx = x + dxArr(k)
            ny = y + dyArr(k)
            If nx >= 0 And nx < w And ny >= 0 And ny < h Then
                nIdx = ny * w + nx
                If mask(nIdx) = 0 Then
                    np = ny * bmpData.Stride + nx * 4
                    pB = buf(np): pG = buf(np + 1): pR = buf(np + 2)
                    dBg = ColorDistWeighted(pB, pG, pR, bgB, bgG, bgR)
                    If dBg <= tol Then
                        mask(nIdx) = 2
                        q(qTail) = nIdx
                        qTail = qTail + 1
                    ElseIf dBg <= tolExt Then
                        dStep = ColorDistWeighted(pB, pG, pR, curB, curG, curR)
                        If dStep <= stepTol Then
                            mask(nIdx) = 2
                            q(qTail) = nIdx
                            qTail = qTail + 1
                        End If
                    End If
                End If
            End If
        Next k
    Loop
    
    ' 5. 1 (mask = 1)
    For y = 1 To h - 2
        For x = 1 To w - 2
            idx = y * w + x
            If mask(idx) = 0 Then
                If mask(idx - 1) = 2 Or mask(idx + 1) = 2 Or mask(idx - w) = 2 Or mask(idx + w) = 2 Then
                    mask(idx) = 1
                End If
            End If
        Next x
    Next y
    
    ' 6. PNG /
    For y = 0 To h - 1
        If isGradBlue Then
            rowRatio = CDbl(y) / CDbl(h - 1)
            tR = 52# + rowRatio * 76#
            tG = 118# + rowRatio * 68#
            tB = 208# + rowRatio * 34#
        Else
            tR = newR: tG = newG: tB = newB
        End If
        
        For x = 0 To w - 1
            idx = y * w + x
            p = y * bmpData.Stride + x * 4
            
            If mask(idx) = 2 Then
                If replaceBg Then
                    buf(p) = CByte(tB)
                    buf(p + 1) = CByte(tG)
                    buf(p + 2) = CByte(tR)
                    buf(p + 3) = 255
                Else
                    buf(p + 3) = 0
                End If
            ElseIf mask(idx) = 1 Then
                pB = buf(p): pG = buf(p + 1): pR = buf(p + 2)
                dBg = ColorDistWeighted(pB, pG, pR, bgB, bgG, bgR)
                If dBg < CDbl(tol) + ID_FEATHER_RANGE Then
                    alphaVal = (dBg - CDbl(tol) * 0.55) / (CDbl(tol) * 0.45 + ID_FEATHER_RANGE)
                    If alphaVal < 0# Then alphaVal = 0#
                    If alphaVal > 1# Then alphaVal = 1#
                    ' /
                    If alphaVal > 0.12 And alphaVal < 0.98 Then
                        fB = (CDbl(pB) - (1# - alphaVal) * bgB) / alphaVal
                        fG = (CDbl(pG) - (1# - alphaVal) * bgG) / alphaVal
                        fR = (CDbl(pR) - (1# - alphaVal) * bgR) / alphaVal
                        fB = ClampByte(CLng(fB)): fG = ClampByte(CLng(fG)): fR = ClampByte(CLng(fR))
                    Else
                        fB = pB: fG = pG: fR = pR
                    End If
                    
                    If replaceBg Then
                        buf(p) = CByte(ClampByte(CLng(alphaVal * fB + (1# - alphaVal) * tB)))
                        buf(p + 1) = CByte(ClampByte(CLng(alphaVal * fG + (1# - alphaVal) * tG)))
                        buf(p + 2) = CByte(ClampByte(CLng(alphaVal * fR + (1# - alphaVal) * tR)))
                        buf(p + 3) = 255
                    Else
                        buf(p) = CByte(fB)
                        buf(p + 1) = CByte(fG)
                        buf(p + 2) = CByte(fR)
                        buf(p + 3) = CByte(ClampByte(CLng(alphaVal * 255#)))
                    End If
                End If
            End If
        Next x
    Next y
    
    ' 7. 32 PNG
    CopyMemToPtr bmpData.Scan0, buf(0), totalBytes
    GdipBitmapUnlockBits workBmp, bmpData
    
    ' PNG Encoder CLSID: {557CF406-1A04-11D3-9A73-0000F81EF32E}
    pngClsid.Data1 = &H557CF406
    pngClsid.Data2 = &H1A04
    pngClsid.Data3 = &H11D3
    pngClsid.Data4(0) = &H9A: pngClsid.Data4(1) = &H73: pngClsid.Data4(2) = &H0: pngClsid.Data4(3) = &H0
    pngClsid.Data4(4) = &HF8: pngClsid.Data4(5) = &H1E: pngClsid.Data4(6) = &HF3: pngClsid.Data4(7) = &H2E
    
    If GdipSaveImageToFile(workBmp, StrPtr(outPath), pngClsid, 0) = 0 Then
        GdipProcessBackground = True
    End If
    
ErrCleanup:
    On Error Resume Next
    If gfx <> 0 Then GdipDeleteGraphics gfx
    If srcBmp <> 0 Then GdipDisposeImage srcBmp
    If workBmp <> 0 Then GdipDisposeImage workBmp
    If token <> 0 Then GdiplusShutdown token
End Function

Private Function ColorDistWeighted( _
    ByVal b1 As Double, ByVal g1 As Double, ByVal r1 As Double, _
    ByVal b2 As Double, ByVal g2 As Double, ByVal r2 As Double) As Double
    Dim dr As Double, dg As Double, db As Double
    dr = r1 - r2: dg = g1 - g2: db = b1 - b2
    ColorDistWeighted = Sqr(2# * dr * dr + 4# * dg * dg + 3# * db * db) / 3#
End Function

Private Sub ApplyAppleExcelBorders(ByRef rng As Range, Optional ByVal hasTopThick As Boolean = True)
    On Error Resume Next
    rng.Borders.LineStyle = xlLineStyleNone
    With rng.Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous
        .Color = RGB(229, 229, 234)
        .Weight = xlThin
    End With
    With rng.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .Color = C_NAVY
        .Weight = IIf(hasTopThick, xlMedium, xlThin)
    End With
    With rng.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Color = RGB(209, 209, 214)
        .Weight = xlThin
    End With
    On Error GoTo 0
End Sub

Public Sub ApplyIndustrialStyleToRange(ByVal rng As Range)
    Dim hdrRow As Range, r As Long
    If rng Is Nothing Then Exit Sub
    With rng
        .Font.Name = FONT_MAIN
        .Font.Size = 10
        .Font.Color = RGB(29, 29, 31)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
        .Borders.LineStyle = xlLineStyleNone
    End With
    On Error Resume Next
    With rng.Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous
        .Color = RGB(229, 229, 234)
        .Weight = xlThin
    End With
    With rng.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .Color = C_NAVY
        .Weight = xlMedium
    End With
    With rng.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Color = RGB(209, 209, 214)
        .Weight = xlThin
    End With
    On Error GoTo 0
    Set hdrRow = rng.Rows(1)
    With hdrRow
        .Interior.Color = C_NAVY
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .RowHeight = 26
    End With
    For r = 2 To rng.Rows.Count
        With rng.Rows(r)
            If r Mod 2 = 0 Then
                .Interior.Color = RGB(255, 255, 255)
            Else
                .Interior.Color = C_SLATE_BG
            End If
            If .RowHeight < 21 Then .RowHeight = 21
        End With
    Next r
End Sub

Public Sub Excel_ApplyIndustrialTableStyle()
    Dim rng As Range
    On Error GoTo ErrHandler
    If TypeName(Selection) <> "Range" Then Exit Sub
    If Selection.Cells.CountLarge = 1 Then
        Set rng = ActiveCell.CurrentRegion
    Else
        Set rng = Selection
    End If
    SaveUndoSnapshot ActiveSheet, U("Apple\u6781\u7B80\u7F8E\u5316")
    Application.ScreenUpdating = False
    ApplyIndustrialStyleToRange rng
    DFM_AutoFitSheet ActiveSheet
    Application.ScreenUpdating = True
    RegisterUndoAction
    MsgBox U("\u5DF2\u6309 Apple UI \u6781\u7B80\u89C4\u8303\u5B8C\u6210\u8868\u683C\u7F8E\u5316\uFF08\u65E0\u7AD6\u7EBF\u547C\u5438\u611F\u6392\u7248\uFF0C\u652F\u6301 Ctrl+Z \u64A4\u9500\uFF09\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u8868\u683C\u7F8E\u5316\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_MergeSameCells()
    Dim rng As Range
    Dim c As Long, rStart As Long, rEnd As Long, r As Long, blockStart As Long
    Dim prevVal As String, curVal As String
    Dim ws As Worksheet
    Dim mrgCnt As Long
    
    On Error GoTo ErrHandler
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set ws = ActiveSheet
    Set rng = Intersect(Selection, ws.UsedRange)
    If rng Is Nothing Then Set rng = Selection
    
    SaveUndoSnapshot ActiveSheet, U("\u5408\u5E76\u76F8\u540C\u683C")
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    mrgCnt = 0
    
    rStart = rng.Row
    rEnd = rng.Row + rng.Rows.Count - 1
    For c = rng.Column To rng.Column + rng.Columns.Count - 1
        blockStart = rStart
        prevVal = Trim(CStr(ws.Cells(rStart, c).Text))
        For r = rStart + 1 To rEnd + 1
            If r <= rEnd Then
                curVal = Trim(CStr(ws.Cells(r, c).Text))
            Else
                curVal = "__DFM_SENTINEL_END__"
            End If
            If curVal <> prevVal Or prevVal = "" Then
                If r - 1 > blockStart And prevVal <> "" Then
                    ws.Range(ws.Cells(blockStart, c), ws.Cells(r - 1, c)).Merge
                    ws.Range(ws.Cells(blockStart, c), ws.Cells(r - 1, c)).VerticalAlignment = xlCenter
                    ws.Range(ws.Cells(blockStart, c), ws.Cells(r - 1, c)).HorizontalAlignment = xlCenter
                    mrgCnt = mrgCnt + 1
                End If
                blockStart = r
                prevVal = curVal
            End If
        Next r
    Next c
    
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox U("\u5408\u5E76\u76F8\u540C\u5355\u5143\u683C\u5B8C\u6210\uFF01\u5171\u5408\u5E76 ") & mrgCnt & U(" \u7EC4\u8FDE\u7EED\u76F8\u540C\u533A\u57DF\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox U("\u5408\u5E76\u76F8\u540C\u5355\u5143\u683C\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_MergeKeepContent()
    Dim rng As Range, cell As Range
    Dim sep As String, combined As String, v As String
    
    On Error GoTo ErrHandler
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set rng = Selection
    If rng.Cells.CountLarge < 2 Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u81F3\u5C11 2 \u4E2A\u9700\u8981\u5408\u5E76\u5E76\u4FDD\u7559\u5168\u90E8\u5185\u5BB9\u7684\u5355\u5143\u683C\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    sep = vbLf
    combined = ""
    For Each cell In rng
        v = Trim(CStr(cell.Text))
        If v <> "" Then
            If combined = "" Then
                combined = v
            Else
                combined = combined & sep & v
            End If
        End If
    Next cell
    
    SaveUndoSnapshot ActiveSheet, U("\u5408\u5E76\u4FDD\u5185\u5BB9")
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    rng.Merge
    rng.Cells(1, 1).Value = combined
    rng.WrapText = True
    rng.VerticalAlignment = xlCenter
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox U("\u5408\u5E76\u4FDD\u7559\u5185\u5BB9\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_UnmergeAndFill()
    Dim rng As Range, cell As Range, mArea As Range
    Dim valKeep As Variant
    Dim cnt As Long
    
    On Error GoTo ErrHandler
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set rng = Intersect(Selection, ActiveSheet.UsedRange)
    If rng Is Nothing Then Set rng = Selection
    
    SaveUndoSnapshot ActiveSheet, U("\u62C6\u5206\u5E76\u586B\u5145")
    Application.ScreenUpdating = False
    cnt = 0
    For Each cell In rng
        If cell.MergeCells Then
            Set mArea = cell.MergeArea
            valKeep = mArea.Cells(1, 1).Value
            mArea.UnMerge
            mArea.Value = valKeep
            cnt = cnt + 1
        End If
    Next cell
    Application.ScreenUpdating = True
    MsgBox U("\u62C6\u5206\u5E76\u586B\u5145\u5B8C\u6210\uFF01\u5171\u5904\u7406 ") & cnt & U(" \u5904\u5408\u5E76\u5355\u5143\u683C\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u62C6\u5206\u5E76\u586B\u5145\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_CleanSpacesAndBlankRows()
    Dim rng As Range, cell As Range
    Dim r As Long, delRows As Long, cleanCells As Long
    Dim s As String
    
    On Error GoTo ErrHandler
    If TypeName(Selection) <> "Range" Then Exit Sub
    If Selection.Cells.CountLarge = 1 Then
        Set rng = ActiveSheet.UsedRange
    Else
        Set rng = Intersect(Selection, ActiveSheet.UsedRange)
    End If
    If rng Is Nothing Then Exit Sub
    
    SaveUndoSnapshot ActiveSheet, U("\u6E05\u7A7A\u683C\u7A7A\u884C")
    Application.ScreenUpdating = False
    cleanCells = 0
    For Each cell In rng
        If Not cell.HasFormula And VarType(cell.Value) = vbString Then
            s = Replace(cell.Value, ChrW(160), " ")
            s = Trim(s)
            If s <> cell.Value Then
                cell.Value = s
                cleanCells = cleanCells + 1
            End If
        End If
    Next cell
    
    delRows = 0
    For r = rng.Row + rng.Rows.Count - 1 To rng.Row Step -1
        If Application.WorksheetFunction.CountA(ActiveSheet.Rows(r)) = 0 Then
            ActiveSheet.Rows(r).Delete
            delRows = delRows + 1
        End If
    Next r
    
    Application.ScreenUpdating = True
    MsgBox U("\u6570\u636E\u6E05\u6D17\u5B8C\u6210\uFF01\u6E05\u7406\u7A7A\u683C/\u4E0D\u53EF\u89C1\u5B57\u7B26 ") & cleanCells & U(" \u683C\uFF0C\u5220\u9664\u5168\u7A7A\u884C ") & delRows & U(" \u884C\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u6E05\u6D17\u7A7A\u683C\u7A7A\u884C\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_ConvertToPlainText()
    Dim ws As Worksheet
    Dim selRng As Range, workRng As Range, c As Range
    Dim convCnt As Long, truncWarnCnt As Long
    Dim rawVal As Variant, txtVal As String
    Dim warnMsg As String
    
    On Error GoTo ErrHandler
    If Not TypeOf Selection Is Range Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u9700\u8981\u8F6C\u4E3A\u7EAF\u6587\u672C\u7684\u5355\u5143\u683C\u6216\u6574\u5217\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    Set ws = ActiveSheet
    Set selRng = Selection
    SaveUndoSnapshot ActiveSheet, U("\u8F6C\u7EAF\u6587\u672C")
    Application.ScreenUpdating = False
    
    ' 1. / @/
    selRng.NumberFormat = "@"
    
    ' 2.
    Set workRng = Intersect(selRng, ws.UsedRange)
    convCnt = 0
    truncWarnCnt = 0
    
    If Not workRng Is Nothing Then
        For Each c In workRng.Cells
            If Not IsEmpty(c.Value) Then
                ' ---
                If Left(CStr(c.Formula), 1) <> "=" Then
                    rawVal = c.Value
                    If IsNumeric(rawVal) And VarType(rawVal) <> vbString And Not IsDate(rawVal) Then
                        ' 1.38123E+10 -> 13812345678
                        If CDbl(rawVal) = Fix(CDbl(rawVal)) Then
                            txtVal = Format(CDbl(rawVal), "0")
                        Else
                            txtVal = CStr(rawVal)
                        End If
                        If Len(txtVal) >= 16 And Right(txtVal, 3) = "000" Then
                            truncWarnCnt = truncWarnCnt + 1
                        End If
                        c.NumberFormat = "@"
                        c.Value = txtVal
                        convCnt = convCnt + 1
                    Else
                        txtVal = Trim(CStr(rawVal))
                        c.NumberFormat = "@"
                        c.Value = txtVal
                        convCnt = convCnt + 1
                    End If
                    ' WPS
                    On Error Resume Next
                    c.Errors(xlNumberAsText).Ignore = True
                    On Error GoTo ErrHandler
                End If
            End If
        Next c
    End If
    
    Application.ScreenUpdating = True
    warnMsg = ""
    If truncWarnCnt > 0 Then
        warnMsg = vbCrLf & vbCrLf & U("\u63D0\u793A\uFF1A\u68C0\u6D4B\u5230 ") & truncWarnCnt & U(" \u4E2A\u8D85\u8FC715\u4F4D\u7684\u6570\u5B57\u672B\u5C3E\u4E3A 000\uFF08\u6B64\u524D\u5DF2\u88AB Excel \u9ED8\u8BA4\u7CBE\u5EA6\u622A\u65AD\uFF09\uFF0C\u5F53\u524D\u5355\u5143\u683C\u5DF2\u9501\u5B9A\u4E3A\u7EAF\u6587\u672C\uFF0C\u91CD\u65B0\u7C98\u8D34\u539F\u8EAB\u4EFD\u8BC1\u53F7\u5373\u53EF\u5B8C\u6574\u4FDD\u7559\uFF01")
    End If
    MsgBox U("\u5DF2\u5C06\u9009\u4E2D\u533A\u57DF\u9501\u5B9A\u4E3A\u3010\u7EAF\u6587\u672C\u683C\u5F0F (@)\u3011\uFF01") & vbCrLf & _
           U("\u00B7 \u5DF2\u8F6C\u6362\u5E76\u6E05\u7406\u79D1\u5B66\u8BA1\u6570\u6CD5/\u4E71\u7801\u5355\u5143\u683C\uFF1A") & convCnt & U(" \u4E2A") & vbCrLf & _
           U("\u00B7 \u540E\u7EED\u5728\u9009\u533A\u5185\u76F4\u63A5\u8F93\u5165\u6216\u7C98\u8D34\u624B\u673A\u53F7\u300118\u4F4D\u8EAB\u4EFD\u8BC1\u53F7\u5747\u4E0D\u4F1A\u518D\u53D8\u4E71\u7801\u3002") & warnMsg, vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u8F6C\u6362\u7EAF\u6587\u672C\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

' ============================================================================
' 4. / / / /
' ============================================================================
Public Sub Excel_MergeAllSheetsToMaster()
    Dim wb As Workbook
    Dim ws As Worksheet, dst As Worksheet
    Dim nextRow As Long, lastR As Long, lastC As Long
    Dim headerRows As Long, hdrStr As String, kwFilter As String
    Dim headerCopied As Boolean
    Dim shtCnt As Long, dataRows As Long
    Dim srcRng As Range, dstRng As Range
    Dim edgeIdx As Variant
    
    On Error GoTo ErrHandler
    InitDFMEventListener
    Set wb = ActiveWorkbook
    
    hdrStr = InputBox(U("\u8BF7\u8F93\u5165\u5404\u5206\u8868\u7684\u8868\u5934\u884C\u6570\uFF08\u76F4\u63A5\u56DE\u8F66=\u9ED8\u8BA4 1 \u884C\u8868\u5934\uFF09\uFF1A"), U("DFM \u5DE5\u5177\u7BB1 - \u591A\u8868\u5408\u5E76"), "1")
    If StrPtr(hdrStr) = 0 Then Exit Sub
    headerRows = Val(Trim(hdrStr))
    If headerRows < 0 Or headerRows > 10 Then headerRows = 1
    
    kwFilter = Trim(InputBox(U("\u53EF\u9009\uFF1A\u4EC5\u5408\u5E76\u5DE5\u4F5C\u8868\u540D\u79F0\u5305\u542B\u6307\u5B9A\u5173\u952E\u5B57\u7684\u8868\uFF08\u5982\u586B BOM \u6216 \u6708\uFF1B\u76F4\u63A5\u7559\u7A7A\u56DE\u8F66 = \u5408\u5E76\u5168\u90E8\u666E\u901A\u4E1A\u52A1\u8868\uFF09\uFF1A"), _
                             U("DFM \u5DE5\u5177\u7BB1 - \u591A\u8868\u5408\u5E76\u7B5B\u9009"), ""))
    If StrPtr(kwFilter) = 0 Then Exit Sub
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    On Error Resume Next
    wb.Worksheets(U("\u6C47\u603B\u603B\u8868")).Delete
    On Error GoTo ErrHandler
    
    Set dst = wb.Worksheets.Add(Before:=wb.Worksheets(1))
    dst.Name = U("\u6C47\u603B\u603B\u8868")
    headerCopied = False
    nextRow = 1
    shtCnt = 0
    
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible And Not IsSystemHelperSheet(ws.Name) Then
            If Len(kwFilter) = 0 Or InStr(1, ws.Name, kwFilter, vbTextCompare) > 0 Then
                On Error Resume Next
                lastR = ws.Cells.Find("*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
                lastC = ws.Cells.Find("*", SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).Column
                If Err.Number <> 0 Then lastR = 0: lastC = 0: Err.Clear
                On Error GoTo ErrHandler
                
                If lastR >= 1 And lastC >= 1 Then
                    If Not headerCopied And headerRows > 0 And lastR >= headerRows Then
                        dst.Cells(1, 1).Value = U("\u6765\u6E90\u5DE5\u4F5C\u8868")
                        Set srcRng = ws.Range(ws.Cells(1, 1), ws.Cells(headerRows, lastC))
                        Set dstRng = dst.Range(dst.Cells(1, 2), dst.Cells(headerRows, lastC + 1))
                        dstRng.Value = srcRng.Value
                        With dst.Range(dst.Cells(1, 1), dst.Cells(headerRows, lastC + 1))
                            .Font.Name = FONT_MAIN: .Font.Size = 10: .Font.Bold = True
                            .Font.Color = RGB(255, 255, 255): .Interior.Color = C_NAVY
                            .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
                        End With
                        headerCopied = True
                        nextRow = headerRows + 1
                    ElseIf Not headerCopied And headerRows = 0 Then
                        headerCopied = True
                        nextRow = 1
                    End If
                    
                    If lastR > headerRows Then
                        dataRows = lastR - headerRows
                        Set srcRng = ws.Range(ws.Cells(headerRows + 1, 1), ws.Cells(lastR, lastC))
                        Set dstRng = dst.Range(dst.Cells(nextRow, 2), dst.Cells(nextRow + dataRows - 1, lastC + 1))
                        ' +
                        dstRng.Value = srcRng.Value
                        srcRng.Copy
                        dstRng.PasteSpecial Paste:=xlPasteValuesAndNumberFormats
                        Application.CutCopyMode = False
                        
                        dst.Range(dst.Cells(nextRow, 1), dst.Cells(nextRow + dataRows - 1, 1)).Value = ws.Name
                        nextRow = nextRow + dataRows
                    End If
                    shtCnt = shtCnt + 1
                End If
            End If
        End If
    Next ws
    
    If shtCnt = 0 Then
        dst.Delete
        Application.DisplayAlerts = True
        Application.ScreenUpdating = True
        MsgBox U("\u672A\u627E\u5230\u7B26\u5408\u6761\u4EF6\u7684\u666E\u901A\u4E1A\u52A1\u5DE5\u4F5C\u8868\uFF08\u5DF2\u81EA\u52A8\u8DF3\u8FC7\u4F7F\u7528\u8BF4\u660E\u3001\u76EE\u5F55\u3001\u6CD5\u5B9A\u8282\u5047\u65E5\u7B49\u5185\u7F6E\u8F85\u52A9\u8868\uFF09\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    If nextRow > 1 Then
        lastC = dst.Cells(1, dst.Columns.Count).End(xlToLeft).Column
        If lastC < 2 Then lastC = 2
        With dst.Range(dst.Cells(1, 1), dst.Cells(nextRow - 1, lastC))
            .Font.Name = FONT_MAIN: .VerticalAlignment = xlCenter
        End With
        ApplyAppleExcelBorders dst.Range(dst.Cells(1, 1), dst.Cells(nextRow - 1, lastC))
    End If
    
    DFM_AutoFitSheet dst
    dst.Activate
    dst.Range("A1").Select
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox U("\u591A\u8868\u5408\u5E76\u5B8C\u6210\uFF01\u5171\u5408\u5E76 ") & shtCnt & U(" \u5F20\u4E1A\u52A1\u8868\uFF0C\u603B\u8BA1 ") & IIf(nextRow > headerRows + 1, nextRow - headerRows - 1, 0) & U(" \u6761\u7EAF\u51C0\u6570\u636E\u81F3\u300C\u6C47\u603B\u603B\u8868\u300D\u3002") & vbCrLf & _
           U("\u00B7 \u5DF2\u81EA\u52A8\u8DF3\u8FC7\u8F85\u52A9\u7CFB\u7EDF\u8868\uFF0C\u5E76\u91C7\u7528\u7EAF\u6570\u503C\u5408\u5E76\uFF0C\u5F7B\u5E95\u675C\u7EDD\u6D6E\u52A8\u6309\u94AE\u4E0E\u4E71\u683C\u5F0F\u5E72\u6270\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrHandler:
    Application.CutCopyMode = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox U("\u591A\u8868\u5408\u5E76\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Function IsSystemHelperSheet(ByVal shtName As String) As Boolean
    Select Case shtName
        Case U("\u6C47\u603B\u603B\u8868"), U("\u76EE\u5F55"), U("\u4F7F\u7528\u8BF4\u660E"), U("\u6CD5\u5B9A\u8282\u5047\u65E5"), U("Delay\u5F02\u5E38\u8FFD\u8E2A"), U("AOI\u5149\u5B66\u9009\u578B\u8BA1\u7B97"), U("\u9762\u9635\u591A\u76F8\u673A\u8282\u62CD\u4E0E\u5B58\u56FE"), U("\u7EBF\u626B\u5149\u5B66\u4E0E\u5B58\u50A8\u8BA1\u7B97"), U("RFQ\u8BC4\u5BA1\u770B\u677F"), U("RFQ\u6807\u51C6\u5E94\u7B54\u5E93"), UNDO_SNAP_NAME
            IsSystemHelperSheet = True
        Case Else
            IsSystemHelperSheet = False
    End Select
End Function

Public Sub Excel_SplitByColumn()
    Dim ws As Worksheet, newWs As Worksheet
    Dim newWb As Workbook
    Dim colIdx As Long, lastR As Long, lastC As Long, r As Long, dstR As Long
    Dim modeStr As String, outDir As String, k As Variant, keyVal As String, safeName As String
    Dim dict As Object
    
    On Error GoTo ErrHandler
    Set ws = ActiveSheet
    colIdx = ActiveCell.Column
    modeStr = InputBox(U("\u5C06\u6309\u5F53\u524D\u9009\u4E2D\u5217\uFF08\u7B2C ") & colIdx & U(" \u5217\uFF1A") & ws.Cells(1, colIdx).Text & U("\uFF09\u8FDB\u884C\u62C6\u5206\u3002") & vbCrLf & _
                       U("\u8BF7\u8F93\u5165\u62C6\u5206\u6A21\u5F0F\uFF1A") & vbCrLf & _
                       U("  1 = \u62C6\u5206\u4E3A\u5F53\u524D\u5DE5\u4F5C\u7C3F\u5185\u7684\u591A\u4E2A Sheet") & vbCrLf & _
                       U("  2 = \u62C6\u5206\u4E3A\u72EC\u7ACB\u7684 .xlsx \u5DE5\u4F5C\u7C3F\u6587\u4EF6"), U("DFM \u5DE5\u5177\u7BB1 - \u6309\u5217\u62C6\u8868"), "1")
    If Trim(modeStr) = "" Then Exit Sub
    
    lastR = ws.Cells(ws.Rows.Count, colIdx).End(xlUp).Row
    lastC = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastR < 2 Then
        MsgBox U("\u5F53\u524D\u5217\u6709\u6548\u6570\u636E\u4E0D\u8DB3 2 \u884C\uFF0C\u65E0\u6CD5\u62C6\u5206\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    Set dict = CreateObject("Scripting.Dictionary")
    For r = 2 To lastR
        keyVal = Trim(CStr(ws.Cells(r, colIdx).Text))
        If keyVal = "" Then keyVal = U("\u672A\u5206\u7C7B")
        dict(keyVal) = True
    Next r
    
    If Trim(modeStr) = "2" Then
        outDir = ActiveWorkbook.Path
        If outDir = "" Then
            MsgBox U("\u8BF7\u5148\u4FDD\u5B58\u5F53\u524D\u5DE5\u4F5C\u7C3F\u540E\u518D\u4F7F\u7528\u300C\u62C6\u5206\u4E3A\u72EC\u7ACB\u6587\u4EF6\u300D\u6A21\u5F0F\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
            Exit Sub
        End If
        outDir = outDir & U("\DFM_\u62C6\u5206\u7ED3\u679C_") & Format(Now, "yyyymmdd_hhnnss") & "\"
        MkDir outDir
    End If
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    For Each k In dict.Keys
        safeName = Left(SanitizeFileName(CStr(k)), 30)
        If Trim(modeStr) = "1" Then
            On Error Resume Next
            ActiveWorkbook.Worksheets(safeName).Delete
            On Error GoTo ErrHandler
            Set newWs = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
            newWs.Name = safeName
        Else
            Set newWb = Workbooks.Add(xlWBATWorksheet)
            Set newWs = newWb.Worksheets(1)
            newWs.Name = safeName
        End If
        
        ws.Range(ws.Cells(1, 1), ws.Cells(1, lastC)).Copy newWs.Cells(1, 1)
        dstR = 2
        For r = 2 To lastR
            keyVal = Trim(CStr(ws.Cells(r, colIdx).Text))
            If keyVal = "" Then keyVal = U("\u672A\u5206\u7C7B")
            If keyVal = CStr(k) Then
                ws.Range(ws.Cells(r, 1), ws.Cells(r, lastC)).Copy newWs.Cells(dstR, 1)
                dstR = dstR + 1
            End If
        Next r
        newWs.Columns.AutoFit
        
        If Trim(modeStr) = "2" Then
            newWb.SaveAs Filename:=outDir & safeName & ".xlsx", FileFormat:=xlOpenXMLWorkbook
            newWb.Close False
        End If
    Next k
    
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    If Trim(modeStr) = "1" Then
        MsgBox U("\u5DF2\u6309\u300C") & ws.Cells(1, colIdx).Text & U("\u300D\u62C6\u5206\u4E3A ") & dict.Count & U(" \u5F20\u5DE5\u4F5C\u8868\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Else
        MsgBox U("\u5DF2\u62C6\u5206\u4E3A ") & dict.Count & U(" \u4E2A\u72EC\u7ACB .xlsx \u6587\u4EF6\uFF0C\u4FDD\u5B58\u8DEF\u5F84\uFF1A") & vbCrLf & outDir, vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    End If
    Exit Sub
ErrHandler:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox U("\u6309\u5217\u62C6\u8868\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_BatchAddPrefixSuffix()
    Dim rng As Range, cell As Range
    Dim pfx As String, sfx As String
    Dim cnt As Long
    
    On Error GoTo ErrHandler
    If TypeName(Selection) <> "Range" Then Exit Sub
    pfx = InputBox(U("\u8BF7\u8F93\u5165\u8981\u6279\u91CF\u6DFB\u52A0\u7684\u3010\u524D\u7F00\u3011\uFF08\u4E0D\u52A0\u8BF7\u76F4\u63A5\u70B9\u786E\u5B9A\u7559\u7A7A\uFF09\uFF1A"), U("DFM \u5DE5\u5177\u7BB1 - \u6279\u91CF\u524D\u540E\u7F00"), "")
    sfx = InputBox(U("\u8BF7\u8F93\u5165\u8981\u6279\u91CF\u6DFB\u52A0\u7684\u3010\u540E\u7F00\u3011\uFF08\u4F8B\u5982 mm\u3001\u53F0\uFF1B\u4E0D\u52A0\u8BF7\u7559\u7A7A\uFF09\uFF1A"), U("DFM \u5DE5\u5177\u7BB1 - \u6279\u91CF\u524D\u540E\u7F00"), "")
    If pfx = "" And sfx = "" Then Exit Sub
    
    Set rng = Intersect(Selection, ActiveSheet.UsedRange)
    If rng Is Nothing Then Set rng = Selection
    
    SaveUndoSnapshot ActiveSheet, U("\u6279\u91CF\u524D\u540E\u7F00")
    Application.ScreenUpdating = False
    cnt = 0
    For Each cell In rng
        If Not cell.HasFormula And Trim(CStr(cell.Value)) <> "" Then
            cell.Value = pfx & CStr(cell.Value) & sfx
            cnt = cnt + 1
        End If
    Next cell
    Application.ScreenUpdating = True
    MsgBox U("\u5DF2\u5B8C\u6210 ") & cnt & U(" \u4E2A\u5355\u5143\u683C\u7684\u6279\u91CF\u524D\u540E\u7F00\u6DFB\u52A0\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u6279\u91CF\u524D\u540E\u7F00\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_FormulasToValues()
    Dim rng As Range
    On Error GoTo ErrHandler
    If TypeName(Selection) <> "Range" Then Exit Sub
    If Selection.Cells.CountLarge = 1 Then
        If MsgBox(U("\u5F53\u524D\u4EC5\u9009\u4E2D 1 \u4E2A\u5355\u5143\u683C\uFF0C\u662F\u5426\u5C06\u6574\u5F20\u5DE5\u4F5C\u8868\u6240\u6709\u516C\u5F0F\u8F6C\u4E3A\u7EAF\u6570\u503C\uFF1F"), vbYesNo + vbQuestion, U("DFM \u5DE5\u5177\u7BB1")) <> vbYes Then Exit Sub
        Set rng = ActiveSheet.UsedRange
    Else
        Set rng = Selection
    End If
    SaveUndoSnapshot ActiveSheet, U("\u516C\u5F0F\u8F6C\u6570\u503C")
    Application.ScreenUpdating = False
    rng.Value = rng.Value
    Application.ScreenUpdating = True
    MsgBox U("\u5DF2\u5C06\u9009\u4E2D\u533A\u57DF\u7684\u516C\u5F0F\u8F6C\u6362\u4E3A\u7EAF\u6570\u503C\uFF08\u539F\u6709\u683C\u5F0F\u5DF2\u5B8C\u6574\u4FDD\u7559\uFF09\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u516C\u5F0F\u8F6C\u6570\u503C\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_InsertDynamicSeq()
    Dim ws As Worksheet
    Dim startCell As Range, selRng As Range, workRng As Range, c As Range
    Dim startR As Long, endR As Long, colIdx As Long, anchorR As Long
    Dim defaultCnt As Long, subCnt As Long, r As Long, usedLastR As Long
    Dim colLetter As String, modeChoice As String, defaultMode As String
    Dim userCnt As String, curFml As String
    Dim isWholeCol As Boolean, prevCalc As XlCalculation
    
    On Error GoTo ErrHandler
    InitDFMEventListener
    Set ws = ActiveSheet
    Set startCell = ActiveCell
    Set selRng = Selection
    startR = startCell.Row
    colIdx = startCell.Column
    colLetter = Split(startCell.Address(True, False), "$")(0)
    isWholeCol = (selRng.Rows.Count >= 10000 Or selRng.Rows.Count = ws.Rows.Count)
    
    ' 104
    usedLastR = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If usedLastR > 50000 Then
        On Error Resume Next
        Dim lastDataCell As Range
        Set lastDataCell = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
        If Not lastDataCell Is Nothing Then usedLastR = lastDataCell.Row Else usedLastR = 0
        On Error GoTo ErrHandler
    End If
    
    defaultMode = "1"
    curFml = CStr(startCell.Formula)
    If Not isWholeCol Then
        If IsNumeric(startCell.Value) And Not IsEmpty(startCell.Value) Then
            defaultMode = "2"
        ElseIf InStr(1, curFml, "COUNT($", vbTextCompare) > 0 Or InStr(1, curFml, "MATCH(9E+307", vbTextCompare) > 0 Then
            defaultMode = "2"
        End If
    End If
    
    modeChoice = InputBox( _
        U("\u8BF7\u9009\u62E9\u52A8\u6001\u8FDE\u7EED\u5E8F\u53F7\u6A21\u5F0F\uFF08\u5F53\u524D\u5217\uFF1A") & colLetter & IIf(isWholeCol, U(" \u6574\u5217 \u00B7 \u5DF2\u542F\u7528\u9632\u5361\u6B7B\u4FDD\u62A4"), " " & startCell.Address(False, False)) & U("\uFF09\uFF1A") & vbCrLf & _
        U("  1 = \u751F\u6210 1\u7EA7\u8FDE\u7EED\u5E8F\u53F7\uFF081, 2, 3...\uFF0C\u5220\u884C/\u63D2\u884C\u81EA\u52A8\u8FDE\u7EED\uFF09") & vbCrLf & _
        U("  2 = \u5728\u5F53\u524D\u683C\u4E0B\u65B9\u63D2\u5165 2\u7EA7\u5B50\u5E8F\u53F7\uFF081.1 ~ 1.XX\uFF0C\u652F\u6301\u968F\u65F6\u6269\u5C55\uFF09") & vbCrLf & _
        U("  3 = \u5C06\u5F53\u524D\u9009\u4E2D\u7684\u5355\u5143\u683C\u4E00\u952E\u5207\u6362\u4E3A 1\u7EA7 / 2\u7EA7\u5E8F\u53F7\uFF08\u4E0D\u63D2\u884C\uFF0C\u539F\u5730\u8F6C\u6362\uFF09"), _
        U("DFM \u5DE5\u5177\u7BB1 - \u591A\u7EA7\u52A8\u6001\u5E8F\u53F7"), defaultMode)
    modeChoice = Trim(modeChoice)
    If modeChoice = "" Then Exit Sub
    
    If modeChoice = "1" Then
        If isWholeCol Then
            ' 112
            If Trim(CStr(ws.Cells(1, colIdx).Value)) <> "" And Not IsNumeric(ws.Cells(1, colIdx).Value) Then
                startR = 2
            Else
                startR = 1
            End If
            endR = usedLastR
            If endR < startR Then
                userCnt = InputBox(U("\u60A8\u9009\u4E2D\u4E86\u6574\u5217 ") & colLetter & ":" & colLetter & U("\uFF08\u5F53\u524D\u4E3A\u7A7A\u8868\uFF09\uFF0C\u4E3A\u9632\u6B62\u751F\u6210 104 \u4E07\u884C\u5361\u6B7B\uFF0C\u8BF7\u8F93\u5165\u8981\u4ECE\u7B2C ") & startR & U(" \u884C\u8D77\u751F\u6210\u7684\u5E8F\u53F7\u884C\u6570\uFF1A"), U("DFM \u9632\u5446\u4FDD\u62A4 - 1\u7EA7\u5E8F\u53F7"), "50")
                If Trim(userCnt) = "" Then Exit Sub
                defaultCnt = CLng(Val(userCnt))
                If defaultCnt < 1 Then Exit Sub
                If defaultCnt > 5000 Then defaultCnt = 5000
                endR = startR + defaultCnt - 1
            End If
        ElseIf selRng.Rows.Count > 1 Then
            startR = selRng.Row
            endR = selRng.Row + selRng.Rows.Count - 1
        Else
            endR = usedLastR
            If endR <= startR Then
                userCnt = InputBox(U("\u4ECE ") & startCell.Address(False, False) & U(" \u5F00\u59CB\u751F\u6210 1\u7EA7\u52A8\u6001\u5E8F\u53F7\uFF1A") & vbCrLf & _
                                   U("\u8BF7\u8F93\u5165\u8981\u751F\u6210\u7684\u603B\u884C\u6570\uFF1A"), U("DFM \u5DE5\u5177\u7BB1 - 1\u7EA7\u5E8F\u53F7"), "15")
                If Trim(userCnt) = "" Then Exit Sub
                defaultCnt = CLng(Val(userCnt))
                If defaultCnt < 1 Then Exit Sub
                If defaultCnt > 5000 Then defaultCnt = 5000
                endR = startR + defaultCnt - 1
            End If
        End If
        
        ' 5000
        If (endR - startR + 1) > 5000 Then
            If MsgBox(U("\u68C0\u6D4B\u5230\u9009\u533A\u8D85\u8FC7 5000 \u884C\uFF0C\u4E3A\u907F\u514D Excel \u5361\u6B7B\u5DF2\u81EA\u52A8\u622A\u65AD\u81F3 5000 \u884C\uFF08") & colLetter & startR & ":" & colLetter & (startR + 4999) & U("\uFF09\u3002\u662F\u5426\u7EE7\u7EED\uFF1F"), vbYesNo + vbExclamation, U("DFM \u9632\u5446\u4FDD\u62A4")) <> vbYes Then Exit Sub
            endR = startR + 4999
        End If
        
        SaveUndoSnapshot ActiveSheet, U("\u591A\u7EA7\u52A8\u6001\u5E8F\u53F7")
        prevCalc = Application.Calculation
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
        
        ws.Cells(startR, colIdx).NumberFormat = "General"
        ws.Cells(startR, colIdx).Formula = "=1"
        For r = startR + 1 To endR
            ws.Cells(r, colIdx).NumberFormat = "General"
            ws.Cells(r, colIdx).Formula = "=COUNT($" & colLetter & "$" & startR & ":" & colLetter & (r - 1) & ")+1"
        Next r
        With ws.Range(ws.Cells(startR, colIdx), ws.Cells(endR, colIdx))
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
        
        Application.Calculation = prevCalc
        Application.EnableEvents = True
        Application.ScreenUpdating = True
        MsgBox U("\u5DF2\u4ECE ") & colLetter & startR & U(" \u81F3 ") & colLetter & endR & U(" \u751F\u6210 1\u7EA7\u52A8\u6001\u5E8F\u53F7\uFF08\u5171 ") & (endR - startR + 1) & U(" \u884C\uFF09\uFF01") & vbCrLf & _
               U("\u63D0\u793A\uFF1A\u70B9\u51FB\u4EFB\u610F\u4E00\u7EA7\u5E8F\u53F7\u540E\u518D\u6B21\u70B9\u3010\u52A8\u6001\u5E8F\u53F7\u3011\u9009 2\uFF0C\u5373\u53EF\u63D2\u5165 1.1 ~ 1.XX \u4E8C\u7EA7\u5B50\u9879\uFF0C\u4E14\u4E0B\u65B9\u81EA\u52A8\u91CD\u6392\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
               
    ElseIf modeChoice = "2" Then
        anchorR = FindSeqAnchorRow(ws, colIdx, startR)
        If anchorR = 0 Then
            MsgBox U("\u672A\u5728\u5F53\u524D\u5217\u4E0A\u65B9\u627E\u5230\u6709\u6548\u7684 1\u7EA7\u6570\u5B57\u5E8F\u53F7\uFF01\u8BF7\u5148\u751F\u6210\u6216\u9009\u4E2D 1\u7EA7\u5E8F\u53F7\u5355\u5143\u683C\uFF08\u5982 1\u30012\uFF09\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
            Exit Sub
        End If
        userCnt = InputBox(U("\u5C06\u5728 ") & startCell.Address(False, False) & U(" \u4E0B\u65B9\u63D2\u5165 2\u7EA7\u5B50\u5E8F\u53F7\uFF08\u5982 1.1, 1.2...\uFF09\uFF1A") & vbCrLf & _
                           U("\u8BF7\u8F93\u5165\u8981\u63D2\u5165\u7684 2\u7EA7\u5B50\u9879\u884C\u6570\uFF1A"), U("DFM \u5DE5\u5177\u7BB1 - \u63D2\u51652\u7EA7\u5E8F\u53F7"), "3")
        If Trim(userCnt) = "" Then Exit Sub
        subCnt = CLng(Val(userCnt))
        If subCnt < 1 Or subCnt > 200 Then Exit Sub
        
        SaveUndoSnapshot ActiveSheet, U("\u591A\u7EA7\u52A8\u6001\u5E8F\u53F7")
        prevCalc = Application.Calculation
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
        ws.Rows((startR + 1) & ":" & (startR + subCnt)).Insert Shift:=xlDown
        For r = startR + 1 To startR + subCnt
            ws.Cells(r, colIdx).NumberFormat = "General"
            ws.Cells(r, colIdx).Formula = BuildLevel2SeqFormula(colLetter, anchorR, r)
            ws.Cells(r, colIdx).HorizontalAlignment = xlCenter
            ws.Cells(r, colIdx).VerticalAlignment = xlCenter
        Next r
        Application.Calculation = prevCalc
        Application.EnableEvents = True
        Application.ScreenUpdating = True
        MsgBox U("\u5DF2\u5728 ") & colLetter & (startR + 1) & ":" & colLetter & (startR + subCnt) & U(" \u63D2\u5165 ") & subCnt & U(" \u884C 2\u7EA7\u52A8\u6001\u5E8F\u53F7\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
               
    ElseIf modeChoice = "3" Then
        ' 3 UsedRange
        Set workRng = Intersect(selRng, ws.UsedRange)
        If workRng Is Nothing Then Exit Sub
        If workRng.Cells.CountLarge > 5000 Then
            MsgBox U("\u9009\u533A\u8FC7\u5927\uFF08\u8D85\u8FC7 5000 \u683C\uFF09\uFF0C\u8BF7\u6846\u9009\u9700\u8981\u8F6C\u6362\u7684\u5177\u4F53\u5E8F\u53F7\u533A\u57DF\u540E\u518D\u6267\u884C\u6A21\u5F0F 3\u3002"), vbExclamation, U("DFM \u9632\u5446\u4FDD\u62A4")
            Exit Sub
        End If
        anchorR = FindSeqAnchorRow(ws, colIdx, workRng.Row)
        If anchorR = 0 Or workRng.Row <= anchorR Then
            MsgBox U("\u8BF7\u9009\u4E2D 1\u7EA7\u9996\u884C\u4E0B\u65B9\u7684\u5355\u5143\u683C\u8FDB\u884C 1\u7EA7/2\u7EA7 \u5207\u6362\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
            Exit Sub
        End If
        SaveUndoSnapshot ActiveSheet, U("\u591A\u7EA7\u52A8\u6001\u5E8F\u53F7")
        prevCalc = Application.Calculation
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
        For Each c In workRng.Cells
            If c.Column = colIdx And c.Row > anchorR Then
                If InStr(1, CStr(c.Formula), "MATCH(9E+307", vbTextCompare) > 0 Then
                    c.NumberFormat = "General"
                    c.Formula = "=COUNT($" & colLetter & "$" & anchorR & ":" & colLetter & (c.Row - 1) & ")+1"
                Else
                    c.NumberFormat = "General"
                    c.Formula = BuildLevel2SeqFormula(colLetter, anchorR, c.Row)
                End If
                c.HorizontalAlignment = xlCenter
                c.VerticalAlignment = xlCenter
            End If
        Next c
        Application.Calculation = prevCalc
        Application.EnableEvents = True
        Application.ScreenUpdating = True
        MsgBox U("\u5DF2\u5B8C\u6210\u9009\u4E2D\u533A\u57DF\u7684 1\u7EA7 / 2\u7EA7\u5E8F\u53F7\u5207\u6362\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    End If
    RegisterUndoAction
    Exit Sub
ErrHandler:
    On Error Resume Next
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox U("\u751F\u6210\u52A8\u6001\u5E8F\u53F7\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Function FindSeqAnchorRow(ByVal ws As Worksheet, ByVal colIdx As Long, ByVal curRow As Long) As Long
    Dim r As Long, f As String
    FindSeqAnchorRow = 0
    For r = curRow To 1 Step -1
        f = CStr(ws.Cells(r, colIdx).Formula)
        If f = "=1" Then
            FindSeqAnchorRow = r
            Exit Function
        ElseIf InStr(1, f, "COUNT($", vbTextCompare) > 0 Or InStr(1, f, "MATCH(9E+307", vbTextCompare) > 0 Then
            ' ---
            FindSeqAnchorRow = r
        ElseIf IsNumeric(ws.Cells(r, colIdx).Value) And Not IsEmpty(ws.Cells(r, colIdx).Value) Then
            FindSeqAnchorRow = r
        ElseIf FindSeqAnchorRow > 0 And Trim(CStr(ws.Cells(r, colIdx).Value)) = "" Then
            Exit Function
        End If
    Next r
End Function

Private Function BuildLevel2SeqFormula(ByVal colLetter As String, ByVal anchorR As Long, ByVal curR As Long) As String
    Dim rngRef As String
    rngRef = "$" & colLetter & "$" & anchorR & ":" & colLetter & (curR - 1)
    BuildLevel2SeqFormula = "=INDEX(" & rngRef & ",MATCH(9E+307," & rngRef & "))&"".""&COUNTA(INDEX(" & rngRef & ",MATCH(9E+307," & rngRef & ")):" & colLetter & (curR - 1) & ")"
End Function

' ============================================================================
' 4B. / /
' ============================================================================
Private Sub EnsureCNHolidaySheet(ByVal wb As Workbook)
    Dim hws As Worksheet
    Dim hols(0 To 60) As Variant, mks As Variant
    Dim i As Long
    
    On Error Resume Next
    Set hws = wb.Worksheets(U("\u6CD5\u5B9A\u8282\u5047\u65E5"))
    On Error GoTo 0
    If Not hws Is Nothing Then Exit Sub
    
    Set hws = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    hws.Name = U("\u6CD5\u5B9A\u8282\u5047\u65E5")
    
    hws.Range("A1").Value = U("\u6CD5\u5B9A\u653E\u5047\u65E5(\u4F11)")
    hws.Range("B1").Value = U("\u8282\u65E5\u8BF4\u660E")
    hws.Range("C1").Value = U("\u8C03\u4F11\u8865\u73ED\u65E5(\u73ED)")
    hws.Range("D1").Value = U("\u8865\u73ED\u8BF4\u660E")
    hws.Range("E1").Value = U("\u7EF4\u62A4\u63D0\u793A\uFF1A\u6BCF\u5E7411\u6708\u56FD\u52A1\u9662\u516C\u5E03\u6B21\u5E74\u653E\u5047\u5B89\u6392\u540E\uFF0C\u76F4\u63A5\u5728\u672C\u8868\u4E0B\u65B9\u7EED\u586B\u65E5\u671F\uFF0C\u5168\u7C3F\u5236\u5907\u8BA1\u5212\u7ACB\u5373\u81EA\u52A8\u8BC6\u522B\u3010\u4F11/\u73ED\u3011\uFF01")
    
    With hws.Range("A1:D1")
        .Font.Name = FONT_MAIN: .Font.Size = 10: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = C_NAVY
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    hws.Range("E1").Font.Name = FONT_MAIN: hws.Range("E1").Font.Size = 9.5: hws.Range("E1").Font.Color = RGB(255, 59, 48)
    hws.Rows(1).RowHeight = 24
    
    ' 202620257+ 20272026115
    hols(0) = Array("2026/1/1", U("2026\u5143\u65E6"))
    hols(1) = Array("2026/1/2", U("2026\u5143\u65E6"))
    hols(2) = Array("2026/1/3", U("2026\u5143\u65E6"))
    hols(3) = Array("2026/2/15", U("2026\u6625\u8282"))
    hols(4) = Array("2026/2/16", U("2026\u6625\u8282"))
    hols(5) = Array("2026/2/17", U("2026\u6625\u8282"))
    hols(6) = Array("2026/2/18", U("2026\u6625\u8282"))
    hols(7) = Array("2026/2/19", U("2026\u6625\u8282"))
    hols(8) = Array("2026/2/20", U("2026\u6625\u8282"))
    hols(9) = Array("2026/2/21", U("2026\u6625\u8282"))
    hols(10) = Array("2026/2/22", U("2026\u6625\u8282"))
    hols(11) = Array("2026/2/23", U("2026\u6625\u8282"))
    hols(12) = Array("2026/4/4", U("2026\u6E05\u660E"))
    hols(13) = Array("2026/4/5", U("2026\u6E05\u660E"))
    hols(14) = Array("2026/4/6", U("2026\u6E05\u660E"))
    hols(15) = Array("2026/5/1", U("2026\u52B3\u52A8\u8282"))
    hols(16) = Array("2026/5/2", U("2026\u52B3\u52A8\u8282"))
    hols(17) = Array("2026/5/3", U("2026\u52B3\u52A8\u8282"))
    hols(18) = Array("2026/5/4", U("2026\u52B3\u52A8\u8282"))
    hols(19) = Array("2026/5/5", U("2026\u52B3\u52A8\u8282"))
    hols(20) = Array("2026/6/19", U("2026\u7AEF\u5348"))
    hols(21) = Array("2026/6/20", U("2026\u7AEF\u5348"))
    hols(22) = Array("2026/6/21", U("2026\u7AEF\u5348"))
    hols(23) = Array("2026/9/25", U("2026\u4E2D\u79CB"))
    hols(24) = Array("2026/9/26", U("2026\u4E2D\u79CB"))
    hols(25) = Array("2026/9/27", U("2026\u4E2D\u79CB"))
    hols(26) = Array("2026/10/1", U("2026\u56FD\u5E86"))
    hols(27) = Array("2026/10/2", U("2026\u56FD\u5E86"))
    hols(28) = Array("2026/10/3", U("2026\u56FD\u5E86"))
    hols(29) = Array("2026/10/4", U("2026\u56FD\u5E86"))
    hols(30) = Array("2026/10/5", U("2026\u56FD\u5E86"))
    hols(31) = Array("2026/10/6", U("2026\u56FD\u5E86"))
    hols(32) = Array("2026/10/7", U("2026\u56FD\u5E86"))
    hols(33) = Array("2027/1/1", U("2027\u5143\u65E6"))
    hols(34) = Array("2027/1/2", U("2027\u5143\u65E6"))
    hols(35) = Array("2027/1/3", U("2027\u5143\u65E6"))
    hols(36) = Array("2027/2/6", U("2027\u6625\u8282"))
    hols(37) = Array("2027/2/7", U("2027\u6625\u8282"))
    hols(38) = Array("2027/2/8", U("2027\u6625\u8282"))
    hols(39) = Array("2027/2/9", U("2027\u6625\u8282"))
    hols(40) = Array("2027/2/10", U("2027\u6625\u8282"))
    hols(41) = Array("2027/2/11", U("2027\u6625\u8282"))
    hols(42) = Array("2027/2/12", U("2027\u6625\u8282"))
    hols(43) = Array("2027/2/13", U("2027\u6625\u8282"))
    hols(44) = Array("2027/4/3", U("2027\u6E05\u660E"))
    hols(45) = Array("2027/4/4", U("2027\u6E05\u660E"))
    hols(46) = Array("2027/4/5", U("2027\u6E05\u660E"))
    hols(47) = Array("2027/5/1", U("2027\u52B3\u52A8\u8282"))
    hols(48) = Array("2027/5/2", U("2027\u52B3\u52A8\u8282"))
    hols(49) = Array("2027/5/3", U("2027\u52B3\u52A8\u8282"))
    hols(50) = Array("2027/5/4", U("2027\u52B3\u52A8\u8282"))
    hols(51) = Array("2027/5/5", U("2027\u52B3\u52A8\u8282"))
    hols(52) = Array("2027/6/9", U("2027\u7AEF\u5348"))
    hols(53) = Array("2027/9/15", U("2027\u4E2D\u79CB"))
    hols(54) = Array("2027/10/1", U("2027\u56FD\u5E86"))
    hols(55) = Array("2027/10/2", U("2027\u56FD\u5E86"))
    hols(56) = Array("2027/10/3", U("2027\u56FD\u5E86"))
    hols(57) = Array("2027/10/4", U("2027\u56FD\u5E86"))
    hols(58) = Array("2027/10/5", U("2027\u56FD\u5E86"))
    hols(59) = Array("2027/10/6", U("2027\u56FD\u5E86"))
    hols(60) = Array("2027/10/7", U("2027\u56FD\u5E86"))
    For i = 0 To UBound(hols)
        hws.Cells(i + 2, 1).Value = CDate(hols(i)(0))
        hws.Cells(i + 2, 1).NumberFormat = "yyyy/m/d"
        hws.Cells(i + 2, 2).Value = hols(i)(1)
    Next i
    
    ' 2026 + 2027
    mks = Array( _
        Array("2026/1/4", U("2026\u5143\u65E6\u8865\u73ED(\u5468\u65E5)")), _
        Array("2026/2/14", U("2026\u6625\u8282\u8865\u73ED(\u5468\u516D)")), Array("2026/2/28", U("2026\u6625\u8282\u8865\u73ED(\u5468\u516D)")), _
        Array("2026/5/9", U("2026\u52B3\u52A8\u8282\u8865\u73ED(\u5468\u516D)")), _
        Array("2026/9/20", U("2026\u56FD\u5E86\u8865\u73ED(\u5468\u65E5)")), Array("2026/10/10", U("2026\u56FD\u5E86\u8865\u73ED(\u5468\u516D)")), _
        Array("2027/1/31", U("2027\u6625\u8282\u8865\u73ED(\u5468\u65E5)")), Array("2027/2/14", U("2027\u6625\u8282\u8865\u73ED(\u5468\u65E5)")), _
        Array("2027/5/8", U("2027\u52B3\u52A8\u8282\u8865\u73ED(\u5468\u516D)")), _
        Array("2027/9/26", U("2027\u56FD\u5E86\u8865\u73ED(\u5468\u65E5)")), Array("2027/10/9", U("2027\u56FD\u5E86\u8865\u73ED(\u5468\u516D)")) _
    )
    For i = 0 To UBound(mks)
        hws.Cells(i + 2, 3).Value = CDate(mks(i)(0))
        hws.Cells(i + 2, 3).NumberFormat = "yyyy/m/d"
        hws.Cells(i + 2, 4).Value = mks(i)(1)
    Next i
    
    With hws.Range("A2:D" & (UBound(hols) + 2))
        .Font.Name = FONT_MAIN: .Font.Size = 9.5
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ApplyAppleExcelBorders hws.Range("A2:D" & (UBound(hols) + 2))
    hws.Columns("A:D").ColumnWidth = 18
    hws.Columns("E").ColumnWidth = 56
End Sub

Public Sub Excel_CreateMasterSchedule()
    Dim wb As Workbook, ws As Worksheet
    Dim projName As String, stStr As String, etStr As String
    Dim dStart As Date, dEnd As Date
    Dim totalDays As Long, viewCols As Long, maxOffset As Long
    Dim r As Long, c As Long, i As Long, lastRow As Long, colEnd As Long
    Dim colLet As String
    Dim sb As Shape, btnToday As Shape
    Dim sbLeft As Double, sbTop As Double, sbWidth As Double, sbHeight As Double
    Dim ganttRng As Range, wkRng As Range, fc As FormatCondition
    Dim stages As Variant, sIdx As Long
    Dim items(0 To 67) As Variant, itIdx As Long, stageStartR As Long
    Dim curItem As Variant
    Dim edgeIdx As Variant
    
    On Error GoTo ErrHandler
    Set wb = ActiveWorkbook
    
    projName = InputBox(U("\u8BF7\u8F93\u5165\u9879\u76EE\u540D\u79F0\uFF08\u7528\u4E8E\u9876\u90E8\u6807\u9898\u4E0E\u5DE5\u4F5C\u8868\u540D\uFF09\uFF1A"), U("DFM \u4E00\u952E\u751F\u6210\u5236\u5907\u8BA1\u5212\u8868 - \u7B2C1\u6B65"), U("XXX-XXX-XXX \u5236\u5907\u8BA1\u5212"))
    projName = Trim(projName)
    If projName = "" Then Exit Sub
    
    stStr = InputBox(U("\u8BF7\u8F93\u5165\u9879\u76EE\u5F00\u59CB\u65E5\u671F ST\uFF08\u4FEE\u6539\u8868\u5185 B2 \u53EF\u968F\u65F6\u8054\u52A8\u6574\u8868\u65F6\u95F4\u8F74\uFF09\uFF1A"), U("DFM \u5236\u5907\u8BA1\u5212\u8868 - \u7B2C2\u6B65\uFF1A\u5F00\u59CB\u65E5\u671F"), Format(Date, "yyyy/m/d"))
    stStr = Trim(stStr)
    If stStr = "" Or Not IsDate(stStr) Then Exit Sub
    dStart = CDate(stStr)
    
    etStr = InputBox(U("\u8BF7\u8F93\u5165\u9879\u76EE\u7ED3\u675F\u65E5\u671F ET\uFF08\u6216\u76F4\u63A5\u8F93\u5165\u603B\u5929\u6570\uFF0C\u5982 100\uFF09\uFF1A"), U("DFM \u5236\u5907\u8BA1\u5212\u8868 - \u7B2C3\u6B65\uFF1A\u7ED3\u675F\u65E5\u671F"), Format(dStart + 99, "yyyy/m/d"))
    etStr = Trim(etStr)
    If etStr = "" Then Exit Sub
    If IsNumeric(etStr) Then
        totalDays = CLng(Val(etStr))
        If totalDays < 7 Then totalDays = 7
        dEnd = dStart + totalDays - 1
    ElseIf IsDate(etStr) Then
        dEnd = CDate(etStr)
        If dEnd < dStart Then dEnd = dStart + 29
        totalDays = CLng(dEnd - dStart) + 1
    Else
        MsgBox U("\u7ED3\u675F\u65E5\u671F\u683C\u5F0F\u65E0\u6548\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    ' 42 6 365
    viewCols = IIf(totalDays < 42, totalDays, 42)
    If viewCols < 21 Then viewCols = 21
    maxOffset = IIf(totalDays > viewCols, totalDays - viewCols, 30)
    colEnd = 9 + viewCols ' J(10)
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    EnsureCNHolidaySheet wb
    Set ws = wb.Worksheets.Add(After:=wb.ActiveSheet)
    On Error Resume Next
    ws.Name = SanitizeFileName(Left(projName, 26))
    If Err.Number <> 0 Then
        Err.Clear
        ws.Name = U("\u5236\u5907\u8BA1\u5212_") & Format(Now, "hhmmss")
    End If
    On Error GoTo ErrHandler
    ws.Activate
    
    ' ================= 1. (A1:I5 /) =================
    ws.Range("A1:I1").Merge
    ws.Range("A1").Value = projName
    With ws.Range("A1:I1")
        .Font.Name = FONT_MAIN: .Font.Size = 14: .Font.Bold = True: .Font.Color = RGB(15, 41, 66)
        .Interior.Color = RGB(209, 250, 229) ' ---
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ws.Rows(1).RowHeight = 30
    
    ' 4+4 H:I I /
    ws.Range("A2").Value = "ST":   ws.Range("B2").Value = dStart: ws.Range("B2").NumberFormat = "yy/m/d"
    ws.Range("A3").Value = "ET":   ws.Range("B3").Value = dEnd:   ws.Range("B3").NumberFormat = "yy/m/d"
    ws.Range("A4").Value = "RT":   ws.Range("B4").Formula = U("=IF(AND(B2<>"""",B3<>""""),IF($L$2=""\u5DE5\u4F5C\u65E5"",NETWORKDAYS(B2,B3,\u6CD5\u5B9A\u8282\u5047\u65E5!$A$2:$A$100)+COUNTIFS(\u6CD5\u5B9A\u8282\u5047\u65E5!$C$2:$C$100,"">=""&B2,\u6CD5\u5B9A\u8282\u5047\u65E5!$C$2:$C$100,""<=""&B3),B3-B2+1),0)")
    ws.Range("A5").Value = U("\u4E1A\u52A1"): ws.Range("B5").Value = ""
    
    ws.Range("C2").Value = U("\u673A\u68B0"): ws.Range("D2").Value = ""
    ws.Range("C3").Value = U("\u7535\u8DEF"): ws.Range("D3").Value = ""
    ws.Range("C4").Value = U("\u4EA7\u54C1"): ws.Range("D4").Value = ""
    ws.Range("C5").Value = U("\u9879\u76EE"): ws.Range("D5").Value = ""
    
    ws.Range("E2").Value = U("\u552E\u540E"): ws.Range("F2").Value = ""
    ws.Range("E3").Value = "PLC":  ws.Range("F3").Value = ""
    ws.Range("E4").Value = U("\u8F6F\u4EF6"): ws.Range("F4").Value = ""
    ws.Range("E5").Value = U("\u7B97\u6CD5"): ws.Range("F5").Value = ""
    
    ws.Range("G2").Value = U("\u751F\u4EA7"): ws.Range("H2:I2").Merge
    ws.Range("G3").Value = U("\u54C1\u8D28"): ws.Range("H3:I3").Merge
    ws.Range("G4").Value = U("\u5149\u5B66"): ws.Range("H4:I4").Merge
    ws.Range("G5").Value = U("\u91C7\u8D2D"): ws.Range("H5:I5").Merge
    
    With ws.Range("A2:I5")
        .Font.Name = FONT_MAIN: .Font.Size = 10: .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Interior.Color = RGB(245, 245, 247)
    End With
    For Each curItem In Array("A2:A5", "C2:C5", "E2:E5", "G2:G5")
        With ws.Range(CStr(curItem))
            .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(71, 85, 105) ' ---
        End With
    Next curItem
    ws.Range("B2:B4").Font.Bold = True
    ws.Rows("2:5").RowHeight = 22
    
    ' ================= 2. 9 (A6:I7/) =================
    ws.Range("A6:A7").Merge: ws.Range("A6").Value = U("\u5185\u5BB9")
    ws.Range("B6:B7").Merge: ws.Range("B6").Value = "ITEM"
    ws.Range("C6:C7").Merge: ws.Range("C6").Value = U("\u62C5\u5F53\u90E8\u95E8")
    ws.Range("D6:D7").Merge: ws.Range("D6").Value = "DRI"
    ws.Range("E6").Value = U("\u8BA1\u5212\u5F00\u59CB"): ws.Range("E7").Value = U("\u5B9E\u9645\u5F00\u59CB")
    ws.Range("F6").Value = U("\u8BA1\u5212\u7ED3\u675F"): ws.Range("F7").Value = U("\u5B9E\u9645\u7ED3\u675F")
    ws.Range("G6").Value = U("\u8BA1\u5212\u5468\u671F"): ws.Range("G7").Value = U("\u5B9E\u9645\u5468\u671F")
    ws.Range("H6").Value = U("\u8FDB\u5EA6\u6BD4"):   ws.Range("H7").Value = U("\u8FDB\u5EA6\u6BD4")
    ws.Range("I6").Value = U("\u8BA1\u5212"):     ws.Range("I7").Value = U("\u5B9E\u884C")
    
    With ws.Range("A6:I7")
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Bold = True
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Interior.Color = RGB(245, 245, 247)
    End With
    ws.Range("I6").Interior.Color = RGB(238, 244, 251): ws.Range("I6").Font.Color = RGB(51, 65, 85)
    ws.Range("I7").Interior.Color = RGB(240, 250, 244): ws.Range("I7").Font.Color = RGB(21, 128, 61)
    ws.Rows(6).RowHeight = 19
    ws.Rows(7).RowHeight = 19
    
    ' ================= 3. AOI +DRI10 =================
    ' : Array(, ITEM, , DRI, , )
    Dim p1S As Long, p1E As Long, p2S As Long, p2E As Long
    Dim p3S As Long, p3E As Long, p4S As Long, p4E As Long
    Dim p5S As Long, p5E As Long, p6S As Long, p6E As Long
    Dim p7S As Long, p7E As Long, p8S As Long, p8E As Long
    Dim d1 As Long, d2 As Long, d3 As Long, d4 As Long, d5 As Long, d6 As Long, d7 As Long, d8 As Long
    Dim span2 As Long, span4 As Long, span5 As Long, span6 As Long, span7 As Long
    
    ' 8100 (5% / 30% / 30% / 14% / 14% / 2% / 4% / 1%)
    d1 = Application.WorksheetFunction.Max(3, CLng(Round(totalDays * 0.05, 0)))
    d2 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 0.3#, 0)))
    d3 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 0.3#, 0)))
    d4 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 0.14, 0)))
    d5 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 0.14, 0)))
    d6 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 0.02, 0)))
    d7 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 0.04, 0)))
    d8 = Application.WorksheetFunction.Max(1, totalDays - (d1 + d2 + d3 + d4 + d5 + d6 + d7))
    
    p1S = 0:         p1E = d1 - 1
    p2S = p1E + 1:   p2E = p2S + d2 - 1
    p3S = p2E + 1:   p3E = p3S + d3 - 1
    p4S = p3E + 1:   p4E = p4S + d4 - 1
    p5S = p4E + 1:   p5E = p5S + d5 - 1
    p6S = p5E + 1:   p6E = p6S + d6 - 1
    p7S = p6E + 1:   p7E = p7S + d7 - 1
    p8S = p7E + 1:   p8E = Application.WorksheetFunction.Max(p8S, totalDays - 1)
    span2 = p2E - p2S: span4 = p4E - p4S: span5 = p5E - p5S: span6 = p6E - p6S: span7 = p7E - p7S
    
    items(0) = Array(U("\u542F\u52A8\u9636\u6BB5"), U("\u53D7\u8BA2\u5355"), U("\u4E1A\u52A1"), "$B$5", p1S, p1S + CLng(d1 * 0.4))
    items(1) = Array(U("\u542F\u52A8\u9636\u6BB5"), U("\u542F\u52A8\u4F1A"), U("\u9879\u76EE"), "$D$5", p1S + CLng(d1 * 0.4), p1E)
    items(2) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), U("1. \u673A\u68B0\u8BBE\u8BA1"), U("\u673A\u68B0"), "$D$2", p2S, p2E)
    items(3) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  1.1", U("\u673A\u68B0"), "$D$2", p2S, p2S + CLng(span2 * 0.25))
    items(4) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  1.2", U("\u673A\u68B0"), "$D$2", p2S + CLng(span2 * 0.2), p2S + CLng(span2 * 0.45))
    items(5) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  1.3", U("\u673A\u68B0"), "$D$2", p2S + CLng(span2 * 0.4), p2S + CLng(span2 * 0.65))
    items(6) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  1.4", U("\u673A\u68B0"), "$D$2", p2S + CLng(span2 * 0.6), p2S + CLng(span2 * 0.85))
    items(7) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  1.5", U("\u673A\u68B0"), "$D$2", p2S + CLng(span2 * 0.8), p2E)
    items(8) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), U("2. \u7535\u6C14\u8BBE\u8BA1"), U("\u7535\u8DEF"), "$D$3", p2S, p2E)
    items(9) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  2.1", U("\u7535\u8DEF"), "$D$3", p2S, p2S + CLng(span2 * 0.25))
    items(10) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  2.2", U("\u7535\u8DEF"), "$D$3", p2S + CLng(span2 * 0.2), p2S + CLng(span2 * 0.45))
    items(11) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  2.3", U("\u7535\u8DEF"), "$D$3", p2S + CLng(span2 * 0.4), p2S + CLng(span2 * 0.65))
    items(12) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  2.4", U("\u7535\u8DEF"), "$D$3", p2S + CLng(span2 * 0.6), p2S + CLng(span2 * 0.85))
    items(13) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  2.5", U("\u7535\u8DEF"), "$D$3", p2S + CLng(span2 * 0.8), p2E)
    items(14) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), U("3. \u5149\u5B66\u8BBE\u8BA1"), U("\u5149\u5B66"), "$H$4", p2S, p2E)
    items(15) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  3.1", U("\u5149\u5B66"), "$H$4", p2S, p2S + CLng(span2 * 0.25))
    items(16) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  3.2", U("\u5149\u5B66"), "$H$4", p2S + CLng(span2 * 0.2), p2S + CLng(span2 * 0.45))
    items(17) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  3.3", U("\u5149\u5B66"), "$H$4", p2S + CLng(span2 * 0.4), p2S + CLng(span2 * 0.65))
    items(18) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  3.4", U("\u5149\u5B66"), "$H$4", p2S + CLng(span2 * 0.6), p2S + CLng(span2 * 0.85))
    items(19) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  3.5", U("\u5149\u5B66"), "$H$4", p2S + CLng(span2 * 0.8), p2E)
    items(20) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), U("4. \u8F6F\u7B97\u8BBE\u8BA1"), U("\u8F6F\u4EF6"), "$F$4", p2S, p2E)
    items(21) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  4.1", U("\u8F6F\u4EF6"), "$F$4", p2S, p2S + CLng(span2 * 0.25))
    items(22) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  4.2", U("\u8F6F\u4EF6"), "$F$4", p2S + CLng(span2 * 0.2), p2S + CLng(span2 * 0.45))
    items(23) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  4.3", U("\u8F6F\u4EF6"), "$F$4", p2S + CLng(span2 * 0.4), p2S + CLng(span2 * 0.65))
    items(24) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  4.4", U("\u8F6F\u4EF6"), "$F$4", p2S + CLng(span2 * 0.6), p2S + CLng(span2 * 0.85))
    items(25) = Array(U("\u8BBE\u8BA1\u9636\u6BB5"), "  4.5", U("\u8F6F\u4EF6"), "$F$4", p2S + CLng(span2 * 0.8), p2E)
    items(26) = Array(U("\u91C7\u8D2D\u9636\u6BB5"), U("1. \u673A\u68B0\u7269\u6599\u91C7\u8D2D"), U("\u91C7\u8D2D"), "$H$5", p3S, p3E)
    items(27) = Array(U("\u91C7\u8D2D\u9636\u6BB5"), U("2. \u7535\u6C14\u7269\u6599\u91C7\u8D2D"), U("\u91C7\u8D2D"), "$H$5", p3S, p3E)
    items(28) = Array(U("\u91C7\u8D2D\u9636\u6BB5"), U("3. \u5149\u7B97\u7269\u6599\u91C7\u8D2D"), U("\u91C7\u8D2D"), "$H$5", p3S, p3E)
    items(29) = Array(U("\u91C7\u8D2D\u9636\u6BB5"), U("4. \u957F\u4EA4\u671F\u7269\u6599\u91C7\u8D2D"), U("\u91C7\u8D2D"), "$H$5", p3S, p3E)
    items(30) = Array(U("\u751F\u4EA7"), U("1. \u673A\u68B0\u88C5\u914D"), U("\u751F\u4EA7"), "$H$2", p4S, p4E)
    items(31) = Array(U("\u751F\u4EA7"), "  1.1", U("\u751F\u4EA7"), "$H$2", p4S, p4S + CLng(span4 * 0.25))
    items(32) = Array(U("\u751F\u4EA7"), "  1.2", U("\u751F\u4EA7"), "$H$2", p4S + CLng(span4 * 0.2), p4S + CLng(span4 * 0.45))
    items(33) = Array(U("\u751F\u4EA7"), "  1.3", U("\u751F\u4EA7"), "$H$2", p4S + CLng(span4 * 0.4), p4S + CLng(span4 * 0.65))
    items(34) = Array(U("\u751F\u4EA7"), "  1.4", U("\u751F\u4EA7"), "$H$2", p4S + CLng(span4 * 0.6), p4S + CLng(span4 * 0.85))
    items(35) = Array(U("\u751F\u4EA7"), "  1.5", U("\u751F\u4EA7"), "$H$2", p4S + CLng(span4 * 0.8), p4E)
    items(36) = Array(U("\u751F\u4EA7"), U("2. \u7535\u6C14\u88C5\u914D"), U("\u751F\u4EA7"), "$H$2", p4S, p4E)
    items(37) = Array(U("\u751F\u4EA7"), "  2.1", U("\u751F\u4EA7"), "$H$2", p4S, p4S + CLng(span4 * 0.25))
    items(38) = Array(U("\u751F\u4EA7"), "  2.2", U("\u751F\u4EA7"), "$H$2", p4S + CLng(span4 * 0.2), p4S + CLng(span4 * 0.45))
    items(39) = Array(U("\u751F\u4EA7"), "  2.3", U("\u751F\u4EA7"), "$H$2", p4S + CLng(span4 * 0.4), p4S + CLng(span4 * 0.65))
    items(40) = Array(U("\u751F\u4EA7"), "  2.4", U("\u751F\u4EA7"), "$H$2", p4S + CLng(span4 * 0.6), p4S + CLng(span4 * 0.85))
    items(41) = Array(U("\u751F\u4EA7"), "  2.5", U("\u751F\u4EA7"), "$H$2", p4S + CLng(span4 * 0.8), p4E)
    items(42) = Array(U("\u8C03\u8BD5\u9636\u6BB5"), U("1. \u7535\u6C14\u8C03\u8BD5"), "PLC", "$F$3", p5S, p5E)
    items(43) = Array(U("\u8C03\u8BD5\u9636\u6BB5"), "  1.1", "PLC", "$F$3", p5S, p5S + CLng(span5 * 0.3))
    items(44) = Array(U("\u8C03\u8BD5\u9636\u6BB5"), "  1.2", "PLC", "$F$3", p5S + CLng(span5 * 0.25), p5S + CLng(span5 * 0.55))
    items(45) = Array(U("\u8C03\u8BD5\u9636\u6BB5"), "  1.3", "PLC", "$F$3", p5S + CLng(span5 * 0.5), p5S + CLng(span5 * 0.8))
    items(46) = Array(U("\u8C03\u8BD5\u9636\u6BB5"), "  1.4", "PLC", "$F$3", p5S + CLng(span5 * 0.75), p5E)
    items(47) = Array(U("\u8C03\u8BD5\u9636\u6BB5"), U("2. \u5149\u5B66\u8C03\u8BD5"), U("\u5149\u5B66"), "$H$4", p5S, p5E)
    items(48) = Array(U("\u8C03\u8BD5\u9636\u6BB5"), "  2.1", U("\u5149\u5B66"), "$H$4", p5S, p5S + CLng(span5 * 0.5))
    items(49) = Array(U("\u8C03\u8BD5\u9636\u6BB5"), "  2.2", U("\u5149\u5B66"), "$H$4", p5S + CLng(span5 * 0.5), p5E)
    items(50) = Array(U("\u8C03\u8BD5\u9636\u6BB5"), U("3. \u8F6F\u4EF6\u8C03\u8BD5"), U("\u8F6F\u4EF6"), "$F$4", p5S, p5E)
    items(51) = Array(U("\u8C03\u8BD5\u9636\u6BB5"), "  3.1", U("\u8F6F\u4EF6"), "$F$4", p5S, p5S + CLng(span5 * 0.5))
    items(52) = Array(U("\u8C03\u8BD5\u9636\u6BB5"), "  3.2", U("\u8F6F\u4EF6"), "$F$4", p5S + CLng(span5 * 0.5), p5E)
    items(53) = Array(U("\u8C03\u8BD5\u9636\u6BB5"), U("4. \u7B97\u6CD5\u8C03\u8BD5"), U("\u7B97\u6CD5"), "$F$5", p5S, p5E)
    items(54) = Array(U("\u8C03\u8BD5\u9636\u6BB5"), "  4.1", U("\u7B97\u6CD5"), "$F$5", p5S, p5E)
    items(55) = Array("IAT", U("1. \u5185\u90E8IAT"), U("\u54C1\u8D28"), "$H$3", p6S, p6S + CLng(span6 * 0.4))
    items(56) = Array("IAT", "  1.1", U("\u54C1\u8D28"), "$H$3", p6S, p6S + CLng(span6 * 0.2))
    items(57) = Array("IAT", "  1.2", U("\u54C1\u8D28"), "$H$3", p6S + CLng(span6 * 0.2), p6S + CLng(span6 * 0.4))
    items(58) = Array("IAT", U("2. \u5BA2\u6237IAT"), U("\u9879\u76EE"), "$D$5", p6S + CLng(span6 * 0.4), p6S + CLng(span6 * 0.8))
    items(59) = Array("IAT", "  2.1", U("\u9879\u76EE"), "$D$5", p6S + CLng(span6 * 0.4), p6S + CLng(span6 * 0.6))
    items(60) = Array("IAT", "  2.2", U("\u9879\u76EE"), "$D$5", p6S + CLng(span6 * 0.6), p6S + CLng(span6 * 0.8))
    items(61) = Array("IAT", U("IAT\u6574\u6539"), U("\u9879\u76EE"), "$D$5", p6S + CLng(span6 * 0.8), p6E)
    items(62) = Array(U("\u51FA\u8D27\u51C6\u5907"), U("\u53D1\u8D27\u524D\u51C6\u5907"), U("\u751F\u4EA7"), "$H$2", p7S, p7S + CLng(span7 * 0.7))
    items(63) = Array(U("\u51FA\u8D27\u51C6\u5907"), U("  1.1\u62C6\u673A"), U("\u751F\u4EA7"), "$H$2", p7S, p7S + CLng(span7 * 0.25))
    items(64) = Array(U("\u51FA\u8D27\u51C6\u5907"), U("  1.2\u6E05\u6D01"), U("\u751F\u4EA7"), "$H$2", p7S + CLng(span7 * 0.25), p7S + CLng(span7 * 0.5))
    items(65) = Array(U("\u51FA\u8D27\u51C6\u5907"), U("  1.3\u6253\u5305"), U("\u751F\u4EA7"), "$H$2", p7S + CLng(span7 * 0.5), p7S + CLng(span7 * 0.7))
    items(66) = Array(U("\u51FA\u8D27\u51C6\u5907"), U("\u8FD0\u8F93\u81F3\u5BA2\u6237\u7AEF"), U("\u9879\u76EE"), "$D$5", p7S + CLng(span7 * 0.7), p7E)
    items(67) = Array(U("\u642C\u5165"), U("\u73B0\u573A\u642C\u5165"), U("\u552E\u540E"), "$F$2", p8S, p8E)
    
    r = 8
    stageStartR = 8
    For itIdx = 0 To UBound(items)
        curItem = items(itIdx)
        ws.Range(ws.Cells(r, 2), ws.Cells(r + 1, 2)).Merge
        ws.Range(ws.Cells(r, 3), ws.Cells(r + 1, 3)).Merge
        ws.Range(ws.Cells(r, 4), ws.Cells(r + 1, 4)).Merge
        
        ws.Cells(r, 1).Value = curItem(0)
        ws.Cells(r, 2).Value = curItem(1)
        ws.Cells(r, 3).Value = curItem(2)
        ws.Cells(r, 4).NumberFormat = "General"
        ws.Cells(r, 4).Formula = BuildScheduleDRIFormula(r)
        
        ' ( r )
        ws.Cells(r, 5).Formula = "=$B$2+" & curItem(4)
        ws.Cells(r, 6).Formula = "=$B$2+" & curItem(5)
        ws.Cells(r, 7).Formula = "=IF(AND(E" & r & "<>"""",F" & r & U("<>""""),IF($L$2=""\u5DE5\u4F5C\u65E5"",NETWORKDAYS(E") & r & ",F" & r & U(",\u6CD5\u5B9A\u8282\u5047\u65E5!$A$2:$A$100)+COUNTIFS(\u6CD5\u5B9A\u8282\u5047\u65E5!$C$2:$C$100,"">=""&E") & r & U(",\u6CD5\u5B9A\u8282\u5047\u65E5!$C$2:$C$100,""<=""&F") & r & "),F" & r & "-E" & r & "+1),0)"
        ws.Cells(r, 8).Value = 0: ws.Cells(r, 8).NumberFormat = "0%"
        ws.Cells(r, 9).Value = U("\u8BA1\u5212")
        ws.Cells(r, 9).Interior.Color = RGB(238, 244, 251): ws.Cells(r, 9).Font.Color = RGB(51, 65, 85)
        ws.Range(ws.Cells(r, 5), ws.Cells(r, 8)).Interior.Color = RGB(245, 245, 247)
        
        ' ( r+1 )
        ws.Cells(r + 1, 5).Value = ""
        ws.Cells(r + 1, 6).Value = ""
        ws.Cells(r + 1, 7).Formula = "=IF(AND(E" & (r + 1) & "<>"""",F" & (r + 1) & U("<>""""),IF($L$2=""\u5DE5\u4F5C\u65E5"",NETWORKDAYS(E") & (r + 1) & ",F" & (r + 1) & U(",\u6CD5\u5B9A\u8282\u5047\u65E5!$A$2:$A$100)+COUNTIFS(\u6CD5\u5B9A\u8282\u5047\u65E5!$C$2:$C$100,"">=""&E") & (r + 1) & U(",\u6CD5\u5B9A\u8282\u5047\u65E5!$C$2:$C$100,""<=""&F") & (r + 1) & "),F" & (r + 1) & "-E" & (r + 1) & "+1),0)"
        ws.Cells(r + 1, 8).Value = 0: ws.Cells(r + 1, 8).NumberFormat = "0%"
        ws.Cells(r + 1, 9).Value = U("\u5B9E\u884C")
        ws.Cells(r + 1, 9).Interior.Color = RGB(240, 250, 244): ws.Cells(r + 1, 9).Font.Color = RGB(21, 128, 61)
        
        ws.Range(ws.Cells(r, 5), ws.Cells(r + 1, 6)).NumberFormat = U("m\u6708d\u65E5")
        ws.Rows(r).RowHeight = 18
        ws.Rows(r + 1).RowHeight = 18
        
        ' ---
        If Left(CStr(curItem(1)), 2) <> "  " Then
            ws.Cells(r, 2).Font.Bold = True
        End If
        
        ' A
        If itIdx = UBound(items) Then
            ws.Range(ws.Cells(stageStartR, 1), ws.Cells(r + 1, 1)).Merge
        ElseIf items(itIdx + 1)(0) <> curItem(0) Then
            ws.Range(ws.Cells(stageStartR, 1), ws.Cells(r + 1, 1)).Merge
            stageStartR = r + 2
        End If
        r = r + 2
    Next itIdx
    lastRow = r - 1
    
    With ws.Range(ws.Cells(8, 1), ws.Cells(lastRow, 9))
        .Font.Name = FONT_MAIN: .Font.Size = 9.5
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ws.Range(ws.Cells(8, 1), ws.Cells(lastRow, 1)).Font.Bold = True
    ws.Range(ws.Cells(8, 2), ws.Cells(lastRow, 2)).HorizontalAlignment = xlLeft
    
    ' ================= 4. + (J1:colEnd) =================
    ' + 100% 3.6
    Dim offAddr As String, todayAddr As String
    offAddr = ws.Cells(2, colEnd).Address(True, True)
    todayAddr = ws.Cells(1, colEnd + 1).Address(True, True)
    
    ' =TODAY() 1400
    ws.Cells(1, colEnd + 1).Formula = "=TODAY()"
    ws.Cells(1, colEnd + 1).Font.Color = RGB(255, 255, 255)
    
    ws.Range("J1:M1").Merge: ws.Range("J1").Value = U("\u65F6\u95F4\u8F74\u6ED1\u5757")
    With ws.Range("J1:M1")
        .Font.Name = FONT_MAIN: .Font.Size = 9: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = C_NAVY
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ws.Range(ws.Cells(1, 14), ws.Cells(1, colEnd)).Merge
    ws.Range(ws.Cells(1, 14), ws.Cells(1, colEnd)).Interior.Color = RGB(226, 232, 240)
    
    ' 2J2:K2= | L2:N2(3)=/ | O2:colEnd-1= | colEnd2=
    ws.Range("J2:K2").Merge: ws.Range("J2").Value = U("\u6A21\u5F0F")
    With ws.Range("J2:K2")
        .Font.Name = FONT_MAIN: .Font.Size = 8.5: .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(71, 85, 105): .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    
    ws.Range("L2:N2").Merge: ws.Range("L2").Value = U("\u81EA\u7136\u65E5")
    With ws.Range("L2:N2")
        .Font.Name = FONT_MAIN: .Font.Size = 8.5: .Font.Bold = True: .Font.Color = C_NAVY
        .Interior.Color = RGB(255, 255, 255): .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Validation.Delete
        .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=U("\u81EA\u7136\u65E5,\u5DE5\u4F5C\u65E5")
    End With
    
    ws.Cells(2, colEnd).Value = 0
    ws.Cells(2, colEnd).Interior.Color = RGB(245, 245, 247)
    ws.Cells(2, colEnd).Font.Color = RGB(245, 245, 247)
    
    ws.Range(ws.Cells(2, 15), ws.Cells(2, colEnd - 1)).Merge
    ws.Cells(2, 15).Formula = U("=""  \u89C6\u56FE\uFF1A""&TEXT(J3,""yyyy/m/d"")&"" ~ ""&TEXT(") & ws.Cells(3, colEnd).Address(False, False) & ",""yyyy/m/d"")&""  (+""&" & offAddr & U("&""\u5929 \u00B7 \u4F11=\u6CD5\u5B9A\u5047\u65E5 \u00B7 \u73ED=\u8C03\u4F11\u8865\u73ED \u00B7 \u5DE6\u4FA7\u53EF\u5207\u6362\u81EA\u7136\u65E5/\u5DE5\u4F5C\u65E5)""")
    With ws.Range(ws.Cells(2, 15), ws.Cells(2, colEnd - 1))
        .Font.Name = FONT_MAIN: .Font.Size = 8.5: .Font.Bold = True: .Font.Color = C_NAVY
        .Interior.Color = RGB(245, 245, 247)
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
    End With
    
    ' ( 3~5 m/d ) & ( 6~7 )
    For c = 10 To colEnd
        ws.Range(ws.Cells(3, c), ws.Cells(5, c)).Merge
        ws.Range(ws.Cells(6, c), ws.Cells(7, c)).Merge
        If c = 10 Then
            ws.Cells(3, c).Formula = "=$B$2+" & offAddr
        Else
            ws.Cells(3, c).Formula = "=" & ws.Cells(3, c - 1).Address(False, False) & "+1"
        End If
        ws.Cells(3, c).NumberFormat = "m/d"
        ws.Cells(6, c).Formula = U("=IF(COUNTIF(\u6CD5\u5B9A\u8282\u5047\u65E5!$A$2:$A$100,") & ws.Cells(3, c).Address(False, False) & U(")>0,""\u4F11"",IF(COUNTIF(\u6CD5\u5B9A\u8282\u5047\u65E5!$C$2:$C$100,") & ws.Cells(3, c).Address(False, False) & U(")>0,""\u73ED"",MID(""\u65E5\u4E00\u4E8C\u4E09\u56DB\u4E94\u516D"",WEEKDAY(") & ws.Cells(3, c).Address(False, False) & ",1),1)))"
    Next c
    
    With ws.Range(ws.Cells(3, 10), ws.Cells(5, colEnd))
        .Font.Name = FONT_MAIN: .Font.Size = 9: .Font.Bold = True
        .Orientation = -90
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Interior.Color = RGB(224, 236, 250)
    End With
    With ws.Range(ws.Cells(6, 10), ws.Cells(7, colEnd))
        .Font.Name = FONT_MAIN: .Font.Size = 9: .Font.Bold = True
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Interior.Color = RGB(245, 245, 247)
    End With
    
    ' ---
    ws.Columns("A").ColumnWidth = 10
    ws.Columns("B").ColumnWidth = 22
    ws.Columns("C").ColumnWidth = 9
    ws.Columns("D").ColumnWidth = 9
    ws.Columns("E:F").ColumnWidth = 10
    ws.Columns("G").ColumnWidth = 7.5
    ws.Columns("H").ColumnWidth = 7.5
    ws.Columns("I").ColumnWidth = 6.5
    ws.Range(ws.Columns(10), ws.Columns(colEnd)).ColumnWidth = 3.6
    
    ' (M1 )
    sbLeft = ws.Cells(1, 14).Left + 6
    sbTop = ws.Cells(1, 14).Top + 5
    sbWidth = 300
    sbHeight = 19
    Set sb = ws.Shapes.AddFormControl(xlScrollBar, sbLeft, sbTop, sbWidth, sbHeight)
    sb.Name = "DFM_GanttScrollBar"
    With sb.ControlFormat
        .Value = 0
        .Min = 0
        .Max = maxOffset
        .SmallChange = 3
        .LargeChange = 14
        .LinkedCell = offAddr
    End With
    
    ' On-sheet 1-click manual refresh button next to scrollbar (zero-lag)
    Set btnToday = ws.Shapes.AddShape(msoShapeRoundedRectangle, sbLeft + sbWidth + 12, sbTop, 76, sbHeight)
    btnToday.Name = "DFM_BtnRefreshSchedule"
    btnToday.Adjustments(1) = 0.25
    btnToday.Fill.ForeColor.RGB = C_TECH_BLUE
    btnToday.Line.Visible = msoFalse
    With btnToday.TextFrame2
        .TextRange.Text = U("\u5237\u65B0\u65E5\u7A0B")
        .TextRange.Font.Name = FONT_MAIN
        .TextRange.Font.NameFarEast = FONT_MAIN
        .TextRange.Font.Size = 8.5
        .TextRange.Font.Bold = msoTrue
        .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
    End With
    btnToday.OnAction = "Excel_RefreshActiveSchedule"
    
    ' ================= 5. + =================
    With ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, colEnd)).Borders
        .LineStyle = xlContinuous
        .Color = C_BORDER_MD
        .Weight = xlThin
    End With
    For Each edgeIdx In Array(xlEdgeTop, xlEdgeBottom, xlEdgeLeft, xlEdgeRight)
        With ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, 9)).Borders(CLng(edgeIdx))
            .LineStyle = xlContinuous: .Color = C_NAVY: .Weight = xlMedium
        End With
        With ws.Range(ws.Cells(3, 10), ws.Cells(lastRow, colEnd)).Borders(CLng(edgeIdx))
            .LineStyle = xlContinuous: .Color = C_NAVY: .Weight = xlMedium
        End With
    Next edgeIdx
    
    ' ================= 6. A =================
    ' 6a. / / /
    Set wkRng = ws.Range(ws.Cells(6, 10), ws.Cells(7, colEnd))
    wkRng.Select
    wkRng.Cells(1, 1).Activate
    Set fc = wkRng.FormatConditions.Add(Type:=xlExpression, Formula1:=U("=J$6=""\u4F11"""))
    fc.Interior.Color = RGB(254, 202, 202): fc.Font.Color = RGB(255, 59, 48): fc.StopIfTrue = True
    Set fc = wkRng.FormatConditions.Add(Type:=xlExpression, Formula1:=U("=J$6=""\u73ED"""))
    fc.Interior.Color = RGB(254, 243, 199): fc.Font.Color = RGB(198, 105, 0): fc.StopIfTrue = True
    Set fc = wkRng.FormatConditions.Add(Type:=xlExpression, Formula1:=U("=OR(J$6=""\u516D"",J$6=""\u65E5"")"))
    fc.Interior.Color = C_WEEKEND_BG: fc.Font.Color = RGB(255, 59, 48)
    
    ' 6b. 100%
    Set ganttRng = ws.Range(ws.Cells(8, 10), ws.Cells(lastRow, colEnd))
    ganttRng.Formula = BuildGanttUnifiedFormula(8)
    With ganttRng
        .Font.Name = FONT_MAIN: .Font.Size = 8.5: .Font.Bold = True
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    
    ' 6c. + todayAddr 10 +
    ganttRng.Select
    ganttRng.Cells(1, 1).Activate
    
    ' 1 (+1, +2...) -> +
    Set fc = ganttRng.FormatConditions.Add(Type:=xlExpression, Formula1:="=LEFT(J8,1)=""+""")
    fc.Interior.Color = C_GANTT_PEND: fc.Font.Color = RGB(255, 255, 255): fc.StopIfTrue = True
    
    ' 2 -> +
    Set fc = ganttRng.FormatConditions.Add(Type:=xlExpression, Formula1:=U("=AND($I8=""\u8BA1\u5212"",J8<>"""")"))
    fc.Interior.Color = C_GANTT_PLAN: fc.Font.Color = RGB(255, 255, 255): fc.StopIfTrue = True
    
    ' 3 -> +
    Set fc = ganttRng.FormatConditions.Add(Type:=xlExpression, _
        Formula1:=U("=AND($I8=""\u5B9E\u884C"",J8<>"""",$E8<=") & todayAddr & ",$F8>=" & todayAddr & ",J$3>=" & todayAddr & ")")
    fc.Interior.Color = C_GANTT_PROG: fc.Font.Color = RGB(15, 41, 66): fc.StopIfTrue = True
    
    ' 4/ -> +
    Set fc = ganttRng.FormatConditions.Add(Type:=xlExpression, Formula1:=U("=AND($I8=""\u5B9E\u884C"",J8<>"""")"))
    fc.Interior.Color = C_GANTT_DONE: fc.Font.Color = RGB(255, 255, 255): fc.StopIfTrue = True
    
    ' 5 /
    Set fc = ganttRng.FormatConditions.Add(Type:=xlExpression, Formula1:=U("=J$6=""\u4F11"""))
    fc.Interior.Color = RGB(254, 242, 242): fc.StopIfTrue = True
    Set fc = ganttRng.FormatConditions.Add(Type:=xlExpression, Formula1:=U("=OR(J$6=""\u516D"",J$6=""\u65E5"")"))
    fc.Interior.Color = RGB(245, 245, 247)
    
    ' ---
    Excel_GenerateMilestoneArrow ws, True

    ' ================= 7. /(I)(7) (J8) =================
    ActiveWindow.FreezePanes = False
    ws.Range("J8").Select
    ActiveWindow.FreezePanes = True
    ws.Range("B2").Select
    
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox U("\u6807\u51C6\u300A") & projName & U("\u300B\u5DF2\u4E00\u952E\u751F\u6210\uFF01") & vbCrLf & _
           U("\u00B7 \u9876\u90E8\u9879\u76EE\u4FE1\u606F A1:I5 \u5DF2\u4E25\u4E1D\u5408\u7F1D\u5BF9\u9F50\uFF08\u96F6\u7A7A\u5217\uFF09\uFF0C\u586B\u59D3\u540D\u540E\u4E0B\u65B9 DRI \u81EA\u52A8\u8054\u52A8") & vbCrLf & _
           U("\u00B7 \u62D6\u52A8\u9876\u90E8\u300C\u65F6\u95F4\u8F74\u6ED1\u5757\u300D\u53EF\u4E1D\u6ED1\u6D4F\u89C8\u5168\u90E8 ") & totalDays & U(" \u5929\u65E5\u7A0B\uFF08\u5355\u6B651\u5929/\u7FFB\u98751\u5468\uFF09") & vbCrLf & _
           U("\u00B7 \u5DF2\u9ED8\u8BA4\u51BB\u7ED3\u5728\u300C\u8BA1\u5212/\u5B9E\u884C\u5217\u300D\u4E0E\u300C\u661F\u671F\u884C\u300D(J8)\uFF0C\u5E76\u5185\u7F6E\u65B9\u6848A\u84DD/\u7EFF/\u9EC4/\u7EA2\u81EA\u52A8\u53D8\u8272\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrHandler:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox U("\u751F\u6210\u5236\u5907\u8BA1\u5212\u8868\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Function BuildScheduleDRIFormula(ByVal rowNum As Long) As String
    ' C() A2:I5 ""010
    Dim cRef As String
    cRef = "C" & rowNum
    BuildScheduleDRIFormula = "=IF(" & cRef & "="""","""",T(IFERROR(VLOOKUP(" & cRef & ",$A$2:$B$5,2,0),IFERROR(VLOOKUP(" & cRef & ",$C$2:$D$5,2,0),IFERROR(VLOOKUP(" & cRef & ",$E$2:$F$5,2,0),IFERROR(VLOOKUP(" & cRef & ",$G$2:$H$5,2,0),""""))))))"
End Function

Private Function BuildGanttUnifiedFormula(ByVal startR As Long) As String
    ' 100% Excel /+1
    Dim eRef As String, fRef As String, pfRef As String, iRef As String
    eRef = "$E" & startR: fRef = "$F" & startR: pfRef = "$F" & (startR - 1): iRef = "$I" & startR
    BuildGanttUnifiedFormula = _
        "=IF(AND(" & eRef & "<>""""," & fRef & "<>"""",J$3>=" & eRef & ",J$3<=" & fRef & U(",NOT(AND($L$2=""\u5DE5\u4F5C\u65E5"",OR(J$6=""\u4F11"",J$6=""\u516D"",J$6=""\u65E5"")))),") & _
        "IF(AND(" & iRef & U("=""\u5B9E\u884C"",") & pfRef & "<>"""",J$3>" & pfRef & "),""+""&(J$3-" & pfRef & ")," & _
        U("IF($L$2=""\u5DE5\u4F5C\u65E5"",NETWORKDAYS(") & eRef & U(",J$3,\u6CD5\u5B9A\u8282\u5047\u65E5!$A$2:$A$100)+COUNTIFS(\u6CD5\u5B9A\u8282\u5047\u65E5!$C$2:$C$100,"">=""&") & eRef & U(",\u6CD5\u5B9A\u8282\u5047\u65E5!$C$2:$C$100,""<=""&J$3),J$3-") & eRef & "+1)),"""")"
End Function

Public Sub Excel_SyncScheduleScrollBar(ByRef ws As Worksheet)
    Dim dStart As Date, dEnd As Date
    Dim totalDays As Long, viewCols As Long, colEnd As Long, newMax As Long
    Dim sb As Shape
    
    On Error GoTo ErrExit
    If Not IsDate(ws.Range("B2").Value) Or Not IsDate(ws.Range("B3").Value) Then Exit Sub
    dStart = CDate(ws.Range("B2").Value)
    dEnd = CDate(ws.Range("B3").Value)
    If dEnd < dStart Then Exit Sub
    
    totalDays = CLng(dEnd - dStart) + 1
    ' Count active date columns starting at Col J (10)
    colEnd = 10
    Do While colEnd < 400 And (IsDate(ws.Cells(3, colEnd).Value) Or Left$(CStr(ws.Cells(3, colEnd).Formula), 1) = "=")
        colEnd = colEnd + 1
    Loop
    colEnd = colEnd - 1
    If colEnd < 10 Then Exit Sub
    viewCols = colEnd - 9
    newMax = IIf(totalDays > viewCols, totalDays - viewCols, 0)
    
    Set sb = Nothing
    On Error Resume Next
    Set sb = ws.Shapes("DFM_GanttScrollBar")
    On Error GoTo ErrExit
    If Not sb Is Nothing Then
        sb.Width = 300
        With sb.ControlFormat
            .Min = 0
            .Max = IIf(newMax > 0, newMax, 1)
            .SmallChange = 3
            .LargeChange = 14
            If .Value > newMax Then .Value = newMax
        End With
        If newMax = 0 Then ws.Cells(2, colEnd).Value = 0
    End If
    ws.Calculate
ErrExit:
End Sub

Public Sub Excel_RescaleScheduleTasks(ByVal ws As Worksheet)
    Dim dStart As Date, dEnd As Date, totalDays As Long
    Dim firstStage As String, isWorkdayMode As Boolean
    Dim d1 As Long, d2 As Long, d3 As Long, d4 As Long, d5 As Long, d6 As Long, d7 As Long, d8 As Long
    Dim p1S As Long, p1E As Long, p2S As Long, p2E As Long, p3S As Long, p3E As Long
    Dim p4S As Long, p4E As Long, p5S As Long, p5E As Long, p6S As Long, p6E As Long
    Dim p7S As Long, p7E As Long, p8S As Long, p8E As Long
    Dim span2 As Long, span4 As Long, span5 As Long, span6 As Long, span7 As Long
    Dim s1a As Long, s4a As Long, s4b As Long, s5a As Long, s5b As Long, s6a As Long, s7a As Long, s7b As Long
    Dim offs() As Variant, i As Long, r As Long, lastRow As Long

    On Error Resume Next
    If Not IsDate(ws.Range("B2").Value) Or Not IsDate(ws.Range("B3").Value) Then Exit Sub
    dStart = CDate(ws.Range("B2").Value)
    dEnd = CDate(ws.Range("B3").Value)
    If dEnd < dStart Then Exit Sub
    totalDays = CLng(dEnd - dStart) + 1
    If totalDays < 7 Then totalDays = 7

    firstStage = Trim(CStr(ws.Range("A8").MergeArea.Cells(1, 1).Value))
    lastRow = ws.Cells(ws.Rows.Count, 9).End(xlUp).Row

    If firstStage = U("\u642C\u5165") Then
        ' Set Up Schedule (7 stages, 17 items, 2:2:1:7:10:3:5 = 30)
        d1 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 2# / 30#, 0)))
        d2 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 2# / 30#, 0)))
        d3 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 1# / 30#, 0)))
        d4 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 7# / 30#, 0)))
        d5 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 10# / 30#, 0)))
        d6 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 3# / 30#, 0)))
        d7 = totalDays - (d1 + d2 + d3 + d4 + d5 + d6)
        If d7 < 1 Then d7 = 1

        p1S = 0:         p1E = d1 - 1
        p2S = p1E + 1:   p2E = p2S + d2 - 1
        p3S = p2E + 1:   p3E = p3S + d3 - 1
        p4S = p3E + 1:   p4E = p4S + d4 - 1
        p5S = p4E + 1:   p5E = p5S + d5 - 1
        p6S = p5E + 1:   p6E = p6S + d6 - 1
        p7S = p6E + 1:   p7E = p7S + d7 - 1

        s1a = Application.WorksheetFunction.Max(1, CLng(Round(d1 * 0.5, 0)))
        If s1a >= d1 Then s1a = Application.WorksheetFunction.Max(1, d1 - 1)
        s4a = Application.WorksheetFunction.Max(1, CLng(Round(d4 * 3# / 7#, 0)))
        s4b = Application.WorksheetFunction.Max(1, CLng(Round(d4 * 2# / 7#, 0)))
        If s4a + s4b >= d4 Then s4b = Application.WorksheetFunction.Max(1, d4 - s4a - 1)
        s5a = Application.WorksheetFunction.Max(1, CLng(Round(d5 * 0.2, 0)))
        s5b = Application.WorksheetFunction.Max(1, CLng(Round(d5 * 0.3, 0)))
        s6a = Application.WorksheetFunction.Max(1, CLng(Round(d6 * 2# / 3#, 0)))
        If s6a >= d6 Then s6a = Application.WorksheetFunction.Max(1, d6 - 1)
        s7a = Application.WorksheetFunction.Max(1, CLng(Round(d7 * 2# / 5#, 0)))
        s7b = Application.WorksheetFunction.Max(1, CLng(Round(d7 * 1# / 5#, 0)))
        If s7a + s7b >= d7 Then s7b = Application.WorksheetFunction.Max(1, d7 - s7a - 1)

        ReDim offs(0 To 16)
        offs(0) = Array(p1S, p1S + s1a - 1)
        offs(1) = Array(Application.WorksheetFunction.Min(p1E, p1S + s1a), p1E)
        offs(2) = Array(p2S, p2E)
        offs(3) = Array(p2S, p2E)
        offs(4) = Array(p3S, p3E)
        offs(5) = Array(p4S, p4S + s4a - 1)
        offs(6) = Array(Application.WorksheetFunction.Min(p4E, p4S + s4a), Application.WorksheetFunction.Min(p4E, p4S + s4a + s4b - 1))
        offs(7) = Array(Application.WorksheetFunction.Min(p4E, p4S + s4a + s4b), p4E)
        offs(8) = Array(p5S, Application.WorksheetFunction.Min(p5E, p5S + s5a - 1))
        offs(9) = Array(p5S, Application.WorksheetFunction.Min(p5E, p5S + s5a - 1))
        offs(10) = Array(Application.WorksheetFunction.Min(p5E, p5S + s5a), Application.WorksheetFunction.Min(p5E, p5S + s5a + s5b - 1))
        offs(11) = Array(p5S, p5E)
        offs(12) = Array(p6S, p6S + s6a - 1)
        offs(13) = Array(Application.WorksheetFunction.Min(p6E, p6S + s6a), p6E)
        offs(14) = Array(p7S, p7S + s7a - 1)
        offs(15) = Array(Application.WorksheetFunction.Min(p7E, p7S + s7a), Application.WorksheetFunction.Min(p7E, p7S + s7a + s7b - 1))
        offs(16) = Array(Application.WorksheetFunction.Min(p7E, p7S + s7a + s7b), p7E)

        For i = 0 To 16
            r = 8 + i * 2
            If r <= lastRow And CStr(ws.Cells(r, 9).Value) = U("\u8BA1\u5212") Then
                ws.Cells(r, 5).Formula = "=$B$2+" & offs(i)(0)
                ws.Cells(r, 6).Formula = "=$B$2+" & offs(i)(1)
            End If
        Next i
    ElseIf firstStage = U("\u542F\u52A8\u9636\u6BB5") Then
        ' Master Schedule (8 stages, 68 items, 5/30/30/14/14/2/4/1)
        d1 = Application.WorksheetFunction.Max(3, CLng(Round(totalDays * 0.05, 0)))
        d2 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 0.3#, 0)))
        d3 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 0.3#, 0)))
        d4 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 0.14, 0)))
        d5 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 0.14, 0)))
        d6 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 0.02, 0)))
        d7 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 0.04, 0)))
        d8 = Application.WorksheetFunction.Max(1, totalDays - (d1 + d2 + d3 + d4 + d5 + d6 + d7))

        p1S = 0:         p1E = d1 - 1
        p2S = p1E + 1:   p2E = p2S + d2 - 1
        p3S = p2E + 1:   p3E = p3S + d3 - 1
        p4S = p3E + 1:   p4E = p4S + d4 - 1
        p5S = p4E + 1:   p5E = p5S + d5 - 1
        p6S = p5E + 1:   p6E = p6S + d6 - 1
        p7S = p6E + 1:   p7E = p7S + d7 - 1
        p8S = p7E + 1:   p8E = Application.WorksheetFunction.Max(p8S, totalDays - 1)
        span2 = p2E - p2S: span4 = p4E - p4S: span5 = p5E - p5S: span6 = p6E - p6S: span7 = p7E - p7S

        ReDim offs(0 To 67)
        offs(0) = Array(p1S, p1S + CLng(d1 * 0.4))
        offs(1) = Array(p1S + CLng(d1 * 0.4), p1E)
        For i = 0 To 3
            offs(2 + i * 6) = Array(p2S, p2E)
            offs(3 + i * 6) = Array(p2S, p2S + CLng(span2 * 0.25))
            offs(4 + i * 6) = Array(p2S + CLng(span2 * 0.2), p2S + CLng(span2 * 0.45))
            offs(5 + i * 6) = Array(p2S + CLng(span2 * 0.4), p2S + CLng(span2 * 0.65))
            offs(6 + i * 6) = Array(p2S + CLng(span2 * 0.6), p2S + CLng(span2 * 0.85))
            offs(7 + i * 6) = Array(p2S + CLng(span2 * 0.8), p2E)
        Next i
        For i = 26 To 29: offs(i) = Array(p3S, p3E): Next i
        For i = 0 To 1
            offs(30 + i * 6) = Array(p4S, p4E)
            offs(31 + i * 6) = Array(p4S, p4S + CLng(span4 * 0.25))
            offs(32 + i * 6) = Array(p4S + CLng(span4 * 0.2), p4S + CLng(span4 * 0.45))
            offs(33 + i * 6) = Array(p4S + CLng(span4 * 0.4), p4S + CLng(span4 * 0.65))
            offs(34 + i * 6) = Array(p4S + CLng(span4 * 0.6), p4S + CLng(span4 * 0.85))
            offs(35 + i * 6) = Array(p4S + CLng(span4 * 0.8), p4E)
        Next i
        offs(42) = Array(p5S, p5E)
        offs(43) = Array(p5S, p5S + CLng(span5 * 0.3))
        offs(44) = Array(p5S + CLng(span5 * 0.25), p5S + CLng(span5 * 0.55))
        offs(45) = Array(p5S + CLng(span5 * 0.5), p5S + CLng(span5 * 0.8))
        offs(46) = Array(p5S + CLng(span5 * 0.75), p5E)
        offs(47) = Array(p5S, p5E): offs(48) = Array(p5S, p5S + CLng(span5 * 0.5)): offs(49) = Array(p5S + CLng(span5 * 0.5), p5E)
        offs(50) = Array(p5S, p5E): offs(51) = Array(p5S, p5S + CLng(span5 * 0.5)): offs(52) = Array(p5S + CLng(span5 * 0.5), p5E)
        offs(53) = Array(p5S, p5E): offs(54) = Array(p5S, p5E)
        offs(55) = Array(p6S, p6S + CLng(span6 * 0.4)): offs(56) = Array(p6S, p6S + CLng(span6 * 0.2)): offs(57) = Array(p6S + CLng(span6 * 0.2), p6S + CLng(span6 * 0.4))
        offs(58) = Array(p6S + CLng(span6 * 0.4), p6S + CLng(span6 * 0.8)): offs(59) = Array(p6S + CLng(span6 * 0.4), p6S + CLng(span6 * 0.6)): offs(60) = Array(p6S + CLng(span6 * 0.6), p6S + CLng(span6 * 0.8))
        offs(61) = Array(p6S + CLng(span6 * 0.8), p6E)
        offs(62) = Array(p7S, p7S + CLng(span7 * 0.7)): offs(63) = Array(p7S, p7S + CLng(span7 * 0.25)): offs(64) = Array(p7S + CLng(span7 * 0.25), p7S + CLng(span7 * 0.5)): offs(65) = Array(p7S + CLng(span7 * 0.5), p7S + CLng(span7 * 0.7))
        offs(66) = Array(p7S + CLng(span7 * 0.7), p7E)
        offs(67) = Array(p8S, p8E)

        For i = 0 To 67
            r = 8 + i * 2
            If r <= lastRow And CStr(ws.Cells(r, 9).Value) = U("\u8BA1\u5212") Then
                ws.Cells(r, 5).Formula = "=$B$2+" & offs(i)(0)
                ws.Cells(r, 6).Formula = "=$B$2+" & offs(i)(1)
            End If
        Next i
    End If
End Sub

Public Sub Excel_SyncHeaderSTETRT(ByVal ws As Worksheet, ByVal changedRow As Long)
    Dim isWorkdayMode As Boolean, dStart As Date, dEnd As Date, rtNum As Long
    Dim rtFml As String
    On Error Resume Next
    If CStr(ws.Range("A2").Value) <> "ST" Or CStr(ws.Range("A3").Value) <> "ET" Or CStr(ws.Range("A4").Value) <> "RT" Then Exit Sub
    isWorkdayMode = (Trim(CStr(ws.Range("L2").Value)) = U("\u5DE5\u4F5C\u65E5") Or Trim(CStr(ws.Range("M2").Value)) = U("\u5DE5\u4F5C\u65E5"))
    rtFml = U("=IF(AND(B2<>"""",B3<>""""),IF($L$2=""\u5DE5\u4F5C\u65E5"",NETWORKDAYS(B2,B3,\u6CD5\u5B9A\u8282\u5047\u65E5!$A$2:$A$100)+COUNTIFS(\u6CD5\u5B9A\u8282\u5047\u65E5!$C$2:$C$100,"">=""&B2,\u6CD5\u5B9A\u8282\u5047\u65E5!$C$2:$C$100,""<=""&B3),B3-B2+1),0)")

    If changedRow = 4 Then
        ' User edited RT(B4) -> update ET(B3) & restore B4 formula
        If IsDate(ws.Range("B2").Value) And IsNumeric(ws.Range("B4").Value) Then
            rtNum = CLng(Val(ws.Range("B4").Value))
            If rtNum < 1 Then rtNum = 1
            dStart = CDate(ws.Range("B2").Value)
            If isWorkdayMode Then
                dEnd = AddCNWorkdays(ws.Parent, dStart, rtNum)
            Else
                dEnd = dStart + rtNum - 1
            End If
            ws.Range("B3").Value = dEnd
            ws.Range("B3").NumberFormat = "yy/m/d"
            ws.Range("B4").Formula = rtFml
        End If
    ElseIf changedRow = 2 Then
        ' User edited ST(B2) -> keep ET if valid, or shift ET if ST > ET; ensure B4 formula
        If IsDate(ws.Range("B2").Value) Then
            dStart = CDate(ws.Range("B2").Value)
            If Not IsDate(ws.Range("B3").Value) Or CDate(ws.Range("B3").Value) < dStart Then
                rtNum = CLng(Val(ws.Range("B4").Value))
                If rtNum < 7 Then rtNum = 30
                ws.Range("B3").Value = dStart + rtNum - 1
                ws.Range("B3").NumberFormat = "yy/m/d"
            End If
            If Left(CStr(ws.Range("B4").Formula), 1) <> "=" Then ws.Range("B4").Formula = rtFml
        End If
    ElseIf changedRow = 3 Then
        ' User edited ET(B3) -> update ST if ET < ST; ensure B4 formula
        If IsDate(ws.Range("B3").Value) Then
            dEnd = CDate(ws.Range("B3").Value)
            If Not IsDate(ws.Range("B2").Value) Or CDate(ws.Range("B2").Value) > dEnd Then
                ws.Range("B2").Value = dEnd - 29
                ws.Range("B2").NumberFormat = "yy/m/d"
            End If
            If Left(CStr(ws.Range("B4").Formula), 1) <> "=" Then ws.Range("B4").Formula = rtFml
        End If
    End If
    Excel_RescaleScheduleTasks ws
    Excel_SyncScheduleScrollBar ws
End Sub

Public Sub Excel_RefreshActiveSchedule()
    Dim ws As Worksheet
    Dim dStart As Date, dEnd As Date, totalDays As Long
    Dim prevEvt As Boolean

    On Error GoTo ErrHandler
    Set ws = PromptPickScheduleSheet(U("\u5237\u65B0\u65E5\u7A0B"))
    If ws Is Nothing Then Exit Sub

    prevEvt = Application.EnableEvents
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    ' If user typed a literal number in RT(B4) without events firing, sync ET from RT first
    If Left(CStr(ws.Range("B4").Formula), 1) <> "=" And IsNumeric(ws.Range("B4").Value) And IsDate(ws.Range("B2").Value) Then
        Excel_SyncHeaderSTETRT ws, 4
    Else
        Excel_SyncHeaderSTETRT ws, 2
    End If

    dStart = CDate(ws.Range("B2").Value)
    dEnd = CDate(ws.Range("B3").Value)
    totalDays = CLng(dEnd - dStart) + 1
    ws.Calculate

    Application.ScreenUpdating = True
    Application.EnableEvents = prevEvt

    MsgBox U("\u65E5\u7A0B\u3001ST/ET/RT\u3001\u9636\u6BB5\u6BD4\u4F8B\u4E0E\u7518\u7279\u6ED1\u5757\u5DF2\u5168\u91CF\u8054\u52A8\u5237\u65B0\uFF1A") & Format(dStart, "yyyy/m/d") & " ~ " & Format(dEnd, "yyyy/m/d") & U(" (\u5171 ") & totalDays & U(" \u5929)"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    MsgBox U("\u5237\u65B0\u65E5\u7A0B\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_InsertScheduleTaskItem()
    Dim ws As Worksheet
    Dim curR As Long, baseR As Long, newR As Long, colEnd As Long
    Dim stageMerge As Range, stTop As Long, stBot As Long, stageName As String
    Dim itemTitle As String, deptName As String
    Dim edgeIdx As Variant
    
    On Error GoTo ErrHandler
    InitDFMEventListener
    Set ws = ActiveSheet
    
    ' ---
    If CStr(ws.Range("E6").Value) <> U("\u8BA1\u5212\u5F00\u59CB") Or CStr(ws.Range("I6").Value) <> U("\u8BA1\u5212") Then
        MsgBox U("\u5F53\u524D\u5DE5\u4F5C\u8868\u4E0D\u662F\u6807\u51C6\u300A\u5236\u5907\u8BA1\u5212\u8868\u300B\uFF0C\u8BF7\u5148\u70B9\u51FB\u3010\u751F\u6210\u5236\u5907\u8BA1\u5212\u3011\u6216\u5207\u6362\u5230\u5236\u5907\u8BA1\u5212\u8868\u540E\u518D\u4F7F\u7528\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    curR = ActiveCell.Row
    If curR < 8 Then curR = 8
    ' 2
    If CStr(ws.Cells(curR, 9).Value) = U("\u8BA1\u5212") Then
        baseR = curR + 1
    Else
        baseR = curR
    End If
    
    itemTitle = InputBox(U("\u5C06\u5728\u7B2C ") & (baseR + 1) & U(" \u884C\u63D2\u5165\u65B0\u7684\u53CC\u884C\u65E5\u7A0B\u9879\uFF08\u542B\u8BA1\u5212+\u5B9E\u884C\u3001DRI\u81EA\u52A8\u5339\u914D\u3001\u7518\u7279\u81EA\u52A8\u53D8\u8272\uFF09\uFF1A") & vbCrLf & _
                         U("\u8BF7\u8F93\u5165\u65B0\u9879\u76EE\u540D\u79F0\uFF08\u5982   1.3 \u89C6\u89C9\u6A21\u7EC4\uFF0C\u4E5F\u53EF\u76F4\u63A5\u56DE\u8F66\u7559\u7A7A\u540E\u624B\u586B\uFF09\uFF1A"), _
                         U("DFM \u63D2\u5165\u65E5\u7A0B\u5B50\u9879"), U("  1.3 \u65B0\u5B50\u9879"))
    If StrPtr(itemTitle) = 0 Then Exit Sub ' ---
    
    ' ---
    deptName = Trim(CStr(ws.Cells(baseR - 1, 3).Value))
    deptName = InputBox(U("\u8BF7\u8F93\u5165\u3010\u62C5\u5F53\u90E8\u95E8\u3011\uFF08\u5982 \u673A\u68B0 / \u7535\u8DEF / \u5149\u5B66 / \u91C7\u8D2D / \u751F\u4EA7 / \u8F6F\u4EF6 / \u4E1A\u52A1 / \u9879\u76EE\uFF09\uFF1A") & vbCrLf & _
                        U("\u586B\u5199\u540E\u53F3\u4FA7 DRI \u5C06\u81EA\u52A8\u5339\u914D\u9876\u90E8\u5BF9\u5E94\u8D1F\u8D23\u4EBA\uFF01"), _
                        U("DFM \u63D2\u5165\u65E5\u7A0B\u5B50\u9879 - \u62C5\u5F53\u90E8\u95E8"), deptName)
    If StrPtr(deptName) = 0 Then Exit Sub
    deptName = Trim(deptName)
    
    SaveUndoSnapshot ws, U("\u63D2\u5165\u65E5\u7A0B\u5B50\u9879")
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    
    ' ---
    colEnd = ws.Cells(3, ws.Columns.Count).End(xlToLeft).Column
    If colEnd < 10 Then colEnd = 51
    
    ' ---
    If ws.Cells(baseR - 1, 1).MergeCells Then
        Set stageMerge = ws.Cells(baseR - 1, 1).MergeArea
        stTop = stageMerge.Row
        stBot = stageMerge.Row + stageMerge.Rows.Count - 1
        stageName = CStr(ws.Cells(stTop, 1).Value)
        stageMerge.UnMerge
    Else
        stTop = baseR - 1: stBot = baseR
        stageName = CStr(ws.Cells(stTop, 1).Value)
    End If
    
    ' 2 = baseR + 1 = baseR + 2
    newR = baseR + 1
    ws.Rows(newR & ":" & (newR + 1)).Insert Shift:=xlDown
    
    ' A
    ws.Range(ws.Cells(stTop, 1), ws.Cells(stBot + 2, 1)).Merge
    ws.Cells(stTop, 1).Value = stageName
    ws.Cells(stTop, 1).Font.Name = FONT_MAIN: ws.Cells(stTop, 1).Font.Bold = True
    ws.Cells(stTop, 1).HorizontalAlignment = xlCenter: ws.Cells(stTop, 1).VerticalAlignment = xlCenter
    
    ' 2
    ws.Range(ws.Cells(baseR - 1, 2), ws.Cells(baseR, colEnd)).Copy
    ws.Range(ws.Cells(newR, 2), ws.Cells(newR + 1, colEnd)).PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False
    
    ' B/C/D DRI
    ws.Range(ws.Cells(newR, 2), ws.Cells(newR + 1, 2)).Merge
    ws.Range(ws.Cells(newR, 3), ws.Cells(newR + 1, 3)).Merge
    ws.Range(ws.Cells(newR, 4), ws.Cells(newR + 1, 4)).Merge
    
    ws.Cells(newR, 2).Value = itemTitle
    ws.Cells(newR, 2).Font.Bold = (Left(itemTitle, 2) <> "  ")
    ws.Cells(newR, 2).HorizontalAlignment = xlLeft
    ws.Cells(newR, 3).Value = deptName
    ws.Cells(newR, 4).NumberFormat = "General"
    ws.Cells(newR, 4).Formula = BuildScheduleDRIFormula(newR)
    
    ' //
    ws.Range(ws.Cells(newR, 5), ws.Cells(newR + 1, 6)).ClearContents
    ws.Range(ws.Cells(newR, 5), ws.Cells(newR + 1, 6)).NumberFormat = U("m\u6708d\u65E5")
    ws.Cells(newR, 7).Value = 0
    ws.Cells(newR + 1, 7).Value = 0
    ws.Cells(newR, 8).Value = 0: ws.Cells(newR, 8).NumberFormat = "0%"
    ws.Cells(newR + 1, 8).Value = 0: ws.Cells(newR + 1, 8).NumberFormat = "0%"
    ws.Cells(newR, 9).Value = U("\u8BA1\u5212")
    ws.Cells(newR + 1, 9).Value = U("\u5B9E\u884C")
    ws.Rows(newR).RowHeight = 18
    ws.Rows(newR + 1).RowHeight = 18
    
    ' 1,2,3... / 1,2,3... +1,+2...
    ws.Range(ws.Cells(newR, 10), ws.Cells(newR + 1, colEnd)).Formula = BuildGanttUnifiedFormula(newR)
    With ws.Range(ws.Cells(newR, 1), ws.Cells(newR + 1, colEnd)).Borders
        .LineStyle = xlContinuous: .Color = C_BORDER_MD: .Weight = xlThin
    End With
    ws.Range(ws.Cells(newR, 1), ws.Cells(newR + 1, 1)).Borders(xlEdgeLeft).Weight = xlMedium
    ws.Range(ws.Cells(newR, 1), ws.Cells(newR + 1, 1)).Borders(xlEdgeLeft).Color = C_NAVY
    ws.Range(ws.Cells(newR, 9), ws.Cells(newR + 1, 9)).Borders(xlEdgeRight).Weight = xlMedium
    ws.Range(ws.Cells(newR, 9), ws.Cells(newR + 1, 9)).Borders(xlEdgeRight).Color = C_NAVY
    ws.Range(ws.Cells(newR, colEnd), ws.Cells(newR + 1, colEnd)).Borders(xlEdgeRight).Weight = xlMedium
    ws.Range(ws.Cells(newR, colEnd), ws.Cells(newR + 1, colEnd)).Borders(xlEdgeRight).Color = C_NAVY
    
    ws.Cells(newR, 5).Select
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox U("\u63D2\u5165\u65E5\u7A0B\u5B50\u9879\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_ExtractDelayReport()
    Dim wb As Workbook, srcWs As Worksheet, rptWs As Worksheet, wsTmp As Worksheet
    Dim lastRow As Long, colEnd As Long, r As Long, c As Long, rr As Long
    Dim stageName As String, itemName As String, deptName As String, driName As String
    Dim planSt As Variant, planEd As Variant, actSt As Variant, actEd As Variant
    Dim planWin As String, actWin As String
    Dim delayDays As Long, totalDelayDays As Long
    Dim cmtTxt As String, cellDateStr As String
    Dim taskCmtCnt As Long, taskCmtIdx As Long, overdueCmtCnt As Long
    Dim rowDelayVal As Long, assignedDelay As Long
    Dim outRow As Long, recCnt As Long, lastDataRow As Long
    Dim projTitle As String, rptName As String
    Dim edgeIdx As Variant, cellDate As Variant
    
    ' ---
    Dim cacheKeys() As String, cacheResp() As String, cacheAct() As String
    Dim cacheCnt As Long, oldLast As Long, k As Long
    Dim savedResp As String, savedAct As String, recKey As String
    
    ' ---
    Dim deptList() As String, deptCnt As Long, dIdx As Long, foundDept As Boolean
    
    On Error GoTo ErrHandler
    Set wb = ActiveWorkbook
    Set srcWs = ActiveSheet
    
    ' Delay
    If CStr(srcWs.Range("E6").Value) <> U("\u8BA1\u5212\u5F00\u59CB") Or CStr(srcWs.Range("I6").Value) <> U("\u8BA1\u5212") Then
        Set srcWs = Nothing
        For Each wsTmp In wb.Worksheets
            If wsTmp.Visible = xlSheetVisible And wsTmp.Name <> UNDO_SNAP_NAME Then
                If CStr(wsTmp.Range("E6").Value) = U("\u8BA1\u5212\u5F00\u59CB") And CStr(wsTmp.Range("I6").Value) = U("\u8BA1\u5212") Then
                    Set srcWs = wsTmp
                    Exit For
                End If
            End If
        Next wsTmp
        If srcWs Is Nothing Then
            Set srcWs = PromptPickScheduleSheet(U("Delay\u5F02\u5E38\u6C47\u603B"))
            If srcWs Is Nothing Then Exit Sub
        End If
    End If
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    lastRow = srcWs.Cells(srcWs.Rows.Count, 9).End(xlUp).Row
    If lastRow < 9 Then
        Application.DisplayAlerts = True: Application.ScreenUpdating = True
        MsgBox U("\u5F53\u524D\u5236\u5907\u8BA1\u5212\u8868\u6682\u65E0\u4EFB\u52A1\u6570\u636E\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    colEnd = srcWs.Cells(3, srcWs.Columns.Count).End(xlToLeft).Column
    If colEnd < 10 Then colEnd = 51
    
    projTitle = Trim(CStr(srcWs.Range("A1").Value))
    If projTitle = "" Then projTitle = srcWs.Name
    Dim baseTag As String
    baseTag = SanitizeFileName(Left(srcWs.Name, 20))
    If Len(baseTag) = 0 Then baseTag = U("\u8BA1\u5212")
    rptName = baseTag & U("_Delay\u8FFD\u8E2A")
    
    ' Delay
    cacheCnt = 0
    On Error Resume Next
    Set rptWs = wb.Worksheets(rptName)
    On Error GoTo ErrHandler
    If Not rptWs Is Nothing Then
        If CStr(rptWs.Range("K3").Value) = U("\u8D23\u4EFB\u5F52\u5C5E\u5206\u7C7B") Then
            oldLast = rptWs.Cells(rptWs.Rows.Count, 3).End(xlUp).Row
            For r = 4 To oldLast
                If IsNumeric(rptWs.Cells(r, 1).Value) And Val(rptWs.Cells(r, 1).Value) > 0 Then
                    savedResp = Trim(CStr(rptWs.Cells(r, 11).Value))
                    savedAct = Trim(CStr(rptWs.Cells(r, 12).Value))
                    If Len(savedResp) > 0 Or Len(savedAct) > 0 Then
                        cacheCnt = cacheCnt + 1
                        ReDim Preserve cacheKeys(1 To cacheCnt)
                        ReDim Preserve cacheResp(1 To cacheCnt)
                        ReDim Preserve cacheAct(1 To cacheCnt)
                        cacheKeys(cacheCnt) = Trim(CStr(rptWs.Cells(r, 2).Value)) & "|" & Trim(CStr(rptWs.Cells(r, 3).Value)) & "|" & Trim(CStr(rptWs.Cells(r, 8).Value))
                        cacheResp(cacheCnt) = savedResp
                        cacheAct(cacheCnt) = savedAct
                    End If
                End If
            Next r
        End If
        rptWs.Delete
        Set rptWs = Nothing
    End If
    
    Set rptWs = wb.Worksheets.Add(After:=srcWs)
    rptWs.Name = rptName
    
    ' 1. (A1:L1)
    rptWs.Range("A1:L1").Merge
    rptWs.Range("A1").Value = projTitle & U(" \u2014 Delay \u5F02\u5E38\u8FFD\u8E2A\u4E0E\u56FE\u8868\u5206\u6790\u770B\u677F")
    With rptWs.Range("A1:L1")
        .Font.Name = FONT_MAIN: .Font.Size = 13: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = C_NAVY
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    rptWs.Rows(1).RowHeight = 30
    
    rptWs.Range("A2:L2").Merge
    rptWs.Rows(2).RowHeight = 22
    
    ' 2. ( 3 12 )
    rptWs.Range("A3:L3").Value = Array(U("\u5E8F\u53F7"), U("\u9636\u6BB5"), "ITEM", U("\u62C5\u5F53\u90E8\u95E8"), "DRI", U("\u8BA1\u5212\u8D77\u6B62"), U("\u5B9E\u9645\u8D77\u6B62"), U("\u5F02\u5E38/\u5907\u6CE8\u65E5\u671F"), U("Delay\u5929\u6570"), U("Delay \u539F\u56E0 / \u6279\u6CE8\u5185\u5BB9"), U("\u8D23\u4EFB\u5F52\u5C5E\u5206\u7C7B"), U("\u6539\u5584\u5BF9\u7B56 / \u8DDF\u8E2A\u72B6\u6001"))
    With rptWs.Range("A3:L3")
        .Font.Name = FONT_MAIN: .Font.Size = 10: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(72, 72, 74)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    rptWs.Range("K3").Interior.Color = RGB(0, 113, 227) ' /
    rptWs.Rows(3).RowHeight = 24
    
    outRow = 4
    recCnt = 0
    totalDelayDays = 0
    deptCnt = 0
    
    ' 3. 2 r=r+1=
    For r = 8 To lastRow Step 2
        If CStr(srcWs.Cells(r, 9).Value) = U("\u8BA1\u5212") Then
            stageName = Trim(CStr(srcWs.Cells(r, 1).MergeArea.Cells(1, 1).Value))
            itemName = Trim(CStr(srcWs.Cells(r, 2).MergeArea.Cells(1, 1).Value))
            deptName = Trim(CStr(srcWs.Cells(r, 3).MergeArea.Cells(1, 1).Value))
            If deptName = "" Then deptName = U("\u672A\u6307\u5B9A\u90E8\u95E8")
            driName = Trim(CStr(srcWs.Cells(r, 4).MergeArea.Cells(1, 1).Value))
            
            planSt = srcWs.Cells(r, 5).Value: planEd = srcWs.Cells(r, 6).Value
            actSt = srcWs.Cells(r + 1, 5).Value: actEd = srcWs.Cells(r + 1, 6).Value
            
            If IsDate(planSt) And IsDate(planEd) Then
                planWin = Format(CDate(planSt), "m/d") & " ~ " & Format(CDate(planEd), "m/d")
            Else
                planWin = "-"
            End If
            If IsDate(actSt) And IsDate(actEd) Then
                actWin = Format(CDate(actSt), "m/d") & " ~ " & Format(CDate(actEd), "m/d")
            Else
                actWin = "-"
            End If
            
            delayDays = 0
            If IsDate(planEd) And IsDate(actEd) Then
                If CDate(actEd) > CDate(planEd) Then
                    delayDays = CLng(CDate(actEd) - CDate(planEd))
                End If
            End If
            
            ' Delay
            taskCmtCnt = 0
            overdueCmtCnt = 0
            For rr = r To r + 1
                For c = 5 To colEnd
                    cmtTxt = GetCellCommentTextSafe(srcWs.Cells(rr, c))
                    If Len(cmtTxt) > 0 Then
                        taskCmtCnt = taskCmtCnt + 1
                        If c >= 10 And rr = r + 1 And IsDate(planEd) Then
                            cellDate = srcWs.Cells(3, c).Value
                            If IsDate(cellDate) Then
                                If CDate(cellDate) > CDate(planEd) Then overdueCmtCnt = overdueCmtCnt + 1
                            End If
                        End If
                    End If
                Next c
            Next rr
            
            taskCmtIdx = 0
            assignedDelay = 0
            
            ' 3a)
            If taskCmtCnt > 0 Then
                For rr = r To r + 1
                    For c = 5 To colEnd
                        cmtTxt = GetCellCommentTextSafe(srcWs.Cells(rr, c))
                        If Len(cmtTxt) > 0 Then
                            taskCmtIdx = taskCmtIdx + 1
                            recCnt = recCnt + 1
                            If c >= 10 Then
                                cellDate = srcWs.Cells(3, c).Value
                                If IsDate(cellDate) Then
                                    cellDateStr = Format(CDate(cellDate), "yyyy/m/d")
                                Else
                                    cellDateStr = "-"
                                End If
                            Else
                                If delayDays > 0 And IsDate(actEd) Then cellDateStr = Format(CDate(actEd), "yyyy/m/d") Else cellDateStr = planWin
                            End If
                            
                            ' Delay SUM
                            rowDelayVal = 0
                            If delayDays > 0 Then
                                If taskCmtCnt = 1 Then
                                    rowDelayVal = delayDays
                                ElseIf overdueCmtCnt = delayDays And c >= 10 And rr = r + 1 And IsDate(planEd) And IsDate(srcWs.Cells(3, c).Value) Then
                                    If CDate(srcWs.Cells(3, c).Value) > CDate(planEd) Then rowDelayVal = 1
                                ElseIf assignedDelay = 0 Then
                                    rowDelayVal = delayDays
                                End If
                                assignedDelay = assignedDelay + rowDelayVal
                            End If
                            
                            ' ---
                            savedResp = "": savedAct = ""
                            recKey = stageName & "|" & itemName & "|" & cellDateStr
                            For k = 1 To cacheCnt
                                If cacheKeys(k) = recKey Then
                                    savedResp = cacheResp(k): savedAct = cacheAct(k)
                                    Exit For
                                End If
                            Next k
                            
                            WriteDelayReportRow rptWs, outRow, recCnt, stageName, itemName, deptName, driName, _
                                                planWin, actWin, cellDateStr, rowDelayVal, cmtTxt, savedResp, savedAct
                            AddUniqueDept deptList, deptCnt, deptName
                            outRow = outRow + 1
                        End If
                    Next c
                Next rr
            End If
            
            ' 3b)
            If delayDays > 0 Then
                totalDelayDays = totalDelayDays + delayDays
                If taskCmtCnt = 0 Then
                    recCnt = recCnt + 1
                    If delayDays = 1 Then
                        cellDateStr = Format(CDate(actEd), "yyyy/m/d")
                    Else
                        cellDateStr = Format(CDate(planEd) + 1, "m/d") & " ~ " & Format(CDate(actEd), "m/d")
                    End If
                    savedResp = "": savedAct = ""
                    recKey = stageName & "|" & itemName & "|" & cellDateStr
                    For k = 1 To cacheCnt
                        If cacheKeys(k) = recKey Then
                            savedResp = cacheResp(k): savedAct = cacheAct(k)
                            Exit For
                        End If
                    Next k
                    WriteDelayReportRow rptWs, outRow, recCnt, stageName, itemName, deptName, driName, _
                                        planWin, actWin, cellDateStr, delayDays, U("\uFF08\u5DF2\u5EF6\u671F\uFF0C\u5F85\u5728\u65E5\u7A0B\u8868\u5BF9\u5E94\u683C\u8865\u5145Delay\u539F\u56E0\uFF09"), savedResp, savedAct
                    rptWs.Cells(outRow, 10).Interior.Color = RGB(255, 246, 232)
                    rptWs.Cells(outRow, 10).Font.Color = RGB(198, 105, 0)
                    AddUniqueDept deptList, deptCnt, deptName
                    outRow = outRow + 1
                End If
            End If
        End If
    Next r
    
    ' 4. ( 2 )
    rptWs.Range("A2").Value = U("\u63D0\u53D6\u6765\u6E90\uFF1A") & srcWs.Name & U("  |  \u5171\u63D0\u53D6 ") & recCnt & U(" \u6761\u8BB0\u5F55  |  \u7D2F\u8BA1\u5EF6\u671F ") & totalDelayDays & U(" \u5929  |  \u751F\u6210\u65F6\u95F4\uFF1A") & Format(Now, "yyyy/m/d hh:mm") & U("  |  \u63D0\u793A\uFF1AK\u5217\u652F\u6301\u4E0B\u62C9\u9009\u62E9\u6216\u76F4\u63A5\u624B\u52A8\u8F93\u5165\u5206\u7C7B\uFF0C\u4E0B\u65B9\u7EDF\u8BA1\u4E0E\u56FE\u8868\u5B9E\u65F6\u8054\u52A8")
    With rptWs.Range("A2:L2")
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Bold = True: .Font.Color = C_NAVY
        .Interior.Color = RGB(245, 245, 247)
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
    End With
    
    If recCnt = 0 Then
        rptWs.Range("A4:L4").Merge
        rptWs.Range("A4").Value = U("\u5F53\u524D\u65E5\u7A0B\u8868\u6682\u65E0 Delay \u5EF6\u671F\u9879\u6216\u5355\u5143\u683C\u6279\u6CE8\u5185\u5BB9\u3002")
        rptWs.Range("A4").Font.Name = FONT_MAIN: rptWs.Range("A4").Font.Size = 10: rptWs.Range("A4").Font.Color = RGB(100, 116, 139)
        rptWs.Range("A4").HorizontalAlignment = xlCenter: rptWs.Range("A4").VerticalAlignment = xlCenter
        rptWs.Rows(4).RowHeight = 28
        lastDataRow = 4
    Else
        lastDataRow = outRow - 1
        ' K ShowError = False
        With rptWs.Range("K4:K" & lastDataRow).Validation
            .Delete
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, _
                 Operator:=xlBetween, Formula1:=DELAY_RESP_CATEGORIES
            .IgnoreBlank = True
            .InCellDropdown = True
            .ShowInput = True
            .InputTitle = U("\u8D23\u4EFB\u5F52\u5C5E\u5206\u7C7B")
            .InputMessage = U("\u53EF\u70B9\u51FB\u4E0B\u62C9\u9009\u62E9\u9884\u8BBE\u5206\u7C7B\uFF0C\u4E5F\u53EF\u76F4\u63A5\u624B\u52A8\u8F93\u5165\u81EA\u5B9A\u4E49\u5206\u7C7B\u3002")
            .ShowError = False
        End With
        rptWs.Range("K4:K" & lastDataRow).Interior.Color = RGB(239, 246, 255)
        rptWs.Range("K4:K" & lastDataRow).Font.Color = RGB(30, 58, 138)
    End If
    
    ' 5.
    ApplyAppleExcelBorders rptWs.Range("A3:L" & lastDataRow)
    
    rptWs.Columns("A").ColumnWidth = 6
    rptWs.Columns("B").ColumnWidth = 11
    rptWs.Columns("C").ColumnWidth = 19
    rptWs.Columns("D").ColumnWidth = 11
    rptWs.Columns("E").ColumnWidth = 9
    rptWs.Columns("F").ColumnWidth = 13
    rptWs.Columns("G").ColumnWidth = 13
    rptWs.Columns("H").ColumnWidth = 13
    rptWs.Columns("I").ColumnWidth = 11
    rptWs.Columns("J").ColumnWidth = 32
    rptWs.Columns("K").ColumnWidth = 18
    rptWs.Columns("L").ColumnWidth = 22
    
    ' 6. +
    If recCnt > 0 Then
        BuildDelayAnalyticsAndCharts rptWs, lastDataRow, deptList, deptCnt, totalDelayDays
    End If
    
    rptWs.Activate
    rptWs.Range("K4").Select
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox U("\u5DF2\u751F\u6210\u300A") & rptName & U("\u300B\u8FFD\u8E2A\u4E0E\u5206\u6790\u770B\u677F\uFF01") & vbCrLf & _
           U("\u00B7 \u5171\u63D0\u53D6 ") & recCnt & U(" \u6761\u8BB0\u5F55\uFF08\u7D2F\u8BA1\u5EF6\u671F ") & totalDelayDays & U(" \u5929\uFF09") & vbCrLf & _
           U("\u00B7 K \u5217\u300C\u8D23\u4EFB\u5F52\u5C5E\u5206\u7C7B\u300D\u652F\u6301\u4E0B\u62C9\u9009\u62E9\u6216\u76F4\u63A5\u624B\u52A8\u8F93\u5165\uFF0C\u4FEE\u6539\u540E\u4E0B\u65B9\u7EDF\u8BA1\u8868\u4E0E\u53CC\u56FE\u8868\u5B9E\u65F6\u8054\u52A8\u66F4\u65B0\uFF01") & vbCrLf & _
           U("\u00B7 \u518D\u6B21\u5237\u65B0\u6C47\u603B\u65F6\uFF0C\u5DF2\u586B\u5199\u7684\u8D23\u4EFB\u5F52\u5C5E\u4E0E\u6539\u5584\u5BF9\u7B56\u5C06\u81EA\u52A8\u4FDD\u7559\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrHandler:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox U("\u63D0\u53D6 Delay \u5F02\u5E38\u6C47\u603B\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Sub AddUniqueDept(ByRef deptList() As String, ByRef deptCnt As Long, ByVal deptName As String)
    Dim i As Long
    For i = 1 To deptCnt
        If deptList(i) = deptName Then Exit Sub
    Next i
    deptCnt = deptCnt + 1
    ReDim Preserve deptList(1 To deptCnt)
    deptList(deptCnt) = deptName
End Sub

Private Sub BuildDelayAnalyticsAndCharts( _
    ByVal rptWs As Worksheet, ByVal lastDataRow As Long, _
    ByRef deptList() As String, ByVal deptCnt As Long, ByVal totalDelayDays As Long)
    
    Dim secRow As Long, hdrRow As Long, dataStart As Long
    Dim i As Long, r As Long, deptEnd As Long, deptTot As Long
    Dim cats As Variant, catCnt As Long, catEnd As Long, catTot As Long
    Dim maxTotRow As Long, edgeIdx As Variant
    Dim chartTop As Double, chartH As Double
    Dim chObj1 As ChartObject, chObj2 As ChartObject
    Dim srs As Series, ptIdx As Long
    Dim palette As Variant
    Dim dRange As String, iRange As String, kRange As String
    
    dRange = "$D$4:$D$" & lastDataRow
    iRange = "$I$4:$I$" & lastDataRow
    kRange = "$K$4:$K$" & lastDataRow
    
    secRow = lastDataRow + 2
    hdrRow = secRow + 1
    dataStart = hdrRow + 1
    
    ' ---
    rptWs.Range("A" & secRow & ":L" & secRow).Merge
    rptWs.Range("A" & secRow).Value = U("Delay \u8D23\u4EFB\u90E8\u95E8\u4E0E\u5F52\u5C5E\u5206\u7C7B\u7EDF\u8BA1\u5206\u6790\uFF08\u52A8\u6001\u516C\u5F0F\u9A71\u52A8 \u00B7 \u4FEE\u6539\u4E0A\u65B9\u5206\u7C7B\u5373\u65F6\u5237\u65B0\u56FE\u8868\uFF09")
    With rptWs.Range("A" & secRow & ":L" & secRow)
        .Font.Name = FONT_MAIN: .Font.Size = 10.5: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(30, 41, 59)
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
    End With
    rptWs.Rows(secRow).RowHeight = 24
    
    ' ================= (A..E) Delay =================
    rptWs.Range("A" & hdrRow & ":E" & hdrRow).Value = Array(U("\u62C5\u5F53\u90E8\u95E8"), U("\u5F02\u5E38\u9879\u6570"), U("\u7D2F\u8BA1Delay(\u5929)"), U("\u5929\u6570\u5360\u6BD4"), U("\u9879\u6570\u5360\u6BD4"))
    With rptWs.Range("A" & hdrRow & ":E" & hdrRow)
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(72, 72, 74)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    rptWs.Rows(hdrRow).RowHeight = 22
    
    For i = 1 To deptCnt
        r = dataStart + i - 1
        rptWs.Cells(r, 1).Value = deptList(i)
        rptWs.Cells(r, 2).Formula = "=COUNTIF(" & dRange & ",A" & r & ")"
        rptWs.Cells(r, 3).Formula = "=SUMIF(" & dRange & ",A" & r & "," & iRange & ")"
    Next i
    deptEnd = dataStart + deptCnt - 1
    deptTot = deptEnd + 1
    
    For r = dataStart To deptEnd
        rptWs.Cells(r, 4).Formula = "=IF($C$" & deptTot & ">0,C" & r & "/$C$" & deptTot & ",0)"
        rptWs.Cells(r, 5).Formula = "=IF($B$" & deptTot & ">0,B" & r & "/$B$" & deptTot & ",0)"
    Next r
    
    rptWs.Cells(deptTot, 1).Value = U("\u5408\u8BA1")
    rptWs.Cells(deptTot, 2).Formula = "=SUM(B" & dataStart & ":B" & deptEnd & ")"
    rptWs.Cells(deptTot, 3).Formula = "=SUM(C" & dataStart & ":C" & deptEnd & ")"
    rptWs.Cells(deptTot, 4).Formula = "=IF(C" & deptTot & ">0,1,0)"
    rptWs.Cells(deptTot, 5).Formula = "=IF(B" & deptTot & ">0,1,0)"
    
    With rptWs.Range("A" & dataStart & ":E" & deptTot)
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Color = C_NAVY
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ApplyAppleExcelBorders rptWs.Range("A" & hdrRow & ":E" & deptTot)
    rptWs.Range("C" & dataStart & ":C" & deptTot).NumberFormat = U("0""\u5929""")
    rptWs.Range("D" & dataStart & ":E" & deptTot).NumberFormat = "0.0%"
    With rptWs.Range("A" & deptTot & ":E" & deptTot)
        .Font.Bold = True: .Interior.Color = RGB(245, 245, 247)
    End With

    
    ' ================= (G..K) Delay =================
    cats = Split(DELAY_RESP_CATEGORIES, ",")
    catCnt = UBound(cats) - LBound(cats) + 1
    
    rptWs.Range("G" & hdrRow & ":K" & hdrRow).Value = Array(U("\u8D23\u4EFB\u5F52\u5C5E\u5206\u7C7B"), U("\u5F02\u5E38\u9879\u6570"), U("\u7D2F\u8BA1Delay(\u5929)"), U("\u5929\u6570\u5360\u6BD4"), U("\u9879\u6570\u5360\u6BD4"))
    With rptWs.Range("G" & hdrRow & ":K" & hdrRow)
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(0, 113, 227)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    
    For i = 0 To catCnt - 1
        r = dataStart + i
        rptWs.Cells(r, 7).Value = Trim(CStr(cats(i)))
        rptWs.Cells(r, 8).Formula = "=COUNTIF(" & kRange & ",G" & r & ")"
        rptWs.Cells(r, 9).Formula = "=SUMIF(" & kRange & ",G" & r & "," & iRange & ")"
    Next i
    
    ' () 100%
    r = dataStart + catCnt
    rptWs.Cells(r, 7).Value = U("\u5176\u4ED6(\u624B\u52A8\u586B\u5199)")
    rptWs.Cells(r, 8).Formula = "=MAX(0,COUNTA(" & kRange & ")-SUM(H" & dataStart & ":H" & (r - 1) & "))"
    rptWs.Cells(r, 9).Formula = "=MAX(0,SUMIF(" & kRange & ",""<>""," & iRange & ")-SUM(I" & dataStart & ":I" & (r - 1) & "))"
    
    r = dataStart + catCnt + 1
    rptWs.Cells(r, 7).Value = U("\u5F85\u5206\u7C7B")
    rptWs.Cells(r, 8).Formula = "=COUNTBLANK(" & kRange & ")"
    rptWs.Cells(r, 9).Formula = "=SUMIF(" & kRange & ",""""," & iRange & ")"
    
    catEnd = r
    catTot = catEnd + 1
    
    For r = dataStart To catEnd
        rptWs.Cells(r, 10).Formula = "=IF($I$" & catTot & ">0,I" & r & "/$I$" & catTot & ",0)"
        rptWs.Cells(r, 11).Formula = "=IF($H$" & catTot & ">0,H" & r & "/$H$" & catTot & ",0)"
    Next r
    
    rptWs.Cells(catTot, 7).Value = U("\u5408\u8BA1")
    rptWs.Cells(catTot, 8).Formula = "=SUM(H" & dataStart & ":H" & catEnd & ")"
    rptWs.Cells(catTot, 9).Formula = "=SUM(I" & dataStart & ":I" & catEnd & ")"
    rptWs.Cells(catTot, 10).Formula = "=IF(I" & catTot & ">0,1,0)"
    rptWs.Cells(catTot, 11).Formula = "=IF(H" & catTot & ">0,1,0)"
    
    With rptWs.Range("G" & dataStart & ":K" & catTot)
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Color = C_NAVY
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ApplyAppleExcelBorders rptWs.Range("G" & hdrRow & ":K" & catTot)
    rptWs.Range("G" & dataStart & ":G" & catEnd).HorizontalAlignment = xlLeft
    rptWs.Range("I" & dataStart & ":I" & catTot).NumberFormat = U("0""\u5929""")
    rptWs.Range("J" & dataStart & ":K" & catTot).NumberFormat = "0.0%"
    With rptWs.Range("G" & catTot & ":K" & catTot)
        .Font.Bold = True: .Interior.Color = RGB(245, 245, 247)
    End With

    
    maxTotRow = IIf(deptTot > catTot, deptTot, catTot)
    For r = dataStart To maxTotRow
        rptWs.Rows(r).RowHeight = 20
    Next r
    
    ' ---
    DFM_AutoFitSheet rptWs

    ' ================= =================
    chartTop = rptWs.Rows(maxTotRow + 2).Top
    chartH = 265
    palette = Array(RGB(0, 113, 227), RGB(239, 68, 68), RGB(255, 149, 0), RGB(16, 185, 129), _
                    RGB(139, 92, 246), RGB(14, 165, 233), RGB(236, 72, 153), RGB(100, 116, 139))
    
    On Error Resume Next
    ' 1 A..F Delay
    Set chObj1 = rptWs.ChartObjects.Add( _
        Left:=rptWs.Columns("A").Left, _
        Top:=chartTop, _
        Width:=rptWs.Range("A1:F1").Width - 6, _
        Height:=chartH)
    With chObj1.Chart
        .ChartType = xlPie
        If totalDelayDays > 0 Then
            .SetSourceData Source:=rptWs.Range("A" & dataStart & ":A" & deptEnd & ",C" & dataStart & ":C" & deptEnd)
            .HasTitle = True
            .ChartTitle.Text = U("\u5404\u62C5\u5F53\u90E8\u95E8 Delay \u5929\u6570\u5360\u6BD4")
        Else
            .SetSourceData Source:=rptWs.Range("A" & dataStart & ":A" & deptEnd & ",B" & dataStart & ":B" & deptEnd)
            .HasTitle = True
            .ChartTitle.Text = U("\u5404\u62C5\u5F53\u90E8\u95E8 \u5F02\u5E38/\u5907\u6CE8\u9879\u6570\u5360\u6BD4")
        End If
        .ChartTitle.Font.Name = FONT_MAIN: .ChartTitle.Font.Size = 11: .ChartTitle.Font.Bold = True
        .ChartTitle.Font.Color = C_NAVY
        .HasLegend = True
        .Legend.Position = xlLegendPositionBottom
        .ChartArea.Format.Line.Visible = msoFalse
        .PlotArea.Format.Line.Visible = msoFalse
        .Legend.Font.Name = FONT_MAIN: .Legend.Font.Size = 9
        Set srs = .SeriesCollection(1)
        srs.HasDataLabels = True
        With srs.DataLabels
            .ShowCategoryName = True
            .ShowValue = True
            .ShowPercentage = True
            .Separator = " "
            .Font.Name = FONT_MAIN: .Font.Size = 9: .Font.Bold = True
        End With
        For ptIdx = 1 To srs.Points.Count
            srs.Points(ptIdx).Format.Fill.ForeColor.RGB = CLng(palette((ptIdx - 1) Mod 8))
        Next ptIdx
    End With
    chObj1.ShapeRange.Line.Visible = msoFalse
    
    ' 2 G..LDelay Delay vs
    Set chObj2 = rptWs.ChartObjects.Add( _
        Left:=rptWs.Columns("G").Left, _
        Top:=chartTop, _
        Width:=rptWs.Range("G1:L1").Width, _
        Height:=chartH)
    With chObj2.Chart
        .ChartType = xlBarClustered
        .SetSourceData Source:=rptWs.Range("G" & hdrRow & ":I" & catEnd), PlotBy:=xlColumns
        .HasTitle = True
        .ChartTitle.Text = U("Delay \u8D23\u4EFB\u5F52\u5C5E\u5206\u7C7B\u5206\u5E03\uFF08\u5929\u6570 vs \u9879\u6570\uFF09")
        .ChartTitle.Font.Name = FONT_MAIN: .ChartTitle.Font.Size = 11: .ChartTitle.Font.Bold = True
        .ChartTitle.Font.Color = C_NAVY
        .HasLegend = True
        .Legend.Position = xlLegendPositionBottom
        .ChartArea.Format.Line.Visible = msoFalse
        .PlotArea.Format.Line.Visible = msoFalse
        .Legend.Font.Name = FONT_MAIN: .Legend.Font.Size = 9
        .Axes(xlCategory).TickLabels.Font.Name = FONT_MAIN
        .Axes(xlCategory).TickLabels.Font.Size = 9
        .Axes(xlValue).TickLabels.Font.Name = FONT_MAIN
        .Axes(xlValue).TickLabels.Font.Size = 9
        If .SeriesCollection.Count >= 1 Then
            .SeriesCollection(1).Format.Fill.ForeColor.RGB = RGB(59, 130, 246)  ' -
            .SeriesCollection(1).HasDataLabels = True
            .SeriesCollection(1).DataLabels.Font.Size = 8.5
        End If
        If .SeriesCollection.Count >= 2 Then
            .SeriesCollection(2).Format.Fill.ForeColor.RGB = RGB(239, 68, 68)   ' Delay -
            .SeriesCollection(2).HasDataLabels = True
            .SeriesCollection(2).DataLabels.Font.Size = 8.5
        End If
    End With
    chObj2.ShapeRange.Line.Visible = msoFalse
    On Error GoTo 0
End Sub

Private Sub WriteDelayReportRow( _
    ByVal rptWs As Worksheet, ByVal rowIdx As Long, ByVal seqNo As Long, _
    ByVal stageName As String, ByVal itemName As String, ByVal deptName As String, ByVal driName As String, _
    ByVal planWin As String, ByVal actWin As String, ByVal dateStr As String, _
    ByVal delayNum As Long, ByVal reasonTxt As String, ByVal respCat As String, ByVal actionTxt As String)
    
    rptWs.Cells(rowIdx, 1).Value = seqNo
    rptWs.Cells(rowIdx, 2).Value = stageName
    rptWs.Cells(rowIdx, 3).Value = itemName
    rptWs.Cells(rowIdx, 4).Value = deptName
    rptWs.Cells(rowIdx, 5).Value = driName
    rptWs.Cells(rowIdx, 6).Value = planWin
    rptWs.Cells(rowIdx, 7).Value = actWin
    rptWs.Cells(rowIdx, 8).Value = dateStr
    rptWs.Cells(rowIdx, 9).Value = delayNum
    rptWs.Cells(rowIdx, 9).NumberFormat = U("+0""\u5929"";-0""\u5929"";""\u2014""")
    rptWs.Cells(rowIdx, 10).Value = reasonTxt
    rptWs.Cells(rowIdx, 11).Value = respCat
    rptWs.Cells(rowIdx, 12).Value = actionTxt
    
    With rptWs.Range(rptWs.Cells(rowIdx, 1), rptWs.Cells(rowIdx, 12))
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Color = RGB(30, 41, 59)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .WrapText = True
        If rowIdx Mod 2 = 1 Then .Interior.Color = C_SLATE_BG
    End With
    rptWs.Cells(rowIdx, 3).HorizontalAlignment = xlLeft
    rptWs.Cells(rowIdx, 10).HorizontalAlignment = xlLeft
    rptWs.Cells(rowIdx, 12).HorizontalAlignment = xlLeft
    If delayNum > 0 Then
        rptWs.Cells(rowIdx, 9).Font.Bold = True
        rptWs.Cells(rowIdx, 9).Font.Color = RGB(215, 0, 21)
        rptWs.Cells(rowIdx, 9).Interior.Color = RGB(255, 238, 237)
    End If
    rptWs.Rows(rowIdx).AutoFit
    If rptWs.Rows(rowIdx).RowHeight < 22 Then rptWs.Rows(rowIdx).RowHeight = 22
End Sub

Private Function GetCellCommentTextSafe(ByVal cell As Range) As String
    Dim rawTxt As String, pos As Long
    rawTxt = ""
    On Error Resume Next
    If Not cell.Comment Is Nothing Then
        rawTxt = CStr(cell.Comment.Text)
    End If
    If Len(rawTxt) = 0 Then
        If Not cell.CommentThreaded Is Nothing Then
            rawTxt = CStr(cell.CommentThreaded.Text)
        End If
    End If
    On Error GoTo 0
    rawTxt = Trim(Replace(rawTxt, vbCrLf, vbLf))
    If Len(rawTxt) > 0 Then
        ' Excel :
        pos = InStr(1, rawTxt, ":" & vbLf)
        If pos > 0 And pos <= 24 Then
            rawTxt = Trim(Mid(rawTxt, pos + 2))
        Else
            pos = InStr(1, rawTxt, U("\uFF1A") & vbLf)
            If pos > 0 And pos <= 24 Then rawTxt = Trim(Mid(rawTxt, pos + 2))
        End If
    End If
    GetCellCommentTextSafe = rawTxt
End Function


' ============================================================================
' (v2.6 /)
' ============================================================================
Public Sub Excel_AddOrEditComment()
    Dim cell As Range, cmt As Comment
    Dim existingTxt As String, newTxt As String
    Dim cnt As Long
    
    On Error GoTo ErrHandler
    If ActiveSheet Is Nothing Then Exit Sub
    If Not TypeOf Selection Is Range Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u9700\u8981\u6DFB\u52A0\u6216\u4FEE\u6539\u6279\u6CE8\u7684\u5355\u5143\u683C\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    If Selection.Cells.CountLarge > 200 Then
        MsgBox U("\u5355\u6B21\u6279\u91CF\u6DFB\u52A0\u6279\u6CE8\u8BF7\u52FF\u8D85\u8FC7 200 \u4E2A\u5355\u5143\u683C\uFF0C\u8BF7\u7F29\u5C0F\u9009\u533A\u540E\u91CD\u8BD5\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    existingTxt = GetCellCommentTextSafe(ActiveCell)
    newTxt = InputBox(U("\u8BF7\u8F93\u5165\u6279\u6CE8 / Delay \u539F\u56E0\u5185\u5BB9\uFF08\u652F\u6301\u591A\u683C\u6279\u91CF\u5199\u5165\uFF0C\u65E0\u591A\u4F59\u4F5C\u8005\u524D\u7F00\uFF09\uFF1A"), _
                      U("DFM \u5DE5\u5177\u7BB1 - \u6DFB\u52A0/\u7F16\u8F91\u6279\u6CE8"), existingTxt)
    If StrPtr(newTxt) = 0 Then Exit Sub ' ---
    newTxt = Trim(newTxt)
    If Len(newTxt) = 0 Then Exit Sub
    
    SaveUndoSnapshot ActiveSheet, U("\u6DFB\u52A0/\u7F16\u8F91\u6279\u6CE8")
    Application.ScreenUpdating = False
    cnt = 0
    For Each cell In Selection.Cells
        On Error Resume Next
        cell.ClearComments
        On Error GoTo ErrHandler
        Set cmt = cell.AddComment(newTxt)
        On Error Resume Next
        With cmt.Shape
            .TextFrame.Characters.Font.Name = FONT_MAIN
            .TextFrame.Characters.Font.Size = 9.5
            .TextFrame.Characters.Font.Bold = False
            .TextFrame.AutoSize = True
            .Fill.ForeColor.RGB = RGB(255, 251, 235)
        End With
        On Error GoTo ErrHandler
        cnt = cnt + 1
    Next cell
    Application.ScreenUpdating = True
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u6DFB\u52A0/\u7F16\u8F91\u6279\u6CE8\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_ToggleShowAllComments()
    Dim ws As Worksheet, cmt As Comment
    Dim anyHidden As Boolean
    
    On Error GoTo ErrHandler
    If ActiveSheet Is Nothing Or TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set ws = ActiveSheet
    If ws.Comments.Count = 0 Then
        MsgBox U("\u5F53\u524D\u5DE5\u4F5C\u8868\u6682\u65E0\u6279\u6CE8\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    anyHidden = False
    For Each cmt In ws.Comments
        If Not cmt.Visible Then
            anyHidden = True
            Exit For
        End If
    Next cmt
    
    Application.ScreenUpdating = False
    If anyHidden Or Application.DisplayCommentIndicator <> xlCommentAndIndicator Then
        For Each cmt In ws.Comments
            cmt.Visible = True
        Next cmt
        Application.DisplayCommentIndicator = xlCommentAndIndicator
    Else
        For Each cmt In ws.Comments
            cmt.Visible = False
        Next cmt
        Application.DisplayCommentIndicator = xlCommentIndicatorOnly
    End If
    Application.ScreenUpdating = True
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u5207\u6362\u6279\u6CE8\u663E\u793A\u72B6\u6001\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_DeleteSelectedComments()
    Dim targetRng As Range, cell As Range
    Dim hasCmt As Boolean
    
    On Error GoTo ErrHandler
    If ActiveSheet Is Nothing Then Exit Sub
    If Not TypeOf Selection Is Range Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u9700\u8981\u5220\u9664\u6279\u6CE8\u7684\u5355\u5143\u683C\u533A\u57DF\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    Set targetRng = Intersect(Selection, ActiveSheet.UsedRange)
    If targetRng Is Nothing Then
        MsgBox U("\u5F53\u524D\u9009\u533A\u6CA1\u6709\u53EF\u5220\u9664\u7684\u6279\u6CE8\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    hasCmt = False
    For Each cell In targetRng.Cells
        If Len(GetCellCommentTextSafe(cell)) > 0 Then
            hasCmt = True
            Exit For
        End If
        On Error Resume Next
        If Not cell.Comment Is Nothing Then hasCmt = True: Exit For
        If Not cell.CommentThreaded Is Nothing Then hasCmt = True: Exit For
        On Error GoTo ErrHandler
    Next cell
    
    If Not hasCmt Then
        MsgBox U("\u5F53\u524D\u9009\u533A\u6CA1\u6709\u53EF\u5220\u9664\u7684\u6279\u6CE8\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    SaveUndoSnapshot ActiveSheet, U("\u5220\u9664\u6279\u6CE8")
    Application.ScreenUpdating = False
    targetRng.ClearComments
    Application.ScreenUpdating = True
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u5220\u9664\u6279\u6CE8\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub


' ============================================================================
' (v2.8 ITEM )
' ============================================================================
Private Function IsMajorMilestoneItem(ByVal itemTxt As String, ByVal isBold As Boolean) As Boolean
    Dim s As String, dotPos As Long
    s = Trim(itemTxt)
    If Len(s) = 0 Then
        IsMajorMilestoneItem = False
        Exit Function
    End If
    ' 1.1 / 1.2 / 2.1 / 10.2 .
    dotPos = InStr(1, s, ".")
    If dotPos > 1 And dotPos < Len(s) Then
        If IsNumeric(Left(s, dotPos - 1)) And IsNumeric(Mid(s, dotPos + 1, 1)) Then
            IsMajorMilestoneItem = False
            Exit Function
        End If
    End If
    ' ---
    IsMajorMilestoneItem = True
End Function

Public Sub Excel_GenerateMilestoneArrow(Optional ByVal targetWs As Worksheet = Nothing, Optional ByVal silentMode As Boolean = False)
    Dim ws As Worksheet, wsTmp As Worksheet
    Dim lastRow As Long, r As Long, i As Long
    Dim itemTxt As String, projTitle As String
    Dim planSt As Variant, planEd As Variant, actEd As Variant, progVal As Variant
    Dim msNames() As String, msDates() As String, msStatus() As Long
    Dim msCnt As Long
    Dim prevScreen As Boolean
    
    ' ---
    Dim cardLeft As Double, cardTop As Double, cardW As Double, cardH As Double
    Dim arrowStartX As Double, arrowEndX As Double, arrowLen As Double, lineY As Double
    Dim firstNodeX As Double, lastNodeX As Double, nodeX As Double
    Dim isTop As Boolean, dotSize As Double, stemLen As Double
    Dim lblW As Double, lblH As Double, lblTop As Double
    Dim dotColor As Long, txtDateColor As Long
    Dim shp As Shape, grpShp As Shape
    Dim shpNames() As String, shpCnt As Long
    Dim idx As Long
    
    On Error GoTo ErrHandler
    If targetWs Is Nothing Then
        Set ws = ActiveSheet
        If CStr(ws.Range("E6").Value) <> U("\u8BA1\u5212\u5F00\u59CB") Or CStr(ws.Range("I6").Value) <> U("\u8BA1\u5212") Then
            Set ws = Nothing
            For Each wsTmp In ActiveWorkbook.Worksheets
                If wsTmp.Visible = xlSheetVisible And wsTmp.Name <> UNDO_SNAP_NAME Then
                    If CStr(wsTmp.Range("E6").Value) = U("\u8BA1\u5212\u5F00\u59CB") And CStr(wsTmp.Range("I6").Value) = U("\u8BA1\u5212") Then
                        Set ws = wsTmp
                        Exit For
                    End If
                End If
            Next wsTmp
            If ws Is Nothing Then
                If Not silentMode Then Set ws = PromptPickScheduleSheet(U("\u5173\u952E\u91CC\u7A0B\u7891\u56FE"))
                If ws Is Nothing Then Exit Sub
            End If
        End If
    Else
        Set ws = targetWs
    End If
    
    lastRow = ws.Cells(ws.Rows.Count, 9).End(xlUp).Row
    If lastRow < 9 Then
        If Not silentMode Then MsgBox U("\u5F53\u524D\u5236\u5907\u8BA1\u5212\u8868\u6682\u65E0\u4EFB\u52A1\u6570\u636E\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    ' 1. ITEM 1.1 / 1.2
Dim msLevelIn As String, msLevel As Long
    Dim stgDict As Object, stgKeys As Variant, stgIdx As Long
    Dim stgName As String, stgMaxEd() As Date, stgHasEd() As Boolean, stgStat() As Long
    Dim sMap As Long

    msLevel = 2
    If Not silentMode Then
        msLevelIn = InputBox( _
            U("\u8BF7\u9009\u62E9\u5173\u952E\u91CC\u7A0B\u7891\u56FE\u7684\u751F\u6210\u5C42\u7EA7\uFF1A") & vbCrLf & _
            U("  1 = \u4E00\u7EA7\u76EE\u5F55\uFF08\u6309\u3010\u5185\u5BB9\u3011\u5217\u9636\u6BB5\u6C47\u603B\uFF0C\u4EE5\u6BCF\u4E2A\u9636\u6BB5\u6700\u7EC8\u7ED3\u675F\u65F6\u95F4\u4E3A\u8282\u70B9\uFF09") & vbCrLf & _
            U("  2 = \u4E8C\u7EA7\u76EE\u5F55\uFF08\u6309\u3010ITEM\u3011\u5217\u4EFB\u52A1\u9879\u751F\u6210\uFF0C\u5C55\u793A\u7EC6\u5206\u8282\u70B9\uFF09"), _
            U("DFM \u5DE5\u5177\u7BB1 - \u5173\u952E\u91CC\u7A0B\u7891\u5C42\u7EA7\u9009\u62E9"), "1")
        If StrPtr(msLevelIn) = 0 Then Exit Sub
        If CLng(Val(Trim(msLevelIn))) = 1 Then msLevel = 1 Else msLevel = 2
    End If

    msCnt = 0
    If msLevel = 1 Then
        Set stgDict = CreateObject("Scripting.Dictionary")
        For r = 8 To lastRow Step 2
            If CStr(ws.Cells(r, 9).Value) = U("\u8BA1\u5212") Then
                stgName = Trim(CStr(ws.Cells(r, 1).MergeArea.Cells(1, 1).Value))
                If Len(stgName) > 0 Then
                    If Not stgDict.Exists(stgName) Then
                        msCnt = msCnt + 1
                        stgDict.Add stgName, msCnt
                        ReDim Preserve msNames(1 To msCnt)
                        ReDim Preserve stgMaxEd(1 To msCnt)
                        ReDim Preserve stgHasEd(1 To msCnt)
                        ReDim Preserve stgStat(1 To msCnt)
                        msNames(msCnt) = stgName
                        stgHasEd(msCnt) = False
                        stgStat(msCnt) = 0
                    End If
                    sMap = CLng(stgDict(stgName))
                    planEd = ws.Cells(r, 6).Value
                    planSt = ws.Cells(r, 5).Value
                    actEd = ws.Cells(r + 1, 6).Value
                    If IsDate(planEd) Then
                        If Not stgHasEd(sMap) Or CDate(planEd) > stgMaxEd(sMap) Then
                            stgMaxEd(sMap) = CDate(planEd)
                            stgHasEd(sMap) = True
                        End If
                    ElseIf IsDate(planSt) And Not stgHasEd(sMap) Then
                        stgMaxEd(sMap) = CDate(planSt)
                        stgHasEd(sMap) = True
                    End If
                    If IsDate(planEd) And IsDate(actEd) Then
                        If CDate(actEd) > CDate(planEd) Then stgStat(sMap) = 2
                    End If
                End If
            End If
        Next r
        If msCnt > 0 Then
            ReDim msDates(1 To msCnt)
            ReDim msStatus(1 To msCnt)
            For i = 1 To msCnt
                If stgHasEd(i) Then msDates(i) = Format(stgMaxEd(i), "m/d") Else msDates(i) = U("\u5F85\u5B9A")
                msStatus(i) = stgStat(i)
            Next i
        End If
    Else
        For r = 8 To lastRow Step 2
            If CStr(ws.Cells(r, 9).Value) = U("\u8BA1\u5212") Then
                itemTxt = Trim(CStr(ws.Cells(r, 2).MergeArea.Cells(1, 1).Value))
                If IsMajorMilestoneItem(itemTxt, ws.Cells(r, 2).Font.Bold) Or Trim(CStr(ws.Range("A8").MergeArea.Cells(1, 1).Value)) = U("\u642C\u5165") Then
                    If Len(itemTxt) > 0 Then
                        msCnt = msCnt + 1
                        ReDim Preserve msNames(1 To msCnt)
                        ReDim Preserve msDates(1 To msCnt)
                        ReDim Preserve msStatus(1 To msCnt)

                        msNames(msCnt) = itemTxt
                        planSt = ws.Cells(r, 5).Value
                        planEd = ws.Cells(r, 6).Value
                        actEd = ws.Cells(r + 1, 6).Value
                        progVal = ws.Cells(r + 1, 8).Value

                        If IsDate(planEd) Then
                            msDates(msCnt) = Format(CDate(planEd), "m/d")
                        ElseIf IsDate(planSt) Then
                            msDates(msCnt) = Format(CDate(planSt), "m/d")
                        Else
                            msDates(msCnt) = U("\u5F85\u5B9A")
                        End If

                        msStatus(msCnt) = 0
                        If IsDate(planEd) And IsDate(actEd) Then
                            If CDate(actEd) > CDate(planEd) Then msStatus(msCnt) = 2
                        End If
                        If msStatus(msCnt) = 0 And IsNumeric(progVal) And CStr(ws.Range("H6").Value) = U("\u8FDB\u5EA6\u6BD4") Then
                            If CDbl(progVal) >= 1# Then msStatus(msCnt) = 1
                        End If
                    End If
                End If
            End If
        Next r
    End If
    
    If msCnt = 0 Then
        If Not silentMode Then MsgBox U("\u672A\u5728 ITEM \u5217\u8BC6\u522B\u5230\u5173\u952E\u5927\u8282\u70B9\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    prevScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False
    
    ' 2.
    For idx = ws.Shapes.Count To 1 Step -1
        If Left(ws.Shapes(idx).Name, 7) = "DFM_MS_" Or ws.Shapes(idx).Name = "DFM_MILESTONE_GROUP" Then
            ws.Shapes(idx).Delete
        End If
    Next idx
    
    ' 3. Milestone layout selector: 1 = Single-row compact | 2 = Multi-row relaxed (8/row)
    Dim msModeStr As String, msMode As Long, stepPt As Double, modeDesc As String
    Dim perRow As Long, numRows As Long, rowNodes As Long, rowIdx As Long, colIdx As Long
    Dim rowH As Double, maxRowNodes As Long, rowStart As Long, rowEnd As Long, segW As Double
    Application.ScreenUpdating = prevScreen
    msModeStr = InputBox( _
        U("\u8BF7\u9009\u62E9\u5173\u952E\u91CC\u7A0B\u7891\u56FE\u6392\u5E03\u65B9\u5F0F\uFF08\u5171 ") & msCnt & U(" \u4E2A\u8282\u70B9\uFF09\uFF1A") & vbCrLf & _
        U("  1 = \u5355\u884C\u7D27\u51D1\u6392\u5E03\uFF08\u4E00\u6392\u6A2A\u5411\u5C55\u793A\uFF09") & vbCrLf & _
        U("  2 = \u591A\u884C\u5BBD\u677E\u5E76\u6392\uFF08\u6BCF\u6392\u6700\u591A8\u70B9\u81EA\u52A8\u6298\u884C\uFF0C\u63A8\u8350\uFF09"), _
        U("DFM \u5DE5\u5177\u7BB1 - \u91CC\u7A0B\u7891\u56FE\u5E03\u5C40\u9009\u62E9"), "2")
    If StrPtr(msModeStr) = 0 Then Exit Sub
    Application.ScreenUpdating = False
    msMode = Val(Trim(msModeStr))
    If msMode = 1 Then
        perRow = msCnt
        stepPt = 64#
        rowH = 185#
        modeDesc = U("\u5355\u884C\u7D27\u51D1\u6392\u5E03")
    Else
        perRow = 8
        stepPt = 86#
        rowH = 195#
        modeDesc = U("\u591A\u884C\u5BBD\u677E\u5E76\u6392")
    End If
    numRows = ((msCnt - 1) \ perRow) + 1
    maxRowNodes = IIf(msCnt >= perRow, perRow, msCnt)

    arrowLen = (maxRowNodes - 1) * stepPt + 120#
    If arrowLen < 380# Then arrowLen = 380#
    If msMode <> 1 And arrowLen > 780# Then arrowLen = 780#

    cardLeft = ws.Columns("A").Left + 6#
    cardTop = ws.Rows(lastRow + 2).Top
    cardW = arrowLen + 70#
    cardH = 42# + numRows * rowH

    dotSize = 11#
    stemLen = 16#
    lblW = 104#
    lblH = 38#
    shpCnt = 0

    ' 3a) Apple Card Background
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, cardLeft, cardTop, cardW, cardH)
    shp.Name = "DFM_MS_BG"
    shp.Adjustments(1) = 0.03
    shp.Fill.ForeColor.RGB = RGB(255, 255, 255)
    shp.Line.ForeColor.RGB = RGB(229, 229, 234)
    shp.Line.Weight = 1#
    shpCnt = shpCnt + 1: ReDim Preserve shpNames(1 To shpCnt): shpNames(shpCnt) = shp.Name

    ' 3b) Header Title
    projTitle = Trim(CStr(ws.Range("A1").Value))
    If projTitle = "" Then projTitle = ws.Name
    Set shp = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, cardLeft + 16#, cardTop + 8#, cardW - 32#, 22#)
    shp.Name = "DFM_MS_TITLE"
    shp.Fill.Visible = msoFalse: shp.Line.Visible = msoFalse
    With shp.TextFrame2.TextRange
        .Text = projTitle & U(" \u2014 \u5173\u952E\u91CC\u7A0B\u7891\u8DEF\u7EBF\u56FE\uFF08\u5171 ") & msCnt & U(" \u4E2A\u5927\u8282\u70B9 \u00B7 ") & modeDesc & U("\uFF09")
        .Font.NameFarEast = FONT_MAIN: .Font.Name = FONT_MAIN
        .Font.Size = 10.5: .Font.Bold = True: .Font.Fill.ForeColor.RGB = C_NAVY
    End With
    shpCnt = shpCnt + 1: ReDim Preserve shpNames(1 To shpCnt): shpNames(shpCnt) = shp.Name

    ' 3c) Draw each row (up to 8 nodes per row)
    For rowIdx = 0 To numRows - 1
        rowStart = rowIdx * perRow + 1
        rowEnd = IIf((rowIdx + 1) * perRow < msCnt, (rowIdx + 1) * perRow, msCnt)
        rowNodes = rowEnd - rowStart + 1
        lineY = cardTop + 36# + rowIdx * rowH + 92#
        arrowStartX = cardLeft + 35#
        segW = IIf(rowNodes = maxRowNodes, arrowLen, ((rowNodes - 1) * stepPt + 120#))
        If segW > arrowLen Then segW = arrowLen
        If segW < 280# Then segW = 280#
        arrowEndX = arrowStartX + segW
        firstNodeX = arrowStartX + 48#
        lastNodeX = arrowEndX - 54#

        Set shp = ws.Shapes.AddConnector(msoConnectorStraight, arrowStartX, lineY, arrowEndX, lineY)
        shp.Name = "DFM_MS_ARROW_" & rowIdx
        shp.Line.ForeColor.RGB = RGB(29, 111, 232)
        shp.Line.Weight = 2.5
        shp.Line.EndArrowheadStyle = msoArrowheadTriangle
        shp.Line.EndArrowheadLength = msoArrowheadLengthMedium
        shp.Line.EndArrowheadWidth = msoArrowheadWidthMedium
        shpCnt = shpCnt + 1: ReDim Preserve shpNames(1 To shpCnt): shpNames(shpCnt) = shp.Name

        For i = rowStart To rowEnd
            colIdx = i - rowStart
            If rowNodes = 1 Then
                nodeX = (arrowStartX + arrowEndX) / 2#
            Else
                nodeX = firstNodeX + colIdx * ((lastNodeX - firstNodeX) / (rowNodes - 1))
            End If
            isTop = ((colIdx Mod 2) = 0)
            Select Case msStatus(i)
                Case 1: dotColor = RGB(34, 197, 94): txtDateColor = RGB(36, 138, 61)
                Case 2: dotColor = RGB(239, 68, 68): txtDateColor = RGB(215, 0, 21)
                Case Else: dotColor = RGB(37, 99, 235): txtDateColor = RGB(0, 113, 227)
            End Select

            If isTop Then
                Set shp = ws.Shapes.AddConnector(msoConnectorStraight, nodeX, lineY - dotSize / 2#, nodeX, lineY - dotSize / 2# - stemLen)
            Else
                Set shp = ws.Shapes.AddConnector(msoConnectorStraight, nodeX, lineY + dotSize / 2#, nodeX, lineY + dotSize / 2# + stemLen)
            End If
            shp.Name = "DFM_MS_STEM_" & i
            shp.Line.ForeColor.RGB = RGB(238, 244, 251): shp.Line.Weight = 1#
            shpCnt = shpCnt + 1: ReDim Preserve shpNames(1 To shpCnt): shpNames(shpCnt) = shp.Name

            Set shp = ws.Shapes.AddShape(msoShapeOval, nodeX - dotSize / 2#, lineY - dotSize / 2#, dotSize, dotSize)
            shp.Name = "DFM_MS_DOT_" & i
            shp.Fill.ForeColor.RGB = dotColor
            shp.Line.ForeColor.RGB = RGB(255, 255, 255): shp.Line.Weight = 1.5
            shpCnt = shpCnt + 1: ReDim Preserve shpNames(1 To shpCnt): shpNames(shpCnt) = shp.Name

            If isTop Then
                lblTop = lineY - dotSize / 2# - stemLen - lblH
            Else
                lblTop = lineY + dotSize / 2# + stemLen + 2#
            End If
            Set shp = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, nodeX - lblW / 2#, lblTop, lblW, lblH)
            shp.Name = "DFM_MS_LBL_" & i
            shp.Fill.Visible = msoFalse: shp.Line.Visible = msoFalse
            On Error Resume Next
            shp.TextFrame2.MarginLeft = 2#: shp.TextFrame2.MarginRight = 2#
            shp.TextFrame2.MarginTop = 1#: shp.TextFrame2.MarginBottom = 1#
            shp.TextFrame2.WordWrap = msoTrue
            shp.TextFrame2.VerticalAnchor = IIf(isTop, msoAnchorBottom, msoAnchorTop)
            With shp.TextFrame2.TextRange
                .Text = msNames(i) & vbLf & msDates(i)
                .ParagraphFormat.Alignment = msoAlignCenter
                .Font.NameFarEast = FONT_MAIN: .Font.Name = FONT_MAIN
                .Font.Size = 8.5: .Font.Bold = True: .Font.Fill.ForeColor.RGB = C_NAVY
                .Lines(2).Font.Size = 8#: .Lines(2).Font.Bold = False: .Lines(2).Font.Fill.ForeColor.RGB = txtDateColor
            End With
            On Error GoTo ErrHandler
            shpCnt = shpCnt + 1: ReDim Preserve shpNames(1 To shpCnt): shpNames(shpCnt) = shp.Name
        Next i
    Next rowIdx

    ' 4. / PPT
    On Error Resume Next
    Set grpShp = ws.Shapes.Range(shpNames).Group
    If Not grpShp Is Nothing Then grpShp.Name = "DFM_MILESTONE_GROUP"
    On Error GoTo ErrHandler
    
    Application.ScreenUpdating = prevScreen
    If Not silentMode Then
        ws.Activate
        ws.Cells(lastRow + 2, 1).Select
        MsgBox U("\u5DF2\u751F\u6210\u300A\u5173\u952E\u91CC\u7A0B\u7891\u7BAD\u5934\u5BFC\u5411\u56FE\u300B\uFF08\u5171 ") & msCnt & U(" \u4E2A ITEM \u5927\u8282\u70B9\uFF09\uFF01") & vbCrLf & _
               U("\u00B7 \u5DF2\u6309\u8282\u70B9\u6570\u91CF\u81EA\u52A8\u4F38\u7F29\u84DD\u8272\u7BAD\u5934\u957F\u5EA6\uFF0C\u5E76\u91C7\u7528\u4E0A\u4E0B\u9519\u4F4D\u5747\u8DDD\u6392\u5E03") & vbCrLf & _
               U("\u00B7 \u6574\u4E2A\u56FE\u5F62\u5DF2\u7EC4\u5408\u4E3A\u5355\u4E00\u5BF9\u8C61\uFF0C\u53EF\u76F4\u63A5\u62D6\u62FD\u6216 Ctrl+C \u590D\u5236\u7C98\u8D34\u5230 PPT \u6C47\u62A5\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    End If
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = prevScreen
    If Not silentMode Then MsgBox U("\u751F\u6210\u5173\u952E\u91CC\u7A0B\u7891\u56FE\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub



' ============================================================================
' AOI Optics Selection & Storage Planner v3.0 (Left: Line-Scan | Right: Area-Scan)
' ============================================================================
Private Sub BuildSingleOpticsBoard()
    Dim wb As Workbook, ws As Worksheet
    Dim shtName As String, baseName As String, suffix As Long
    Dim edgeIdx As Variant, fc As FormatCondition
    
    On Error GoTo ErrHandler
    Set wb = ActiveWorkbook
    Application.ScreenUpdating = False
    
    baseName = U("AOI\u5149\u5B66\u9009\u578B\u8BA1\u7B97")
    shtName = baseName
    suffix = 1
    Do While SheetExistsInWb(wb, shtName)
        suffix = suffix + 1
        shtName = baseName & "(" & suffix & ")"
    Loop
    
    Set ws = wb.Worksheets.Add(After:=ActiveSheet)
    ws.Name = shtName
    
    ' (A1:I2)
    ws.Range("A1:I1").Merge
    ws.Range("A1").Value = U("AOI \u5149\u5B66\u9009\u578B\u4E0E\u5B58\u50A8\u89C4\u5212\u4E13\u5BB6\u770B\u677F\uFF08\u5DE6\uFF1A\u7EBF\u626B Line-Scan  |  \u53F3\uFF1A\u9762\u9635 Area-Scan\uFF09")
    With ws.Range("A1:I1")
        .Font.Name = FONT_MAIN: .Font.Size = 13: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = C_NAVY
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ws.Rows(1).RowHeight = 30
    
    ws.Range("A2:I2").Merge
    ws.Range("A2").Value = U("\u4F7F\u7528\u8BF4\u660E\uFF1A\u6D45\u7EFF\u5E95\u84DD\u5B57 = \u624B\u52A8\u8F93\u5165 / \u4E0B\u62C9\u9009\u62E9\uFF08\u542B\u5B9A\u7126/\u8FDC\u5FC3\u3001\u98DE\u62CD/\u5B9A\u62CD\u5207\u6362\uFF09 | \u767D\u5E95\u9ED1\u5B57 = \u5168\u81EA\u52A8\u516C\u5F0F\u8054\u52A8 | \u957F\u5EA6\u7EDF\u4E00 mm\u3001\u50CF\u5143/\u7CBE\u5EA6 um")
    With ws.Range("A2:I2")
        .Font.Name = FONT_MAIN: .Font.Size = 9: .Font.Bold = True: .Font.Color = C_NAVY
        .Interior.Color = RGB(245, 245, 247)
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
    End With
    ws.Rows(2).RowHeight = 20
    
    ' ( 3 )
    ws.Range("A3:D3").Value = Array(U("\u7EBF\u626B\u53C2\u6570\u9879\u76EE"), U("\u6570\u503C / \u7ED3\u679C"), U("\u5355\u4F4D"), U("\u516C\u5F0F\u903B\u8F91\u4E0E\u5149\u5B66/\u5DE5\u7A0B\u6821\u6838"))
    ws.Range("F3:I3").Value = Array(U("\u9762\u9635\u53C2\u6570\u9879\u76EE"), U("\u6570\u503C / \u7ED3\u679C"), U("\u5355\u4F4D"), U("\u516C\u5F0F\u903B\u8F91\u4E0E\u5149\u5B66/\u5DE5\u7A0B\u6821\u6838"))
    With ws.Range("A3:D3")
        .Font.Name = FONT_MAIN: .Font.Size = 10: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(72, 72, 74)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    With ws.Range("F3:I3")
        .Font.Name = FONT_MAIN: .Font.Size = 10: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(72, 72, 74)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ws.Rows(3).RowHeight = 24
    
    ' ==================== (A:D) Line-Scan ====================
    WriteCalcBannerCol ws, 4, 1, U("\u4E00\u3001\u7EBF\u626B\u5149\u5B66\u3001\u89C6\u91CE\u62FC\u63A5\u4E0E\u52A8\u6001\u884C\u9891\u6821\u6838"), RGB(0, 113, 227)
    WriteCalcRowCol ws, 5, 1, U("\u76F8\u673A\u5206\u8FA8\u7387 (\u6A2A\u5411)"), 8192, "pixel", U("\u8F93\u5165\uFF1A\u5E38\u89C1 4096 / 8192 / 16384"), True, "#,##0"
    WriteCalcRowCol ws, 6, 1, U("\u50CF\u5143\u5927\u5C0F"), 3.75, "um", U("\u8F93\u5165\uFF1ASensor \u5355\u50CF\u5143\u7269\u7406\u5C3A\u5BF8"), True, "0.00"
    WriteCalcRowCol ws, 7, 1, U("\u76EE\u6807\u5355\u50CF\u7D20\u7CBE\u5EA6"), 40, "um", U("\u8F93\u5165\uFF1A\u5DE5\u827A\u8981\u6C42\u7684\u50CF\u7D20\u7269\u7406\u7CBE\u5EA6"), True, "0.00"
    WriteCalcRowCol ws, 8, 1, U("\u955C\u5934\u7C7B\u578B"), U("\u666E\u901A\u5B9A\u7126\u955C\u5934"), U("\u4E0B\u62C9"), U("\u4E0B\u62C9\u5207\u6362\uFF1A\u666E\u901A\u5B9A\u7126\u955C\u5934 / \u8FDC\u5FC3\u955C\u5934"), True, "@"
    WriteCalcRowCol ws, 9, 1, U("\u955C\u5934\u7126\u8DDD (f)"), 60, "mm", U("\u8F93\u5165\uFF1A\u5B9A\u7126\u6A21\u5F0F\u751F\u6548\uFF08\u8FDC\u5FC3\u6A21\u5F0F\u81EA\u52A8\u5FFD\u7565\uFF09"), True, "0.0"
    WriteCalcRowCol ws, 10, 1, U("\u8BBE\u5B9A\u5DE5\u4F5C\u8DDD\u79BB (WD)"), 200, "mm", U("\u8F93\u5165\uFF1A\u7ED3\u6784\u5141\u8BB8\u7684\u5B9E\u9645\u5DE5\u4F5C\u8DDD\u79BB"), True, "0.0"
    WriteCalcRowCol ws, 11, 1, U("\u955C\u5934\u5149\u5708 (F#)"), 4, "F", U("\u8F93\u5165\uFF1A\u7528\u4E8E\u4F30\u7B97\u5149\u5B66\u666F\u6DF1\uFF08\u5E38\u89C1 2.8 / 4 / 5.6\uFF09"), True, "0.0"
    WriteCalcRowCol ws, 12, 1, U("\u5355\u50CF\u7D20\u5B57\u8282\u6570"), 1, "Byte/px", U("\u8F93\u5165\uFF1A8bit\u7070\u5EA6=1 | 10/12bit=2 | RGB=3"), True, "0"
    WriteCalcRowCol ws, 13, 1, U("\u9776\u9762\u5BBD\u5EA6 & \u63A8\u8350\u63A5\u53E3"), U("=TEXT(B5*B6/1000,""0.00"")&""mm (""&IF(B5*B6/1000<=16,""C\u53E3"",IF(B5*B6/1000<=35,""F\u53E3/M42"",""M58/M72""))&"")"""), "", U("\u9776\u9762=\u5206\u8FA8\u7387\u00D7\u50CF\u5143/1000\uFF0C\u9632\u955C\u5934\u50CF\u5708\u4E0D\u8DB3\u8D77\u6697\u89D2"), False, "@"
    WriteCalcRowCol ws, 14, 1, U("\u5149\u5B66\u653E\u5927\u500D\u7387 (M)"), "=IF(B7>0,B6/B7,0)", U("\u00D7"), U("\u516C\u5F0F\uFF1A\u50CF\u5143\u5927\u5C0F / \u5355\u50CF\u7D20\u7CBE\u5EA6"), False, "0.0000"
    WriteCalcRowCol ws, 15, 1, U("\u7406\u8BBA WD / \u7126\u8DDD\u6821\u6838"), U("=IF(B8=""\u8FDC\u5FC3\u955C\u5934"",""\u8FDC\u5FC3\u56FA\u5B9AWD (\u76F4\u9009 ""&TEXT(B14,""0.00"")&""\u00D7)"",TEXT(IF(B14>0,B9*(1+1/B14),0),""0.0"")&""mm (\u5339\u914DWD\u9700f\u2248""&TEXT(IF(B14>0,B10/(1+1/B14),0),""0.0"")&""mm)"")"), "", U("\u5B9A\u7126\u6A21\u5F0F\u81EA\u52A8\u6821\u6838 f \u4E0E\u8BBE\u5B9A WD \u662F\u5426\u5339\u914D"), False, "@"
    WriteCalcRowCol ws, 16, 1, U("\u5149\u5B66\u666F\u6DF1 (DOF)"), "=IF(B14>0,2*B11*B6/(B14*B14*1000),0)", "mm", U("\u4F30\u7B97\uFF1A2\u00D7F#\u00D7\u50CF\u5143 / (M^2\u00D71000)\uFF0C\u8BC4\u4F30\u7FD8\u66F2\u5BB9\u5FCD\u5EA6"), False, "0.00"
    WriteCalcRowCol ws, 17, 1, U("\u5355\u76F8\u673A\u6709\u6548\u89C6\u573A (FOV)"), "=B5*B7/1000", "mm", U("\u516C\u5F0F\uFF1A\u5206\u8FA8\u7387 \u00D7 \u5355\u50CF\u7D20\u7CBE\u5EA6 / 1000"), False, "0.00"
    WriteCalcRowCol ws, 18, 1, U("\u4EA7\u54C1\u957F\u8FB9 (\u626B\u63CF\u65B9\u5411)"), 453.6, "mm", U("\u8F93\u5165\uFF1A\u6CBF\u8FD0\u52A8\u626B\u63CF\u65B9\u5411\u7684\u4EA7\u54C1\u957F\u5EA6"), True, "0.00"
    WriteCalcRowCol ws, 19, 1, U("\u4EA7\u54C1\u77ED\u8FB9 (\u89C6\u573A\u65B9\u5411)"), 282.7, "mm", U("\u8F93\u5165\uFF1A\u6CBF\u7EBF\u626B\u89C6\u91CE\u65B9\u5411\u7684\u4EA7\u54C1\u5BBD\u5EA6"), True, "0.00"
    WriteCalcRowCol ws, 20, 1, U("\u62FC\u63A5\u91CD\u53E0\u7387 (\u8D85\u89C6\u573A\u7528)"), 0.05, "%", U("\u8F93\u5165\uFF1A\u8D85\u89C6\u573A\u9700\u591A\u76F8\u673A\u62FC\u63A5\u65F6\u7684\u91CD\u53E0\u6BD4\u4F8B"), True, "0%"
    WriteCalcRowCol ws, 21, 1, U("\u89C6\u573A\u5360\u6BD4 & \u62FC\u63A5\u5224\u5B9A"), U("=IF(B17<=0,""-"",IF(B19<=B17*0.92,""PASS (""&TEXT(B19/B17,""0.0%"")&"" \u00B7 1\u53F0)"",IF(B19<=B17,""\u8B66\u544A (""&TEXT(B19/B17,""0.0%"")&"" \u4F59\u91CF\u7D27)"",""\u9700\u62FC\u63A5 (""&ROUNDUP((B19-B17*B20)/(B17*(1-B20)),0)&""\u53F0)"")))"), "", U("<=92% PASS | 92~100% \u8B66\u544A | >100% \u81EA\u52A8\u7B97\u62FC\u63A5\u53F0\u6570"), False, "@"
    WriteCalcRowCol ws, 22, 1, U("\u5355\u6B21\u626B\u63CF\u9700\u6C42 TT"), 2, "s", U("\u8F93\u5165\uFF1A\u626B\u5B8C\u4EA7\u54C1\u957F\u8FB9\u5141\u8BB8\u7684\u65F6\u95F4"), True, "0.00"
    WriteCalcRowCol ws, 23, 1, U("\u9700\u6C42\u8FD0\u52A8\u901F\u5EA6"), "=IF(B22>0,B18/B22,0)", "mm/s", U("\u516C\u5F0F\uFF1A\u4EA7\u54C1\u957F\u8FB9 / \u9700\u6C42TT"), False, "0.00"
    WriteCalcRowCol ws, 24, 1, U("\u771F\u5B9E\u9700\u6C42\u884C\u9891"), "=IF(B7>0,B23/B7,0)", "kHz", U("\u516C\u5F0F\uFF1A\u901F\u5EA6(mm/s) / \u5355\u50CF\u7D20\u7CBE\u5EA6(um) = kHz"), False, "0.00"
    WriteCalcRowCol ws, 25, 1, U("\u5355\u884C\u6700\u5927\u66DD\u5149\u4E0A\u9650"), "=IF(B24>0,1000/B24,0)", "us", U("\u516C\u5F0F\uFF1A1000 / \u884C\u9891(kHz)\uFF0C\u5224\u65AD\u5149\u5F3A\u662F\u5426\u9700 TDI/\u9AD8\u4EAE\u7EBF\u5149"), False, "0.0"
    WriteCalcRowCol ws, 26, 1, U("\u5B9E\u65F6\u5E26\u5BBD & \u63A8\u8350\u63A5\u53E3"), "=TEXT(B5*B24*1000*B12/1024/1024,""0.0"")&"" MB/s (""&IF(B5*B24*1000*B12/1024/1024<=100,""GigE"",IF(B5*B24*1000*B12/1024/1024<=500,""5GigE/CL-B"",IF(B5*B24*1000*B12/1024/1024<=1000,""10GigE/CXP-6"",""CXP-12"")))&"")""", "", U("\u6309\u5B9E\u65F6\u5E26\u5BBD\u81EA\u52A8\u63A8\u8350\u5DE5\u4E1A\u76F8\u673A\u63A5\u53E3"), False, "@"
    
    WriteCalcBannerCol ws, 28, 1, U("\u4E8C\u3001\u7EBF\u626B\u7B97\u6CD5\u62C6\u56FE\u3001\u8282\u62CD\u4E0E\u5B58\u50A8\u65E5\u7A0B\u89C4\u5212"), RGB(58, 58, 60)
    WriteCalcRowCol ws, 29, 1, U("\u7B97\u6CD5\u5355\u5F20\u9AD8\u5EA6 (1CT)"), 5000, U("\u884C"), U("\u8F93\u5165\uFF1A\u7B97\u6CD5\u5355\u6B21\u63A8\u7406\u5207\u56FE\u7684\u50CF\u7D20\u884C\u6570"), True, "#,##0"
    WriteCalcRowCol ws, 30, 1, U("\u5F85\u68C0\u56FE\u50CF\u603B\u957F"), 15000, "mm", U("\u8F93\u5165\uFF1A\u6574\u4EF6/\u6574\u5377\u68C0\u6D4B\u603B\u957F\uFF08mm\uFF0C\u5982 15000mm=15m\uFF09"), True, "#,##0"
    WriteCalcRowCol ws, 31, 1, U("\u62C6\u89E3\u56FE\u50CF\u603B\u5F20\u6570"), "=IF(B29*B7>0,ROUNDUP(B30/(B29*B7/1000),0),0)", U("\u5F20"), U("\u516C\u5F0F\uFF1AROUNDUP(\u603B\u957Fmm / \u5355\u5F20\u8986\u76D6\u957F\u5EA6mm, 0)"), False, "#,##0"
    WriteCalcRowCol ws, 32, 1, U("\u5355\u5F20\u7B97\u6CD5\u8BA1\u7B97\u65F6\u95F4"), 0.6, "s", U("\u8F93\u5165\uFF1A\u5355\u5F20\u56FE\u5E73\u5747\u63A8\u7406\u8017\u65F6"), True, "0.00"
    WriteCalcRowCol ws, 33, 1, U("\u5E76\u884C\u5904\u7406\u901A\u9053 / \u663E\u5361\u6570"), 1, U("\u8DEF"), U("\u8F93\u5165\uFF1A\u9ED8\u8BA4 1 \u8DEF\uFF1B\u8D85\u65F6\u53EF\u6539 2/4 \u6A21\u62DF\u591A\u5361\u5E76\u884C"), True, "0"
    WriteCalcRowCol ws, 34, 1, U("\u5BA2\u6237\u89C4\u683C\u65F6\u95F4 / \u4E2A"), 46, "s", U("\u8F93\u5165\uFF1A\u5BA2\u6237\u8981\u6C42\u5355\u4EF6/\u7535\u82AF\u603B\u8282\u62CD\u4E0A\u9650"), True, "0.00"
    WriteCalcRowCol ws, 35, 1, U("\u603B\u8BA1\u7B97\u65F6\u95F4 & \u8282\u62CD\u5224\u5B9A"), U("=IF(B33>0,IF(B31*B32/B33<=B34,""PASS (""&TEXT(B31*B32/B33,""0.0"")&""s \u00B7 \u4F59""&TEXT(B34-B31*B32/B33,""0.0"")&""s)"",""NG (""&TEXT(B31*B32/B33,""0.0"")&""s \u00B7 \u8D85""&TEXT(B31*B32/B33-B34,""0.0"")&""s)""),""-"")"), "", U("\u81EA\u52A8\u6821\u6838\uFF1A\u603B\u8BA1\u7B97\u65F6\u95F4 <= \u5BA2\u6237\u89C4\u683C\u65F6\u95F4 \u5373 PASS"), False, "@"
    WriteCalcRowCol ws, 36, 1, U("\u5355\u4EF6\u603B\u5BB9\u91CF & \u7406\u8BBA UPH"), "=TEXT(B5*B29*B12/1024/1024*B31,""#,##0.0"")&"" MB | UPH ""&TEXT(IF(B34>0,3600/B34,0),""0.0"")", "", U("\u5355\u4EF6\u56FE\u50CF\u5BB9\u91CF(MB) \u4E0E \u6BCF\u5C0F\u65F6\u7406\u8BBA\u4EA7\u80FD(3600/\u89C4\u683C\u65F6\u95F4)"), False, "@"
    WriteCalcRowCol ws, 37, 1, U("\u6BCF\u65E5\u6709\u6548\u5DE5\u4F5C\u65F6\u957F"), 7, "H/Day", U("\u8F93\u5165\uFF1A\u4EA7\u7EBF\u65E5\u5747\u5F00\u673A\u8FD0\u884C\u5C0F\u65F6\u6570"), True, "0.0"
    WriteCalcRowCol ws, 38, 1, U("\u8BBE\u5907\u7A3C\u52A8\u7387"), 0.9, "%", U("\u8F93\u5165\uFF1A\u6263\u9664\u6362\u578B/\u62A5\u8B66\u635F\u8017\uFF0C\u9ED8\u8BA4 90% \u53EF\u624B\u6539"), True, "0%"
    WriteCalcRowCol ws, 39, 1, U("\u6BCF\u6708\u5DE5\u4F5C\u5929\u6570"), 26, U("\u5929/\u6708"), U("\u8F93\u5165\uFF1A\u9ED8\u8BA4 26 \u5929/\u6708\uFF0C\u53EF\u6309\u6392\u73ED\u7075\u6D3B\u8C03\u6574"), True, "0"
    WriteCalcRowCol ws, 40, 1, U("\u5B58\u539F\u56FE\u5360\u6BD4"), 1#, "%", U("\u8F93\u5165\uFF1A100%=\u5168\u5B58\u539F\u56FE | \u4EC5\u5B58NG\u56FE\u53EF\u586B 5%~10%"), True, "0%"
    WriteCalcRowCol ws, 41, 1, U("\u56FE\u50CF\u683C\u5F0F\u538B\u7F29\u7387"), 1#, "%", U("\u4E0B\u62C9/\u624B\u586B\uFF1A100%=BMP/RAW | 40%=PNG | 15%~20%=JPG"), True, "0%"
    WriteCalcRowCol ws, 42, 1, U("\u5B9E\u9645\u65E5\u5B58\u50A8\u91CF"), "=IF(B34>0,(3600/B34)*B37*B38*(B5*B29*B12/1048576*B31)/1048576*B40*B41,0)", "TB/Day", U("\u4E25\u8C28\u53E3\u5F84\uFF1AUPH\u00D7\u65F6\u957F\u00D7\u7A3C\u52A8\u7387\u00D7\u5355\u4EF6\u5BB9\u91CF\u00D7\u5B58\u56FE\u6BD4\u00D7\u538B\u7F29\u7387"), False, "0.000"
    WriteCalcRowCol ws, 43, 1, U("\u5B9E\u9645\u6708\u5B58\u50A8\u91CF"), "=B42*B39", U("TB/\u6708"), U("\u516C\u5F0F\uFF1A\u5B9E\u9645\u65E5\u5B58\u50A8\u91CF \u00D7 \u6BCF\u6708\u5DE5\u4F5C\u5929\u6570"), False, "0.00"
    WriteCalcRowCol ws, 44, 1, U("\u73B0\u6709\u786C\u4EF6\u53EF\u7528\u7A7A\u95F4"), 10, "TB", U("\u8F93\u5165\uFF1A\u5DE5\u63A7\u673A/\u670D\u52A1\u5668\u5F53\u524D\u5B9E\u9645\u53EF\u7528\u786C\u76D8\u7A7A\u95F4"), True, "0.0"
    WriteCalcRowCol ws, 45, 1, U("\u5BA2\u6237\u8981\u6C42\u6700\u4F4E\u5B58\u56FE\u5929\u6570"), 26, U("\u5929"), U("\u8F93\u5165\uFF1A\u5BA2\u6237\u5408\u540C/\u8FFD\u6EAF\u8981\u6C42\u7684\u5B58\u56FE\u5929\u6570\uFF08\u598226\u5929=1\u6708\uFF09"), True, "0"
    WriteCalcRowCol ws, 46, 1, U("\u53EF\u5B58\u5929\u6570 & \u786C\u76D8\u6269\u5BB9\u5224\u5B9A"), U("=IF(B42<=0,""-"",IF(B44/B42>=B45,""PASS (\u53EF\u5B58""&TEXT(B44/B42,""0.0"")&""\u5929 / ""&TEXT(IF(B39>0,B44/B42/B39,0),""0.0"")&""\u6708)"",""NG (\u4EC5""&TEXT(B44/B42,""0.0"")&""\u5929 \u00B7 \u9700\u914D""&TEXT(B42*B45/0.85,""0.0"")&""TB)""))"), "", U("\u630985%\u786C\u76D8\u53EF\u7528\u7387\u53CD\u63A8\u6240\u9700\u6807\u79F0\u786C\u76D8\u603B\u5BB9\u91CF"), False, "@"
    
    ' ==================== (F:I) Area-Scan ====================
    WriteCalcBannerCol ws, 4, 6, U("\u4E00\u3001\u9762\u9635\u5149\u5B66\u3001\u62CD\u7167\u70B9\u4F4D\u4E0E\u98DE\u62CD\u62D6\u5F71\u6821\u6838"), RGB(0, 113, 227)
    WriteCalcRowCol ws, 5, 6, U("\u76F8\u673A\u6A2A\u5411\u5206\u8FA8\u7387 (H)"), 5120, "pixel", U("\u8F93\u5165\uFF1A\u5982 2448(5M) / 5120(25M) / 9344(65M)"), True, "#,##0"
    WriteCalcRowCol ws, 6, 6, U("\u76F8\u673A\u7EB5\u5411\u5206\u8FA8\u7387 (V)"), 5120, "pixel", U("\u8F93\u5165\uFF1A\u5982 2048(5M) / 5120(25M) / 7000(65M)"), True, "#,##0"
    WriteCalcRowCol ws, 7, 6, U("\u50CF\u5143\u5927\u5C0F"), 2.5, "um", U("\u8F93\u5165\uFF1ASensor \u5355\u50CF\u5143\u7269\u7406\u5C3A\u5BF8"), True, "0.00"
    WriteCalcRowCol ws, 8, 6, U("\u76EE\u6807\u5355\u50CF\u7D20\u7CBE\u5EA6"), 10, "um", U("\u8F93\u5165\uFF1A\u5DE5\u827A\u8981\u6C42\u7684\u50CF\u7D20\u7269\u7406\u7CBE\u5EA6"), True, "0.00"
    WriteCalcRowCol ws, 9, 6, U("\u955C\u5934\u7C7B\u578B"), U("\u666E\u901A\u5B9A\u7126\u955C\u5934"), U("\u4E0B\u62C9"), U("\u4E0B\u62C9\u5207\u6362\uFF1A\u666E\u901A\u5B9A\u7126\u955C\u5934 / \u8FDC\u5FC3\u955C\u5934"), True, "@"
    WriteCalcRowCol ws, 10, 6, U("\u955C\u5934\u7126\u8DDD (f)"), 50, "mm", U("\u8F93\u5165\uFF1A\u5B9A\u7126\u6A21\u5F0F\u751F\u6548\uFF08\u8FDC\u5FC3\u6A21\u5F0F\u81EA\u52A8\u5FFD\u7565\uFF09"), True, "0.0"
    WriteCalcRowCol ws, 11, 6, U("\u8BBE\u5B9A\u5DE5\u4F5C\u8DDD\u79BB (WD)"), 250, "mm", U("\u8F93\u5165\uFF1A\u7ED3\u6784\u5141\u8BB8\u7684\u5B9E\u9645\u5DE5\u4F5C\u8DDD\u79BB"), True, "0.0"
    WriteCalcRowCol ws, 12, 6, U("\u955C\u5934\u5149\u5708 (F#)"), 4, "F", U("\u8F93\u5165\uFF1A\u7528\u4E8E\u4F30\u7B97\u5149\u5B66\u666F\u6DF1\uFF08\u5E38\u89C1 2.8 / 4 / 5.6\uFF09"), True, "0.0"
    WriteCalcRowCol ws, 13, 6, U("\u9776\u9762\u5BF9\u89D2\u7EBF & \u63A8\u8350\u63A5\u53E3"), U("=TEXT(SQRT(G5^2+G6^2)*G7/1000,""0.0"")&""mm (""&IF(SQRT(G5^2+G6^2)*G7/1000<=17.6,""C\u53E3"",IF(SQRT(G5^2+G6^2)*G7/1000<=43.3,""F\u53E3/M42"",""M58/M72""))&"")"""), "", U("\u5BF9\u89D2\u7EBF\u51B3\u5B9A\u50CF\u5708\u5927\u5C0F\uFF0C\u9632\u6B62\u56DB\u89D2\u6697\u89D2"), False, "@"
    WriteCalcRowCol ws, 14, 6, U("\u5149\u5B66\u653E\u5927\u500D\u7387 (M)"), "=IF(G8>0,G7/G8,0)", U("\u00D7"), U("\u516C\u5F0F\uFF1A\u50CF\u5143\u5927\u5C0F / \u5355\u50CF\u7D20\u7CBE\u5EA6"), False, "0.0000"
    WriteCalcRowCol ws, 15, 6, U("\u7406\u8BBA WD / \u7126\u8DDD\u6821\u6838"), U("=IF(G9=""\u8FDC\u5FC3\u955C\u5934"",""\u8FDC\u5FC3\u56FA\u5B9AWD (\u76F4\u9009 ""&TEXT(G14,""0.00"")&""\u00D7)"",TEXT(IF(G14>0,G10*(1+1/G14),0),""0.0"")&""mm (\u5339\u914DWD\u9700f\u2248""&TEXT(IF(G14>0,G11/(1+1/G14),0),""0.0"")&""mm)"")"), "", U("\u5B9A\u7126\u6A21\u5F0F\u81EA\u52A8\u6821\u6838 f \u4E0E\u8BBE\u5B9A WD\uFF1B\u8FDC\u5FC3\u76F4\u9009\u500D\u7387"), False, "@"
    WriteCalcRowCol ws, 16, 6, U("\u5149\u5B66\u666F\u6DF1 (DOF)"), "=IF(G14>0,2*G12*G7/(G14*G14*1000),0)", "mm", U("\u4F30\u7B97\uFF1A2\u00D7F#\u00D7\u50CF\u5143 / (M^2\u00D71000)"), False, "0.000"
    WriteCalcRowCol ws, 17, 6, U("\u5355\u89C6\u91CE FOV (\u957F \u00D7 \u5BBD)"), U("=TEXT(G5*G8/1000,""0.00"")&"" \u00D7 ""&TEXT(G6*G8/1000,""0.00"")"), "mm", U("\u516C\u5F0F\uFF1A(H\u00D7\u7CBE\u5EA6/1000) \u00D7 (V\u00D7\u7CBE\u5EA6/1000)"), False, "@"
    WriteCalcRowCol ws, 18, 6, U("\u4EA7\u54C1\u5C3A\u5BF8\u957F\u8FB9 (X\u5411)"), 300, "mm", U("\u8F93\u5165\uFF1A\u5F85\u68C0\u533A\u57DF X \u5411\u603B\u957F\u5EA6"), True, "0.00"
    WriteCalcRowCol ws, 19, 6, U("\u4EA7\u54C1\u5C3A\u5BF8\u77ED\u8FB9 (Y\u5411)"), 200, "mm", U("\u8F93\u5165\uFF1A\u5F85\u68C0\u533A\u57DF Y \u5411\u603B\u5BBD\u5EA6"), True, "0.00"
    WriteCalcRowCol ws, 20, 6, U("\u76F8\u90BB\u62CD\u7167\u91CD\u53E0\u7387"), 0.1, "%", U("\u8F93\u5165\uFF1A\u9632\u62FC\u63A5\u6F0F\u68C0\u91CD\u53E0\u7387\uFF08\u9ED8\u8BA4 10%\uFF09"), True, "0%"
    WriteCalcRowCol ws, 21, 6, U("\u8986\u76D6\u62CD\u7167\u70B9\u4F4D (X\u00D7Y=\u603B\u70B9)"), U("=IF(G5*G8>0,ROUNDUP(MAX(1,(G18-(G5*G8/1000)*G20)/((G5*G8/1000)*(1-G20))),0)&"" \u00D7 ""&ROUNDUP(MAX(1,(G19-(G6*G8/1000)*G20)/((G6*G8/1000)*(1-G20))),0)&"" = ""&(ROUNDUP(MAX(1,(G18-(G5*G8/1000)*G20)/((G5*G8/1000)*(1-G20))),0)*ROUNDUP(MAX(1,(G19-(G6*G8/1000)*G20)/((G6*G8/1000)*(1-G20))),0))&"" \u70B9"",""-"")"), "", U("\u81EA\u52A8\u8BA1\u5165\u91CD\u53E0\u7387\uFF0C\u8BA1\u7B97\u6574\u677F\u5168\u8986\u76D6\u6240\u9700\u89C6\u91CE\u6570"), False, "@"
    WriteCalcRowCol ws, 22, 6, U("\u62CD\u7167\u8FD0\u52A8\u6A21\u5F0F"), U("\u98DE\u62CD (On-the-Fly)"), U("\u4E0B\u62C9"), U("\u4E0B\u62C9\u5207\u6362\uFF1A\u98DE\u62CD (On-the-Fly) / \u5B9A\u62CD (Stop&Go)"), True, "@"
    WriteCalcRowCol ws, 23, 6, U("\u98DE\u62CD\u901F\u5EA6 (\u5B9A\u62CD\u81EA\u52A8\u5FFD\u7565)"), 200, "mm/s", U("\u8F93\u5165\uFF1A\u98DE\u62CD\u5300\u901F\u901F\u5EA6\uFF08\u5B9A\u62CD\u6A21\u5F0F\u81EA\u52A8\u63090\u62D6\u5F71\u8BA1\uFF09"), True, "0.0"
    WriteCalcRowCol ws, 24, 6, U("\u76F8\u673A\u66DD\u5149\u65F6\u95F4"), 20, "us", U("\u8F93\u5165\uFF1A\u5355\u5E27\u66DD\u5149\u65F6\u957F\uFF08\u98DE\u62CD\u5EFA\u8BAE\u914D\u9AD8\u9891\u95EA\u5149\u6E90\u538B\u4F4E\u66DD\u5149\uFF09"), True, "0.0"
    WriteCalcRowCol ws, 25, 6, U("\u98DE\u62CD\u8FD0\u52A8\u62D6\u5F71\u6821\u6838"), U("=IF(G22=""\u5B9A\u62CD (Stop&Go)"",""PASS (\u5B9A\u62CD\u65E0\u62D6\u5F71)"",IF(G8>0,IF(G23*G24/1000/G8<=0.5,""PASS (""&TEXT(G23*G24/1000/G8,""0.00"")&""px)"",IF(G23*G24/1000/G8<=1,""\u8B66\u544A (""&TEXT(G23*G24/1000/G8,""0.00"")&""px)"",""NG (""&TEXT(G23*G24/1000/G8,""0.00"")&""px \u6A21\u7CCA)"")),""-""))"), "", U("\u62D6\u5F71=\u901F\u5EA6\u00D7\u66DD\u5149/(1000\u00D7\u7CBE\u5EA6)\uFF1B<=0.5px PASS | >1px NG"), False, "@"
    WriteCalcRowCol ws, 26, 6, U("\u5355\u70B9\u7EFC\u5408\u8282\u62CD (\u79FB\u4F4D+\u62CD)"), 0.25, U("s/\u70B9"), U("\u8F93\u5165\uFF1A\u5355\u89C6\u91CE\u5E73\u5747\u8017\u65F6\uFF08\u542B\u79FB\u4F4D/\u6574\u5B9A/\u66DD\u5149/\u4F20\u56FE\uFF09"), True, "0.00"
    
    WriteCalcBannerCol ws, 28, 6, U("\u4E8C\u3001\u9762\u9635\u7B97\u529B\u8282\u62CD\u4E0E\u5B58\u50A8\u65E5\u7A0B\u89C4\u5212"), RGB(58, 58, 60)
    WriteCalcRowCol ws, 29, 6, U("\u5355\u50CF\u7D20\u5B57\u8282\u6570"), 1, "Byte/px", U("\u8F93\u5165\uFF1A8bit\u7070\u5EA6=1 | 10/12bit=2 | RGB=3"), True, "0"
    WriteCalcRowCol ws, 30, 6, U("\u603B\u62CD\u7167\u89C6\u91CE\u6570 (\u81EA\u52A8\u5E26\u5165)"), "=IF(G5*G8>0,ROUNDUP(MAX(1,(G18-(G5*G8/1000)*G20)/((G5*G8/1000)*(1-G20))),0)*ROUNDUP(MAX(1,(G19-(G6*G8/1000)*G20)/((G6*G8/1000)*(1-G20))),0),0)", U("\u5F20/\u4EF6"), U("\u81EA\u52A8\u5173\u8054\u4E0A\u65B9 X\u00D7Y \u5168\u8986\u76D6\u603B\u62CD\u7167\u70B9\u6570"), False, "#,##0"
    WriteCalcRowCol ws, 31, 6, U("\u5355\u5F20\u7B97\u6CD5\u8BA1\u7B97\u65F6\u95F4"), 0.15, "s", U("\u8F93\u5165\uFF1A\u5355\u5E27\u9762\u9635\u56FE\u50CF\u5E73\u5747\u63A8\u7406\u8017\u65F6"), True, "0.00"
    WriteCalcRowCol ws, 32, 6, U("\u5E76\u884C\u5904\u7406\u901A\u9053 / \u663E\u5361\u6570"), 1, U("\u8DEF"), U("\u8F93\u5165\uFF1A\u9ED8\u8BA4 1 \u8DEF\uFF1B\u8D85\u65F6\u53EF\u6539 2/4 \u6A21\u62DF\u591A\u5361\u5E76\u884C"), True, "0"
    WriteCalcRowCol ws, 33, 6, U("\u4E0A\u4E0B\u6599 / Mark\u5BF9\u4F4D\u65F6\u95F4"), 3, "s", U("\u8F93\u5165\uFF1A\u5355\u4EF6\u4EA7\u54C1\u4E0A\u4E0B\u6599\u4E0E\u5BF9\u4F4D\u56FA\u5B9A\u8F85\u52A9\u8017\u65F6"), True, "0.0"
    WriteCalcRowCol ws, 34, 6, U("\u5BA2\u6237\u89C4\u683C\u65F6\u95F4 / \u4EF6"), 20, "s", U("\u8F93\u5165\uFF1A\u5BA2\u6237\u8981\u6C42\u5355\u4EF6\u603B\u8282\u62CD\u4E0A\u9650"), True, "0.00"
    WriteCalcRowCol ws, 35, 6, U("\u6574\u4EF6\u603BTT & \u8282\u62CD\u5224\u5B9A"), U("=IF(G32>0,IF(MAX(G30*G26,G30*G31/G32)+G33<=G34,""PASS (""&TEXT(MAX(G30*G26,G30*G31/G32)+G33,""0.0"")&""s \u00B7 \u4F59""&TEXT(G34-(MAX(G30*G26,G30*G31/G32)+G33),""0.0"")&""s)"",""NG (""&TEXT(MAX(G30*G26,G30*G31/G32)+G33,""0.0"")&""s \u00B7 \u8D85""&TEXT(MAX(G30*G26,G30*G31/G32)+G33-G34,""0.0"")&""s)""),""-"")"), "", U("\u62CD\u7167\u4E0E\u7B97\u529B\u6D41\u6C34\u5E76\u884C\u53D6\u5927\u503C+\u8F85\u52A9\u65F6\u95F4 <= \u89C4\u683C\u5373 PASS"), False, "@"
    WriteCalcRowCol ws, 36, 6, U("\u5355\u4EF6\u603B\u5BB9\u91CF & \u7406\u8BBA UPH"), "=TEXT(G5*G6*G29/1024/1024*G30,""#,##0.0"")&"" MB | UPH ""&TEXT(IF(G34>0,3600/G34,0),""0.0"")", "", U("\u5355\u4EF6\u56FE\u50CF\u5BB9\u91CF(MB) \u4E0E \u6BCF\u5C0F\u65F6\u7406\u8BBA\u4EA7\u80FD(3600/\u89C4\u683C\u65F6\u95F4)"), False, "@"
    WriteCalcRowCol ws, 37, 6, U("\u6BCF\u65E5\u6709\u6548\u5DE5\u4F5C\u65F6\u957F"), 20, "H/Day", U("\u8F93\u5165\uFF1A\u4EA7\u7EBF\u65E5\u5747\u5F00\u673A\u8FD0\u884C\u5C0F\u65F6\u6570\uFF08\u5982\u4E24\u73ED 20H\uFF09"), True, "0.0"
    WriteCalcRowCol ws, 38, 6, U("\u8BBE\u5907\u7A3C\u52A8\u7387"), 0.9, "%", U("\u8F93\u5165\uFF1A\u6263\u9664\u6362\u578B/\u62A5\u8B66\u635F\u8017\uFF0C\u9ED8\u8BA4 90% \u53EF\u624B\u6539"), True, "0%"
    WriteCalcRowCol ws, 39, 6, U("\u6BCF\u6708\u5DE5\u4F5C\u5929\u6570"), 26, U("\u5929/\u6708"), U("\u8F93\u5165\uFF1A\u9ED8\u8BA4 26 \u5929/\u6708\uFF0C\u53EF\u6309\u6392\u73ED\u7075\u6D3B\u8C03\u6574"), True, "0"
    WriteCalcRowCol ws, 40, 6, U("\u5B58\u539F\u56FE\u5360\u6BD4"), 1#, "%", U("\u8F93\u5165\uFF1A100%=\u5168\u5B58\u539F\u56FE | \u4EC5\u5B58NG\u56FE\u53EF\u586B 5%~10%"), True, "0%"
    WriteCalcRowCol ws, 41, 6, U("\u56FE\u50CF\u683C\u5F0F\u538B\u7F29\u7387"), 1#, "%", U("\u4E0B\u62C9/\u624B\u586B\uFF1A100%=BMP/RAW | 40%=PNG | 15%~20%=JPG"), True, "0%"
    WriteCalcRowCol ws, 42, 6, U("\u5B9E\u9645\u65E5\u5B58\u50A8\u91CF"), "=IF(G34>0,(3600/G34)*G37*G38*(G5*G6*G29/1048576*G30)/1048576*G40*G41,0)", "TB/Day", U("\u4E25\u8C28\u53E3\u5F84\uFF1AUPH\u00D7\u65F6\u957F\u00D7\u7A3C\u52A8\u7387\u00D7\u5355\u4EF6\u5BB9\u91CF\u00D7\u5B58\u56FE\u6BD4\u00D7\u538B\u7F29\u7387"), False, "0.000"
    WriteCalcRowCol ws, 43, 6, U("\u5B9E\u9645\u6708\u5B58\u50A8\u91CF"), "=G42*G39", U("TB/\u6708"), U("\u516C\u5F0F\uFF1A\u5B9E\u9645\u65E5\u5B58\u50A8\u91CF \u00D7 \u6BCF\u6708\u5DE5\u4F5C\u5929\u6570"), False, "0.00"
    WriteCalcRowCol ws, 44, 6, U("\u73B0\u6709\u786C\u4EF6\u53EF\u7528\u7A7A\u95F4"), 20, "TB", U("\u8F93\u5165\uFF1A\u5DE5\u63A7\u673A/\u670D\u52A1\u5668\u5F53\u524D\u5B9E\u9645\u53EF\u7528\u786C\u76D8\u7A7A\u95F4"), True, "0.0"
    WriteCalcRowCol ws, 45, 6, U("\u5BA2\u6237\u8981\u6C42\u6700\u4F4E\u5B58\u56FE\u5929\u6570"), 26, U("\u5929"), U("\u8F93\u5165\uFF1A\u5BA2\u6237\u5408\u540C/\u8FFD\u6EAF\u8981\u6C42\u7684\u5B58\u56FE\u5929\u6570\uFF08\u598226\u5929=1\u6708\uFF09"), True, "0"
    WriteCalcRowCol ws, 46, 6, U("\u53EF\u5B58\u5929\u6570 & \u786C\u76D8\u6269\u5BB9\u5224\u5B9A"), U("=IF(G42<=0,""-"",IF(G44/G42>=G45,""PASS (\u53EF\u5B58""&TEXT(G44/G42,""0.0"")&""\u5929 / ""&TEXT(IF(G39>0,G44/G42/G39,0),""0.0"")&""\u6708)"",""NG (\u4EC5""&TEXT(G44/G42,""0.0"")&""\u5929 \u00B7 \u9700\u914D""&TEXT(G42*G45/0.85,""0.0"")&""TB)""))"), "", U("\u630985%\u786C\u76D8\u53EF\u7528\u7387\u53CD\u63A8\u6240\u9700\u6807\u79F0\u786C\u76D8\u603B\u5BB9\u91CF"), False, "@"
    
    ' 3 //
    AddDropdownSafe ws.Range("B5"), "2048,4096,8192,12288,16384"
    AddDropdownSafe ws.Range("G5"), "2448,4096,5120,5472,6576,7920,9344,10640,14192"
    AddDropdownSafe ws.Range("G6"), "2048,3000,3648,4384,5120,6004,7000,10640"
    AddDropdownSafe ws.Range("B8"), U("\u666E\u901A\u5B9A\u7126\u955C\u5934,\u8FDC\u5FC3\u955C\u5934")
    AddDropdownSafe ws.Range("B41"), "100%,40%,20%,15%,10%"
    AddDropdownSafe ws.Range("G41"), "100%,40%,20%,15%,10%"
    AddDropdownSafe ws.Range("G9"), U("\u666E\u901A\u5B9A\u7126\u955C\u5934,\u8FDC\u5FC3\u955C\u5934")
    AddDropdownSafe ws.Range("G22"), U("\u98DE\u62CD (On-the-Fly),\u5B9A\u62CD (Stop&Go)")
    
    ' 6 PASS / NG / /
    For Each edgeIdx In Array("B21", "B35", "B46", "G25", "G35", "G46")
        With ws.Range(CStr(edgeIdx))
            .Font.Bold = True
            Set fc = .FormatConditions.Add(Type:=xlTextString, String:="PASS", TextOperator:=xlContains)
            fc.Interior.Color = RGB(232, 248, 238): fc.Font.Color = RGB(36, 138, 61)
            Set fc = .FormatConditions.Add(Type:=xlTextString, String:="NG", TextOperator:=xlContains)
            fc.Interior.Color = RGB(255, 238, 237): fc.Font.Color = RGB(215, 0, 21)
            Set fc = .FormatConditions.Add(Type:=xlTextString, String:=U("\u8B66\u544A"), TextOperator:=xlContains)
            fc.Interior.Color = RGB(255, 246, 232): fc.Font.Color = RGB(198, 105, 0)
            Set fc = .FormatConditions.Add(Type:=xlTextString, String:=U("\u9700\u62FC\u63A5"), TextOperator:=xlContains)
            fc.Interior.Color = RGB(255, 246, 232): fc.Font.Color = RGB(198, 105, 0)
        End With
    Next edgeIdx
    
    ' ---
    ApplyAppleExcelBorders ws.Range("A3:D46")
    ApplyAppleExcelBorders ws.Range("F3:I46")
    
    ' (A45:I45)
    ws.Range("A45:I45").Merge
    ws.Range("A45").Value = U("\u63A5\u53E3\u5E26\u5BBD\u901F\u67E5\uFF1AGigE \u2248 110 MB/s  |  5GigE \u2248 550 MB/s  |  10GigE \u2248 1,100 MB/s  |  CameraLink Base/Full \u2248 255 / 850 MB/s  |  CXP-12 (\u5355/\u56DB\u8DEF) \u2248 1,250 / 5,000 MB/s")
    With ws.Range("A45:I45")
        .Font.Name = FONT_MAIN: .Font.Size = 9: .Font.Color = RGB(71, 85, 105)
        .Interior.Color = RGB(245, 245, 247)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ws.Rows(45).RowHeight = 20
    
    ' E
    DFM_AutoFitSheet ws
    ws.Columns("E").ColumnWidth = 2.8
    
    ws.Activate
    ws.Range("B5").Select
    Application.ScreenUpdating = True
    MsgBox U("\u5DF2\u751F\u6210\u300A") & shtName & U("\u300B\u4E13\u5BB6\u770B\u677F\uFF08\u5DE6\uFF1A\u7EBF\u626B | \u53F3\uFF1A\u9762\u9635\uFF09\uFF01") & vbCrLf & _
           U("\u00B7 \u652F\u6301\u4E0B\u62C9\u5207\u6362\u300C\u666E\u901A\u5B9A\u7126\u955C\u5934 / \u8FDC\u5FC3\u955C\u5934\u300D\u4E0E\u300C\u98DE\u62CD / \u5B9A\u62CD\u300D\u6A21\u5F0F") & vbCrLf & _
           U("\u00B7 \u4E24\u4FA7\u5747\u5B8C\u6574\u4FDD\u7559\u5BA2\u6237\u5B58\u56FE\u65E5\u7A0B\u6D4B\u7B97\u4E0E 15% \u5197\u4F59\u786C\u76D8\u6269\u5BB9\u5224\u5B9A\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u751F\u6210 AOI \u5149\u5B66\u9009\u578B\u8BA1\u7B97\u8868\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Sub AddDropdownSafe(ByVal rng As Range, ByVal listStr As String)
    On Error Resume Next
    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:=listStr
        .IgnoreBlank = True
        .InCellDropdown = True
    End With
    On Error GoTo 0
End Sub

Private Sub WriteCalcBannerCol(ByVal ws As Worksheet, ByVal rowIdx As Long, ByVal startCol As Long, ByVal titleTxt As String, ByVal bgColor As Long)
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(rowIdx, startCol), ws.Cells(rowIdx, startCol + 3))
    rng.Merge
    ws.Cells(rowIdx, startCol).Value = titleTxt
    With rng
        .Font.Name = FONT_MAIN: .Font.Size = 10: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = bgColor
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
    End With
    ws.Rows(rowIdx).RowHeight = 22
End Sub

Private Sub WriteCalcRowCol( _
    ByVal ws As Worksheet, ByVal rowIdx As Long, ByVal startCol As Long, ByVal itemLbl As String, _
    ByVal valOrFormula As Variant, ByVal unitStr As String, ByVal noteStr As String, _
    ByVal isInput As Boolean, ByVal numFmt As String)
    
    ws.Cells(rowIdx, startCol).Value = itemLbl
    If Left(CStr(valOrFormula), 1) = "=" Then
        ws.Cells(rowIdx, startCol + 1).Formula = CStr(valOrFormula)
    Else
        ws.Cells(rowIdx, startCol + 1).Value = valOrFormula
    End If
    ws.Cells(rowIdx, startCol + 1).NumberFormat = numFmt
    ws.Cells(rowIdx, startCol + 2).Value = unitStr
    ws.Cells(rowIdx, startCol + 3).Value = noteStr
    
    With ws.Range(ws.Cells(rowIdx, startCol), ws.Cells(rowIdx, startCol + 3))
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .VerticalAlignment = xlCenter
    End With
    ws.Cells(rowIdx, startCol).HorizontalAlignment = xlLeft
    ws.Cells(rowIdx, startCol + 1).HorizontalAlignment = xlCenter
    ws.Cells(rowIdx, startCol + 2).HorizontalAlignment = xlCenter
    ws.Cells(rowIdx, startCol + 3).HorizontalAlignment = xlLeft
    ws.Cells(rowIdx, startCol + 3).Font.Color = RGB(71, 85, 105)
    
    If isInput Then
        ws.Range(ws.Cells(rowIdx, startCol), ws.Cells(rowIdx, startCol + 2)).Interior.Color = RGB(236, 253, 245)
        ws.Cells(rowIdx, startCol + 1).Font.Color = RGB(3, 105, 161)
        ws.Cells(rowIdx, startCol + 1).Font.Bold = True
    Else
        If rowIdx Mod 2 = 0 Then ws.Range(ws.Cells(rowIdx, startCol), ws.Cells(rowIdx, startCol + 3)).Interior.Color = C_SLATE_BG
        ws.Cells(rowIdx, startCol + 1).Font.Color = RGB(15, 23, 42)
    End If
End Sub

Private Function SheetExistsInWb(ByVal wb As Workbook, ByVal shtName As String) As Boolean
    Dim tmp As Worksheet
    On Error Resume Next
    Set tmp = wb.Worksheets(shtName)
    SheetExistsInWb = (Not tmp Is Nothing)
    On Error GoTo 0
End Function


Public Sub Excel_CreateOpticsCalc()
    Dim modeStr As String, modeVal As Long
    modeStr = InputBox(U("\u8BF7\u9009\u62E9\u8981\u751F\u6210\u7684\u5149\u5B66\u4E0E\u65B9\u6848\u8BA1\u7B97\u770B\u677F\uFF08\u5355\u9009\uFF09\uFF1A") & vbCrLf & vbCrLf & _
                       U("  1 = \u7EBF\u626B / \u9762\u9635\u5355\u76F8\u673A\u5149\u5B66\u9009\u578B\u8BA1\u7B97\uFF08\u542B\u7A3C\u52A8\u7387/\u6708\u5929\u6570/\u538B\u7F29\u7387\uFF09") & vbCrLf & _
                       U("  2 = \u9762\u9635\u591A\u76F8\u673A\u5206\u5E03 + \u591A\u753B\u9762\u62CD\u7167\u8282\u62CD + \u591APC\u5B58\u56FE\u89C4\u5212\uFF08\u4E25\u8C28\u4E8C\u8FDB\u5236\u53E3\u5F84\uFF09") & vbCrLf & _
                       U("  3 = \u540C\u65F6\u751F\u6210\u4E0A\u8FF0\u4E24\u5F20\u4E13\u4E1A\u770B\u677F"), _
                       U("DFM \u5DE5\u5177\u7BB1 - \u5149\u5B66\u9009\u578B\u4E0E\u65B9\u6848\u8BA1\u7B97 (v3.27)"), "2")
    If StrPtr(modeStr) = 0 Then Exit Sub
    modeVal = Val(Trim(modeStr))
    If modeVal = 1 Then
        BuildSingleOpticsBoard
    ElseIf modeVal = 2 Then
        BuildAreaMultiCamBoard
    ElseIf modeVal = 3 Then
        BuildSingleOpticsBoard
        BuildAreaMultiCamBoard
    End If
End Sub

Private Sub BuildAreaMultiCamBoard()
    Dim wb As Workbook, ws As Worksheet
    Dim shtName As String, r As Long
    Dim fc As FormatCondition, edgeIdx As Variant
    Dim patData As Variant, i As Long
    
    On Error GoTo ErrHandler
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    shtName = U("\u9762\u9635\u591A\u76F8\u673A\u8282\u62CD\u4E0E\u5B58\u56FE")
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Worksheets(shtName).Delete
    On Error GoTo ErrHandler
    Application.DisplayAlerts = True
    
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = shtName
    ws.Cells.Font.Name = FONT_MAIN
    ws.Cells.Font.Size = 9.5
    
    ' ---
    ws.Range("A1:N1").Merge
    ws.Range("A1").Value = U("\u9762\u9635 AOI \u591A\u76F8\u673A\u5149\u5B66\u5206\u5E03 \u00B7 \u591A\u753B\u9762\u62CD\u7167\u8282\u62CD \u00B7 \u6574\u7EBF\u591A PC \u5B58\u56FE\u89C4\u5212\uFF08v3.27 \u4E25\u8C28\u53E3\u5F84\uFF09")
    With ws.Range("A1:N1")
        .Font.Name = FONT_MAIN: .Font.Size = 13: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = C_NAVY
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ws.Rows(1).RowHeight = 28
    
    ws.Range("A2:N2").Merge
    ws.Range("A2").Value = U("\u84DD\u5B57 = \u53EF\u8F93\u5165/\u4E0B\u62C9\u53C2\u6570\uFF08\u5206\u8FA8\u7387\u4E0E\u538B\u7F29\u6BD4\u4F8B\u5747\u652F\u6301\u4E0B\u62C9\u5FEB\u9009\u6216\u624B\u586B\uFF09 | \u9ED1\u5B57 = \u6D3B\u516C\u5F0F\u4E09\u533A\u8054\u52A8 | \u4E25\u8C28\u53E3\u5F84\uFF1A1TB=1024\u00B2MB \u00B7 \u9ED8\u8BA4\u7A3C\u52A8\u738790% \u00B7 26\u5929/\u6708")
    With ws.Range("A2:N2")
        .Font.Name = FONT_MAIN: .Font.Size = 9: .Font.Bold = True: .Font.Color = C_NAVY
        .Interior.Color = RGB(245, 245, 247): .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
    End With
    ws.Rows(2).RowHeight = 20
    
    ' ========================================================================
    ' A A4:I11 DFM PPT
    ' ========================================================================
    ws.Range("A4:I4").Merge
    ws.Range("A4").Value = U("\u4E00\u3001\u5355\u5DE5\u4F4D\u591A\u76F8\u673A\u5149\u5B66\u5206\u5E03\u8868\uFF08\u4E3B\u68C0 / \u526F\u68C0 / \u4FA7\u89C6 / \u5BF9\u4F4D \u00B7 \u53EF\u76F4\u63A5\u590D\u5236\u81F3 DFM PPT\uFF09")
    With ws.Range("A4:I4")
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(0, 113, 227)
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
    End With
    ws.Rows(4).RowHeight = 22
    
    ws.Range("A5:I5").Value = Array(U("\u76F8\u673A\u89D2\u8272"), U("\u6570\u91CF(ea)"), U("\u5206\u8FA8\u7387(MP)"), U("\u4F4D\u6DF1(Byte)"), U("\u50CF\u5143(um)"), U("\u7126\u8DDD(mm)"), "WD(mm)", U("\u5355\u5E27\u5BB9\u91CF(MB)"), U("\u5355\u753B\u9762\u5408\u8BA1(MB)"))
    With ws.Range("A5:I5")
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(72, 72, 74)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    
    ws.Range("A6:G6").Value = Array(U("\u4E3B\u68C0\u76F8\u673A(\u6B63\u89C6)"), 2, 151, 1, 3.76, 50, 550)
    ws.Range("A7:G7").Value = Array(U("\u526F\u68C0\u76F8\u673A(\u5F69\u8272)"), 2, 20, 3, 2.4, 35, 450)
    ws.Range("A8:G8").Value = Array(U("\u4FA7\u89C6\u76F8\u673A(\u9ED1\u767D)"), 4, 20, 1, 2.4, 25, 400)
    ws.Range("A9:G9").Value = Array(U("\u5BF9\u4F4D/\u5168\u666F\u76F8\u673A(\u4E0D\u5B58\u56FE\u586B0)"), 0, 5, 1, 3.45, 16, 300)
    ws.Range("A10:G10").Value = Array(U("\u5907\u7528\u6269\u5C55\u76F8\u673A\u4F4D"), 0, 65, 1, 3.2, 50, 500)
    
    For r = 6 To 10
        ws.Cells(r, 8).Formula = "=IF(OR(C" & r & "="""",D" & r & "=""""),0,C" & r & "*1000000*D" & r & "/1048576)"
        ws.Cells(r, 9).Formula = "=IF(B" & r & "="""",0,B" & r & "*H" & r & ")"
        ws.Range(ws.Cells(r, 2), ws.Cells(r, 7)).Font.Color = RGB(0, 113, 227)
        ws.Range(ws.Cells(r, 2), ws.Cells(r, 7)).Font.Bold = True
        ws.Cells(r, 8).NumberFormat = "0.00"
        ws.Cells(r, 9).NumberFormat = "0.00"
        ws.Cells(r, 5).NumberFormat = "0.00"
    Next r
    
    ws.Cells(11, 1).Value = U("\u5355\u5DE5\u4F4D\u5408\u8BA1 (\u4E3B+\u8F85+\u4FA7)")
    ws.Cells(11, 2).Formula = "=SUM(B6:B10)"
    ws.Range("C11:H11").Merge
    ws.Range("C11").Value = U("\u5355\u753B\u9762\u5B58\u56FE\u603B\u5BB9\u91CF\uFF08\u81EA\u52A8\u8054\u52A8\u81F3\u53F3\u4FA7\u5B58\u56FE\u89C4\u5212\uFF09 \u2192")
    ws.Cells(11, 9).Formula = "=SUM(I6:I10)"
    ws.Cells(11, 9).NumberFormat = "0.00"
    With ws.Range("A11:I11")
        .Font.Bold = True: .Interior.Color = RGB(240, 247, 255): .Font.Color = C_NAVY
    End With
    ws.Range("A6:I11").HorizontalAlignment = xlCenter
    ws.Range("A6:A11").HorizontalAlignment = xlLeft
    
    AddDropdownSafe ws.Range("C6:C10"), "5,12,20,25,31,45,65,103,120,151,246,600"
    AddDropdownSafe ws.Range("D6:D10"), "1,1.5,2,3"
    
    ' ========================================================================
    ' B A13:I29AOI Pattern Cycle Time
    ' ========================================================================
    ws.Range("A13:I13").Merge
    ws.Range("A13").Value = U("\u4E8C\u3001AOI \u5355\u5DE5\u4F4D\u591A\u753B\u9762\u62CD\u7167\u8282\u62CD\u8BA1\u7B97\uFF08\u4FEE\u6B63 L32 \u8BEF\u5DEE \u00B7 \u652F\u6301 Shot>1 \u591A\u62CD\u4E0E\u52A8\u6001\u5B58\u56FE\u7EDF\u8BA1\uFF09")
    With ws.Range("A13:I13")
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(58, 58, 60)
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
    End With
    ws.Rows(13).RowHeight = 22
    
    ws.Range("A14:I14").Value = Array("Index", "Pattern", "Shot", "Pattern Change(s)", "Exposure(s)", "Trans(s)", "Step Time(s)", U("\u662F\u5426\u5B58\u56FE"), U("\u6709\u6548\u5B58\u56FE\u6570"))
    With ws.Range("A14:I14")
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(72, 72, 74)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    
    patData = Array( _
        Array(1, "Dust", 1, 0#, 0.2, 0.5, U("\u662F")), _
        Array(2, "PG ON", 1, 1#, 0#, 0#, U("\u5426")), _
        Array(3, "Location", 1, 0.2, 0.1, 0.5, U("\u662F")), _
        Array(4, "L0", 1, 0.2, 1#, 0.5, U("\u662F")), _
        Array(5, "L63", 1, 0.2, 0.6, 0.5, U("\u662F")), _
        Array(6, "L127", 1, 0.2, 0.4, 0.5, U("\u662F")), _
        Array(7, "L255", 1, 0.2, 0.1, 0.5, U("\u662F")), _
        Array(8, "RED", 1, 0.2, 0.2, 0.5, U("\u662F")), _
        Array(9, "GREEN", 1, 0.2, 0.2, 0.5, U("\u662F")), _
        Array(10, "BLUE", 1, 0.2, 0.2, 0.5, U("\u662F")), _
        Array(11, "L32", 1, 0.2, 1#, 0.5, U("\u662F")), _
        Array(12, U("\u5176\u4ED64\u753B\u9762"), 4, 0.2, 0.3, 0.5, U("\u662F")), _
        Array(13, "PG OFF", 1, 0.1, 0#, 0#, U("\u5426")), _
        Array(14, "Final Process & Merge", 1, 3#, 0#, 0#, U("\u5426")) _
    )
    
    For i = LBound(patData) To UBound(patData)
        r = 15 + i
        ws.Cells(r, 1).Value = patData(i)(0)
        ws.Cells(r, 2).Value = patData(i)(1)
        ws.Cells(r, 3).Value = patData(i)(2)
        ws.Cells(r, 4).Value = patData(i)(3)
        ws.Cells(r, 5).Value = patData(i)(4)
        ws.Cells(r, 6).Value = patData(i)(5)
        If i = 11 Then
            ws.Cells(r, 7).Formula = "=IF(B" & r & "="""",0,C" & r & "*(D" & r & "+E" & r & "+F" & r & "))"
        Else
            ws.Cells(r, 7).Formula = "=IF(B" & r & "="""",0,D" & r & "+C" & r & "*(E" & r & "+F" & r & "))"
        End If
        ws.Cells(r, 8).Value = patData(i)(6)
        ws.Cells(r, 9).Formula = "=IF(H" & r & U("=""\u662F"",C") & r & ",0)"
        ws.Range(ws.Cells(r, 3), ws.Cells(r, 6)).Font.Color = RGB(0, 113, 227)
        ws.Range(ws.Cells(r, 3), ws.Cells(r, 6)).Font.Bold = True
        ws.Cells(r, 8).Font.Color = RGB(0, 113, 227): ws.Cells(r, 8).Font.Bold = True
        ws.Range(ws.Cells(r, 4), ws.Cells(r, 7)).NumberFormat = "0.00"
        If i Mod 2 = 1 Then ws.Range(ws.Cells(r, 1), ws.Cells(r, 9)).Interior.Color = RGB(245, 245, 247)
    Next i
    
    ws.Range("A29:F29").Merge
    ws.Range("A29").Value = U("Total Time\uFF08\u5355\u5DE5\u4F4D\u89C6\u89C9\u62CD\u7167\u603B\u8017\u65F6 s\uFF09  /  \u5355\u7247\u6709\u6548\u5B58\u56FE\u753B\u9762\u6570\uFF08ea\uFF09")
    ws.Cells(29, 7).Formula = "=SUM(G15:G28)"
    ws.Cells(29, 7).NumberFormat = "0.00"
    ws.Cells(29, 8).Value = U("\u753B\u9762\u6570")
    ws.Cells(29, 9).Formula = "=SUM(I15:I28)"
    With ws.Range("A29:I29")
        .Font.Bold = True: .Interior.Color = RGB(240, 247, 255): .Font.Color = C_NAVY
    End With
    ws.Range("A15:I29").HorizontalAlignment = xlCenter
    ws.Range("B15:B28").HorizontalAlignment = xlLeft
    AddDropdownSafe ws.Range("H15:H28"), U("\u662F,\u5426")
    
    ' ========================================================================
    ' C K4:N32 PC //
    ' ========================================================================
    ws.Range("K4:N4").Merge
    ws.Range("K4").Value = U("\u4E09\u3001\u6574\u7EBF\u8282\u62CD\u3001\u5DE5\u4F4D\u6570\u4E0E\u591A PC \u5B58\u56FE\u89C4\u5212\uFF08\u4E25\u8C28\u53E3\u5F84\uFF1A1TB=1024\u00B2MB\uFF09")
    With ws.Range("K4:N4")
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(0, 113, 227)
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
    End With
    
    ws.Range("K5:N5").Value = Array(U("\u53C2\u6570\u9879"), U("\u6570\u503C / \u7ED3\u679C"), U("\u5355\u4F4D"), U("\u516C\u5F0F\u903B\u8F91\u4E0E\u5DE5\u7A0B\u8BF4\u660E"))
    With ws.Range("K5:N5")
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(72, 72, 74)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    
    ' 3.1
    WriteCalcRowCol ws, 6, 11, U("\u5355\u5DE5\u4F4D\u62CD\u7167\u603B\u8017\u65F6"), "=G29", "s", U("\u81EA\u52A8\u5F15\u7528\u533A\u5757 B Total Time"), False, "0.00"
    WriteCalcRowCol ws, 7, 11, U("\u4E0A\u4E0B\u6599/\u5BF9\u4F4D/\u63D2\u62D4\u7EBF\u8017\u65F6"), 4#, "s", U("\u8F93\u5165\uFF1A\u5355\u5DE5\u4F4D\u975E\u91CD\u53E0\u673A\u68B0\u52A8\u4F5C\u65F6\u95F4"), True, "0.00"
    WriteCalcRowCol ws, 8, 11, U("\u5355\u5DE5\u4F4D\u603B\u5468\u671F (CT)"), "=L6+L7", "s/pcs", U("\u516C\u5F0F\uFF1A\u62CD\u7167\u603B\u8017\u65F6 + \u673A\u68B0\u52A8\u4F5C\u65F6\u95F4"), False, "0.00"
    WriteCalcRowCol ws, 9, 11, U("\u6574\u7EBF\u76EE\u6807 TT"), 4.5, "s/pcs", U("\u8F93\u5165\uFF1A\u5BA2\u6237\u8981\u6C42\u6574\u7EBF\u8282\u62CD\uFF08\u59824.5s/20s\uFF09"), True, "0.0"
    WriteCalcRowCol ws, 10, 11, U("\u7406\u8BBA UPH \u4EA7\u80FD"), "=IF(L9>0,3600/L9,0)", "pcs/H", U("\u516C\u5F0F\uFF1A3600 / \u6574\u7EBF\u76EE\u6807 TT"), False, "#,##0.0"
    WriteCalcRowCol ws, 11, 11, U("\u5EFA\u8BAE\u68C0\u6D4B\u5DE5\u4F4D\u6570 (Unit)"), "=IF(L9>0,ROUNDUP(L8/L9,0),0)", U("\u5DE5\u4F4D"), U("\u516C\u5F0F\uFF1AROUNDUP(\u5355\u5DE5\u4F4DCT / \u76EE\u6807TT, 0)"), False, "0"
    
    ws.Range("K12:N12").Merge
    ws.Range("K12").Value = U("\u591A PC \u5B58\u56FE\u5BB9\u91CF\u4E0E\u5929\u6570\u6838\u7B97\uFF08\u542B\u8BBE\u5907\u7A3C\u52A8\u7387\u3001\u6708\u5DE5\u4F5C\u5929\u6570\u4E0E\u56FE\u50CF\u538B\u7F29\u6BD4\uFF09")
    With ws.Range("K12:N12")
        .Font.Bold = True: .Font.Color = C_NAVY: .Interior.Color = RGB(245, 245, 247)
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
    End With
    
    ' 3.2 PC 90% 26 +
    WriteCalcRowCol ws, 13, 11, U("\u5355\u7247\u5355\u753B\u9762\u5BB9\u91CF(\u4E3B+\u8F85+\u4FA7)"), "=I11", "MB", U("\u81EA\u52A8\u5F15\u7528\u533A\u5757 A \u591A\u76F8\u673A\u5206\u5E03\u5408\u8BA1"), False, "#,##0.00"
    WriteCalcRowCol ws, 14, 11, U("\u5355\u7247\u6709\u6548\u5B58\u56FE\u753B\u9762\u6570"), "=I29", "ea", U("\u81EA\u52A8\u5F15\u7528\u533A\u5757 B \u5B58\u56FE\u753B\u9762\u6570"), False, "0"
    WriteCalcRowCol ws, 15, 11, U("\u5B58\u56FE\u6837\u672C\u5360\u6BD4"), 1#, "%", U("\u4E0B\u62C9/\u624B\u586B\uFF1A100%=\u5168\u91CF\u5B58\u56FE | \u4EC5\u5B58NG\u586B5%~10%"), True, "0%"
    WriteCalcRowCol ws, 16, 11, U("\u56FE\u50CF\u683C\u5F0F\u538B\u7F29\u7387"), 1#, "%", U("\u4E0B\u62C9/\u624B\u586B\uFF1A100%=RAW/BMP | 40%=PNG | 15%~20%=JPG"), True, "0%"
    WriteCalcRowCol ws, 17, 11, U("\u5355\u7247\u5B9E\u9645\u5B58\u56FE\u5BB9\u91CF"), "=L13*L14*L15*L16", "MB/pcs", U("\u516C\u5F0F\uFF1A\u5355\u753B\u9762\u5BB9\u91CF \u00D7 \u753B\u9762\u6570 \u00D7 \u6837\u672C\u5360\u6BD4 \u00D7 \u538B\u7F29\u7387"), False, "#,##0.00"
    WriteCalcRowCol ws, 18, 11, U("\u65E5\u5DE5\u4F5C\u65F6\u957F"), 24, "H/Day", U("\u8F93\u5165\uFF1A\u9ED8\u8BA4 24H \u8FDE\u7EED\u751F\u4EA7\uFF0C\u53EF\u6309\u73ED\u6B21\u8C03\u6574"), True, "0.0"
    WriteCalcRowCol ws, 19, 11, U("\u8BBE\u5907\u7A3C\u52A8\u7387"), 0.9, "%", U("\u8F93\u5165\uFF1A\u6263\u9664\u6362\u578B/\u62A5\u8B66/\u7EF4\u62A4\u635F\u8017\uFF0C\u9ED8\u8BA4 90% \u53EF\u624B\u6539"), True, "0%"
    WriteCalcRowCol ws, 20, 11, U("\u6BCF\u6708\u5DE5\u4F5C\u5929\u6570"), 26, U("\u5929/\u6708"), U("\u8F93\u5165\uFF1A\u9ED8\u8BA4 26 \u5929/\u6708\uFF0C\u53EF\u6309\u5382\u533A\u6392\u73ED\u7075\u6D3B\u8C03\u6574"), True, "0"
    WriteCalcRowCol ws, 21, 11, U("\u5B9E\u9645\u6709\u6548\u65E5\u4EA7\u80FD"), "=L10*L18*L19", "pcs/Day", U("\u516C\u5F0F\uFF1AUPH \u00D7 \u65E5\u5DE5\u4F5C\u65F6\u957F \u00D7 \u8BBE\u5907\u7A3C\u52A8\u7387"), False, "#,##0"
    WriteCalcRowCol ws, 22, 11, U("\u6574\u7EBF\u5B9E\u9645\u65E5\u5B58\u56FE\u91CF"), "=L17*L21/1048576", "TB/Day", U("\u4E25\u8C28\u4E8C\u8FDB\u5236\uFF1A1TB = 1,048,576 MB"), False, "0.00"
    WriteCalcRowCol ws, 23, 11, U("\u6574\u7EBF\u6708\u5EA6\u603B\u5B58\u56FE\u91CF"), "=L22*L20", U("TB/\u6708"), U("\u516C\u5F0F\uFF1A\u5B9E\u9645\u65E5\u5B58\u56FE\u91CF \u00D7 \u6BCF\u6708\u5DE5\u4F5C\u5929\u6570"), False, "0.00"
    WriteCalcRowCol ws, 24, 11, U("\u5355\u53F0 PC \u6807\u79F0\u5B58\u50A8\u5BB9\u91CF"), 80, "TB", U("\u8F93\u5165\uFF1A\u5355\u53F0\u5DE5\u63A7\u673A/\u670D\u52A1\u5668\u786C\u76D8\u6807\u79F0 TB"), True, "0.0"
    WriteCalcRowCol ws, 25, 11, U("\u786C\u76D8\u5B9E\u9645\u53EF\u7528\u7387"), 0.85, "%", U("\u8F93\u5165\uFF1A\u6263\u9664 RAID \u5197\u4F59/\u683C\u5F0F\u5316/OS\u635F\u8017(\u9ED8\u8BA485%)"), True, "0%"
    WriteCalcRowCol ws, 26, 11, U("\u5355\u53F0\u5B9E\u9645\u53EF\u7528\u603B\u91CF"), "=L24*L25*1048576", "MB", U("\u516C\u5F0F\uFF1A\u6807\u79F0TB \u00D7 \u53EF\u7528\u7387 \u00D7 1024\u00D71024"), False, "#,##0"
    WriteCalcRowCol ws, 27, 11, U("\u914D\u7F6E\u5B58\u50A8 PC \u6570\u91CF"), 4, U("\u53F0"), U("\u8F93\u5165\uFF1A\u5E76\u884C\u5B58\u50A8 PC / \u5DE5\u4F4D\u4E3B\u673A\u53F0\u6570"), True, "0"
    WriteCalcRowCol ws, 28, 11, U("\u5355\u53F0\u76D8\u6700\u5927\u53EF\u5B58\u5929\u6570"), "=IF(L22>0,(L24*L25)/L22,0)", "Day", U("\u4EC51\u53F0PC\u627F\u62C5\u5168\u7EBF\u65F6\u7684\u6700\u5927\u53EF\u5B58\u5929\u6570"), False, "0.00"
    WriteCalcRowCol ws, 29, 11, U("\u6574\u673A\u5E76\u8054\u603B\u53EF\u5B58\u5929\u6570"), "=L28*L27", "Day", U("\u516C\u5F0F\uFF1A\u5355\u53F0\u6700\u5927\u5929\u6570 \u00D7 \u914D\u7F6E PC \u6570"), False, "0.00"
    WriteCalcRowCol ws, 30, 11, U("\u6298\u5408\u53EF\u5B58\u5DE5\u4F5C\u6708\u6570"), "=IF(L20>0,L29/L20,0)", U("\u6708"), U("\u516C\u5F0F\uFF1A\u6574\u673A\u603B\u53EF\u5B58\u5929\u6570 / \u6BCF\u6708\u5DE5\u4F5C\u5929\u6570"), False, "0.00"
    WriteCalcRowCol ws, 31, 11, U("\u5BA2\u6237\u8981\u6C42\u5B58\u56FE\u5929\u6570"), 26, "Day", U("\u8F93\u5165\uFF1A\u5BA2\u6237\u7AEF RFQ \u8981\u6C42\u5B58\u56FE\u5929\u6570\uFF08\u598226\u5929=1\u6708\uFF09"), True, "0"
    WriteCalcRowCol ws, 32, 11, U("\u5B58\u50A8\u65B9\u6848\u8FBE\u6807\u5224\u5B9A"), U("=IF(L22<=0,""-"",IF(L29>=L31,""PASS (\u53EF\u5B58""&TEXT(L29,""0.0"")&""\u5929 / ""&TEXT(L30,""0.0"")&""\u6708)"",""NG (\u7F3A\u53E3\u9700\u589E\u914D""&TEXT(ROUNDUP(L22*L31/L25-L24*L27,0),""0"")&""TB)""))"), "", U("\u6309\u4E25\u8C28\u53EF\u7528\u7387\u81EA\u52A8\u6838\u7B97\u6269\u5BB9\u7F3A\u53E3"), False, "@"
    
    ' &
    AddDropdownSafe ws.Range("L15"), "100%,50%,10%,5%"
    AddDropdownSafe ws.Range("L16"), "100%,40%,20%,15%,10%"
    
    ' L32 PASS/NG
    With ws.Range("L32")
        .Font.Bold = True
        Set fc = .FormatConditions.Add(Type:=xlTextString, String:="PASS", TextOperator:=xlContains)
        fc.Interior.Color = RGB(232, 248, 238): fc.Font.Color = RGB(36, 138, 61)
        Set fc = .FormatConditions.Add(Type:=xlTextString, String:="NG", TextOperator:=xlContains)
        fc.Interior.Color = RGB(255, 238, 237): fc.Font.Color = RGB(215, 0, 21)
    End With
    
    ' ---
    For Each edgeIdx In Array("A4:I11", "A13:I29", "K4:N32")
        ApplyAppleExcelBorders ws.Range(CStr(edgeIdx))
    Next edgeIdx
    
    DFM_AutoFitSheet ws
    ws.Columns("J").ColumnWidth = 2.5
    ws.Activate
    ws.Range("C6").Select
    Application.ScreenUpdating = True
    MsgBox U("\u5DF2\u751F\u6210\u300A\u9762\u9635\u591A\u76F8\u673A\u8282\u62CD\u4E0E\u5B58\u56FE\u300B\u4E09\u8054\u52A8\u770B\u677F (v3.27)\uFF01") & vbCrLf & _
           U("\u00B7 \u5B58\u56FE\u8BA1\u7B97\u5DF2\u5B8C\u6574\u7EB3\u5165\uFF1A\u8BBE\u5907\u7A3C\u52A8\u7387\uFF08\u9ED8\u8BA490%\uFF09\u3001\u6BCF\u6708\u5DE5\u4F5C\u5929\u6570\uFF08\u9ED8\u8BA426\u5929/\u6708\uFF09\u4E0E\u6574\u7EBF\u6708\u5EA6\u5B58\u56FE\u91CF") & vbCrLf & _
           U("\u00B7 \u56FE\u50CF\u538B\u7F29\u6BD4\u4F8B\u652F\u6301\u4E0B\u62C9\u5FEB\u9009\uFF08100%\u539F\u56FE / 40%PNG / 15%~20%JPG\uFF09\u6216\u968F\u65F6\u624B\u52A8\u586B\u5199\u4EFB\u610F\u767E\u5206\u6BD4\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u751F\u6210\u9762\u9635\u591A\u76F8\u673A\u8282\u62CD\u4E0E\u5B58\u56FE\u770B\u677F\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub



' ============================================================================
' RFQ (v3.2 )
' 100% //////PLC//////
' ============================================================================
Private Function RFQ_DEPT_LIST() As String
    RFQ_DEPT_LIST = U("\u673A\u68B0,\u5149\u5B66,\u7B97\u6CD5,\u7535\u8DEF,PLC,\u8F6F\u4EF6,\u552E\u540E,\u54C1\u8D28,\u751F\u4EA7,\u4E1A\u52A1,\u91C7\u8D2D,\u4EA7\u54C1,\u9879\u76EE")
End Function

Private Function GetDeptKeywords(ByVal deptName As String) As String
    Dim res As String
    res = ""
    Select Case deptName
        Case U("\u673A\u68B0")
            res = U("\u673A\u68B0,\u4EA7\u54C1\u5C3A\u5BF8,\u8BBE\u5907\u5C3A\u5BF8,\u5916\u5F62\u5C3A\u5BF8,PANEL\u539A\u5EA6,\u5C3A\u5BF8,\u5916\u5F62,\u957F\u5EA6,\u5BBD\u5EA6,\u9AD8\u5EA6,\u539A\u5EA6,\u91CD\u91CF,\u8D1F\u8F7D,\u627F\u91CD")
            res = res & "," & U("\u5730\u677F\u627F\u91CD,\u573A\u5730,\u573A\u52A1,\u642C\u5165,\u540A\u88C5,\u95E8\u6D1E,\u7A3C\u52A8\u7387,\u6362\u578B\u65F6\u95F4,\u6362\u578B,TACK TIME,TACT TIME,TT,TIME CHART,PASSLINE")
            res = res & "," & U("PASS LINE,CENTER LINE,CENTERLINE,\u6B63\u5411\u7EBF,\u955C\u50CF\u7EBF,\u6D41\u7247,\u7ED3\u6784,\u673A\u6784,\u5E73\u53F0,STAGE,ARM,\u624B\u81C2,\u53D6\u7247,\u653E\u7247")
            res = res & "," & U("\u79FB\u683D,\u642C\u8FD0,\u5438\u5634,\u5438\u6746,\u5438\u76D8,\u771F\u7A7A\u5438\u76D8,\u771F\u7A7A\u53D1\u751F\u5668,\u771F\u7A7A,\u5438\u9644,\u771F\u7A7A\u5438\u9644,\u6C14\u538B,\u8D1F\u538B,\u771F\u7A7A\u538B\u529B,\u5438\u9644\u538B\u529B")
            res = res & "," & U("\u4E0B\u538B\u538B\u529B,\u538B\u5DEE,\u538B\u529B\u8868,\u6C14\u538B\u8868,\u4F9B\u6C14\u538B\u529B,\u538B\u7F29\u7A7A\u6C14\u538B\u529B,\u7A7A\u538B,CDA,\u5BFC\u8F68,\u7EBF\u6027\u5BFC\u8F68,\u4E1D\u6760,\u4E1D\u6746,\u8F74\u627F,\u76F4\u7EBF\u6A21\u7EC4")
            res = res & "," & U("\u76F4\u7EBF\u7535\u673A,DD\u9A6C\u8FBE,\u8054\u8F74\u5668,\u6C14\u7F38,\u7FFB\u8F6C,\u706F\u7BB1\u5F00\u5408,\u95E8\u677F,\u5916\u7F69,\u8170\u7EBF,\u62A4\u680F,\u5E73\u6574\u5EA6,\u51F8\u53F0,\u9542\u7A7A,\u9632\u5446")
            res = res & "," & U("\u6CBB\u5177,POGO,\u538B\u5934,\u63A2\u9488,\u91D1\u624B\u6307,\u8D27\u67B6,\u6837\u54C1\u67DC,\u584C\u53F0,\u6C14\u67AA,\u5BC6\u95ED,\u5BC6\u5C01,\u5766\u514B\u94FE,\u65E0\u5C18\u62D6\u94FE,\u62D6\u94FE")
            res = res & "," & U("\u6750\u8D28,\u63A5\u89E6\u9762,\u6C27\u5316,\u8272\u677F,\u989C\u8272,\u6E05\u6D01,\u81EA\u6E05\u6D01,FFU,\u6D01\u51C0\u5EA6,\u6D01\u51C0\u7B49\u7EA7,CLASS 10,CLASS 100,CLASS 1000,CLASS10")
            res = res & "," & U("CLASS100,CLASS1000,\u65E0\u5C18\u7B49\u7EA7,\u6697\u5BA4,\u6697\u5BA4\u73AF\u5883,\u6697\u5BA4\u7167\u5EA6,\u73AF\u5883\u7167\u5EA6,\u7167\u5EA6\u4FDD\u8BC1,\u7167\u5EA6,LUX,\u9759\u7535\u8981\u6C42,\u9759\u7535,ESD,\u79BB\u5B50\u68D2")
            res = res & "," & U("\u79BB\u5B50\u98CE,\u79BB\u5B50BAR,\u79BB\u5B50\u5316,\u9759\u7535\u73AF,\u9759\u7535\u62A5\u8B66,\u9759\u7535\u538B,\u6D88\u9759\u7535,IONIZER,USC,\u8F7B\u91CF\u5316,\u907F\u8BA9,\u5E72\u6D89,\u5FAE\u8C03\u5EA7,\u538B\u5165\u91CF")
            res = res & "," & U("\u4E0B\u9650\u4F4D,\u76AE\u5E26\u7EBF,\u663E\u793A\u5668\u56FA\u5B9A,\u6A2A\u79FB,\u7F13\u51B2,\u51CF\u9707,\u9632\u9707,\u52A0\u56FA,FPC,PCB")
        Case U("\u5149\u5B66")
            res = U("\u5149\u5B66,\u76F8\u673A,\u68C0\u67E5\u76F8\u673A,\u5BF9\u4F4D\u76F8\u673A,\u5BF9\u4F4D\u7CFB\u7EDF,\u955C\u5934,\u50CF\u7D20,\u5206\u8FA8\u7387,151M,20M,500\u4E07,\u5168\u666FCCD,CCD,\u540C\u8F74\u53CC\u76F8\u673A")
            res = res & "," & U("\u4FA7\u89C6\u89D2,\u5BF9\u7126,\u81EA\u52A8\u5BF9\u7126,\u6210\u50CF,\u5C4F\u5360\u6BD4,\u89C6\u91CE,FOV,\u666F\u6DF1,DOF,\u5149\u6E90,\u4FA7\u5149,\u706F\u7BB1,\u80CC\u5149,\u8272\u6E29")
            res = res & "," & U("\u4EAE\u5EA6,\u5747\u5300\u6027,CD/M,BLU,\u906E\u6321,\u906E\u5149,\u5149\u6E90\u6C61\u67D3,\u66DD\u5149,\u7EBF\u626B,\u9762\u9635,\u8FDC\u5FC3,\u500D\u7387,\u884C\u9891,\u504F\u632F")
            res = res & "," & U("\u6EE4\u5149\u7247,\u5BF9\u4F4D\u89C6\u89C9,\u5149\u673A")
        Case U("\u7B97\u6CD5")
            res = U("\u7B97\u6CD5,\u68C0\u51FA\u7387,\u8FC7\u68C0\u7387,\u6F0F\u68C0\u7387,\u6F0F\u68C0,\u8FC7\u6740,\u8BEF\u62A5,\u7070\u5C18\u81A8\u80C0,\u7070\u5C18\u5927\u5C0F,\u8FC7\u6EE4,\u6DF1\u5EA6\u5B66\u4E60,\u79BB\u7EBF\u8C03\u53C2,\u7F3A\u9677,\u4E0D\u826F")
            res = res & "," & U("\u826F\u7387,\u810F\u6C61,\u522E\u4F24,\u5212\u4F24,\u5F02\u7269,\u4EAE\u6697\u70B9,MURA,\u7834\u635F,\u5D29\u8FB9,\u5206\u7C7B,ADC,AI,\u56FE\u50CF\u5904\u7406,\u6709\u6548\u8BC6\u522B")
            res = res & "," & U("\u5BF9\u4F4D\u8865\u6B63,MARK,\u91CD\u590D\u6027,GRR,\u7070\u5EA6,\u5BF9\u6BD4\u5EA6,PARTICLE")
        Case U("\u7535\u8DEF")
            res = U("\u7535\u8DEF,\u7535\u6C14,\u7535\u63A7,\u7535\u6E90,\u7535\u538B,\u529F\u7387,380V,220V,\u914D\u7535,\u7535\u7BB1,\u7535\u63A7\u67DC,\u63A5\u7EBF,\u7EBF\u7F06,\u7EBF\u675F")
            res = res & "," & U("\u6C14\u7BA1,\u8D70\u7EBF,\u7EBF\u69FD,CONNECT,\u8FDE\u63A5\u5668,\u7AEF\u5B50,\u63D2\u5EA7,\u63D2\u5934,\u65AD\u8DEF\u5668,\u7535\u8868,\u7EE7\u7535\u5668,\u5B89\u5168\u7EE7\u7535\u5668,\u53D8\u9891\u5668,\u6F0F\u7535")
            res = res & "," & U("\u63A5\u5730,UPS,\u5B89\u5168\u5149\u6805,\u95E8\u9501,\u5B89\u5168\u95E8\u9501,\u6025\u505C,EMO,\u7535\u6C14\u5B89\u5168,\u7535\u6C14\u6807\u8BC6,\u8B66\u793A\u6807\u8BC6,\u7167\u660E,\u98CE\u6247,PG\u653E\u7F6E,EDP")
            res = res & "," & U("\u4FE1\u53F7\u7EBF,\u8282\u80FD,\u964D\u8017,\u9AD8\u8017\u80FD,\u7535\u6D41\u8BA1,UM\u63A5\u5165,\u7535/\u6C14,IP54")
        Case "PLC"
            res = U("PLC,CIM,\u63A7\u5236\u7535\u673A,\u4F3A\u670D,\u6B65\u8FDB,\u8FD0\u52A8\u63A7\u5236,\u673A\u5668\u4EBA,IO,I/O,SENSOR,\u4F20\u611F\u5668,\u4FA6\u6D4B,\u663E\u793A\u706F,\u5149\u7535")
            res = res & "," & U("\u9650\u4F4D,\u539F\u70B9,\u5B89\u5168\u7EE7\u7535\u5668,\u4E92\u9501,INTERLOCK,\u6025\u505C\u56DE\u8DEF,\u7535\u78C1\u9600,\u6C14\u7F38\u52A8\u4F5C,\u4E09\u8272\u706F,\u56DB\u8272\u706F,\u8702\u9E23\u5668,\u89E6\u6478\u5C4F,HMI,\u5206\u6BB5\u72EC\u7ACB\u63A7\u5236")
            res = res & "," & U("\u7A7A\u8FD0\u8F6C,\u7A7A\u8DD1,\u81EA\u52A8\u5207\u6362\u624B\u52A8,\u624B\u81EA\u52A8,\u590D\u4F4D,ETHERCAT,MODBUS,PROFINET,PLC\u4EE3\u7801,\u516C\u5F00PLC,\u4F3A\u670D\u8F74,XYZ,MCR")
        Case U("\u8F6F\u4EF6")
            res = U("\u8F6F\u4EF6,\u8F6F\u4F53,MES,BC,RMS,SECS,GEM,HSMS,EAP,LINE CONTROL,\u4E0A\u4F4D\u673A,PG\u4E0A\u4F4D\u673A,UI,\u754C\u9762")
            res = res & "," & U("\u56FE\u5F62\u5316,\u6743\u9650,\u4E09\u7EA7\u6743\u9650,\u5237\u5361,\u8D26\u53F7,\u5BC6\u7801,RECIPE,\u914D\u65B9,\u767B\u5165,\u767B\u5F55,\u4E00\u952E\u6362\u578B,OEE,\u8282\u62CD\u7EDF\u8BA1,ERROR CODE")
            res = res & "," & U("\u62A5\u8B66\u663E\u793A,\u5F02\u5E38\u6307\u5F15,\u5BFF\u547D\u76D1\u63A7,\u5BFF\u547D\u63D0\u793A,\u626B\u7801,\u8BFB\u7801,VCR,\u4E8C\u7EF4\u7801,\u5E10\u6599,\u6761\u7801,SHOW MARK,\u590D\u5224,\u76D1\u63A7\u6444\u50CF\u5934,\u5B58\u50A8")
            res = res & "," & U("30\u5929,\u7535\u8111,\u4E3B\u673A,\u5DE5\u63A7\u673A,PC,GPU,CPU,\u5185\u5B58,\u663E\u793A\u5668,WINDOWS,\u64CD\u4F5C\u7CFB\u7EDF,\u514D\u8D39\u5347\u7EA7,\u529F\u80FD\u589E\u52A0,\u8F6F\u4F53\u7F3A\u9677")
            res = res & "," & U("\u538B\u529B\u6D4B\u8BD5")
        Case U("\u552E\u540E")
            res = U("\u552E\u540E,\u8D28\u4FDD,\u4FDD\u4FEE,\u7EF4\u4FDD,\u9A7B\u573A,\u73B0\u573A\u5DE5\u7A0B\u5E08,\u5907\u4EF6,\u5907\u54C1,\u5907\u4EF6\u4ED3\u5E93,\u7EF4\u4FEE\u4E2D\u5FC3,\u57F9\u8BAD,\u5B89\u88C5\u8C03\u8BD5,\u6280\u672F\u670D\u52A1,\u670D\u52A1\u8981\u6C42")
            res = res & "," & U("\u624B\u518C,\u8BF4\u660E\u4E66,\u6280\u672F\u8D44\u6599,\u4E13\u7528\u5DE5\u5177,\u7EF4\u62A4,\u54CD\u5E94\u65F6\u95F4,\u539F\u5382\u4F9B\u5E94\u5546")
        Case U("\u54C1\u8D28")
            res = U("\u54C1\u8D28,\u8D28\u91CF,\u9A8C\u6536\u6807\u51C6,\u9A8C\u6536\u7A0B\u5E8F,\u51FA\u5382\u68C0\u9A8C,\u68C0\u9A8C\u62A5\u544A,\u7B2C\u4E09\u65B9\u68C0\u6D4B,\u8D28\u91CF\u8BC1\u4E66,\u51E0\u4F55\u7CBE\u5EA6,\u4F4D\u7F6E\u7CBE\u5EA6,\u5DE5\u4F5C\u7CBE\u5EA6,FAT,SAT,EHS")
            res = res & "," & U("\u7BA1\u7406\u534F\u8BAE,\u8BBE\u8BA1\u89C4\u8303,COMMON SPEC,\u56FD\u5BB6\u6807\u51C6,\u884C\u4E1A\u6807\u51C6,\u56FD\u9645\u6807\u51C6,\u76F8\u5173\u6807\u51C6,\u8BA1\u91CF,SI,\u8BA4\u8BC1,CE,UL,ROHS,\u73AF\u5883\u76F8\u5173")
            res = res & "," & U("\u566A\u97F3,\u5206\u8D1D,\u9632\u5760\u843D,\u5B89\u5168\u6302\u73AF,MTBF,MTBA,CPK")
        Case U("\u751F\u4EA7")
            res = U("\u751F\u4EA7,\u8BBE\u5907\u5305\u88C5,\u5305\u88C5,\u5185\u5305\u88C5,\u5916\u5305\u88C5,\u771F\u7A7A\u5305\u88C5,\u9632\u9759\u7535\u5305\u88C5,\u9632\u9759\u7535\u5C42,PE,\u6C14\u6CE1\u888B,\u9521\u7B94,\u771F\u7A7A\u5C42,\u6728\u8D28\u5305\u88C5,\u6728\u7BB1")
            res = res & "," & U("IPPC,\u9664\u5BB3,\u6258\u76D8,\u5DE5\u5B57\u94A2,\u5E72\u71E5\u5242,\u9632\u6F6E\u5305\u88C5,\u5305\u88C5\u7BB1,\u88C5\u7BB1,\u88C5\u673A,\u7EC4\u88C5,\u88C5\u914D")
        Case U("\u4E1A\u52A1")
            res = U("\u4E1A\u52A1,\u5546\u52A1,\u62A5\u4EF7,\u5E01\u79CD,\u7ED3\u7B97\u8D27\u5E01,FOB,\u6E2F\u53E3,\u542B\u7A0E,\u7A0E\u8D39,\u603B\u4EF7,\u5206\u9879\u62A5\u4EF7,\u5408\u540C,\u7ADE\u4EF7,\u5426\u51B3")
            res = res & "," & U("\u4EA4\u8D27\u5730,\u4EA4\u8D27\u671F,\u8BF7\u8D2D\u6570\u91CF,\u6570\u91CF\uFF1A,\u6570\u91CF:,\u8FDD\u7EA6,\u8D54\u507F,\u5168\u90E8\u635F\u5931,\u4ED8\u6B3E,\u4EF7\u683C\u538B\u529B")
        Case U("\u91C7\u8D2D")
            res = U("\u91C7\u8D2D,\u6307\u5B9A\u54C1\u724C,\u54C1\u724C\u8981\u6C42,\u54C1\u724C\u6E05\u5355,\u63A8\u8350\u54C1\u724C,\u9009\u7528\u54C1\u724C,\u54C1\u724C,\u9009\u578B,\u539F\u5382,\u4F9B\u8D27,\u56FD\u4EA7\u5316,\u6DD8\u6C70\u76EE\u5F55,BOM,\u8017\u6750")
            res = res & "," & U("\u6D88\u8017\u54C1,\u4E70\u65B9\u63D0\u4F9B,\u5356\u65B9\u63D0\u4F9B,\u96F6\u5907\u4EF6")
        Case U("\u4EA7\u54C1")
            res = U("\u4EA7\u54C1,\u6295\u6807\u6587\u4EF6\u9700\u63D0\u4F9B,\u6295\u6807\u6587\u4EF6\u4E2D\u9700\u63D0\u4F9B,\u6295\u6807\u6587\u4EF6\u5E94\u63D0\u4F9B,\u6295\u6807\u6587\u4EF6\u63D0\u4F9B,\u6295\u6807\u65F6\u9700\u63D0\u4F9B,\u6295\u6807\u65F6\u63D0\u4F9B,\u6807\u4E66\u4E2D\u9700\u63D0\u4F9B,\u6807\u4E66\u9700\u63D0\u4F9B,\u8FD0\u8F93,\u6D77\u8FD0,\u9646\u8FD0,\u7A7A\u8FD0,\u7269\u6D41")
            res = res & "," & U("\u8FD0\u8D39,\u8FD0\u8F93\u65B9\u5F0F,\u8FD0\u8F93\u8981\u6C42,\u53D1\u8D27\u8FD0\u8F93,\u8BBE\u5907\u540D\u79F0,\u8BBE\u5907\u7528\u9014,\u8BBE\u5907\u7EC4\u6210,\u6280\u672F\u89C4\u683C\u4E66,\u6574\u673A\u65B9\u6848,\u4EBA\u673A\u5DE5\u7A0B,\u4EBA\u4F53\u5DE5\u5B66,\u5916\u89C2,\u64CD\u4F5C\u9762")
        Case U("\u9879\u76EE")
            res = U("\u9879\u76EE,\u8FDB\u5EA6,\u8BA1\u5212,\u4EA4\u671F,\u4EA4\u4ED8,\u91CC\u7A0B\u7891,\u8282\u70B9,\u6392\u671F,\u4E0A\u4E0B\u6E38,\u4EA4\u63E1,\u5546\u91CF\u89E3\u51B3,\u5BF9\u63A5")
        Case Else: res = ""
    End Select
    GetDeptKeywords = res
End Function

Private Function IsAsciiLetter(ByVal ch As String) As Boolean
    Dim c As Long
    If Len(ch) = 0 Then Exit Function
    c = AscW(ch)
    IsAsciiLetter = ((c >= 65 And c <= 90) Or (c >= 97 And c <= 122))
End Function

Private Function RFQHasToken(ByVal hayUpper As String, ByVal tokRaw As String) As Boolean
    Dim tok As String, pos As Long, isShortAscii As Boolean, i As Long, chCode As Long
    Dim prevCh As String, nextCh As String
    tok = UCase(Trim(tokRaw))
    If Len(tok) = 0 Or Len(hayUpper) = 0 Then Exit Function
    isShortAscii = (Len(tok) <= 4)
    If isShortAscii Then
        For i = 1 To Len(tok)
            chCode = AscW(Mid(tok, i, 1))
            If Not ((chCode >= 65 And chCode <= 90) Or (chCode >= 48 And chCode <= 57)) Then
                isShortAscii = False
                Exit For
            End If
        Next i
    End If
    If Not isShortAscii Then
        RFQHasToken = (InStr(1, hayUpper, tok, vbTextCompare) > 0)
        Exit Function
    End If
    pos = 1
    Do
        pos = InStr(pos, hayUpper, tok, vbTextCompare)
        If pos = 0 Then Exit Do
        If pos > 1 Then prevCh = Mid(hayUpper, pos - 1, 1) Else prevCh = ""
        If pos + Len(tok) <= Len(hayUpper) Then nextCh = Mid(hayUpper, pos + Len(tok), 1) Else nextCh = ""
        If Not IsAsciiLetter(prevCh) And Not IsAsciiLetter(nextCh) Then
            RFQHasToken = True
            Exit Function
        End If
        pos = pos + 1
    Loop
    RFQHasToken = False
End Function

Private Function RFQHasAny(ByVal hayUpper As String, ByVal csvList As String) As Boolean
    Dim arr As Variant, idx As Long
    arr = Split(csvList, ",")
    For idx = LBound(arr) To UBound(arr)
        If Len(arr(idx)) > 0 Then
            If RFQHasToken(hayUpper, CStr(arr(idx))) Then
                RFQHasAny = True
                Exit Function
            End If
        End If
    Next idx
    RFQHasAny = False
End Function

Private Function MatchRFQBrandRule(ByVal reqNorm As String, ByRef brandCoDept As String) As Boolean
    Dim grpList As String, genBrand As String, ignWords As String
    brandCoDept = ""
    MatchRFQBrandRule = False
    grpList = U("THK,NSK,\u9F0E\u7FF0,\u4E0A\u94F6,HIWIN,\u83B1\u76DF,\u96C5\u79D1\u8D1D\u601D,AKRIBIS,\u6A2A\u5DDD,\u6CF0\u83B1,AIK,MAK,PSM,\u665F\u9F0E")
    grpList = grpList & "," & U("\u5764\u6D2A,\u6E90\u6C38\u52A8,SMC,CKD,FESTO,\u8D39\u65AF\u6258,\u4E9A\u5FB7\u5BA2,AIRTAC,\u6613\u683C\u65AF,IGUS,\u4E09\u5143,\u7EF4\u949B,\u79D1\u7F8E,\u6587\u4F0A")
    grpList = grpList & "," & U("\u5E7F\u67D4,\u601D\u5E1D\u514B,SIMCO,\u60A0\u8FDC,\u82F1\u5FB7\u5C14,AAF,\u4E2D\u5143,IKO,PMI,\u94F6\u6CF0,REXROTH,\u535A\u4E16\u529B\u58EB\u4E50,\u529B\u58EB\u4E50,MISUMI")
    grpList = grpList & "," & U("\u7C73\u601D\u7C73,\u6021\u5408\u8FBE,KOGANEI,\u5C0F\u91D1\u4E95,PISCO,\u5339\u58EB\u514B,CONVUM,\u5999\u5FB7,MAYAIR,\u7F8E\u57C3,SSD,\u65AF\u83B1\u5FB7,HARMONIC,\u54C8\u9ED8\u7EB3\u79D1")
    grpList = grpList & "," & U("NABTESCO,\u7EB3\u535A\u7279\u65AF\u514B,\u9ED1\u7530,KURODA,\u4E1C\u829D\u673A\u68B0,\u65E5\u672C\u7CBE\u5DE5")
    If RFQHasAny(reqNorm, grpList) Then
        brandCoDept = U("\u673A\u68B0")
        MatchRFQBrandRule = True
        Exit Function
    End If
    grpList = U("\u4E09\u83F1,MITSUBISHI,\u897F\u95E8\u5B50,SIEMENS,AB,\u7F57\u514B\u97E6\u5C14,ROCKWELL,ALLEN-BRADLEY,\u6C47\u5DDD,INOVANCE,\u57FA\u6069\u58EB,KEYENCE,\u5B89\u5DDD,YASKAWA")
    grpList = grpList & "," & U("\u6B27\u59C6\u9F99,OMRON,PROFACE,PRO-FACE,\u666E\u6D1B\u83F2\u65AF,\u5EB7\u8010\u89C6,COGNEX,\u5FB7\u5229\u88C5,DATALOGIC,\u6D77\u5EB7,HIKROBOT,HIKVISION,\u4E09\u94ED,EVC")
    grpList = grpList & "," & U("\u827E\u592B\u7279,\u57C3\u592B\u7279,EFORT,\u500D\u798F,BECKHOFF,\u677E\u4E0B,PANASONIC,\u5A01\u7EB6\u901A,WEINTEK,\u53F0\u8FBE,DELTA,\u79BE\u5DDD,\u96F7\u8D5B,\u4E1C\u65B9\u9A6C\u8FBE")
    grpList = grpList & "," & U("ORIENTAL,\u65BD\u514B,SICK,\u5DF4\u9C81\u592B,BALLUFF,\u6613\u798F\u95E8,IFM,\u56FE\u5C14\u514B,TURCK,\u500D\u52A0\u798F,P+F,\u795E\u89C6,SUNX,\u76AE\u5C14\u78C1")
    grpList = grpList & "," & U("PILZ,\u5965\u6258\u5C3C\u514B\u65AF,AUTONICS,\u53D1\u90A3\u79D1,FANUC,\u5E93\u5361,KUKA,\u7231\u666E\u751F,EPSON,\u90A3\u667A,NACHI,\u5DDD\u5D0E,KAWASAKI,\u4FE1\u6377")
    If RFQHasAny(reqNorm, grpList) Then
        brandCoDept = U("PLC")
        MatchRFQBrandRule = True
        Exit Function
    End If
    grpList = U("\u65BD\u8010\u5FB7,SCHNEIDER,ABB,\u6B63\u6CF0,CHINT,\u548C\u6CC9,IDEC,\u65E5\u672C\u592A\u9633,\u592A\u9633\u7535\u7F06,\u9B4F\u5FB7\u7C73\u52D2,WEIDMULLER,\u83F2\u5C3C\u514B\u65AF,PHOENIX,\u660E\u7EAC")
    grpList = grpList & "," & U("MEANWELL,\u79D1\u7D22,COSEL,TDK-LAMBDA,\u5170\u8FBE,\u5FB7\u529B\u897F,\u5BCC\u58EB\u7535\u673A,FUJI,\u96F7\u83AB,LEMO,\u6D69\u4EAD,HARTING,\u83AB\u4ED5,MOLEX")
    grpList = grpList & "," & U("\u7F06\u666E,LAPP,\u6B27\u5EA6,ODU,\u4F0A\u987F,EATON,\u826F\u4FE1,\u5E38\u719F\u5F00\u5173,\u4EBA\u6C11\u7535\u5668")
    If RFQHasAny(reqNorm, grpList) Then
        brandCoDept = U("\u7535\u8DEF")
        MatchRFQBrandRule = True
        Exit Function
    End If
    grpList = U("VIEWORKS,SVS,SVS-VISTEK,\u57C3\u79D1,I-TEK,OPT,\u5965\u666E\u7279,CST,\u5EB7\u89C6\u8FBE,\u9510\u89C6,BASLER,\u5DF4\u65AF\u52D2,DAHENG,\u5927\u6052")
    grpList = grpList & "," & U("DALSA,TELEDYNE,JAI,FLIR,POINTGREY,\u534E\u777F,\u8FC8\u5FB7\u5A01\u89C6,CCS,MORITEX,\u8309\u4E3D\u7279,\u6C83\u5FB7\u666E,\u5609\u52B1,KOWA,COMPUTAR")
    grpList = grpList & "," & U("\u65BD\u8010\u5FB7\u955C\u5934,VS TECHNOLOGY,OPTO,\u707F\u9510,\u6155\u85E4\u5149,\u4E1C\u6B63,NIKON,\u5C3C\u5EB7,ZEISS,\u8521\u53F8,LEICA,\u5F95\u5361,OLYMPUS,\u5965\u6797\u5DF4\u65AF")
    If RFQHasAny(reqNorm, grpList) Then
        brandCoDept = U("\u5149\u5B66")
        MatchRFQBrandRule = True
        Exit Function
    End If
    grpList = U("\u7814\u534E,ADVANTECH,\u51CC\u534E,ADLINK,\u8054\u60F3,LENOVO,\u6234\u5C14,DELL,\u60E0\u666E,HP,\u7814\u7965,EVOC,\u534E\u7855,ASUS")
    grpList = grpList & "," & U("\u6280\u5609,GIGABYTE,\u82F1\u4F1F\u8FBE,NVIDIA,INTEL,AMD,\u4E09\u661F\u56FA\u6001,\u897F\u90E8\u6570\u636E,\u5E0C\u6377")
    If RFQHasAny(reqNorm, grpList) Then
        brandCoDept = U("\u8F6F\u4EF6")
        MatchRFQBrandRule = True
        Exit Function
    End If
    genBrand = U("\u6307\u5B9A\u54C1\u724C,\u54C1\u724C\u8981\u6C42,\u54C1\u724C\u6E05\u5355,\u63A8\u8350\u54C1\u724C,\u9009\u7528\u54C1\u724C,\u54C1\u724C\u987B\u4E3A,\u54C1\u724C\u5E94\u4E3A,\u54C1\u724C\u5217\u8868,\u5173\u952E\u90E8\u4EF6\u54C1\u724C,\u4E3B\u8981\u90E8\u4EF6\u54C1\u724C,\u90E8\u4EF6\u54C1\u724C,\u54C1\u724C\u6307\u5B9A")
    ignWords = U("\u4E0D\u9650,\u6EE1\u8DB3\u6027\u80FD,\u4E0D\u6D89\u53CA,\u81EA\u7814,\u65E0\u8981\u6C42,\u65E0\u6307\u5B9A")
    If RFQHasAny(reqNorm, genBrand) Then
        If Not RFQHasAny(reqNorm, ignWords) Then
            MatchRFQBrandRule = True
        End If
    End If
End Function

Private Function ApplyRFQPriorityRules(ByVal reqNorm As String, ByVal scoreBest As String, ByVal scoreBestVal As Long, ByVal scoreSecond As String, ByVal scoreSecondVal As Long, ByRef outPri As String, ByRef outCo As String) As Boolean
    Dim kList As String, brandCo As String, techCo As String
    ApplyRFQPriorityRules = False
    ' 1) Bid document deliverable -> Product + tech co-owner
    kList = U("\u6295\u6807\u6587\u4EF6\u9700\u63D0\u4F9B,\u6295\u6807\u6587\u4EF6\u4E2D\u9700\u63D0\u4F9B,\u6295\u6807\u6587\u4EF6\u5E94\u63D0\u4F9B,\u6295\u6807\u6587\u4EF6\u63D0\u4F9B,\u6295\u6807\u65F6\u9700\u63D0\u4F9B,\u6295\u6807\u65F6\u63D0\u4F9B,\u6807\u4E66\u4E2D\u9700\u63D0\u4F9B,\u6807\u4E66\u9700\u63D0\u4F9B,\u6807\u4E66\u5E94\u63D0\u4F9B")
    If RFQHasAny(reqNorm, kList) Or ((InStr(1, reqNorm, U("\u6295\u6807\u6587\u4EF6"), vbTextCompare) > 0 Or InStr(1, reqNorm, U("\u6807\u4E66"), vbTextCompare) > 0) And (InStr(1, reqNorm, U("\u9700\u63D0\u4F9B"), vbTextCompare) > 0 Or InStr(1, reqNorm, U("\u987B\u63D0\u4F9B"), vbTextCompare) > 0 Or InStr(1, reqNorm, U("\u5E94\u63D0\u4F9B"), vbTextCompare) > 0)) Then
        outPri = U("\u4EA7\u54C1")
        techCo = ""
        If scoreBest <> U("\u4EA7\u54C1") And scoreBest <> U("\u4E1A\u52A1") And scoreBestVal >= 2 Then
            techCo = scoreBest
        ElseIf scoreSecond <> U("\u4EA7\u54C1") And scoreSecond <> U("\u4E1A\u52A1") And scoreSecondVal >= 2 Then
            techCo = scoreSecond
        End If
        outCo = techCo
        ApplyRFQPriorityRules = True
        Exit Function
    End If
    ' 2) Equipment packaging -> Production (overrides ESD/vacuum)
    kList = U("\u8BBE\u5907\u5305\u88C5,\u5305\u88C5,\u5185\u5305\u88C5,\u5916\u5305\u88C5,\u771F\u7A7A\u5305\u88C5,\u9632\u9759\u7535\u5305\u88C5,\u9632\u9759\u7535\u5C42,\u6C14\u6CE1\u888B,\u9521\u7B94,\u771F\u7A7A\u5C42,\u6728\u8D28\u5305\u88C5,\u6728\u7BB1")
    kList = kList & "," & U("IPPC,\u9664\u5BB3,\u6258\u76D8,\u5DE5\u5B57\u94A2,\u5E72\u71E5\u5242,\u9632\u6F6E\u5305\u88C5,\u5305\u88C5\u7BB1,\u88C5\u7BB1")
    If RFQHasAny(reqNorm, kList) Then
        outPri = U("\u751F\u4EA7")
        outCo = ""
        ApplyRFQPriorityRules = True
        Exit Function
    End If
    ' 3) CIM clauses -> PLC + Software
    If RFQHasToken(reqNorm, "CIM") Then
        outPri = "PLC"
        outCo = U("\u8F6F\u4EF6")
        ApplyRFQPriorityRules = True
        Exit Function
    End If
    ' 4) Component brand requirements -> Purchasing + corresponding tech co-owner
    If MatchRFQBrandRule(reqNorm, brandCo) Then
        outPri = U("\u91C7\u8D2D")
        techCo = ""
        If scoreBest <> "" And scoreBest <> U("\u91C7\u8D2D") And scoreBestVal >= 2 Then
            techCo = scoreBest
        ElseIf scoreSecond <> "" And scoreSecond <> U("\u91C7\u8D2D") And scoreSecondVal >= 2 Then
            techCo = scoreSecond
        ElseIf brandCo <> "" Then
            techCo = brandCo
        End If
        outCo = techCo
        ApplyRFQPriorityRules = True
        Exit Function
    End If
    ' 5) Mechanical forced domains (load/changeover/darkroom/pressure/vacuum/FFU/cleanliness/ESD) + co-owner
    kList = U("\u8D1F\u8F7D,\u627F\u91CD,\u5730\u677F\u627F\u91CD,\u573A\u5730,\u573A\u52A1,\u642C\u5165,\u540A\u88C5,\u95E8\u6D1E,\u6362\u578B\u65F6\u95F4,\u6362\u578B,\u6697\u5BA4,\u6697\u5BA4\u73AF\u5883")
    kList = kList & "," & U("\u6697\u5BA4\u7167\u5EA6,\u73AF\u5883\u7167\u5EA6,\u7167\u5EA6\u4FDD\u8BC1,\u7167\u5EA6,LUX,\u6C14\u538B,\u8D1F\u538B,\u771F\u7A7A\u538B\u529B,\u5438\u9644\u538B\u529B,\u4E0B\u538B\u538B\u529B,\u538B\u5DEE,\u538B\u529B\u8868")
    kList = kList & "," & U("\u6C14\u538B\u8868,\u4F9B\u6C14\u538B\u529B,\u538B\u7F29\u7A7A\u6C14\u538B\u529B,\u5438\u9644,\u771F\u7A7A\u5438\u9644,\u771F\u7A7A\u5438\u76D8,\u771F\u7A7A\u53D1\u751F\u5668,FFU,\u6D01\u51C0\u5EA6,\u6D01\u51C0\u7B49\u7EA7,CLASS 10,CLASS 100")
    kList = kList & "," & U("CLASS 1000,CLASS10,CLASS100,CLASS1000,\u65E0\u5C18\u7B49\u7EA7,\u9759\u7535\u8981\u6C42,\u9759\u7535,ESD,\u79BB\u5B50\u68D2,\u79BB\u5B50\u98CE,\u79BB\u5B50BAR,\u79BB\u5B50\u5316")
    kList = kList & "," & U("\u9759\u7535\u73AF,\u9759\u7535\u62A5\u8B66,\u9759\u7535\u538B,\u6D88\u9759\u7535,IONIZER")
    If RFQHasAny(reqNorm, kList) Then
        If InStr(1, reqNorm, U("\u538B\u529B\u6D4B\u8BD5"), vbTextCompare) = 0 And InStr(1, reqNorm, U("\u4EF7\u683C\u538B\u529B"), vbTextCompare) = 0 Then
            outPri = U("\u673A\u68B0")
            techCo = ""
            If scoreBest <> U("\u673A\u68B0") And scoreBestVal >= 2 Then
                techCo = scoreBest
            ElseIf scoreSecond <> U("\u673A\u68B0") And scoreSecondVal >= 2 Then
                techCo = scoreSecond
            End If
            outCo = techCo
            ApplyRFQPriorityRules = True
            Exit Function
        End If
    End If
    ' 6) Transportation -> Product
    kList = U("\u8FD0\u8F93,\u6D77\u8FD0,\u9646\u8FD0,\u7A7A\u8FD0,\u7269\u6D41,\u8FD0\u8D39,\u8FD0\u8F93\u65B9\u5F0F,\u8FD0\u8F93\u8981\u6C42,\u53D1\u8D27\u8FD0\u8F93")
    If RFQHasAny(reqNorm, kList) Then
        outPri = U("\u4EA7\u54C1")
        techCo = ""
        If scoreBest <> U("\u4EA7\u54C1") And scoreBest <> U("\u4E1A\u52A1") And scoreBestVal >= 2 Then
            techCo = scoreBest
        ElseIf scoreSecond <> U("\u4EA7\u54C1") And scoreSecond <> U("\u4E1A\u52A1") And scoreSecondVal >= 2 Then
            techCo = scoreSecond
        End If
        outCo = techCo
        ApplyRFQPriorityRules = True
        Exit Function
    End If
End Function

Private Function GetDeptSoftColor(ByVal deptName As String) As Long
    Select Case deptName
        Case U("\u673A\u68B0"): GetDeptSoftColor = RGB(240, 247, 255) ' ---
        Case U("\u5149\u5B66"): GetDeptSoftColor = RGB(245, 245, 247) ' ---
        Case U("\u7B97\u6CD5"): GetDeptSoftColor = RGB(224, 231, 255) ' ---
        Case U("\u7535\u8DEF"): GetDeptSoftColor = RGB(255, 237, 213) ' ---
        Case "PLC":  GetDeptSoftColor = RGB(254, 243, 199) ' ---
        Case U("\u8F6F\u4EF6"): GetDeptSoftColor = RGB(207, 250, 254) ' ---
        Case U("\u552E\u540E"): GetDeptSoftColor = RGB(252, 231, 243) ' ---
        Case U("\u54C1\u8D28"): GetDeptSoftColor = RGB(236, 252, 203) ' ---
        Case U("\u751F\u4EA7"): GetDeptSoftColor = RGB(232, 248, 238) ' ---
        Case U("\u4E1A\u52A1"): GetDeptSoftColor = RGB(255, 238, 237) ' ---
        Case U("\u91C7\u8D2D"): GetDeptSoftColor = RGB(245, 245, 247) ' ---
        Case U("\u4EA7\u54C1"): GetDeptSoftColor = RGB(224, 242, 254) ' ---
        Case U("\u9879\u76EE"): GetDeptSoftColor = RGB(243, 232, 255) ' ---
        Case Else:   GetDeptSoftColor = RGB(255, 246, 232)
    End Select
End Function

Private Function StripStarPrefix(ByVal s As String) As String
    Dim t As String
    t = Trim(s)
    Do While Len(t) > 0 And (Left(t, 1) = "*" Or Left(t, 1) = U("\uFF0A") Or Left(t, 1) = U("\u2605"))
        t = Trim(Mid(t, 2))
    Loop
    StripStarPrefix = t
End Function

Private Function HasStarMarker(ByVal noTxt As String, ByVal reqTxt As String) As Boolean
    HasStarMarker = (InStr(1, noTxt, "*") > 0 Or InStr(1, noTxt, U("\uFF0A")) > 0 Or InStr(1, noTxt, U("\u2605")) > 0 Or _
                     Left(Trim(reqTxt), 1) = "*" Or Left(Trim(reqTxt), 1) = U("\u2605"))
End Function

Private Function IsRFQChapterHeading(ByVal noTxt As String, ByVal reqTxt As String, ByVal nextNoTxt As String) As Boolean
    Dim sNo As String, sNext As String, sReq As String, uReq As String
    Dim dotCnt As Long, i As Long, isParent As Boolean, hasCon As Boolean
    Dim cons As Variant
    
    IsRFQChapterHeading = False
    sReq = Trim(reqTxt)
    If Len(sReq) = 0 Then Exit Function
    If HasStarMarker(noTxt, reqTxt) Then Exit Function
    
    sNo = StripStarPrefix(noTxt)
    dotCnt = Len(sNo) - Len(Replace(sNo, ".", ""))
    ' 7.5.4
    If dotCnt >= 2 Then Exit Function
    
    isParent = False
    If Len(sNo) > 0 And Len(Trim(nextNoTxt)) > 0 Then
        sNext = StripStarPrefix(nextNoTxt)
        If Left(sNext, Len(sNo) + 1) = sNo & "." Then
            isParent = True
        ElseIf Right(sNo, 2) = ".2" And Left(sNext, Len(sNo) + 2) = sNo & "0." Then
            ' Excel 7.20 7.2
            isParent = True
        End If
    End If
    
    uReq = UCase(sReq)
    cons = Split(U("\uFF1A,:,\u2264,\u2265,\u2266,\u2267,<,>,\u00B1,%,MM,UM,MIN,\u5929,\u6708,\u5E74,\u53F0,\u4E2A,\u63D0\u4F9B,\u987B,\u5FC5\u987B,\u5E94,\u7981\u6B62,\u6EE1\u8DB3,\u7B26\u5408,\u4E0D\u5141\u8BB8,\u4E0D\u80FD,\u4E0D\u53EF,\u514D\u8D39,\u516C\u5F00,\u914D\u5907,\u91C7\u7528,\u663E\u793A\u5728"), ",")
    hasCon = False
    For i = LBound(cons) To UBound(cons)
        If InStr(1, uReq, CStr(cons(i)), vbTextCompare) > 0 Then
            hasCon = True: Exit For
        End If
    Next i
    
    If isParent And Len(sReq) <= 32 And Not hasCon Then
        IsRFQChapterHeading = True
    ElseIf dotCnt <= 1 And Len(sReq) <= 16 And Not hasCon Then
        IsRFQChapterHeading = True
    End If
End Function

Public Sub Excel_RFQSmartAssign()
    Dim wb As Workbook, ws As Worksheet, libWs As Worksheet
    Dim reqCol As Long, noCol As Long, startRow As Long, hdrRow As Long, lastRow As Long, baseCol As Long
    Dim firstNonEmpty As Long, startStr As String, r As Long, nr As Long
    Dim noTxt As String, nextNoTxt As String, reqTxt As String, reqNorm As String
    Dim curChap As String, chapNorm As String, sNoClean As String
    Dim useStarMode As Boolean, ansStar As VbMsgBoxResult
    Dim depts As Variant, dIdx As Long, kws As Variant, kIdx As Long
    Dim bestDept As String, secondDept As String
    Dim scBestDept As String, scSecondDept As String, pDept As String, pCo As String
    Dim scBestScore As Long, scSecondScore As Long, priHit As Boolean
    Dim bestScore As Long, secondScore As Long, curScore As Long
    Dim riskLvl As String, hiRiskKws As Variant, mdRiskKws As Variant
    Dim libAns As String, libOwner As String, libHit As Boolean
    Dim seqNo As Long, chapCnt As Long, starCnt As Long, hiCnt As Long, mdCnt As Long, crossCnt As Long, libHitCnt As Long
    Dim fc As FormatCondition
    Dim colID As Long, colPri As Long, colCo As Long, colRisk As Long, colDec As Long, colOwner As Long
    
    On Error GoTo ErrHandler
    If ActiveSheet Is Nothing Or TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    If Not TypeOf Selection Is Range Then
        MsgBox U("\u8BF7\u5148\u70B9\u51FB\u5BA2\u6237 RFQ \u8868\u4E2D\u300C\u9700\u6C42\u63CF\u8FF0 / \u89C4\u683C\u5185\u5BB9\u300D\u6240\u5728\u5217\u7684\u4EFB\u610F\u5355\u5143\u683C\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    Set wb = ActiveWorkbook
    Set ws = ActiveSheet
    reqCol = ActiveCell.Column
    lastRow = ws.Cells(ws.Rows.Count, reqCol).End(xlUp).Row
    If lastRow < 2 Then
        MsgBox U("\u5F53\u524D\u5217\u6682\u65E0\u53EF\u5206\u6D3E\u7684 RFQ \u9700\u6C42\u5185\u5BB9\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    ' 12RFQ
    firstNonEmpty = 1
    For r = 1 To IIf(lastRow < 10, lastRow, 10)
        If Len(Trim(CStr(ws.Cells(r, reqCol).Value))) > 0 Then
            firstNonEmpty = r: Exit For
        End If
    Next r
    
    startStr = InputBox(U("\u5DF2\u8BC6\u522B\u9700\u6C42\u63CF\u8FF0\u5217\uFF1A\u7B2C ") & reqCol & U(" \u5217\uFF08\u5171\u81F3\u7B2C ") & lastRow & U(" \u884C\uFF09") & vbCrLf & _
                        U("\u7CFB\u7EDF\u4FA6\u6D4B\u8868\u5934\u4F4D\u4E8E\u7B2C ") & firstNonEmpty & U(" \u884C\uFF0C\u8BF7\u8F93\u5165\u9996\u6761 RFQ \u6570\u636E\u7684\u8D77\u59CB\u884C\u53F7\uFF1A"), _
                        U("DFM \u5DE5\u5177\u7BB1 - RFQ \u804C\u80FD\u8D23\u5C5E\u667A\u80FD\u5206\u6D3E (v3.27)"), CStr(firstNonEmpty + 1))
    If StrPtr(startStr) = 0 Then Exit Sub
    startRow = Val(Trim(startStr))
    If startRow < 2 Or startRow > lastRow Then startRow = firstNonEmpty + 1
    hdrRow = startRow - 1
    
    ' * /
    ansStar = MsgBox(U("\u662F\u5426\u542F\u7528\u300C* / \u2605 \u661F\u6807\u5426\u51B3\u9879\u300D\u4E13\u9879\u8BC6\u522B\u4E0E\u770B\u677F\u72EC\u7ACB\u6E05\u5355\uFF1F") & vbCrLf & vbCrLf & _
                     U("\u00B7 \u70B9\u3010\u662F\u3011\uFF1A\u7F16\u53F7\u542B * / \u2605 \u7684\u6761\u6B3E\u5F3A\u5236\u6807\u4E3A\u300C\u661F\u6807\u5426\u51B3\u9879\u300D\uFF08\u6DF1\u7EA2\u9AD8\u4EAE\uFF09\uFF0C\u5E76\u5728\u770B\u677F\u7F6E\u9876\u5C55\u793A") & vbCrLf & _
                     U("\u00B7 \u70B9\u3010\u5426\u3011\uFF1A\u6309\u5E38\u89C4\u300C\u9AD8\u98CE\u9669 / \u4E2D\u98CE\u9669 / \u5E38\u89C4\u300D\u4E09\u7EA7\u98CE\u9669\u626B\u63CF"), _
                     vbYesNo + vbQuestion, U("DFM \u5DE5\u5177\u7BB1 - \u661F\u6807\u9879\u8BC6\u522B\u5F00\u5173"))
    useStarMode = (ansStar = vbYes)
    
    ' ---
    noCol = IIf(reqCol > 1, reqCol - 1, 0)
    
    SaveUndoSnapshot ws, U("RFQ\u667A\u80FD\u5206\u6D3E")
    Application.ScreenUpdating = False
    
    ' RFQ_ID
    colID = FindColByHeader(ws, hdrRow, "RFQ_ID")
    If colID = 0 Then
        baseCol = ws.Cells(hdrRow, ws.Columns.Count).End(xlToLeft).Column + 1
        If baseCol <= reqCol Then baseCol = reqCol + 1
        colID = baseCol
    End If
    colPri = colID + 1: colCo = colID + 2: colRisk = colID + 3
    colDec = colID + 4: colOwner = colID + 5
    
    ' 6
    ws.Range(ws.Cells(hdrRow, colID), ws.Cells(hdrRow, colOwner)).Value = _
        Array("RFQ_ID", U("\u4E3B\u8D23\u90E8\u95E8"), U("\u534F\u529E\u90E8\u95E8"), U("\u98CE\u9669\u7B49\u7EA7"), U("\u54CD\u5E94\u7ED3\u8BBA"), U("\u8D23\u4EFB\u4EBA\u5458"))
    With ws.Range(ws.Cells(hdrRow, colID), ws.Cells(hdrRow, colOwner))
        .Font.Name = FONT_MAIN: .Font.Size = 10: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = C_NAVY
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    
    depts = Split(RFQ_DEPT_LIST, ",")
    hiRiskKws = Split(U("0\u6F0F\u68C0,\u96F6\u6F0F\u68C0,\u6E90\u4EE3\u7801,\u63D0\u4F9B\u6E90\u7801,\u516C\u5F00PLC,\u514D\u8D39\u5BF9\u5E94,\u529F\u80FD\u589E\u52A0,\u8FDD\u7EA6\u91D1,\u7F5A\u6B3E,\u8D54\u4ED8,\u5168\u90E8\u635F\u5931,\u5426\u51B3,SEMI S2,CE\u8BA4\u8BC1,UL\u8BA4\u8BC1,\u9632\u7206,\u8D28\u4FDD3\u5E74,\u8D28\u4FDD2\u5E74,\u514D\u8D39\u9A7B\u5382,\u539F\u5382\u4F9B") & _
        U("\u5E94\u5546\u5DE5\u4F5C\u7ECF\u9A8C,\u65E0\u6761\u4EF6,\u6392\u4ED6,\u72EC\u5BB6,\u8D54\u507F,10\u5E74\u4EE5\u4E0A"), ",")
    mdRiskKws = Split(U("\u5B9A\u5236,\u975E\u6807,\u9996\u6B21,\u65B0\u5F00\u53D1,\u4E9A\u5FAE\u7C73,\u8D85\u9AD8\u7CBE\u5EA6,\u53CC\u9762\u540C\u65F6,Class 10,Class 100,\u79BB\u7EBF\u8C03\u53C2,\u6DF1\u5EA6\u5B66\u4E60,\u9A7B\u573A,5\u5C42,\u5DE5\u5B57\u94A2,\u7B2C\u4E09\u65B9\u68C0\u6D4B"), ",")
    
    On Error Resume Next
    Set libWs = wb.Worksheets(U("RFQ\u6807\u51C6\u5E94\u7B54\u5E93"))
    On Error GoTo ErrHandler
    
    seqNo = 0: chapCnt = 0: starCnt = 0: hiCnt = 0: mdCnt = 0: crossCnt = 0: libHitCnt = 0
    curChap = ""
    
    For r = startRow To lastRow
        If IsError(ws.Cells(r, reqCol).Value) Then reqTxt = "" Else reqTxt = Trim(CStr(ws.Cells(r, reqCol).Value))
        If Len(reqTxt) > 0 Then
            noTxt = ""
            If noCol > 0 Then
                If Not IsError(ws.Cells(r, noCol).Value) Then noTxt = Trim(CStr(ws.Cells(r, noCol).Value))
            End If
            ' ---
            nextNoTxt = ""
            If noCol > 0 And r < lastRow Then
                For nr = r + 1 To lastRow
                    If Len(Trim(CStr(ws.Cells(nr, reqCol).Value))) > 0 Then
                        nextNoTxt = Trim(CStr(ws.Cells(nr, noCol).Value))
                        Exit For
                    End If
                Next nr
            End If
            
            ' ---
            sNoClean = StripStarPrefix(noTxt)
            If Len(sNoClean) > 0 And InStr(1, sNoClean, ".") = 0 Then curChap = ""
            
            ' 1)
            If IsRFQChapterHeading(noTxt, reqTxt, nextNoTxt) Then
                chapCnt = chapCnt + 1
                curChap = reqTxt
                ws.Range(ws.Cells(r, colID), ws.Cells(r, colOwner)).ClearContents
                ws.Cells(r, colPri).Value = U("\u3010\u7AE0\u8282\u3011")
                With ws.Range(ws.Cells(r, colID), ws.Cells(r, colOwner))
                    .Interior.Color = RGB(245, 245, 247)
                    .Font.Color = RGB(100, 116, 139): .Font.Italic = True: .Font.Bold = False
                End With
            Else
                seqNo = seqNo + 1
                If Len(Trim(CStr(ws.Cells(r, colID).Value))) = 0 Then
                    ws.Cells(r, colID).Value = "REQ-" & Format(seqNo, "000")
                End If
                
                bestDept = "": secondDept = ""
                bestScore = 0: secondScore = 0
                libAns = "": libOwner = "": libHit = False
                
                ' 2) Always compute 13-dept keyword scores first (for tech co-owner inference)
                scBestDept = "": scSecondDept = "": scBestScore = 0: scSecondScore = 0
                reqNorm = UCase(reqTxt)
                chapNorm = UCase(curChap)
                For dIdx = LBound(depts) To UBound(depts)
                    curScore = 0
                    kws = Split(GetDeptKeywords(CStr(depts(dIdx))), ",")
                    For kIdx = LBound(kws) To UBound(kws)
                        If Len(kws(kIdx)) > 0 Then
                            If RFQHasToken(reqNorm, CStr(kws(kIdx))) Then
                                curScore = curScore + IIf(Len(kws(kIdx)) >= 3, 3, 2)
                            ElseIf Len(chapNorm) > 0 And RFQHasToken(chapNorm, CStr(kws(kIdx))) Then
                                curScore = curScore + 2
                            End If
                        End If
                    Next kIdx
                    If curScore > scBestScore Then
                        scSecondScore = scBestScore: scSecondDept = scBestDept
                        scBestScore = curScore: scBestDept = CStr(depts(dIdx))
                    ElseIf curScore > scSecondScore And curScore > 0 Then
                        scSecondScore = curScore: scSecondDept = CStr(depts(dIdx))
                    End If
                Next dIdx

                ' 3) Check local RFQ standard library (preserve historical answer/owner)
                If Not libWs Is Nothing Then
                    libHit = MatchRFQLibrary(libWs, reqTxt, bestDept, secondDept, libAns, libOwner)
                    If libHit Then libHitCnt = libHitCnt + 1
                End If

                ' 4) Iterative Priority Rules (v3.27) override old library dept while keeping libAns/libOwner
                pDept = "": pCo = ""
                priHit = ApplyRFQPriorityRules(reqNorm, scBestDept, scBestScore, scSecondDept, scSecondScore, pDept, pCo)
                If priHit Then
                    bestDept = pDept
                    secondDept = pCo
                ElseIf Not libHit Then
                    bestDept = scBestDept
                    secondDept = scSecondDept
                    If bestDept = "" Then bestDept = U("\u673A\u68B0")
                    If scSecondScore < 3 And Not (scBestScore >= 4 And scSecondScore >= 2) Then secondDept = ""
                End If

                If Len(secondDept) > 0 Then crossCnt = crossCnt + 1
                
                ' 4) +
                riskLvl = U("\u5E38\u89C4")
                If useStarMode And HasStarMarker(noTxt, reqTxt) Then
                    riskLvl = U("\u661F\u6807\u5426\u51B3\u9879")
                    starCnt = starCnt + 1
                Else
                    For kIdx = LBound(hiRiskKws) To UBound(hiRiskKws)
                        If InStr(1, reqTxt, CStr(hiRiskKws(kIdx)), vbTextCompare) > 0 Then
                            riskLvl = U("\u9AD8\u98CE\u9669"): Exit For
                        End If
                    Next kIdx
                    If riskLvl = U("\u5E38\u89C4") Then
                        For kIdx = LBound(mdRiskKws) To UBound(mdRiskKws)
                            If InStr(1, reqTxt, CStr(mdRiskKws(kIdx)), vbTextCompare) > 0 Then
                                riskLvl = U("\u4E2D\u98CE\u9669"): Exit For
                            End If
                        Next kIdx
                    End If
                    If riskLvl = U("\u9AD8\u98CE\u9669") Then hiCnt = hiCnt + 1
                    If riskLvl = U("\u4E2D\u98CE\u9669") Then mdCnt = mdCnt + 1
                End If
                
                ' 5)
                ws.Cells(r, colPri).Value = bestDept
                ws.Cells(r, colCo).Value = secondDept
                ws.Cells(r, colRisk).Value = riskLvl
                If libHit And Len(Trim(CStr(ws.Cells(r, colDec).Value))) = 0 Then ws.Cells(r, colDec).Value = libAns
                If libHit And Len(Trim(CStr(ws.Cells(r, colOwner).Value))) = 0 Then ws.Cells(r, colOwner).Value = libOwner
                
                ' ---
                ws.Range(ws.Cells(r, colID), ws.Cells(r, colOwner)).Font.Italic = False
                ws.Cells(r, colPri).Interior.Color = GetDeptSoftColor(bestDept)
                ws.Cells(r, colPri).Font.Bold = True: ws.Cells(r, colPri).Font.Color = RGB(15, 23, 42)
                If Len(secondDept) > 0 Then
                    ws.Cells(r, colCo).Interior.Color = RGB(255, 246, 232)
                Else
                    ws.Cells(r, colCo).Interior.ColorIndex = xlNone
                End If
                If riskLvl = U("\u661F\u6807\u5426\u51B3\u9879") Then
                    ws.Cells(r, colRisk).Interior.Color = RGB(255, 59, 48)
                    ws.Cells(r, colRisk).Font.Color = RGB(255, 255, 255): ws.Cells(r, colRisk).Font.Bold = True
                ElseIf riskLvl = U("\u9AD8\u98CE\u9669") Then
                    ws.Cells(r, colRisk).Interior.Color = RGB(255, 238, 237)
                    ws.Cells(r, colRisk).Font.Color = RGB(215, 0, 21): ws.Cells(r, colRisk).Font.Bold = True
                ElseIf riskLvl = U("\u4E2D\u98CE\u9669") Then
                    ws.Cells(r, colRisk).Interior.Color = RGB(255, 246, 232)
                    ws.Cells(r, colRisk).Font.Color = RGB(198, 105, 0): ws.Cells(r, colRisk).Font.Bold = True
                Else
                    ws.Cells(r, colRisk).Interior.ColorIndex = xlNone
                    ws.Cells(r, colRisk).Font.Color = RGB(100, 116, 139): ws.Cells(r, colRisk).Font.Bold = False
                End If
            End If
        End If
    Next r
    
    ' 6)
    With ws.Range(ws.Cells(startRow, colPri), ws.Cells(lastRow, colCo)).Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Operator:=xlBetween, Formula1:=RFQ_DEPT_LIST
        .IgnoreBlank = True: .InCellDropdown = True: .ShowError = False
    End With
    With ws.Range(ws.Cells(startRow, colDec), ws.Cells(lastRow, colDec)).Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Operator:=xlBetween, Formula1:=U("\u5B8C\u5168\u6EE1\u8DB3,\u90E8\u5206\u504F\u79BB,\u4E0D\u6EE1\u8DB3,\u9700\u5BA2\u6237\u6F84\u6E05")
        .IgnoreBlank = True: .InCellDropdown = True: .ShowError = False
    End With
    With ws.Range(ws.Cells(startRow, colDec), ws.Cells(lastRow, colDec))
        .FormatConditions.Delete
        .Font.Bold = True
        Set fc = .FormatConditions.Add(Type:=xlTextString, String:=U("\u5B8C\u5168\u6EE1\u8DB3"), TextOperator:=xlContains)
        fc.Interior.Color = RGB(232, 248, 238): fc.Font.Color = RGB(36, 138, 61)
        Set fc = .FormatConditions.Add(Type:=xlTextString, String:=U("\u4E0D\u6EE1\u8DB3"), TextOperator:=xlContains)
        fc.Interior.Color = RGB(255, 238, 237): fc.Font.Color = RGB(215, 0, 21)
        Set fc = .FormatConditions.Add(Type:=xlTextString, String:=U("\u504F\u79BB"), TextOperator:=xlContains)
        fc.Interior.Color = RGB(255, 246, 232): fc.Font.Color = RGB(198, 105, 0)
        Set fc = .FormatConditions.Add(Type:=xlTextString, String:=U("\u6F84\u6E05"), TextOperator:=xlContains)
        fc.Interior.Color = RGB(240, 247, 255): fc.Font.Color = RGB(29, 78, 216)
    End With
    
    With ws.Range(ws.Cells(hdrRow, colID), ws.Cells(lastRow, colOwner))
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .VerticalAlignment = xlCenter
    End With
    ApplyAppleExcelBorders ws.Range(ws.Cells(hdrRow, colID), ws.Cells(lastRow, colOwner))
    ws.Range(ws.Cells(startRow, colID), ws.Cells(lastRow, colOwner)).HorizontalAlignment = xlCenter
    
    ' 7) RFQ
    BuildRFQDashboard wb, ws, noCol, reqCol, startRow, lastRow, colID, colPri, colCo, colRisk, _
                      seqNo, chapCnt, starCnt, hiCnt, mdCnt, crossCnt, libHitCnt, useStarMode
    
    DFM_AutoFitSheet ws
    ws.Activate
    ws.Cells(startRow, colPri).Select
    Application.ScreenUpdating = True
    RegisterUndoAction
    MsgBox U("RFQ \u667A\u80FD\u5206\u6D3E\u5B8C\u6210\uFF08\u6709\u6548\u6761\u6B3E ") & seqNo & U(" \u6761\uFF0C\u5DF2\u81EA\u52A8\u8DF3\u8FC7 ") & chapCnt & U(" \u884C\u7AE0\u8282\u6807\u9898\uFF09\uFF01") & vbCrLf & _
           IIf(useStarMode, U("\u00B7 \u661F\u6807\u5426\u51B3\u9879\uFF1A") & starCnt & U(" \u6761 | "), "") & _
           U("\u9AD8\u98CE\u9669\uFF1A") & hiCnt & U(" \u6761 | \u4E2D\u98CE\u9669\uFF1A") & mdCnt & U(" \u6761 | \u8DE8\u90E8\u95E8\u534F\u529E\uFF1A") & crossCnt & U(" \u6761 | \u5386\u53F2\u5E93\u590D\u7528\uFF1A") & libHitCnt & U(" \u6761") & vbCrLf & _
           U("\u00B7 \u5DF2\u540C\u6B65\u751F\u6210\u300ARFQ\u8BC4\u5BA1\u770B\u677F\u300B\uFF1B\u590D\u6838\u4E3B/\u534F\u529E\u540E\uFF0C\u70B9\u3010RFQ\u62C6\u8868/\u56DE\u586B\u3011\u5373\u53EF\u6309\u90E8\u95E8\u6284\u9001\u5206\u53D1\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("RFQ \u667A\u80FD\u5206\u6D3E\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Sub BuildRFQDashboard( _
    ByVal wb As Workbook, ByVal srcWs As Worksheet, ByVal noCol As Long, ByVal reqCol As Long, _
    ByVal startRow As Long, ByVal lastRow As Long, ByVal colID As Long, _
    ByVal colPri As Long, ByVal colCo As Long, ByVal colRisk As Long, _
    ByVal seqNo As Long, ByVal chapCnt As Long, ByVal starCnt As Long, ByVal hiCnt As Long, _
    ByVal mdCnt As Long, ByVal crossCnt As Long, ByVal libHitCnt As Long, ByVal useStarMode As Boolean)
    
    Dim dbWs As Worksheet, depts As Variant, i As Long, r As Long, hiRow As Long
    Dim priAddr As String, coAddr As String, riskAddr As String, shtRef As String
    Dim rskVal As String, clauseLbl As String
    Dim chObj As ChartObject
    
    On Error Resume Next
    Application.DisplayAlerts = False
    wb.Worksheets(U("RFQ\u8BC4\u5BA1\u770B\u677F")).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    
    Set dbWs = wb.Worksheets.Add(After:=srcWs)
    dbWs.Name = U("RFQ\u8BC4\u5BA1\u770B\u677F")
    shtRef = "'" & Replace(srcWs.Name, "'", "''") & "'!"
    priAddr = shtRef & srcWs.Range(srcWs.Cells(startRow, colPri), srcWs.Cells(lastRow, colPri)).Address
    coAddr = shtRef & srcWs.Range(srcWs.Cells(startRow, colCo), srcWs.Cells(lastRow, colCo)).Address
    riskAddr = shtRef & srcWs.Range(srcWs.Cells(startRow, colRisk), srcWs.Cells(lastRow, colRisk)).Address
    
    dbWs.Range("A1:K1").Merge
    dbWs.Range("A1").Value = srcWs.Name & U(" \u2014 RFQ \u804C\u80FD\u5206\u5DE5\u4E0E\u7EA2\u7EBF\u98CE\u9669\u8BC4\u5BA1\u770B\u677F")
    With dbWs.Range("A1:K1")
        .Font.Name = FONT_MAIN: .Font.Size = 13: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = C_NAVY
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    dbWs.Rows(1).RowHeight = 28
    
    dbWs.Range("A2:K2").Merge
    dbWs.Range("A2").Value = U("\u6709\u6548\u6761\u6B3E\uFF1A") & seqNo & U(" \u6761\uFF08\u8DF3\u8FC7\u7AE0\u8282 ") & chapCnt & U(" \u884C\uFF09  |  ") & _
        IIf(useStarMode, U("\u661F\u6807\u5426\u51B3\uFF1A") & starCnt & U(" \u6761  |  "), "") & _
        U("\u9AD8\u98CE\u9669\uFF1A") & hiCnt & U(" \u6761  |  \u4E2D\u98CE\u9669\uFF1A") & mdCnt & U(" \u6761  |  \u534F\u529E\u4EA4\u53C9\uFF1A") & crossCnt & U(" \u6761  |  \u5E93\u590D\u7528\uFF1A") & libHitCnt & U(" \u6761")
    With dbWs.Range("A2:K2")
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Bold = True: .Font.Color = C_NAVY
        .Interior.Color = RGB(245, 245, 247): .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
    End With
    dbWs.Rows(2).RowHeight = 22
    
    ' (A:E)13
    dbWs.Range("A4:E4").Value = Array(U("\u804C\u80FD\u90E8\u95E8"), U("\u4E3B\u8D23\u6761\u6570"), U("\u534F\u529E\u6761\u6570"), U("\u661F\u6807\u5426\u51B3"), U("\u4E3B\u8D23\u9AD8\u98CE\u9669"))
    With dbWs.Range("A4:E4")
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(72, 72, 74)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    depts = Split(RFQ_DEPT_LIST, ",")
    For i = 0 To UBound(depts)
        r = 5 + i
        dbWs.Cells(r, 1).Value = CStr(depts(i))
        dbWs.Cells(r, 2).Formula = "=COUNTIF(" & priAddr & ",A" & r & ")"
        dbWs.Cells(r, 3).Formula = "=COUNTIF(" & coAddr & ",""*""&A" & r & "&""*"")"
        dbWs.Cells(r, 4).Formula = "=COUNTIFS(" & priAddr & ",A" & r & "," & riskAddr & U(",""\u661F\u6807\u5426\u51B3\u9879"")")
        dbWs.Cells(r, 5).Formula = "=COUNTIFS(" & priAddr & ",A" & r & "," & riskAddr & U(",""\u9AD8\u98CE\u9669"")")
    Next i
    dbWs.Cells(18, 1).Value = U("\u5408\u8BA1")
    dbWs.Cells(18, 2).Formula = "=SUM(B5:B17)"
    dbWs.Cells(18, 3).Formula = "=SUM(C5:C17)"
    dbWs.Cells(18, 4).Formula = "=SUM(D5:D17)"
    dbWs.Cells(18, 5).Formula = "=SUM(E5:E17)"
    dbWs.Calculate
    With dbWs.Range("A5:E18")
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ApplyAppleExcelBorders dbWs.Range("A5:E18")
    dbWs.Range("A18:E18").Font.Bold = True: dbWs.Range("A18:E18").Interior.Color = RGB(245, 245, 247)
    If Not useStarMode Then dbWs.Columns("D").Hidden = True
    
    ' (G:K) &
    dbWs.Range("G4:K4").Value = Array(U("\u6761\u6B3E/ID"), U("\u98CE\u9669\u7EA7\u522B"), U("\u4E3B\u8D23\u90E8\u95E8"), U("\u534F\u529E\u90E8\u95E8"), U("\u539F\u59CB\u9700\u6C42\u6458\u8981"))
    With dbWs.Range("G4:K4")
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(255, 59, 48)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    hiRow = 5
    ' ---
    For r = startRow To lastRow
        rskVal = CStr(srcWs.Cells(r, colRisk).Value)
        If rskVal = U("\u661F\u6807\u5426\u51B3\u9879") Then
            clauseLbl = CStr(srcWs.Cells(r, colID).Value)
            If noCol > 0 Then
                If Not IsError(srcWs.Cells(r, noCol).Value) Then
                    If Len(Trim(CStr(srcWs.Cells(r, noCol).Value))) > 0 Then clauseLbl = Trim(CStr(srcWs.Cells(r, noCol).Value)) & " / " & clauseLbl
                End If
            End If
            dbWs.Cells(hiRow, 7).Value = clauseLbl
            dbWs.Cells(hiRow, 8).Value = rskVal
            dbWs.Cells(hiRow, 8).Interior.Color = RGB(255, 59, 48): dbWs.Cells(hiRow, 8).Font.Color = RGB(255, 255, 255): dbWs.Cells(hiRow, 8).Font.Bold = True
            dbWs.Cells(hiRow, 9).Value = srcWs.Cells(r, colPri).Value
            dbWs.Cells(hiRow, 10).Value = srcWs.Cells(r, colCo).Value
            dbWs.Cells(hiRow, 11).Value = Left(CStr(srcWs.Cells(r, reqCol).Value), 75)
            hiRow = hiRow + 1
        End If
    Next r
    For r = startRow To lastRow
        rskVal = CStr(srcWs.Cells(r, colRisk).Value)
        If rskVal = U("\u9AD8\u98CE\u9669") Then
            clauseLbl = CStr(srcWs.Cells(r, colID).Value)
            If noCol > 0 Then
                If Not IsError(srcWs.Cells(r, noCol).Value) Then
                    If Len(Trim(CStr(srcWs.Cells(r, noCol).Value))) > 0 Then clauseLbl = Trim(CStr(srcWs.Cells(r, noCol).Value)) & " / " & clauseLbl
                End If
            End If
            dbWs.Cells(hiRow, 7).Value = clauseLbl
            dbWs.Cells(hiRow, 8).Value = rskVal
            dbWs.Cells(hiRow, 8).Interior.Color = RGB(255, 238, 237): dbWs.Cells(hiRow, 8).Font.Color = RGB(215, 0, 21): dbWs.Cells(hiRow, 8).Font.Bold = True
            dbWs.Cells(hiRow, 9).Value = srcWs.Cells(r, colPri).Value
            dbWs.Cells(hiRow, 10).Value = srcWs.Cells(r, colCo).Value
            dbWs.Cells(hiRow, 11).Value = Left(CStr(srcWs.Cells(r, reqCol).Value), 75)
            hiRow = hiRow + 1
        End If
    Next r
    If hiRow = 5 Then
        dbWs.Range("G5:K5").Merge
        dbWs.Range("G5").Value = U("\u5F53\u524D\u672A\u89E6\u53D1\u661F\u6807\u5426\u51B3\u9879\u6216\u9AD8\u98CE\u9669\u7EA2\u7EBF\u6761\u6B3E\u3002")
        dbWs.Range("G5").Font.Color = RGB(36, 138, 61): dbWs.Range("G5").HorizontalAlignment = xlCenter
        hiRow = 6
    End If
    With dbWs.Range("G5:K" & (hiRow - 1))
        .Font.Name = FONT_MAIN: .Font.Size = 9: .VerticalAlignment = xlCenter
    End With
    ApplyAppleExcelBorders dbWs.Range("G5:K" & (hiRow - 1))
    dbWs.Range("G5:J" & (hiRow - 1)).HorizontalAlignment = xlCenter
    
    Dim nextIndRow As Long
    AppendRFQKeyIndicators srcWs, dbWs, noCol, reqCol, startRow, lastRow, colID, IIf(hiRow > 19, hiRow + 1, 20), nextIndRow
    DFM_AutoFitSheet dbWs
    dbWs.Columns("F").ColumnWidth = 2.5
    
    ' vs
    On Error Resume Next
    Set chObj = dbWs.ChartObjects.Add( _
        Left:=dbWs.Columns("A").Left, _
        Top:=dbWs.Rows(nextIndRow).Top, _
        Width:=dbWs.Range("A1:K1").Width, _
        Height:=240)
    With chObj.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=dbWs.Range("A4:C17"), PlotBy:=xlColumns
        .HasTitle = True
        .ChartTitle.Text = U("\u5404\u804C\u80FD\u90E8\u95E8 RFQ \u4E3B\u8D23 / \u534F\u529E\u4EFB\u52A1\u91CF\u5206\u5E03")
        .ChartTitle.Font.Name = FONT_MAIN: .ChartTitle.Font.Size = 11: .ChartTitle.Font.Bold = True
        .Legend.Position = xlLegendPositionBottom
        .ChartArea.Format.Line.Visible = msoFalse
        .PlotArea.Format.Line.Visible = msoFalse
        If .SeriesCollection.Count >= 1 Then .SeriesCollection(1).Format.Fill.ForeColor.RGB = RGB(0, 113, 227)
        If .SeriesCollection.Count >= 2 Then .SeriesCollection(2).Format.Fill.ForeColor.RGB = RGB(255, 149, 0)
    End With
    On Error GoTo 0
End Sub

Public Sub Excel_RFQSplitOrWriteBack()
    Dim modeStr As String, modeVal As Long
    modeStr = InputBox(U("\u8BF7\u9009\u62E9 RFQ \u534F\u540C\u52A8\u4F5C\uFF1A") & vbCrLf & _
                       U("  1 = \u6309\u300C\u4E3B\u8D23 + \u534F\u529E\u300D\u62C6\u8868\u5206\u53D1\uFF08\u81EA\u52A8\u8DF3\u8FC7\u7AE0\u8282\u884C\uFF0C\u4EA4\u53C9\u9700\u6C42\u6284\u9001\u4E24\u90E8\u95E8\uFF09") & vbCrLf & _
                       U("  2 = \u6309 RFQ_ID \u4E00\u952E\u7CBE\u51C6\u56DE\u586B\u4E3B\u8868\uFF08\u7CBE\u51C6\u540C\u6B65\u300C\u54CD\u5E94\u7ED3\u8BBA\u300D\u4E0E\u300C\u8D23\u4EFB\u4EBA\u5458\u300D\uFF09"), _
                       U("DFM \u5DE5\u5177\u7BB1 - RFQ \u62C6\u8868 / \u56DE\u586B\u534F\u540C"), "1")
    If StrPtr(modeStr) = 0 Then Exit Sub
    modeVal = Val(Trim(modeStr))
    If modeVal = 1 Then
        ExecuteRFQSplitByDept
    ElseIf modeVal = 2 Then
        ExecuteRFQWriteBackByID
    End If
End Sub

Private Sub ExecuteRFQSplitByDept()
    Dim wb As Workbook, srcWs As Worksheet, dstWs As Worksheet
    Dim hdrRow As Long, colID As Long, colPri As Long, colCo As Long, colOwner As Long
    Dim lastRow As Long, lastCol As Long, r As Long, dIdx As Long
    Dim depts As Variant, curDept As String, shtName As String
    Dim isPri As Boolean, isCo As Boolean, outR As Long, createdCnt As Long
    
    On Error GoTo ErrHandler
    Set wb = ActiveWorkbook
    Set srcWs = ActiveSheet
    hdrRow = FindRFQHeaderRow(srcWs, colID)
    If hdrRow = 0 Then
        MsgBox U("\u5F53\u524D\u5DE5\u4F5C\u8868\u672A\u68C0\u6D4B\u5230\u300CRFQ_ID\u300D\u5217\uFF0C\u8BF7\u5148\u5728\u5BA2\u6237 RFQ \u4E3B\u8868\u4E0A\u8FD0\u884C\u3010RFQ\u667A\u80FD\u5206\u6D3E\u3011\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    colPri = colID + 1: colCo = colID + 2: colOwner = colID + 5
    lastRow = srcWs.Cells(srcWs.Rows.Count, colID).End(xlUp).Row
    lastCol = colOwner
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    depts = Split(RFQ_DEPT_LIST, ",")
    createdCnt = 0
    For dIdx = LBound(depts) To UBound(depts)
        curDept = CStr(depts(dIdx))
        shtName = "RFQ_" & curDept
        On Error Resume Next
        wb.Worksheets(shtName).Delete
        On Error GoTo ErrHandler
        
        outR = 0
        For r = hdrRow + 1 To lastRow
            ' RFQ_ID
            If Len(Trim(CStr(srcWs.Cells(r, colID).Value))) > 0 Then
                isPri = (Trim(CStr(srcWs.Cells(r, colPri).Value)) = curDept)
                isCo = (InStr(1, Trim(CStr(srcWs.Cells(r, colCo).Value)), curDept, vbTextCompare) > 0)
                If isPri Or isCo Then
                    If outR = 0 Then
                        Set dstWs = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
                        dstWs.Name = shtName
                        dstWs.Cells(1, 1).Value = U("\u672C\u90E8\u95E8\u89D2\u8272")
                        dstWs.Range(dstWs.Cells(1, 2), dstWs.Cells(1, lastCol + 1)).Value = _
                            srcWs.Range(srcWs.Cells(hdrRow, 1), srcWs.Cells(hdrRow, lastCol)).Value
                        With dstWs.Range(dstWs.Cells(1, 1), dstWs.Cells(1, lastCol + 1))
                            .Font.Name = FONT_MAIN: .Font.Size = 10: .Font.Bold = True
                            .Font.Color = RGB(255, 255, 255): .Interior.Color = C_NAVY
                            .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
                        End With
                        outR = 2
                        createdCnt = createdCnt + 1
                    End If
                    dstWs.Cells(outR, 1).Value = IIf(isPri, U("\u4E3B\u8D23"), U("\u534F\u529E(\u6284\u9001)"))
                    If isPri Then
                        dstWs.Cells(outR, 1).Interior.Color = RGB(240, 247, 255): dstWs.Cells(outR, 1).Font.Bold = True
                    Else
                        dstWs.Cells(outR, 1).Interior.Color = RGB(255, 246, 232)
                    End If
                    dstWs.Range(dstWs.Cells(outR, 2), dstWs.Cells(outR, lastCol + 1)).Value = _
                        srcWs.Range(srcWs.Cells(r, 1), srcWs.Cells(r, lastCol)).Value
                    outR = outR + 1
                End If
            End If
        Next r
        If outR > 1 Then
            With dstWs.Range(dstWs.Cells(1, 1), dstWs.Cells(outR - 1, lastCol + 1))
                .Font.Name = FONT_MAIN: .Font.Size = 9.5: .VerticalAlignment = xlCenter
            End With
            ApplyAppleExcelBorders dstWs.Range(dstWs.Cells(1, 1), dstWs.Cells(outR - 1, lastCol + 1))
            DFM_AutoFitSheet dstWs
        End If
    Next dIdx
    
    srcWs.Activate
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox U("\u5DF2\u6309\u300C\u4E3B\u8D23 + \u534F\u529E\u6284\u9001\u300D\u62C6\u5206\u51FA ") & createdCnt & U(" \u5F20\u90E8\u95E8\u8BC4\u5BA1\u8868\uFF08RFQ_xxx\uFF0C\u5DF2\u81EA\u52A8\u8FC7\u6EE4\u7AE0\u8282\u884C\uFF09\uFF01") & vbCrLf & _
           U("\u00B7 \u5404\u90E8\u95E8\u586B\u5B8C\u300C\u54CD\u5E94\u7ED3\u8BBA\u300D\u4E0E\u300C\u8D23\u4EFB\u4EBA\u5458\u300D\u540E\uFF0C\u56DE\u5230\u672C\u4E3B\u8868\u70B9\u3010RFQ\u62C6\u8868/\u56DE\u586B\u3011\u9009 2 \u5373\u53EF\u7CBE\u51C6\u539F\u4F4D\u56DE\u586B\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrHandler:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox U("RFQ \u62C6\u8868\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Sub ExecuteRFQWriteBackByID()
    Dim wb As Workbook, mainWs As Worksheet, subWs As Worksheet
    Dim hdrRow As Long, colID As Long, colDec As Long, colOwner As Long
    Dim lastRow As Long, r As Long, sr As Long, subLast As Long
    Dim sColID As Long, sColDec As Long, sColOwner As Long
    Dim roleStr As String, idVal As String, decVal As String, ownVal As String
    Dim deptTag As String, oldOwn As String, updCnt As Long
    
    On Error GoTo ErrHandler
    Set wb = ActiveWorkbook
    Set mainWs = ActiveSheet
    hdrRow = FindRFQHeaderRow(mainWs, colID)
    If hdrRow = 0 Then
        MsgBox U("\u8BF7\u5148\u5207\u6362\u5230\u5305\u542B\u300CRFQ_ID\u300D\u5217\u7684 RFQ \u4E3B\u8868\u540E\u518D\u6267\u884C\u56DE\u586B\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    colDec = colID + 4: colOwner = colID + 5
    lastRow = mainWs.Cells(mainWs.Rows.Count, colID).End(xlUp).Row
    
    SaveUndoSnapshot mainWs, U("RFQ\u6309ID\u7CBE\u51C6\u56DE\u586B")
    Application.ScreenUpdating = False
    updCnt = 0
    
    For Each subWs In wb.Worksheets
        If Left(subWs.Name, 4) = "RFQ_" And subWs.Visible = xlSheetVisible Then
            deptTag = Mid(subWs.Name, 5)
            sColID = FindColByHeader(subWs, 1, "RFQ_ID")
            sColDec = FindColByHeader(subWs, 1, U("\u54CD\u5E94\u7ED3\u8BBA"))
            sColOwner = FindColByHeader(subWs, 1, U("\u8D23\u4EFB\u4EBA\u5458"))
            If sColID > 0 And sColDec > 0 And sColOwner > 0 Then
                subLast = subWs.Cells(subWs.Rows.Count, sColID).End(xlUp).Row
                For sr = 2 To subLast
                    idVal = Trim(CStr(subWs.Cells(sr, sColID).Value))
                    decVal = Trim(CStr(subWs.Cells(sr, sColDec).Value))
                    ownVal = Trim(CStr(subWs.Cells(sr, sColOwner).Value))
                    roleStr = Trim(CStr(subWs.Cells(sr, 1).Value))
                    If Len(idVal) > 0 And (Len(decVal) > 0 Or Len(ownVal) > 0) Then
                        For r = hdrRow + 1 To lastRow
                            If Trim(CStr(mainWs.Cells(r, colID).Value)) = idVal Then
                                If roleStr = U("\u4E3B\u8D23") Or Len(Trim(CStr(mainWs.Cells(r, colDec).Value))) = 0 Then
                                    If Len(decVal) > 0 Then mainWs.Cells(r, colDec).Value = decVal
                                End If
                                If Len(ownVal) > 0 Then
                                    oldOwn = Trim(CStr(mainWs.Cells(r, colOwner).Value))
                                    If roleStr = U("\u4E3B\u8D23") Then
                                        If InStr(1, oldOwn, ownVal, vbTextCompare) = 0 Then
                                            mainWs.Cells(r, colOwner).Value = IIf(Len(oldOwn) > 0, ownVal & " / " & oldOwn, ownVal)
                                        End If
                                    Else
                                        If InStr(1, oldOwn, ownVal, vbTextCompare) = 0 Then
                                            mainWs.Cells(r, colOwner).Value = IIf(Len(oldOwn) > 0, oldOwn & " / " & ownVal & "(" & deptTag & ")", ownVal & "(" & deptTag & ")")
                                        End If
                                    End If
                                End If
                                updCnt = updCnt + 1
                                Exit For
                            End If
                        Next r
                    End If
                Next sr
            End If
        End If
    Next subWs
    
    DFM_AutoFitSheet mainWs
    Application.ScreenUpdating = True
    RegisterUndoAction
    MsgBox U("RFQ \u7CBE\u51C6\u56DE\u586B\u5B8C\u6210\uFF01\u5171\u6309 RFQ_ID \u540C\u6B65\u66F4\u65B0 ") & updCnt & U(" \u6761\u300C\u54CD\u5E94\u7ED3\u8BBA / \u8D23\u4EFB\u4EBA\u5458\u300D\uFF08\u652F\u6301 Ctrl+Z \u64A4\u9500\uFF09\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("RFQ \u56DE\u586B\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_RFQSaveToLibrary()
    Dim wb As Workbook, srcWs As Worksheet, libWs As Worksheet
    Dim hdrRow As Long, colID As Long, colPri As Long, colCo As Long, colDec As Long, colOwner As Long
    Dim reqCol As Long, lastRow As Long, libLast As Long, r As Long, lr As Long
    Dim reqTxt As String, priVal As String, coVal As String, decVal As String, ownVal As String
    Dim foundRow As Long, addCnt As Long, updCnt As Long
    
    On Error GoTo ErrHandler
    Set wb = ActiveWorkbook
    Set srcWs = ActiveSheet
    hdrRow = FindRFQHeaderRow(srcWs, colID)
    If hdrRow = 0 Then
        MsgBox U("\u8BF7\u5148\u5728\u5DF2\u8FD0\u884C\u8FC7\u3010RFQ\u667A\u80FD\u5206\u6D3E\u3011\u7684 RFQ \u4E3B\u8868\u4E0A\u70B9\u51FB\u672C\u6309\u94AE\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    reqCol = IIf(ActiveCell.Column < colID, ActiveCell.Column, IIf(colID > 1, colID - 1, 1))
    colPri = colID + 1: colCo = colID + 2: colDec = colID + 4: colOwner = colID + 5
    lastRow = srcWs.Cells(srcWs.Rows.Count, colID).End(xlUp).Row
    
    Application.ScreenUpdating = False
    On Error Resume Next
    Set libWs = wb.Worksheets(U("RFQ\u6807\u51C6\u5E94\u7B54\u5E93"))
    On Error GoTo ErrHandler
    If libWs Is Nothing Then
        Set libWs = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        libWs.Name = U("RFQ\u6807\u51C6\u5E94\u7B54\u5E93")
        libWs.Range("A1:F1").Value = Array(U("\u9700\u6C42\u6761\u6B3E\u7279\u5F81"), U("\u4E3B\u8D23\u90E8\u95E8"), U("\u534F\u529E\u90E8\u95E8"), U("\u6807\u51C6\u54CD\u5E94\u7ED3\u8BBA"), U("\u5386\u53F2\u8D23\u4EFB\u4EBA\u5458"), U("\u6C89\u6DC0\u65E5\u671F"))
        With libWs.Range("A1:F1")
            .Font.Name = FONT_MAIN: .Font.Size = 10: .Font.Bold = True
            .Font.Color = RGB(255, 255, 255): .Interior.Color = C_NAVY
            .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        End With
    End If
    
    libLast = libWs.Cells(libWs.Rows.Count, 1).End(xlUp).Row
    addCnt = 0: updCnt = 0
    For r = hdrRow + 1 To lastRow
        If Len(Trim(CStr(srcWs.Cells(r, colID).Value))) > 0 Then
            reqTxt = Left(Trim(CStr(srcWs.Cells(r, reqCol).Value)), 120)
            priVal = Trim(CStr(srcWs.Cells(r, colPri).Value))
            coVal = Trim(CStr(srcWs.Cells(r, colCo).Value))
            decVal = Trim(CStr(srcWs.Cells(r, colDec).Value))
            ownVal = Trim(CStr(srcWs.Cells(r, colOwner).Value))
            If Len(reqTxt) >= 4 And Len(priVal) > 0 And (Len(decVal) > 0 Or Len(ownVal) > 0) Then
                foundRow = 0
                For lr = 2 To libLast
                    If Trim(CStr(libWs.Cells(lr, 1).Value)) = reqTxt Then
                        foundRow = lr: Exit For
                    End If
                Next lr
                If foundRow > 0 Then
                    libWs.Cells(foundRow, 2).Value = priVal: libWs.Cells(foundRow, 3).Value = coVal
                    libWs.Cells(foundRow, 4).Value = decVal: libWs.Cells(foundRow, 5).Value = ownVal
                    libWs.Cells(foundRow, 6).Value = Format(Date, "yyyy/m/d")
                    updCnt = updCnt + 1
                Else
                    libLast = libLast + 1
                    libWs.Cells(libLast, 1).Value = reqTxt
                    libWs.Cells(libLast, 2).Value = priVal: libWs.Cells(libLast, 3).Value = coVal
                    libWs.Cells(libLast, 4).Value = decVal: libWs.Cells(libLast, 5).Value = ownVal
                    libWs.Cells(libLast, 6).Value = Format(Date, "yyyy/m/d")
                    addCnt = addCnt + 1
                End If
            End If
        End If
    Next r
    
    DFM_AutoFitSheet libWs
    Application.ScreenUpdating = True
    MsgBox U("\u5DF2\u5C06\u5DF2\u8BC4\u5BA1\u6761\u76EE\u6C89\u6DC0\u5230\u672C\u5730\u300ARFQ\u6807\u51C6\u5E94\u7B54\u5E93\u300B\uFF01") & vbCrLf & _
           U("\u00B7 \u65B0\u589E ") & addCnt & U(" \u6761\uFF0C\u66F4\u65B0 ") & updCnt & U(" \u6761\uFF08\u5171 ") & (libLast - 1) & U(" \u6761\u672C\u5730\u7ECF\u9A8C\uFF09") & vbCrLf & _
           U("\u00B7 \u4E0B\u6B21\u6536\u5230\u65B0\u5BA2\u6237 RFQ \u70B9\u3010RFQ\u667A\u80FD\u5206\u6D3E\u3011\u65F6\u5C06\u81EA\u52A8\u4F18\u5148\u590D\u7528\u4E3B\u8D23\u3001\u7ED3\u8BBA\u4E0E\u5386\u53F2\u8D23\u4EFB\u4EBA\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u6C89\u6DC0 RFQ \u6807\u51C6\u5E93\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Function MatchRFQLibrary( _
    ByVal libWs As Worksheet, ByVal reqTxt As String, _
    ByRef outPri As String, ByRef outCo As String, ByRef outDec As String, ByRef outOwner As String) As Boolean
    Dim lastR As Long, r As Long, libTxt As String
    MatchRFQLibrary = False
    lastR = libWs.Cells(libWs.Rows.Count, 1).End(xlUp).Row
    If lastR < 2 Then Exit Function
    For r = 2 To lastR
        libTxt = Trim(CStr(libWs.Cells(r, 1).Value))
        If Len(libTxt) >= 4 Then
            If StrComp(reqTxt, libTxt, vbTextCompare) = 0 Or _
               InStr(1, reqTxt, libTxt, vbTextCompare) > 0 Or _
               (Len(reqTxt) >= 6 And InStr(1, libTxt, reqTxt, vbTextCompare) > 0) Then
                outPri = Trim(CStr(libWs.Cells(r, 2).Value))
                outCo = Trim(CStr(libWs.Cells(r, 3).Value))
                outDec = Trim(CStr(libWs.Cells(r, 4).Value))
                outOwner = Trim(CStr(libWs.Cells(r, 5).Value))
                MatchRFQLibrary = True
                Exit Function
            End If
        End If
    Next r
End Function

Private Function FindColByHeader(ByVal ws As Worksheet, ByVal hdrRow As Long, ByVal hdrName As String) As Long
    Dim lastC As Long, c As Long
    FindColByHeader = 0
    If hdrRow < 1 Then Exit Function
    lastC = ws.Cells(hdrRow, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastC
        If Trim(CStr(ws.Cells(hdrRow, c).Value)) = hdrName Then
            FindColByHeader = c: Exit Function
        End If
    Next c
End Function

Private Function FindRFQHeaderRow(ByVal ws As Worksheet, ByRef outColID As Long) As Long
    Dim r As Long, c As Long
    FindRFQHeaderRow = 0: outColID = 0
    For r = 1 To 10
        c = FindColByHeader(ws, r, "RFQ_ID")
        If c > 0 Then
            FindRFQHeaderRow = r: outColID = c: Exit Function
        End If
    Next r
End Function

Public Sub Excel_InsertTodayDate()
    Dim c As Range
    Dim curFmt As String, nextFmt As String
    
    On Error GoTo ErrHandler
    If Not TypeOf Selection Is Range Then Exit Sub
    
    ' m/d -> yyyy/m/d -> yyyy-mm-dd
    If Selection.Cells.CountLarge = 1 And IsDate(ActiveCell.Value) Then
        If CLng(CDate(ActiveCell.Value)) = CLng(Date) Then
            curFmt = ActiveCell.NumberFormat
            If curFmt = "m/d" Then
                nextFmt = "yyyy/m/d"
            ElseIf curFmt = "yyyy/m/d" Then
                nextFmt = "yyyy-mm-dd"
            Else
                nextFmt = "m/d"
            End If
            ActiveCell.NumberFormat = nextFmt
            Exit Sub
        End If
    End If
    
    SaveUndoSnapshot ActiveSheet, U("\u5F53\u524D\u65E5\u671F")
    Application.ScreenUpdating = False
    For Each c In Selection.Cells
        c.Value = Date
        c.NumberFormat = "m/d"
        c.HorizontalAlignment = xlCenter
        c.VerticalAlignment = xlCenter
    Next c
    Application.ScreenUpdating = True
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u63D2\u5165\u5F53\u524D\u65E5\u671F\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_GenerateScheduleTimeline()
    Dim ws As Worksheet
    Dim startCell As Range, dateRng As Range, wkRng As Range
    Dim startStr As String, endStr As String, optStr As String
    Dim dStart As Date, dEnd As Date
    Dim totalDays As Long, i As Long
    Dim r0 As Long, c0 As Long
    Dim isVertical As Boolean, withWeekday As Boolean, dateFmt As String
    Dim prevAddr As String, curDateAddr As String
    Dim fc As FormatCondition
    
    On Error GoTo ErrHandler
    Set ws = ActiveSheet
    Set startCell = ActiveCell
    r0 = startCell.Row
    c0 = startCell.Column
    
    ' 1.
    If IsDate(startCell.Value) Then
        startStr = Format(CDate(startCell.Value), "yyyy/m/d")
    Else
        startStr = Format(Date, "yyyy/m/d")
    End If
    startStr = InputBox(U("\u8BF7\u8F93\u5165\u65E5\u7A0B\u3010\u5F00\u59CB\u65E5\u671F\u3011\uFF08\u5982 2026/12/12 \u6216 12/12\uFF09\uFF1A") & vbCrLf & _
                        U("\u63D0\u793A\uFF1A\u751F\u6210\u540E\u4FEE\u6539\u9996\u683C\u65E5\u671F\uFF0C\u540E\u7EED\u5168\u90E8\u65E5\u671F\u4E0E\u661F\u671F\u5747\u81EA\u52A8\u8054\u52A8\u53D8\u5316\uFF01"), _
                        U("DFM \u65E5\u7A0B\u65F6\u95F4\u8F74 - \u7B2C1\u6B65\uFF1A\u5F00\u59CB\u65E5\u671F"), startStr)
    startStr = Trim(startStr)
    If startStr = "" Then Exit Sub
    If Not IsDate(startStr) Then
        MsgBox U("\u5F00\u59CB\u65E5\u671F\u683C\u5F0F\u65E0\u6CD5\u8BC6\u522B\uFF0C\u8BF7\u8F93\u5165\u5982 2026/12/12 \u6216 12/12\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    dStart = CDate(startStr)
    
    ' 2.
    endStr = InputBox(U("\u8BF7\u8F93\u5165\u3010\u7ED3\u675F\u65E5\u671F\u3011\uFF08\u5982 2027/1/5\uFF09\u6216\u76F4\u63A5\u8F93\u5165\u3010\u6301\u7EED\u5929\u6570\u3011\uFF08\u5982 30\uFF09\uFF1A"), _
                      U("DFM \u65E5\u7A0B\u65F6\u95F4\u8F74 - \u7B2C2\u6B65\uFF1A\u7ED3\u675F\u65E5\u671F/\u5929\u6570"), Format(dStart + 29, "yyyy/m/d"))
    endStr = Trim(endStr)
    If endStr = "" Then Exit Sub
    If IsNumeric(endStr) Then
        totalDays = CLng(Val(endStr))
        If totalDays < 1 Then totalDays = 1
        dEnd = dStart + totalDays - 1
    ElseIf IsDate(endStr) Then
        dEnd = CDate(endStr)
        If dEnd < dStart Then
            MsgBox U("\u7ED3\u675F\u65E5\u671F\u4E0D\u80FD\u65E9\u4E8E\u5F00\u59CB\u65E5\u671F\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
            Exit Sub
        End If
        totalDays = CLng(dEnd - dStart) + 1
    Else
        MsgBox U("\u7ED3\u675F\u65E5\u671F\u6216\u5929\u6570\u683C\u5F0F\u65E0\u6548\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    If totalDays > 730 Then
        MsgBox U("\u5355\u6B21\u6700\u591A\u751F\u6210 730 \u5929\uFF082\u5E74\uFF09\uFF0C\u8BF7\u7F29\u77ED\u8DE8\u5EA6\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    ' 3.
    optStr = InputBox( _
        U("\u8BF7\u9009\u62E9\u65F6\u95F4\u8F74\u65B9\u5411\u4E0E\u661F\u671F\uFF08\u8F93\u5165\u6570\u5B57 1~4\uFF09\uFF1A") & vbCrLf & _
        U("  1 = \u3010\u6A2A\u5411\u5411\u53F3\u3011\u65E5\u671F m/d + \u4E0B\u65B9\u5355\u5B57\u661F\u671F\uFF08\u4E00~\u65E5\uFF09") & vbCrLf & _
        U("  2 = \u3010\u7EB5\u5411\u5411\u4E0B\u3011\u65E5\u671F m/d + \u53F3\u4FA7\u5355\u5B57\u661F\u671F\uFF08\u4E00~\u65E5\uFF09") & vbCrLf & _
        U("  3 = \u3010\u6A2A\u5411\u5411\u53F3\u3011\u4EC5\u65E5\u671F m/d\uFF08\u4E0D\u5E26\u661F\u671F\uFF09") & vbCrLf & _
        U("  4 = \u3010\u7EB5\u5411\u5411\u4E0B\u3011\u4EC5\u65E5\u671F m/d\uFF08\u4E0D\u5E26\u661F\u671F\uFF09"), _
        U("DFM \u65E5\u7A0B\u65F6\u95F4\u8F74 - \u7B2C3\u6B65\uFF1A\u65B9\u5411\u9009\u62E9"), "1")
    optStr = Trim(optStr)
    If optStr = "" Then Exit Sub
    
    isVertical = (optStr = "2" Or optStr = "4")
    withWeekday = (optStr = "1" Or optStr = "2")
    dateFmt = "m/d"
    
    SaveUndoSnapshot ActiveSheet, U("\u65E5\u7A0B\u65F6\u95F4\u8F74")
    Application.ScreenUpdating = False
    
    ' 4. = + 1 = MID("", WEEKDAY(,1), 1)
    If Not isVertical Then
        ' ---
        ws.Cells(r0, c0).Value = dStart
        ws.Cells(r0, c0).NumberFormat = dateFmt
        For i = 1 To totalDays - 1
            prevAddr = ws.Cells(r0, c0 + i - 1).Address(False, False)
            ws.Cells(r0, c0 + i).Formula = "=" & prevAddr & "+1"
            ws.Cells(r0, c0 + i).NumberFormat = dateFmt
        Next i
        Set dateRng = ws.Range(ws.Cells(r0, c0), ws.Cells(r0, c0 + totalDays - 1))
        With dateRng
            .Font.Name = FONT_MAIN
            .Font.Size = 9
            .Font.Bold = True
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Interior.Color = RGB(224, 236, 250)
            If optStr = "1" Then
                .Orientation = -90
                .ColumnWidth = 3.8
                ws.Rows(r0).RowHeight = 42
            Else
                .Orientation = 0
                .ColumnWidth = 6.2
                ws.Rows(r0).RowHeight = 22
            End If
            .Borders.LineStyle = xlContinuous
            .Borders.Weight = xlThin
            .Borders.Color = C_BORDER_LT
        End With
        
        If withWeekday Then
            For i = 0 To totalDays - 1
                curDateAddr = ws.Cells(r0, c0 + i).Address(False, False)
                ws.Cells(r0 + 1, c0 + i).Formula = U("=MID(""\u65E5\u4E00\u4E8C\u4E09\u56DB\u4E94\u516D"",WEEKDAY(") & curDateAddr & ",1),1)"
            Next i
            Set wkRng = ws.Range(ws.Cells(r0 + 1, c0), ws.Cells(r0 + 1, c0 + totalDays - 1))
            With wkRng
                .Font.Name = FONT_MAIN
                .Font.Size = 9
                .Font.Bold = True
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlCenter
                .Borders.LineStyle = xlContinuous
                .Borders.Weight = xlThin
                .Borders.Color = C_BORDER_LT
                ws.Rows(r0 + 1).RowHeight = 20
            End With
            ' /
            wkRng.FormatConditions.Delete
            wkRng.Select
            Set fc = wkRng.FormatConditions.Add(Type:=xlExpression, Formula1:="=OR(" & ws.Cells(r0 + 1, c0).Address(False, False) & U("=""\u516D"",") & ws.Cells(r0 + 1, c0).Address(False, False) & U("=""\u65E5"")"))
            fc.Interior.Color = C_WEEKEND_BG
            fc.Font.Color = RGB(255, 59, 48)
        End If
    Else
        ' ---
        ws.Cells(r0, c0).Value = dStart
        ws.Cells(r0, c0).NumberFormat = dateFmt
        For i = 1 To totalDays - 1
            prevAddr = ws.Cells(r0 + i - 1, c0).Address(False, False)
            ws.Cells(r0 + i, c0).Formula = "=" & prevAddr & "+1"
            ws.Cells(r0 + i, c0).NumberFormat = dateFmt
        Next i
        Set dateRng = ws.Range(ws.Cells(r0, c0), ws.Cells(r0 + totalDays - 1, c0))
        With dateRng
            .Font.Name = FONT_MAIN
            .Font.Size = 9
            .Font.Bold = True
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Interior.Color = RGB(224, 236, 250)
            .Borders.LineStyle = xlContinuous
            .Borders.Weight = xlThin
            .Borders.Color = C_BORDER_LT
        End With
        If withWeekday Then
            For i = 0 To totalDays - 1
                curDateAddr = ws.Cells(r0 + i, c0).Address(False, False)
                ws.Cells(r0 + i, c0 + 1).Formula = U("=MID(""\u65E5\u4E00\u4E8C\u4E09\u56DB\u4E94\u516D"",WEEKDAY(") & curDateAddr & ",1),1)"
            Next i
            Set wkRng = ws.Range(ws.Cells(r0, c0 + 1), ws.Cells(r0 + totalDays - 1, c0 + 1))
            With wkRng
                .Font.Name = FONT_MAIN
                .Font.Size = 9
                .Font.Bold = True
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlCenter
                .Borders.LineStyle = xlContinuous
                .Borders.Weight = xlThin
                .Borders.Color = C_BORDER_LT
            End With
            wkRng.FormatConditions.Delete
            wkRng.Select
            Set fc = wkRng.FormatConditions.Add(Type:=xlExpression, Formula1:="=OR(" & ws.Cells(r0, c0 + 1).Address(False, False) & U("=""\u516D"",") & ws.Cells(r0, c0 + 1).Address(False, False) & U("=""\u65E5"")"))
            fc.Interior.Color = C_WEEKEND_BG
            fc.Font.Color = RGB(255, 59, 48)
        End If
    End If
    
    startCell.Select
    Application.ScreenUpdating = True
    MsgBox U("\u65E5\u7A0B\u65F6\u95F4\u8F74\u5DF2\u751F\u6210\uFF01\uFF08") & Format(dStart, "yyyy/m/d") & U(" \u81F3 ") & Format(dEnd, "yyyy/m/d") & U("\uFF0C\u5171 ") & totalDays & U(" \u5929\uFF09") & vbCrLf & _
           U("\u540E\u7EED\u53EA\u9700\u4FEE\u6539\u9996\u683C ") & startCell.Address(False, False) & U(" \u7684\u65E5\u671F\uFF0C\u6240\u6709\u65E5\u671F\u3001\u661F\u671F\u4E0E\u5468\u672B\u9AD8\u4EAE\u5747\u81EA\u52A8\u8054\u52A8\u66F4\u65B0\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u751F\u6210\u65E5\u7A0B\u65F6\u95F4\u8F74\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_GanttDateHighlight()
    Dim ws As Worksheet
    Dim ganttRng As Range, hdrPick As Range
    Dim dateRow As Long, r As Long, c As Long
    Dim startColLetter As String, endColLetter As String, colPairStr As String
    Dim defaultCols As String, parts() As String
    Dim modeChoice As String, statusColStr As String, statusColLetter As String
    Dim tlCol As String, tlRow As Long
    Dim baseCond As String, fml As String
    Dim fc As FormatCondition
    Dim foundDates As Long
    
    On Error GoTo ErrHandler
    Set ws = ActiveSheet
    
    ' 1.
    If TypeOf Selection Is Range And Selection.Cells.CountLarge > 1 Then
        Set ganttRng = Selection
    Else
        On Error Resume Next
        Set ganttRng = Application.InputBox(U("\u8BF7\u6846\u9009\u9700\u8981\u81EA\u52A8\u53D8\u8272\u7684\u3010\u7518\u7279\u65E5\u7A0B\u7F51\u683C\u533A\u57DF\u3011\uFF08\u4E0D\u542B\u4E0A\u65B9\u65E5\u671F\u6807\u9898\u884C\uFF09\uFF1A"), U("DFM \u65E5\u7A0B\u53D8\u8272 - \u9009\u5B9A\u533A\u57DF"), Type:=8)
        On Error GoTo ErrHandler
        If ganttRng Is Nothing Then Exit Sub
    End If
    
    ' 2. //
    dateRow = 0
    For r = ganttRng.Row - 1 To IIf(ganttRng.Row > 6, ganttRng.Row - 6, 1) Step -1
        foundDates = 0
        For c = ganttRng.Column To IIf(ganttRng.Column + 5 < ganttRng.Column + ganttRng.Columns.Count - 1, ganttRng.Column + 5, ganttRng.Column + ganttRng.Columns.Count - 1)
            If IsDate(ws.Cells(r, c).Value) Then foundDates = foundDates + 1
        Next c
        If foundDates >= 2 Or (ganttRng.Columns.Count = 1 And foundDates = 1) Then
            dateRow = r
            Exit For
        End If
    Next r
    If dateRow = 0 Then
        On Error Resume Next
        Set hdrPick = Application.InputBox(U("\u672A\u80FD\u81EA\u52A8\u8BC6\u522B\u4E0A\u65B9\u65E5\u671F\u884C\uFF0C\u8BF7\u70B9\u51FB\u4EFB\u610F\u4E00\u4E2A\u3010\u6A2A\u5411\u65E5\u671F\u8868\u5934\u5355\u5143\u683C\u3011\uFF08\u5982 10/12\uFF09\uFF1A"), U("DFM \u65E5\u7A0B\u53D8\u8272 - \u6307\u5B9A\u65E5\u671F\u884C"), Type:=8)
        On Error GoTo ErrHandler
        If hdrPick Is Nothing Then Exit Sub
        dateRow = hdrPick.Row
    End If
    
    ' 3.
    startColLetter = "": endColLetter = ""
    For c = 1 To ganttRng.Column - 1
        For r = 1 To ganttRng.Row - 1
            If InStr(1, CStr(ws.Cells(r, c).Value), U("\u5F00\u59CB"), vbTextCompare) > 0 And startColLetter = "" Then
                startColLetter = Split(ws.Cells(1, c).Address(True, False), "$")(0)
            ElseIf InStr(1, CStr(ws.Cells(r, c).Value), U("\u7ED3\u675F"), vbTextCompare) > 0 And endColLetter = "" Then
                endColLetter = Split(ws.Cells(1, c).Address(True, False), "$")(0)
            End If
        Next r
    Next c
    If startColLetter = "" Or endColLetter = "" Then
        ' ---
        For c = 1 To ganttRng.Column - 1
            If IsDate(ws.Cells(ganttRng.Row, c).Value) Then
                If startColLetter = "" Then
                    startColLetter = Split(ws.Cells(1, c).Address(True, False), "$")(0)
                ElseIf endColLetter = "" Then
                    endColLetter = Split(ws.Cells(1, c).Address(True, False), "$")(0)
                    Exit For
                End If
            End If
        Next c
    End If
    If startColLetter = "" Then startColLetter = "E"
    If endColLetter = "" Then endColLetter = "F"
    defaultCols = startColLetter & "," & endColLetter
    
    colPairStr = InputBox( _
        U("\u5DF2\u8BC6\u522B\u6A2A\u5411\u65E5\u671F\u8868\u5934\u4E3A\uFF1A\u7B2C ") & dateRow & U(" \u884C") & vbCrLf & _
        U("\u8BF7\u786E\u8BA4\u5DE6\u4FA7\u3010\u5F00\u59CB\u65E5\u671F\u5217, \u7ED3\u675F\u65E5\u671F\u5217\u3011\uFF08\u9017\u53F7\u5206\u9694\uFF0C\u76F4\u63A5\u56DE\u8F66\u786E\u8BA4\uFF09\uFF1A"), _
        U("DFM \u65E5\u7A0B\u53D8\u8272 - \u786E\u8BA4\u8D77\u6B62\u65E5\u671F\u5217"), defaultCols)
    colPairStr = Trim(Replace(colPairStr, U("\uFF0C"), ","))
    If colPairStr = "" Then Exit Sub
    parts = Split(colPairStr, ",")
    If UBound(parts) < 1 Then
        MsgBox U("\u8BF7\u8F93\u5165\u4E24\u5217\u5B57\u6BCD\uFF0C\u4F8B\u5982 E,F"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    startColLetter = UCase(Trim(parts(0)))
    endColLetter = UCase(Trim(parts(1)))
    
    ' 4.
    modeChoice = InputBox( _
        U("\u8BF7\u9009\u62E9\u7518\u7279\u65E5\u7A0B\u547D\u4E2D\u53D8\u8272\u6A21\u5F0F\uFF08\u8F93\u5165\u6570\u5B57 1~3\uFF09\uFF1A") & vbCrLf & _
        U("  1 = \u6A21\u5F0F1\uFF08\u9ED8\u8BA4\uFF09\uFF1A\u8BA1\u5212\u65E5\u7A0B\u5168\u90E8\u84DD\u8272") & vbCrLf & _
        U("  2 = \u6A21\u5F0F2\uFF08\u72B6\u6001\u8FFD\u8E2A\uFF09\uFF1A\u7EFF=\u5DF2\u5B8C\u6210 / \u9EC4=\u8FDB\u884C\u4E2D / \u7EA2=\u672A\u5B8C\u6210") & vbCrLf & _
        U("  3 = \u6E05\u9664\u5F53\u524D\u9009\u533A\u7684\u65E5\u7A0B\u6761\u4EF6\u683C\u5F0F"), _
        U("DFM \u65E5\u7A0B\u53D8\u8272 - \u9009\u62E9\u6A21\u5F0F"), "1")
    modeChoice = Trim(modeChoice)
    If modeChoice = "" Then Exit Sub
    
    SaveUndoSnapshot ActiveSheet, U("\u65E5\u7A0B\u7518\u7279\u53D8\u8272")
        Application.ScreenUpdating = False
    ganttRng.FormatConditions.Delete
    If modeChoice = "3" Then
        Application.ScreenUpdating = True
        MsgBox U("\u5DF2\u6E05\u9664\u9009\u533A\u5185\u7684\u65E5\u7A0B\u53D8\u8272\u89C4\u5219\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
        RegisterUndoAction
        Exit Sub
    End If
    
    ' 100%
    ganttRng.Select
    ganttRng.Cells(1, 1).Activate
    tlCol = Split(ganttRng.Cells(1, 1).Address(True, False), "$")(0)
    tlRow = ganttRng.Row
    
    baseCond = "$" & startColLetter & tlRow & "<>""""," & _
               "$" & endColLetter & tlRow & "<>""""," & _
               tlCol & "$" & dateRow & ">=$" & startColLetter & tlRow & "," & _
               tlCol & "$" & dateRow & "<=$" & endColLetter & tlRow
    
    If modeChoice = "2" Then
        statusColStr = InputBox( _
            U("\u8BF7\u9009\u62E9\u3010\u6A21\u5F0F2 \u4E09\u8272\u72B6\u6001\u3011\u7684\u5224\u5B9A\u4F9D\u636E\uFF1A") & vbCrLf & _
            U("\u00B7 \u76F4\u63A5\u56DE\u8F66\uFF08\u9ED8\u8BA4\uFF09\uFF1A\u6309\u4ECA\u65E5\u65E5\u671F\u81EA\u52A8\u5224\u5B9A\uFF08\u5DF2\u8FC7\u7ED3\u675F\u65E5=\u7EFF / \u5305\u542B\u4ECA\u65E5=\u9EC4 / \u672A\u5F00\u59CB=\u7EA2\uFF09") & vbCrLf & _
            U("\u00B7 \u6216\u8F93\u5165\u72B6\u6001\u5217\u5217\u53F7\uFF08\u5982 H\uFF09\uFF1A\u6309\u8BE5\u5217\u6587\u5B57\u300C\u5DF2\u5B8C\u6210 / \u8FDB\u884C\u4E2D / \u672A\u5B8C\u6210\u300D\u52A8\u6001\u53D8\u8272"), _
            U("DFM \u65E5\u7A0B\u53D8\u8272 - \u72B6\u6001\u5224\u5B9A\u65B9\u5F0F"), "")
        statusColLetter = UCase(Trim(statusColStr))
        
        If statusColLetter = "" Then
            ' ---
            ' < TODAY()
            fml = "=AND(" & baseCond & ",$" & endColLetter & tlRow & "<TODAY())"
            Set fc = ganttRng.FormatConditions.Add(Type:=xlExpression, Formula1:=fml)
            fc.Interior.Color = C_GANTT_DONE
            fc.StopIfTrue = True
            
            ' <= TODAY() >= TODAY()
            fml = "=AND(" & baseCond & ",$" & startColLetter & tlRow & "<=TODAY(),$" & endColLetter & tlRow & ">=TODAY())"
            Set fc = ganttRng.FormatConditions.Add(Type:=xlExpression, Formula1:=fml)
            fc.Interior.Color = C_GANTT_PROG
            fc.StopIfTrue = True
            
            ' > TODAY()
            fml = "=AND(" & baseCond & ",$" & startColLetter & tlRow & ">TODAY())"
            Set fc = ganttRng.FormatConditions.Add(Type:=xlExpression, Formula1:=fml)
            fc.Interior.Color = C_GANTT_PEND
            fc.StopIfTrue = True
        Else
            ' ---
            fml = "=AND(" & baseCond & U(",ISNUMBER(SEARCH(""\u5DF2\u5B8C\u6210"",$") & statusColLetter & tlRow & ")))"
            Set fc = ganttRng.FormatConditions.Add(Type:=xlExpression, Formula1:=fml)
            fc.Interior.Color = C_GANTT_DONE
            fc.StopIfTrue = True
            
            fml = "=AND(" & baseCond & U(",ISNUMBER(SEARCH(""\u8FDB\u884C\u4E2D"",$") & statusColLetter & tlRow & ")))"
            Set fc = ganttRng.FormatConditions.Add(Type:=xlExpression, Formula1:=fml)
            fc.Interior.Color = C_GANTT_PROG
            fc.StopIfTrue = True
            
            fml = "=AND(" & baseCond & U(",ISNUMBER(SEARCH(""\u672A\u5B8C\u6210"",$") & statusColLetter & tlRow & ")))"
            Set fc = ganttRng.FormatConditions.Add(Type:=xlExpression, Formula1:=fml)
            fc.Interior.Color = C_GANTT_PEND
            fc.StopIfTrue = True
        End If
        Application.ScreenUpdating = True
        MsgBox U("\u5DF2\u5E94\u7528\u3010\u6A21\u5F0F2 \u4E09\u8272\u72B6\u6001\u7518\u7279\u53D8\u8272\u3011\uFF01") & vbCrLf & _
               U("\u00B7 \u7EFF\u8272 = \u5DF2\u5B8C\u6210 / \u9EC4\u8272 = \u8FDB\u884C\u4E2D / \u7EA2\u8272 = \u672A\u5B8C\u6210") & vbCrLf & _
               U("\u00B7 \u540E\u7EED\u4FEE\u6539\u8D77\u6B62\u65E5\u671F\u6216\u72B6\u6001\uFF0C\u8FDB\u5EA6\u6761\u5C06\u81EA\u52A8\u5B9E\u65F6\u91CD\u7ED8\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Else
        ' 1
        fml = "=AND(" & baseCond & ")"
        Set fc = ganttRng.FormatConditions.Add(Type:=xlExpression, Formula1:=fml)
        fc.Interior.Color = C_GANTT_PLAN
        fc.StopIfTrue = True
        Application.ScreenUpdating = True
        MsgBox U("\u5DF2\u5E94\u7528\u3010\u6A21\u5F0F1 \u8BA1\u5212\u65E5\u7A0B\u84DD\u8272\u7518\u7279\u53D8\u8272\u3011\uFF01") & vbCrLf & _
               U("\u00B7 \u8D77\u6B62\u5217\uFF1A") & startColLetter & " ~ " & endColLetter & U(" | \u65E5\u671F\u8868\u5934\uFF1A\u7B2C ") & dateRow & U(" \u884C") & vbCrLf & _
               U("\u00B7 \u540E\u7EED\u4FEE\u6539\u4EFB\u4F55\u8D77\u6B62\u65E5\u671F\u6216\u9996\u683C\u65F6\u95F4\u8F74\uFF0C\u84DD\u8272\u8FDB\u5EA6\u6761\u5747\u81EA\u52A8\u8DDF\u968F\u79FB\u52A8\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    End If
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u65E5\u7A0B\u7518\u7279\u53D8\u8272\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

' ============================================================================
' 5. / / / / /
' ============================================================================
Public Sub Excel_ToggleSpotlight()
    Dim ws As Worksheet
    Dim fc As FormatCondition
    Dim i As Long
    Dim found As Boolean
    Dim fml As String, curFml As String
    
    On Error GoTo ErrHandler
    InitDFMEventListener
    Set ws = ActiveSheet
    ' CELL("row")/CELL("col") clsDFMEvents Ctrl+Z
    fml = "=OR(ROW()=CELL(""row""),COLUMN()=CELL(""col""))"
    found = False
    
    Application.ScreenUpdating = False
    For i = ws.Cells.FormatConditions.Count To 1 Step -1
        On Error Resume Next
        curFml = CStr(ws.Cells.FormatConditions(i).Formula1)
        If InStr(1, curFml, "DFM_SpotRow", vbTextCompare) > 0 Or InStr(1, curFml, "CELL(""row"")", vbTextCompare) > 0 Then
            ws.Cells.FormatConditions(i).Delete
            found = True
        End If
        On Error GoTo ErrHandler
    Next i
    
    ' ---
    On Error Resume Next
    ws.Names("DFM_SpotRow").Delete
    ws.Names("DFM_SpotCol").Delete
    On Error GoTo ErrHandler
    
    If found Then
        gSpotlightEnabled = False
        ws.Calculate
        Application.ScreenUpdating = True
        MsgBox U("\u5DF2\u5173\u95ED\u3010\u9605\u8BFB\u805A\u5149\u706F\u3011\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Else
        Set fc = ws.Cells.FormatConditions.Add(Type:=xlExpression, Formula1:=fml)
        fc.Interior.Color = C_SPOTLIGHT
        gSpotlightEnabled = True
        ws.Calculate
        Application.ScreenUpdating = True
        MsgBox U("\u5DF2\u5F00\u542F\u3010\u65E0\u6B8B\u5F71\u5B9E\u65F6\u62A4\u773C\u8584\u8377\u7EFF\u805A\u5149\u706F\u3011\uFF01") & vbCrLf & _
               U("\u00B7 \u9F20\u6807\u70B9\u51FB\u4EFB\u610F\u5355\u5143\u683C\u5373\u6574\u884C\u6574\u5217\u5B8C\u6574\u9AD8\u4EAE\uFF0C\u65E0\u6B8B\u5F71\u3001\u4E0D\u65AD\u5C42\uFF0C\u4E14\u4E0D\u5F71\u54CD Ctrl+Z \u64A4\u9500\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    End If
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u9605\u8BFB\u805A\u5149\u706F\u5207\u6362\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_ToggleFreezeAtActiveCell()
    On Error GoTo ErrHandler
    If ActiveWindow.FreezePanes Then
        ActiveWindow.FreezePanes = False
        MsgBox U("\u5DF2\u53D6\u6D88\u5F53\u524D\u5DE5\u4F5C\u8868\u7684\u51BB\u7ED3\u7A97\u683C\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Else
        If ActiveCell.Row = 1 And ActiveCell.Column = 1 Then
            ActiveWindow.SplitRow = 1
            ActiveWindow.SplitColumn = 0
            ActiveWindow.FreezePanes = True
            MsgBox U("\u5DF2\u51BB\u7ED3\u9996\u884C\uFF08\u82E5\u9700\u6309\u6307\u5B9A\u884C\u5217\u4EA4\u53C9\u51BB\u7ED3\uFF0C\u8BF7\u5148\u70B9\u51FB\u76EE\u6807\u5355\u5143\u683C\u518D\u6309\u672C\u6309\u94AE\uFF09\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
        Else
            ActiveWindow.FreezePanes = True
            MsgBox U("\u5DF2\u5728\u9009\u4E2D\u5355\u5143\u683C\uFF08") & ActiveCell.Address(False, False) & U("\uFF09\u5904\u51BB\u7ED3\u7A97\u683C\uFF01\u518D\u6B21\u70B9\u51FB\u53EF\u53D6\u6D88\u51BB\u7ED3\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
        End If
    End If
    Exit Sub
ErrHandler:
    MsgBox U("\u51BB\u7ED3\u7A97\u683C\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_MultiAreaExtractPaste()
    Dim srcRng As Range, area As Range, dstCell As Range
    Dim rOff As Long, r As Long, c As Long
    
    On Error GoTo ErrHandler
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set srcRng = Selection
    
    On Error Resume Next
    Set dstCell = Application.InputBox(U("\u8BF7\u70B9\u51FB\u76EE\u6807\u8D77\u59CB\u5355\u5143\u683C\uFF08\u5C06\u628A\u591A\u9009\u533A\u5185\u5BB9\u8FDE\u7EED\u7C98\u8D34\u4E3A\u7EAF\u6570\u503C\uFF09\uFF1A"), U("DFM \u5DE5\u5177\u7BB1 - \u591A\u9009\u533A\u63D0\u53D6"), Type:=8)
    On Error GoTo ErrHandler
    If dstCell Is Nothing Then Exit Sub
    
    SaveUndoSnapshot ActiveSheet, U("\u591A\u9009\u533A\u63D0\u53D6")
    Application.ScreenUpdating = False
    rOff = 0
    For Each area In srcRng.Areas
        For r = 1 To area.Rows.Count
            For c = 1 To area.Columns.Count
                dstCell.Offset(rOff, c - 1).Value = area.Cells(r, c).Value
            Next c
            rOff = rOff + 1
        Next r
    Next area
    Application.ScreenUpdating = True
    MsgBox U("\u591A\u9009\u533A\u63D0\u53D6\u7C98\u8D34\u5B8C\u6210\uFF01\u5171\u5408\u5E76\u8F93\u51FA ") & rOff & U(" \u884C\u6570\u636E\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    RegisterUndoAction
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u591A\u9009\u533A\u63D0\u53D6\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_CreateSheetTOC()
    Dim wb As Workbook
    Dim ws As Worksheet, toc As Worksheet
    Dim rowIdx As Long
    Dim btn As Shape
    
    On Error GoTo ErrHandler
    Set wb = ActiveWorkbook
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    On Error Resume Next
    wb.Worksheets(U("\u76EE\u5F55")).Delete
    On Error GoTo ErrHandler
    
    Set toc = wb.Worksheets.Add(Before:=wb.Worksheets(1))
    toc.Name = U("\u76EE\u5F55")
    toc.Cells(1, 1).Value = U("\u5E8F\u53F7")
    toc.Cells(1, 2).Value = U("\u5DE5\u4F5C\u8868\u540D\u79F0\uFF08\u70B9\u51FB\u8DF3\u8F6C\uFF09")
    
    rowIdx = 2
    For Each ws In wb.Worksheets
        If ws.Name <> U("\u76EE\u5F55") And ws.Name <> UNDO_SNAP_NAME And ws.Visible = xlSheetVisible Then
            toc.Cells(rowIdx, 1).Value = rowIdx - 1
            toc.Hyperlinks.Add Anchor:=toc.Cells(rowIdx, 2), Address:="", SubAddress:="'" & Replace(ws.Name, "'", "''") & "'!A1", TextToDisplay:=ws.Name
            
            On Error Resume Next
            ws.Shapes("DFM_BtnBackTOC").Delete
            On Error GoTo ErrHandler
            Set btn = ws.Shapes.AddShape(msoShapeRoundedRectangle, 10, 4, 68, 20)
            With btn
                .Name = "DFM_BtnBackTOC"
                .Adjustments(1) = 0.45
                .Fill.ForeColor.RGB = C_TECH_BLUE
                .Line.Visible = msoFalse
                .TextFrame2.TextRange.Text = U("\u8FD4\u56DE\u76EE\u5F55")
                .TextFrame2.TextRange.Font.NameFarEast = FONT_MAIN
                .TextFrame2.TextRange.Font.Size = 9
                .TextFrame2.TextRange.Font.Bold = msoTrue
                .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
                .OnAction = "Excel_JumpToTOC"
            End With
            rowIdx = rowIdx + 1
        End If
    Next ws
    
    toc.Range(toc.Cells(1, 1), toc.Cells(rowIdx - 1, 2)).Select
    gInUndoSuppress = True
    Excel_ApplyIndustrialTableStyle
    gInUndoSuppress = False
    toc.Columns(1).ColumnWidth = 8
    toc.Columns(2).ColumnWidth = 32
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox U("\u5DE5\u4F5C\u8868\u76EE\u5F55\u751F\u6210\u5B8C\u6210\uFF01\u5171\u7D22\u5F15 ") & (rowIdx - 2) & U(" \u5F20\u5DE5\u4F5C\u8868\uFF0C\u5E76\u5DF2\u6DFB\u52A0\u6D6E\u52A8\u300C\u8FD4\u56DE\u76EE\u5F55\u300D\u6309\u94AE\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrHandler:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox U("\u751F\u6210\u76EE\u5F55\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_JumpToTOC()
    On Error Resume Next
    ActiveWorkbook.Worksheets(U("\u76EE\u5F55")).Activate
End Sub

Public Sub Excel_OneClickPrintFit()
    Dim ws As Worksheet
    On Error GoTo ErrHandler
    Set ws = ActiveSheet
    Application.ScreenUpdating = False
    With ws.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintTitleRows = "$1:$1"
        .LeftMargin = Application.InchesToPoints(0.35)
        .RightMargin = Application.InchesToPoints(0.35)
        .TopMargin = Application.InchesToPoints(0.45)
        .BottomMargin = Application.InchesToPoints(0.45)
        .CenterHorizontally = True
    End With
    ActiveWindow.FreezePanes = False
    ActiveWindow.SplitRow = 1
    ActiveWindow.SplitColumn = 0
    ActiveWindow.FreezePanes = True
    Application.ScreenUpdating = True
    MsgBox U("\u5DF2\u5B8C\u6210\u4E00\u952E\u6253\u5370\u9002\u914D\uFF08\u6A2A\u5411 + \u6240\u6709\u5217\u7F29\u81F31\u9875\u5BBD + \u6BCF\u9875\u91CD\u590D\u8868\u5934 + \u51BB\u7ED3\u9996\u884C\uFF09\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox U("\u6253\u5370\u9002\u914D\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Function ExtractAllBrandsFromText(ByVal reqTxt As String, ByRef outComps() As String, ByRef outBrands() As String, ByRef outGACIIs() As String, ByRef outCnt As Long) As Boolean
    Dim reqNorm As String, bList As String, ctxList As String, arr As Variant, i As Long, hitStr As String, sep As String
    Dim ignWords As String, genBrand As String, idx As Long
    Dim tmpComps(1 To 40) As String, tmpBrands(1 To 40) As String, tmpGACIIs(1 To 40) As String, tmpHasCtx(1 To 40) As Boolean
    Dim tmpCnt As Long, anyCtx As Boolean
    ExtractAllBrandsFromText = False
    outCnt = 0: tmpCnt = 0: anyCtx = False
    reqNorm = UCase(reqTxt)
    ignWords = U("\u4E0D\u9650,\u6EE1\u8DB3\u6027\u80FD,\u4E0D\u6D89\u53CA,\u81EA\u7814,\u65E0\u8981\u6C42,\u65E0\u6307\u5B9A")
    ' Scan all 32 component categories without early exit
    bList = U("\u4E09\u83F1,MITSUBISHI,\u65BD\u8010\u5FB7,SCHNEIDER,\u897F\u95E8\u5B50,SIEMENS,\u6C47\u5DDD,INOVANCE,\u4E1C\u65B9\u9A6C\u8FBE,ORIENTAL,\u677E\u4E0B,PANASONIC")
    ctxList = U("\u63A7\u5236\u7535\u673A,\u4F3A\u670D,\u6B65\u8FDB,\u9A6C\u8FBE,MOTOR,SERVO")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u63A7\u5236\u7535\u673A")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u4E09\u83F1")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("\u5B89\u5DDD,YASKAWA,CKD,\u65E5\u673A,NIKKI,\u6A2A\u5DDD")
    ctxList = U("DD,\u76F4\u9A71,DD\u9A6C\u8FBE")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("DD\u9A6C\u8FBE")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u6EE1\u8DB3\u6027\u80FD\u5373\u53EF\uFF08\u5B89\u5DDD/CKD\u53C2\u8003\uFF09")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("THK,NSK,\u9F0E\u7FF0,\u4E0A\u94F6,HIWIN,IKO,PMI,\u94F6\u6CF0,REXROTH,\u529B\u58EB\u4E50,\u9ED1\u7530,KURODA")
    bList = bList & "," & U("\u65E5\u672C\u7CBE\u5DE5")
    ctxList = U("\u5BFC\u8F68,\u8F74\u627F,\u4E1D\u6746,\u4E1D\u6760,\u6ED1\u5757,RAIL,BEARING,SCREW")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u7EBF\u6027\u5BFC\u8F68/\u8F74\u627F/\u4E1D\u6746")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u4E0A\u94F6\uFF08\u7F3A\u8D27\u4E00\u6B3E\u7528THK\uFF09/ \u9F0E\u7FF0")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("\u83B1\u76DF,MISUMI,\u7C73\u601D\u7C73,\u6021\u5408\u8FBE,THK,\u4E0A\u94F6,HIWIN,TOYO,\u4E1C\u4F51\u8FBE")
    ctxList = U("\u6A21\u7EC4,\u6ED1\u53F0,\u5355\u8F74,MODULE,ACTUATOR")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u76F4\u7EBF\u6A21\u7EC4")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u83B1\u76DF")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("\u96C5\u79D1\u8D1D\u601D,AKRIBIS,\u5B89\u5DDD,YASKAWA,\u6A2A\u5DDD,\u6C47\u5DDD,\u6CF0\u83B1,\u4E0A\u94F6,HIWIN")
    ctxList = U("\u76F4\u7EBF\u7535\u673A,\u7EBF\u6027\u9A6C\u8FBE,LINEAR MOTOR")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u76F4\u7EBF\u7535\u673A")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u6A2A\u5DDD / \u6C47\u5DDD / \u6CF0\u83B1")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("PLASMA,\u665F\u9F0E")
    ctxList = U("PLASMA,\u7B49\u79BB\u5B50")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("Plasma")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u4E0D\u6D89\u53CA / \u6309\u9700\u9009\u578B")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("AIK,MAK,PSM,\u665F\u9F0E,\u5764\u6D2A,\u6E90\u6C38\u52A8")
    ctxList = U("USC,\u8D85\u58F0")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("USC")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u6E90\u6C38\u52A8 / \u665F\u9F0E / \u5764\u6D2A")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("EVC,\u6B27\u59C6\u9F99,OMRON,\u65BD\u8FC8\u8D5B,SCHMERSAL,\u57FA\u6069\u58EB,KEYENCE,\u76AE\u5C14\u78C1,PILZ,IDEC")
    ctxList = U("\u95E8\u9501,\u5B89\u5168\u5F00\u5173,DOOR LOCK,INTERLOCK")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u5B89\u5168\u95E8\u9501")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("EVC")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("\u4E09\u83F1,MITSUBISHI,\u897F\u95E8\u5B50,SIEMENS,AB,\u7F57\u514B\u97E6\u5C14,ROCKWELL,\u6C47\u5DDD,INOVANCE,\u57FA\u6069\u58EB,KEYENCE,\u6B27\u59C6\u9F99")
    bList = bList & "," & U("OMRON,\u500D\u798F,BECKHOFF,\u677E\u4E0B,\u53F0\u8FBE,\u4FE1\u6377")
    ctxList = U("PLC,\u53EF\u7F16\u7A0B,\u63A7\u5236\u5668")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("PLC")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u4E09\u83F1")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("PROFACE,PRO-FACE,\u666E\u6D1B\u83F2\u65AF,\u4E09\u83F1,MITSUBISHI,\u5A01\u7EB6\u901A,WEINTEK,\u897F\u95E8\u5B50,\u6C47\u5DDD,\u53F0\u8FBE")
    ctxList = U("\u89E6\u6478\u5C4F,HMI,\u4EBA\u673A\u754C\u9762,\u4EBA\u673A")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u89E6\u6478\u5C4F(HMI)")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("ProFace")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("\u57FA\u6069\u58EB,KEYENCE,\u5EB7\u8010\u89C6,COGNEX,\u5FB7\u5229\u88C5,DATALOGIC,\u6D77\u5EB7,HIKROBOT,HIKVISION")
    ctxList = U("MCR,\u8BFB\u7801,\u626B\u7801,\u6761\u7801,\u4E8C\u7EF4\u7801,BCR,READER,SCANNER")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("MCR(\u8BFB\u7801\u5668)")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u5EB7\u8010\u89C6 / \u6D77\u5EB7")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("\u6B63\u6CF0,CHINT,\u5FB7\u529B\u897F,\u65BD\u8010\u5FB7,ABB")
    ctxList = U("\u7535\u8868,\u7535\u80FD\u8868,\u529F\u7387\u8BA1")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u7535\u8868")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u6B63\u6CF0")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("KEYENCE,\u57FA\u6069\u58EB,\u6B27\u59C6\u9F99,OMRON,\u4E09\u94ED,\u65BD\u514B,SICK,\u5DF4\u9C81\u592B,BALLUFF,\u6613\u798F\u95E8,IFM,\u56FE\u5C14\u514B")
    bList = bList & "," & U("TURCK,\u500D\u52A0\u798F,P+F,\u795E\u89C6,SUNX,\u5965\u6258\u5C3C\u514B\u65AF,AUTONICS")
    ctxList = U("\u4F20\u611F\u5668,SENSOR,\u5149\u7535,\u5149\u7EA4,\u63A5\u8FD1\u5F00\u5173,\u9650\u4F4D")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u4F20\u611F\u5668(Sensor)")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u4E09\u94ED")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("\u548C\u6CC9,IDEC,\u6B27\u59C6\u9F99,OMRON,\u76AE\u5C14\u78C1,PILZ,\u65BD\u8010\u5FB7,\u9B4F\u5FB7\u7C73\u52D2,\u83F2\u5C3C\u514B\u65AF")
    ctxList = U("\u7EE7\u7535\u5668,RELAY")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u7EE7\u7535\u5668")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u5B89\u5168\u7EE7\u7535\u5668/\u548C\u6CC9/\u6B27\u59C6\u9F99")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("\u6B63\u6CF0,CHINT,\u65BD\u8010\u5FB7,SCHNEIDER,ABB,\u5FB7\u529B\u897F,\u4F0A\u987F,EATON,\u826F\u4FE1,\u5E38\u719F\u5F00\u5173")
    ctxList = U("\u65AD\u8DEF\u5668,\u7A7A\u5F00,BREAKER,MCB,MCCB")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u65AD\u8DEF\u5668")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u6B63\u6CF0")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("SMC,\u5999\u5FB7,CONVUM,PISCO,\u5339\u58EB\u514B,FESTO,\u4E9A\u5FB7\u5BA2,AIRTAC")
    ctxList = U("\u5438\u76D8,VACUUM PAD,PAD")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u771F\u7A7A\u5438\u76D8(Vacuum Pad)")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("SMC")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("SMC,CKD,FESTO,\u8D39\u65AF\u6258,\u4E9A\u5FB7\u5BA2,AIRTAC,\u5C0F\u91D1\u4E95,KOGANEI")
    ctxList = U("\u7535\u78C1\u9600,SOLENOID,VALVE")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u7535\u78C1\u9600")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("SMC / \u4E9A\u5FB7\u5BA2")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("SMC,CKD,FESTO,\u4E9A\u5FB7\u5BA2,AIRTAC,\u5999\u5FB7,CONVUM,PISCO")
    ctxList = U("\u771F\u7A7A\u53D1\u751F\u5668,EJECTOR,GENERATOR")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u771F\u7A7A\u53D1\u751F\u5668")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u4E9A\u5FB7\u5BA2 / SMC")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("SMC,CKD,FESTO,\u8D39\u65AF\u6258,\u4E9A\u5FB7\u5BA2,AIRTAC,\u5C0F\u91D1\u4E95,KOGANEI")
    ctxList = U("\u6C14\u7F38,CYLINDER")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u6C14\u7F38")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u4E9A\u5FB7\u5BA2")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("SMC,CKD,FESTO,\u4E9A\u5FB7\u5BA2,AIRTAC,PISCO")
    ctxList = U("\u771F\u7A7A\u8868,\u6D41\u91CF\u8868,\u538B\u529B\u8868,GAUGE,FLOW")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u771F\u7A7A\u8868/\u6D41\u91CF\u8868")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("SMC / \u4E9A\u5FB7\u5BA2")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("\u6613\u683C\u65AF,IGUS,\u4E09\u5143,\u7EF4\u949B,\u79D1\u7F8E,\u6587\u4F0A,\u5E7F\u67D4")
    ctxList = U("\u62D6\u94FE,\u5766\u514B\u94FE,CABLEVEYOR,CHAIN")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u65E0\u5C18\u62D6\u94FE")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u65E0\u5C18:\u5E7F\u67D4 / \u5766\u514B\u94FE:\u7EF4\u949B")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("\u57FA\u6069\u58EB,KEYENCE,\u6B27\u59C6\u9F99,OMRON,\u57C3\u79D1,I-TEK,\u6D77\u5EB7,HIKROBOT,BASLER,\u5927\u6052,DAHENG")
    ctxList = U("\u5BF9\u4F4D\u76F8\u673A,\u5BF9\u4F4D,ALIGN,CCD")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u5BF9\u4F4D\u76F8\u673A")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u57C3\u79D1")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("\u57FA\u6069\u58EB,KEYENCE,\u6B27\u59C6\u9F99,OMRON,GACII")
    ctxList = U("\u5BF9\u4F4D\u7CFB\u7EDF,ALIGNMENT")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u5BF9\u4F4D\u7CFB\u7EDF")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("GACII\u81EA\u7814")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("VIEWORKS,SVS,SVS-VISTEK,\u57C3\u79D1,I-TEK,BASLER,\u5DF4\u65AF\u52D2,DALSA,TELEDYNE,JAI,FLIR,\u5927\u6052")
    bList = bList & "," & U("DAHENG,\u6D77\u5EB7,HIKROBOT,\u534E\u777F")
    ctxList = U("\u68C0\u67E5\u76F8\u673A,\u76F8\u673A,\u7EBF\u626B,\u9762\u9635,CAMERA")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u68C0\u67E5\u76F8\u673A")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u57C3\u79D1")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("KEYENCE,\u57FA\u6069\u58EB,\u601D\u5E1D\u514B,SIMCO,SSD,\u65AF\u83B1\u5FB7")
    ctxList = U("\u79BB\u5B50,IONIZER,\u9664\u9759\u7535,\u9759\u7535\u68D2")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u79BB\u5B50Bar")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u601D\u5E1D\u514B")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("\u6613\u683C\u65AF,IGUS,\u65E5\u672C\u592A\u9633,\u592A\u9633\u7535\u7F06,\u7F06\u666E,LAPP,\u96F7\u83AB,LEMO,\u6D69\u4EAD,HARTING,\u83AB\u4ED5,MOLEX")
    bList = bList & "," & U("\u6B27\u5EA6,ODU")
    ctxList = U("\u7EBF\u7F06,\u7535\u7F06,\u7535\u7EBF,\u62D6\u94FE\u7EBF,CABLE,WIRE")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u7EBF\u7F06")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u6EE1\u8DB3\u6027\u80FD\u5373\u53EF\uFF08\u6613\u683C\u65AF/\u65E5\u672C\u592A\u9633\u53C2\u8003\uFF09")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("\u897F\u95E8\u5B50,SIEMENS,\u65BD\u8010\u5FB7,\u7814\u534E,ADVANTECH,\u51CC\u534E,ADLINK,\u8054\u60F3,LENOVO,\u6234\u5C14,DELL,\u60E0\u666E")
    bList = bList & "," & U("HP,\u7814\u7965,EVOC")
    ctxList = U("\u5DE5\u63A7\u673A,IPC,PC,\u4E3B\u673A,\u8BA1\u7B97\u673A")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u5DE5\u63A7\u673A")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u51CC\u534E / \u8054\u60F3")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("\u4E09\u83F1,MITSUBISHI,ABB,\u5B89\u5DDD,YASKAWA,\u6C47\u5DDD,INOVANCE,\u827E\u592B\u7279,\u57C3\u592B\u7279,EFORT,\u53D1\u90A3\u79D1,FANUC")
    bList = bList & "," & U("\u5E93\u5361,KUKA,\u7231\u666E\u751F,EPSON,\u90A3\u667A,NACHI,\u5DDD\u5D0E")
    ctxList = U("\u673A\u5668\u4EBA,\u673A\u68B0\u624B,ROBOT")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u673A\u5668\u4EBA")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u6C47\u5DDD")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("OPT,\u5965\u666E\u7279,CST,\u5EB7\u89C6\u8FBE,\u9510\u89C6,CCS,MORITEX,\u8309\u4E3D\u7279,\u6C83\u5FB7\u666E,\u5609\u52B1")
    ctxList = U("\u4FA7\u5149,\u5149\u6E90,\u80CC\u5149,\u6761\u5F62\u5149,\u540C\u8F74\u5149,LIGHT")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u4FA7\u5149/\u5149\u6E90\u54C1\u724C")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u9510\u89C6")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("\u60A0\u8FDC,\u82F1\u5FB7\u5C14,AAF,\u4E2D\u5143,MAYAIR,\u7F8E\u57C3")
    ctxList = U("FFU,\u98CE\u673A\u8FC7\u6EE4")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("FFU")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u4E2D\u5143")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("KOWA,COMPUTAR,\u65BD\u8010\u5FB7\u955C\u5934,VS TECHNOLOGY,OPTO,\u707F\u9510,\u6155\u85E4\u5149,\u4E1C\u6B63,NIKON,\u5C3C\u5EB7,ZEISS,\u8521\u53F8")
    bList = bList & "," & U("MORITEX")
    ctxList = U("\u955C\u5934,LENS")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u955C\u5934")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u6EE1\u8DB3\u6027\u80FD\u5373\u53EF")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    bList = U("\u660E\u7EAC,MEANWELL,\u79D1\u7D22,COSEL,TDK-LAMBDA,\u5170\u8FBE,\u9B4F\u5FB7\u7C73\u52D2,WEIDMULLER,\u83F2\u5C3C\u514B\u65AF,PHOENIX,\u5BCC\u58EB\u7535\u673A,FUJI")
    ctxList = U("\u7535\u6E90,\u5F00\u5173\u7535\u6E90,\u53D8\u9891\u5668,INVERTER,POWER")
    hitStr = "": sep = ""
    arr = Split(bList, ",")
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            If RFQHasToken(reqNorm, CStr(arr(i))) Then
                If InStr(1, hitStr, CStr(arr(i)), vbTextCompare) = 0 Then
                    hitStr = hitStr & sep & CStr(arr(i))
                    sep = U("\u3001")
                End If
            End If
        End If
    Next i
    If Len(hitStr) > 0 Then
        tmpCnt = tmpCnt + 1
        tmpComps(tmpCnt) = U("\u7535\u6E90/\u53D8\u9891\u5668/\u5F00\u5173")
        tmpBrands(tmpCnt) = hitStr
        tmpGACIIs(tmpCnt) = U("\u660E\u7EAC / \u6B63\u6CF0 / \u65BD\u8010\u5FB7")
        tmpHasCtx(tmpCnt) = RFQHasAny(reqNorm, ctxList)
        If tmpHasCtx(tmpCnt) Then anyCtx = True
    End If
    If tmpCnt > 0 Then
        ReDim outComps(1 To tmpCnt)
        ReDim outBrands(1 To tmpCnt)
        ReDim outGACIIs(1 To tmpCnt)
        For idx = 1 To tmpCnt
            If (Not anyCtx) Or tmpHasCtx(idx) Then
                outCnt = outCnt + 1
                outComps(outCnt) = tmpComps(idx)
                outBrands(outCnt) = tmpBrands(idx)
                outGACIIs(outCnt) = tmpGACIIs(idx)
            End If
        Next idx
        If outCnt > 0 Then ExtractAllBrandsFromText = True: Exit Function
    End If
    genBrand = U("\u6307\u5B9A\u54C1\u724C,\u54C1\u724C\u8981\u6C42,\u54C1\u724C\u6E05\u5355,\u63A8\u8350\u54C1\u724C,\u9009\u7528\u54C1\u724C,\u54C1\u724C\u987B\u4E3A,\u54C1\u724C\u5E94\u4E3A,\u54C1\u724C\u5217\u8868,\u5173\u952E\u90E8\u4EF6\u54C1\u724C,\u4E3B\u8981\u90E8\u4EF6\u54C1\u724C")
    genBrand = genBrand & "," & U("\u90E8\u4EF6\u54C1\u724C,\u54C1\u724C\u6307\u5B9A")
    If RFQHasAny(reqNorm, genBrand) And Not RFQHasAny(reqNorm, ignWords) And Not ((Right(Trim(reqTxt), 1) = ":" Or Right(Trim(reqTxt), 1) = U("\uFF1A")) And Len(Trim(reqTxt)) <= 18) Then
        ReDim outComps(1 To 1): ReDim outBrands(1 To 1): ReDim outGACIIs(1 To 1)
        outCnt = 1
        outComps(1) = U("\u901A\u7528\u6307\u5B9A\u90E8\u4EF6")
        outBrands(1) = Left(Trim(Replace(Replace(reqTxt, vbCr, " "), vbLf, " ")), 80)
        outGACIIs(1) = U("\u5F85\u91C7\u8D2D/\u6280\u672F\u786E\u8BA4")
        ExtractAllBrandsFromText = True
    End If
End Function

Public Sub Excel_ExtractRFQBrands()
    Dim wb As Workbook, srcWs As Worksheet, outWs As Worksheet
    Dim reqCol As Long, noCol As Long, startRow As Long, lastRow As Long, firstNonEmpty As Long
    Dim startStr As String, r As Long, outRow As Long, hitCnt As Long, nr As Long, k As Long, mCnt As Long
    Dim reqTxt As String, noTxt As String, nextNoTxt As String, tipTxt As String
    Dim compArr() As String, brandArr() As String, gaciiArr() As String, srcAddr As String
    Dim prevScreen As Boolean, shtName As String, hdrCellAddr As String
    On Error GoTo ErrHandler
    If ActiveSheet Is Nothing Or TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    If Not TypeOf Selection Is Range Then
        MsgBox U("\u8BF7\u5148\u70B9\u51FB\u5BA2\u6237 RFQ \u8868\u4E2D\u300C\u9700\u6C42\u63CF\u8FF0 / \u89C4\u683C\u5185\u5BB9\u300D\u6240\u5728\u5217\u7684\u4EFB\u610F\u5355\u5143\u683C\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    InitDFMEventListener
    Set wb = ActiveWorkbook
    Set srcWs = ActiveSheet
    reqCol = ActiveCell.Column
    lastRow = srcWs.Cells(srcWs.Rows.Count, reqCol).End(xlUp).Row
    If lastRow < 2 Then
        MsgBox U("\u5F53\u524D\u5217\u6682\u65E0\u53EF\u63D0\u53D6\u7684 RFQ \u5185\u5BB9\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    firstNonEmpty = 1
    For r = 1 To IIf(lastRow < 10, lastRow, 10)
        If Not IsError(srcWs.Cells(r, reqCol).Value) Then
            If Len(Trim(CStr(srcWs.Cells(r, reqCol).Value))) > 0 Then
                firstNonEmpty = r: Exit For
            End If
        End If
    Next r
    startStr = InputBox(U("\u5DF2\u8BC6\u522B\u9700\u6C42\u5217\uFF1A\u7B2C ") & reqCol & U(" \u5217\uFF08\u5171\u81F3\u7B2C ") & lastRow & U(" \u884C\uFF09") & vbCrLf & U("\u8BF7\u8F93\u5165\u9996\u6761 RFQ \u6570\u636E\u7684\u8D77\u59CB\u884C\u53F7\uFF1A"), U("DFM \u5DE5\u5177\u7BB1 - \u4E00\u952E\u63D0\u53D6\u54C1\u724C\u6E05\u5355 (v3.27)"), CStr(firstNonEmpty + 1))
    If StrPtr(startStr) = 0 Then Exit Sub
    startRow = Val(Trim(startStr))
    If startRow < 2 Or startRow > lastRow Then startRow = firstNonEmpty + 1
    noCol = IIf(reqCol > 1, reqCol - 1, 0)
    prevScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False
    shtName = U("RFQ\u54C1\u724C\u6E05\u5355\u63D0\u53D6")
    On Error Resume Next
    Application.DisplayAlerts = False
    wb.Worksheets(shtName).Delete
    Application.DisplayAlerts = True
    On Error GoTo ErrHandler
    Set outWs = wb.Worksheets.Add(After:=srcWs)
    outWs.Name = shtName
    outWs.Range("A1:E1").Merge
    outWs.Range("A1").Value = srcWs.Name & U(" \u2014 RFQ \u90E8\u4EF6\u54C1\u724C\u8981\u6C42\u63D0\u53D6\u4E0E GACII \u5BF9\u6807\u6E05\u5355")
    With outWs.Range("A1:E1")
        .Font.Name = FONT_MAIN: .Font.Size = 13: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = C_NAVY
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    outWs.Rows(1).RowHeight = 28
    outWs.Range("A2:E2").Value = Array(U("\u5E8F\u53F7"), U("\u90E8\u4EF6\u540D\u79F0"), U("RFQ\u4E2D\u9650\u5B9A\u7684\u90E8\u4EF6\u54C1\u724C\u8981\u6C42"), U("GACII \u5EFA\u8BAE\u54C1\u724C"), U("\u4E1A\u52A1\u534F\u5546\u66F4\u6362\u54C1\u724C"))
    hdrCellAddr = outWs.Range("A2").Address(True, True)
    outRow = 3: hitCnt = 0
    For r = startRow To lastRow
        reqTxt = ""
        If Not IsError(srcWs.Cells(r, reqCol).Value) Then reqTxt = Trim(CStr(srcWs.Cells(r, reqCol).Value))
        If Len(reqTxt) > 0 Then
            noTxt = ""
            If noCol > 0 Then
                If Not IsError(srcWs.Cells(r, noCol).Value) Then noTxt = Trim(CStr(srcWs.Cells(r, noCol).Value))
            End If
            nextNoTxt = ""
            If noCol > 0 And r < lastRow Then
                For nr = r + 1 To lastRow
                    If Not IsError(srcWs.Cells(nr, reqCol).Value) Then
                        If Len(Trim(CStr(srcWs.Cells(nr, reqCol).Value))) > 0 Then
                            If Not IsError(srcWs.Cells(nr, noCol).Value) Then nextNoTxt = Trim(CStr(srcWs.Cells(nr, noCol).Value))
                            Exit For
                        End If
                    End If
                Next nr
            End If
            If Not IsRFQChapterHeading(noTxt, reqTxt, nextNoTxt) Then
                If ExtractAllBrandsFromText(reqTxt, compArr, brandArr, gaciiArr, mCnt) Then
                    srcAddr = "'" & Replace(srcWs.Name, "'", "''") & "'!" & srcWs.Cells(r, reqCol).Address(False, False)
                    tipTxt = Left(Replace(Replace(reqTxt, vbCr, " "), vbLf, " "), 100)
                    For k = 1 To mCnt
                        hitCnt = hitCnt + 1
                        outWs.Cells(outRow, 1).Formula = "=ROW()-ROW(" & hdrCellAddr & ")"
                        outWs.Cells(outRow, 2).Value = compArr(k)
                        outWs.Cells(outRow, 3).Value = brandArr(k) & IIf(Len(noTxt) > 0, "  [" & noTxt & "]", "  [R" & r & "]")
                        outWs.Cells(outRow, 4).Value = gaciiArr(k)
                        outWs.Cells(outRow, 5).Value = ""
                        On Error Resume Next
                        outWs.Hyperlinks.Add Anchor:=outWs.Cells(outRow, 3), Address:="", SubAddress:=srcAddr, ScreenTip:=tipTxt
                        On Error GoTo ErrHandler
                        outRow = outRow + 1
                    Next k
                End If
            End If
        End If
    Next r
    If hitCnt = 0 Then
        outWs.Range("A3:E3").Merge
        outWs.Range("A3").Value = U("\u5F53\u524D RFQ \u5217\u672A\u8BC6\u522B\u5230\u660E\u786E\u9650\u5B9A\u7684\u90E8\u4EF6\u54C1\u724C\u6761\u6B3E\uFF08\u5DF2\u5FFD\u7565\u4E0D\u9650/\u6EE1\u8DB3\u6027\u80FD\u8981\u6C42\uFF09\u3002")
        outRow = 4
    End If
    ApplyIndustrialStyleToRange outWs.Range("A2:E" & (outRow - 1))
    If hitCnt > 0 Then
        outWs.Range("B3:B" & (outRow - 1)).Font.Bold = True
        outWs.Range("C3:C" & (outRow - 1)).Font.Color = RGB(0, 102, 204)
        outWs.Range("C3:C" & (outRow - 1)).Font.Underline = xlUnderlineStyleSingle
        outWs.Range("C3:C" & (outRow - 1)).HorizontalAlignment = xlLeft
    End If
    outWs.Columns("A").ColumnWidth = 8
    outWs.Columns("B").ColumnWidth = 22
    outWs.Columns("C").ColumnWidth = 42
    outWs.Columns("D").ColumnWidth = 28
    outWs.Columns("E").ColumnWidth = 28
    DFM_AutoFitSheet outWs
    outWs.Activate
    Application.ScreenUpdating = prevScreen
    MsgBox U("\u54C1\u724C\u63D0\u53D6\u5B8C\u6210\uFF01\u5171\u8BC6\u522B ") & hitCnt & U(" \u6761\u660E\u786E\u54C1\u724C\u8981\u6C42\uFF0C\u5DF2\u751F\u6210\u300ARFQ\u54C1\u724C\u6E05\u5355\u63D0\u53D6\u300B\u5DE5\u4F5C\u8868\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = prevScreen
    MsgBox U("\u54C1\u724C\u63D0\u53D6\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Sub AppendRFQKeyIndicators(ByVal srcWs As Worksheet, ByVal dbWs As Worksheet, ByVal noCol As Long, ByVal reqCol As Long, ByVal startRow As Long, ByVal lastRow As Long, ByVal colID As Long, ByVal startDbRow As Long, ByRef nextDbRow As Long)
    Dim kNames(1 To 5) As String, kWords(1 To 5) As String
    Dim kHits(1 To 5) As String, kFirstRow(1 To 5) As Long, kCnt(1 To 5) As Long
    Dim r As Long, nr As Long, idx As Long, reqTxt As String, noTxt As String, nextNoTxt As String, reqNorm As String
    Dim curR As Long, lbl As String, srcAddr As String
    kNames(1) = U("TT \u8981\u6C42")
    kWords(1) = U("TACT TIME,TACK TIME,TIME CHART,\u8282\u62CD,UPH,\u7A3C\u52A8\u7387")
    kNames(2) = U("Layout \u8981\u6C42")
    kWords(2) = U("LAYOUT,\u8BBE\u5907\u5C3A\u5BF8,\u5916\u5F62\u5C3A\u5BF8,\u957F\u00D7\u5BBD\u00D7\u9AD8,\u5360\u5730,\u6B63\u5411\u7EBF,\u955C\u50CF\u7EBF,PASSLINE,PASS LINE,\u4FEF\u89C6\u56FE")
    kWords(2) = kWords(2) & "," & U("\u5E73\u9762\u5E03\u7F6E")
    kNames(3) = U("\u8BBE\u5907\u7EC4\u6210\u90E8\u5206")
    kWords(3) = U("\u8BBE\u5907\u7EC4\u6210,\u7CFB\u7EDF\u7EC4\u6210,\u4E3B\u8981\u914D\u7F6E,\u4E3B\u8981\u6A21\u5757,\u786C\u4EF6\u914D\u7F6E,\u673A\u6784\u7EC4\u6210,\u5355\u5143\u7EC4\u6210")
    kNames(4) = U("\u8BBE\u5907\u5DE5\u827A\u6D41\u7A0B")
    kWords(4) = U("\u5DE5\u827A\u6D41\u7A0B,\u4F5C\u4E1A\u6D41\u7A0B,\u5DE5\u4F5C\u6D41\u7A0B,\u68C0\u6D4B\u6D41\u7A0B,\u52A8\u4F5C\u6D41\u7A0B,\u6D41\u7247,\u4E0A\u4E0B\u6599\u6D41\u7A0B")
    kNames(5) = U("Centerline \u8981\u6C42")
    kWords(5) = U("CENTERLINE,CENTER LINE,\u4E2D\u5FC3\u7EBF,\u57FA\u51C6\u7EBF")
    For r = startRow To lastRow
        reqTxt = ""
        If Not IsError(srcWs.Cells(r, reqCol).Value) Then reqTxt = Trim(CStr(srcWs.Cells(r, reqCol).Value))
        If Len(reqTxt) > 0 Then
            noTxt = ""
            If noCol > 0 Then
                If Not IsError(srcWs.Cells(r, noCol).Value) Then noTxt = Trim(CStr(srcWs.Cells(r, noCol).Value))
            End If
            nextNoTxt = ""
            If noCol > 0 And r < lastRow Then
                For nr = r + 1 To lastRow
                    If Len(Trim(CStr(srcWs.Cells(nr, reqCol).Value))) > 0 Then
                        nextNoTxt = Trim(CStr(srcWs.Cells(nr, noCol).Value)): Exit For
                    End If
                Next nr
            End If
            If Not IsRFQChapterHeading(noTxt, reqTxt, nextNoTxt) Then
                reqNorm = UCase(reqTxt)
                For idx = 1 To 5
                    If RFQHasAny(reqNorm, kWords(idx)) Then
                        kCnt(idx) = kCnt(idx) + 1
                        If kFirstRow(idx) = 0 Then kFirstRow(idx) = r
                        If Len(noTxt) > 0 Then
                            lbl = noTxt
                        ElseIf Not IsError(srcWs.Cells(r, colID).Value) Then
                            lbl = CStr(srcWs.Cells(r, colID).Value)
                        Else
                            lbl = "R" & r
                        End If
                        If Len(kHits(idx)) < 160 Then
                            If Len(kHits(idx)) > 0 Then kHits(idx) = kHits(idx) & " | "
                            kHits(idx) = kHits(idx) & "[" & lbl & "] " & Left(Replace(reqTxt, vbLf, " "), 45)
                        End If
                    End If
                Next idx
            End If
        End If
    Next r
    curR = startDbRow
    dbWs.Range("A" & curR & ":K" & curR).Merge
    dbWs.Cells(curR, 1).Value = U("RFQ \u5173\u952E\u6280\u672F\u6307\u6807\u81EA\u52A8\u8BC6\u522B\u6C47\u603B\uFF08TT / Layout / \u8BBE\u5907\u7EC4\u6210 / \u5DE5\u827A\u6D41\u7A0B / Centerline\uFF09")
    With dbWs.Range("A" & curR & ":K" & curR)
        .Font.Name = FONT_MAIN: .Font.Size = 10: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(0, 113, 227)
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
    End With
    dbWs.Rows(curR).RowHeight = 24
    curR = curR + 1
    dbWs.Cells(curR, 1).Value = U("\u5173\u952E\u6307\u6807\u7C7B\u522B")
    dbWs.Range("B" & curR & ":C" & curR).Merge
    dbWs.Cells(curR, 2).Value = U("\u547D\u4E2D\u6761\u6570")
    dbWs.Range("D" & curR & ":K" & curR).Merge
    dbWs.Cells(curR, 4).Value = U("\u6761\u6B3E\u6458\u8981\uFF08\u70B9\u51FB\u53EF\u8DF3\u8F6C\u5B9A\u4F4D\u9996\u6761\u539F\u6587\uFF09")
    With dbWs.Range("A" & curR & ":K" & curR)
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(72, 72, 74)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    dbWs.Rows(curR).RowHeight = 22
    curR = curR + 1
    For idx = 1 To 5
        dbWs.Cells(curR, 1).Value = kNames(idx)
        dbWs.Range("B" & curR & ":C" & curR).Merge
        dbWs.Cells(curR, 2).Value = kCnt(idx)
        dbWs.Range("D" & curR & ":K" & curR).Merge
        If kCnt(idx) > 0 Then
            dbWs.Cells(curR, 4).Value = kHits(idx)
            srcAddr = "'" & srcWs.Name & "'!" & srcWs.Cells(kFirstRow(idx), reqCol).Address(False, False)
            On Error Resume Next
            dbWs.Hyperlinks.Add Anchor:=dbWs.Cells(curR, 4), Address:="", SubAddress:=srcAddr
            On Error GoTo 0
            dbWs.Cells(curR, 4).Font.Color = RGB(0, 102, 204): dbWs.Cells(curR, 4).Font.Underline = xlUnderlineStyleSingle
        Else
            dbWs.Cells(curR, 4).Value = U("\u672A\u5728\u5F53\u524D\u8868\u4E2D\u8BC6\u522B\u5230\u660E\u786E\u6761\u6B3E")
            dbWs.Cells(curR, 4).Font.Color = RGB(142, 142, 147)
        End If
        dbWs.Cells(curR, 1).Font.Bold = True: dbWs.Cells(curR, 1).Interior.Color = RGB(240, 247, 255)
        dbWs.Cells(curR, 1).HorizontalAlignment = xlCenter: dbWs.Cells(curR, 2).HorizontalAlignment = xlCenter
        dbWs.Cells(curR, 4).HorizontalAlignment = xlLeft: dbWs.Cells(curR, 4).WrapText = True
        dbWs.Rows(curR).RowHeight = 24
        curR = curR + 1
    Next idx
    With dbWs.Range("A" & (startDbRow + 2) & ":K" & (curR - 1))
        .Font.Name = FONT_MAIN: .Font.Size = 9: .VerticalAlignment = xlCenter
    End With
    ApplyAppleExcelBorders dbWs.Range("A" & (startDbRow + 1) & ":K" & (curR - 1))
    nextDbRow = curR + 1
End Sub


Private Function GetSmartTableRange(ByVal ws As Worksheet, ByRef hdrRow As Long) As Range
    Dim rg As Range, curCell As Range, firstR As Long, lastR As Long
    Set GetSmartTableRange = Nothing
    If ws Is Nothing Then Exit Function
    On Error Resume Next
    If TypeName(Selection) = "Range" Then
        Set curCell = ActiveCell
    End If
    On Error GoTo 0
    If curCell Is Nothing Then
        Set rg = ws.UsedRange
    Else
        Set rg = curCell.CurrentRegion
        If rg.Rows.Count < 2 Or rg.Columns.Count < 2 Then
            Set rg = ws.UsedRange
        End If
    End If
    If rg Is Nothing Then Exit Function
    If Application.WorksheetFunction.CountA(rg) = 0 Then Exit Function
    firstR = rg.Row
    lastR = firstR + rg.Rows.Count - 1
    If rg.Cells(1, 1).MergeCells And rg.Rows.Count >= 3 Then
        hdrRow = firstR + 1
        Set GetSmartTableRange = ws.Range(ws.Cells(hdrRow, rg.Column), ws.Cells(lastR, rg.Column + rg.Columns.Count - 1))
    Else
        hdrRow = firstR
        Set GetSmartTableRange = rg
    End If
End Function

Public Sub Excel_SmartFilter()
    Dim ws As Worksheet, tbl As Range, hdrRow As Long, colIdx As Long
    Dim modeStr As String, modeVal As Long, cellVal As String, cellCol As Long
    On Error GoTo ErrFlt
    If ActiveSheet Is Nothing Or TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set ws = ActiveSheet
    Set tbl = GetSmartTableRange(ws, hdrRow)
    If tbl.Rows.Count < 2 Then
        MsgBox U("\u5F53\u524D\u533A\u57DF\u6570\u636E\u4E0D\u8DB3\u4E24\u884C\uFF0C\u8BF7\u70B9\u51FB\u6570\u636E\u8868\u5185\u90E8\u5355\u5143\u683C\u540E\u91CD\u8BD5\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    modeStr = InputBox( _
        U("\u8BF7\u9009\u62E9\u667A\u80FD\u7B5B\u9009\u6A21\u5F0F\uFF08\u5DF2\u8BC6\u522B\u8868\u5934\u7B2C ") & hdrRow & U(" \u884C\uFF09\uFF1A") & vbCrLf & _
        U("  1 = \u4E00\u952E\u5F00\u542F / \u5173\u95ED\u8868\u5934\u7B5B\u9009\u7BAD\u5934") & vbCrLf & _
        U("  2 = \u6309\u5F53\u524D\u5355\u5143\u683C\u5185\u5BB9\u4E00\u952E\u7CBE\u51C6\u7B5B\u9009") & vbCrLf & _
        U("  3 = \u6309\u5F53\u524D\u5355\u5143\u683C\u586B\u5145\u5E95\u8272\u7B5B\u9009") & vbCrLf & _
        U("  4 = \u6E05\u9664\u5168\u90E8\u7B5B\u9009\u6761\u4EF6\uFF08\u663E\u793A\u6240\u6709\u884C\uFF09"), _
        U("DFM \u5DE5\u5177\u7BB1 - \u667A\u80FD\u7B5B\u9009\u5411\u5BFC"), "2")
    If StrPtr(modeStr) = 0 Then Exit Sub
    modeVal = Val(Trim(modeStr))
    colIdx = ActiveCell.Column - tbl.Column + 1
    If colIdx < 1 Or colIdx > tbl.Columns.Count Then colIdx = 1

    Select Case modeVal
        Case 1
            If ws.AutoFilterMode Then
                ws.AutoFilterMode = False
            Else
                tbl.AutoFilter
            End If
        Case 2
            If IsError(ActiveCell.Value) Then cellVal = "" Else cellVal = Trim(CStr(ActiveCell.Value))
            If Not ws.AutoFilterMode Then tbl.AutoFilter
            If Len(cellVal) = 0 Then
                tbl.AutoFilter Field:=colIdx, Criteria1:="="
            Else
                tbl.AutoFilter Field:=colIdx, Criteria1:=cellVal
            End If
        Case 3
            cellCol = ActiveCell.Interior.Color
            If Not ws.AutoFilterMode Then tbl.AutoFilter
            If ActiveCell.Interior.ColorIndex = xlNone Then
                tbl.AutoFilter Field:=colIdx, Operator:=xlFilterNoFill
            Else
                tbl.AutoFilter Field:=colIdx, Criteria1:=cellCol, Operator:=xlFilterCellColor
            End If
        Case 4
            If ws.FilterMode Then ws.ShowAllData
        Case Else
            Exit Sub
    End Select
    Exit Sub
ErrFlt:
    MsgBox U("\u667A\u80FD\u7B5B\u9009\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_SmartSort()
    Dim ws As Worksheet, tbl As Range, hdrRow As Long
    Dim colList As String, c As Long, hdrName As String
    Dim colStr As String, dirStr As String, sortCol As Long, dirVal As Long
    Dim sortRg As Range
    On Error GoTo ErrSrt
    If ActiveSheet Is Nothing Or TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set ws = ActiveSheet
    Set tbl = GetSmartTableRange(ws, hdrRow)
    If tbl.Rows.Count < 3 Then
        MsgBox U("\u5F53\u524D\u533A\u57DF\u4E0D\u8DB3\u4E24\u6761\u6570\u636E\uFF0C\u65E0\u6CD5\u6392\u5E8F\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If

    colList = ""
    For c = 1 To IIf(tbl.Columns.Count > 12, 12, tbl.Columns.Count)
        If IsError(tbl.Cells(1, c).Value) Then hdrName = "" Else hdrName = Trim(CStr(tbl.Cells(1, c).Value))
        If hdrName = "" Then hdrName = U("\u7B2C") & (tbl.Column + c - 1) & U("\u5217")
        colList = colList & "  " & c & " = " & Left(hdrName, 14) & IIf(c Mod 3 = 0, vbCrLf, "   ")
    Next c

    sortCol = ActiveCell.Column - tbl.Column + 1
    If sortCol < 1 Or sortCol > tbl.Columns.Count Then sortCol = 1
    colStr = InputBox(U("\u8BF7\u9009\u62E9\u6392\u5E8F\u4F9D\u636E\u5217\u5E8F\u53F7\uFF08\u9ED8\u8BA4\u4E3A\u5F53\u524D\u6240\u5728\u5217\uFF09\uFF1A") & vbCrLf & colList, _
                      U("DFM \u5DE5\u5177\u7BB1 - \u591A\u7EF4\u6392\u5E8F\u5411\u5BFC (1/2)"), CStr(sortCol))
    If StrPtr(colStr) = 0 Then Exit Sub
    sortCol = Val(Trim(colStr))
    If sortCol < 1 Or sortCol > tbl.Columns.Count Then sortCol = 1

    dirStr = InputBox( _
        U("\u8BF7\u9009\u62E9\u6392\u5E8F\u65B9\u5F0F\uFF1A") & vbCrLf & _
        U("  1 = \u5347\u5E8F\uFF08A-Z / 1-9\uFF0C\u7A7A\u503C\u5728\u540E\uFF09") & vbCrLf & _
        U("  2 = \u964D\u5E8F\uFF08Z-A / 9-1\uFF09") & vbCrLf & _
        U("  3 = \u6309\u5F53\u524D\u5355\u5143\u683C\u989C\u8272\u7F6E\u9876"), _
        U("DFM \u5DE5\u5177\u7BB1 - \u591A\u7EF4\u6392\u5E8F\u5411\u5BFC (2/2)"), "1")
    If StrPtr(dirStr) = 0 Then Exit Sub
    dirVal = Val(Trim(dirStr))

    SaveUndoSnapshot ws, U("\u591A\u7EF4\u667A\u80FD\u6392\u5E8F")
    Application.ScreenUpdating = False
    ws.Sort.SortFields.Clear
    Set sortRg = ws.Range(ws.Cells(hdrRow + 1, tbl.Column + sortCol - 1), ws.Cells(tbl.Row + tbl.Rows.Count - 1, tbl.Column + sortCol - 1))
    If dirVal = 3 Then
        If ActiveCell.Interior.ColorIndex = xlNone Then
            Application.ScreenUpdating = True
            MsgBox U("\u5F53\u524D\u5355\u5143\u683C\u672A\u8BBE\u7F6E\u586B\u5145\u5E95\u8272\uFF0C\u65E0\u6CD5\u6309\u989C\u8272\u7F6E\u9876\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
            Exit Sub
        End If
        Dim sf As SortField
        Set sf = ws.Sort.SortFields.Add(Key:=sortRg, SortOn:=xlSortOnCellColor, Order:=xlAscending, DataOption:=xlSortNormal)
        sf.SortOnValue.Color = ActiveCell.Interior.Color
    ElseIf dirVal = 2 Then
        ws.Sort.SortFields.Add Key:=sortRg, SortOn:=xlSortOnValues, Order:=xlDescending, DataOption:=xlSortNormal
    Else
        ws.Sort.SortFields.Add Key:=sortRg, SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
    End If
    With ws.Sort
        .SetRange tbl
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With
    Application.ScreenUpdating = True
    RegisterUndoAction
    Exit Sub
ErrSrt:
    Application.ScreenUpdating = True
    MsgBox U("\u6392\u5E8F\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_OneClickChart()
    Dim ws As Worksheet, dataRg As Range, hdrRow As Long
    Dim typeStr As String, typeVal As Long, xlT As XlChartType
    Dim chObj As ChartObject, chLeft As Double, chTop As Double
    Dim pal(1 To 5) As Long, sIdx As Long
    On Error GoTo ErrCh
    Set ws = EnsureActiveWorksheet(U("\u4E00\u952E\u56FE\u8868"))
    If ws Is Nothing Then Exit Sub
    If TypeName(Selection) = "Range" Then
        If Selection.Cells.CountLarge > 1 Then Set dataRg = Selection Else Set dataRg = GetSmartTableRange(ws, hdrRow)
    Set dataRg = PromptPickTableRange(U("\u591A\u7EF4\u6392\u5E8F"), dataRg, 2, 1)
    If dataRg Is Nothing Then Exit Sub
    Set ws = dataRg.Worksheet
    Set dataRg = PromptPickTableRange(U("\u667A\u80FD\u7B5B\u9009"), dataRg, 2, 1)
    If dataRg Is Nothing Then Exit Sub
    Set ws = dataRg.Worksheet
    Else
        Set dataRg = GetSmartTableRange(ws, hdrRow)
    End If
    Set dataRg = PromptPickTableRange(U("\u4E00\u952E\u56FE\u8868"), dataRg, 2, 2)
    If dataRg Is Nothing Then Exit Sub
    Set ws = dataRg.Worksheet

    typeStr = InputBox( _
        U("\u8BF7\u9009\u62E9\u8981\u4E00\u952E\u751F\u6210\u7684 Apple \u98CE\u683C\u56FE\u8868\u7C7B\u578B\uFF1A") & vbCrLf & _
        U("  1 = \u7C07\u72B6\u67F1\u5F62\u56FE\uFF08\u9002\u5408\u5DF2\u6C47\u603B\u5206\u7C7B\u6570\u91CF\u5BF9\u6BD4\uFF09") & vbCrLf & _
        U("  2 = \u6298\u7EBF\u8D8B\u52BF\u56FE\uFF08\u9002\u5408\u65F6\u95F4/\u9636\u6BB5\u8D8B\u52BF\uFF09") & vbCrLf & _
        U("  3 = \u73AF\u5F62 / \u997C\u56FE\uFF08\u9002\u5408\u5355\u5217\u5360\u6BD4\u5206\u6790\uFF09") & vbCrLf & _
        U("  4 = \u6761\u5F62\u5BF9\u6BD4\u56FE\uFF08\u9002\u5408\u957F\u540D\u79F0\u6A2A\u5411\u5BF9\u6BD4\uFF09") & vbCrLf & _
        U("  5 = \u5206\u7EC4\u805A\u5408\u5360\u6BD4 + \u7D2F\u8BA1\u6298\u7EBF\u7EC4\u5408\u56FE\uFF08\u81EA\u52A8\u5408\u5E76\u91CD\u590D\u65E5\u671F/\u5206\u7C7B\uFF09"), _
        U("DFM \u5DE5\u5177\u7BB1 - \u4E00\u952E\u667A\u80FD\u56FE\u8868"), "5")
    If StrPtr(typeStr) = 0 Then Exit Sub
    typeVal = Val(Trim(typeStr))
    If typeVal = 5 Then
        Call Excel_CreateGroupParetoChart(ws, dataRg)
        Exit Sub
    End If

    Select Case typeVal
        Case 2: xlT = xlLineMarkers
        Case 3: xlT = xlDoughnut
        Case 4: xlT = xlBarClustered
        Case Else: xlT = xlColumnClustered
    End Select

    pal(1) = RGB(0, 113, 227)
    pal(2) = RGB(52, 199, 89)
    pal(3) = RGB(255, 149, 0)
    pal(4) = RGB(175, 82, 222)
    pal(5) = RGB(255, 59, 48)

    chLeft = dataRg.Left + dataRg.Width + 18#
    chTop = dataRg.Top
    Set chObj = ws.ChartObjects.Add(Left:=chLeft, Top:=chTop, Width:=460#, Height:=280#)
    With chObj.Chart
        .ChartType = xlT
        .SetSourceData Source:=dataRg
        .HasTitle = True
        .ChartTitle.Text = ws.Name & U(" \u2014 \u6570\u636E\u53EF\u89C6\u5316\u5206\u6790")
        .ChartTitle.Font.Name = FONT_MAIN: .ChartTitle.Font.Size = 11.5: .ChartTitle.Font.Bold = True
        .ChartTitle.Font.Color = C_NAVY
        .Legend.Position = xlLegendPositionBottom
        .Legend.Font.Name = FONT_MAIN: .Legend.Font.Size = 9
        .ChartArea.Format.Line.ForeColor.RGB = RGB(229, 229, 234)
        .PlotArea.Format.Line.Visible = msoFalse
        On Error Resume Next
        For sIdx = 1 To .SeriesCollection.Count
            .SeriesCollection(sIdx).HasDataLabels = True
            .SeriesCollection(sIdx).DataLabels.Font.Name = FONT_MAIN
            .SeriesCollection(sIdx).DataLabels.Font.Size = 8.5
            If xlT <> xlDoughnut And sIdx <= 5 Then
                .SeriesCollection(sIdx).Format.Fill.ForeColor.RGB = pal(sIdx)
            End If
        Next sIdx
        On Error GoTo ErrCh
    End With
    Exit Sub
ErrCh:
    MsgBox U("\u751F\u6210\u56FE\u8868\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub


Private Function GetGACIILogoBase64() As String
    Dim s As String
    s = s & "iVBORw0KGgoAAAANSUhEUgAAAIoAAABSCAMAAAC8NLwUAAAAwFBMVEX////+///+//3//v/+/v7//f7//vz+/fv+/fn//Pz/+P39"
    s = s & "///9//78//78//v8/v79/f39/fr8/Pv9+Pv6/v36/vn7+/v69/n3/Pr19PTy9PTz8PPz4/Ho5unZ2drlx9/htdfAwceyrLLHnb6Z"
    s = s & "mJm2er2IcrpegtZpeMx1beJzaZzLSq+5T7nuNaDUQK+iW8WaXMuqU8SNYMpdW1pMS0s/PT04NDMyMzIyLy8vLi0tLSwzKywtKyor"
    s = s & "KyouKCgmJiXDDDMhAAARqklEQVR42u2aCXOi2rbHAdkoRGZkkEkEczqmu9MdnKPx+3+r+18bUDT2uefVffWqXtVdVUk2qPBj7TUb"
    s = s & "Qfiv/Ff+f4o9nPhBvvhO8kqyCHzXd8z8548fP15nSRi6mudZA0kUdVEfj/0oTVPfFGVZFoI0jR3HMseeYzu+HadpoLq+NZlMwkkY"
    s = s & "jp9k0zCMiQ8RLN+RLdPQPf3J9C2H4VMeJMTFriyWE8wWv/solu8NG5QfP8skDDTHM9mYi+mLWV0vw+ajUV1X7VWcoS3M6zpVFYkO"
    s = s & "pcnE7z2ubck3zy92i2lV15ezI0vLF2+/f/dQTMvsUH78KOPQUzzPbFDGnlCsz7WfcsnWp2XMV7HtOEJ13BRpJ/H0skwjRbbitCdR"
    s = s & "1C6K1fmKMlGTjqRDgSaHrEN5nYWeNZx4LYopzHH/tG5ks181i8p2bKG6HELmxWW5zKD7ed2T4vLi9ri8ogQlSG5QoBVF7VB+LBJY"
    s = s & "wsRoUSyh2h6qbH3+/Pw8Hve73eF0On581EPFJsgjTuLw43NXzfeHw+EDbzuvgCJXJ8gnyfG8nc83n8fmYFddUbhSblB8aGWYv7Yo"
    s = s & "P2eaNepppTrt59katzzsINvtbodb18rQVrLVac9v0KKcgEJYhGJVhz1/J53YzOfrY7P+2BQXlGD2TCi/b1EU44LyowyckdFpZezX"
    s = s & "520BFDzQx/Fjt93vOYog2ba0hB64TkBDWjmRVo4tyvmw3/MXOcqmRfms4ysKV8oNiuOY7OmK8jOBe1otiZDWp3WWrblKdh+7Rj5q"
    s = s & "CXZrZ/V2t+d32G0IBS9sdjvaINmpTlvS4G632UAT8/WejrbbVRFcUJLnK8r3FmVoMnZF+THTwonTkEhCsTrVaTonqar1R92sCsn2"
    s = s & "nZGbzef158eSThXz07qixZLbipPNe5JejrLIu6DkLcrvP6OUQLloZb4+1IETOL7ju/H6Yym4zHHcwA/wMUcZOtX5Y+4ylUXVCQhs"
    s = s & "oFaE4siBI/u+w1Q/GKhOYDk+YiRcdeybF5Ti+Q3SY2lQ5B7KK7ZMbkngQPvKsRC/BozFK6Aw0VRV3w8cezh0Bb86b+aqwFjAEZjg"
    s = s & "z+mvZcWkuqyap0FRFZHjC7IFHt/roZTvv379euttEbcVua+V10T322g7hqls577lW7gQUD6XAiDlgaXYQ4lrffm54RuUtSgORxGE"
    s = s & "dHWuEHnWWVSfl7HAo69oiuPx0wVlwVF6LKVrw2ytHsqPxPM4ijiGqRw2BVcva1EoMcmWbQ9xo+OuddgNzJYQzD7KEipdZ3F9vngN"
    s = s & "XVT/Mwqc2fGsvlZ+5MiHHEX0EVW+oOhjCa6sAOXz0Pko4srpjyjLPop0QXknlF89L1pomuZq2g3KE0U40xOFrD4ftoXl+4zBNFO+"
    s = s & "QU+4HDZIEqrd57FDabUi/2coOZfZ688rysAxsA3eeFrtTnug8EQ7GESE0mZm2qD9+UyhlmIctPLZQ5H/jKL3UK479HvRSGO/PRTm"
    s = s & "ULT1uVJgK06aNbL+XLbLWOFFQr0itfB0yDfoH6CMv6BwllmSJCijeNT9Cbmg8MCPWgVZBij+vMnAq81u3WbYDEUJ6oBsSVqpKP9T"
    s = s & "XBFlpOQ+ym5zY7ZUeoh3KI1a3hBXmTb7zjGuKD/zAUcxhWx1OJy2BWLGmfYCtz3wxRlJbegMFaVYUZ4h4wirBqGNK0K8XFWktwzV"
    s = s & "UjXFCzI5s2n63j3KrwYlDL0wLu9YgNIUCUA5bXYcZb/nyQaFAF+sgYIQl9Wn02bz+VHHFnxtVQiOEDXRVojiNMavOAiwcIQmsJie"
    s = s & "ZZl9lPcrSoCaNEhoi25QhA5lXS/X2wIh9dD4yhHVChafhDKMCpCclhVCS53F1WnHc1DNtSIHvmyRjcWUMrryUgyLav4V5Y1Q3BGb"
    s = s & "TNzZ99ZWblGwQfW82sBWqsPmVqAABenp84D7ZsiIH6sKzkaZeHsg87UcfrNqzTdN8DoPTutDfYNCMGS4sJUJU1BiXreoRSFbMf1x"
    s = s & "Oo8qbJCfVfM7SQ2F6rvjprIDhLoPpOfN6bBHgbU/w6Ydi2cFZA3+yazLzNV6/ycUd8IYFd43O3TRCpKeQFqxPP2uhZGQu/HSab9M"
    s = s & "HSddYouqYo0qjoSnnKDakhwOqFc2a9QrjTa3SK5fUDgMbIUxe6JpZZ+FzNYjEs9HSN3sCjMMyfb9EIJ9R452Qgco+3WVKrYzTKvN"
    s = s & "B0rxE5fztrIlsmLOhSrzhIQ6X/OgjOPt1VZe3l9eLiwzN/RsWK5GlntBeb1oxXQoNBS+5z2ZpmjFy7qSTGswGEiGIQnzZRH4yEaq"
    s = s & "Ghd1pXRVPfCQxlHbkuD34UQFZYOy36+uLdnLSx9Fm3hDezLxKLhczOXizOOxwTcIjZ1OPVG8Oi0FSYZWCEVJY98mUV0XjZLvt61P"
    s = s & "7KODtHgoOuz2J/zZA4XC0iepLH6E8uttlsRxksD1g6tafkIrg9EDFBMohx6KVFR/kBR1Eu+DVvvt6rYPqtLwBuWlM93FolyU5Yyk"
    s = s & "F1u6Dbqi6LooourhKI2ABHt35tZxPH6SjeAH0ed4bOIKqSiu9k3/OL20jpH/CKVxo7dFlxN7G8S6PqgxW2va5MACrtis4DcMznzc"
    s = s & "U4cGACIiIz1SI8IDv0/xBIadUS8ttXFFklEP/g1KyeUOxeijIAGQJ67XaC7W3C1rR3WoittTJDk2wlFwzIsFXttyFFoEgswFZemV"
    s = s & "pEHpdohi7hXlYrj3WhlkFDP2+9O+bfE+6gGh7KCOM5dTK4TEoy1rMvNhnaUoEiJSEaHQzx9QkIoW3FRm5feuUvj5eo8iEApgqJBt"
    s = s & "atla4Cib5Veb5Tlo8BWFq+UmTr7cq+Ufo+xPu6tWGLIML4xidERBELWCFc/M6qCp+A9UOp2A0u7Q36H8uqJcWB6grCiKbzb7HY/j"
    s = s & "a9gKQ0G5Q2sRcXPsrq4ITT+kCv8ByuxvUJzppaBE08o9KKBRz7ZGf3ovy04rn/8Q5crSldl9lLtoa4X+WNdNkzcfFlNV10fHIlQI"
    s = s & "WftdE9/JfXiY3+05CrugNLZiNXKD89JnuUXhPvT6CMX3Lc/zGhSmusTiDKlc3DdOfOwciJBObW170QqhdEp+pJULyyOUu2grW544"
    s = s & "1i8oJI46jOb1cd9ogwtR0d+HKGIzw3rgzDcoSZrnyaybLBCKfIsysJ7Epw5l0LCo02i+5WG2SS7/RistCrXeD1AalvdFwmXWDVwe"
    s = s & "aIVZpmyaQFl3WkGv6ERVvV/Vy066hLciWxEfb5CFlB38W5T8rY9i3NmKB5TWbBlDvYLiiWxlXaS3giTInVkc8Ka2pxVKp+i9UQU8"
    s = s & "QnlpUahQaFG+vxLNFcVqMrMp8jFwfG1Umao0Xc5UaQTxTVGGihRcUXpaEceiKCEpRvPqWlC+/HWrlvcSETII3Pztd4tCWuGlUhtX"
    s = s & "0Kh2VfL6o24DSToYkjMXaHR4uA1ivkL91PRBVsZR9m2j2qVmVJ2rC8pf9ygLXMe/QxE9qUGhSoD6oG1TJe+RmXm0RfMxpBBXL6+D"
    s = s & "43a5PjVjQSqoW62si6xNUMv1ru6h3LEsAhcPc68V6TK23XYt2f6wO+4On8cadcCa+iBCqdtihRyp8aDdsabSCa3TnGslWtIIec3b"
    s = s & "yt2+X/E/QnE1X21RuOnmon4ZCzYoJzRbiKTIzXvcfneg7lBA54Mg1wkt+Uj1XKcCKv4zNEdaQRNNKCc+Zd32K/4blBduK0DRWN4N"
    s = s & "/qGYXDTuUM5Ni0OdBMWRM0fJVkce0po6BQpq410FfwU9iAgFVsNROO+2X/E/QtHuUQRncPm2YbUqgvl6tV6vIPS7+QJBGDo2yrhL"
    s = s & "BYdzzZJ38bJVrfH41WmT+VFFzQfRogTeVkEf5Zal1NSvKFarFZ2+fpmG6ReJ7KGtxF/zMnWlgesIVjGPLHRKy8zy03lWLLlhL5fz"
    s = s & "2PsTyst7oY2AQrbSsfRR0HZ4HloyXdefIPwLKsg0VhwbfaEiSV3VxKOLgOinUiXNJwkClVTk4sE0wrI5Em9Q/uop5Tl3gTIazXrj"
    s = s & "uSvK2NRNLpSYgWOCZDqVp4BBPBtyUS4gisIYkwVLF4VrLcDLa8czKd56pjn+E8rL+3MSjNSvKNL4VghnStEXKMhpQImGXwUkA1ke"
    s = s & "60/9sgRrGjHymaep92Zx9yiL2A1UmEt5g2IID0imPLVOCUWZTqNpe39F4QpSlIZFlizd/ILSXgbxX79F6e1Q4brQCnPLdtr+u0F5"
    s = s & "qJUpz/JTXFtRgDK9oDTSagWlzbhfOt6h3GnlyvKcAgXGkiyaQVSDco0rfZlyhfCiUBoOcTR9vEGSblqPUW6Hpbco3woUqaORyhqU"
    s = s & "txbl6SHK+AblEcs/QbnfoJbl2yIxPMUGSv7cofzmWuk2SCdDk8aUqHWpYZHlAUd5wPIHlIE0tngZ93RT3/ZRvs1Ty55MRr6mzd67"
    s = s & "uTK3la5I0E3JsiVTlJmg6xKLY17ByRKjmT8sOIpGtj1UVcseDkdYWhaTmWgY+hjvkykODQSJKQgFY1Eam7xY/4JCLEXqD+lrfFUL"
    s = s & "yqabb1EGun5RqBEahoRg8PQkSmocO82TM5Xh5kCxbShVHTYok4n5BEeWpKex4/i+bw6oTbMdEPAqzp4gXn5F+etbEYYT+vhkBFPp"
    s = s & "BgtgWeSsQ5GGxgTvsiUemHRvGnuWJA0GpjeZ4N6jSEHMxRWwObZl+1h5CCrSQDC9MPQsNhCaGbbDUXS83iuz+yi4nm0bk9FokD/3"
    s = s & "URImdSgj2wvJJnRxMACKN51i74AS4gEgQxsxyZmEQDF0y3GwR4b+hOJXxhNYKqM7Qjkoyp/0sWTgoYaPtPJXgetZtgEWrXzvfSMC"
    s = s & "FKWtbaHcmAQwAtMCN4pj5KMBCyLVDcg4HPo2KZiMQCJrJKplANtSLfRtrkRfObooE10faUPyQ1jlNTMXV2OBVjxrZAKF9uc65F5o"
    s = s & "qt2Neiz0SLPUBcoTi9EtaVHs6Y6W5jTDU6zJUEvQRKWjkWExLUfrDY0a5tjEx/JE1iWZubRMmenpYpCVZXmtV7IbFMMYmabN8t4w"
    s = s & "9/dbqbmj1pn1aUbTOtdEbDXT2azMk3hqOgFOzsuY6ROW0CwvG41Aos1wp1yTdd0Li3k5z0zPkFhAvWeqQZlCzN9wQUl7G2SMCMWT"
    s = s & "4vK9N4Z6m2mOfUXJZ3kZhAZCCkgWM6DILOazxMQzbSOhgUgytA2zj+JDaegAPEvVkhKnZ4H1FWV6gzI2bNG0suf+iPst8Se62PZB"
    s = s & "MW40K90Q9qqVeV4mAbzIjaGVWZ544dCjy+e5pkim1aDAzqRxkGLX0sCCxaQ0cyzxXu/pHqW4QTFl24zn79fBwtvbIqB9bVBEfBob"
    s = s & "FHhSFCdViXVqTmPm5rjmLAaK7kJr+cxVFKlDkQxJSOmtBUxcASsk1+Db4h3K5LpDxWSkm+oozJ57M45fbzn9g1H3Tz1T3CefwTHj"
    s = s & "OCu5rXgePIr2Jw88XzVJQdgVVVU8l8w21XQD9UxObw08zwinZCuJH4aGhCfADl//weiqlgIByXP89Plbb36KxlVjT/pTgyI3WtF8"
    s = s & "Ad3sLMH1A1OP4mi2KBEImTSyArKEPACKzD1opnoG80xCyVEqSR5RlSlQLDmg13soZnqD4sfzb9dR7vuv59xCkumirag1KCaKNzaj"
    s = s & "h4p1j8VaDgMCij5ytBketIyAIjAyK+jUUDyzgDILBH6mR7CwMkF5bLNsjkuU1w0ahUUfJW1IOpT3MvZkxrr2XddmpIwQtgIPShJy"
    s = s & "IB1uy1EGmmmL3JlnvqIqTEvImbQhNigpk1laxGyg0BYjBLmeMVRjPlTqoVy2qAiNMGtJWpTnMoFWmTWZtmVODJC8dC2gaNyZU3g1"
    s = s & "mS2hMN226PZlgipSQdzhxswkhaXkbDnCneJF/GxgGrBrRMs8uBmCtXopvLR4/nYz4pi104+oGYIKQpwGsACNzjAyhTyhFwYUTZrH"
    s = s & "ExNcX6OVl/JJp0trF9xQnsDfS6rgZwMEyGbFZUCTEo8yXByaQXwnWve2jsXymeu6jE4MXC2GxVKyFfj/MTRthIWX+UVFkych1twm"
    s = s & "CpAUmxvSaIinaNVllsv+p//fGF30cjnx4OT/iUT3t8XR/yLJvwAxIWq79RO1gQAAAABJRU5ErkJggg=="
    GetGACIILogoBase64 = s
End Function

Private Function GetInternalStampBase64() As String
    Dim s As String
    s = s & "iVBORw0KGgoAAAANSUhEUgAAAG4AAAAqCAMAAABlTJ6zAAAAYFBMVEX//////Pz/+fn/9PT/8PD/6Oj/3Nz/z8//w8P/s7P/oqL/"
    s = s & "lJT/jo7/ior/fn7/cHD/bGz/a2v/ZWX/W1v/UlL/R0f/PDz/Ly//Jyf/IiL/FRX/CQn/AwP/AgL/AQH/AAAahjubAAADyElEQVR4"
    s = s & "2u2XaZPbLAyADZj7ijlt8Ib//y9fOd0ju7Ntk5m675dqMhnuxyAJiWn6XwQLVcY5si1K4k+wmYlt7G09RfoYXdN7nIGmFsU5B+fW"
    s = s & "9WUETt7qlMfRk6In6YkQ5kuv9q0u6+gRn2kZiOdreauk1iNH55qia++4MSI7mTbJnD9wHp/taLNydzjyrY4Zfd00munH9hGlGDHy"
    s = s & "6kFcwE8wir/O+SJC/w4nqmO39SemPZu4SylrPNEYxVy4WByebA2uBKWLZz/m8PpW+rqY+SVuplSNJCidsXCp1OhTzaVdMNHbtvg9"
    s = s & "pq2IKXSvWmAStD8hQjBzo4mJzPhJHI714kfROhbJ3LaW5nRpRc3Mrb360HMIjk5hlNxrSCOwibrg4zZG8stFkCdxuXk1ViddV8KV"
    s = s & "kov361YUlaXtwOspt4wBl2MvLtxwJrf9BW6svgWOn8TBWaVsY0hdUaFBhErK1IXy1EdLLwX2CrgeTI/SHDhEGXSBrJaSZw8zteoo"
    s = s & "kX7tCrs1utWo6JZi4ZhbDZdNCqfRtIyy9Gz8gbs584FL/GlTAZw7DoQHwIU9ebCJXJKcjx4wj6I5JVikYn6Yyg1H82i57pt9Hpf3"
    s = s & "m1/K0hVRwdlFquwPC8C5r3FxNTsLuxZU9YtwI8KOkEnJMulKYs/ikPbyhlscx3gGmbgWx36R8ovG2HjnXBAT5k4K6494grQEb0dI"
    s = s & "6m/uxN/4Hca3KZjgt6notYSg7eg4BN2aEcY3S3wfgJ528z8t/3B/A4cYYw/kLZgydpgMO4YzNn+KXJ/rv8TNS0n6IzD8DEdVLOBf"
    s = s & "NJTkdEr3aRwPqcpHcdi1xMDVwN0IUQY+c54RoXCJUGhEEFwg2mLYluzg20RDosNDOIow5tZFVRrmYd3pFidmjFKGq5gkgxtaMGWV"
    s = s & "tA7+DMdMKUknJDZgYNkuM/UQiJnSxxgruTD5cRw6cHNp29aoTJ5FKFUGgQcCd9tqU7O0vCkAHTiieqDUezbblmzYel0hLMYncRCA"
    s = s & "cuqzCI6kvcZl5qVyorbidkWYlDvgRHvHLRdGQJfa1peUWpHhah/FkaUXwSCc5S5lzNJULxU322ZF6MW/XJhZw3URwjWI5xAVolbB"
    s = s & "UCqlzRludBWiz2Ohj1rmJQVYOTobnTQpIOGjlSHG4EJyoE3GbIzJ2QSKvZ1GDvDkAPtIEjFom+ELopc/z8Tc6V5+l2e2UU57j3yT"
    s = s & "RYc2qvh7bwRI7M59ASHC0igfaoQcQ554S7NS+x1ucuMKDpz9coL4skGuW++tg6llH+O6nyLXsa+GT//kT8t/9Y1sZWI0o8QAAAAA"
    s = s & "SUVORK5CYII="
    GetInternalStampBase64 = s
End Function

Private Sub InsertBase64PngToRange(ByVal ws As Worksheet, ByVal b64Text As String, ByVal targetLeft As Double, ByVal targetTop As Double, ByVal maxW As Double, ByVal maxH As Double, ByVal shpTag As String)
    Dim xmlDoc As Object, node As Object, stm As Object
    Dim binData() As Byte, tmpPath As String, shp As Shape
    Dim scaleR As Double
    On Error GoTo CleanExit
    Set xmlDoc = CreateObject("MSXML2.DOMDocument")
    Set node = xmlDoc.createElement("b64")
    node.DataType = "bin.base64"
    node.Text = b64Text
    binData = node.nodeTypedValue
    tmpPath = Environ$("TEMP") & "\" & shpTag & "_" & Format(Timer * 100, "0") & ".png"
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1
    stm.Open
    stm.Write binData
    stm.SaveToFile tmpPath, 2
    stm.Close
    Set shp = ws.Shapes.AddPicture(Filename:=tmpPath, LinkToFile:=msoFalse, SaveWithDocument:=msoTrue, Left:=targetLeft, Top:=targetTop, Width:=-1, Height:=-1)
    shp.LockAspectRatio = msoTrue
    If shp.Width > 0 And shp.Height > 0 Then
        scaleR = maxW / shp.Width
        If (maxH / shp.Height) < scaleR Then scaleR = maxH / shp.Height
        shp.Width = shp.Width * scaleR
        shp.Left = targetLeft + (maxW - shp.Width) / 2#
        shp.Top = targetTop + (maxH - shp.Height) / 2#
    End If
    shp.Placement = xlMove
    On Error Resume Next
    Kill tmpPath
CleanExit:
End Sub

Public Sub Excel_InsertMeetingMinutes()
    Dim ws As Worksheet, fCell As Range
    Dim r0 As Long, c0 As Long, maxEndCol As Long
    Dim i As Long, firstAddr As String, kwd1 As String, kwd2 As String, hdrCellAddr As String
    Dim prevScreen As Boolean, logoW As Double, logoH As Double, stW As Double, stH As Double
    On Error GoTo ErrMtg
    If ActiveSheet Is Nothing Or TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set ws = ActiveSheet
    If ws.ProtectContents Then
        MsgBox U("\u5F53\u524D\u5DE5\u4F5C\u8868\u5DF2\u4FDD\u62A4\uFF0C\u65E0\u6CD5\u65B0\u5EFA\u4F1A\u8BAE\u7EAA\u8981\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    InitDFMEventListener
    kwd1 = U("\u4F1A\u8BAE\u8BB0\u5F55\u8868")
    kwd2 = U("\u7EAA\u8981\u5185\u5BB9")
    maxEndCol = 0
    ' Detect existing meeting minutes blocks on current sheet
    On Error Resume Next
    Set fCell = ws.Cells.Find(What:=kwd1, LookIn:=xlValues, LookAt:=xlPart)
    If Not fCell Is Nothing Then
        firstAddr = fCell.Address
        Do
            If fCell.Column + 3 > maxEndCol Then maxEndCol = fCell.Column + 3
            Set fCell = ws.Cells.FindNext(fCell)
            If fCell Is Nothing Then Exit Do
        Loop While fCell.Address <> firstAddr
    End If
    Set fCell = ws.Cells.Find(What:=kwd2, LookIn:=xlValues, LookAt:=xlWhole)
    If Not fCell Is Nothing Then
        firstAddr = fCell.Address
        Do
            If fCell.Column + 3 > maxEndCol Then maxEndCol = fCell.Column + 3
            Set fCell = ws.Cells.FindNext(fCell)
            If fCell Is Nothing Then Exit Do
        Loop While fCell.Address <> firstAddr
    End If
    On Error GoTo ErrMtg
    ' Leave 1 blank top row and 1 blank left column (start at B2 = row 2, col 2)
    r0 = 2
    If maxEndCol > 0 Then
        ' Leave 1 blank separator column after the rightmost existing meeting record
        c0 = maxEndCol + 2
    Else
        If ws.UsedRange.Cells.CountLarge = 1 And IsEmpty(ws.UsedRange.Cells(1, 1).Value) Then
            c0 = 2
        Else
            Set fCell = Nothing
            On Error Resume Next
            Set fCell = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
            On Error GoTo ErrMtg
            If Not fCell Is Nothing Then c0 = fCell.Column + 2 Else c0 = 2
            If c0 < 2 Then c0 = 2
        End If
    End If

    SaveUndoSnapshot ws, U("\u65B0\u5EFA\u4F1A\u8BAE\u7EAA\u8981\u8868")
    prevScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False

    ' Top/Left margin & separator column width
    ws.Rows(1).RowHeight = 14
    ws.Columns(1).ColumnWidth = 3
    If c0 > 2 Then ws.Columns(c0 - 1).ColumnWidth = 3

    ' Set column widths BEFORE placing embedded LOGO & stamp images
    ws.Columns(c0).ColumnWidth = 11
    ws.Columns(c0 + 1).ColumnWidth = 56
    ws.Columns(c0 + 2).ColumnWidth = 14
    ws.Columns(c0 + 3).ColumnWidth = 12
    ws.Columns(c0 + 4).ColumnWidth = 12
    ws.Rows(r0).RowHeight = 32
    ws.Rows(r0 + 1).RowHeight = 20
    ws.Rows(r0 + 2).RowHeight = 20
    ws.Rows(r0 + 3).RowHeight = 22
    ws.Rows(r0 + 4).RowHeight = 22
    ws.Rows(r0 + 5).RowHeight = 22
    ws.Rows(r0 + 6).RowHeight = 40
    ws.Rows(r0 + 7).RowHeight = 24

    ' Header block (Rows r0..r0+2): LOGO on left + Internal Stamp on top-right + Title below
    ws.Range(ws.Cells(r0, c0), ws.Cells(r0 + 2, c0)).Merge
    ws.Range(ws.Cells(r0, c0 + 1), ws.Cells(r0, c0 + 1)).Value = ""
    ws.Range(ws.Cells(r0 + 1, c0 + 1), ws.Cells(r0 + 2, c0 + 1)).Merge
    ws.Cells(r0 + 1, c0 + 1).Value = kwd1
    With ws.Cells(r0 + 1, c0 + 1)
        .Font.Name = FONT_MAIN: .Font.Size = 14: .Font.Bold = True: .Font.Color = C_NAVY
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ws.Cells(r0, c0 + 2).Value = U("\u4FDD\u5B58\u90E8\u95E8")
    ws.Range(ws.Cells(r0, c0 + 3), ws.Cells(r0, c0 + 4)).Merge
    ws.Cells(r0, c0 + 3).Value = U("\u5404\u90E8\u95E8")
    ws.Cells(r0 + 1, c0 + 2).Value = U("\u4FDD\u5B58\u671F\u9650")
    ws.Range(ws.Cells(r0 + 1, c0 + 3), ws.Cells(r0 + 1, c0 + 4)).Merge
    ws.Cells(r0 + 1, c0 + 3).Value = U("\u4EA7\u751F\u65E5\u671F+1\u5E74")
    ws.Cells(r0 + 2, c0 + 2).Value = U("\u4FDD\u5B58\u65B9\u5F0F")
    ws.Range(ws.Cells(r0 + 2, c0 + 3), ws.Cells(r0 + 2, c0 + 4)).Merge
    ws.Cells(r0 + 2, c0 + 3).Value = U("\u7535\u5B50\u6863")

    ' Embed real GACII company LOGO & Internal Used red stamp images
    logoW = ws.Cells(r0, c0).Width + 46#
    logoH = ws.Range(ws.Cells(r0, c0), ws.Cells(r0 + 2, c0)).Height - 4#
    InsertBase64PngToRange ws, GetGACIILogoBase64(), ws.Cells(r0, c0).Left + 2#, ws.Cells(r0, c0).Top + 2#, logoW, logoH, "DFM_LOGO"
    stW = 88#: stH = ws.Rows(r0).RowHeight - 4#
    InsertBase64PngToRange ws, GetInternalStampBase64(), ws.Cells(r0, c0 + 1).Left + ws.Cells(r0, c0 + 1).Width - stW - 8#, ws.Cells(r0, c0 + 1).Top + 2#, stW, stH, "DFM_STAMP"

    ' Meta rows (r0+3..r0+6)
    ws.Cells(r0 + 3, c0).Value = U("\u4F1A\u8BAE\u4E3B\u9898")
    ws.Range(ws.Cells(r0 + 3, c0 + 1), ws.Cells(r0 + 3, c0 + 4)).Merge
    ws.Cells(r0 + 4, c0).Value = U("\u65F6\u95F4")
    ws.Cells(r0 + 4, c0 + 1).NumberFormat = "yyyy-mm-dd"
    ws.Cells(r0 + 4, c0 + 1).Value = Date
    ws.Cells(r0 + 4, c0 + 2).Value = U("\u4E3B\u6301\u4EBA")
    ws.Range(ws.Cells(r0 + 4, c0 + 3), ws.Cells(r0 + 4, c0 + 4)).Merge
    ws.Cells(r0 + 4, c0 + 3).Value = U("\u5F20\u4F1F")
    ws.Cells(r0 + 5, c0).Value = U("\u5730\u70B9")
    ws.Cells(r0 + 5, c0 + 2).Value = U("\u8BB0\u5F55\u4EBA")
    ws.Range(ws.Cells(r0 + 5, c0 + 3), ws.Cells(r0 + 5, c0 + 4)).Merge
    ws.Cells(r0 + 5, c0 + 3).Value = U("\u5F20\u4F1F")
    ws.Cells(r0 + 6, c0).Value = U("\u4E0E\u4F1A\u4EBA\u5458") & vbLf & U("(\u804C\u7565)")
    ws.Range(ws.Cells(r0 + 6, c0 + 1), ws.Cells(r0 + 6, c0 + 4)).Merge
    ws.Cells(r0 + 6, c0 + 1).Value = U("GACII:\u5149\u5B66") & vbLf & U("\u5BA2\u6237:")

    ' Table header (r0+7)
    ws.Range(ws.Cells(r0 + 7, c0), ws.Cells(r0 + 7, c0 + 4)).Value = Array("No", kwd2, U("\u72B6\u6001/\u65F6\u95F4"), U("\u7C7B\u522B"), U("\u786E\u8BA4\u65B9"))
    With ws.Range(ws.Cells(r0 + 7, c0), ws.Cells(r0 + 7, c0 + 4))
        .Font.Name = FONT_MAIN: .Font.Size = 10: .Font.Bold = True: .Font.Color = RGB(15, 23, 42)
        .Interior.Color = RGB(142, 197, 252)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With

    ' 15 dynamic sequence rows (r0+8..r0+22) - auto-follows when inserting/deleting rows
    hdrCellAddr = ws.Cells(r0 + 7, c0).Address(True, True)
    For i = 1 To 15
        ws.Cells(r0 + 7 + i, c0).Formula = "=ROW()-ROW(" & hdrCellAddr & ")"
        ws.Rows(r0 + 7 + i).RowHeight = 20
    Next i

    ' Styling & alignment
    With ws.Range(ws.Cells(r0, c0), ws.Cells(r0 + 22, c0 + 4))
        .Font.Name = FONT_MAIN: .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(51, 65, 85)
    End With
    ' Keep inner separator between LOGO cell and header title clean like template
    ws.Range(ws.Cells(r0, c0), ws.Cells(r0 + 2, c0)).Borders(xlEdgeRight).LineStyle = xlNone
    ws.Range(ws.Cells(r0, c0 + 2), ws.Cells(r0 + 2, c0 + 4)).Font.Size = 9.5
    ws.Range(ws.Cells(r0, c0 + 2), ws.Cells(r0 + 2, c0 + 4)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(r0 + 3, c0), ws.Cells(r0 + 6, c0)).Font.Size = 9.5
    ws.Range(ws.Cells(r0 + 3, c0), ws.Cells(r0 + 6, c0)).Font.Bold = True
    ws.Range(ws.Cells(r0 + 3, c0), ws.Cells(r0 + 6, c0)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(r0 + 4, c0 + 2), ws.Cells(r0 + 5, c0 + 2)).Font.Size = 9.5
    ws.Range(ws.Cells(r0 + 4, c0 + 2), ws.Cells(r0 + 5, c0 + 2)).Font.Bold = True
    ws.Range(ws.Cells(r0 + 4, c0 + 2), ws.Cells(r0 + 5, c0 + 2)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(r0 + 4, c0 + 3), ws.Cells(r0 + 5, c0 + 4)).HorizontalAlignment = xlCenter
    ws.Cells(r0 + 4, c0 + 1).HorizontalAlignment = xlLeft
    ws.Cells(r0 + 6, c0 + 1).HorizontalAlignment = xlLeft: ws.Cells(r0 + 6, c0 + 1).VerticalAlignment = xlTop: ws.Cells(r0 + 6, c0 + 1).WrapText = True
    ws.Range(ws.Cells(r0 + 8, c0), ws.Cells(r0 + 22, c0)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(r0 + 8, c0 + 1), ws.Cells(r0 + 22, c0 + 4)).WrapText = True

    ws.Cells(r0 + 3, c0 + 1).Select
    Application.ScreenUpdating = prevScreen
    RegisterUndoAction
    Exit Sub
ErrMtg:
    Application.ScreenUpdating = prevScreen
    MsgBox U("\u65B0\u5EFA\u4F1A\u8BAE\u7EAA\u8981\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub


Public Sub Excel_CreateCarrierCalc()
    Dim wb As Workbook, ws As Worksheet
    Dim r As Long, prevScreen As Boolean
    Dim cAppleBg As Long, cAppleInput As Long, cAppleKeyIn As Long, cAppleGreenBg As Long, cAppleCard As Long, cAppleLine As Long
    On Error GoTo ErrCarrier
    If ActiveWorkbook Is Nothing Then Exit Sub
    Set wb = ActiveWorkbook
    prevScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False

    Set ws = CreateUniqueSheet(wb, U("\u8F7D\u5177\u8BA1\u7B97\u5668"))
    ws.Activate
    On Error Resume Next
    ActiveWindow.DisplayGridlines = False
    On Error GoTo ErrCarrier

    ' Apple HIG Semantic Palette
    cAppleBg = RGB(245, 245, 247)
    cAppleCard = RGB(240, 247, 255)
    cAppleInput = RGB(255, 250, 235)
    cAppleKeyIn = RGB(253, 230, 138)
    cAppleGreenBg = RGB(232, 248, 240)
    cAppleLine = RGB(229, 229, 234)

    ws.Cells.Font.Name = FONT_MAIN
    ws.Cells.Font.Size = 9.5
    ws.Cells.Font.Color = RGB(29, 29, 31)

    ' Title & Subtitle (Rows 2-3)
    ws.Range("A2:I2").Merge
    ws.Range("A2").Value = U("\u8F93\u9001\u8BBE\u5907\u8F7D\u5177\u6570\u91CF\u8BA1\u7B97\u5668\uFF08Apple UI \u5B9E\u65F6\u8054\u52A8\u7248\uFF09")
    With ws.Range("A2:I2")
        .Font.Name = FONT_MAIN: .Font.Size = 14: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = C_NAVY
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter: .IndentLevel = 1
    End With
    ws.Rows(1).RowHeight = 10: ws.Rows(2).RowHeight = 32

    ws.Range("A3:I3").Merge
    ws.Range("A3").Value = U("\u5DE5\u827A1\u670948\u4E2A\u5DE5\u4F4D\uFF0C\u5DE5\u827A2\u670924\u4E2A\u5DE5\u4F4D\u3002\u4E24\u79CD\u5DE5\u827A\u53EF\u5355\u72EC\u6216\u540C\u65F6\u542F\u7528\uFF1B\u540C\u65F6\u5168\u90E8\u5F00\u542F\u65F6\u6574\u673A\u8282\u62CD\u4E3A11.5\u79D2\u3002\u6D45\u9EC4\u8272\u5355\u5143\u683C\u4E3A\u53EF\u7F16\u8F91\u53C2\u6570\u3002")
    With ws.Range("A3:I3")
        .Font.Size = 9.5: .Font.Color = RGB(72, 72, 74): .Interior.Color = cAppleBg
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter: .IndentLevel = 1
    End With
    ws.Rows(3).RowHeight = 22: ws.Rows(4).RowHeight = 10

    ' Section 1: Summary Results (Rows 5-13)
    ws.Range("A5:I5").Merge
    ws.Range("A5").Value = U("\u4E00\u3001\u8BA1\u7B97\u7ED3\u679C\u603B\u89C8")
    With ws.Range("A5:I5")
        .Font.Size = 10.5: .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(0, 113, 227): .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter: .IndentLevel = 1
    End With
    ws.Rows(5).RowHeight = 24

    ws.Range("A6").Value = U("\u76EE\u6807\u8282\u62CD")
    ws.Range("B6").Value = 11.5: ws.Range("B6").NumberFormat = "0.0"
    ws.Range("C6").Value = U("\u79D2/pcs")
    ws.Range("D6").Value = U("\u80FD\u529B\u5224\u65AD")
    ws.Range("E6:I6").Merge
    ws.Range("E6").Formula = U("=IF(B6<=0,""\u8BF7\u8F93\u5165\u5927\u4E8E0\u7684\u76EE\u6807\u8282\u62CD"",IF(B17+B21=0,""\u65E0\u6CD5\u5B9E\u73B0\uFF1A\u81F3\u5C11\u542F\u7528\u4E00\u79CD\u5DE5\u827A"",IF(B46>B18,""\u65E0\u6CD5\u5B9E\u73B0\uFF1A\u5DE5\u827A1\u6D4B\u8BD5\u5DE5\u4F4D\u4E0D\u8DB3"",IF(B48>B22,""\u65E0\u6CD5\u5B9E\u73B0\uFF1A\u5DE5\u827A2\u6D4B\u8BD5\u5DE5\u4F4D\u4E0D\u8DB3"",IF(B47>B20,""\u65E0\u6CD5\u5B9E\u73B0\uFF1A\u5DE5\u827A1\u673A\u5668\u4EBA\u4E0D\u8DB3"",IF(B49>B24,""\u65E0\u6CD5\u5B9E\u73B0\uFF1A\u5DE5\u827A2\u673A\u5668\u4EBA\u4E0D\u8DB3"",IF(B6<MAX(B36,B37),""\u65E0\u6CD5\u5B9E\u73B0\uFF1A\u8FDB\u51FA\u6599\u8282\u62CD\u4E0D\u8DB3"",""\u76EE\u6807\u8282\u62CD\u53EF\u5B9E\u73B0"")))))))")
    ws.Range("A6").Font.Bold = True: ws.Range("A6").Interior.Color = cAppleBg
    ws.Range("B6").Font.Bold = True: ws.Range("B6").Font.Size = 11: ws.Range("B6").Interior.Color = cAppleKeyIn
    ws.Range("D6").Font.Bold = True: ws.Range("D6").Interior.Color = cAppleBg
    ws.Range("E6:I6").Font.Bold = True: ws.Range("E6:I6").Font.Size = 10.5: ws.Range("E6:I6").Font.Color = RGB(24, 128, 56)
    ws.Range("E6:I6").Interior.Color = cAppleGreenBg
    ws.Range("A6:I6").HorizontalAlignment = xlCenter: ws.Range("A6:I6").VerticalAlignment = xlCenter
    ws.Rows(6).RowHeight = 26: ws.Rows(7).RowHeight = 8

    ' KPI Summary Grid (Rows 8-13)
    ws.Range("A8").Value = U("\u5DE5\u827A1\u5F00\u542F\u5DE5\u4F4D"): ws.Range("B8").Formula = "=B46": ws.Range("C8").Value = U("\u4E2A")
    ws.Range("D8").Value = U("\u5DE5\u827A1\u542F\u7528\u673A\u5668\u4EBA"): ws.Range("E8").Formula = "=B47": ws.Range("F8").Value = U("\u53F0")
    ws.Range("A9").Value = U("\u5DE5\u827A2\u5F00\u542F\u5DE5\u4F4D"): ws.Range("B9").Formula = "=B48": ws.Range("C9").Value = U("\u4E2A")
    ws.Range("D9").Value = U("\u5DE5\u827A2\u542F\u7528\u673A\u5668\u4EBA"): ws.Range("E9").Formula = "=B49": ws.Range("F9").Value = U("\u53F0")
    ws.Range("A10").Value = U("\u6697\u5BA4\u8F7D\u5177\u5408\u8BA1"): ws.Range("B10").Formula = "=B64": ws.Range("C10").Value = U("\u4E2A")
    ws.Range("D10").Value = U("\u542F\u7528\u673A\u5668\u4EBA\u5408\u8BA1"): ws.Range("E10").Formula = "=B51": ws.Range("F10").Value = U("\u53F0")
    ws.Range("A11").Value = U("\u8F93\u9001\u6D41\u8F6C\u8F7D\u5177"): ws.Range("B11").Formula = "=B60": ws.Range("C11").Value = U("\u4E2A")
    ws.Range("D11").Value = U("\u673A\u5668\u4EBA\u7F13\u5B58\u8F7D\u5177"): ws.Range("E11").Formula = "=B61": ws.Range("F11").Value = U("\u4E2A")
    ws.Range("A12").Value = U("\u5728\u7EBF\u5B89\u5168\u4F59\u91CF"): ws.Range("B12").Formula = "=B62": ws.Range("C12").Value = U("\u4E2A")
    ws.Range("D12").Value = U("\u8F93\u9001\u7EBF\u53CA\u7F13\u5B58\u5408\u8BA1"): ws.Range("E12").Formula = "=B63": ws.Range("F12").Value = U("\u4E2A")
    ws.Range("A13").Value = U("\u5728\u7EBF\u8F7D\u5177\u603B\u6570"): ws.Range("B13").Formula = "=B65": ws.Range("C13").Value = U("\u4E2A")
    ws.Range("D13").Value = U("\u5EFA\u8BAE\u91C7\u8D2D\u603B\u6570"): ws.Range("E13").Formula = "=B66": ws.Range("F13").Value = U("\u4E2A")
    ws.Range("B8:B13,E8:E13").NumberFormat = "0"
    ws.Range("A8:A13,D8:D13").Interior.Color = cAppleCard
    ws.Range("A8:A13,D8:D13").Font.Bold = True
    ws.Range("A13:F13").Interior.Color = cAppleGreenBg
    ws.Range("B13,E13").Font.Bold = True: ws.Range("B13,E13").Font.Size = 11: ws.Range("E13").Font.Color = RGB(0, 113, 227)
    ws.Range("A8:F13").HorizontalAlignment = xlCenter: ws.Range("A8:F13").VerticalAlignment = xlCenter
    ApplyAppleExcelBorders ws.Range("A6:I6")
    ApplyAppleExcelBorders ws.Range("A8:F13")
    For r = 8 To 13
        ws.Rows(r).RowHeight = 22
    Next r
    ws.Rows(14).RowHeight = 10

    ' Section 2: Editable Parameters (A15:D41) & Robot Allocation (F16:I25) + Basis (F27:I36)
    ws.Range("A15:I15").Merge
    ws.Range("A15").Value = U("\u4E8C\u3001\u53EF\u7F16\u8F91\u53C2\u6570\u914D\u7F6E\u4E0E\u673A\u5668\u4EBA\u8D1F\u8377\u5206\u914D")
    With ws.Range("A15:I15")
        .Font.Size = 10.5: .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(0, 113, 227): .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter: .IndentLevel = 1
    End With
    ws.Rows(15).RowHeight = 24

    ws.Range("A16:D16").Value = Array(U("\u53C2\u6570"), U("\u8F93\u5165\u503C"), U("\u5355\u4F4D"), U("\u8BF4\u660E"))
    ws.Range("F16:I16").Value = Array(U("\u5DE5\u827A"), U("\u673A\u5668\u4EBA"), U("\u5EFA\u8BAE\u5F00\u542F\u5DE5\u4F4D"), U("\u914D\u7F6E\u7F13\u5B58\u8F7D\u5177"))
    With ws.Range("A16:D16,F16:I16")
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Interior.Color = C_NAVY
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ws.Rows(16).RowHeight = 24

    ' Parameter Rows 17..41
    ws.Range("A17:D17").Value = Array(U("\u5DE5\u827A1\u542F\u7528"), 1, "1/0", U("1\u8868\u793A\u542F\u7528\uFF0C0\u8868\u793A\u5173\u95ED"))
    ws.Range("A18:D18").Value = Array(U("\u5DE5\u827A1\u6700\u5927\u6D4B\u8BD5\u5DE5\u4F4D"), 48, U("\u4E2A"), U("\u9ED1\u767D\u5DE5\u4F4D\u603B\u6570"))
    ws.Range("A19:D19").Value = Array(U("\u5DE5\u827A1\u6D4B\u8BD5\u5360\u7528\u65F6\u95F4"), 552, U("\u79D2"), U("\u630948 \u00D7 11.5\u53CD\u63A8\uFF1B\u540E\u7EED\u53EF\u66FF\u6362\u4E3A\u5B9E\u6D4B\u503C"))
    ws.Range("A20:D20").Value = Array(U("\u5DE5\u827A1\u673A\u5668\u4EBA\u603B\u6570"), 6, U("\u53F0"), U("\u6BCF\u53F0\u673A\u5668\u4EBA\u5BF9\u5E948\u4E2A\u5DE5\u4F4D"))
    ws.Range("A21:D21").Value = Array(U("\u5DE5\u827A2\u542F\u7528"), 1, "1/0", U("1\u8868\u793A\u542F\u7528\uFF0C0\u8868\u793A\u5173\u95ED"))
    ws.Range("A22:D22").Value = Array(U("\u5DE5\u827A2\u6700\u5927\u6D4B\u8BD5\u5DE5\u4F4D"), 24, U("\u4E2A"), U("\u5F69\u8272\u5DE5\u4F4D\u603B\u6570"))
    ws.Range("A23:D23").Value = Array(U("\u5DE5\u827A2\u6D4B\u8BD5\u5360\u7528\u65F6\u95F4"), 276, U("\u79D2"), U("\u630924 \u00D7 11.5\u53CD\u63A8\uFF1B\u540E\u7EED\u53EF\u66FF\u6362\u4E3A\u5B9E\u6D4B\u503C"))
    ws.Range("A24:D24").Value = Array(U("\u5DE5\u827A2\u673A\u5668\u4EBA\u603B\u6570"), 3, U("\u53F0"), U("\u6BCF\u53F0\u673A\u5668\u4EBA\u5BF9\u5E948\u4E2A\u5DE5\u4F4D"))
    ws.Range("A25:D25").Value = Array(U("\u6BCF\u53F0\u673A\u5668\u4EBA\u6700\u5927\u5DE5\u4F4D"), 8, U("\u4E2A"), U("\u9ED1\u767D\u548C\u5F69\u8272\u5747\u6309\u6BCF\u53F08\u4E2A\u5DE5\u4F4D"))
    ws.Range("A26:D26").Value = Array(U("\u6BCF\u53F0\u673A\u5668\u4EBA\u7F13\u5B58\u8F7D\u5177"), 2, U("\u4E2A"), U("\u9ED8\u8BA41\u4E2A\u5F85\u6D4B\u7F13\u5B58\u548C1\u4E2A\u5DF2\u6D4B\u7F13\u5B58"))
    ws.Range("A27:D27").Value = Array(U("\u5728\u7EBF\u5B89\u5168\u4F59\u91CF\u6BD4\u4F8B"), 0.1, "%", U("\u4F5C\u7528\u4E8E\u6D41\u8F6C\u8F7D\u5177\u548C\u673A\u5668\u4EBA\u7F13\u5B58\u8F7D\u5177"))
    ws.Range("A28:D28").Value = Array(U("\u7EF4\u4FEE\u5907\u4EF6\u6BD4\u4F8B"), 0.05, "%", U("\u5728\u7EBF\u8F7D\u5177\u4E4B\u5916\u7684\u79BB\u7EBF\u5907\u4EF6"))
    ws.Range("A29:D29").Value = Array(U("\u5F85\u6D4B\u8BD5\u7EBF\u957F\u5EA6"), 22, "m", U("\u8F7D\u5177\u5B8C\u6574\u7ECF\u8FC7\u5F85\u6D4B\u8BD5\u7EBF"))
    ws.Range("A30:D30").Value = Array(U("\u5DF2\u6D4B\u8BD5\u7EBF\u957F\u5EA6"), 22, "m", U("\u8F7D\u5177\u5B8C\u6574\u7ECF\u8FC7\u5DF2\u6D4B\u8BD5\u7EBF"))
    ws.Range("A31:D31").Value = Array(U("\u7A7A\u8F7D\u56DE\u6D41\u7EBF\u957F\u5EA6"), 22, "m", U("\u72EC\u7ACB\u7A7A\u8F7D\u5177\u56DE\u6D41\u7EBF"))
    ws.Range("A32:D32").Value = Array(U("\u8F93\u9001\u7EBF\u901F\u5EA6"), 0.3, "m/s", "300 mm/s")
    ws.Range("A33:D33").Value = Array(U("\u5355\u8282\u8F93\u9001\u7EBF\u957F\u5EA6"), 2.4, "m", U("\u7528\u4E8E\u4F30\u7B97\u5F85\u6D4B\u7EBF\u548C\u5DF2\u6D4B\u7EBF\u963B\u6321\u6B21\u6570"))
    ws.Range("A34:D34").Value = Array(U("\u6BCF\u6B21\u963B\u6321\u505C\u7559"), 3, U("\u79D2"), U("\u6BCF\u7ECF\u8FC7\u4E00\u4E2A\u963B\u6321\u4F4D\u7F6E\u7684\u505C\u7559\u65F6\u95F4"))
    ws.Range("A35:D35").Value = Array(U("\u6BCF\u79CD\u5DE5\u827A\u673A\u5668\u4EBA\u6362\u8F7D\u5177\u65F6\u95F4"), 7.5, U("\u79D2"), U("\u542F\u7528\u4E24\u79CD\u5DE5\u827A\u65F6\uFF0C\u6309\u4E24\u6B21\u673A\u5668\u4EBA\u6362\u8F7D\u5177\u8BA1\u7B97"))
    ws.Range("A36").Value = U("\u4EA7\u54C1\u8FDB\u5165\u5360\u7528\u65F6\u95F4"): ws.Range("B36").Formula = "=B6": ws.Range("C36").Value = U("\u79D2"): ws.Range("D36").Value = U("\u82E5\u53EA\u662F\u5230\u8FBE\u95F4\u9694\u800C\u975E\u5B9E\u9645\u5360\u7528\uFF0C\u53EF\u6539\u4E3A0")
    ws.Range("A37").Value = U("\u4EA7\u54C1\u6D41\u51FA\u5360\u7528\u65F6\u95F4"): ws.Range("B37").Formula = "=B6": ws.Range("C37").Value = U("\u79D2"): ws.Range("D37").Value = U("\u82E5\u53EA\u662F\u79BB\u5F00\u95F4\u9694\u800C\u975E\u5B9E\u9645\u5360\u7528\uFF0C\u53EF\u6539\u4E3A0")
    ws.Range("A38:D38").Value = Array(U("\u7A7A\u8F7D\u56DE\u6D41\u963B\u6321\u6B21\u6570"), 0, U("\u6B21"), U("\u5C55\u793A\u53C2\u6570\uFF08\u4E0B\u65B9B55\u9ED8\u8BA4\u630910\u6BB5\u505C\u9760\u8BA1\u7B97\uFF09"))
    ws.Range("A39:D39").Value = Array(U("\u5F85\u6D4B\u7EBF\u963B\u6321\u6B21\u6570"), 9, U("\u6B21"), "")
    ws.Range("A40:D40").Value = Array(U("\u5DF2\u6D4B\u7EBF\u963B\u6321\u6B21\u6570"), 9, U("\u6B21"), "")
    ws.Range("A41").Value = U("\u76EE\u6807\u8282\u62CD\u8F93\u5165\u4F4D\u7F6E"): ws.Range("B41").Formula = "=B6": ws.Range("C41").Value = U("\u79D2/pcs"): ws.Range("D41").Value = U("\u8BF7\u4FEE\u6539\u4E0A\u65B9\u9EC4\u8272\u5355\u5143\u683CB6")

    ws.Range("B17:B26,B38:B40").NumberFormat = "0"
    ws.Range("B27:B28").NumberFormat = "0.0%"
    ws.Range("B29:B37,B41").NumberFormat = "0.0"
    ws.Range("B17:B38").Interior.Color = cAppleInput
    ws.Range("B39:B41").Interior.Color = cAppleCard
    ws.Range("A17:C41").HorizontalAlignment = xlCenter
    ws.Range("A17:A41").HorizontalAlignment = xlLeft
    ws.Range("D17:D41").HorizontalAlignment = xlLeft
    ws.Range("A17:D41").VerticalAlignment = xlCenter
    ApplyAppleExcelBorders ws.Range("A16:D41")

    ' Right Table 1: Robot Allocation (F17:I25)
    For r = 17 To 22
        ws.Cells(r, 6).Value = U("\u5DE5\u827A1")
        ws.Cells(r, 7).Value = r - 16
        ws.Cells(r, 8).Formula = "=IF($B$47=0,0,IF(G" & r & "<=$B$47,INT($B$46/$B$47)+IF(G" & r & "<=MOD($B$46,$B$47),1,0),0))"
        ws.Cells(r, 9).Formula = "=IF(H" & r & ">0,$B$26,0)"
    Next r
    For r = 23 To 25
        ws.Cells(r, 6).Value = U("\u5DE5\u827A2")
        ws.Cells(r, 7).Value = r - 22
        ws.Cells(r, 8).Formula = "=IF($B$49=0,0,IF(G" & r & "<=$B$49,INT($B$48/$B$49)+IF(G" & r & "<=MOD($B$48,$B$49),1,0),0))"
        ws.Cells(r, 9).Formula = "=IF(H" & r & ">0,$B$26,0)"
    Next r
    ws.Range("G17:I25").NumberFormat = "0"
    ws.Range("H17:I25").Interior.Color = cAppleCard
    ws.Range("F17:I25").HorizontalAlignment = xlCenter: ws.Range("F17:I25").VerticalAlignment = xlCenter
    ApplyAppleExcelBorders ws.Range("F16:I25")

    ' Right Table 2: Calculation Basis Summary (F27:I36)
    ws.Range("F27:I27").Value = Array(U("\u8BF4\u660E"), U("\u8BA1\u7B97\u57FA\u7840"), U("\u5F53\u524D\u7ED3\u679C"), U("\u5355\u4F4D"))
    With ws.Range("F27:I27")
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Interior.Color = C_NAVY
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ws.Range("F28").Value = U("\u5DE5\u827A1\u5DE5\u4F4D"): ws.Range("G28").Value = U("\u5DE5\u827A1\u6D4B\u8BD5\u65F6\u95F4 \u00F7 \u76EE\u6807\u8282\u62CD"): ws.Range("H28").Formula = "=B46": ws.Range("I28").Value = U("\u4E2A")
    ws.Range("F29").Value = U("\u5DE5\u827A2\u5DE5\u4F4D"): ws.Range("G29").Value = U("\u5DE5\u827A2\u6D4B\u8BD5\u65F6\u95F4 \u00F7 \u76EE\u6807\u8282\u62CD"): ws.Range("H29").Formula = "=B48": ws.Range("I29").Value = U("\u4E2A")
    ws.Range("F30").Value = U("\u542F\u7528\u673A\u5668\u4EBA\u5408\u8BA1"): ws.Range("G30").Value = U("\u4E24\u79CD\u5DE5\u827A\u542F\u7528\u673A\u5668\u4EBA\u76F8\u52A0"): ws.Range("H30").Formula = "=B51": ws.Range("I30").Value = U("\u53F0")
    ws.Range("F31").Value = U("\u8F93\u9001\u6D41\u8F6C\u8F7D\u5177"): ws.Range("G31").Value = U("\u6697\u5BA4\u5916\u5FAA\u73AF\u65F6\u95F4 \u00F7 \u76EE\u6807\u8282\u62CD"): ws.Range("H31").Formula = "=B60": ws.Range("I31").Value = U("\u4E2A")
    ws.Range("F32").Value = U("\u7F13\u5B58\u8F7D\u5177"): ws.Range("G32").Value = U("\u542F\u7528\u673A\u5668\u4EBA\u5408\u8BA1 \u00D7 \u6BCF\u53F0\u7F13\u5B58"): ws.Range("H32").Formula = "=B61": ws.Range("I32").Value = U("\u4E2A")
    ws.Range("F33").Value = U("\u5B89\u5168\u4F59\u91CF"): ws.Range("G33").Value = U("(\u6D41\u8F6C + \u7F13\u5B58) \u00D7 \u5B89\u5168\u6BD4\u4F8B"): ws.Range("H33").Formula = "=B62": ws.Range("I33").Value = U("\u4E2A")
    ws.Range("F34").Value = U("\u8F93\u9001\u7EBF\u53CA\u7F13\u5B58"): ws.Range("G34").Value = U("\u6D41\u8F6C + \u7F13\u5B58 + \u5B89\u5168\u4F59\u91CF"): ws.Range("H34").Formula = "=B63": ws.Range("I34").Value = U("\u4E2A")
    ws.Range("F35").Value = U("\u5728\u7EBF\u603B\u6570"): ws.Range("G35").Value = U("\u6697\u5BA4 + \u8F93\u9001\u7EBF\u53CA\u7F13\u5B58"): ws.Range("H35").Formula = "=B65": ws.Range("I35").Value = U("\u4E2A")
    ws.Range("F36").Value = U("\u91C7\u8D2D\u603B\u6570"): ws.Range("G36").Value = U("\u5728\u7EBF\u603B\u6570 + \u7EF4\u4FEE\u5907\u4EF6"): ws.Range("H36").Formula = "=B66": ws.Range("I36").Value = U("\u4E2A")
    ws.Range("H28:H36").NumberFormat = "0": ws.Range("H28:H36").Interior.Color = cAppleGreenBg: ws.Range("H28:H36").Font.Bold = True
    ws.Range("F28:F36,H28:I36").HorizontalAlignment = xlCenter
    ws.Range("G28:G36").HorizontalAlignment = xlLeft
    ws.Range("F28:I36").VerticalAlignment = xlCenter
    ApplyAppleExcelBorders ws.Range("F27:I36")

    For r = 17 To 41
        ws.Rows(r).RowHeight = 20
    Next r
    ws.Rows(42).RowHeight = 8: ws.Rows(43).RowHeight = 8

    ' Section 3: Detailed Calculation Chain (Rows 44-66)
    ws.Range("A44:D44").Merge
    ws.Range("A44").Value = U("\u4E09\u3001\u8BE6\u7EC6\u8BA1\u7B97\u63A8\u5BFC\u94FE\u8DEF")
    With ws.Range("A44:D44")
        .Font.Size = 10.5: .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(0, 113, 227): .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter: .IndentLevel = 1
    End With
    ws.Rows(44).RowHeight = 24
    ws.Range("A45:D45").Value = Array(U("\u8BA1\u7B97\u9879\u76EE"), U("\u7ED3\u679C"), U("\u5355\u4F4D"), U("\u8BA1\u7B97\u903B\u8F91"))
    With ws.Range("A45:D45")
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Interior.Color = C_NAVY
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ws.Rows(45).RowHeight = 24

    ws.Range("A46").Value = U("\u5DE5\u827A1\u6240\u9700\u6D4B\u8BD5\u5DE5\u4F4D"): ws.Range("B46").Formula = "=IF(B17=1,ROUNDUP(B19/B6,0),0)": ws.Range("C46").Value = U("\u4E2A"): ws.Range("D46").Value = U("\u542F\u7528\u65F6\uFF1A\u5DE5\u827A1\u6D4B\u8BD5\u5360\u7528\u65F6\u95F4 \u00F7 \u76EE\u6807\u8282\u62CD\uFF0C\u5411\u4E0A\u53D6\u6574")
    ws.Range("A47").Value = U("\u5DE5\u827A1\u542F\u7528\u673A\u5668\u4EBA"): ws.Range("B47").Formula = "=IF(B17=1,ROUNDUP(B46/B25,0),0)": ws.Range("C47").Value = U("\u53F0"): ws.Range("D47").Value = U("\u5DE5\u827A1\u5DE5\u4F4D \u00F7 \u6BCF\u53F0\u673A\u5668\u4EBA\u6700\u5927\u5DE5\u4F4D\uFF0C\u5411\u4E0A\u53D6\u6574")
    ws.Range("A48").Value = U("\u5DE5\u827A2\u6240\u9700\u6D4B\u8BD5\u5DE5\u4F4D"): ws.Range("B48").Formula = "=IF(B21=1,ROUNDUP(B23/B6,0),0)": ws.Range("C48").Value = U("\u4E2A"): ws.Range("D48").Value = U("\u542F\u7528\u65F6\uFF1A\u5DE5\u827A2\u6D4B\u8BD5\u5360\u7528\u65F6\u95F4 \u00F7 \u76EE\u6807\u8282\u62CD\uFF0C\u5411\u4E0A\u53D6\u6574")
    ws.Range("A49").Value = U("\u5DE5\u827A2\u542F\u7528\u673A\u5668\u4EBA"): ws.Range("B49").Formula = "=IF(B21=1,ROUNDUP(B48/B25,0),0)": ws.Range("C49").Value = U("\u53F0"): ws.Range("D49").Value = U("\u5DE5\u827A2\u5DE5\u4F4D \u00F7 \u6BCF\u53F0\u673A\u5668\u4EBA\u6700\u5927\u5DE5\u4F4D\uFF0C\u5411\u4E0A\u53D6\u6574")
    ws.Range("A50").Value = U("\u5F00\u542F\u6D4B\u8BD5\u5DE5\u4F4D\u5408\u8BA1"): ws.Range("B50").Formula = "=SUM(B46,B48)": ws.Range("C50").Value = U("\u4E2A"): ws.Range("D50").Value = U("\u5DE5\u827A1\u5DE5\u4F4D + \u5DE5\u827A2\u5DE5\u4F4D")
    ws.Range("A51").Value = U("\u542F\u7528\u673A\u5668\u4EBA\u5408\u8BA1"): ws.Range("B51").Formula = "=SUM(B47,B49)": ws.Range("C51").Value = U("\u53F0"): ws.Range("D51").Value = U("\u5DE5\u827A1\u673A\u5668\u4EBA + \u5DE5\u827A2\u673A\u5668\u4EBA")
    ws.Range("A52").Value = U("\u4E09\u6761\u7EBF\u7EAF\u8F93\u9001\u65F6\u95F4"): ws.Range("B52").Formula = "=(B29+B30+B31)/B32": ws.Range("C52").Value = U("\u79D2"): ws.Range("D52").Value = U("(\u5F85\u6D4B\u7EBF + \u5DF2\u6D4B\u7EBF + \u7A7A\u56DE\u6D41\u7EBF) \u00F7 \u7EBF\u901F\u5EA6")
    ws.Range("A53").Value = U("\u5F85\u6D4B\u8BD5\u7EBF\u963B\u6321\u6B21\u6570"): ws.Range("B53").Formula = "=B51": ws.Range("C53").Value = U("\u6B21"): ws.Range("D53").Value = U("\u6BCF\u4E2A\u5F00\u542F\u673A\u5668\u4EBA\u5BF9\u5E94\u963B\u6321\u4E00\u6B21")
    ws.Range("A54").Value = U("\u5DF2\u6D4B\u8BD5\u7EBF\u963B\u6321\u6B21\u6570"): ws.Range("B54").Formula = "=B51": ws.Range("C54").Value = U("\u6B21"): ws.Range("D54").Value = U("\u6BCF\u4E2A\u5F00\u542F\u673A\u5668\u4EBA\u5BF9\u5E94\u963B\u6321\u4E00\u6B21")
    ws.Range("A55").Value = U("\u7A7A\u8F7D\u56DE\u6D41\u963B\u6321\u6B21\u6570"): ws.Range("B55").Value = 10: ws.Range("C55").Value = U("\u6B21"): ws.Range("D55").Value = U("\u56DE\u6D41\u76AE\u5E26\u517110\u6BB5\uFF0C\u6BCF\u6BB5\u505C\u4E00\u6B21")
    ws.Range("A56").Value = U("\u963B\u6321\u603B\u505C\u7559\u65F6\u95F4"): ws.Range("B56").Formula = "=SUM(B53:B55)*B34": ws.Range("C56").Value = U("\u79D2"): ws.Range("D56").Value = U("\u4E09\u6761\u7EBF\u963B\u6321\u6B21\u6570\u5408\u8BA1 \u00D7 \u5355\u6B21\u963B\u6321\u65F6\u95F4")
    ws.Range("A57").Value = U("\u673A\u5668\u4EBA\u6362\u8F7D\u5177\u65F6\u95F4"): ws.Range("B57").Formula = "=SUM(B17,B21)*B35": ws.Range("C57").Value = U("\u79D2"): ws.Range("D57").Value = U("\u6BCF\u79CD\u542F\u7528\u5DE5\u827A\u5404\u8BA1\u7B97\u4E00\u6B21\u673A\u5668\u4EBA\u6362\u8F7D\u5177")
    ws.Range("A58").Value = U("\u4EA7\u54C1\u8FDB\u51FA\u5360\u7528\u65F6\u95F4"): ws.Range("B58").Formula = "=SUM(B36:B37)": ws.Range("C58").Value = U("\u79D2"): ws.Range("D58").Value = U("\u4EA7\u54C1\u8FDB\u5165\u65F6\u95F4 + \u4EA7\u54C1\u6D41\u51FA\u65F6\u95F4")
    ws.Range("A59").Value = U("\u6697\u5BA4\u5916\u5B8C\u6574\u5FAA\u73AF\u65F6\u95F4"): ws.Range("B59").Formula = "=SUM(B52,B56:B58)": ws.Range("C59").Value = U("\u79D2"): ws.Range("D59").Value = U("\u7EAF\u8F93\u9001 + \u963B\u6321 + \u673A\u5668\u4EBA\u6362\u8F7D\u5177 + \u4EA7\u54C1\u8FDB\u51FA")
    ws.Range("A60").Value = U("\u8F93\u9001\u6D41\u8F6C\u8F7D\u5177"): ws.Range("B60").Formula = "=ROUNDUP(B59/B6,0)": ws.Range("C60").Value = U("\u4E2A"): ws.Range("D60").Value = U("\u6697\u5BA4\u5916\u5FAA\u73AF\u65F6\u95F4 \u00F7 \u76EE\u6807\u8282\u62CD\uFF0C\u5411\u4E0A\u53D6\u6574")
    ws.Range("A61").Value = U("\u673A\u5668\u4EBA\u7F13\u5B58\u8F7D\u5177"): ws.Range("B61").Formula = "=B51*B26": ws.Range("C61").Value = U("\u4E2A"): ws.Range("D61").Value = U("\u542F\u7528\u673A\u5668\u4EBA\u5408\u8BA1 \u00D7 \u6BCF\u53F0\u673A\u5668\u4EBA\u7F13\u5B58\u8F7D\u5177")
    ws.Range("A62").Value = U("\u5728\u7EBF\u5B89\u5168\u4F59\u91CF"): ws.Range("B62").Formula = "=ROUNDUP((B60+B61)*B27,0)": ws.Range("C62").Value = U("\u4E2A"): ws.Range("D62").Value = U("(\u6D41\u8F6C\u8F7D\u5177 + \u7F13\u5B58\u8F7D\u5177) \u00D7 \u5B89\u5168\u4F59\u91CF\u6BD4\u4F8B\uFF0C\u5411\u4E0A\u53D6\u6574")
    ws.Range("A63").Value = U("\u8F93\u9001\u7EBF\u53CA\u7F13\u5B58\u5408\u8BA1"): ws.Range("B63").Formula = "=SUM(B60:B62)": ws.Range("C63").Value = U("\u4E2A"): ws.Range("D63").Value = U("\u6D41\u8F6C\u8F7D\u5177 + \u7F13\u5B58\u8F7D\u5177 + \u5728\u7EBF\u5B89\u5168\u4F59\u91CF")
    ws.Range("A64").Value = U("\u6697\u5BA4\u8F7D\u5177\u5408\u8BA1"): ws.Range("B64").Formula = "=B50": ws.Range("C64").Value = U("\u4E2A"): ws.Range("D64").Value = U("\u5DE5\u827A1\u5F00\u542F\u5DE5\u4F4D + \u5DE5\u827A2\u5F00\u542F\u5DE5\u4F4D")
    ws.Range("A65").Value = U("\u5728\u7EBF\u8F7D\u5177\u603B\u6570"): ws.Range("B65").Formula = "=SUM(B63:B64)": ws.Range("C65").Value = U("\u4E2A"): ws.Range("D65").Value = U("\u6697\u5BA4\u8F7D\u5177 + \u8F93\u9001\u7EBF\u53CA\u7F13\u5B58\u8F7D\u5177")
    ws.Range("A66").Value = U("\u5EFA\u8BAE\u91C7\u8D2D\u603B\u6570"): ws.Range("B66").Formula = "=B65+ROUNDUP(B65*B28,0)": ws.Range("C66").Value = U("\u4E2A"): ws.Range("D66").Value = U("\u5728\u7EBF\u8F7D\u5177\u603B\u6570 + \u6309\u7EF4\u4FEE\u5907\u4EF6\u6BD4\u4F8B\u5411\u4E0A\u53D6\u6574")

    ws.Range("B46:B51,B53:B55,B60:B66").NumberFormat = "0"
    ws.Range("B52,B56:B59").NumberFormat = "0.0"
    ws.Range("A46:A66,D46:D66").HorizontalAlignment = xlLeft
    ws.Range("B46:C66").HorizontalAlignment = xlCenter
    ws.Range("A46:D66").VerticalAlignment = xlCenter
    ws.Range("A63:D66").Interior.Color = cAppleGreenBg
    ws.Range("A65:B66").Font.Bold = True
    ApplyAppleExcelBorders ws.Range("A45:D66")
    For r = 46 To 66
        ws.Rows(r).RowHeight = 20
    Next r

    ' Data Validations (B6 > 0, B17/B21 in 0,1)
    On Error Resume Next
    ws.Range("B6").Validation.Delete
    ws.Range("B6").Validation.Add Type:=xlValidateDecimal, AlertStyle:=xlValidAlertStop, Operator:=xlGreater, Formula1:="0"
    ws.Range("B17,B21").Validation.Delete
    ws.Range("B17,B21").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="0,1"
    On Error GoTo ErrCarrier

    ' Column Widths
    ws.Columns("A").ColumnWidth = 25
    ws.Columns("B").ColumnWidth = 14
    ws.Columns("C").ColumnWidth = 10
    ws.Columns("D").ColumnWidth = 46
    ws.Columns("E").ColumnWidth = 14
    ws.Columns("F").ColumnWidth = 14
    ws.Columns("G").ColumnWidth = 28
    ws.Columns("H").ColumnWidth = 14
    ws.Columns("I").ColumnWidth = 14

    ws.Calculate
    ws.Range("B6").Select
    Application.ScreenUpdating = prevScreen
    MsgBox U("\u5DF2\u751F\u6210\u300A\u8F7D\u5177\u8BA1\u7B97\u5668\u300B\u5B9E\u65F6\u8054\u52A8\u770B\u677F\uFF08Apple UI \u98CE\u683C\uFF09\uFF01\u4FEE\u6539 B6 \u76EE\u6807\u8282\u62CD\u6216\u6D45\u9EC4\u8272\u53C2\u6570\u533A\u5373\u53EF\u5B9E\u65F6\u91CD\u7B97\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrCarrier:
    Application.ScreenUpdating = prevScreen
    MsgBox U("\u751F\u6210\u8F7D\u5177\u8BA1\u7B97\u5668\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_ShowVersionHistory()
    Dim msg As String
    msg = U("DFM Excel \u6548\u7387\u5DE5\u5177\u7BB1 v3.29 Apple UI \u6781\u7B80\u5178\u96C5\u7248") & vbCrLf & _
          U("\u3010v3.29 \u5B8C\u6574\u539F\u751F Ribbon \u5BF9\u9F50 + \u6279\u91CF\u5BFC\u56FE\u52A0\u56FA\u3011\u57FA\u4E8E v3.27 \u539F\u7248 UI \u8865\u5165\u5927\u56FE\u6807\u300C\u6279\u91CF\u5BFC\u56FE\u300D(8\u7EC4\u51683\u884C\u9F50\u5E73\uFF0C48\u6309\u94AE+1\u683C\u5F0F\u5237)\uFF0C\u5E76\u52A0\u56FA\u5E95\u6846\u65E0\u9634\u5F71/\u5927\u9009\u533A\u9632\u5446/\u5168\u89D2\u5206\u9694\u7B26\u4E0E Office 2013 \u63D0\u793A") & vbCrLf & _
          U("\u3010v3.28 \u540C\u6B65\u6279\u91CF\u5BFC\u56FE\u6392\u7248\u3011\u65B0\u589E Excel_BatchImportPicGrid\uFF08\u591A\u9009\u56FE\u7247+\u4EFB\u610F\u884Cx\u5217\u4E25\u683C\u7B49\u9AD8\u7B49\u5BBD+\u65E0\u6846\u7EBF\u9634\u5F71+\u9009\u533A\u5B9A\u754C\uFF09") & vbCrLf & _
          "--------------------------------------" & vbCrLf & _
          U("\u3010v3.27 RFQ \u667A\u80FD\u5206\u6D3E\u89C4\u5219\u8FED\u4EE3 + \u5DE5\u4E1A\u6807\u51C6\u4EF6\u54C1\u724C\u672C\u5730\u5E93\u3011") & vbCrLf & _
        U("\u00B7 \u90E8\u4EF6\u54C1\u724C\u5E93\uFF08150+\u4E2D\u82F1\u6587\u54C1\u724C\uFF0C\u5FFD\u7565\u4E0D\u9650/\u6EE1\u8DB3\u6027\u80FD\uFF09\u5F3A\u5236\u4E3B\u8D23=\u91C7\u8D2D+\u5BF9\u5E94\u6280\u672F\u534F\u529E") & vbCrLf & _
        U("\u00B7 \u8D1F\u8F7D/\u627F\u91CD/\u573A\u5730/\u6362\u578B/\u6697\u5BA4\u7167\u5EA6/\u538B\u529B/\u5438\u9644/FFU/\u6D01\u51C0\u5EA6/ESD/\u9759\u7535\u2192\u673A\u68B0\u4E3B\u8D23+\u534F\u529E") & vbCrLf & _
        U("\u00B7 \u8BBE\u5907\u5305\u88C5\u2192\u751F\u4EA7 | \u8FD0\u8F93\u2192\u4EA7\u54C1 | CIM\u2192PLC+\u8F6F\u4EF6 | \u6295\u6807\u6587\u4EF6\u9700\u63D0\u4F9B\u2192\u4EA7\u54C1+\u6280\u672F\u534F\u529E\uFF08\u4F18\u5148\u8986\u76D6\u65E7\u5E93\uFF09") & vbCrLf & _
                U("\u3010v3.27 \u5168\u9762\u5347\u7EA7 Apple UI \u8BBE\u8BA1\u89C4\u8303\uFF08Apple HIG\uFF09\u3011") & vbCrLf & _
          U("\u00B7 \u5168\u5C40\u914D\u8272\u7EDF\u4E00\u4E3A\u82F9\u679C\u6781\u7B80\u4F53\u7CFB\uFF1A\u6DF1\u77F3\u9ED1(#1D1D1F) + \u82F9\u679C\u84DD(#0071E3) + \u547C\u5438\u6D45\u7070(#F5F5F7) + \u6781\u7EC6\u94F6\u7070\u5206\u9694\u7EBF(#D1D1D6)") & vbCrLf & _
          U("\u00B7 \u8986\u76D6\u6240\u6709\u8868\u683C\u7F8E\u5316\u3001\u5149\u5B66\u9009\u578B\u770B\u677F\u3001\u591A\u76F8\u673A\u4E09\u8054\u770B\u677F\u3001RFQ\u8BC4\u5BA1\u770B\u677F\u3001\u5236\u5907\u8BA1\u5212\u3001Delay\u8FFD\u8E2A\u4E0E\u56FE\u8868\u914D\u8272") & vbCrLf & _
          U("\u3010v3.4\u3011\u5B58\u56FE\u6A21\u578B\u5347\u7EA7\uFF1A\u8BBE\u5907\u7A3C\u52A8\u7387(90%) + \u6BCF\u6708\u5DE5\u4F5C\u5929\u6570(26\u5929/\u6708) + \u538B\u7F29\u7387\u4E0B\u62C9/\u624B\u586B") & vbCrLf & _
          U("\u3010v3.3\u3011\u5355\u9009\u53CC\u5149\u5B66\u770B\u677F + \u9762\u9635\u591A\u76F8\u673A\u5206\u5E03/14\u6B65\u62CD\u7167\u8282\u62CD/\u591APC\u4E25\u8C28\u5B58\u56FE + \u5DE5\u4E1A\u76F8\u673A\u5206\u8FA8\u7387\u4E0B\u62C9/\u624B\u586B") & vbCrLf & _
          U("\u3010v3.2.1\u3011\u529F\u80FD\u533A\u6700\u5DE6\u4FA7\u539F\u751F\u3010\u7B5B\u9009\u3011/\u3010\u683C\u5F0F\u5237\u3011 + v3.2 \u5B9E\u6218\u4F18\u5316\u300CRFQ\u8BC4\u5BA1\u300D\u5957\u4EF6")
    MsgBox msg, vbInformation, U("DFM \u5DE5\u5177\u7BB1 - \u7248\u672C\u5C65\u5386")
End Sub

' ============================================================================
' 6. & Ribbon (ByVal control As Object Office + WPS)
' ============================================================================
Private Function ResolveTwoSelectedColumns(ByRef outCol1 As Range, ByRef outCol2 As Range) As Boolean
    Dim sel As Range, picked As Range
    ResolveTwoSelectedColumns = False
    If TypeName(Selection) <> "Range" Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u9700\u8981\u6BD4\u5BF9\u7684\u4E24\u5217\uFF08\u652F\u6301\u540C\u8868\u4E24\u5217\u3001\u6216\u5148\u90091\u5217\u518D\u8DE8\u5DE5\u4F5C\u8868/\u8DE8\u5DE5\u4F5C\u7C3F\u70B9\u9009\u7B2C2\u5217\uFF09\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Function
    End If
    Set sel = Selection
    If sel.Areas.Count = 2 Then
        Set outCol1 = sel.Areas(1).Columns(1)
        Set outCol2 = sel.Areas(2).Columns(1)
        ResolveTwoSelectedColumns = True
    ElseIf sel.Areas.Count = 1 And sel.Columns.Count = 2 Then
        Set outCol1 = sel.Columns(1)
        Set outCol2 = sel.Columns(2)
        ResolveTwoSelectedColumns = True
    ElseIf sel.Areas.Count = 1 And sel.Columns.Count = 1 Then
        Set outCol1 = sel.Columns(1)
        Set picked = Nothing
        On Error Resume Next
        Set picked = Application.InputBox( _
            U("\u5DF2\u9501\u5B9A\u7B2C 1 \u5217\uFF1A") & outCol1.Worksheet.Name & "!" & outCol1.Address(False, False) & vbCrLf & _
            U("\u8BF7\u7528\u9F20\u6807\u70B9\u9009\u3010\u7B2C 2 \u5217\u3011\uFF08\u652F\u6301\u5207\u6362\u5230\u5176\u4ED6\u5DE5\u4F5C\u8868\u6216\u53E6\u4E00\u4E2A\u5DF2\u6253\u5F00\u7684\u5DE5\u4F5C\u7C3F\uFF09\uFF1A"), _
            U("DFM \u8DE8\u8868/\u8DE8\u6587\u4EF6\u6BD4\u5BF9 - \u9009\u62E9\u7B2C2\u5217"), Type:=8)
        On Error GoTo 0
        If picked Is Nothing Then Exit Function
        Set outCol2 = picked.Columns(1)
        ResolveTwoSelectedColumns = True
    Else
        MsgBox U("\u8BF7\u9009\u4E2D 2 \u5217\uFF08\u6216\u5148\u9009\u4E2D 1 \u5217\u540E\u6309\u63D0\u793A\u70B9\u9009\u7B2C 2 \u5217\uFF09\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
    End If
End Function

Private Function CreateUniqueSheet(ByRef wb As Workbook, ByVal baseName As String) As Worksheet
    Dim wsNew As Worksheet
    Dim nm As String, idx As Long
    nm = Left$(baseName, 28)
    idx = 1
    Do While SheetExistsByName(wb, nm)
        idx = idx + 1
        nm = Left$(baseName, 25) & "_" & idx
    Loop
    Set wsNew = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    wsNew.Name = nm
    Set CreateUniqueSheet = wsNew
End Function

Private Function SheetExistsByName(ByRef wb As Workbook, ByVal sName As String) As Boolean
    Dim tmp As Worksheet
    On Error Resume Next
    Set tmp = wb.Worksheets(sName)
    SheetExistsByName = (Not tmp Is Nothing)
    On Error GoTo 0
End Function

Private Function GetEffectiveLastRow(ByRef ws As Worksheet, ByRef colRng As Range) As Long
    Dim lastR As Long
    Dim fCell As Range
    If colRng.Rows.Count >= ws.Rows.Count Then
        Set fCell = Nothing
        On Error Resume Next
        Set fCell = ws.Columns(colRng.Column).Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
        If fCell Is Nothing Then
            Set fCell = ws.Columns(colRng.Column).Find(What:="*", LookIn:=xlValues, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
        End If
        On Error GoTo 0
        If Not fCell Is Nothing Then
            lastR = fCell.Row
        Else
            lastR = ws.Cells(ws.Rows.Count, colRng.Column).End(xlUp).Row
        End If
    Else
        lastR = colRng.Row + colRng.Rows.Count - 1
    End If
    GetEffectiveLastRow = lastR
End Function

Private Function SanitizeFileName(ByVal s As String) As String
    Dim badChars As Variant, i As Long
    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|", vbCr, vbLf)
    For i = 0 To UBound(badChars)
        s = Replace(s, badChars(i), "_")
    Next i
    SanitizeFileName = Trim(s)
End Function

' --- Ribbon (40 + 2 ) ---
Public Sub Ribbon_CompareTwoColsRowByRow(ByVal control As Object): Excel_CompareTwoColsRowByRow: End Sub
Public Sub Ribbon_CompareTwoColsSet(ByVal control As Object): Excel_CompareTwoColsSet: End Sub
Public Sub Ribbon_CheckAndBlockDuplicates(ByVal control As Object): Excel_CheckAndBlockDuplicates: End Sub
Public Sub Ribbon_ClearCompareHighlight(ByVal control As Object): Excel_ClearCompareHighlight: End Sub
Public Sub Ribbon_EmbedPicsToCells(ByVal control As Object): Excel_EmbedPicsToCells: End Sub
Public Sub Ribbon_BatchImportPicGrid(ByVal control As Object): Excel_BatchImportPicGrid: End Sub
Public Sub Ribbon_RemovePicBackground(ByVal control As Object): Excel_RemovePicBackground: End Sub
Public Sub Ribbon_ReplacePicBackground(ByVal control As Object): Excel_ReplacePicBackground: End Sub
Public Sub Ribbon_ApplyIndustrialTableStyle(ByVal control As Object): Excel_ApplyIndustrialTableStyle: End Sub
Public Sub Ribbon_MergeSameCells(ByVal control As Object): Excel_MergeSameCells: End Sub
Public Sub Ribbon_MergeKeepContent(ByVal control As Object): Excel_MergeKeepContent: End Sub
Public Sub Ribbon_UnmergeAndFill(ByVal control As Object): Excel_UnmergeAndFill: End Sub
Public Sub Ribbon_CleanSpacesAndBlankRows(ByVal control As Object): Excel_CleanSpacesAndBlankRows: End Sub
Public Sub Ribbon_ConvertToPlainText(ByVal control As Object): Excel_ConvertToPlainText: End Sub
Public Sub Ribbon_ManualAutoFitSheet(ByVal control As Object): Excel_ManualAutoFitSheet: End Sub
Public Sub Ribbon_MergeAllSheetsToMaster(ByVal control As Object): Excel_MergeAllSheetsToMaster: End Sub
Public Sub Ribbon_SplitByColumn(ByVal control As Object): Excel_SplitByColumn: End Sub
Public Sub Ribbon_BatchAddPrefixSuffix(ByVal control As Object): Excel_BatchAddPrefixSuffix: End Sub
Public Sub Ribbon_FormulasToValues(ByVal control As Object): Excel_FormulasToValues: End Sub
Public Sub Ribbon_InsertDynamicSeq(ByVal control As Object): Excel_InsertDynamicSeq: End Sub
Public Sub Ribbon_CreateOpticsCalc(ByVal control As Object): Excel_CreateOpticsCalc: End Sub
Public Sub Ribbon_RFQSmartAssign(ByVal control As Object): Excel_RFQSmartAssign: End Sub
Public Sub Ribbon_RFQSplitOrWriteBack(ByVal control As Object): Excel_RFQSplitOrWriteBack: End Sub
Public Sub Ribbon_RFQSaveToLibrary(ByVal control As Object): Excel_RFQSaveToLibrary: End Sub
Public Sub Ribbon_CreateMasterSchedule(ByVal control As Object): Excel_CreateMasterSchedule: End Sub
Public Sub Ribbon_InsertScheduleTaskItem(ByVal control As Object): Excel_InsertScheduleTaskItem: End Sub
Public Sub Ribbon_ExtractDelayReport(ByVal control As Object): Excel_ExtractDelayReport: End Sub
Public Sub Ribbon_AddOrEditComment(ByVal control As Object): Excel_AddOrEditComment: End Sub
Public Sub Ribbon_ToggleShowAllComments(ByVal control As Object): Excel_ToggleShowAllComments: End Sub
Public Sub Ribbon_DeleteSelectedComments(ByVal control As Object): Excel_DeleteSelectedComments: End Sub
Public Sub Ribbon_InsertTodayDate(ByVal control As Object): Excel_InsertTodayDate: End Sub
Public Sub Ribbon_GenerateScheduleTimeline(ByVal control As Object): Excel_GenerateScheduleTimeline: End Sub
Public Sub Ribbon_GenerateMilestoneArrow(ByVal control As Object): Excel_GenerateMilestoneArrow: End Sub
Public Sub Ribbon_ToggleSpotlight(ByVal control As Object): Excel_ToggleSpotlight: End Sub
Public Sub Ribbon_ToggleFreezeAtActiveCell(ByVal control As Object): Excel_ToggleFreezeAtActiveCell: End Sub
Public Sub Ribbon_MultiAreaExtractPaste(ByVal control As Object): Excel_MultiAreaExtractPaste: End Sub
Public Sub Ribbon_CreateSheetTOC(ByVal control As Object): Excel_CreateSheetTOC: End Sub
Public Sub Ribbon_OneClickPrintFit(ByVal control As Object): Excel_OneClickPrintFit: End Sub
Public Sub Ribbon_ShowVersionHistory(ByVal control As Object): Excel_ShowVersionHistory: End Sub

Public Sub Ribbon_SmartFilter(ByVal control As Object): Excel_SmartFilter: End Sub
Public Sub Ribbon_SmartSort(ByVal control As Object): Excel_SmartSort: End Sub
Public Sub Ribbon_OneClickChart(ByVal control As Object): Excel_OneClickChart: End Sub
Public Sub Ribbon_ExtractRFQBrands(ByVal control As Object): Excel_ExtractRFQBrands: End Sub
Public Sub Ribbon_InsertMeetingMinutes(ByVal control As Object): Excel_InsertMeetingMinutes: End Sub
Public Sub Ribbon_CreateCarrierCalc(ByVal control As Object): Excel_CreateCarrierCalc: End Sub

' =============================================================================
' =============================================================================
' v3.27: Public Workday Helpers & Universal Foolproof Interactive Guards
' =============================================================================

Public Function IsCNWorkday(ByVal wb As Workbook, ByVal dt As Date) As Boolean
    Dim holWs As Worksheet
    Dim rngHol As Range, rngMk As Range
    Dim wd As Long

    On Error Resume Next
    Set holWs = wb.Worksheets(U("\u6CD5\u5B9A\u8282\u5047\u65E5"))
    On Error GoTo 0

    If Not holWs Is Nothing Then
        Set rngHol = holWs.Range("A2:A100")
        Set rngMk = holWs.Range("C2:C100")
        If Application.WorksheetFunction.CountIf(rngHol, CLng(dt)) > 0 Then
            IsCNWorkday = False
            Exit Function
        End If
        If Application.WorksheetFunction.CountIf(rngMk, CLng(dt)) > 0 Then
            IsCNWorkday = True
            Exit Function
        End If
    End If
    wd = Weekday(dt, vbMonday)
    IsCNWorkday = (wd <= 5)
End Function

Public Function AddCNWorkdays(ByVal wb As Workbook, ByVal startDt As Date, ByVal workDays As Long) As Date
    Dim curDt As Date, cnt As Long, guard As Long
    curDt = startDt
    cnt = 0
    guard = 0
    Do While cnt < workDays And guard < 2000
        If IsCNWorkday(wb, curDt) Then
            cnt = cnt + 1
            If cnt = workDays Then
                AddCNWorkdays = curDt
                Exit Function
            End If
        End If
        curDt = curDt + 1
        guard = guard + 1
    Loop
    AddCNWorkdays = curDt
End Function

Public Function CountCNWorkdays(ByVal wb As Workbook, ByVal startDt As Date, ByVal endDt As Date) As Long
    Dim d As Date, cnt As Long
    cnt = 0
    For d = startDt To endDt
        If IsCNWorkday(wb, d) Then cnt = cnt + 1
    Next d
    CountCNWorkdays = cnt
End Function

Public Function EnsureActiveWorksheet(ByVal featName As String) As Worksheet
    Set EnsureActiveWorksheet = Nothing
    If ActiveWorkbook Is Nothing Then
        MsgBox U("\u3010") & featName & U("\u3011\u63D0\u793A\uFF1A\u5F53\u524D\u672A\u6253\u5F00\u4EFB\u4F55\u5DE5\u4F5C\u7C3F\uFF0C\u8BF7\u5148\u6253\u5F00\u76EE\u6807 Excel \u6587\u4EF6\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Function
    End If
    If ActiveSheet Is Nothing Or TypeName(ActiveSheet) <> "Worksheet" Then
        MsgBox U("\u3010") & featName & U("\u3011\u63D0\u793A\uFF1A\u5F53\u524D\u9875\u9762\u4E0D\u662F\u5E38\u89C4\u5DE5\u4F5C\u8868\uFF08Sheet\uFF09\uFF0C\u8BF7\u5148\u5207\u6362\u5230\u5305\u542B\u6570\u636E\u7684\u5DE5\u4F5C\u8868\u540E\u518D\u64CD\u4F5C\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Function
    End If
    Set EnsureActiveWorksheet = ActiveSheet
End Function

Public Function PromptPickTableRange(ByVal featName As String, ByVal defaultRg As Range, Optional ByVal minRows As Long = 2, Optional ByVal minCols As Long = 2) As Range
    Dim pickedRg As Range, nonEmptyCnt As Double, expandRg As Range
    Set PromptPickTableRange = Nothing

    If Not defaultRg Is Nothing Then
        On Error Resume Next
        nonEmptyCnt = Application.WorksheetFunction.CountA(defaultRg)
        On Error GoTo 0
        If defaultRg.Rows.Count >= minRows And defaultRg.Columns.Count >= minCols And nonEmptyCnt > 0 Then
            Set PromptPickTableRange = defaultRg
            Exit Function
        End If
    End If

    On Error Resume Next
    Set pickedRg = Application.InputBox( _
        Prompt:=U("\u3010") & featName & U("\u3011\u672A\u5728\u5F53\u524D\u4F4D\u7F6E\u68C0\u6D4B\u5230\u89C4\u6574\u6570\u636E\u8868\uFF08\u81F3\u5C11\u9700 ") & minRows & U(" \u884C ") & minCols & U(" \u5217\uFF09\uFF01") & vbCrLf & _
                U("\u8BF7\u76F4\u63A5\u7528\u9F20\u6807\u6846\u9009\u76EE\u6807\u6570\u636E\u533A\u57DF\uFF08\u542B\u8868\u5934\uFF09\uFF0C\u6216\u5148\u70B9\u51FB\u5207\u6362\u5230\u76EE\u6807 Sheet \u540E\u6846\u9009\uFF1A"), _
        Title:=U("DFM \u5DE5\u5177\u7BB1 - \u8BF7\u9009\u62E9\u6570\u636E\u533A\u57DF\u6216\u76EE\u6807 Sheet"), _
        Type:=8)
    On Error GoTo 0
    If pickedRg Is Nothing Then Exit Function

    If pickedRg.Cells.CountLarge = 1 Then
        Set expandRg = pickedRg.CurrentRegion
        If expandRg.Rows.Count >= minRows And expandRg.Columns.Count >= minCols Then
            Set pickedRg = expandRg
        End If
    End If

    On Error Resume Next
    nonEmptyCnt = Application.WorksheetFunction.CountA(pickedRg)
    On Error GoTo 0
    If pickedRg.Rows.Count < minRows Or pickedRg.Columns.Count < minCols Or nonEmptyCnt = 0 Then
        MsgBox U("\u3010") & featName & U("\u3011\u6240\u9009\u533A\u57DF\u6709\u6548\u6570\u636E\u4E0D\u8DB3\uFF08\u9700\u81F3\u5C11 ") & minRows & U(" \u884C ") & minCols & U(" \u5217\uFF09\uFF0C\u5DF2\u53D6\u6D88\u64CD\u4F5C\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Function
    End If

    Set PromptPickTableRange = pickedRg
End Function

Public Function PromptPickTargetCells(ByVal featName As String) As Range
    Dim pickedRg As Range
    Set PromptPickTargetCells = Nothing
    If Not ActiveSheet Is Nothing And TypeName(ActiveSheet) = "Worksheet" Then
        If TypeName(Selection) = "Range" Then
            Set PromptPickTargetCells = Selection
            Exit Function
        End If
    End If
    On Error Resume Next
    Set pickedRg = Application.InputBox( _
        Prompt:=U("\u3010") & featName & U("\u3011\u5F53\u524D\u672A\u9009\u4E2D\u6709\u6548\u5355\u5143\u683C\uFF08\u53EF\u80FD\u9009\u4E2D\u4E86\u56FE\u7247\u6216\u56FE\u8868\uFF09\u3002") & vbCrLf & _
                U("\u8BF7\u7528\u9F20\u6807\u70B9\u9009\u6216\u6846\u9009\u76EE\u6807\u5355\u5143\u683C\u533A\u57DF\uFF08\u53EF\u5207\u6362\u5230\u76EE\u6807 Sheet\uFF09\uFF1A"), _
        Title:=U("DFM \u5DE5\u5177\u7BB1 - \u8BF7\u9009\u62E9\u76EE\u6807\u5355\u5143\u683C"), _
        Type:=8)
    On Error GoTo 0
    If Not pickedRg Is Nothing Then Set PromptPickTargetCells = pickedRg
End Function

Public Function PromptPickScheduleSheet(ByVal featName As String) As Worksheet
    Dim ws As Worksheet, wsTmp As Worksheet, pickedRg As Range
    Set PromptPickScheduleSheet = Nothing
    If ActiveWorkbook Is Nothing Then
        MsgBox U("\u3010") & featName & U("\u3011\u63D0\u793A\uFF1A\u8BF7\u5148\u6253\u5F00\u5305\u542B\u8BA1\u5212\u8868\u7684\u5DE5\u4F5C\u7C3F\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Function
    End If
    If Not ActiveSheet Is Nothing And TypeName(ActiveSheet) = "Worksheet" Then
        Set ws = ActiveSheet
        If CStr(ws.Range("A2").Value) = "ST" And CStr(ws.Range("A3").Value) = "ET" And CStr(ws.Range("E6").Value) = U("\u8BA1\u5212\u5F00\u59CB") Then
            Set PromptPickScheduleSheet = ws
            Exit Function
        End If
    End If
    ' Try to auto-locate a valid schedule sheet in workbook
    For Each wsTmp In ActiveWorkbook.Worksheets
        If wsTmp.Visible = xlSheetVisible And wsTmp.Name <> UNDO_SNAP_NAME Then
            If CStr(wsTmp.Range("A2").Value) = "ST" And CStr(wsTmp.Range("A3").Value) = "ET" And CStr(wsTmp.Range("E6").Value) = U("\u8BA1\u5212\u5F00\u59CB") Then
                Set PromptPickScheduleSheet = wsTmp
                Exit Function
            End If
        End If
    Next wsTmp
    ' Ask user to click any cell on the target schedule Sheet
    On Error Resume Next
    Set pickedRg = Application.InputBox( _
        Prompt:=U("\u3010") & featName & U("\u3011\u5F53\u524D Sheet \u4E0D\u662F\u6807\u51C6\u300A\u5236\u5907\u8BA1\u5212\u300B\u6216\u300ASet Up\u8BA1\u5212\u300B\u8868\uFF01") & vbCrLf & _
                U("\u8BF7\u70B9\u51FB\u5207\u6362\u5230\u76EE\u6807\u8BA1\u5212\u8868 Sheet \u5E76\u70B9\u9009\u4EFB\u610F\u5355\u5143\u683C\uFF0C\u6216\u70B9\u51FB\u53D6\u6D88\u540E\u5148\u901A\u8FC7\u5DE5\u5177\u7BB1\u751F\u6210\u8BA1\u5212\u8868\uFF1A"), _
        Title:=U("DFM \u5DE5\u5177\u7BB1 - \u8BF7\u9009\u62E9\u8BA1\u5212\u8868 Sheet"), _
        Type:=8)
    On Error GoTo 0
    If pickedRg Is Nothing Then Exit Function
    Set ws = pickedRg.Worksheet
    If CStr(ws.Range("E6").Value) <> U("\u8BA1\u5212\u5F00\u59CB") Then
        MsgBox U("\u6240\u9009\u5DE5\u4F5C\u8868\u300C") & ws.Name & U("\u300D\u4E0D\u662F\u6807\u51C6\u300A\u5236\u5907\u8BA1\u5212\u300B\u6216\u300ASet Up\u8BA1\u5212\u300B\u683C\u5F0F\uFF08\u7F3A\u5C11 ST/ET \u4E0E\u8BA1\u5212\u5F00\u59CB\u8868\u5934\uFF09\uFF0C\u5DF2\u5B89\u5168\u53D6\u6D88\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Function
    End If
    Set PromptPickScheduleSheet = ws
End Function

' v3.27: Date Parser, Group Pareto Chart, PMC Kitting Board, Type Dropdown, SET UP Schedule
' =============================================================================

Private Function ParseFlexibleDate(ByVal rawVal As Variant, ByRef outDate As Date) As Boolean
    Dim s As String, yr As Long, mPos As Long, dPos As Long
    Dim mNum As Long, dNum As Long, parts As Variant
    ParseFlexibleDate = False
    If IsError(rawVal) Then Exit Function
    If IsEmpty(rawVal) Then Exit Function
    If IsDate(rawVal) Then
        outDate = Int(CDate(rawVal))
        ParseFlexibleDate = True
        Exit Function
    End If
    If IsNumeric(rawVal) Then
        If CDbl(rawVal) > 30000 And CDbl(rawVal) < 60000 Then
            outDate = Int(CDate(CDbl(rawVal)))
            ParseFlexibleDate = True
            Exit Function
        End If
    End If
    s = Trim(CStr(rawVal))
    If Len(s) = 0 Then Exit Function
    yr = Year(Date)
    ' Handle Chinese "12\u670816\u65E5" or "2026\u5E7412\u670816\u65E5"
    s = Replace(s, U("\u5E74"), "/")
    s = Replace(s, U("\u6708"), "/")
    s = Replace(s, U("\u65E5"), "")
    s = Replace(s, ".", "/")
    s = Replace(s, "-", "/")
    If Right(s, 1) = "/" Then s = Left(s, Len(s) - 1)
    parts = Split(s, "/")
    If UBound(parts) = 1 Then
        If IsNumeric(parts(0)) And IsNumeric(parts(1)) Then
            mNum = CLng(Val(parts(0))): dNum = CLng(Val(parts(1)))
            If mNum >= 1 And mNum <= 12 And dNum >= 1 And dNum <= 31 Then
                On Error Resume Next
                outDate = DateSerial(yr, mNum, dNum)
                If Err.Number = 0 Then ParseFlexibleDate = True
                On Error GoTo 0
            End If
        End If
    ElseIf UBound(parts) = 2 Then
        If IsNumeric(parts(0)) And IsNumeric(parts(1)) And IsNumeric(parts(2)) Then
            On Error Resume Next
            outDate = DateSerial(CLng(Val(parts(0))), CLng(Val(parts(1))), CLng(Val(parts(2))))
            If Err.Number = 0 Then ParseFlexibleDate = True
            On Error GoTo 0
        End If
    End If
End Function

Private Function GetWeekBucketDate(ByVal dt As Date) As Date
    ' Returns Monday of the week for dt
    Dim wd As Long
    wd = Weekday(dt, vbMonday)
    GetWeekBucketDate = dt - (wd - 1)
End Function

Private Function SafeNumVal(ByVal v As Variant) As Double
    SafeNumVal = 0#
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then
        SafeNumVal = CDbl(v)
    Else
        SafeNumVal = Val(Trim(CStr(v)))
    End If
End Function

Private Function SafeStrVal(ByVal v As Variant) As String
    SafeStrVal = ""
    If IsError(v) Or IsEmpty(v) Then Exit Function
    SafeStrVal = Trim(CStr(v))
End Function

Private Function IsArrivedStatus(ByVal remText As String, ByVal kwArr As Variant) As Boolean
    Dim uRem As String, i As Long, kw As String
    IsArrivedStatus = False
    uRem = UCase(Trim(remText))
    If Len(uRem) = 0 Then Exit Function
    For i = LBound(kwArr) To UBound(kwArr)
        kw = UCase(Trim(CStr(kwArr(i))))
        If Len(kw) > 0 Then
            If uRem = kw Or InStr(1, uRem, kw, vbTextCompare) > 0 Then
                IsArrivedStatus = True
                Exit Function
            End If
        End If
    Next i
End Function

Private Sub Excel_CreateGroupParetoChart(ByVal srcWs As Worksheet, ByVal dataRg As Range)
    Dim c As Long, r As Long, nCols As Long, nRows As Long
    Dim colList As String, hdrTxt As String
    Dim defGrpCol As Long, defValCol As Long
    Dim grpIn As String, valIn As String, granIn As String
    Dim grpCol As Long, valCol As Long, granMode As Long
    Dim dict As Object, keyArr As Variant, sortKeys() As String, sortNums() As Double
    Dim isDateMap As Object, rawK As Variant, dt As Date, kStr As String, vNum As Double
    Dim totalCnt As Long, i As Long, j As Long, tmpS As String, tmpD As Double
    Dim rptWs As Worksheet, chObj As ChartObject, lastR As Long, prevScreen As Boolean

    On Error GoTo ErrGrp
    nCols = dataRg.Columns.Count
    nRows = dataRg.Rows.Count
    defGrpCol = 1: defValCol = 2
    colList = ""
    For c = 1 To nCols
        hdrTxt = SafeStrVal(dataRg.Cells(1, c).Value)
        If Len(hdrTxt) = 0 Then hdrTxt = U("\u7B2C") & c & U("\u5217")
        colList = colList & "  " & c & " = " & hdrTxt & vbCrLf
        If InStr(1, hdrTxt, U("\u5230\u8D27"), vbTextCompare) > 0 Or InStr(1, hdrTxt, U("\u65E5\u671F"), vbTextCompare) > 0 Or InStr(1, hdrTxt, U("\u65F6\u95F4"), vbTextCompare) > 0 Then
            defGrpCol = c
        End If
        If InStr(1, hdrTxt, U("\u6570\u91CF"), vbTextCompare) > 0 Or InStr(1, hdrTxt, U("\u91D1\u989D"), vbTextCompare) > 0 Or InStr(1, hdrTxt, U("\u8BF7\u8D2D"), vbTextCompare) > 0 Then
            defValCol = c
        End If
    Next c

    grpIn = InputBox(U("\u8BF7\u9009\u62E9\u3010\u5206\u7EC4/\u65F6\u95F4\u5217\u3011\u7F16\u53F7\uFF08\u76F8\u540C\u9879\u5C06\u81EA\u52A8\u5408\u5E76\uFF09\uFF1A") & vbCrLf & colList, U("\u5206\u7EC4\u805A\u5408\u56FE - \u7B2C1\u6B65"), CStr(defGrpCol))
    If StrPtr(grpIn) = 0 Then Exit Sub
    grpCol = CLng(Val(Trim(grpIn)))
    If grpCol < 1 Or grpCol > nCols Then Exit Sub

    valIn = InputBox(U("\u8BF7\u9009\u62E9\u3010\u6C47\u603B\u6570\u503C\u5217\u3011\u7F16\u53F7\uFF08\u5982\u8BF7\u8D2D\u6570\u91CF\uFF1B\u8F93 0 \u8868\u793A\u6309\u884C\u6570\u8BA1\u6570\uFF09\uFF1A") & vbCrLf & colList, U("\u5206\u7EC4\u805A\u5408\u56FE - \u7B2C2\u6B65"), CStr(defValCol))
    If StrPtr(valIn) = 0 Then Exit Sub
    valCol = CLng(Val(Trim(valIn)))
    If valCol < 0 Or valCol > nCols Then Exit Sub

    granIn = InputBox(U("\u8BF7\u9009\u62E9\u5206\u7EC4\u7C92\u5EA6\uFF1A") & vbCrLf & U("  1 = \u6309\u5929 / \u6309\u539F\u5206\u7C7B\u5408\u5E76") & vbCrLf & U("  2 = \u6309\u5468\u805A\u5408\uFF08\u9002\u5408\u8DE8\u6708\u65E5\u671F\u5217\uFF09"), U("\u5206\u7EC4\u805A\u5408\u56FE - \u7B2C3\u6B65"), "1")
    If StrPtr(granIn) = 0 Then Exit Sub
    granMode = CLng(Val(Trim(granIn)))
    If granMode <> 2 Then granMode = 1

    Set dict = CreateObject("Scripting.Dictionary")
    Set isDateMap = CreateObject("Scripting.Dictionary")

    For r = 2 To nRows
        rawK = dataRg.Cells(r, grpCol).Value
        If valCol = 0 Then
            vNum = 1#
        Else
            vNum = SafeNumVal(dataRg.Cells(r, valCol).Value)
        End If
        If ParseFlexibleDate(rawK, dt) Then
            If granMode = 2 Then
                dt = GetWeekBucketDate(dt)
                kStr = Format(dt, "m/d") & U("\u5468")
            Else
                kStr = Format(dt, "m/d")
            End If
            If Not dict.Exists(kStr) Then
                dict.Add kStr, vNum
                isDateMap.Add kStr, CDbl(dt)
            Else
                dict(kStr) = CDbl(dict(kStr)) + vNum
            End If
        Else
            kStr = SafeStrVal(rawK)
            If Len(kStr) = 0 Then kStr = U("\u7A7A\u767D/\u5F85\u5B9A")
            If Not dict.Exists(kStr) Then
                dict.Add kStr, vNum
                isDateMap.Add kStr, 999999#
            Else
                dict(kStr) = CDbl(dict(kStr)) + vNum
            End If
        End If
    Next r

    totalCnt = dict.Count
    If totalCnt = 0 Then
        MsgBox U("\u672A\u68C0\u6D4B\u5230\u53EF\u6C47\u603B\u7684\u6570\u636E\u884C\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If

    keyArr = dict.Keys
    ReDim sortKeys(0 To totalCnt - 1)
    ReDim sortNums(0 To totalCnt - 1)
    For i = 0 To totalCnt - 1
        sortKeys(i) = CStr(keyArr(i))
        sortNums(i) = CDbl(isDateMap(sortKeys(i)))
    Next i
    ' Sort: dates ascending, non-dates by value descending
    For i = 0 To totalCnt - 2
        For j = i + 1 To totalCnt - 1
            If sortNums(i) > sortNums(j) Or (sortNums(i) = 999999# And sortNums(j) = 999999# And CDbl(dict(sortKeys(i))) < CDbl(dict(sortKeys(j)))) Then
                tmpS = sortKeys(i): sortKeys(i) = sortKeys(j): sortKeys(j) = tmpS
                tmpD = sortNums(i): sortNums(i) = sortNums(j): sortNums(j) = tmpD
            End If
        Next j
    Next i

    prevScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False

    Set rptWs = ActiveWorkbook.Worksheets.Add(After:=srcWs)
    On Error Resume Next
    rptWs.Name = U("\u5206\u7EC4\u5360\u6BD4_") & Format(Now, "hhmmss")
    On Error GoTo ErrGrp
    rptWs.Activate
    ActiveWindow.DisplayGridlines = False

    rptWs.Range("A1:D1").Merge
    rptWs.Range("A1").Value = SafeStrVal(dataRg.Cells(1, grpCol).Value) & U(" \u2014 \u5206\u7EC4\u805A\u5408\u5360\u6BD4\u4E0E\u7D2F\u8BA1\u8FDB\u5EA6\u5206\u6790")
    With rptWs.Range("A1:D1")
        .Font.Name = FONT_MAIN: .Font.Size = 13: .Font.Bold = True: .Font.Color = RGB(29, 29, 31)
        .Interior.Color = RGB(245, 245, 247): .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
    End With
    rptWs.Rows(1).RowHeight = 30

    rptWs.Range("A3").Value = SafeStrVal(dataRg.Cells(1, grpCol).Value)
    If valCol = 0 Then
        rptWs.Range("B3").Value = U("\u9879\u6570\u5408\u8BA1")
    Else
        rptWs.Range("B3").Value = SafeStrVal(dataRg.Cells(1, valCol).Value) & U("\u5408\u8BA1")
    End If
    rptWs.Range("C3").Value = U("\u5F53\u671F\u5360\u6BD4%")
    rptWs.Range("D3").Value = U("\u7D2F\u8BA1\u5360\u6BD4%")
    With rptWs.Range("A3:D3")
        .Font.Name = FONT_MAIN: .Font.Size = 10: .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(0, 113, 227): .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    rptWs.Rows(3).RowHeight = 24

    lastR = 3 + totalCnt
    For i = 0 To totalCnt - 1
        r = 4 + i
        rptWs.Cells(r, 1).NumberFormat = "@"
        rptWs.Cells(r, 1).Value = sortKeys(i)
        rptWs.Cells(r, 2).Value = CDbl(dict(sortKeys(i)))
        rptWs.Cells(r, 2).NumberFormat = "#,##0"
        rptWs.Cells(r, 3).Formula = "=IF(SUM($B$4:$B$" & lastR & ")>0,B" & r & "/SUM($B$4:$B$" & lastR & "),0)"
        rptWs.Cells(r, 3).NumberFormat = "0.0%"
        rptWs.Cells(r, 4).Formula = "=IF(SUM($B$4:$B$" & lastR & ")>0,SUM($B$4:B" & r & ")/SUM($B$4:$B$" & lastR & "),0)"
        rptWs.Cells(r, 4).NumberFormat = "0.0%"
        If i Mod 2 = 1 Then rptWs.Range(rptWs.Cells(r, 1), rptWs.Cells(r, 4)).Interior.Color = RGB(248, 249, 251)
        If sortKeys(i) = U("\u7A7A\u767D/\u5F85\u5B9A") Then
            rptWs.Range(rptWs.Cells(r, 1), rptWs.Cells(r, 4)).Interior.Color = RGB(255, 245, 229)
            rptWs.Cells(r, 1).Font.Color = RGB(198, 105, 0): rptWs.Cells(r, 1).Font.Bold = True
        End If
        rptWs.Rows(r).RowHeight = 20
    Next i

    ' Total row
    rptWs.Cells(lastR + 1, 1).Value = U("\u5408\u8BA1")
    rptWs.Cells(lastR + 1, 2).Formula = "=SUM(B4:B" & lastR & ")"
    rptWs.Cells(lastR + 1, 2).NumberFormat = "#,##0"
    rptWs.Cells(lastR + 1, 3).Formula = "=SUM(C4:C" & lastR & ")"
    rptWs.Cells(lastR + 1, 3).NumberFormat = "0.0%"
    rptWs.Cells(lastR + 1, 4).Value = "100.0%"
    With rptWs.Range(rptWs.Cells(lastR + 1, 1), rptWs.Cells(lastR + 1, 4))
        .Font.Name = FONT_MAIN: .Font.Size = 10: .Font.Bold = True
        .Interior.Color = RGB(235, 244, 255)
    End With
    With rptWs.Range(rptWs.Cells(3, 1), rptWs.Cells(lastR + 1, 4))
        .Font.Name = FONT_MAIN
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(229, 229, 234): .Borders.Weight = xlThin
    End With
    rptWs.Columns("A").ColumnWidth = 15
    rptWs.Columns("B").ColumnWidth = 14
    rptWs.Columns("C:D").ColumnWidth = 13

    ' Dual-axis Apple UI Pareto Combo Chart
    Set chObj = rptWs.ChartObjects.Add(Left:=rptWs.Range("F3").Left, Top:=rptWs.Range("F3").Top, Width:=560#, Height:=340#)
    With chObj.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=rptWs.Range("A3:B" & lastR)
        .SeriesCollection.NewSeries
        .SeriesCollection(2).Name = "=" & rptWs.Name & "!$D$3"
        .SeriesCollection(2).Values = rptWs.Range("D4:D" & lastR)
        .SeriesCollection(2).XValues = rptWs.Range("A4:A" & lastR)
        .SeriesCollection(2).ChartType = xlLineMarkers
        .SeriesCollection(2).AxisGroup = xlSecondary

        .HasTitle = True
        .ChartTitle.Text = SafeStrVal(dataRg.Cells(1, grpCol).Value) & U(" \u2014 \u5206\u5E03\u6570\u91CF\u4E0E\u7D2F\u8BA1\u5360\u6BD4\u8FDB\u5EA6\u56FE")
        .ChartTitle.Font.Name = FONT_MAIN: .ChartTitle.Font.Size = 12: .ChartTitle.Font.Bold = True: .ChartTitle.Font.Color = RGB(29, 29, 31)
        .Legend.Position = xlLegendPositionTop
        .Legend.Font.Name = FONT_MAIN: .Legend.Font.Size = 9.5
        .ChartArea.Format.Line.ForeColor.RGB = RGB(229, 229, 234)
        .PlotArea.Format.Line.Visible = msoFalse

        On Error Resume Next
        .SeriesCollection(1).Format.Fill.ForeColor.RGB = RGB(0, 122, 255)
        .SeriesCollection(1).HasDataLabels = True
        .SeriesCollection(1).DataLabels.Font.Name = FONT_MAIN: .SeriesCollection(1).DataLabels.Font.Size = 8.5
        .SeriesCollection(2).Format.Line.ForeColor.RGB = RGB(255, 59, 48)
        .SeriesCollection(2).Format.Line.Weight = 2.25
        .SeriesCollection(2).Smooth = False
        .SeriesCollection(2).MarkerStyle = xlMarkerStyleCircle
        .SeriesCollection(2).MarkerSize = 6
        .SeriesCollection(2).MarkerForegroundColor = RGB(255, 59, 48)
        .SeriesCollection(2).MarkerBackgroundColor = RGB(255, 255, 255)
        .SeriesCollection(2).HasDataLabels = True
        .SeriesCollection(2).DataLabels.NumberFormat = "0.0%"
        .SeriesCollection(2).DataLabels.Font.Name = FONT_MAIN: .SeriesCollection(2).DataLabels.Font.Size = 8
        .SeriesCollection(2).DataLabels.Font.Color = RGB(215, 0, 21)
        .Axes(xlValue, xlSecondary).MinimumScale = 0
        .Axes(xlValue, xlSecondary).MaximumScale = 1
        .Axes(xlValue, xlSecondary).TickLabels.NumberFormat = "0%"
        On Error GoTo ErrGrp
    End With

    Application.ScreenUpdating = prevScreen
    MsgBox U("\u5206\u7EC4\u805A\u5408\u5360\u6BD4\u4E0E\u7D2F\u8BA1\u6298\u7EBF\u7EC4\u5408\u56FE\u5DF2\u751F\u6210\uFF01\u5171\u5408\u5E76 ") & totalCnt & U(" \u4E2A\u5206\u7EC4\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrGrp:
    Application.ScreenUpdating = prevScreen
    MsgBox U("\u751F\u6210\u5206\u7EC4\u805A\u5408\u56FE\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_CreatePMCKittingBoard()
    Dim srcWs As Worksheet, dataRg As Range, hdrRow As Long
    Dim nRows As Long, nCols As Long, c As Long, r As Long
    Dim colPN As Long, colName As Long, colQty As Long, colBuyer As Long
    Dim colBomDt As Long, colEtaDt As Long, colRem As Long
    Dim hdr As String, granIn As String, granMode As Long
    Dim arrKwStr As String, arrKw As Variant
    Dim dDateArr As Object, dDatePend As Object, dDateKeyVal As Object
    Dim dBuyerTot As Object, dBuyerArr As Object, dBuyerOver As Object, dBuyerCnt As Object, dBuyerPendCnt As Object
    Dim dPNQty As Object, dPNArr As Object, dPNCnt As Object, dPNName As Object, dPNMaxDt As Object, dPNBuyers As Object
    Dim dDupCheck As Object, dPNDupFlag As Object
    Dim pn As String, pName As String, buyer As String, remTxt As String
    Dim qty As Double, bomDt As Date, etaDt As Date, hasBom As Boolean, hasEta As Boolean
    Dim isArr As Boolean, isOver As Boolean, leadDays As Long, leadSum As Double, leadCnt As Long
    Dim totQty As Double, arrQty As Double, overCnt As Long, noDateCnt As Long
    Dim kStr As String, bucketDt As Date, dupKey As String
    Dim pendRecs() As Variant, pendN As Long
    Dim ltRecs() As Variant, ltN As Long
    Dim rptWs As Worksheet, prevScreen As Boolean
    Dim dateKeys() As String, dateVals() As Double, nDates As Long
    Dim i As Long, j As Long, tmpS As String, tmpD As Double, tmpV As Variant
    Dim dStartR As Long, dEndR As Long, bStartR As Long, bEndR As Long
    Dim curR As Long, chObj As ChartObject, rngBox As Range
    Dim bKeys As Variant, pnKeys As Variant, maxShow As Long, prio As Long
    Dim critKwStr As String, critKw As Variant, critRecs() As Variant, critN As Long, critHit As String, ck As Long, critStatus As String

    On Error GoTo ErrPMC
    Set srcWs = EnsureActiveWorksheet(U("PMC\u9F50\u5957\u770B\u677F"))
    If srcWs Is Nothing Then Exit Sub
    If TypeName(Selection) = "Range" Then
        If Selection.Cells.CountLarge > 1 Then Set dataRg = Selection Else Set dataRg = GetSmartTableRange(srcWs, hdrRow)
    Else
        Set dataRg = GetSmartTableRange(srcWs, hdrRow)
    End If
    Set dataRg = PromptPickTableRange(U("PMC\u9F50\u5957\u770B\u677F"), dataRg, 2, 2)
    If dataRg Is Nothing Then Exit Sub
    Set srcWs = dataRg.Worksheet
    nRows = dataRg.Rows.Count
    nCols = dataRg.Columns.Count

    ' Auto-detect columns from header row
    For c = 1 To nCols
        hdr = SafeStrVal(dataRg.Cells(1, c).Value)
        If colPN = 0 And (InStr(1, hdr, U("\u54C1\u53F7"), vbTextCompare) > 0 Or InStr(1, hdr, U("\u6599\u53F7"), vbTextCompare) > 0 Or InStr(1, hdr, U("\u7F16\u7801"), vbTextCompare) > 0) Then colPN = c
        If colName = 0 And (InStr(1, hdr, U("\u54C1\u540D"), vbTextCompare) > 0 Or InStr(1, hdr, U("\u540D\u79F0"), vbTextCompare) > 0 Or InStr(1, hdr, U("\u7269\u6599"), vbTextCompare) > 0) Then colName = c
        If colQty = 0 And (InStr(1, hdr, U("\u6570\u91CF"), vbTextCompare) > 0 Or InStr(1, hdr, U("\u8BF7\u8D2D"), vbTextCompare) > 0) Then colQty = c
        If colBuyer = 0 And (InStr(1, hdr, U("\u4E0B\u5355"), vbTextCompare) > 0 Or InStr(1, hdr, U("\u91C7\u8D2D"), vbTextCompare) > 0 Or InStr(1, hdr, U("\u4EBA\u5458"), vbTextCompare) > 0 Or InStr(1, hdr, U("\u62C5\u5F53"), vbTextCompare) > 0) Then colBuyer = c
        If colBomDt = 0 And (InStr(1, hdr, "BOM", vbTextCompare) > 0 Or InStr(1, hdr, U("\u53D1\u51FA"), vbTextCompare) > 0 Or InStr(1, hdr, U("\u8BF7\u8D2D\u65E5"), vbTextCompare) > 0) Then colBomDt = c
        If colEtaDt = 0 And (InStr(1, hdr, U("\u5230\u8D27"), vbTextCompare) > 0 Or InStr(1, hdr, U("\u4EA4\u671F"), vbTextCompare) > 0 Or InStr(1, hdr, U("\u9884\u8BA1"), vbTextCompare) > 0) Then colEtaDt = c
        If colRem = 0 And (InStr(1, hdr, U("\u5907\u6CE8"), vbTextCompare) > 0 Or InStr(1, hdr, U("\u72B6\u6001"), vbTextCompare) > 0 Or InStr(1, hdr, U("\u5DF2\u5230"), vbTextCompare) > 0) Then colRem = c
    Next c

    If colQty = 0 Or colEtaDt = 0 Then
        Dim colPrompt As String, cPickIn As String
        colPrompt = ""
        For c = 1 To nCols
            colPrompt = colPrompt & "  " & c & " = " & SafeStrVal(dataRg.Cells(1, c).Value) & vbCrLf
        Next c
        If colQty = 0 Then
            cPickIn = InputBox(U("\u672A\u81EA\u52A8\u5339\u914D\u5230\u3010\u8BF7\u8D2D\u6570\u91CF\u3011\u5217\uFF0C\u8BF7\u4ECE\u4EE5\u4E0B\u5217\u7F16\u53F7\u4E2D\u9009\u62E9\uFF1A") & vbCrLf & colPrompt, U("PMC \u9F50\u5957\u770B\u677F - \u6307\u5B9A\u6570\u91CF\u5217"), "1")
            If StrPtr(cPickIn) = 0 Then Exit Sub
            colQty = CLng(Val(Trim(cPickIn)))
        End If
        If colEtaDt = 0 Then
            cPickIn = InputBox(U("\u672A\u81EA\u52A8\u5339\u914D\u5230\u3010\u9884\u8BA1\u5230\u8D27\u65F6\u95F4\u3011\u5217\uFF0C\u8BF7\u4ECE\u4EE5\u4E0B\u5217\u7F16\u53F7\u4E2D\u9009\u62E9\uFF1A") & vbCrLf & colPrompt, U("PMC \u9F50\u5957\u770B\u677F - \u6307\u5B9A\u9884\u8BA1\u5230\u8D27\u5217"), "2")
            If StrPtr(cPickIn) = 0 Then Exit Sub
            colEtaDt = CLng(Val(Trim(cPickIn)))
        End If
        If colQty < 1 Or colQty > nCols Or colEtaDt < 1 Or colEtaDt > nCols Then
            MsgBox U("\u5217\u7F16\u53F7\u65E0\u6548\uFF0C\u5DF2\u5B89\u5168\u53D6\u6D88\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
            Exit Sub
        End If
    End If

    granIn = InputBox(U("\u8BF7\u9009\u62E9\u5230\u8D27\u8D8B\u52BF\u6C47\u603B\u7C92\u5EA6\uFF1A") & vbCrLf & U("  1 = \u6309\u5929\u805A\u5408\uFF08\u63A8\u8350\uFF0C\u7CBE\u786E\u8DDF\u8E2A\u6BCF\u65E5\u6CE2\u5CF0\uFF09") & vbCrLf & U("  2 = \u6309\u5468\u805A\u5408\uFF08\u9002\u5408\u8DE8\u6708\u957F\u5468\u671F\u9879\u76EE\uFF09"), U("PMC \u9F50\u5957\u770B\u677F - \u65F6\u95F4\u7C92\u5EA6"), "1")
    If StrPtr(granIn) = 0 Then Exit Sub
    granMode = CLng(Val(Trim(granIn)))
    If granMode <> 2 Then granMode = 1

    arrKwStr = InputBox(U("\u8BF7\u8F93\u5165\u3010\u5907\u6CE8/\u72B6\u6001\u3011\u5217\u4E2D\u4EE3\u8868\u201C\u5DF2\u5230\u8D27\u201D\u7684\u5173\u952E\u8BCD\uFF08\u9017\u53F7\u5206\u9694\uFF09\uFF1A"), U("PMC \u9F50\u5957\u770B\u677F - \u5DF2\u5230\u8D27\u8BC6\u522B\u89C4\u5219"), U("Y,\u5DF2\u5230,OK,\u5B8C\u6210"))
    If StrPtr(arrKwStr) = 0 Then Exit Sub
    arrKwStr = Replace(arrKwStr, U("\uFF0C"), ",")
    arrKw = Split(arrKwStr, ",")
critKwStr = InputBox(U("\u8BF7\u8F93\u5165\u9700\u91CD\u70B9\u76D1\u63A7\u7684\u3010\u5173\u952E\u7269\u6599\u54C1\u540D\u3011\u5173\u952E\u8BCD\uFF08\u9017\u53F7\u5206\u9694\uFF09\uFF1A"), U("PMC \u9F50\u5957\u770B\u677F - \u5173\u952E\u7269\u6599\u76D1\u63A7"), U("\u76F4\u7EBF\u7535\u673A,\u710A\u67B6,\u673A\u67B6,\u5927\u7406\u77F3"))
    If StrPtr(critKwStr) = 0 Then Exit Sub
    critKwStr = Replace(Replace(critKwStr, U("\uFF0C"), ","), U("\u3001"), ",")
    critKw = Split(critKwStr, ",")
    ReDim critRecs(1 To nRows)
    critN = 0

    Set dDateArr = CreateObject("Scripting.Dictionary")
    Set dDatePend = CreateObject("Scripting.Dictionary")
    Set dDateKeyVal = CreateObject("Scripting.Dictionary")
    Set dBuyerTot = CreateObject("Scripting.Dictionary")
    Set dBuyerArr = CreateObject("Scripting.Dictionary")
    Set dBuyerOver = CreateObject("Scripting.Dictionary")
    Set dBuyerCnt = CreateObject("Scripting.Dictionary")
    Set dBuyerPendCnt = CreateObject("Scripting.Dictionary")
    Set dPNQty = CreateObject("Scripting.Dictionary")
    Set dPNArr = CreateObject("Scripting.Dictionary")
    Set dPNCnt = CreateObject("Scripting.Dictionary")
    Set dPNName = CreateObject("Scripting.Dictionary")
    Set dPNMaxDt = CreateObject("Scripting.Dictionary")
    Set dPNBuyers = CreateObject("Scripting.Dictionary")
    Set dDupCheck = CreateObject("Scripting.Dictionary")
    Set dPNDupFlag = CreateObject("Scripting.Dictionary")

    ReDim pendRecs(1 To nRows)
    ReDim ltRecs(1 To nRows)
    pendN = 0: ltN = 0

    For r = 2 To nRows
        qty = SafeNumVal(dataRg.Cells(r, colQty).Value)
        If colPN > 0 Then pn = SafeStrVal(dataRg.Cells(r, colPN).Value) Else pn = "ROW-" & r
        If colName > 0 Then pName = SafeStrVal(dataRg.Cells(r, colName).Value) Else pName = ""
        If colBuyer > 0 Then buyer = SafeStrVal(dataRg.Cells(r, colBuyer).Value) Else buyer = U("\u672A\u6307\u5B9A")
        If Len(buyer) = 0 Then buyer = U("\u672A\u6307\u5B9A")
        If colRem > 0 Then remTxt = SafeStrVal(dataRg.Cells(r, colRem).Value) Else remTxt = ""
        If Len(pn) = 0 And Len(pName) = 0 And qty = 0 Then GoTo NextPMCRow

        hasEta = ParseFlexibleDate(dataRg.Cells(r, colEtaDt).Value, etaDt)
        hasBom = False
        If colBomDt > 0 Then hasBom = ParseFlexibleDate(dataRg.Cells(r, colBomDt).Value, bomDt)
        isArr = IsArrivedStatus(remTxt, arrKw)

        totQty = totQty + qty
        If isArr Then arrQty = arrQty + qty

        isOver = False
        If Not isArr Then
            If hasEta Then
                If etaDt < Date Then
                    isOver = True
                    overCnt = overCnt + 1
                End If
            Else
                noDateCnt = noDateCnt + 1
            End If
        End If

        ' Date bucket
        If hasEta Then
            If granMode = 2 Then
                bucketDt = GetWeekBucketDate(etaDt)
                kStr = Format(bucketDt, "m/d") & U("\u5468")
            Else
                bucketDt = etaDt
                kStr = Format(bucketDt, "m/d")
            End If
            If Not dDateKeyVal.Exists(kStr) Then
                dDateKeyVal.Add kStr, CDbl(bucketDt)
                dDateArr.Add kStr, 0#
                dDatePend.Add kStr, 0#
            End If
        Else
            kStr = U("\u65E0\u4EA4\u671F/\u5F85\u5B9A")
            If Not dDateKeyVal.Exists(kStr) Then
                dDateKeyVal.Add kStr, 999999#
                dDateArr.Add kStr, 0#
                dDatePend.Add kStr, 0#
            End If
        End If
        If isArr Then
            dDateArr(kStr) = CDbl(dDateArr(kStr)) + qty
        Else
            dDatePend(kStr) = CDbl(dDatePend(kStr)) + qty
        End If

        ' Buyer stats
        If Not dBuyerTot.Exists(buyer) Then
            dBuyerTot.Add buyer, 0#: dBuyerArr.Add buyer, 0#: dBuyerOver.Add buyer, 0&
            dBuyerCnt.Add buyer, 0&: dBuyerPendCnt.Add buyer, 0&
        End If
        dBuyerTot(buyer) = CDbl(dBuyerTot(buyer)) + qty
        dBuyerCnt(buyer) = CLng(dBuyerCnt(buyer)) + 1
        If isArr Then
            dBuyerArr(buyer) = CDbl(dBuyerArr(buyer)) + qty
        Else
            dBuyerPendCnt(buyer) = CLng(dBuyerPendCnt(buyer)) + 1
            If isOver Then dBuyerOver(buyer) = CLng(dBuyerOver(buyer)) + 1
        End If

        ' Part number aggregation + duplicate alert
        If Len(pn) > 0 Then
            If Not dPNQty.Exists(pn) Then
                dPNQty.Add pn, 0#: dPNArr.Add pn, 0#: dPNCnt.Add pn, 0&
                dPNName.Add pn, pName: dPNMaxDt.Add pn, 0#: dPNBuyers.Add pn, buyer
                dPNDupFlag.Add pn, False
            End If
            dPNQty(pn) = CDbl(dPNQty(pn)) + qty
            If isArr Then dPNArr(pn) = CDbl(dPNArr(pn)) + qty
            dPNCnt(pn) = CLng(dPNCnt(pn)) + 1
            If hasEta Then
                If CDbl(etaDt) > CDbl(dPNMaxDt(pn)) Then dPNMaxDt(pn) = CDbl(etaDt)
            End If
            If InStr(1, CStr(dPNBuyers(pn)), buyer, vbTextCompare) = 0 Then
                dPNBuyers(pn) = CStr(dPNBuyers(pn)) & "/" & buyer
            End If
            If hasEta Then dupKey = pn & "|" & Format(etaDt, "yyyy-mm-dd") & "|" & buyer Else dupKey = pn & "|NODATE|" & buyer
            If dDupCheck.Exists(dupKey) Then
                dPNDupFlag(pn) = True
            Else
                dDupCheck.Add dupKey, 1
            End If
        End If

        ' Lead time & bottleneck tracking
        leadDays = -1
        If hasBom And hasEta Then
            leadDays = CLng(etaDt - bomDt)
            If leadDays >= 0 Then
                leadSum = leadSum + leadDays
                leadCnt = leadCnt + 1
            End If
        End If
        If hasEta Then
            ltN = ltN + 1
            ltRecs(ltN) = Array(CDbl(etaDt), leadDays, pn, pName, qty, buyer, Format(etaDt, "yyyy/m/d"), isArr)
        End If

' Critical parts matching (\u76F4\u7EBF\u7535\u673A, \u710A\u67B6, \u673A\u67B6, \u5927\u7406\u77F3, etc.)
        critHit = ""
        For ck = LBound(critKw) To UBound(critKw)
            If Len(Trim(CStr(critKw(ck)))) > 0 Then
                If InStr(1, pName, Trim(CStr(critKw(ck))), vbTextCompare) > 0 Then
                    critHit = Trim(CStr(critKw(ck)))
                    Exit For
                End If
            End If
        Next ck
        If Len(critHit) > 0 Then
            If isArr Then
                critStatus = U("\u5DF2\u5230\u8D27")
            ElseIf isOver Then
                critStatus = U("\u5DF2\u903E\u671F")
            ElseIf hasEta And etaDt <= Date + 3 Then
                critStatus = U("3\u5929\u5185\u5230\u671F")
            ElseIf Not hasEta Then
                critStatus = U("\u65E0\u4EA4\u671F")
            Else
                critStatus = U("\u5728\u9014")
            End If
            critN = critN + 1
            Dim bomStr As String, etaStr As String
            If hasBom Then bomStr = Format(bomDt, "yyyy/m/d") Else bomStr = "--"
            If hasEta Then etaStr = Format(etaDt, "yyyy/m/d") Else etaStr = U("\u65E0\u4EA4\u671F/\u5F85\u5B9A")
            critRecs(critN) = Array(critHit, pn, pName, qty, buyer, bomStr, etaStr, critStatus)
        End If

        ' Pending / shortage list (prio: 1=Overdue, 2=Due<=3d, 3=NoDate, 4=Normal)
        If Not isArr Then
            If isOver Then
                prio = 1
            ElseIf hasEta And etaDt <= Date + 3 Then
                prio = 2
            ElseIf Not hasEta Then
                prio = 3
            Else
                prio = 4
            End If
            pendN = pendN + 1
            If hasEta Then
                pendRecs(pendN) = Array(prio, CDbl(etaDt), pn, pName, qty, buyer, Format(etaDt, "yyyy/m/d"), remTxt)
            Else
                pendRecs(pendN) = Array(prio, 999999#, pn, pName, qty, buyer, U("\u65E0\u4EA4\u671F/\u5F85\u5B9A"), remTxt)
            End If
        End If
NextPMCRow:
    Next r

    nDates = dDateKeyVal.Count
    If nDates = 0 Then
        MsgBox U("\u672A\u89E3\u6790\u5230\u6709\u6548\u7269\u6599\u884C\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If

    ' Sort date keys ascending
    ReDim dateKeys(0 To nDates - 1)
    ReDim dateVals(0 To nDates - 1)
    i = 0
    For Each tmpV In dDateKeyVal.Keys
        dateKeys(i) = CStr(tmpV)
        dateVals(i) = CDbl(dDateKeyVal(tmpV))
        i = i + 1
    Next tmpV
    For i = 0 To nDates - 2
        For j = i + 1 To nDates - 1
            If dateVals(i) > dateVals(j) Then
                tmpS = dateKeys(i): dateKeys(i) = dateKeys(j): dateKeys(j) = tmpS
                tmpD = dateVals(i): dateVals(i) = dateVals(j): dateVals(j) = tmpD
            End If
        Next j
    Next i

    ' Sort pending records by priority asc, then ETA asc
    For i = 1 To pendN - 1
        For j = i + 1 To pendN
            If pendRecs(i)(0) > pendRecs(j)(0) Or (pendRecs(i)(0) = pendRecs(j)(0) And pendRecs(i)(1) > pendRecs(j)(1)) Then
                tmpV = pendRecs(i): pendRecs(i) = pendRecs(j): pendRecs(j) = tmpV
            End If
        Next j
    Next i

    ' Sort bottleneck records by latest ETA desc, then leadDays desc
    For i = 1 To ltN - 1
        For j = i + 1 To ltN
            If ltRecs(i)(0) < ltRecs(j)(0) Or (ltRecs(i)(0) = ltRecs(j)(0) And ltRecs(i)(1) < ltRecs(j)(1)) Then
                tmpV = ltRecs(i): ltRecs(i) = ltRecs(j): ltRecs(j) = tmpV
            End If
        Next j
    Next i

    prevScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False

    Set rptWs = ActiveWorkbook.Worksheets.Add(After:=srcWs)
    On Error Resume Next
    rptWs.Name = U("PMC\u9F50\u5957\u770B\u677F_") & Format(Now, "hhmmss")
    On Error GoTo ErrPMC
    rptWs.Activate
    ActiveWindow.DisplayGridlines = False

    ' ================= Header & 6 Apple KPI Cards =================
    rptWs.Range("A1:L1").Merge
    rptWs.Range("A1").Value = srcWs.Name & U(" \u2014 PMC \u7269\u6599\u9F50\u5957\u4E0E\u4EA4\u671F\u50AC\u6599\u603B\u63A7\u770B\u677F\uFF08") & Format(Date, "yyyy-mm-dd") & U("\uFF09")
    With rptWs.Range("A1:L1")
        .Font.Name = FONT_MAIN: .Font.Size = 14: .Font.Bold = True: .Font.Color = RGB(29, 29, 31)
        .Interior.Color = RGB(245, 245, 247): .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
    End With
    rptWs.Rows(1).RowHeight = 32

    dStartR = 7: dEndR = 6 + nDates

    ' KPI 1..6 across A3:L4
    rptWs.Range("A3:B3").Merge: rptWs.Range("A3").Value = U("\u603B\u8BF7\u8D2D\u6570\u91CF")
    rptWs.Range("A4:B4").Merge: rptWs.Range("A4").Formula = "=SUM(D" & dStartR & ":D" & dEndR & ")": rptWs.Range("A4").NumberFormat = "#,##0"
    rptWs.Range("A3:B4").Interior.Color = RGB(235, 244, 255): rptWs.Range("A4").Font.Color = RGB(0, 122, 255)

    rptWs.Range("C3:D3").Merge: rptWs.Range("C3").Value = U("\u5F53\u524D\u5B9E\u9645\u9F50\u5957\u7387")
    rptWs.Range("C4:D4").Merge: rptWs.Range("C4").Formula = "=IF(A4>0,SUM(B" & dStartR & ":B" & dEndR & ")/A4,0)": rptWs.Range("C4").NumberFormat = "0.0%"
    rptWs.Range("C3:D4").Interior.Color = RGB(234, 249, 238): rptWs.Range("C4").Font.Color = RGB(36, 138, 61)

    rptWs.Range("E3:F3").Merge: rptWs.Range("E3").Value = U("\u5F85\u5230\u8D27\u5728\u9014\u6570\u91CF")
    rptWs.Range("E4:F4").Merge: rptWs.Range("E4").Formula = "=SUM(C" & dStartR & ":C" & dEndR & ")": rptWs.Range("E4").NumberFormat = "#,##0"
    rptWs.Range("E3:F4").Interior.Color = RGB(241, 240, 255): rptWs.Range("E4").Font.Color = RGB(88, 86, 214)

    rptWs.Range("G3:H3").Merge: rptWs.Range("G3").Value = U("\u5DF2\u903E\u671F\u672A\u5230\u9884\u8B66")
    rptWs.Range("G4:H4").Merge: rptWs.Range("G4").Value = overCnt & U(" \u9879")
    If overCnt > 0 Then
        rptWs.Range("G3:H4").Interior.Color = RGB(254, 226, 226): rptWs.Range("G4").Font.Color = RGB(215, 0, 21)
    Else
        rptWs.Range("G3:H4").Interior.Color = RGB(234, 249, 238): rptWs.Range("G4").Font.Color = RGB(36, 138, 61)
    End If

    rptWs.Range("I3:J3").Merge: rptWs.Range("I3").Value = U("\u65E0\u4EA4\u671F/\u5F85\u5B9A\u9ED1\u6D1E")
    rptWs.Range("I4:J4").Merge: rptWs.Range("I4").Value = noDateCnt & U(" \u9879")
    If noDateCnt > 0 Then
        rptWs.Range("I3:J4").Interior.Color = RGB(255, 245, 229): rptWs.Range("I4").Font.Color = RGB(198, 105, 0)
    Else
        rptWs.Range("I3:J4").Interior.Color = RGB(245, 245, 247): rptWs.Range("I4").Font.Color = RGB(110, 110, 115)
    End If

    rptWs.Range("K3:L3").Merge: rptWs.Range("K3").Value = U("\u5E73\u5747\u91C7\u8D2D\u5468\u671F")
    rptWs.Range("K4:L4").Merge
    If leadCnt > 0 Then
        rptWs.Range("K4").Value = Round(leadSum / leadCnt, 1) & U(" \u5929")
    Else
        rptWs.Range("K4").Value = "--"
    End If
    rptWs.Range("K3:L4").Interior.Color = RGB(245, 245, 247): rptWs.Range("K4").Font.Color = RGB(29, 29, 31)

    With rptWs.Range("A3:L3")
        .Font.Name = FONT_MAIN: .Font.Size = 9: .Font.Color = RGB(110, 110, 115)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    With rptWs.Range("A4:L4")
        .Font.Name = FONT_MAIN: .Font.Size = 13: .Font.Bold = True
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    rptWs.Rows(3).RowHeight = 18: rptWs.Rows(4).RowHeight = 26

    ' ================= Section 1: Date Arrival Aggregation (A6:F...) =================
    rptWs.Range("A6").Value = U("\u9884\u8BA1\u5230\u8D27")
    rptWs.Range("B6").Value = U("\u5DF2\u5230\u8D27\u91CF")
    rptWs.Range("C6").Value = U("\u5F85\u5230\u8D27\u91CF")
    rptWs.Range("D6").Value = U("\u5F53\u671F\u5408\u8BA1")
    rptWs.Range("E6").Value = U("\u5F53\u671F\u5360\u6BD4%")
    rptWs.Range("F6").Value = U("\u7D2F\u8BA1\u9F50\u5957\u7387%")
    With rptWs.Range("A6:F6")
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(0, 113, 227): .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    rptWs.Rows(6).RowHeight = 23

    For i = 0 To nDates - 1
        r = dStartR + i
        rptWs.Cells(r, 1).NumberFormat = "@": rptWs.Cells(r, 1).Value = dateKeys(i)
        rptWs.Cells(r, 2).Value = CDbl(dDateArr(dateKeys(i))): rptWs.Cells(r, 2).NumberFormat = "#,##0"
        rptWs.Cells(r, 3).Value = CDbl(dDatePend(dateKeys(i))): rptWs.Cells(r, 3).NumberFormat = "#,##0"
        rptWs.Cells(r, 4).Formula = "=B" & r & "+C" & r: rptWs.Cells(r, 4).NumberFormat = "#,##0"
        rptWs.Cells(r, 5).Formula = "=IF(SUM($D$" & dStartR & ":$D$" & dEndR & ")>0,D" & r & "/SUM($D$" & dStartR & ":$D$" & dEndR & "),0)"
        rptWs.Cells(r, 5).NumberFormat = "0.0%"
        rptWs.Cells(r, 6).Formula = "=IF(SUM($D$" & dStartR & ":$D$" & dEndR & ")>0,SUM($D$" & dStartR & ":D" & r & ")/SUM($D$" & dStartR & ":$D$" & dEndR & "),0)"
        rptWs.Cells(r, 6).NumberFormat = "0.0%"
        If i Mod 2 = 1 Then rptWs.Range(rptWs.Cells(r, 1), rptWs.Cells(r, 6)).Interior.Color = RGB(248, 249, 251)
        If dateKeys(i) = U("\u65E0\u4EA4\u671F/\u5F85\u5B9A") Then rptWs.Range(rptWs.Cells(r, 1), rptWs.Cells(r, 6)).Interior.Color = RGB(255, 245, 229)
        rptWs.Rows(r).RowHeight = 19
    Next i
    ' Total row for Section 1
    rptWs.Cells(dEndR + 1, 1).Value = U("\u5408\u8BA1")
    rptWs.Cells(dEndR + 1, 2).Formula = "=SUM(B" & dStartR & ":B" & dEndR & ")": rptWs.Cells(dEndR + 1, 2).NumberFormat = "#,##0"
    rptWs.Cells(dEndR + 1, 3).Formula = "=SUM(C" & dStartR & ":C" & dEndR & ")": rptWs.Cells(dEndR + 1, 3).NumberFormat = "#,##0"
    rptWs.Cells(dEndR + 1, 4).Formula = "=SUM(D" & dStartR & ":D" & dEndR & ")": rptWs.Cells(dEndR + 1, 4).NumberFormat = "#,##0"
    rptWs.Cells(dEndR + 1, 5).Formula = "=SUM(E" & dStartR & ":E" & dEndR & ")": rptWs.Cells(dEndR + 1, 5).NumberFormat = "0.0%"
    rptWs.Cells(dEndR + 1, 6).Value = "100.0%"
    With rptWs.Range(rptWs.Cells(dEndR + 1, 1), rptWs.Cells(dEndR + 1, 6))
        .Font.Bold = True: .Interior.Color = RGB(235, 244, 255)
    End With
    With rptWs.Range(rptWs.Cells(6, 1), rptWs.Cells(dEndR + 1, 6))
        .Font.Name = FONT_MAIN: .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(229, 229, 234): .Borders.Weight = xlThin
    End With

    ' ================= Stacked Column + Cumulative Line Combo Chart (H6:M22) =================
    Set chObj = rptWs.ChartObjects.Add(Left:=rptWs.Range("H6").Left, Top:=rptWs.Range("H6").Top, Width:=520#, Height:=310#)
    With chObj.Chart
        .ChartType = xlColumnStacked
        .SetSourceData Source:=rptWs.Range("A6:C" & dEndR)
        .SeriesCollection.NewSeries
        .SeriesCollection(3).Name = "=" & rptWs.Name & "!$F$6"
        .SeriesCollection(3).Values = rptWs.Range("F" & dStartR & ":F" & dEndR)
        .SeriesCollection(3).XValues = rptWs.Range("A" & dStartR & ":A" & dEndR)
        .SeriesCollection(3).ChartType = xlLineMarkers
        .SeriesCollection(3).AxisGroup = xlSecondary

        .HasTitle = True
        .ChartTitle.Text = U("\u9884\u8BA1\u5230\u8D27\u6CE2\u5CF0\uFF08\u5DF2\u5230/\u5F85\u5230\u5806\u79EF\uFF09\u4E0E\u7D2F\u8BA1\u9F50\u5957\u7387\u66F2\u7EBF")
        .ChartTitle.Font.Name = FONT_MAIN: .ChartTitle.Font.Size = 11.5: .ChartTitle.Font.Bold = True: .ChartTitle.Font.Color = RGB(29, 29, 31)
        .Legend.Position = xlLegendPositionTop
        .Legend.Font.Name = FONT_MAIN: .Legend.Font.Size = 9
        .ChartArea.Format.Line.ForeColor.RGB = RGB(229, 229, 234)
        .PlotArea.Format.Line.Visible = msoFalse

        On Error Resume Next
        .SeriesCollection(1).Format.Fill.ForeColor.RGB = RGB(52, 199, 89)
        .SeriesCollection(2).Format.Fill.ForeColor.RGB = RGB(0, 122, 255)
        .SeriesCollection(3).Format.Line.ForeColor.RGB = RGB(255, 59, 48)
        .SeriesCollection(3).Format.Line.Weight = 2.25
        .SeriesCollection(3).Smooth = False
        .SeriesCollection(3).MarkerStyle = xlMarkerStyleCircle
        .SeriesCollection(3).MarkerSize = 6
        .SeriesCollection(3).MarkerForegroundColor = RGB(255, 59, 48)
        .SeriesCollection(3).MarkerBackgroundColor = RGB(255, 255, 255)
        .SeriesCollection(3).HasDataLabels = True
        .SeriesCollection(3).DataLabels.NumberFormat = "0.0%"
        .SeriesCollection(3).DataLabels.Font.Name = FONT_MAIN: .SeriesCollection(3).DataLabels.Font.Size = 8
        .Axes(xlValue, xlSecondary).MinimumScale = 0
        .Axes(xlValue, xlSecondary).MaximumScale = 1
        .Axes(xlValue, xlSecondary).TickLabels.NumberFormat = "0%"
        On Error GoTo ErrPMC
    End With

    ' ================= Section 2: Buyer Expediting Scorecard =================
    curR = dEndR + 4
    If curR < 24 Then curR = 24
    rptWs.Range("A" & curR & ":F" & curR).Merge
    rptWs.Cells(curR, 1).Value = U("\u4E00\u3001\u4E0B\u5355\u4EBA\u5458\u50AC\u6599\u7EA2\u9ED1\u699C\uFF08\u6309\u4EBA\u8DDF\u8FDB\u9F50\u5957\u7387\uFF09")
    rptWs.Cells(curR, 1).Font.Name = FONT_MAIN: rptWs.Cells(curR, 1).Font.Size = 11: rptWs.Cells(curR, 1).Font.Bold = True
    curR = curR + 1
    bStartR = curR
    rptWs.Cells(curR, 1).Value = U("\u4E0B\u5355\u4EBA\u5458"): rptWs.Cells(curR, 2).Value = U("\u8D1F\u8D23\u9879\u6570")
    rptWs.Cells(curR, 3).Value = U("\u603B\u8BF7\u8D2D\u91CF"): rptWs.Cells(curR, 4).Value = U("\u6B20\u6599\u9879\u6570")
    rptWs.Cells(curR, 5).Value = U("\u5DF2\u903E\u671F\u9879\u6570"): rptWs.Cells(curR, 6).Value = U("\u6570\u91CF\u9F50\u5957\u7387%")
    With rptWs.Range(rptWs.Cells(curR, 1), rptWs.Cells(curR, 6))
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(71, 85, 105): .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    rptWs.Rows(curR).RowHeight = 22
    bKeys = dBuyerTot.Keys
    For i = 0 To UBound(bKeys)
        curR = curR + 1
        buyer = CStr(bKeys(i))
        rptWs.Cells(curR, 1).Value = buyer
        rptWs.Cells(curR, 2).Value = CLng(dBuyerCnt(buyer))
        rptWs.Cells(curR, 3).Value = CDbl(dBuyerTot(buyer)): rptWs.Cells(curR, 3).NumberFormat = "#,##0"
        rptWs.Cells(curR, 4).Value = CLng(dBuyerPendCnt(buyer))
        rptWs.Cells(curR, 5).Value = CLng(dBuyerOver(buyer))
        If CDbl(dBuyerTot(buyer)) > 0 Then
            rptWs.Cells(curR, 6).Value = CDbl(dBuyerArr(buyer)) / CDbl(dBuyerTot(buyer))
        Else
            rptWs.Cells(curR, 6).Value = 0
        End If
        rptWs.Cells(curR, 6).NumberFormat = "0.0%"
        If CLng(dBuyerOver(buyer)) > 0 Then
            rptWs.Cells(curR, 5).Interior.Color = RGB(254, 226, 226)
            rptWs.Cells(curR, 5).Font.Color = RGB(215, 0, 21): rptWs.Cells(curR, 5).Font.Bold = True
        End If
        rptWs.Rows(curR).RowHeight = 19
    Next i
    bEndR = curR
    With rptWs.Range(rptWs.Cells(bStartR, 1), rptWs.Cells(bEndR, 6))
        .Font.Name = FONT_MAIN: .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(229, 229, 234): .Borders.Weight = xlThin
    End With

    ' ================= Section 3: Long Lead Time / Latest Arrival Top 10 (H..M parallel) =================
    curR = bStartR - 1
    rptWs.Range("H" & curR & ":M" & curR).Merge
    rptWs.Cells(curR, 8).Value = U("\u4E8C\u3001\u6700\u665A\u5230\u8D27 / \u957F\u4EA4\u671F\u5361\u70B9\u7269\u6599 Top 10\uFF08\u5173\u952E\u8DEF\u5F84\uFF09")
    rptWs.Cells(curR, 8).Font.Name = FONT_MAIN: rptWs.Cells(curR, 8).Font.Size = 11: rptWs.Cells(curR, 8).Font.Bold = True
    curR = curR + 1
    rptWs.Cells(curR, 8).Value = U("\u54C1\u53F7"): rptWs.Cells(curR, 9).Value = U("\u54C1\u540D")
    rptWs.Cells(curR, 10).Value = U("\u6570\u91CF"): rptWs.Cells(curR, 11).Value = U("\u4E0B\u5355\u4EBA")
    rptWs.Cells(curR, 12).Value = U("\u9884\u8BA1\u5230\u8D27"): rptWs.Cells(curR, 13).Value = U("\u91C7\u8D2D\u5468\u671F(\u5929)")
    With rptWs.Range(rptWs.Cells(curR, 8), rptWs.Cells(curR, 13))
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(88, 86, 214): .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    maxShow = ltN: If maxShow > 10 Then maxShow = 10
    For i = 1 To maxShow
        curR = curR + 1
        rptWs.Cells(curR, 8).Value = ltRecs(i)(2)
        rptWs.Cells(curR, 9).Value = ltRecs(i)(3)
        rptWs.Cells(curR, 10).Value = ltRecs(i)(4)
        rptWs.Cells(curR, 11).Value = ltRecs(i)(5)
        rptWs.Cells(curR, 12).Value = ltRecs(i)(6)
        If CLng(ltRecs(i)(1)) >= 0 Then rptWs.Cells(curR, 13).Value = CLng(ltRecs(i)(1)) Else rptWs.Cells(curR, 13).Value = "--"
        If i Mod 2 = 0 Then rptWs.Range(rptWs.Cells(curR, 8), rptWs.Cells(curR, 13)).Interior.Color = RGB(248, 249, 251)
    Next i
    With rptWs.Range(rptWs.Cells(bStartR, 8), rptWs.Cells(bStartR + maxShow, 13))
        .Font.Name = FONT_MAIN: .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(229, 229, 234): .Borders.Weight = xlThin
    End With

    ' ================= Section 4: Shortage / Expediting List =================
    curR = bEndR
    If bStartR + maxShow > curR Then curR = bStartR + maxShow
' ================= Section 3.5: Critical Parts Status Monitor =================
    curR = curR + 3
    rptWs.Range("A" & curR & ":H" & curR).Merge
    rptWs.Cells(curR, 1).Value = U("\u2605 \u5173\u952E\u7269\u6599\u4E13\u9879\u8FFD\u8E2A\u6E05\u5355\uFF08\u5173\u952E\u8BCD\uFF1A") & critKwStr & U(" \u00B7 \u5171\u68C0\u51FA ") & critN & U(" \u9879\uFF09")
    rptWs.Cells(curR, 1).Font.Name = FONT_MAIN: rptWs.Cells(curR, 1).Font.Size = 11: rptWs.Cells(curR, 1).Font.Bold = True
    rptWs.Cells(curR, 1).Font.Color = RGB(198, 105, 0)
    curR = curR + 1
    dStartR = curR
    rptWs.Cells(curR, 1).Value = U("\u5173\u952E\u7C7B\u522B"): rptWs.Cells(curR, 2).Value = U("\u54C1\u53F7")
    rptWs.Cells(curR, 3).Value = U("\u54C1\u540D"): rptWs.Cells(curR, 4).Value = U("\u8BF7\u8D2D\u6570\u91CF")
    rptWs.Cells(curR, 5).Value = U("\u4E0B\u5355\u4EBA\u5458"): rptWs.Cells(curR, 6).Value = U("BOM\u53D1\u51FA")
    rptWs.Cells(curR, 7).Value = U("\u9884\u8BA1\u5230\u8D27"): rptWs.Cells(curR, 8).Value = U("\u5230\u8D27\u72B6\u6001")
    With rptWs.Range(rptWs.Cells(curR, 1), rptWs.Cells(curR, 8))
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(217, 119, 6): .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    rptWs.Rows(curR).RowHeight = 22
    If critN = 0 Then
        curR = curR + 1
        rptWs.Range("A" & curR & ":H" & curR).Merge
        rptWs.Cells(curR, 1).Value = U("\u5F53\u524D\u6570\u636E\u8868\u4E2D\u672A\u68C0\u51FA\u5305\u542B\u4E0A\u8FF0\u5173\u952E\u8BCD\u7684\u7269\u6599\u3002")
        rptWs.Cells(curR, 1).Font.Color = RGB(110, 110, 115)
        rptWs.Rows(curR).RowHeight = 20
    Else
        For i = 1 To critN
            curR = curR + 1
            rptWs.Cells(curR, 1).Value = critRecs(i)(0): rptWs.Cells(curR, 1).Font.Bold = True
            rptWs.Cells(curR, 2).Value = critRecs(i)(1)
            rptWs.Cells(curR, 3).Value = critRecs(i)(2)
            rptWs.Cells(curR, 4).Value = critRecs(i)(3): rptWs.Cells(curR, 4).NumberFormat = "#,##0"
            rptWs.Cells(curR, 5).Value = critRecs(i)(4)
            rptWs.Cells(curR, 6).Value = critRecs(i)(5)
            rptWs.Cells(curR, 7).Value = critRecs(i)(6)
            critStatus = CStr(critRecs(i)(7))
            rptWs.Cells(curR, 8).Value = critStatus
            rptWs.Cells(curR, 8).Font.Bold = True
            If critStatus = U("\u5DF2\u5230\u8D27") Then
                rptWs.Cells(curR, 8).Interior.Color = RGB(234, 249, 238): rptWs.Cells(curR, 8).Font.Color = RGB(36, 138, 61)
            ElseIf critStatus = U("\u5DF2\u903E\u671F") Then
                rptWs.Cells(curR, 8).Interior.Color = RGB(254, 226, 226): rptWs.Cells(curR, 8).Font.Color = RGB(215, 0, 21)
            ElseIf critStatus = U("3\u5929\u5185\u5230\u671F") Or critStatus = U("\u65E0\u4EA4\u671F") Then
                rptWs.Cells(curR, 8).Interior.Color = RGB(255, 245, 229): rptWs.Cells(curR, 8).Font.Color = RGB(198, 105, 0)
            Else
                rptWs.Cells(curR, 8).Interior.Color = RGB(235, 244, 255): rptWs.Cells(curR, 8).Font.Color = RGB(0, 122, 255)
            End If
            rptWs.Rows(curR).RowHeight = 19
        Next i
    End If
    With rptWs.Range(rptWs.Cells(dStartR, 1), rptWs.Cells(curR, 8))
        .Font.Name = FONT_MAIN: .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(229, 229, 234): .Borders.Weight = xlThin
    End With
    curR = curR + 3
    rptWs.Range("A" & curR & ":G" & curR).Merge
    rptWs.Cells(curR, 1).Value = U("\u4E09\u3001\u7D27\u6025\u6B20\u6599\u50AC\u6599\u6E05\u5355\uFF08\u5DF2\u5254\u9664\u5DF2\u5230\u8D27\uFF0C\u6309\u903E\u671F/\u7D27\u6025\u4F18\u5148\u6392\u5E8F\uFF0C\u6700\u591A\u5C55\u793A\u524D50\u9879\uFF09")
    rptWs.Cells(curR, 1).Font.Name = FONT_MAIN: rptWs.Cells(curR, 1).Font.Size = 11: rptWs.Cells(curR, 1).Font.Bold = True
    curR = curR + 1
    dStartR = curR
    rptWs.Cells(curR, 1).Value = U("\u9884\u8B66\u7EA7\u522B"): rptWs.Cells(curR, 2).Value = U("\u54C1\u53F7")
    rptWs.Cells(curR, 3).Value = U("\u54C1\u540D"): rptWs.Cells(curR, 4).Value = U("\u6B20\u6599\u6570\u91CF")
    rptWs.Cells(curR, 5).Value = U("\u4E0B\u5355\u4EBA\u5458"): rptWs.Cells(curR, 6).Value = U("\u9884\u8BA1\u5230\u8D27")
    rptWs.Cells(curR, 7).Value = U("\u539F\u5907\u6CE8")
    With rptWs.Range(rptWs.Cells(curR, 1), rptWs.Cells(curR, 7))
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(215, 0, 21): .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    rptWs.Rows(curR).RowHeight = 22
    maxShow = pendN: If maxShow > 50 Then maxShow = 50
    For i = 1 To maxShow
        curR = curR + 1
        prio = CLng(pendRecs(i)(0))
        If prio = 1 Then
            rptWs.Cells(curR, 1).Value = U("\u5DF2\u903E\u671F")
            rptWs.Cells(curR, 1).Interior.Color = RGB(254, 226, 226): rptWs.Cells(curR, 1).Font.Color = RGB(215, 0, 21): rptWs.Cells(curR, 1).Font.Bold = True
        ElseIf prio = 2 Then
            rptWs.Cells(curR, 1).Value = U("3\u5929\u5185\u5230\u671F")
            rptWs.Cells(curR, 1).Interior.Color = RGB(255, 245, 229): rptWs.Cells(curR, 1).Font.Color = RGB(198, 105, 0): rptWs.Cells(curR, 1).Font.Bold = True
        ElseIf prio = 3 Then
            rptWs.Cells(curR, 1).Value = U("\u65E0\u4EA4\u671F")
            rptWs.Cells(curR, 1).Interior.Color = RGB(254, 243, 199): rptWs.Cells(curR, 1).Font.Color = RGB(180, 83, 9): rptWs.Cells(curR, 1).Font.Bold = True
        Else
            rptWs.Cells(curR, 1).Value = U("\u5728\u9014")
            rptWs.Cells(curR, 1).Interior.Color = RGB(235, 244, 255): rptWs.Cells(curR, 1).Font.Color = RGB(0, 122, 255)
        End If
        rptWs.Cells(curR, 2).Value = pendRecs(i)(2)
        rptWs.Cells(curR, 3).Value = pendRecs(i)(3)
        rptWs.Cells(curR, 4).Value = pendRecs(i)(4): rptWs.Cells(curR, 4).NumberFormat = "#,##0"
        rptWs.Cells(curR, 5).Value = pendRecs(i)(5)
        rptWs.Cells(curR, 6).Value = pendRecs(i)(6)
        rptWs.Cells(curR, 7).Value = pendRecs(i)(7)
        rptWs.Rows(curR).RowHeight = 19
    Next i
    With rptWs.Range(rptWs.Cells(dStartR, 1), rptWs.Cells(curR, 7))
        .Font.Name = FONT_MAIN: .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(229, 229, 234): .Borders.Weight = xlThin
    End With

    ' ================= Section 5: Unique Part No. Summary & Duplicate Order Alert =================
    curR = curR + 3
    rptWs.Range("A" & curR & ":H" & curR).Merge
    rptWs.Cells(curR, 1).Value = U("\u56DB\u3001\u552F\u4E00\u54C1\u53F7\u5408\u5E76\u6C47\u603B\u4E0E\u7591\u4F3C\u91CD\u5355\u9632\u5446\uFF08\u591A\u6B21\u8BF7\u8D2D\u54C1\u53F7\u5DF2\u81EA\u52A8\u5408\u5E76\uFF09")
    rptWs.Cells(curR, 1).Font.Name = FONT_MAIN: rptWs.Cells(curR, 1).Font.Size = 11: rptWs.Cells(curR, 1).Font.Bold = True
    curR = curR + 1
    dStartR = curR
    rptWs.Cells(curR, 1).Value = U("\u54C1\u53F7"): rptWs.Cells(curR, 2).Value = U("\u54C1\u540D")
    rptWs.Cells(curR, 3).Value = U("\u8BF7\u8D2D\u6B21\u6570"): rptWs.Cells(curR, 4).Value = U("\u603B\u9700\u6C42\u91CF")
    rptWs.Cells(curR, 5).Value = U("\u5DF2\u5230\u8D27\u91CF"): rptWs.Cells(curR, 6).Value = U("\u6B20\u6599\u91CF")
    rptWs.Cells(curR, 7).Value = U("\u6700\u665A\u9884\u8BA1\u5230\u8D27"): rptWs.Cells(curR, 8).Value = U("\u67E5\u91CD/\u4E0B\u5355\u4EBA")
    With rptWs.Range(rptWs.Cells(curR, 1), rptWs.Cells(curR, 8))
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(15, 41, 66): .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    rptWs.Rows(curR).RowHeight = 22
    pnKeys = dPNQty.Keys
    For i = 0 To UBound(pnKeys)
        curR = curR + 1
        pn = CStr(pnKeys(i))
        rptWs.Cells(curR, 1).Value = pn
        rptWs.Cells(curR, 2).Value = CStr(dPNName(pn))
        rptWs.Cells(curR, 3).Value = CLng(dPNCnt(pn))
        rptWs.Cells(curR, 4).Value = CDbl(dPNQty(pn)): rptWs.Cells(curR, 4).NumberFormat = "#,##0"
        rptWs.Cells(curR, 5).Value = CDbl(dPNArr(pn)): rptWs.Cells(curR, 5).NumberFormat = "#,##0"
        rptWs.Cells(curR, 6).Formula = "=D" & curR & "-E" & curR: rptWs.Cells(curR, 6).NumberFormat = "#,##0"
        If CDbl(dPNMaxDt(pn)) > 0 Then
            rptWs.Cells(curR, 7).Value = Format(CDate(CDbl(dPNMaxDt(pn))), "yyyy/m/d")
        Else
            rptWs.Cells(curR, 7).Value = U("\u5F85\u5B9A")
        End If
        If CBool(dPNDupFlag(pn)) Then
            rptWs.Cells(curR, 8).Value = U("[\u7591\u4F3C\u91CD\u5355] ") & CStr(dPNBuyers(pn))
            rptWs.Range(rptWs.Cells(curR, 1), rptWs.Cells(curR, 8)).Interior.Color = RGB(254, 243, 199)
        Else
            rptWs.Cells(curR, 8).Value = CStr(dPNBuyers(pn))
            If i Mod 2 = 1 Then rptWs.Range(rptWs.Cells(curR, 1), rptWs.Cells(curR, 8)).Interior.Color = RGB(248, 249, 251)
        End If
        rptWs.Rows(curR).RowHeight = 19
    Next i
    With rptWs.Range(rptWs.Cells(dStartR, 1), rptWs.Cells(curR, 8))
        .Font.Name = FONT_MAIN: .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(229, 229, 234): .Borders.Weight = xlThin
    End With

    rptWs.Columns("A").ColumnWidth = 14
    rptWs.Columns("B").ColumnWidth = 15
    rptWs.Columns("C").ColumnWidth = 16
    rptWs.Columns("D:F").ColumnWidth = 11
    rptWs.Columns("G").ColumnWidth = 13
    rptWs.Columns("H").ColumnWidth = 14
    rptWs.Columns("I").ColumnWidth = 16
    rptWs.Columns("J:M").ColumnWidth = 12

    Application.ScreenUpdating = prevScreen
    MsgBox U("\u300APMC \u7269\u6599\u9F50\u5957\u4E0E\u4EA4\u671F\u50AC\u6599\u603B\u63A7\u770B\u677F\u300B\u5DF2\u751F\u6210\uFF01") & vbCrLf & _
           U("\u00B7 \u603B\u8BF7\u8D2D\u91CF\uFF1A") & Format(totQty, "#,##0") & U(" | \u6B20\u6599\u9879\u6570\uFF1A") & pendN & U(" | \u5DF2\u903E\u671F\uFF1A") & overCnt & U(" | \u65E0\u4EA4\u671F\uFF1A") & noDateCnt, _
           vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrPMC:
    Application.ScreenUpdating = prevScreen
    MsgBox U("\u751F\u6210 PMC \u9F50\u5957\u770B\u677F\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_InsertTypeDropdown()
    Dim ws As Worksheet, tgtRg As Range, usedLastR As Long
    Dim choiceStr As String, choiceVal As Long, optList As String
    Dim colorAns As VbMsgBoxResult, items As Variant, i As Long, fc As FormatCondition
    Dim bgColors(0 To 5) As Long, fgColors(0 To 5) As Long

    On Error GoTo ErrDrop
    Set ws = EnsureActiveWorksheet(U("\u7C7B\u578B\u4E0B\u62C9"))
    If ws Is Nothing Then Exit Sub
    Set tgtRg = PromptPickTargetCells(U("\u7C7B\u578B\u4E0B\u62C9"))
    If tgtRg Is Nothing Then Exit Sub
    Set ws = tgtRg.Worksheet

    ' Clamp full-column selection cleanly so Excel does not hang
    If tgtRg.Rows.Count >= 100000 Then
        usedLastR = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
        If usedLastR < 20 Then usedLastR = 50
        Set tgtRg = ws.Range(ws.Cells(2, tgtRg.Column), ws.Cells(usedLastR, tgtRg.Column + tgtRg.Columns.Count - 1))
    End If

    choiceStr = InputBox( _
        U("\u8BF7\u9009\u62E9\u8981\u5728\u5F53\u524D\u9009\u533A\u6DFB\u52A0\u7684\u3010\u4E0B\u62C9\u9009\u9879\u7C7B\u578B\u3011\uFF1A") & vbCrLf & _
        U("  1 = \u4EFB\u52A1\u8FDB\u5EA6\uFF08\u672A\u5F00\u59CB,\u8FDB\u884C\u4E2D,\u5DF2\u5B8C\u6210,\u5DF2\u5EF6\u671F,\u6682\u505C\uFF09") & vbCrLf & _
        U("  2 = \u7269\u6599\u9F50\u5957\uFF08\u5DF2\u5230\u8D27,\u5728\u9014,\u903E\u671F\u672A\u5230,\u4EA4\u671F\u5F85\u5B9A,\u90E8\u5206\u5230\u8D27\uFF09") & vbCrLf & _
        U("  3 = \u7B80\u660E\u786E\u8BA4\uFF08Y,N,\u5F85\u786E\u8BA4\uFF09") & vbCrLf & _
        U("  4 = \u98CE\u9669\u7B49\u7EA7\uFF08\u9AD8\u98CE\u9669,\u4E2D\u98CE\u9669,\u4F4E\u98CE\u9669,\u65E0\u98CE\u9669\uFF09") & vbCrLf & _
        U("  5 = \u804C\u80FD\u90E8\u95E8\uFF08\u673A\u68B0,\u5149\u5B66,\u7B97\u6CD5,\u7535\u8DEF,PLC,\u8F6F\u4EF6,\u552E\u540E,\u54C1\u8D28,\u751F\u4EA7,\u4E1A\u52A1,\u91C7\u8D2D,\u4EA7\u54C1,\u9879\u76EE\uFF09") & vbCrLf & _
        U("  6 = \u4F18\u5148\u7EA7\uFF08P0-\u7D27\u6025,P1-\u9AD8,P2-\u4E2D,P3-\u4F4E\uFF09") & vbCrLf & _
        U("  0 = \u81EA\u5B9A\u4E49\u4E0B\u62C9\u9879\uFF08\u624B\u5DE5\u8F93\u5165\u9017\u53F7\u5206\u9694\u9009\u9879\uFF09") & vbCrLf & _
        U("  9 = \u6E05\u9664\u5F53\u524D\u9009\u533A\u7684\u4E0B\u62C9\u83DC\u5355\u4E0E\u914D\u8272"), _
        U("DFM \u5DE5\u5177\u7BB1 - \u4E00\u952E\u7C7B\u578B\u4E0B\u62C9\u9009\u9879\u5361"), "1")
    If StrPtr(choiceStr) = 0 Then Exit Sub
    choiceVal = CLng(Val(Trim(choiceStr)))

    If choiceVal = 9 Then
        tgtRg.Validation.Delete
        tgtRg.FormatConditions.Delete
        MsgBox U("\u5DF2\u6E05\u9664\u9009\u4E2D\u533A\u57DF\u7684\u4E0B\u62C9\u83DC\u5355\u4E0E\u6761\u4EF6\u914D\u8272\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If

    Select Case choiceVal
        Case 1: optList = U("\u672A\u5F00\u59CB,\u8FDB\u884C\u4E2D,\u5DF2\u5B8C\u6210,\u5DF2\u5EF6\u671F,\u6682\u505C")
        Case 2: optList = U("\u5DF2\u5230\u8D27,\u5728\u9014,\u903E\u671F\u672A\u5230,\u4EA4\u671F\u5F85\u5B9A,\u90E8\u5206\u5230\u8D27")
        Case 3: optList = U("Y,N,\u5F85\u786E\u8BA4")
        Case 4: optList = U("\u9AD8\u98CE\u9669,\u4E2D\u98CE\u9669,\u4F4E\u98CE\u9669,\u65E0\u98CE\u9669")
        Case 5: optList = U("\u673A\u68B0,\u5149\u5B66,\u7B97\u6CD5,\u7535\u8DEF,PLC,\u8F6F\u4EF6,\u552E\u540E,\u54C1\u8D28,\u751F\u4EA7,\u4E1A\u52A1,\u91C7\u8D2D,\u4EA7\u54C1,\u9879\u76EE")
        Case 6: optList = U("P0-\u7D27\u6025,P1-\u9AD8,P2-\u4E2D,P3-\u4F4E")
        Case 0
            optList = InputBox(U("\u8BF7\u8F93\u5165\u81EA\u5B9A\u4E49\u4E0B\u62C9\u9009\u9879\uFF08\u7528\u9017\u53F7\u6216\u987F\u53F7\u5206\u9694\uFF0C\u4F8B\u5982\uFF1A\u9009\u9879A,\u9009\u9879B,\u9009\u9879C\uFF09\uFF1A"), U("\u81EA\u5B9A\u4E49\u4E0B\u62C9\u9009\u9879"), U("\u5F85\u786E\u8BA4,\u5DF2\u786E\u8BA4,\u5DF2\u9A73\u56DE"))
            If StrPtr(optList) = 0 Then Exit Sub
            optList = Replace(Replace(Trim(optList), U("\uFF0C"), ","), U("\u3001"), ",")
        Case Else
            Exit Sub
    End Select
    If Len(optList) = 0 Then Exit Sub

    With tgtRg.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:=optList
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowInput = True
        .ShowError = True
    End With

    colorAns = MsgBox(U("\u4E0B\u62C9\u9009\u9879\u5361\u5DF2\u6DFB\u52A0\u81F3 ") & tgtRg.Address(False, False) & U("\uFF01") & vbCrLf & U("\u662F\u5426\u540C\u65F6\u4E3A\u5404\u9009\u9879\u81EA\u52A8\u914D\u7F6E Apple UI \u80F6\u56CA\u6761\u4EF6\u914D\u8272\uFF1F"), vbYesNo + vbQuestion, U("DFM \u5DE5\u5177\u7BB1"))
    If colorAns = vbYes Then
        bgColors(0) = RGB(234, 249, 238): fgColors(0) = RGB(36, 138, 61)
        bgColors(1) = RGB(235, 244, 255): fgColors(1) = RGB(0, 122, 255)
        bgColors(2) = RGB(254, 226, 226): fgColors(2) = RGB(215, 0, 21)
        bgColors(3) = RGB(255, 245, 229): fgColors(3) = RGB(198, 105, 0)
        bgColors(4) = RGB(241, 240, 255): fgColors(4) = RGB(88, 86, 214)
        bgColors(5) = RGB(242, 242, 247): fgColors(5) = RGB(99, 99, 102)
        tgtRg.FormatConditions.Delete
        items = Split(optList, ",")
        For i = 0 To UBound(items)
            If Len(Trim(CStr(items(i)))) > 0 And i <= 12 Then
                Set fc = tgtRg.FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""" & Trim(CStr(items(i))) & """")
                fc.Interior.Color = bgColors(i Mod 6)
                fc.Font.Color = fgColors(i Mod 6)
                fc.Font.Bold = True
            End If
        Next i
    End If
    Exit Sub
ErrDrop:
    MsgBox U("\u8BBE\u7F6E\u4E0B\u62C9\u9009\u9879\u5361\u5931\u8D25: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Excel_CreateSetUpSchedule()
    Dim wb As Workbook, ws As Worksheet
    Dim projName As String, stStr As String, durStr As String
    Dim dStart As Date, dEnd As Date
    Dim totalDays As Long, viewCols As Long, maxOffset As Long
    Dim r As Long, c As Long, lastRow As Long, colEnd As Long
    Dim sb As Shape, btnToday As Shape
    Dim sbLeft As Double, sbTop As Double, sbWidth As Double, sbHeight As Double
    Dim ganttRng As Range, wkRng As Range, fc As FormatCondition
    Dim items(0 To 16) As Variant, itIdx As Long, stageStartR As Long
    Dim curItem As Variant, edgeIdx As Variant
    Dim d1 As Long, d2 As Long, d3 As Long, d4 As Long, d5 As Long, d6 As Long, d7 As Long
    Dim p1S As Long, p1E As Long, p2S As Long, p2E As Long, p3S As Long, p3E As Long
    Dim p4S As Long, p4E As Long, p5S As Long, p5E As Long, p6S As Long, p6E As Long, p7S As Long, p7E As Long
    Dim s1a As Long, s4a As Long, s4b As Long, s5a As Long, s5b As Long, s6a As Long, s7a As Long, s7b As Long
    Dim offAddr As String, todayAddr As String

    On Error GoTo ErrSU
    Set wb = ActiveWorkbook

    projName = InputBox(U("\u8BF7\u8F93\u5165 Set Up \u9879\u76EE\u540D\u79F0\uFF08\u7528\u4E8E\u9876\u90E8\u6807\u9898\u4E0E\u5DE5\u4F5C\u8868\u540D\uFF09\uFF1A"), U("DFM \u4E00\u952E\u751F\u6210 Set Up \u8BA1\u5212\u8868 - \u7B2C1\u6B65"), U("XXX-\u9879\u76EE Set Up\u8BA1\u5212"))
    projName = Trim(projName)
    If projName = "" Then Exit Sub

    stStr = InputBox(U("\u8BF7\u8F93\u5165 Set Up \u5F00\u59CB\u65E5\u671F ST\uFF08\u4FEE\u6539\u8868\u5185 B2 \u53EF\u968F\u65F6\u8054\u52A8\u6574\u8868\uFF09\uFF1A"), U("DFM Set Up \u8BA1\u5212\u8868 - \u7B2C2\u6B65"), Format(Date, "yyyy/m/d"))
    stStr = Trim(stStr)
    If stStr = "" Or Not IsDate(stStr) Then Exit Sub
    dStart = CDate(stStr)

    durStr = InputBox(U("\u8BF7\u8F93\u5165 Set Up \u603B\u5468\u671F\u5929\u6570\uFF08\u9ED8\u8BA4 30 \u5929\uFF0C\u5404\u9636\u6BB5\u5C06\u6309 2/2/1/7/10/3/5 \u6BD4\u4F8B\u81EA\u52A8\u5206\u914D\uFF09\uFF0C\u6216\u76F4\u63A5\u8F93\u5165\u7ED3\u675F\u65E5\u671F\uFF1A"), U("DFM Set Up \u8BA1\u5212\u8868 - \u7B2C3\u6B65"), "30")
    durStr = Trim(durStr)
    If durStr = "" Then Exit Sub
    If IsNumeric(durStr) Then
        totalDays = CLng(Val(durStr))
        If totalDays < 7 Then totalDays = 7
        dEnd = dStart + totalDays - 1
    ElseIf IsDate(durStr) Then
        dEnd = CDate(durStr)
        If dEnd < dStart Then dEnd = dStart + 29
        totalDays = CLng(dEnd - dStart) + 1
    Else
        MsgBox U("\u603B\u5468\u671F\u6216\u7ED3\u675F\u65E5\u671F\u683C\u5F0F\u65E0\u6548\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If

    viewCols = totalDays
    If viewCols > 42 Then viewCols = 42
    If viewCols < 21 Then viewCols = 21
    If totalDays > viewCols Then maxOffset = totalDays - viewCols Else maxOffset = 30
    colEnd = 9 + viewCols

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    EnsureCNHolidaySheet wb
    Set ws = wb.Worksheets.Add(After:=wb.ActiveSheet)
    On Error Resume Next
    ws.Name = SanitizeFileName(Left(projName, 26))
    If Err.Number <> 0 Then
        Err.Clear
        ws.Name = "SetUp_" & Format(Now, "hhmmss")
    End If
    On Error GoTo ErrSU
    ws.Activate

    ' ================= 1. Header A1:I5 (Exact Master Schedule Style) =================
    ws.Range("A1:I1").Merge
    ws.Range("A1").Value = projName
    With ws.Range("A1:I1")
        .Font.Name = FONT_MAIN: .Font.Size = 14: .Font.Bold = True: .Font.Color = RGB(15, 41, 66)
        .Interior.Color = RGB(209, 250, 229)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ws.Rows(1).RowHeight = 30

    ws.Range("A2").Value = "ST":   ws.Range("B2").Value = dStart: ws.Range("B2").NumberFormat = "yy/m/d"
    ws.Range("A3").Value = "ET":   ws.Range("B3").Value = dEnd:   ws.Range("B3").NumberFormat = "yy/m/d"
    ws.Range("A4").Value = "RT":   ws.Range("B4").Formula = U("=IF(AND(B2<>"""",B3<>""""),IF($L$2=""\u5DE5\u4F5C\u65E5"",NETWORKDAYS(B2,B3,\u6CD5\u5B9A\u8282\u5047\u65E5!$A$2:$A$100)+COUNTIFS(\u6CD5\u5B9A\u8282\u5047\u65E5!$C$2:$C$100,"">=""&B2,\u6CD5\u5B9A\u8282\u5047\u65E5!$C$2:$C$100,""<=""&B3),B3-B2+1),0)")
    ws.Range("A5").Value = U("\u4E1A\u52A1"): ws.Range("B5").Value = ""

    ws.Range("C2").Value = U("\u673A\u68B0"): ws.Range("D2").Value = ""
    ws.Range("C3").Value = U("\u7535\u8DEF"): ws.Range("D3").Value = ""
    ws.Range("C4").Value = U("\u4EA7\u54C1"): ws.Range("D4").Value = ""
    ws.Range("C5").Value = U("\u9879\u76EE"): ws.Range("D5").Value = ""

    ws.Range("E2").Value = U("\u552E\u540E"): ws.Range("F2").Value = ""
    ws.Range("E3").Value = "PLC":  ws.Range("F3").Value = ""
    ws.Range("E4").Value = U("\u8F6F\u4EF6"): ws.Range("F4").Value = ""
    ws.Range("E5").Value = U("\u7B97\u6CD5"): ws.Range("F5").Value = ""

    ws.Range("G2").Value = U("\u751F\u4EA7"): ws.Range("H2:I2").Merge
    ws.Range("G3").Value = U("\u54C1\u8D28"): ws.Range("H3:I3").Merge
    ws.Range("G4").Value = U("\u5149\u5B66"): ws.Range("H4:I4").Merge
    ws.Range("G5").Value = U("\u91C7\u8D2D"): ws.Range("H5:I5").Merge

    With ws.Range("A2:I5")
        .Font.Name = FONT_MAIN: .Font.Size = 10: .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Interior.Color = RGB(245, 245, 247)
    End With
    For Each curItem In Array("A2:A5", "C2:C5", "E2:E5", "G2:G5")
        With ws.Range(CStr(curItem))
            .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(71, 85, 105)
        End With
    Next curItem
    ws.Range("B2:B4").Font.Bold = True
    ws.Rows("2:5").RowHeight = 22

    ' ================= 2. Table Headers A6:I7 =================
    ws.Range("A6:A7").Merge: ws.Range("A6").Value = U("\u5185\u5BB9")
    ws.Range("B6:B7").Merge: ws.Range("B6").Value = "ITEM"
    ws.Range("C6:C7").Merge: ws.Range("C6").Value = U("\u62C5\u5F53\u90E8\u95E8")
    ws.Range("D6:D7").Merge: ws.Range("D6").Value = "DRI"
    ws.Range("E6").Value = U("\u8BA1\u5212\u5F00\u59CB"): ws.Range("E7").Value = U("\u5B9E\u9645\u5F00\u59CB")
    ws.Range("F6").Value = U("\u8BA1\u5212\u7ED3\u675F"): ws.Range("F7").Value = U("\u5B9E\u9645\u7ED3\u675F")
    ws.Range("G6").Value = U("\u5929\u6570"):     ws.Range("G7").Value = U("\u5B9E\u9645\u5929\u6570")
    ws.Range("H6").Value = U("\u4EBA\u529B\u9884\u6392"): ws.Range("H7").Value = U("\u5B9E\u9645\u4EBA\u529B")
    ws.Range("I6").Value = U("\u8BA1\u5212"):     ws.Range("I7").Value = U("\u5B9E\u884C")

    With ws.Range("A6:I7")
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Bold = True
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Interior.Color = RGB(245, 245, 247)
    End With
    ws.Range("I6").Interior.Color = RGB(238, 244, 251): ws.Range("I6").Font.Color = RGB(51, 65, 85)
    ws.Range("I7").Interior.Color = RGB(240, 250, 244): ws.Range("I7").Font.Color = RGB(21, 128, 61)
    ws.Rows(6).RowHeight = 19: ws.Rows(7).RowHeight = 19

    ' ================= 3. Proportional 7-Stage Allocation (2:2:1:7:10:3:5 = 30) =================
    d1 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 2# / 30#, 0)))
    d2 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 2# / 30#, 0)))
    d3 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 1# / 30#, 0)))
    d4 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 7# / 30#, 0)))
    d5 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 10# / 30#, 0)))
    d6 = Application.WorksheetFunction.Max(1, CLng(Round(totalDays * 3# / 30#, 0)))
    d7 = totalDays - (d1 + d2 + d3 + d4 + d5 + d6)
    If d7 < 1 Then d7 = 1

    p1S = 0:         p1E = d1 - 1
    p2S = p1E + 1:   p2E = p2S + d2 - 1
    p3S = p2E + 1:   p3E = p3S + d3 - 1
    p4S = p3E + 1:   p4E = p4S + d4 - 1
    p5S = p4E + 1:   p5E = p5S + d5 - 1
    p6S = p5E + 1:   p6E = p6S + d6 - 1
    p7S = p6E + 1:   p7E = p7S + d7 - 1

    ' Sub-item splits within each stage
    s1a = Application.WorksheetFunction.Max(1, CLng(Round(d1 * 0.5, 0)))
    If s1a >= d1 Then s1a = Application.WorksheetFunction.Max(1, d1 - 1)

    s4a = Application.WorksheetFunction.Max(1, CLng(Round(d4 * 3# / 7#, 0)))
    s4b = Application.WorksheetFunction.Max(1, CLng(Round(d4 * 2# / 7#, 0)))
    If s4a + s4b >= d4 Then s4b = Application.WorksheetFunction.Max(1, d4 - s4a - 1)

    s5a = Application.WorksheetFunction.Max(1, CLng(Round(d5 * 0.2, 0)))
    s5b = Application.WorksheetFunction.Max(1, CLng(Round(d5 * 0.3, 0)))

    s6a = Application.WorksheetFunction.Max(1, CLng(Round(d6 * 2# / 3#, 0)))
    If s6a >= d6 Then s6a = Application.WorksheetFunction.Max(1, d6 - 1)

    s7a = Application.WorksheetFunction.Max(1, CLng(Round(d7 * 2# / 5#, 0)))
    s7b = Application.WorksheetFunction.Max(1, CLng(Round(d7 * 1# / 5#, 0)))
    If s7a + s7b >= d7 Then s7b = Application.WorksheetFunction.Max(1, d7 - s7a - 1)

    ' Array(Stage, ITEM, Dept, Headcount, StartOff, EndOff)
    items(0) = Array(U("\u642C\u5165"), U("\u521D\u5B9A\u4F4D"), U("\u552E\u540E"), 6, p1S, p1S + s1a - 1)
    items(1) = Array(U("\u642C\u5165"), U("\u7CBE\u5B9A\u4F4D"), U("\u552E\u540E"), 6, Application.WorksheetFunction.Min(p1E, p1S + s1a), p1E)

    items(2) = Array(U("\u786C\u4EF6\u590D\u5F52"), U("\u9644\u4EF6\u5B89\u88C5"), U("\u673A\u68B0"), 6, p2S, p2E)
    items(3) = Array(U("\u786C\u4EF6\u590D\u5F52"), U("\u7EBF\u8DEF\u6062\u590D"), U("\u7535\u8DEF"), 6, p2S, p2E)

    items(4) = Array(U("\u80FD\u6E90\u6062\u590D"), U("\u4E8C\u6B21\u914D"), U("\u552E\u540E"), 6, p3S, p3E)

    items(5) = Array(U("\u786C\u4EF6\u786E\u8BA4"), U("IO\u53CA\u8F74\u53C2\u70B9\u68C0\u786E\u8BA4\u4EE5\u53CA\u5904\u7406"), "PLC", 6, p4S, p4S + s4a - 1)
    items(6) = Array(U("\u786C\u4EF6\u786E\u8BA4"), U("PC\u901A\u8BAF\u7B49\u786E\u8BA4\u4EE5\u53CA\u5904\u7406"), U("\u8F6F\u4EF6"), 6, Application.WorksheetFunction.Min(p4E, p4S + s4a), Application.WorksheetFunction.Min(p4E, p4S + s4a + s4b - 1))
    items(7) = Array(U("\u786C\u4EF6\u786E\u8BA4"), U("\u8F6F\u7B97\u901A\u8BAF\u7C7B\u786E\u8BA4\u4EE5\u53CA\u5904\u7406"), U("\u7B97\u6CD5"), 4, Application.WorksheetFunction.Min(p4E, p4S + s4a + s4b), p4E)

    items(8) = Array(U("\u8C03\u8BD5"), U("\u539F\u70B9\u590D\u5F52"), "PLC", 6, p5S, Application.WorksheetFunction.Min(p5E, p5S + s5a - 1))
    items(9) = Array(U("\u8C03\u8BD5"), U("\u6210\u50CF\u8C03\u673A\u7247\u786E\u8BA4"), U("\u5149\u5B66"), 2, p5S, Application.WorksheetFunction.Min(p5E, p5S + s5a - 1))
    items(10) = Array(U("\u8C03\u8BD5"), U("AOI\u7B97\u6CD5\u6D41\u7A0B\u786E\u8BA4"), U("\u7B97\u6CD5"), 4, Application.WorksheetFunction.Min(p5E, p5S + s5a), Application.WorksheetFunction.Min(p5E, p5S + s5a + s5b - 1))
    items(11) = Array(U("\u8C03\u8BD5"), U("\u5E26\u7247\u6D41\u7A0B"), U("\u552E\u540E"), 6, p5S, p5E)

    items(12) = Array(U("\u5916\u56F4\u6570\u636E"), U("CIM Online\u6D4B\u8BD5"), U("\u8F6F\u4EF6"), 4, p6S, p6S + s6a - 1)
    items(13) = Array(U("\u5916\u56F4\u6570\u636E"), U("MES/DFS\u6D4B\u8BD5"), U("\u8F6F\u4EF6"), 4, Application.WorksheetFunction.Min(p6E, p6S + s6a), p6E)

    items(14) = Array(U("\u8BD5\u722C\u5761"), U("\u9636\u6BB51\uFF0860%\u901F\u5EA6\uFF09+Debug"), U("\u552E\u540E"), 4, p7S, p7S + s7a - 1)
    items(15) = Array(U("\u8BD5\u722C\u5761"), U("\u9636\u6BB52\uFF0890%\u901F\u5EA6\uFF09+Debug"), U("\u552E\u540E"), 6, Application.WorksheetFunction.Min(p7E, p7S + s7a), Application.WorksheetFunction.Min(p7E, p7S + s7a + s7b - 1))
    items(16) = Array(U("\u8BD5\u722C\u5761"), U("\u9636\u6BB53\uFF08100%\u901F\u5EA6\uFF09+Debug"), U("\u552E\u540E"), 6, Application.WorksheetFunction.Min(p7E, p7S + s7a + s7b), p7E)

    r = 8
    stageStartR = 8
    For itIdx = 0 To UBound(items)
        curItem = items(itIdx)
        ws.Range(ws.Cells(r, 2), ws.Cells(r + 1, 2)).Merge
        ws.Range(ws.Cells(r, 3), ws.Cells(r + 1, 3)).Merge
        ws.Range(ws.Cells(r, 4), ws.Cells(r + 1, 4)).Merge

        ws.Cells(r, 1).Value = curItem(0)
        ws.Cells(r, 2).Value = curItem(1)
        ws.Cells(r, 3).Value = curItem(2)
        ws.Cells(r, 4).NumberFormat = "General"
        ws.Cells(r, 4).Formula = BuildScheduleDRIFormula(r)

        ' Plan row (r)
        ws.Cells(r, 5).Formula = "=$B$2+" & curItem(4)
        ws.Cells(r, 6).Formula = "=$B$2+" & curItem(5)
        ws.Cells(r, 7).Formula = "=IF(AND(E" & r & "<>"""",F" & r & U("<>""""),IF($L$2=""\u5DE5\u4F5C\u65E5"",NETWORKDAYS(E") & r & ",F" & r & U(",\u6CD5\u5B9A\u8282\u5047\u65E5!$A$2:$A$100)+COUNTIFS(\u6CD5\u5B9A\u8282\u5047\u65E5!$C$2:$C$100,"">=""&E") & r & U(",\u6CD5\u5B9A\u8282\u5047\u65E5!$C$2:$C$100,""<=""&F") & r & "),F" & r & "-E" & r & "+1),0)"
        ws.Cells(r, 8).Value = CLng(curItem(3))
        ws.Cells(r, 9).Value = U("\u8BA1\u5212")
        ws.Cells(r, 9).Interior.Color = RGB(238, 244, 251): ws.Cells(r, 9).Font.Color = RGB(51, 65, 85)
        ws.Range(ws.Cells(r, 5), ws.Cells(r, 8)).Interior.Color = RGB(245, 245, 247)

        ' Actual row (r+1)
        ws.Cells(r + 1, 5).Value = ""
        ws.Cells(r + 1, 6).Value = ""
        ws.Cells(r + 1, 7).Formula = "=IF(AND(E" & (r + 1) & "<>"""",F" & (r + 1) & U("<>""""),IF($L$2=""\u5DE5\u4F5C\u65E5"",NETWORKDAYS(E") & (r + 1) & ",F" & (r + 1) & U(",\u6CD5\u5B9A\u8282\u5047\u65E5!$A$2:$A$100)+COUNTIFS(\u6CD5\u5B9A\u8282\u5047\u65E5!$C$2:$C$100,"">=""&E") & (r + 1) & U(",\u6CD5\u5B9A\u8282\u5047\u65E5!$C$2:$C$100,""<=""&F") & (r + 1) & "),F" & (r + 1) & "-E" & (r + 1) & "+1),0)"
        ws.Cells(r + 1, 8).Value = ""
        ws.Cells(r + 1, 9).Value = U("\u5B9E\u884C")
        ws.Cells(r + 1, 9).Interior.Color = RGB(240, 250, 244): ws.Cells(r + 1, 9).Font.Color = RGB(21, 128, 61)

        ws.Range(ws.Cells(r, 5), ws.Cells(r + 1, 6)).NumberFormat = U("m\u6708d\u65E5")
        ws.Rows(r).RowHeight = 19
        ws.Rows(r + 1).RowHeight = 19

        If itIdx = UBound(items) Then
            ws.Range(ws.Cells(stageStartR, 1), ws.Cells(r + 1, 1)).Merge
        ElseIf items(itIdx + 1)(0) <> curItem(0) Then
            ws.Range(ws.Cells(stageStartR, 1), ws.Cells(r + 1, 1)).Merge
            stageStartR = r + 2
        End If
        r = r + 2
    Next itIdx
    lastRow = r - 1

    ' Bottom Summary Row
    ws.Range(ws.Cells(lastRow + 1, 1), ws.Cells(lastRow + 1, 4)).Merge
    ws.Cells(lastRow + 1, 1).Value = U("\u5408\u8BA1\uFF08\u603B\u5DE5\u671F / \u5CF0\u503C\u4EBA\u529B\uFF09")
    ws.Cells(lastRow + 1, 5).Formula = "=MIN(E8:E" & lastRow & ")": ws.Cells(lastRow + 1, 5).NumberFormat = U("m\u6708d\u65E5")
    ws.Cells(lastRow + 1, 6).Formula = "=MAX(F8:F" & lastRow & ")": ws.Cells(lastRow + 1, 6).NumberFormat = U("m\u6708d\u65E5")
    ws.Cells(lastRow + 1, 7).Formula = "=B4"
    ws.Cells(lastRow + 1, 8).Formula = "=MAX(H8:H" & lastRow & ")"
    ws.Cells(lastRow + 1, 9).Value = U("\u5929/\u4EBA")
    With ws.Range(ws.Cells(lastRow + 1, 1), ws.Cells(lastRow + 1, 9))
        .Font.Name = FONT_MAIN: .Font.Size = 9.5: .Font.Bold = True
        .Interior.Color = RGB(235, 244, 255)
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ws.Rows(lastRow + 1).RowHeight = 22

    With ws.Range(ws.Cells(8, 1), ws.Cells(lastRow, 9))
        .Font.Name = FONT_MAIN: .Font.Size = 9.5
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ws.Range(ws.Cells(8, 1), ws.Cells(lastRow, 1)).Font.Bold = True
    ws.Range(ws.Cells(8, 2), ws.Cells(lastRow, 2)).HorizontalAlignment = xlLeft

    ' ================= 4. Dynamic Gantt Timeline (J1:colEnd) =================
    offAddr = ws.Cells(2, colEnd).Address(True, True)
    todayAddr = ws.Cells(1, colEnd + 1).Address(True, True)
    ws.Cells(1, colEnd + 1).Formula = "=TODAY()"
    ws.Cells(1, colEnd + 1).Font.Color = RGB(255, 255, 255)

    ws.Range("J1:M1").Merge: ws.Range("J1").Value = U("\u65F6\u95F4\u8F74\u6ED1\u5757")
    With ws.Range("J1:M1")
        .Font.Name = FONT_MAIN: .Font.Size = 9: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255): .Interior.Color = C_NAVY
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ws.Range(ws.Cells(1, 14), ws.Cells(1, colEnd)).Merge
    ws.Range(ws.Cells(1, 14), ws.Cells(1, colEnd)).Interior.Color = RGB(226, 232, 240)

    ws.Range("J2:K2").Merge: ws.Range("J2").Value = U("\u6A21\u5F0F")
    With ws.Range("J2:K2")
        .Font.Name = FONT_MAIN: .Font.Size = 8.5: .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(71, 85, 105): .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ws.Range("L2:N2").Merge: ws.Range("L2").Value = U("\u81EA\u7136\u65E5")
    With ws.Range("L2:N2")
        .Font.Name = FONT_MAIN: .Font.Size = 8.5: .Font.Bold = True: .Font.Color = C_NAVY
        .Interior.Color = RGB(255, 255, 255): .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Validation.Delete
        .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=U("\u81EA\u7136\u65E5,\u5DE5\u4F5C\u65E5")
    End With
    ws.Cells(2, colEnd).Value = 0
    ws.Cells(2, colEnd).Interior.Color = RGB(245, 245, 247): ws.Cells(2, colEnd).Font.Color = RGB(245, 245, 247)

    ws.Range(ws.Cells(2, 15), ws.Cells(2, colEnd - 1)).Merge
    ws.Cells(2, 15).Formula = U("=""  \u89C6\u56FE\uFF1A""&TEXT(J3,""yyyy/m/d"")&"" ~ ""&TEXT(") & ws.Cells(3, colEnd).Address(False, False) & ",""yyyy/m/d"")&""  (+""&" & offAddr & U("&""\u5929 \u00B7 \u9ED8\u8BA4\u6BD4\u4F8B 2:2:1:7:10:3:5 = 30\u5929)""")
    With ws.Range(ws.Cells(2, 15), ws.Cells(2, colEnd - 1))
        .Font.Name = FONT_MAIN: .Font.Size = 8.5: .Font.Bold = True: .Font.Color = C_NAVY
        .Interior.Color = RGB(245, 245, 247): .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
    End With

    For c = 10 To colEnd
        ws.Range(ws.Cells(3, c), ws.Cells(5, c)).Merge
        ws.Range(ws.Cells(6, c), ws.Cells(7, c)).Merge
        If c = 10 Then
            ws.Cells(3, c).Formula = "=$B$2+" & offAddr
        Else
            ws.Cells(3, c).Formula = "=" & ws.Cells(3, c - 1).Address(False, False) & "+1"
        End If
        ws.Cells(3, c).NumberFormat = "m/d"
        ws.Cells(6, c).Formula = U("=IF(COUNTIF(\u6CD5\u5B9A\u8282\u5047\u65E5!$A$2:$A$100,") & ws.Cells(3, c).Address(False, False) & U(")>0,""\u4F11"",IF(COUNTIF(\u6CD5\u5B9A\u8282\u5047\u65E5!$C$2:$C$100,") & ws.Cells(3, c).Address(False, False) & U(")>0,""\u73ED"",MID(""\u65E5\u4E00\u4E8C\u4E09\u56DB\u4E94\u516D"",WEEKDAY(") & ws.Cells(3, c).Address(False, False) & ",1),1)))"
    Next c

    With ws.Range(ws.Cells(3, 10), ws.Cells(5, colEnd))
        .Font.Name = FONT_MAIN: .Font.Size = 9: .Font.Bold = True: .Orientation = -90
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Interior.Color = RGB(224, 236, 250)
    End With
    With ws.Range(ws.Cells(6, 10), ws.Cells(7, colEnd))
        .Font.Name = FONT_MAIN: .Font.Size = 9: .Font.Bold = True
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Interior.Color = RGB(245, 245, 247)
    End With

    ws.Columns("A").ColumnWidth = 10
    ws.Columns("B").ColumnWidth = 26
    ws.Columns("C").ColumnWidth = 9
    ws.Columns("D").ColumnWidth = 9
    ws.Columns("E:F").ColumnWidth = 10
    ws.Columns("G").ColumnWidth = 8
    ws.Columns("H").ColumnWidth = 8.5
    ws.Columns("I").ColumnWidth = 6.5
    ws.Range(ws.Columns(10), ws.Columns(colEnd)).ColumnWidth = 3.6

    sbLeft = ws.Cells(1, 14).Left + 6
    sbTop = ws.Cells(1, 14).Top + 5
    sbWidth = 260
    sbHeight = 19
    Set sb = ws.Shapes.AddFormControl(xlScrollBar, sbLeft, sbTop, sbWidth, sbHeight)
    sb.Name = "DFM_GanttScrollBar"
    With sb.ControlFormat
        .Value = 0: .Min = 0: .Max = maxOffset: .SmallChange = 3: .LargeChange = 7: .LinkedCell = offAddr
    End With

    Set btnToday = ws.Shapes.AddShape(msoShapeRoundedRectangle, sbLeft + sbWidth + 10, sbTop, 76, sbHeight)
    btnToday.Name = "DFM_BtnRefreshSchedule"
    btnToday.Adjustments(1) = 0.25
    btnToday.Fill.ForeColor.RGB = C_TECH_BLUE
    btnToday.Line.Visible = msoFalse
    With btnToday.TextFrame2
        .TextRange.Text = U("\u5237\u65B0\u65E5\u7A0B")
        .TextRange.Font.Name = FONT_MAIN: .TextRange.Font.NameFarEast = FONT_MAIN
        .TextRange.Font.Size = 8.5: .TextRange.Font.Bold = msoTrue
        .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .VerticalAnchor = msoAnchorMiddle: .TextRange.ParagraphFormat.Alignment = msoAlignCenter
    End With
    btnToday.OnAction = "Excel_RefreshActiveSchedule"

    With ws.Range(ws.Cells(1, 1), ws.Cells(lastRow + 1, colEnd)).Borders
        .LineStyle = xlContinuous: .Color = C_BORDER_MD: .Weight = xlThin
    End With
    For Each edgeIdx In Array(xlEdgeTop, xlEdgeBottom, xlEdgeLeft, xlEdgeRight)
        With ws.Range(ws.Cells(1, 1), ws.Cells(lastRow + 1, 9)).Borders(CLng(edgeIdx))
            .LineStyle = xlContinuous: .Color = C_NAVY: .Weight = xlMedium
        End With
        With ws.Range(ws.Cells(3, 10), ws.Cells(lastRow + 1, colEnd)).Borders(CLng(edgeIdx))
            .LineStyle = xlContinuous: .Color = C_NAVY: .Weight = xlMedium
        End With
    Next edgeIdx

    Set wkRng = ws.Range(ws.Cells(6, 10), ws.Cells(7, colEnd))
    wkRng.Select: wkRng.Cells(1, 1).Activate
    Set fc = wkRng.FormatConditions.Add(Type:=xlExpression, Formula1:=U("=J$6=""\u4F11"""))
    fc.Interior.Color = RGB(254, 202, 202): fc.Font.Color = RGB(255, 59, 48): fc.StopIfTrue = True
    Set fc = wkRng.FormatConditions.Add(Type:=xlExpression, Formula1:=U("=J$6=""\u73ED"""))
    fc.Interior.Color = RGB(254, 243, 199): fc.Font.Color = RGB(198, 105, 0): fc.StopIfTrue = True
    Set fc = wkRng.FormatConditions.Add(Type:=xlExpression, Formula1:=U("=OR(J$6=""\u516D"",J$6=""\u65E5"")"))
    fc.Interior.Color = C_WEEKEND_BG: fc.Font.Color = RGB(255, 59, 48)

    Set ganttRng = ws.Range(ws.Cells(8, 10), ws.Cells(lastRow, colEnd))
    ganttRng.Formula = BuildGanttUnifiedFormula(8)
    With ganttRng
        .Font.Name = FONT_MAIN: .Font.Size = 8.5: .Font.Bold = True
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    ganttRng.Select: ganttRng.Cells(1, 1).Activate
    Set fc = ganttRng.FormatConditions.Add(Type:=xlExpression, Formula1:="=LEFT(J8,1)=""+""")
    fc.Interior.Color = C_GANTT_PEND: fc.Font.Color = RGB(255, 255, 255): fc.StopIfTrue = True
    Set fc = ganttRng.FormatConditions.Add(Type:=xlExpression, Formula1:=U("=AND($I8=""\u8BA1\u5212"",J8<>"""")"))
    fc.Interior.Color = C_GANTT_PLAN: fc.Font.Color = RGB(255, 255, 255): fc.StopIfTrue = True
    Set fc = ganttRng.FormatConditions.Add(Type:=xlExpression, Formula1:=U("=AND($I8=""\u5B9E\u884C"",J8<>"""",$E8<=") & todayAddr & ",$F8>=" & todayAddr & ",J$3>=" & todayAddr & ")")
    fc.Interior.Color = C_GANTT_PROG: fc.Font.Color = RGB(15, 41, 66): fc.StopIfTrue = True
    Set fc = ganttRng.FormatConditions.Add(Type:=xlExpression, Formula1:=U("=AND($I8=""\u5B9E\u884C"",J8<>"""")"))
    fc.Interior.Color = C_GANTT_DONE: fc.Font.Color = RGB(255, 255, 255): fc.StopIfTrue = True
    Set fc = ganttRng.FormatConditions.Add(Type:=xlExpression, Formula1:=U("=J$6=""\u4F11"""))
    fc.Interior.Color = RGB(254, 242, 242): fc.StopIfTrue = True
    Set fc = ganttRng.FormatConditions.Add(Type:=xlExpression, Formula1:=U("=OR(J$6=""\u516D"",J$6=""\u65E5"")"))
    fc.Interior.Color = RGB(245, 245, 247)

    ActiveWindow.FreezePanes = False
    ws.Range("J8").Select
    ActiveWindow.FreezePanes = True
    ws.Range("B2").Select

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox U("\u300A") & projName & U("\u300B\u5DF2\u751F\u6210\uFF08\u603B\u5DE5\u671F ") & totalDays & U(" \u5929\uFF09\uFF01") & vbCrLf & _
           U("\u00B7 7 \u5927\u9636\u6BB5\u6309\u6BD4\u4F8B\u81EA\u52A8\u5206\u914D\uFF1A\u642C\u5165 ") & d1 & U("\u5929 | \u786C\u4EF6\u590D\u5F52 ") & d2 & U("\u5929 | \u80FD\u6E90\u6062\u590D ") & d3 & U("\u5929 | \u786C\u4EF6\u786E\u8BA4 ") & d4 & U("\u5929 | \u8C03\u8BD5 ") & d5 & U("\u5929 | \u5916\u56F4\u6570\u636E ") & d6 & U("\u5929 | \u8BD5\u722C\u5761 ") & d7 & U("\u5929") & vbCrLf & _
           U("\u00B7 \u4E0E\u5236\u5907\u8BA1\u5212\u5B8C\u5168\u540C\u6E90\u683C\u5F0F\uFF0C\u652F\u6301 B2 \u8054\u52A8\u6539\u671F\u3001\u4EBA\u529B\u9884\u6392\u4E0E\u52A8\u6001\u7518\u7279\u56FE\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrSU:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox U("\u751F\u6210 Set Up \u8BA1\u5212\u8868\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub Ribbon_CreatePMCKittingBoard(ByVal control As Object): Excel_CreatePMCKittingBoard: End Sub
Public Sub Ribbon_InsertTypeDropdown(ByVal control As Object): Excel_InsertTypeDropdown: End Sub
Public Sub Ribbon_CreateSetUpSchedule(ByVal control As Object): Excel_CreateSetUpSchedule: End Sub
