Attribute VB_Name = "AOI_DFM_Toolbox"
' ============================================================================
' AOI / FPD DFM PPT Toolbox (v10.2 Title Sync Isolation, Dual Area/Line-Scan Optical & Clean Remark)
' v10.2 (2026-12-18): Fix DFM_SyncTitlesAllSlides type & font-size isolation; Optical Scheme adds Area/Line-Scan 2-in-1 selector, Main Cam Qty, Short-Edge FOV grid lines & Multi-Aux Cam display; Clean RemarkBox blank bullet lines
' v10.1 (2026-12-18): Style B Apple Light Tech-Blue table headers (#E8F2FC + #0F2942 + #0071E3 bottom line, zero header vertical lines); CAD 45-deg polyline & straight vertical callouts (replace Z-elbow); Fix RemarkBox bullet spacing (18pt indent + tab stop)
' v10.0 (2026-12-18): Dual-mode Flowchart node editing (3+/3-/+N/-N/N via DFM_InsertProcessFlow + manual Delete/Ctrl+D via DFM_SyncFlowBoxSizes); Full Apple HIG visual & icon unification (restrained arrows, borders, bubbles, callouts, flowchart & Ribbon icons)
' v9.9 (2026-12-18): Merge 4 FFU buttons into 2 (DFM_InsertFFUWizard / DFM_RecalcFFUAuto); 4-dir Callout (R/L/T/B) & 4-dir Align; Remark bullet LeftMargin=15pt; 8-style Bubble numbering; Remove OpticalTable & ChangeoverRow from Ribbon; Add Quick Export PDF & Slides-to-PNG
' v9.8 (2026-12-18): Enforce strict equal width & equal height (cellW x cellH) in DFM_BatchImportPicGrid / DFM_SmartArrangePicGrid + 100%-transparent clickable backing frame (Transparency=1) to eliminate multi-size mismatch and unselectable gaps
' v9.7 (2026-12-18): Pure Mode A Smart Pic Grid (DFM_BatchImportPicGrid & DFM_SmartArrangePicGrid) - RxC matrix, top-aligned + H-centered, optional last-row center (A/B), invisible bounding frame for adaptive group resize, cross-routed with DFM_SyncFlowBoxSizes
' v9.6 (2026-12-18): Plan C - Flowchart opaque white/light Apple HIG cards + auto Z-Order above watermarks + DFM_ApplyWatermarkAllSlides send-to-back & soften + DFM_SoftenMasterWatermarks
' v9.5 (2026-12-16): Default watermark updated to GACII-JZC (VBA DFM_ApplyWatermarkAllSlides & slideMaster2.xml)
' Compat: Microsoft Office 2010 / 2013 / 2016 / 2019 / 2021 / 365 & WPS
' Palette: Apple HIG (#1D1D1F / #0071E3 / #F5F5F7 / #E5E5EA / #FF3B30 / #34C759)
' v9.4 (2026-12-13): Integrated industrial camera resolution selector (151M/100M/65M/600M/25M/20M/12M/5M + Custom) for main & side/aux cameras with full physics auto-recalc
' v9.4 (2026-12-13): Optical Expert View true physics overhaul (151M 53.36mm thin-lens WD, real um/px, dynamic Mapping alert, 8% overlap, 120mm MOD check, 90mm standard lens, FPC avoidance label)
' v9.4 (2026-12-13): True No-Grid borderless-vertical tables, UT title-row fix, FFU Apple card + #34C759 green, Apple Keynote pie chart
' v9.4 (2026-12-13): Apple UI Shapes/Cards/Tables deep overhaul (borderless-vertical tables, soft shadows, refined corners)
' v9.4 (2026-12-13): Full Apple UI (HIG) palette + 100% pure 7-bit ASCII Universal Single-File
' ----------------------------------------------------------------------------
' :
' v8.8 (2026-11-26): v8.1 1/N FOV :
' 1) //+/;
' 2) 1(+H1)2(+H2) D1/H1/H2 ;
' 3) 1/N
' v8.1 (2026-11-26): AOI(DFM_InsertOpticalScheme / DFM_RedrawOpticalScheme):
' 1) //(4K)(80/90/92mm)/SAM(10~20mm)// D1/H1/H2;
' 2) Mapping 3:1 WD_min~WD_max FOV(1/N ) WD (+50mm);
' 3) ( D1/H1/H2 )( 1/N FOV )
' v8.0 (2026-11-26): :
' 1) //;
' 2) ;
' 3) KPI ;
' 4) ();
' 5) ;
' 6) ;
' 7) ;
' 8)
' v7.9 (2026-11-26): 20261126 Office 2016/:
' 1) (DFM_InsertSectionSlideBetween): 1=/2=/3=FFU/4=+/5=UT;
' 2) 20261126 Left=20pt/Top=55pt 5.1/2.Layout ;
' 3) Office 2013+ AddChart2 AddChart(5) Office 2010/2016 GuidesShow/ViewGuides/
' v7.8 (2026-11-26): WPS (WPS Office) :
' 1) Ribbon IRibbonControl Object WPS ;
' 2) AddChart(5) Workbook WPS PowerPoint;
' 3) WPS GuidesShow WPS /(DFM_VisualGuide_);
' 4) WPS
' v7.7 (2026-11-24): 50FFU:
' 1) FFUFFU+/;
' 2) 50 S ;
' 3) FFU1 FFUFFU1 FFU
' v7.6 (2026-11-24): 8 :
' 1) FFU 1;
' 2) FFU 1(Excel) TT;
' 3) ;
' 4) UT UT;
' 5) 3 1 (LeftMargin=24pt);
' 6) FFU(DFM_RecalcFFUCoverage) ;
' 7) idMso("GuidesShow") PowerPoint 2021 "GuidesShow";
' 8) (DFM_UnsyncOverviewFromSlides)
' v7.5 (2026-11-24): UT & FFU//UT :
' 1) UT(DFM_InsertUTTable): 11 UT Electrical Normal/UPSVacuum PVAir CDA;
' 2) FFU UT ++;
' 3) 14 12
' v7.4 (2026-11-24): :
' 1) (DFM_InsertChangeoverTable): 6 ;
' 2) (DFM_InsertChangeoverRow): 1..N;
' 3) +(DFM_RecalcChangeoverAndPie):
' v7.3 (2026-11-24): FFU 1:
' 1) FFU1()(DFM_InsertFFUMode1Excel): Excel + ISO5 ;
' 2) FFU1(PPT)(DFM_InsertFFUMode1Table): PPT + ;
' 3) FFU(DFM_RecalcFFUMode1): PPT FFU 1 FFU
' v7.2 (2026-11-24): :
' 1) 14 ;
' 2) 3 12 Wingdings 216
' v7.1 (2026-11-24): 6 PowerPoint 2021 :
' 1) ExecuteMso("GuidesShow") + GetPressedMso ;
' 2) gShapeSeq ;
' 3) WordWrap=msoTrue ;
' 4) S ;
' 5) HorizontalFlip/VerticalFlip ;
' 6) Ribbon PPT
' v7.0 (2026-11-24): //
' 14(->+)
' v6.0 (2026-11-24): /(+Arial)
' ============================================================================
Option Explicit

Private gBubbleIndex As Long
Private gBubbleMode As Long          ' 1=1,2,3 2=Circled 3=A,B,C 4=a,b,c 5=Roman 6=S1,S2 7=P1,P2 8=01,02
Private gAutoFitStopped As Boolean   ' False() = / ; True =
Private gShapeSeq As Long            ' ---

' --- ---
Private Const C_NAVY As Long = 2039069          ' #1D1D1F (Apple Deep Graphite)
Private Const C_TECH_BLUE As Long = 14905600    ' #0071E3 (Apple Blue)
Private Const C_ICE_BLUE As Long = 16775154     ' #F2F7FF (Apple Light Blue Tint)
Private Const C_SLATE_BG As Long = 16250357     ' #F5F5F7 (Apple Neutral Light)
Private Const C_BORDER_LT As Long = 15394277    ' #E5E5EA (Apple Hairline)
Private Const C_BORDER_MD As Long = 14078417    ' #D1D1D6 (Apple Mid Border)
Private Const C_TEXT_MAIN As Long = 2039069     ' #1D1D1F (Apple Primary Text)
Private Const C_TEXT_MUTED As Long = 9143942    ' #86868B (Apple Secondary Gray)
Private Const C_WARN_RED As Long = 3161087      ' #FF3B30 (Apple System Red)
Private Const C_WARN_BG As Long = 15593215      ' #FFEEED (Apple Soft Red Tint)
Private Const C_OK_GREEN As Long = 5883700      ' #34C759 (Apple System Green)
Private Const C_AMBER As Long = 38399          ' #FF9500 (Apple System Orange)
Private Const C_HDR_BLUE_BG As Long = 16577256    ' #E8F2FC (Style B Table Header Fill)
Private Const C_HDR_NAVY_TXT As Long = 4335887   ' #0F2942 (Style B Table Header Text)
Private Const C_ZEBRA_ALT As Long = 16644856      ' #F8FAFD (Style B Soft Zebra)

' [Tunable] FONT_CN function for universal Unicode
Private Const FONT_EN As String = "Arial"     ' ---

' ============================================================================
' 1. ( + )
' ============================================================================

' ============================================================================
' Universal 7-bit ASCII Unicode Decoder (Mainland GBK / Taiwan Big5 / UTF-8)
' ============================================================================
Private Function U(ByVal s As String) As String
    Dim i As Long, n As Long, ch As String, res As String, hex4 As String
    n = Len(s): i = 1: res = ""
    Do While i <= n
        ch = Mid$(s, i, 1)
        If ch = "\" And i + 5 <= n Then
            If Mid$(s, i + 1, 1) = "u" Then
                hex4 = Mid$(s, i + 2, 4)
                res = res & ChrW$(CLng("&H" & hex4))
                i = i + 6
                GoTo NextU
            End If
        End If
        res = res & ch
        i = i + 1
NextU:
    Loop
    U = res
End Function

Private Function FONT_CN() As String
    FONT_CN = U("\u5FAE\u8F6F\u96C5\u9ED1")
End Function

' ============================================================================
' Apple UI (HIG) Minimalist Table Borders & Soft Card Shadow Helpers (v9.4)
' ============================================================================
Private Sub ApplyAppleTableBorders(ByRef tbl As Table, Optional ByVal hasTitleRow As Boolean = False)
    Dim r As Long, c As Long, hdrRow As Long
    On Error Resume Next
    ' Disable built-in table style flags so PowerPoint never injects white vertical header lines
    tbl.FirstRow = False
    tbl.LastRow = False
    tbl.HorizBanding = False
    tbl.VertBanding = False
    tbl.FirstCol = False
    tbl.LastCol = False
    hdrRow = IIf(hasTitleRow, 2, 1)
    For r = 1 To tbl.Rows.Count
        For c = 1 To tbl.Columns.Count
            With tbl.Cell(r, c)
                .Borders(ppBorderLeft).Visible = msoFalse
                .Borders(ppBorderLeft).Transparency = 1#
                .Borders(ppBorderRight).Visible = msoFalse
                .Borders(ppBorderRight).Transparency = 1#
                If hasTitleRow And r = 1 Then
                    .Borders(ppBorderTop).Visible = msoFalse
                    .Borders(ppBorderTop).Transparency = 1#
                    .Borders(ppBorderBottom).Visible = msoFalse
                    .Borders(ppBorderBottom).Transparency = 1#
                Else
                    With .Borders(ppBorderBottom)
                        .Visible = msoTrue
                        .Transparency = 0#
                        If r = hdrRow Then
                            .ForeColor.RGB = C_TECH_BLUE
                            .Weight = 1#
                        ElseIf r = tbl.Rows.Count Then
                            .ForeColor.RGB = RGB(180, 206, 235)
                            .Weight = 1#
                        Else
                            .ForeColor.RGB = C_BORDER_LT
                            .Weight = 0.5
                        End If
                    End With
                    If r = hdrRow Then
                        With .Borders(ppBorderTop)
                            .Visible = msoTrue
                            .Transparency = 0#
                            .ForeColor.RGB = C_TECH_BLUE
                            .Weight = 1.25
                        End With
                    Else
                        .Borders(ppBorderTop).Visible = msoFalse
                        .Borders(ppBorderTop).Transparency = 1#
                    End If
                End If
            End With
        Next c
    Next r
    On Error GoTo 0
End Sub

Private Sub ApplyAppleCardShadow(ByRef shp As Shape)
    On Error Resume Next
    If shp.AutoShapeType = msoShapeRoundedRectangle Then
        If shp.Adjustments.Count >= 1 Then shp.Adjustments(1) = 0.08
    End If
    With shp.Shadow
        .Visible = msoTrue
        .Type = msoShadow21
        .ForeColor.RGB = RGB(0, 0, 0)
        .Transparency = 0.9
        .Blur = 8
        .OffsetX = 0
        .OffsetY = 2
    End With
    On Error GoTo 0
End Sub


Public Sub DFM_FormatSelectedPictures()
    Dim sel As Selection
    Dim shp As Shape
    Dim cnt As Long
    
    On Error GoTo ErrHandler
    Set sel = ActiveWindow.Selection
    If sel.Type <> ppSelectionShapes Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u4E00\u5F20\u6216\u591A\u5F20\u5DE5\u7A0B\u622A\u56FE\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    For Each shp In sel.ShapeRange
        If IsPictureShape(shp) Then
            ApplyStandardPicStyle shp
            cnt = cnt + 1
        End If
    Next shp
    
    If cnt = 0 Then MsgBox U("\u672A\u68C0\u6D4B\u5230\u56FE\u7247\u5BF9\u8C61\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrHandler:
    MsgBox U("\u56FE\u7247\u8BBE\u7F6E\u5931\u8D25: ") & Err.Description, vbCritical, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub DFM_FormatAllPicturesOnSlide()
    Dim sld As Slide
    Dim shp As Shape
    Dim cnt As Long
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    For Each shp In sld.Shapes
        If IsPictureShape(shp) Then
            If Not (shp.Top < 75 And shp.Width > 500) Then
                ApplyStandardPicStyle shp
                cnt = cnt + 1
            End If
        End If
    Next shp
    MsgBox U("\u5DF2\u6309\u5DE5\u4E1A\u65B9\u6848\u89C4\u8303\u7F8E\u5316\u5F53\u524D\u9875 ") & cnt & U(" \u5F20\u5DE5\u7A0B\u56FE\u7247\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Sub ApplyStandardPicStyle(ByRef shp As Shape)
    With shp
        .LockAspectRatio = msoTrue
        .Line.Visible = msoTrue
        ' (msoLineDash) RGB(127,127,127) Weight=1#
        .Line.DashStyle = msoLineDash
        .Line.ForeColor.RGB = RGB(127, 127, 127)
        .Line.Weight = 1#
        With .Shadow
            .Visible = msoTrue
            .Type = msoShadow21
            .Blur = 6
            .OffsetX = 0
            .OffsetY = 2
            .Transparency = 0.86
            .ForeColor.RGB = RGB(29, 29, 31)
        End With
    End With
End Sub

' ============================================================================
' 2.
' ============================================================================
Public Sub DFM_MatchPictureWidth()
    Dim sel As Selection
    Dim i As Long
    Dim baseW As Single
    
    Set sel = ActiveWindow.Selection
    If sel.Type <> ppSelectionShapes Or sel.ShapeRange.Count < 2 Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u81F3\u5C11 2 \u5F20\u56FE\u7247\uFF08\u4EE5\u7B2C\u4E00\u5F20\u5BBD\u5EA6\u4E3A\u57FA\u51C6\uFF09\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    baseW = sel.ShapeRange(1).Width
    For i = 2 To sel.ShapeRange.Count
        sel.ShapeRange(i).LockAspectRatio = msoFalse
        sel.ShapeRange(i).Width = baseW
    Next i
End Sub

Public Sub DFM_AlignPicturesGrid2Col(): AlignSelectedAsGrid 2, 14#: End Sub
Public Sub DFM_AlignPicturesGrid3Col(): AlignSelectedAsGrid 3, 12#: End Sub

Private Sub AlignSelectedAsGrid(ByVal cols As Long, ByVal gap As Single)
    Dim sel As Selection
    Dim sr As ShapeRange
    Dim arr() As Shape
    Dim n As Long, i As Long, j As Long, c As Long, rowStart As Long, rowEnd As Long
    Dim startX As Single, startY As Single, sw As Single, maxAreaW As Single
    Dim cellW As Single, rowMaxH As Single, curY As Single
    Dim tmp As Shape
    
    Set sel = ActiveWindow.Selection
    If sel.Type <> ppSelectionShapes Or sel.ShapeRange.Count < 2 Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u81F3\u5C11 2 \u4E2A\u9700\u8981\u7F51\u683C\u5BF9\u9F50\u7684\u56FE\u7247\u6216\u5BF9\u8C61\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    Set sr = sel.ShapeRange
    n = sr.Count
    ReDim arr(1 To n)
    For i = 1 To n
        Set arr(i) = sr(i)
    Next i
    
    ' ---
    For i = 1 To n - 1
        For j = i + 1 To n
            If (arr(j).Top < arr(i).Top - 20) Or (Abs(arr(j).Top - arr(i).Top) <= 20 And arr(j).Left < arr(i).Left) Then
                Set tmp = arr(i)
                Set arr(i) = arr(j)
                Set arr(j) = tmp
            End If
        Next j
    Next i
    
    sw = ActivePresentation.PageSetup.SlideWidth
    startX = arr(1).Left
    If startX < 30# Then startX = 30#
    startY = arr(1).Top
    If startY < 58# Then startY = 58#
    
    ' ---
    maxAreaW = sw - 30# - startX
    cellW = arr(1).Width
    If (cols * cellW + (cols - 1) * gap) > maxAreaW Then
        cellW = (maxAreaW - (cols - 1) * gap) / cols
    End If
    
    curY = startY
    i = 1
    Do While i <= n
        rowStart = i
        rowEnd = i + cols - 1
        If rowEnd > n Then rowEnd = n
        
        rowMaxH = 0
        For j = rowStart To rowEnd
            c = j - rowStart
            arr(j).LockAspectRatio = msoTrue
            arr(j).Width = cellW
            arr(j).Left = startX + c * (cellW + gap)
            If IsPictureShape(arr(j)) Then ApplyStandardPicStyle arr(j)
            If arr(j).Height > rowMaxH Then rowMaxH = arr(j).Height
        Next j
        
        ' ---
        For j = rowStart To rowEnd
            arr(j).Top = curY + (rowMaxH - arr(j).Height) / 2#
        Next j
        
        curY = curY + rowMaxH + gap
        i = rowEnd + 1
    Loop
End Sub

' ============================================================================
' 2B. Smart Pic Grid Engine (v9.7 - Pure Mode A, No Border/Shadow, Adaptive Group)
' ============================================================================
Public Sub DFM_BatchImportPicGrid()
    Dim curSld As Slide, targetSld As Slide
    Dim fd As FileDialog
    Dim fCount As Long, i As Long, pIdx As Long, startIdx As Long, endIdx As Long, pageCnt As Long
    Dim files() As String
    Dim defGrid As String, ans As String
    Dim rows As Long, cols As Long, perPage As Long
    Dim lastRowCenter As Boolean
    Dim hasCustomBox As Boolean
    Dim fx As Single, fy As Single, fw As Single, fh As Single
    Dim customShp As Shape
    Dim pics() As Shape
    Dim p As Long, nPage As Long
    
    On Error GoTo ErrHandler
    Set curSld = GetCurrentSlide()
    If curSld Is Nothing Then Exit Sub
    
    ' Check if user selected a single non-picture shape as custom bounding box
    hasCustomBox = False
    On Error Resume Next
    If ActiveWindow.Selection.Type = ppSelectionShapes Then
        If ActiveWindow.Selection.ShapeRange.Count = 1 Then
            Set customShp = ActiveWindow.Selection.ShapeRange(1)
            If Not IsPictureShape(customShp) And customShp.Type <> msoGroup And Not customShp.HasTable Then
                fx = customShp.Left: fy = customShp.Top: fw = customShp.Width: fh = customShp.Height
                hasCustomBox = True
            End If
        End If
    End If
    On Error GoTo ErrHandler
    
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = U("\u9009\u62E9\u8981\u6279\u91CF\u5BFC\u5165\u7684\u56FE\u7247\uFF08\u53EF\u591A\u9009\uFF09")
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
    
    defGrid = SuggestGridSpec(fCount)
    ans = InputBox( _
        U("\u5DF2\u9009\u62E9 ") & fCount & U(" \u5F20\u56FE\u7247\uFF0C\u8BF7\u8F93\u5165\u6392\u7248\u77E9\u9635\uFF08\u884Cx\u5217\uFF0C\u5982 1x1 / 2x2 / 2x3 / 3x3\uFF09\uFF1A") & vbCrLf & _
        U("\u00B7 \u9ED8\u8BA4\u6A21\u5F0FA\uFF1A\u672B\u884C\u4E0D\u6EE1\u683C\u65F6\u5DE6\u5BF9\u9F50\uFF08\u76F4\u63A5\u56DE\u8F66\uFF09") & vbCrLf & _
        U("\u00B7 \u6A21\u5F0FB\uFF1A\u5728\u672B\u5C3E\u52A0 C \u6216 B \u5373\u53EF\u672B\u884C\u5C45\u4E2D\uFF08\u5982 2x3C\uFF09"), _
        U("DFM \u6279\u91CF\u5BFC\u56FE\u6392\u7248 (\u7EAF\u51C0\u6A21\u5F0FA)"), defGrid)
    If Trim(ans) = "" Then Exit Sub
    If Not ParseGridSpec(ans, rows, cols, lastRowCenter) Then
        MsgBox U("\u683C\u5F0F\u65E0\u6548\uFF0C\u8BF7\u8F93\u5165\u5982 2x2\u30012x3 \u6216 2x3C\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    If hasCustomBox Then
        On Error Resume Next
        customShp.Delete
        On Error GoTo ErrHandler
    Else
        GetSafePicArea curSld, fx, fy, fw, fh
    End If
    
    perPage = rows * cols
    pageCnt = Int((fCount + perPage - 1) / perPage)
    
    For pIdx = 1 To pageCnt
        If pIdx = 1 Then
            Set targetSld = curSld
        Else
            Set targetSld = ActivePresentation.Slides.AddSlide(curSld.SlideIndex + pIdx - 1, curSld.CustomLayout)
            If Not hasCustomBox Then GetSafePicArea targetSld, fx, fy, fw, fh
        End If
        
        startIdx = (pIdx - 1) * perPage + 1
        endIdx = pIdx * perPage
        If endIdx > fCount Then endIdx = fCount
        nPage = endIdx - startIdx + 1
        ReDim pics(1 To nPage)
        
        For p = 1 To nPage
            Set pics(p) = targetSld.Shapes.AddPicture(files(startIdx + p - 1), msoFalse, msoTrue, 0, 0, -1, -1)
            pics(p).LockAspectRatio = msoTrue
        Next p
        
        LayoutPicsInGrid targetSld, pics, nPage, rows, cols, lastRowCenter, fx, fy, fw, fh
    Next pIdx
    
    ActiveWindow.View.GotoSlide curSld.SlideIndex
    MsgBox U("\u5DF2\u5B8C\u6210 ") & fCount & U(" \u5F20\u56FE\u7247\u7684 ") & rows & "x" & cols & U(" \u7EAF\u51C0\u6392\u7248\uFF08\u5171 ") & pageCnt & U(" \u9875\uFF09\u3002\u62D6\u62FD\u7EC4\u5408\u6846\u8C03\u6574\u5927\u5C0F\u540E\uFF0C\u518D\u70B9\u300C\u667A\u80FD\u6392\u56FE\u300D\u5373\u53EF\u81EA\u9002\u5E94\u8FD8\u539F\u6BD4\u4F8B\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Exit Sub
ErrHandler:
    MsgBox U("\u6279\u91CF\u5BFC\u56FE\u5931\u8D25: ") & Err.Description, vbCritical, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub DFM_SmartArrangePicGrid()
    Dim sld As Slide
    Dim sel As Selection
    Dim sr As ShapeRange
    Dim grp As Shape, item As Shape, customShp As Shape, oldFrame As Shape
    Dim ungrouped As ShapeRange
    Dim pics() As Shape
    Dim n As Long, i As Long, j As Long
    Dim tmp As Shape
    Dim rows As Long, cols As Long
    Dim lastRowCenter As Boolean
    Dim fx As Single, fy As Single, fw As Single, fh As Single
    Dim defGrid As String, ans As String
    Dim isExistingPicGroup As Boolean
    Dim tagR As String, tagC As String, tagM As String
    
    On Error GoTo ErrHandler
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    Set sel = ActiveWindow.Selection
    If sel.Type <> ppSelectionShapes Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u9875\u9762\u4E0A\u7684\u56FE\u7247\uFF08\u6216\u5DF2\u6392\u597D\u7684\u667A\u80FD\u56FE\u7EC4\uFF09\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    Set sr = sel.ShapeRange
    ' Cross-route: if user selected a Flowchart group, seamlessly run Flowchart auto-layout
    If sr.Count = 1 And sr(1).Type = msoGroup Then
        If Left(sr(1).Name, 14) = "DFM_FlowGroup_" Then
            DFM_SyncFlowBoxSizes
            Exit Sub
        End If
    End If
    
    ' Case 1: Existing Smart Pic Group (adaptive resize after manual drag)
    isExistingPicGroup = False
    If sr.Count = 1 And sr(1).Type = msoGroup Then
        If Left(sr(1).Name, 17) = "DFM_PicGridGroup_" Then
            isExistingPicGroup = True
        End If
    End If
    
    If isExistingPicGroup Then
        Set grp = sr(1)
        fx = grp.Left: fy = grp.Top: fw = grp.Width: fh = grp.Height
        Set ungrouped = grp.Ungroup
        n = 0
        rows = 0: cols = 0: lastRowCenter = False
        For i = 1 To ungrouped.Count
            Set item = ungrouped(i)
            If Left(item.Name, 17) = "DFM_PicGridFrame_" Then
                Set oldFrame = item
                On Error Resume Next
                tagR = item.Tags("DFM_GRID_ROWS")
                tagC = item.Tags("DFM_GRID_COLS")
                tagM = item.Tags("DFM_GRID_LASTROW")
                On Error GoTo ErrHandler
                rows = CLng(Val(tagR))
                cols = CLng(Val(tagC))
                lastRowCenter = (UCase(Trim(tagM)) = "B" Or UCase(Trim(tagM)) = "C")
            ElseIf IsPictureShape(item) Then
                n = n + 1
                ReDim Preserve pics(1 To n)
                Set pics(n) = item
            End If
        Next i
        If Not oldFrame Is Nothing Then oldFrame.Delete
        If n = 0 Then Exit Sub
        If rows <= 0 Or cols <= 0 Then
            ParseGridSpec SuggestGridSpec(n), rows, cols, lastRowCenter
        End If
        LayoutPicsInGrid sld, pics, n, rows, cols, lastRowCenter, fx, fy, fw, fh
        Exit Sub
    End If
    
    ' Case 2: Loose pictures on slide (optionally + 1 custom bounding rectangle)
    n = 0
    Set customShp = Nothing
    For i = 1 To sr.Count
        Set item = sr(i)
        If IsPictureShape(item) Then
            n = n + 1
            ReDim Preserve pics(1 To n)
            Set pics(n) = item
        ElseIf customShp Is Nothing And item.Type <> msoGroup And Not item.HasTable Then
            Set customShp = item
        End If
    Next i
    
    If n = 0 Then
        MsgBox U("\u672A\u68C0\u6D4B\u5230\u56FE\u7247\u5BF9\u8C61\uFF0C\u8BF7\u9009\u4E2D\u56FE\u7247\u540E\u518D\u70B9\u51FB\u300C\u667A\u80FD\u6392\u56FE\u300D\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    ' Sort pictures in visual reading order (top-to-bottom, left-to-right)
    For i = 1 To n - 1
        For j = i + 1 To n
            If (pics(j).Top < pics(i).Top - 25#) Or (Abs(pics(j).Top - pics(i).Top) <= 25# And pics(j).Left < pics(i).Left) Then
                Set tmp = pics(i)
                Set pics(i) = pics(j)
                Set pics(j) = tmp
            End If
        Next j
    Next i
    
    defGrid = SuggestGridSpec(n)
    ans = InputBox( _
        U("\u5DF2\u9009\u4E2D ") & n & U(" \u5F20\u56FE\u7247\uFF0C\u8BF7\u8F93\u5165\u6392\u7248\u77E9\u9635\uFF08\u884Cx\u5217\uFF0C\u5982 1x1 / 2x2 / 2x3 / 3x3\uFF09\uFF1A") & vbCrLf & _
        U("\u00B7 \u9ED8\u8BA4\u6A21\u5F0FA\uFF1A\u672B\u884C\u4E0D\u6EE1\u683C\u65F6\u5DE6\u5BF9\u9F50\uFF08\u76F4\u63A5\u56DE\u8F66\uFF09") & vbCrLf & _
        U("\u00B7 \u6A21\u5F0FB\uFF1A\u5728\u672B\u5C3E\u52A0 C \u6216 B \u5373\u53EF\u672B\u884C\u5C45\u4E2D\uFF08\u5982 2x3C\uFF09"), _
        U("DFM \u667A\u80FD\u6392\u56FE (\u7EAF\u51C0\u6A21\u5F0FA)"), defGrid)
    If Trim(ans) = "" Then Exit Sub
    If Not ParseGridSpec(ans, rows, cols, lastRowCenter) Then
        MsgBox U("\u683C\u5F0F\u65E0\u6548\uFF0C\u8BF7\u8F93\u5165\u5982 2x2\u30012x3 \u6216 2x3C\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    If Not customShp Is Nothing Then
        fx = customShp.Left: fy = customShp.Top: fw = customShp.Width: fh = customShp.Height
        customShp.Delete
    Else
        GetSafePicArea sld, fx, fy, fw, fh
    End If
    
    LayoutPicsInGrid sld, pics, n, rows, cols, lastRowCenter, fx, fy, fw, fh
    Exit Sub
ErrHandler:
    MsgBox U("\u667A\u80FD\u6392\u56FE\u5931\u8D25: ") & Err.Description, vbCritical, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Sub RestorePicOriginalAspect(ByRef shp As Shape)
    On Error Resume Next
    shp.ScaleWidth 1#, msoTrue
    shp.ScaleHeight 1#, msoTrue
    shp.LockAspectRatio = msoTrue
    On Error GoTo 0
End Sub

Private Sub GetSafePicArea(ByRef sld As Slide, ByRef outX As Single, ByRef outY As Single, ByRef outW As Single, ByRef outH As Single)
    Dim sw As Single, sh As Single, bottomY As Single
    Dim shp As Shape
    sw = ActivePresentation.PageSetup.SlideWidth
    sh = ActivePresentation.PageSetup.SlideHeight
    outX = 30#
    outY = 90#
    outW = sw - 60#
    bottomY = sh - 30#
    On Error Resume Next
    For Each shp In sld.Shapes
        If Left(shp.Name, 14) = "DFM_RemarkBox_" Then
            If shp.Top - 10# < bottomY And shp.Top > 180# Then
                bottomY = shp.Top - 10#
            End If
        End If
    Next shp
    On Error GoTo 0
    outH = bottomY - outY
    If outH < 120# Then outH = sh - 120#
End Sub

Private Function SuggestGridSpec(ByVal n As Long) As String
    If n <= 1 Then
        SuggestGridSpec = "1x1"
    ElseIf n = 2 Then
        SuggestGridSpec = "1x2"
    ElseIf n = 3 Then
        SuggestGridSpec = "1x3"
    ElseIf n = 4 Then
        SuggestGridSpec = "2x2"
    ElseIf n <= 6 Then
        SuggestGridSpec = "2x3"
    Else
        SuggestGridSpec = "3x3"
    End If
End Function

Private Function ParseGridSpec(ByVal s As String, ByRef outRows As Long, ByRef outCols As Long, ByRef outCenterLast As Boolean) As Boolean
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
    clean = Replace(clean, U("\u00D7"), "X")
    clean = Replace(clean, ",", "X")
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
        ParseGridSpec = False
        Exit Function
    End If
    If outRows < 1 Then outRows = 1
    If outCols < 1 Then outCols = 1
    If outRows > 10 Then outRows = 10
    If outCols > 10 Then outCols = 10
    ParseGridSpec = True
End Function

Private Sub LayoutPicsInGrid(ByRef sld As Slide, ByRef pics() As Shape, ByVal n As Long, _
                             ByVal rows As Long, ByVal cols As Long, ByVal lastRowCenter As Boolean, _
                             ByVal fx As Single, ByVal fy As Single, ByVal fw As Single, ByVal fh As Single)
    Dim gapX As Single, gapY As Single
    Dim cellW As Single, cellH As Single
    Dim actualRows As Long, lastRowIdx As Long, itemsInLastRow As Long
    Dim i As Long, r As Long, c As Long
    Dim rowOffsetX As Single, rowW As Single, cellLeft As Single, cellTop As Single
    Dim scaleRatio As Double, rW As Double, rH As Double
    Dim frameBox As Shape, grp As Shape
    Dim allNames() As String
    
    gapX = IIf(fw < 220#, 6#, 12#)
    gapY = IIf(fh < 160#, 6#, 12#)
    
    actualRows = Int((n + cols - 1) / cols)
    If actualRows > rows Then rows = actualRows
    
    cellW = (fw - (cols - 1) * gapX) / cols
    cellH = (fh - (rows - 1) * gapY) / rows
    If cellW < 20# Then cellW = 20#
    If cellH < 20# Then cellH = 20#
    
    lastRowIdx = Int((n - 1) / cols)
    itemsInLastRow = n - lastRowIdx * cols
    
    ' Clickable 100%-transparent backing frame so user can select/drag/resize group anywhere
    Set frameBox = sld.Shapes.AddShape(msoShapeRectangle, fx, fy, fw, fh)
    With frameBox
        .Name = "DFM_PicGridFrame_" & NextSeq()
        .Fill.Visible = msoTrue
        .Fill.Solid
        .Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Fill.Transparency = 1#
        .Line.Visible = msoFalse
        .Tags.Add "DFM_GRID_ROWS", CStr(rows)
        .Tags.Add "DFM_GRID_COLS", CStr(cols)
        .Tags.Add "DFM_GRID_LASTROW", IIf(lastRowCenter, "B", "A")
    End With
    
    ReDim allNames(1 To n + 1)
    allNames(1) = frameBox.Name
    
    For i = 1 To n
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
        
        With pics(i)
            ' v9.8: Strict equal width & equal height (cellW x cellH), no border/shadow
            .LockAspectRatio = msoFalse
            .Width = cellW
            .Height = cellH
            .Left = cellLeft
            .Top = cellTop
        End With
        allNames(i + 1) = pics(i).Name
    Next i
    
    Set grp = sld.Shapes.Range(allNames).Group
    grp.Name = "DFM_PicGridGroup_" & NextSeq()
    SendPageWatermarksToBack sld
    grp.ZOrder msoBringToFront
    grp.Select
End Sub


Public Sub DFM_AlignTopAndDistributeH()
    Dim sr As ShapeRange
    If ActiveWindow.Selection.Type <> ppSelectionShapes Or ActiveWindow.Selection.ShapeRange.Count < 2 Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u81F3\u5C11 2 \u4E2A\u5BF9\u8C61\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    Set sr = ActiveWindow.Selection.ShapeRange
    sr.Align msoAlignTops, msoFalse
    If sr.Count >= 3 Then sr.Distribute msoDistributeHorizontally, msoFalse
End Sub

Public Sub DFM_AlignLeftAndDistributeV()
    Dim sr As ShapeRange
    If ActiveWindow.Selection.Type <> ppSelectionShapes Or ActiveWindow.Selection.ShapeRange.Count < 2 Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u81F3\u5C11 2 \u4E2A\u5BF9\u8C61\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    Set sr = ActiveWindow.Selection.ShapeRange
    sr.Align msoAlignLefts, msoFalse
    If sr.Count >= 3 Then sr.Distribute msoDistributeVertically, msoFalse
End Sub

Public Sub DFM_FlipVertical()
    Dim shp As Shape
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u9700\u8981\u5782\u76F4\u7FFB\u8F6C\u7684\u56FE\u7247\u6216\u5F62\u72B6\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    For Each shp In ActiveWindow.Selection.ShapeRange
        shp.Flip msoFlipVertical
    Next shp
End Sub

Public Sub DFM_FlipHorizontal()
    Dim shp As Shape
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u9700\u8981\u6C34\u5E73\u7FFB\u8F6C\u7684\u56FE\u7247\u6216\u5F62\u72B6\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    For Each shp In ActiveWindow.Selection.ShapeRange
        shp.Flip msoFlipHorizontal
    Next shp
End Sub

Public Sub DFM_RotateLeft90()
    Dim shp As Shape
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u9700\u8981\u5411\u5DE6\u65CB\u8F6C90\u00B0\u7684\u56FE\u7247\u6216\u5F62\u72B6\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    For Each shp In ActiveWindow.Selection.ShapeRange
        shp.IncrementRotation -90#
    Next shp
End Sub

Public Sub DFM_RotateRight90()
    Dim shp As Shape
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u9700\u8981\u5411\u53F3\u65CB\u8F6C90\u00B0\u7684\u56FE\u7247\u6216\u5F62\u72B6\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    For Each shp In ActiveWindow.Selection.ShapeRange
        shp.IncrementRotation 90#
    Next shp
End Sub


' ============================================================================
' 3. ( + )
' ============================================================================
Public Sub DFM_InsertNextBubble()
    Dim sld As Slide
    Dim shp As Shape
    Dim labelText As String
    Dim offsetX As Single, offsetY As Single
    Dim fSz As Single
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    If gBubbleMode < 1 Or gBubbleMode > 8 Then gBubbleMode = 1
    gBubbleIndex = gBubbleIndex + 1
    If gBubbleIndex > 30 Then gBubbleIndex = 1
    
    labelText = FormatBubbleLabel(gBubbleIndex, gBubbleMode)
    If Len(labelText) <= 1 Then
        fSz = 10#
    ElseIf Len(labelText) = 2 Then
        fSz = 8.5
    Else
        fSz = 7#
    End If
    
    offsetX = 100 + ((gBubbleIndex - 1) Mod 10) * 30
    offsetY = 120 + Int((gBubbleIndex - 1) / 10) * 30
    
    Set shp = sld.Shapes.AddShape(msoShapeOval, offsetX, offsetY, 20, 20)
    With shp
        .Fill.Visible = msoTrue
        .Fill.ForeColor.RGB = C_TECH_BLUE
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = RGB(255, 255, 255)
        .Line.Weight = 0.75
        With .Shadow
            .Visible = msoTrue
            .Blur = 3
            .OffsetY = 1
            .Transparency = 0.88
        End With
        .TextFrame.WordWrap = msoFalse
        .TextFrame.MarginLeft = 0: .TextFrame.MarginRight = 0
        .TextFrame.MarginTop = 0: .TextFrame.MarginBottom = 0
        .TextFrame.VerticalAnchor = msoAnchorMiddle
        With .TextFrame.TextRange
            .Text = labelText
            .ParagraphFormat.Alignment = ppAlignCenter
            .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN
            .Font.Size = fSz
            .Font.Bold = msoTrue
            .Font.Color.RGB = RGB(255, 255, 255)
        End With
        .Name = "DFM_Bubble_" & gBubbleIndex & "_" & NextSeq()
    End With
End Sub

Public Sub DFM_ToggleBubbleModeAndReset()
    Dim ans As String, m As Long
    If gBubbleMode < 1 Or gBubbleMode > 8 Then gBubbleMode = 1
    ans = InputBox( _
        U("\u8BF7\u9009\u62E9\u6C14\u6CE1\u5E8F\u53F7\u7C7B\u578B\uFF08\u5207\u6362\u540E\u81EA\u52A8\u91CD\u7F6E\u8BA1\u6570\u4E3A 1\uFF09\uFF1A") & vbCrLf & _
        U("  1 = \u963F\u62C9\u4F2F\u6570\u5B57 (1, 2, 3...)") & vbCrLf & _
        U("  2 = \u5E26\u5708\u6570\u5B57 (\u2460, \u2461, \u2462...)") & vbCrLf & _
        U("  3 = \u5927\u5199\u5B57\u6BCD (A, B, C...)") & vbCrLf & _
        U("  4 = \u5C0F\u5199\u5B57\u6BCD (a, b, c...)") & vbCrLf & _
        U("  5 = \u7F57\u9A6C\u6570\u5B57 (I, II, III...)") & vbCrLf & _
        U("  6 = \u5DE5\u7AD9\u7F16\u53F7 (S1, S2, S3...)") & vbCrLf & _
        U("  7 = \u70B9\u4F4D\u7F16\u53F7 (P1, P2, P3...)") & vbCrLf & _
        U("  8 = \u4E24\u4F4D\u8865\u96F6 (01, 02, 03...)"), _
        U("DFM \u6C14\u6CE1\u5E8F\u53F7\u7C7B\u578B\u9009\u62E9"), CStr(gBubbleMode))
    If Trim(ans) = "" Then Exit Sub
    m = CLng(Val(ans))
    If m < 1 Or m > 8 Then
        MsgBox U("\u8BF7\u8F93\u5165 1 \u5230 8 \u4E4B\u95F4\u7684\u6570\u5B57\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    gBubbleMode = m
    gBubbleIndex = 0
    MsgBox U("\u5E8F\u53F7\u5DF2\u91CD\u7F6E\uFF0C\u5F53\u524D\u6C14\u6CE1\u6A21\u5F0F\uFF1A") & FormatBubbleLabel(1, gBubbleMode) & ", " & FormatBubbleLabel(2, gBubbleMode) & ", " & FormatBubbleLabel(3, gBubbleMode) & "...", vbInformation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub DFM_ScaleBubbleUp(): ScaleSelectedBubbles 1.15: End Sub
Public Sub DFM_ScaleBubbleDown(): ScaleSelectedBubbles (1# / 1.15): End Sub

Private Sub ScaleSelectedBubbles(ByVal factor As Double)
    Dim shp As Shape
    Dim cx As Single, cy As Single, newW As Single, newH As Single, newF As Single
    Dim cnt As Long
    
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u9700\u8981\u7F29\u653E\u7684\u6C14\u6CE1\u5E8F\u53F7\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    On Error Resume Next
    For Each shp In ActiveWindow.Selection.ShapeRange
        ' 12pt 6pt
        newW = shp.Width * factor
        newH = shp.Height * factor
        If newW < 12# Then newW = 12#
        If newH < 12# Then newH = 12#
        cx = shp.Left + shp.Width / 2#
        cy = shp.Top + shp.Height / 2#
        shp.Width = newW
        shp.Height = newH
        shp.Left = cx - newW / 2#
        shp.Top = cy - newH / 2#
        If shp.HasTextFrame Then
            newF = shp.TextFrame.TextRange.Font.Size * factor
            If newF < 6# Then newF = 6#
            shp.TextFrame.TextRange.Font.Size = newF
        End If
        cnt = cnt + 1
    Next shp
End Sub

Private Function FormatBubbleLabel(ByVal n As Long, ByVal modeId As Long) As String
    Select Case modeId
        Case 1: FormatBubbleLabel = CStr(n)
        Case 2: FormatBubbleLabel = GetCircledNumber(n)
        Case 3: FormatBubbleLabel = IIf(n <= 26, Chr$(64 + n), "A" & CStr(n - 26))
        Case 4: FormatBubbleLabel = IIf(n <= 26, Chr$(96 + n), "a" & CStr(n - 26))
        Case 5: FormatBubbleLabel = GetRomanNumeral(n)
        Case 6: FormatBubbleLabel = "S" & CStr(n)
        Case 7: FormatBubbleLabel = "P" & CStr(n)
        Case 8: FormatBubbleLabel = Format(n, "00")
        Case Else: FormatBubbleLabel = CStr(n)
    End Select
End Function

Private Function GetRomanNumeral(ByVal n As Long) As String
    Dim vals As Variant, syms As Variant
    Dim i As Long, res As String, remN As Long
    vals = Array(10, 9, 5, 4, 1)
    syms = Array("X", "IX", "V", "IV", "I")
    remN = n
    res = ""
    For i = 0 To 4
        Do While remN >= vals(i)
            res = res & syms(i)
            remN = remN - vals(i)
        Loop
    Next i
    GetRomanNumeral = res
End Function

Private Function GetCircledNumber(ByVal n As Long) As String
    If n >= 1 And n <= 20 Then
        GetCircledNumber = ChrW(9311 + n)
    Else
        GetCircledNumber = CStr(n)
    End If
End Function

' ============================================================================
' 4. &
' ============================================================================
Private Function CreateCADLeaderLine(ByRef sld As Slide, ByVal dirTag As String, _
                                     ByVal sx As Single, ByVal sy As Single, _
                                     ByVal ex As Single, ByVal ey As Single) As Shape
    Dim ln As Shape
    Dim pts(1 To 3, 1 To 2) As Single
    Dim elbowX As Single
    
    If dirTag = "T" Or dirTag = "B" Then
        ' Clean straight vertical engineering leader (no awkward Z-hooks)
        Set ln = sld.Shapes.AddLine(sx, sy, ex, ey)
    Else
        ' Clean CAD 45-deg angled + horizontal landing segment
        If dirTag = "R" Then
            elbowX = ex - 18#
            If elbowX < sx + 8# Then elbowX = (sx + ex) / 2#
        Else
            elbowX = ex + 18#
            If elbowX > sx - 8# Then elbowX = (sx + ex) / 2#
        End If
        pts(1, 1) = sx: pts(1, 2) = sy
        pts(2, 1) = elbowX: pts(2, 2) = ey
        pts(3, 1) = ex: pts(3, 2) = ey
        Set ln = sld.Shapes.AddPolyline(pts)
    End If
    
    With ln
        .Name = "DFM_CalloutLine_" & NextSeq()
        .Fill.Visible = msoFalse
        With .Line
            .Visible = msoTrue
            .ForeColor.RGB = C_TECH_BLUE
            .Weight = 1#
            .BeginArrowheadStyle = msoArrowheadOval
            .BeginArrowheadLength = msoArrowheadShort
            .BeginArrowheadWidth = msoArrowheadNarrow
            .EndArrowheadStyle = msoArrowheadNone
        End With
    End With
    Set CreateCADLeaderLine = ln
End Function

Public Sub DFM_AddPartCalloutLabel()
    Dim sld As Slide
    Dim box As Shape, conn As Shape, grp As Shape
    Dim namesArr(1 To 2) As String
    Dim ans As String, dirTag As String
    Dim bx As Single, by As Single, bw As Single, bh As Single
    Dim sx As Single, sy As Single, ex As Single, ey As Single
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    ans = InputBox( _
        U("\u8BF7\u9009\u62E9\u5F15\u7EBF\u6807\u7B7E\u7ED3\u6784\u65B9\u5411\uFF08\u76F4\u63A5\u56DE\u8F66\u9ED8\u8BA4\u53F3\u4FA7\uFF09\uFF1A") & vbCrLf & _
        U("  1 = \u53F3\u4FA7\u5F15\u7EBF\uFF08CAD 45\u00B0\u659C\u89D2+\u6C34\u5E73\u7740\u9646\uFF0C\u9ED8\u8BA4\uFF09") & vbCrLf & _
        U("  2 = \u5DE6\u4FA7\u5F15\u7EBF\uFF08CAD 45\u00B0\u659C\u89D2+\u6C34\u5E73\u7740\u9646\uFF09") & vbCrLf & _
        U("  3 = \u4E0A\u65B9\u5F15\u7EBF\uFF08\u5229\u843D\u5782\u76F4\u5F15\u7EBF\uFF0C\u6587\u672C\u6846\u5728\u4E0A\uFF09") & vbCrLf & _
        U("  4 = \u4E0B\u65B9\u5F15\u7EBF\uFF08\u5229\u843D\u5782\u76F4\u5F15\u7EBF\uFF0C\u6587\u672C\u6846\u5728\u4E0B\uFF09"), _
        U("DFM \u5F15\u7EBF\u7EC4\u5408\u65B9\u5411\u9009\u62E9"), "1")
    If Trim(ans) = "" Then Exit Sub
    
    bw = 126#: bh = 26#
    Select Case Trim(ans)
        Case "2"
            dirTag = "L"
            bx = 160#: by = 210#: sx = 345#: sy = 255#: ex = bx + bw: ey = by + bh / 2#
        Case "3"
            dirTag = "T"
            bx = 260#: by = 140#: ex = bx + bw / 2#: ey = by + bh: sx = ex: sy = ey + 55#
        Case "4"
            dirTag = "B"
            bx = 260#: by = 270#: ex = bx + bw / 2#: ey = by: sx = ex: sy = ey - 55#
        Case Else
            dirTag = "R"
            bx = 320#: by = 210#: sx = 245#: sy = 255#: ex = bx: ey = by + bh / 2#
    End Select
    
    Set box = sld.Shapes.AddShape(msoShapeRoundedRectangle, bx, by, bw, bh)
    With box
        .Name = "DFM_CalloutBox_" & NextSeq()
        .Tags.Add "DFM_CALLOUT_DIR", dirTag
        .Adjustments(1) = 0.08
        .Fill.Visible = msoTrue
        .Fill.Solid
        .Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = C_BORDER_MD
        .Line.Weight = 0.75
        With .Shadow
            .Visible = msoTrue
            .Blur = 6
            .OffsetY = 1.5
            .Transparency = 0.9
        End With
        .TextFrame.WordWrap = msoTrue
        .TextFrame.VerticalAnchor = msoAnchorMiddle
        .TextFrame.MarginLeft = 6
        .TextFrame.MarginRight = 6
        .TextFrame.AutoSize = IIf(gAutoFitStopped, ppAutoSizeNone, ppAutoSizeShapeToFitText)
        With .TextFrame.TextRange
            .Text = ""
            .ParagraphFormat.Alignment = IIf(dirTag = "T" Or dirTag = "B", ppAlignCenter, ppAlignLeft)
            .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN
            .Font.Size = 10
            .Font.Bold = msoTrue
            .Font.Color.RGB = C_NAVY
        End With
    End With
    
    Set conn = CreateCADLeaderLine(sld, dirTag, sx, sy, ex, ey)
    
    namesArr(1) = box.Name
    namesArr(2) = conn.Name
    Set grp = sld.Shapes.Range(namesArr).Group
    grp.Name = "DFM_CalloutGroup_" & NextSeq()
    grp.Select
End Sub

Public Sub DFM_AlignCalloutLeaders()
    Dim sld As Slide
    Dim sel As Selection
    Dim sr As ShapeRange
    Dim i As Long, j As Long, cnt As Long
    Dim targetX As Single, targetY As Single
    Dim boxLeft As Single
    Dim startX As Single, startY As Single, endX As Single, endY As Single
    Dim grp As Shape, item As Shape, boxShp As Shape, lineShp As Shape
    Dim newConn As Shape, newGrp As Shape
    Dim namesArr(1 To 2) As String
    Dim grps() As Shape
    Dim dirMode As String, tmpDir As String
    Dim ptArr As Variant, gotNode As Boolean
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    Set sel = ActiveWindow.Selection
    If sel.Type <> ppSelectionShapes Or sel.ShapeRange.Count < 2 Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u81F3\u5C11 2 \u4E2A\u5F15\u7EBF\u6807\u7B7E\u7EC4\u5408\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    Set sr = sel.ShapeRange
    cnt = sr.Count
    ReDim grps(1 To cnt)
    dirMode = ""
    targetX = 0#: targetY = 0#
    For i = 1 To cnt
        Set grps(i) = sr(i)
        If grps(i).Type = msoGroup And dirMode = "" Then
            For j = 1 To grps(i).GroupItems.Count
                Set item = grps(i).GroupItems(j)
                If Left(item.Name, 14) = "DFM_CalloutBox" Or item.AutoShapeType = msoShapeRoundedRectangle Then
                    On Error Resume Next
                    tmpDir = item.Tags("DFM_CALLOUT_DIR")
                    On Error GoTo 0
                    If tmpDir <> "" Then dirMode = tmpDir
                    Exit For
                End If
            Next j
        End If
    Next i
    If dirMode = "" Then dirMode = "R"
    
    If dirMode = "L" Then
        targetX = 99999#
        For i = 1 To cnt
            If grps(i).Left < targetX Then targetX = grps(i).Left
        Next i
    ElseIf dirMode = "T" Then
        targetY = 99999#
        For i = 1 To cnt
            If grps(i).Top < targetY Then targetY = grps(i).Top
        Next i
    ElseIf dirMode = "B" Then
        targetY = 0#
        For i = 1 To cnt
            If grps(i).Top + grps(i).Height > targetY Then targetY = grps(i).Top + grps(i).Height
        Next i
    Else
        targetX = 0#
        For i = 1 To cnt
            If grps(i).Left + grps(i).Width > targetX Then targetX = grps(i).Left + grps(i).Width
        Next i
    End If
    
    For i = 1 To cnt
        Set grp = grps(i)
        If grp.Type = msoGroup Then
            Set boxShp = Nothing
            Set lineShp = Nothing
            For j = 1 To grp.GroupItems.Count
                Set item = grp.GroupItems(j)
                If Left(item.Name, 14) = "DFM_CalloutBox" Or item.AutoShapeType = msoShapeRoundedRectangle Then
                    Set boxShp = item
                ElseIf item.Connector = msoTrue Or Left(item.Name, 15) = "DFM_CalloutLine" Or item.Type = msoFreeform Or item.Type = msoLine Then
                    Set lineShp = item
                End If
            Next j
            
            If Not boxShp Is Nothing And Not lineShp Is Nothing Then
                grp.Ungroup
                gotNode = False
                On Error Resume Next
                If lineShp.Type = msoFreeform Then
                    If lineShp.Nodes.Count >= 2 Then
                        ptArr = lineShp.Nodes(1).Points
                        startX = ptArr(1, 1)
                        startY = ptArr(1, 2)
                        gotNode = True
                    End If
                End If
                On Error GoTo 0
                If Not gotNode Then
                    If lineShp.HorizontalFlip = msoTrue Then startX = lineShp.Left + lineShp.Width Else startX = lineShp.Left
                    If lineShp.VerticalFlip = msoTrue Then startY = lineShp.Top + lineShp.Height Else startY = lineShp.Top
                End If
                lineShp.Delete
                
                If dirMode = "L" Then
                    boxShp.Left = targetX
                    endX = boxShp.Left + boxShp.Width
                    endY = boxShp.Top + boxShp.Height / 2#
                ElseIf dirMode = "T" Then
                    boxShp.Top = targetY
                    endX = boxShp.Left + boxShp.Width / 2#
                    endY = boxShp.Top + boxShp.Height
                    startX = endX
                ElseIf dirMode = "B" Then
                    boxShp.Top = targetY - boxShp.Height
                    endX = boxShp.Left + boxShp.Width / 2#
                    endY = boxShp.Top
                    startX = endX
                Else
                    boxLeft = targetX - boxShp.Width
                    boxShp.Left = boxLeft
                    endX = boxLeft
                    endY = boxShp.Top + boxShp.Height / 2#
                End If
                
                Set newConn = CreateCADLeaderLine(sld, dirMode, startX, startY, endX, endY)
                namesArr(1) = boxShp.Name
                namesArr(2) = newConn.Name
                Set newGrp = sld.Shapes.Range(namesArr).Group
                newGrp.Name = "DFM_CalloutGroup_" & NextSeq()
            End If
        End If
    Next i
    MsgBox U("\u5DF2\u5B8C\u6210\u9009\u4E2D\u5F15\u7EBF\u6807\u7B7E\u7684\u81EA\u52A8\u5EF6\u957F\u4E0E\u57FA\u51C6\u5BF9\u9F50\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub DFM_AddDetailHighlightBox()
    Dim sld As Slide
    Dim box As Shape
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    ' (Left=200, Top=200)(140x95) Weight=1.5
    Set box = sld.Shapes.AddShape(msoShapeOval, 200, 200, 140, 95)
    With box
        .Fill.Visible = msoFalse
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = C_WARN_RED
        .Line.Weight = 1.25
        .Line.DashStyle = msoLineDash
    End With
End Sub

Public Sub DFM_AddDetailRectBox()
    Dim sld As Slide
    Dim box As Shape
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    ' (Left=200, Top=200)(140x95)(0.06)
    Set box = sld.Shapes.AddShape(msoShapeRoundedRectangle, 200, 200, 140, 95)
    With box
        .Adjustments(1) = 0.08
        .Fill.Visible = msoFalse
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = C_WARN_RED
        .Line.Weight = 1.25
        .Line.DashStyle = msoLineDash
    End With
End Sub

Public Sub DFM_InsertRedArrow()
    Dim sld As Slide
    Dim arr As Shape
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    ' (220, 200)(360, 290) Weight=2.25 /
    Set arr = sld.Shapes.AddConnector(msoConnectorStraight, 220, 200, 360, 290)
    With arr
        .Name = "DFM_RedArrow_" & NextSeq()
        With .Line
            .Visible = msoTrue
            .ForeColor.RGB = C_WARN_RED
            .Weight = 1.5
            .DashStyle = msoLineSolid
            .BeginArrowheadStyle = msoArrowheadNone
            .EndArrowheadStyle = msoArrowheadTriangle
            .EndArrowheadLength = msoArrowheadShort
            .EndArrowheadWidth = msoArrowheadNarrow
        End With
        .Select
    End With
End Sub

' ============================================================================
' 5. ( + )
' ============================================================================
Public Sub DFM_InsertRemarkBox()
    Dim sld As Slide
    Dim sw As Single, sh As Single
    Dim box As Shape
    Dim i As Long
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    sw = ActivePresentation.PageSetup.SlideWidth
    sh = ActivePresentation.PageSetup.SlideHeight
    
    Set box = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 30, sh - 118, sw - 60, 102)
    With box
        .Name = "DFM_RemarkBox_" & NextSeq()
        .Fill.Visible = msoFalse
        .Line.Visible = msoFalse
        .TextFrame.WordWrap = msoTrue
        .TextFrame.VerticalAnchor = msoAnchorTop
        .TextFrame.AutoSize = IIf(gAutoFitStopped, ppAutoSizeNone, ppAutoSizeShapeToFitText)
        .TextFrame.MarginLeft = 2
        .TextFrame.MarginRight = 4
        .TextFrame.MarginTop = 2
        .TextFrame.MarginBottom = 2
        With .TextFrame.TextRange
            .Text = U("\u5907\u6CE8\u8BF4\u660E") & vbCrLf & " " & vbCrLf & " " & vbCrLf & " "
            .ParagraphFormat.Alignment = ppAlignLeft
            With .Paragraphs(1)
                .ParagraphFormat.Bullet.Visible = msoFalse
                .ParagraphFormat.SpaceAfter = 4
                .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN
                .Font.Size = 14
                .Font.Bold = msoTrue
                .Font.Color.RGB = C_HDR_NAVY_TXT
            End With
            For i = 2 To 4
                With .Paragraphs(i)
                    .ParagraphFormat.SpaceAfter = 2
                    With .ParagraphFormat.Bullet
                        .Visible = msoTrue
                        .Type = ppBulletUnnumbered
                        .Font.Name = "Wingdings"
                        .Character = 216
                        .RelativeSize = 0.85
                    End With
                    .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN
                    .Font.Size = 12
                    .Font.Bold = msoFalse
                    .Font.Color.RGB = C_TEXT_MAIN
                End With
            Next i
        End With
        ' Lock hanging indent & tab stop at 18pt so text sits ~1 letter space after arrow (never jumps to 36pt)
        On Error Resume Next
        .TextFrame.Ruler.Levels(1).FirstMargin = 0
        .TextFrame.Ruler.Levels(1).LeftMargin = 18
        .TextFrame.Ruler.TabStops.Add ppTabStopLeft, 18
        For i = 2 To 4
            With .TextFrame2.TextRange.Paragraphs(i).ParagraphFormat
                .LeftIndent = 18
                .FirstLineIndent = -18
            End With
        Next i
        On Error GoTo 0
    End With
End Sub

' ============================================================================
' 6. FPD KPI & &
' ============================================================================
Public Sub DFM_InsertCompareCards()
    Dim sld As Slide
    Dim sw As Single, colW As Single, topY As Single
    Dim c1 As Shape, c2 As Shape, h1 As Shape, h2 As Shape
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    sw = ActivePresentation.PageSetup.SlideWidth
    ' 30pt 16pt 120pt
    colW = (sw - 60 - 16) / 2
    topY = 120
    
    Set c1 = sld.Shapes.AddShape(msoShapeRoundedRectangle, 30, topY, colW, 240)
    With c1
        .Adjustments(1) = 0.08
        .Fill.ForeColor.RGB = C_SLATE_BG
        .Line.ForeColor.RGB = C_BORDER_LT
        .Line.Weight = 0.75
        .TextFrame.VerticalAnchor = msoAnchorTop
        .TextFrame.MarginLeft = 14: .TextFrame.MarginTop = 38
        On Error Resume Next
        .TextFrame.Ruler.Levels(1).FirstMargin = 0
        .TextFrame.Ruler.Levels(1).LeftMargin = 20
        On Error GoTo 0
        With .TextFrame.TextRange
            .Text = U("\u75DB\u70B9 1\uFF1A\u4F20\u7EDF\u5B9A\u4F4D\u65B9\u5F0F\u5B58\u5728\u4EBA\u5DE5\u4ECB\u5165\u6216\u6362\u578B\u7E41\u7410\u95EE\u9898\uFF1B") & vbCrLf & _
                    U("\u75DB\u70B9 2\uFF1A\u73AF\u5883\u632F\u52A8\u6216\u5149\u6E90\u89D2\u5EA6\u56FA\u5B9A\u5BFC\u81F4\u6210\u50CF\u5BF9\u6BD4\u5EA6\u4E0D\u8DB3\uFF1B") & vbCrLf & _
                    U("\u75DB\u70B9 3\uFF1A\u8282\u62CD\u53D7\u5355\u5DE5\u4F4D\u4E32\u8054\u5236\u7EA6\uFF0C\u96BE\u4EE5\u6EE1\u8DB3\u9AD8 UPH \u9700\u6C42\u3002")
            .ParagraphFormat.Alignment = ppAlignLeft
            .ParagraphFormat.Bullet.Visible = msoTrue
            .ParagraphFormat.Bullet.Type = ppBulletUnnumbered
            .ParagraphFormat.Bullet.Font.Name = "Wingdings"
            .ParagraphFormat.Bullet.Character = 216
            .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN: .Font.Size = 10: .Font.Color.RGB = C_TEXT_MAIN
            .ParagraphFormat.SpaceAfter = 6
        End With
    End With
    ApplyAppleCardShadow c1
    Set h1 = sld.Shapes.AddShape(msoShapeRectangle, 30, topY, colW, 28)
    With h1
        .Fill.ForeColor.RGB = RGB(242, 242, 247)
        .Line.Visible = msoFalse
        .TextFrame.VerticalAnchor = msoAnchorMiddle
        With .TextFrame.TextRange
            .Text = U("\u4F20\u7EDF\u65B9\u6848 / \u75DB\u70B9\u5206\u6790")
            .ParagraphFormat.Alignment = ppAlignCenter
            .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN: .Font.Size = 10.5: .Font.Bold = msoTrue: .Font.Color.RGB = C_NAVY
        End With
    End With
    
    Set c2 = sld.Shapes.AddShape(msoShapeRoundedRectangle, 30 + colW + 16, topY, colW, 240)
    With c2
        .Adjustments(1) = 0.08
        .Fill.ForeColor.RGB = C_ICE_BLUE
        .Line.ForeColor.RGB = C_TECH_BLUE
        .Line.Weight = 1#
        .TextFrame.VerticalAnchor = msoAnchorTop
        .TextFrame.MarginLeft = 14: .TextFrame.MarginTop = 38
        On Error Resume Next
        .TextFrame.Ruler.Levels(1).FirstMargin = 0
        .TextFrame.Ruler.Levels(1).LeftMargin = 20
        On Error GoTo 0
        With .TextFrame.TextRange
            .Text = U("\u4F18\u52BF 1\uFF1A\u81EA\u52A8\u5BF9\u7126 + \u4EFF\u5F62\u5FEB\u6362\u6CBB\u5177\uFF0C\u5B9E\u73B0\u4E00\u952E\u6362\u578B\uFF1B") & vbCrLf & _
                    U("\u4F18\u52BF 2\uFF1A\u5927\u7406\u77F3+\u6C14\u6D6E\u9694\u632F\u5E73\u53F0\uFF0C\u4E3B\u68C0\u6210\u50CF\u6296\u52A8 <= 1 pixel\uFF1B") & vbCrLf & _
                    U("\u4F18\u52BF 3\uFF1AAB \u53CC\u901A\u9053\u5E76\u884C\u68C0\u6D4B + 30\u7247\u7F13\u5B58\uFF0C\u7A33\u5B9A\u8FBE\u6210 <= 10s TT\u3002")
            .ParagraphFormat.Alignment = ppAlignLeft
            .ParagraphFormat.Bullet.Visible = msoTrue
            .ParagraphFormat.Bullet.Type = ppBulletUnnumbered
            .ParagraphFormat.Bullet.Font.Name = "Wingdings"
            .ParagraphFormat.Bullet.Character = 216
            .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN: .Font.Size = 10: .Font.Color.RGB = C_NAVY
            .ParagraphFormat.SpaceAfter = 6
        End With
    End With
    ApplyAppleCardShadow c2
    Set h2 = sld.Shapes.AddShape(msoShapeRectangle, 30 + colW + 16, topY, colW, 28)
    With h2
        .Fill.ForeColor.RGB = C_HDR_BLUE_BG
        .Line.Visible = msoFalse
        .TextFrame.VerticalAnchor = msoAnchorMiddle
        With .TextFrame.TextRange
            .Text = U("\u672C\u8BBE\u5907 DFM \u4F18\u5316\u65B9\u6848")
            .ParagraphFormat.Alignment = ppAlignCenter
            .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN: .Font.Size = 10.5: .Font.Bold = msoTrue: .Font.Color.RGB = C_HDR_NAVY_TXT
        End With
    End With
End Sub

Public Sub DFM_InsertHeaderBar()
    Dim sld As Slide
    Dim sw As Single
    Dim bar As Shape, titleBox As Shape, lineSep As Shape, grp As Shape
    Dim namesArr(1 To 3) As String
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    sw = ActivePresentation.PageSetup.SlideWidth
    
    Set bar = sld.Shapes.AddShape(msoShapeRectangle, 30, 18, 5, 24)
    With bar
        .Name = "DFM_TitleBar_" & NextSeq()
        .Fill.ForeColor.RGB = C_TECH_BLUE
        .Line.Visible = msoFalse
    End With
    
    Set titleBox = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 42, 13, 540, 32)
    With titleBox
        .Name = "DFM_TitleText_" & NextSeq()
        .TextFrame.AutoSize = IIf(gAutoFitStopped, ppAutoSizeNone, ppAutoSizeShapeToFitText)
        With .TextFrame.TextRange
            .Text = U("\u5DE5\u6BB5\u540D\u79F0 \u2014 \u6838\u5FC3\u7ED3\u6784\u8BBE\u8BA1\u4E0E DFM \u8BC4\u4F30")
            .ParagraphFormat.Alignment = ppAlignLeft
            .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN
            .Font.Size = 16: .Font.Bold = msoTrue: .Font.Color.RGB = C_NAVY
        End With
    End With
    
    Set lineSep = sld.Shapes.AddLine(30, 50, sw - 30, 50)
    With lineSep
        .Name = "DFM_TitleLine_" & NextSeq()
        .Line.ForeColor.RGB = C_BORDER_LT
        .Line.Weight = 1#
    End With
    
    namesArr(1) = bar.Name
    namesArr(2) = titleBox.Name
    namesArr(3) = lineSep.Name
    Set grp = sld.Shapes.Range(namesArr).Group
    grp.Name = "DFM_TitleGroup_" & NextSeq()
End Sub

Public Sub DFM_InsertSubTitle()
    Dim sld As Slide
    Dim subBox As Shape
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    ' 20()55()480() .Font.Size = 14
    Set subBox = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 20, 55, 480, 28)
    With subBox
        .Name = "DFM_SubTitle_" & NextSeq()
        .TextFrame.MarginLeft = 4
        .TextFrame.VerticalAnchor = msoAnchorMiddle
        .TextFrame.AutoSize = IIf(gAutoFitStopped, ppAutoSizeNone, ppAutoSizeShapeToFitText)
        With .TextFrame.TextRange
            .Text = U("1. \u5B50\u6807\u9898\u5185\u5BB9\u8BF4\u660E")
            .ParagraphFormat.Alignment = ppAlignLeft
            .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN
            .Font.Size = 14
            .Font.Bold = msoTrue
            .Font.Color.RGB = C_NAVY
        End With
    End With
End Sub


Public Sub DFM_InsertSectionSlideBetween()
    Dim curSld As Slide, newSld As Slide
    Dim curIdx As Long
    Dim choiceStr As String
    Dim choiceNum As Long
    Dim secTitle As String
    Dim subBox As Shape
    
    Set curSld = GetCurrentSlide()
    If curSld Is Nothing Then Exit Sub
    curIdx = curSld.SlideIndex
    
    choiceStr = InputBox( _
        U("\u5C06\u5728\u7B2C ") & curIdx & U(" \u9875\u4E0E\u7B2C ") & (curIdx + 1) & U(" \u9875\u4E4B\u95F4\u63D2\u5165\u65B0\u8282\u6A21\u677F\u9875\uFF0C\u8BF7\u9009\u62E9\u8282\u7C7B\u578B\uFF1A") & vbCrLf & _
        U("  1 = \u8BBE\u5907\u5C3A\u5BF8\u4E0E Layout \u8282") & vbCrLf & _
        U("  2 = \u5DE5\u827A\u6D41\u7A0B\u56FE\u8282") & vbCrLf & _
        U("  3 = FFU \u6362\u6C14\u578B\u8BA1\u7B97\u8282") & vbCrLf & _
        U("  4 = \u6362\u578B\u65F6\u95F4\u4E0E\u997C\u56FE\u5206\u6790\u8282") & vbCrLf & _
        U("  5 = UT \u52A8\u529B\u4ECB\u8D28\u4FE1\u606F\u8282"), _
        U("\u80F6\u7247\u95F4\u63D2\u5165\u540C\u6B65\u65B0\u8282\u9875"), "1")
    If Trim(choiceStr) = "" Then Exit Sub
    choiceNum = Val(choiceStr)
    If choiceNum < 1 Or choiceNum > 5 Then
        MsgBox U("\u8BF7\u8F93\u5165 1 \u5230 5 \u4E4B\u95F4\u7684\u6570\u5B57\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    ' ---
    Set newSld = ActivePresentation.Slides.AddSlide(curIdx + 1, curSld.CustomLayout)
    ActiveWindow.View.GotoSlide newSld.SlideIndex
    
    Select Case choiceNum
        Case 1: secTitle = U("2. Layout \u2014 \u8BBE\u5907\u5916\u5F62\u5C3A\u5BF8\u6982\u8981")
        Case 2: secTitle = U("3. Process Flow \u2014 \u5DE5\u827A\u6D41\u7A0B\u56FE\u8BF4\u660E")
        Case 3: secTitle = U("4. FFU \u6362\u6C14\u6B21\u6570\u4E0E\u98CE\u91CF\u914D\u7F6E\u8BA1\u7B97")
        Case 4: secTitle = U("5. \u65B0\u578B\u53F7\u4EA7\u54C1\u6362\u578B\u65F6\u95F4\u4E0E\u7C7B\u522B\u5360\u6BD4")
        Case 5: secTitle = U("6. UT \u52A8\u529B\u4ECB\u8D28\u63A5\u53E3\u9700\u6C42\u4FE1\u606F")
    End Select
    
    ' 20261126 (Left=20, Top=55, 14) Logo
    Set subBox = newSld.Shapes.AddTextbox(msoTextOrientationHorizontal, 20, 55, 520, 28)
    With subBox
        .Name = "DFM_SubTitle_" & NextSeq()
        .TextFrame.MarginLeft = 4
        .TextFrame.VerticalAnchor = msoAnchorMiddle
        With .TextFrame.TextRange
            .Text = secTitle
            .ParagraphFormat.Alignment = ppAlignLeft
            .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN
            .Font.Size = 14
            .Font.Bold = msoTrue
            .Font.Color.RGB = C_NAVY
        End With
    End With
    
    InsertReturnButton newSld, 2
    
    Select Case choiceNum
        Case 1: DFM_InsertDimSummaryTable
        Case 2: DFM_InsertProcessFlow
        Case 3: DFM_InsertFFUMode1Table
        Case 4: DFM_InsertChangeoverTable
        Case 5: DFM_InsertUTTable
    End Select
    
    DFM_InsertRemarkBox
    MsgBox U("\u5DF2\u5728\u7B2C ") & curIdx & U(" \u9875\u4E0E\u7B2C ") & (curIdx + 2) & U(" \u9875\u4E4B\u95F4\u6210\u529F\u63D2\u5165\u3010") & secTitle & U("\u3011\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub DFM_SyncTitlesAllSlides()
    Dim sel As Selection
    Dim refShp As Shape, refTextShp As Shape, candTextShp As Shape
    Dim refLeft As Single, refTop As Single
    Dim refFontEN As String, refFontCN As String, refSize As Single, candSize As Single
    Dim refBold As Long, refColor As Long, refAlign As Long
    Dim sld As Slide, shp As Shape
    Dim cnt As Long
    Dim refKind As String, candKind As String
    Dim isMatch As Boolean
    
    Set sel = ActiveWindow.Selection
    If sel.Type <> ppSelectionShapes Or sel.ShapeRange.Count <> 1 Then
        MsgBox U("\u8BF7\u5148\u5728\u5F53\u524D\u9875\u9009\u4E2D\u4E00\u4E2A\u6807\u9898\u6846\u4F5C\u4E3A\u57FA\u51C6\uFF08\u5C06\u4EC5\u540C\u6B65\u540C\u7C7B\u578B\u4E14\u540C\u5B57\u53F7\u5C42\u7EA7\u7684\u6807\u9898\uFF0C\u7EDD\u4E0D\u5E26\u504F\u5176\u4ED6\u6807\u9898\uFF09\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    Set refShp = sel.ShapeRange(1)
    refLeft = refShp.Left
    refTop = refShp.Top
    
    If Left(refShp.Name, 14) = "DFM_TitleGroup" Then
        refKind = "MAIN"
    ElseIf Left(refShp.Name, 12) = "DFM_SubTitle" Then
        refKind = "SUB"
    Else
        refKind = "GENERIC"
    End If
    
    Set refTextShp = ExtractTextShape(refShp)
    refSize = 0#
    If Not refTextShp Is Nothing Then
        With refTextShp.TextFrame.TextRange
            refFontEN = .Font.Name
            refFontCN = .Font.NameFarEast
            refSize = .Font.Size
            refBold = .Font.Bold
            refColor = .Font.Color.RGB
            refAlign = .ParagraphFormat.Alignment
        End With
    End If
    
    For Each sld In ActivePresentation.Slides
        If sld.SlideIndex <> ActiveWindow.View.Slide.SlideIndex Then
            For Each shp In sld.Shapes
                isMatch = False
                If Left(shp.Name, 14) = "DFM_TitleGroup" Then
                    candKind = "MAIN"
                ElseIf Left(shp.Name, 12) = "DFM_SubTitle" Then
                    candKind = "SUB"
                Else
                    candKind = "GENERIC"
                End If
                
                If refKind = "MAIN" Then
                    If candKind = "MAIN" Then isMatch = True
                ElseIf refKind = "SUB" Then
                    If candKind = "SUB" Then isMatch = True
                Else
                    ' Generic title: must be close in position (<=22pt) AND same font-size tier (<=1.5pt diff)
                    If candKind = "GENERIC" And Abs(shp.Top - refTop) <= 22# And shp.Left < ActivePresentation.PageSetup.SlideWidth * 0.45 Then
                        If shp.HasTextFrame Then
                            Set candTextShp = ExtractTextShape(shp)
                            If Not candTextShp Is Nothing Then
                                candSize = candTextShp.TextFrame.TextRange.Font.Size
                                If refSize <= 0# Or Abs(candSize - refSize) <= 1.5 Then
                                    isMatch = True
                                End If
                            End If
                        End If
                    End If
                End If
                
                If isMatch Then
                    shp.Left = refLeft
                    shp.Top = refTop
                    If Not refTextShp Is Nothing Then
                        CopyTitleFormatOnly shp, refFontEN, refFontCN, refSize, refBold, refColor, refAlign
                    End If
                    cnt = cnt + 1
                End If
            Next shp
        End If
    Next sld
    MsgBox U("\u5DF2\u7CBE\u51C6\u540C\u6B65\u5168\u6587\u4EF6 ") & cnt & U(" \u5904\u540C\u7EA7\u6807\u9898\u7684\u4F4D\u7F6E\u4E0E\u683C\u5F0F\uFF08\u5DF2\u9694\u79BB\u4E0D\u540C\u5B57\u53F7\u4E0E\u5B50\u6807\u9898\uFF0C\u4FDD\u7559\u539F\u6587\u5B57\uFF09\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Function ExtractTextShape(ByRef shp As Shape) As Shape
    Dim i As Long
    If shp.HasTextFrame Then
        If shp.TextFrame.HasText Then Set ExtractTextShape = shp: Exit Function
    ElseIf shp.Type = msoGroup Then
        For i = 1 To shp.GroupItems.Count
            If shp.GroupItems(i).HasTextFrame Then
                If shp.GroupItems(i).TextFrame.HasText Then Set ExtractTextShape = shp.GroupItems(i): Exit Function
            End If
        Next i
    End If
End Function

Private Sub CopyTitleFormatOnly(ByRef shp As Shape, ByVal fEN As String, ByVal fCN As String, ByVal fSz As Single, ByVal fBld As Long, ByVal fCol As Long, ByVal pAlign As Long)
    Dim i As Long
    On Error Resume Next
    If shp.HasTextFrame Then
        If shp.TextFrame.HasText Then
            With shp.TextFrame.TextRange
                If fEN <> "" Then .Font.Name = fEN
                If fCN <> "" Then .Font.NameFarEast = fCN
                If fSz > 0 Then .Font.Size = fSz
                .Font.Bold = fBld
                .Font.Color.RGB = fCol
                .ParagraphFormat.Alignment = pAlign
            End With
        End If
    ElseIf shp.Type = msoGroup Then
        For i = 1 To shp.GroupItems.Count
            CopyTitleFormatOnly shp.GroupItems(i), fEN, fCN, fSz, fBld, fCol, pAlign
        Next i
    End If
End Sub

' ============================================================================
' 7. ()
' ============================================================================
Public Sub DFM_AddReturnButtonToSlide()
    Dim sld As Slide
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    InsertReturnButton sld, 2
End Sub

Public Sub DFM_AddReturnButtonAllSlides()
    Dim sld As Slide
    Dim cnt As Long
    For Each sld In ActivePresentation.Slides
        If sld.SlideIndex > 2 Then
            InsertReturnButton sld, 2
            cnt = cnt + 1
        End If
    Next sld
    MsgBox U("\u5DF2\u4E3A\u7B2C 3~") & ActivePresentation.Slides.Count & U(" \u9875\u6279\u91CF\u6DFB\u52A0\u80F6\u56CA\u8FD4\u56DE\u6309\u94AE\uFF08\u5171 ") & cnt & U(" \u9875\uFF09\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Sub InsertReturnButton(ByRef sld As Slide, ByVal targetSlideIndex As Long)
    Dim shp As Shape
    Dim sw As Single
    Dim i As Long
    
    For i = sld.Shapes.Count To 1 Step -1
        If sld.Shapes(i).Name = "DFM_ReturnBtn" Then sld.Shapes(i).Delete
    Next i
    
    sw = ActivePresentation.PageSetup.SlideWidth
    Set shp = sld.Shapes.AddShape(msoShapeRoundedRectangle, sw - 118, 56, 88, 22)
    With shp
        .Name = "DFM_ReturnBtn"
        .Adjustments(1) = 0.08
        .Fill.Visible = msoTrue
        .Fill.ForeColor.RGB = C_ICE_BLUE
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = C_TECH_BLUE
        .Line.Weight = 0.75
        .TextFrame.VerticalAnchor = msoAnchorMiddle
        With .TextFrame.TextRange
            .Text = U("<< \u8FD4\u56DE\u603B\u89C8")
            .ParagraphFormat.Alignment = ppAlignCenter
            .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN
            .Font.Size = 8.5
            .Font.Bold = msoTrue
            .Font.Color.RGB = C_NAVY
        End With
        If ActivePresentation.Slides.Count >= targetSlideIndex Then
            .ActionSettings(ppMouseClick).Action = ppActionHyperlink
            .ActionSettings(ppMouseClick).Hyperlink.SubAddress = _
                ActivePresentation.Slides(targetSlideIndex).SlideID & "," & targetSlideIndex & ",Slide " & targetSlideIndex
        End If
    End With
End Sub

' ============================================================================
' 8. ( + + )
' ============================================================================
Public Sub DFM_InsertProcessFlow()
    Dim sld As Slide
    Dim nStr As String
    Dim n As Long, i As Long
    Dim sw As Single, frameX As Single, frameY As Single, frameW As Single, frameH As Single
    Dim rows As Long
    Dim frameBox As Shape, topAccent As Shape
    Dim boxObjs() As Shape
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    ' Dual-mode: if user selected an existing Flowchart group, enter Node Add/Del Edit Mode
    On Error Resume Next
    If ActiveWindow.Selection.Type = ppSelectionShapes Then
        If ActiveWindow.Selection.ShapeRange.Count = 1 Then
            If ActiveWindow.Selection.ShapeRange(1).Type = msoGroup Then
                If Left(ActiveWindow.Selection.ShapeRange(1).Name, 14) = "DFM_FlowGroup_" Then
                    On Error GoTo 0
                    DFM_EditFlowNodes sld, ActiveWindow.Selection.ShapeRange(1)
                    Exit Sub
                End If
            End If
        End If
    End If
    On Error GoTo 0
    
    nStr = InputBox(U("\u8BF7\u8F93\u5165\u5DE5\u827A\u6D41\u7A0B\u8282\u70B9\u6570\u91CF (2~50 \u4E2A)\uFF1A") & vbCrLf & _
                    U("\u63D0\u793A\uFF1A\u540E\u7EED\u9009\u4E2D\u6D41\u7A0B\u56FE\u518D\u70B9\u6B64\u6309\u94AE\u53EF\u76F4\u63A5\u589E\u5220\u8282\u70B9\uFF08\u5982 3+ / 3- / +2 / -1\uFF09\u3002"), _
                    U("\u751F\u6210\u5DE5\u827A\u6D41\u7A0B\u56FE"), "5")
    If Trim(nStr) = "" Then Exit Sub
    n = CLng(Val(nStr))
    If n < 2 Or n > 50 Then
        MsgBox U("\u8BF7\u8F93\u5165 2 \u5230 50 \u4E4B\u95F4\u7684\u6574\u6570\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    sw = ActivePresentation.PageSetup.SlideWidth
    frameX = 30#: frameY = 115#: frameW = sw - 60#
    If n <= 5 Then
        rows = 1
    ElseIf n <= 12 Then
        rows = 2
    ElseIf n <= 24 Then
        rows = 3
    ElseIf n <= 36 Then
        rows = 5
    Else
        rows = 7
    End If
    frameH = rows * IIf(rows <= 2, 44#, IIf(rows <= 4, 34#, 28#)) + (rows - 1) * 20# + 32#
    
    Set frameBox = sld.Shapes.AddShape(msoShapeRoundedRectangle, frameX, frameY, frameW, frameH)
    With frameBox
        .Name = "DFM_FlowFrame_" & NextSeq()
        .Adjustments(1) = 0.06
        .Fill.Visible = msoTrue
        .Fill.Solid
        .Fill.ForeColor.RGB = RGB(248, 248, 250)
        .Fill.Transparency = 0#
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = C_BORDER_LT
        .Line.Weight = 0.75
    End With
    ApplyAppleCardShadow frameBox
    
    Set topAccent = sld.Shapes.AddShape(msoShapeRectangle, frameX, frameY, frameW, 2.5)
    With topAccent
        .Name = "DFM_FlowAccent_" & NextSeq()
        .Fill.Visible = msoTrue
        .Fill.ForeColor.RGB = C_TECH_BLUE
        .Line.Visible = msoFalse
    End With
    
    ReDim boxObjs(1 To n)
    For i = 1 To n
        Set boxObjs(i) = CreateFlowNodeShape(sld, U("\u5DE5\u7AD9 ") & i, i)
    Next i
    
    RelayoutFlowNodes sld, frameBox, topAccent, boxObjs, n, False
End Sub

Private Function CreateFlowNodeShape(ByRef sld As Slide, ByVal labelTxt As String, ByVal seqIdx As Long) As Shape
    Dim box As Shape
    Set box = sld.Shapes.AddShape(msoShapeRoundedRectangle, 40, 120, 80, 36)
    With box
        .Name = "DFM_FlowBox_" & Format(seqIdx, "00") & "_" & NextSeq()
        .Tags.Add "DFM_FLOW_IDX", CStr(seqIdx)
        .Adjustments(1) = 0.08
        .Fill.Visible = msoTrue
        .Fill.Solid
        .Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Fill.Transparency = 0#
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = C_BORDER_MD
        .Line.Weight = 0.75
        .TextFrame.WordWrap = msoTrue
        .TextFrame.AutoSize = ppAutoSizeNone
        .TextFrame.VerticalAnchor = msoAnchorMiddle
        .TextFrame.MarginLeft = 4: .TextFrame.MarginRight = 4
        .TextFrame.MarginTop = 2: .TextFrame.MarginBottom = 2
        With .TextFrame.TextRange
            .Text = labelTxt
            .ParagraphFormat.Alignment = ppAlignCenter
            .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN
            .Font.Size = 9.5
            .Font.Bold = msoTrue
            .Font.Color.RGB = C_NAVY
        End With
    End With
    ApplyAppleCardShadow box
    Set CreateFlowNodeShape = box
End Function

Private Sub DFM_EditFlowNodes(ByRef sld As Slide, ByRef grp As Shape)
    Dim ungrouped As ShapeRange
    Dim item As Shape, frameBox As Shape, topAccent As Shape
    Dim boxes() As Shape, newBoxes() As Shape
    Dim n As Long, newN As Long, i As Long, k As Long, pos As Long, delta As Long
    Dim cmd As String
    
    Set ungrouped = grp.Ungroup
    ExtractSortedFlowParts ungrouped, frameBox, topAccent, boxes, n
    If n < 1 Then Exit Sub
    
    cmd = InputBox( _
        U("\u5F53\u524D\u6D41\u7A0B\u56FE\u5171 ") & n & U(" \u4E2A\u8282\u70B9\uFF08\u5C06\u5B8C\u6574\u4FDD\u7559\u5DF2\u6709\u5DE5\u7AD9\u6587\u5B57\uFF09\uFF0C\u8BF7\u8F93\u5165\u589E\u5220\u6307\u4EE4\uFF1A") & vbCrLf & _
        U("  3+  = \u5728\u7B2C 3 \u7AD9\u540E\u63D2\u5165 1 \u4E2A\u65B0\u5DE5\u7AD9") & vbCrLf & _
        U("  3-  = \u5220\u9664\u7B2C 3 \u4E2A\u5DE5\u7AD9") & vbCrLf & _
        U("  +2  = \u672B\u5C3E\u8FFD\u52A0 2 \u4E2A\u65B0\u5DE5\u7AD9   |   -1 = \u5220\u9664\u672B\u5C3E 1 \u4E2A") & vbCrLf & _
        U("  8   = \u76F4\u63A5\u8C03\u6574\u603B\u8282\u70B9\u6570\u4E3A 8 \u4E2A"), _
        U("DFM \u6D41\u7A0B\u56FE\u8282\u70B9\u589E\u5220"), "+1")
    cmd = Trim(cmd)
    If cmd = "" Then
        RelayoutFlowNodes sld, frameBox, topAccent, boxes, n, False
        Exit Sub
    End If
    
    ' Parse commands: 3+ / 3- / +2 / -1 / 8
    If Right(cmd, 1) = "+" And Len(cmd) >= 2 Then
        pos = CLng(Val(Left(cmd, Len(cmd) - 1)))
        If pos < 0 Then pos = 0
        If pos > n Then pos = n
        newN = n + 1
        ReDim newBoxes(1 To newN)
        k = 0
        For i = 1 To n
            k = k + 1: Set newBoxes(k) = boxes(i)
            If i = pos Then
                k = k + 1: Set newBoxes(k) = CreateFlowNodeShape(sld, U("\u65B0\u5DE5\u7AD9"), k)
            End If
        Next i
        If pos = 0 Then
            Set newBoxes(1) = CreateFlowNodeShape(sld, U("\u65B0\u5DE5\u7AD9"), 1)
            For i = 1 To n: Set newBoxes(i + 1) = boxes(i): Next i
        End If
    ElseIf Right(cmd, 1) = "-" And Len(cmd) >= 2 Then
        pos = CLng(Val(Left(cmd, Len(cmd) - 1)))
        If pos < 1 Or pos > n Or n <= 2 Then
            MsgBox U("\u65E0\u6CD5\u5220\u9664\uFF1A\u8BF7\u786E\u8BA4\u5DE5\u7AD9\u5E8F\u53F7\u5728 1~") & n & U(" \u4E4B\u95F4\u4E14\u6D41\u7A0B\u56FE\u81F3\u5C11\u4FDD\u7559 2 \u4E2A\u8282\u70B9\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
            RelayoutFlowNodes sld, frameBox, topAccent, boxes, n, False
            Exit Sub
        End If
        boxes(pos).Delete
        newN = n - 1
        ReDim newBoxes(1 To newN)
        k = 0
        For i = 1 To n
            If i <> pos Then
                k = k + 1: Set newBoxes(k) = boxes(i)
            End If
        Next i
    ElseIf Left(cmd, 1) = "+" Then
        delta = CLng(Val(Mid(cmd, 2)))
        If delta < 1 Then delta = 1
        If n + delta > 50 Then delta = 50 - n
        newN = n + delta
        ReDim newBoxes(1 To newN)
        For i = 1 To n: Set newBoxes(i) = boxes(i): Next i
        For i = n + 1 To newN
            Set newBoxes(i) = CreateFlowNodeShape(sld, U("\u5DE5\u7AD9 ") & i, i)
        Next i
    ElseIf Left(cmd, 1) = "-" Then
        delta = CLng(Val(Mid(cmd, 2)))
        If delta < 1 Then delta = 1
        If n - delta < 2 Then delta = n - 2
        newN = n - delta
        ReDim newBoxes(1 To newN)
        For i = 1 To newN: Set newBoxes(i) = boxes(i): Next i
        For i = newN + 1 To n: boxes(i).Delete: Next i
    Else
        newN = CLng(Val(cmd))
        If newN < 2 Or newN > 50 Then
            MsgBox U("\u8BF7\u8F93\u5165\u6709\u6548\u6307\u4EE4\uFF08\u5982 3+ / 3- / +2 / -1 \u6216 2~50 \u7684\u6574\u6570\uFF09\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
            RelayoutFlowNodes sld, frameBox, topAccent, boxes, n, False
            Exit Sub
        End If
        ReDim newBoxes(1 To newN)
        For i = 1 To IIf(newN < n, newN, n): Set newBoxes(i) = boxes(i): Next i
        If newN > n Then
            For i = n + 1 To newN
                Set newBoxes(i) = CreateFlowNodeShape(sld, U("\u5DE5\u7AD9 ") & i, i)
            Next i
        ElseIf newN < n Then
            For i = newN + 1 To n: boxes(i).Delete: Next i
        End If
    End If
    
    RelayoutFlowNodes sld, frameBox, topAccent, newBoxes, newN, True
End Sub

Private Sub ExtractSortedFlowParts(ByRef ungrouped As ShapeRange, ByRef outFrame As Shape, ByRef outAccent As Shape, _
                                   ByRef outBoxes() As Shape, ByRef outN As Long)
    Dim i As Long, j As Long
    Dim item As Shape, tmpShp As Shape
    Dim keys() As Long, tmpKey As Long
    Dim tagVal As String
    
    Set outFrame = Nothing: Set outAccent = Nothing: outN = 0
    For i = ungrouped.Count To 1 Step -1
        Set item = ungrouped(i)
        If Left(item.Name, 13) = "DFM_FlowArrow" Then
            item.Delete
        ElseIf Left(item.Name, 13) = "DFM_FlowFrame" Then
            Set outFrame = item
        ElseIf Left(item.Name, 14) = "DFM_FlowAccent" Then
            Set outAccent = item
        ElseIf Left(item.Name, 11) = "DFM_FlowBox" Then
            outN = outN + 1
            ReDim Preserve outBoxes(1 To outN)
            ReDim Preserve keys(1 To outN)
            Set outBoxes(outN) = item
            tagVal = ""
            On Error Resume Next
            tagVal = item.Tags("DFM_FLOW_IDX")
            On Error GoTo 0
            If Val(tagVal) > 0 Then
                keys(outN) = CLng(Val(tagVal)) * 1000 + outN
            Else
                keys(outN) = 999000 + outN
            End If
        End If
    Next i
    
    ' Stable sort by stored flow index so manual Delete or Ctrl+D preserves order
    For i = 1 To outN - 1
        For j = i + 1 To outN
            If keys(j) < keys(i) Then
                tmpKey = keys(i): keys(i) = keys(j): keys(j) = tmpKey
                Set tmpShp = outBoxes(i): Set outBoxes(i) = outBoxes(j): Set outBoxes(j) = tmpShp
            End If
        Next j
    Next i
End Sub

Public Sub DFM_SyncFlowBoxSizes()
    Dim sld As Slide
    Dim sel As Selection
    Dim grp As Shape, frameBox As Shape, topAccent As Shape
    Dim boxes() As Shape
    Dim n As Long
    Dim ungrouped As ShapeRange
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    Set sel = ActiveWindow.Selection
    If sel.Type <> ppSelectionShapes Or sel.ShapeRange.Count <> 1 Or sel.ShapeRange(1).Type <> msoGroup Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u5DE5\u827A\u6D41\u7A0B\u56FE\u7EC4\u5408\uFF08\u62D6\u62FD\u5916\u6846\u6216\u624B\u52A8\u589E\u5220\u8282\u70B9\u540E\u70B9\u51FB\u672C\u6309\u94AE\uFF0C\u5C06\u81EA\u52A8\u91CD\u6392\u4E0E\u91CD\u8FDE\u7BAD\u5934\uFF09\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    Set grp = sel.ShapeRange(1)
    If Left(grp.Name, 17) = "DFM_PicGridGroup_" Then
        DFM_SmartArrangePicGrid
        Exit Sub
    End If
    Set ungrouped = grp.Ungroup
    
    ExtractSortedFlowParts ungrouped, frameBox, topAccent, boxes, n
    If n < 2 Then
        MsgBox U("\u672A\u5728\u9009\u4E2D\u7EC4\u5408\u4E2D\u68C0\u6D4B\u5230\u8DB3\u591F\u7684\u5DE5\u827A\u6D41\u7A0B\u56FE\u8282\u70B9\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    RelayoutFlowNodes sld, frameBox, topAccent, boxes, n, True
End Sub

Private Sub RelayoutFlowNodes(ByRef sld As Slide, ByRef frameBox As Shape, ByRef topAccent As Shape, _
                              ByRef boxes() As Shape, ByVal n As Long, ByVal showMsg As Boolean)
    Dim cols As Long, rows As Long, r As Long, c As Long, visualCol As Long, i As Long
    Dim frameX As Single, frameY As Single, frameW As Single, frameH As Single
    Dim padX As Single, padY As Single, gapX As Single, gapY As Single
    Dim boxW As Single, boxH As Single, fontSz As Single, idealCols As Double
    Dim posX() As Single, posY() As Single
    Dim allNames() As String
    Dim nameIdx As Long
    Dim conn As Shape, newGrp As Shape
    
    If Not frameBox Is Nothing Then
        frameX = frameBox.Left: frameY = frameBox.Top: frameW = frameBox.Width: frameH = frameBox.Height
    Else
        frameX = 30#: frameY = 115#: frameW = ActivePresentation.PageSetup.SlideWidth - 60#: frameH = 240#
    End If
    
    If frameH <= 110# And n <= 8 Then
        rows = 1: cols = n
    Else
        idealCols = Sqr(n * (frameW / IIf(frameH < 40#, 40#, frameH)) * 0.55)
        cols = Int(idealCols + 0.5)
        If cols < 1 Then cols = 1
        If cols > n Then cols = n
        rows = Int((n + cols - 1) / cols)
        cols = Int((n + rows - 1) / rows)
    End If
    
    padX = 14#: padY = 16#
    gapX = IIf(cols >= 6, 12#, 18#)
    gapY = IIf(rows >= 5, 14#, 20#)
    
    boxW = (frameW - 2 * padX - (cols - 1) * gapX) / cols
    boxH = (frameH - 2 * padY - (rows - 1) * gapY) / rows
    If boxW < 28# Then boxW = 28#
    If boxH < 18# Then boxH = 18#
    
    fontSz = 10#
    If boxH < 26# Or boxW < 65# Then
        fontSz = 7.5
    ElseIf boxH < 34# Or boxW < 95# Then
        fontSz = 8.5
    ElseIf cols >= 5 Then
        fontSz = 9#
    End If
    
    If Not topAccent Is Nothing Then
        topAccent.Left = frameX: topAccent.Top = frameY: topAccent.Width = frameW
        topAccent.Fill.ForeColor.RGB = C_TECH_BLUE
    End If
    
    ReDim posX(1 To n): ReDim posY(1 To n)
    ReDim allNames(1 To n + (n - 1) + IIf(frameBox Is Nothing, 0, 1) + IIf(topAccent Is Nothing, 0, 1))
    nameIdx = 0
    If Not frameBox Is Nothing Then
        With frameBox
            .Fill.Visible = msoTrue
            .Fill.Solid
            .Fill.ForeColor.RGB = RGB(248, 248, 250)
            .Fill.Transparency = 0#
            .Line.ForeColor.RGB = C_BORDER_LT
            .Line.Weight = 0.75
        End With
        nameIdx = nameIdx + 1: allNames(nameIdx) = frameBox.Name
    End If
    If Not topAccent Is Nothing Then nameIdx = nameIdx + 1: allNames(nameIdx) = topAccent.Name
    
    For i = 1 To n
        r = Int((i - 1) / cols)
        c = (i - 1) Mod cols
        If r Mod 2 = 0 Then visualCol = c Else visualCol = (cols - 1) - c
        posX(i) = frameX + padX + visualCol * (boxW + gapX)
        posY(i) = frameY + padY + r * (boxH + gapY)
        With boxes(i)
            .Tags.Add "DFM_FLOW_IDX", CStr(i)
            .Fill.Visible = msoTrue
            .Fill.Solid
            .Fill.ForeColor.RGB = RGB(255, 255, 255)
            .Fill.Transparency = 0#
            .Line.Visible = msoTrue
            .Line.ForeColor.RGB = C_BORDER_MD
            .Line.Weight = 0.75
            .TextFrame.AutoSize = ppAutoSizeNone
            .TextFrame.VerticalAnchor = msoAnchorMiddle
            .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
            .TextFrame.TextRange.Font.Size = fontSz
            .Width = boxW: .Height = boxH
            .Left = posX(i): .Top = posY(i)
        End With
        nameIdx = nameIdx + 1
        allNames(nameIdx) = boxes(i).Name
    Next i
    
    For i = 1 To n - 1
        If Abs(posY(i) - posY(i + 1)) < 5 Then
            If posX(i + 1) > posX(i) Then
                Set conn = sld.Shapes.AddConnector(msoConnectorStraight, posX(i) + boxW + 2, posY(i) + boxH / 2, posX(i + 1) - 2, posY(i + 1) + boxH / 2)
            Else
                Set conn = sld.Shapes.AddConnector(msoConnectorStraight, posX(i) - 2, posY(i) + boxH / 2, posX(i + 1) + boxW + 2, posY(i + 1) + boxH / 2)
            End If
        Else
            Set conn = sld.Shapes.AddConnector(msoConnectorStraight, posX(i) + boxW / 2, posY(i) + boxH + 2, posX(i + 1) + boxW / 2, posY(i + 1) - 2)
        End If
        With conn
            .Name = "DFM_FlowArrow_" & i & "_" & NextSeq()
            With .Line
                .ForeColor.RGB = C_TEXT_MUTED
                .Weight = 1#
                .EndArrowheadStyle = msoArrowheadTriangle
                .EndArrowheadLength = msoArrowheadShort
                .EndArrowheadWidth = msoArrowheadNarrow
            End With
        End With
        nameIdx = nameIdx + 1
        allNames(nameIdx) = conn.Name
    Next i
    
    Set newGrp = sld.Shapes.Range(allNames).Group
    newGrp.Name = "DFM_FlowGroup_" & NextSeq()
    SendPageWatermarksToBack sld
    newGrp.ZOrder msoBringToFront
    newGrp.Select
    If showMsg Then
        MsgBox U("\u5DF2\u66F4\u65B0\u4E3A ") & n & U(" \u4E2A\u8282\u70B9\uFF08") & rows & U(" \u884C \u00D7 ") & cols & U(" \u5217\uFF09\u5E76\u81EA\u52A8\u91CD\u8FDE\u7BAD\u5934\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    End If
End Sub

' ============================================================================
' 9. ( / Contact Mapping / FFU / TT )
' ============================================================================
Public Sub DFM_InsertOpticalSpecTable()
    Dim sld As Slide
    Dim tblShape As Shape
    Dim tbl As Table
    Dim headers As Variant
    Dim c As Long
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    headers = Array(U("\u6A21\u5757\u540D\u79F0"), U("\u76F8\u673A\u578B\u53F7"), U("\u5206\u8FA8\u7387"), U("\u50CF\u5143\u5C3A\u5BF8(um)"), U("\u955C\u5934\u578B\u53F7"), U("\u89C6\u91CEFOV(mm)"), U("\u5DE5\u4F5C\u8DDD\u79BBWD(mm)"), U("\u5355\u50CF\u7D20\u7CBE\u5EA6(um)"))
    Set tblShape = sld.Shapes.AddTable(4, 8, 30, 140, ActivePresentation.PageSetup.SlideWidth - 60, 115)
    Set tbl = tblShape.Table
    
    For c = 1 To 8
        tbl.Cell(1, c).Shape.TextFrame.TextRange.Text = headers(c - 1)
    Next c
    tbl.Cell(2, 1).Shape.TextFrame.TextRange.Text = U("\u4E3B\u68C0/\u5BF9\u4F4D\u76F8\u673A")
    tbl.Cell(3, 1).Shape.TextFrame.TextRange.Text = U("\u4FA7\u89C6/\u590D\u6838\u76F8\u673A")
    tbl.Cell(4, 1).Shape.TextFrame.TextRange.Text = U("\u5149\u6E90/\u63A7\u5236\u5668")
    
    FormatStandardTable tbl
End Sub

Public Sub DFM_InsertFFUWizard()
    Dim ans As String
    ans = InputBox( _
        U("\u8BF7\u9009\u62E9 FFU \u6D01\u51C0\u5EA6\u8BA1\u7B97\u65B9\u5F0F\uFF082 \u9009 1\uFF0C\u76F4\u63A5\u56DE\u8F66\u9ED8\u8BA4\u6362\u6C14\u6B21\u6570\u6CD5\uFF09\uFF1A") & vbCrLf & _
        U("  1 = FFU \u6362\u6C14\u6B21\u6570\u6CD5\uFF08\u6309\u8BBE\u5907\u4F53\u79EF \u00D7 \u6362\u6C14\u6B21\u6570 / \u989D\u5B9A\u98CE\u91CF\uFF09") & vbCrLf & _
        U("  2 = FFU \u9762\u79EF\u8986\u76D6\u7387\u6CD5\uFF08\u6309\u5404\u8BBE\u5907\u6BB5 FFU \u9762\u79EF\u5360\u6BD4\uFF09"), _
        U("DFM - FFU \u6D01\u51C0\u5EA6\u8BA1\u7B97\u5411\u5BFC"), "1")
    If Trim(ans) = "" Then Exit Sub
    Select Case Trim(ans)
        Case "2": DFM_InsertFFUCoverageTable
        Case Else: DFM_InsertFFUMode1Table
    End Select
End Sub

Public Sub DFM_RecalcFFUAuto()
    Dim sld As Slide
    Dim sel As Selection
    Dim shp As Shape
    Dim i As Long
    Dim selTbl As Table
    Dim m1Cnt As Long, covCnt As Long
    Dim lastM1 As Table, lastCov As Table
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    ' 1) Check currently selected table first (supports multi-table slides)
    On Error Resume Next
    Set sel = ActiveWindow.Selection
    If sel.Type = ppSelectionShapes Or sel.Type = ppSelectionText Then
        If sel.ShapeRange.Count >= 1 Then
            Set shp = sel.ShapeRange(1)
            If shp.HasTable Then
                Set selTbl = shp.Table
            ElseIf shp.Type = msoGroup Then
                For i = 1 To shp.GroupItems.Count
                    If shp.GroupItems(i).HasTable Then Set selTbl = shp.GroupItems(i).Table: Exit For
                Next i
            End If
        End If
    End If
    On Error GoTo 0
    
    If Not selTbl Is Nothing Then
        If TableMatchesKeyword(selTbl, U("\u6362\u6C14\u6B21\u6570"), 10, 4) Then
            RecalcFFUMode1Table selTbl
            Exit Sub
        ElseIf TableMatchesKeyword(selTbl, U("\u8986\u76D6\u7387"), 2, 4) Then
            RecalcFFUCoverageTable selTbl
            Exit Sub
        End If
    End If
    
    ' 2) No FFU table explicitly selected: scan slide
    m1Cnt = 0: covCnt = 0
    For Each shp In sld.Shapes
        If shp.HasTable Then
            If TableMatchesKeyword(shp.Table, U("\u6362\u6C14\u6B21\u6570"), 10, 4) Then
                m1Cnt = m1Cnt + 1: Set lastM1 = shp.Table
            ElseIf TableMatchesKeyword(shp.Table, U("\u8986\u76D6\u7387"), 2, 4) Then
                covCnt = covCnt + 1: Set lastCov = shp.Table
            End If
        End If
    Next shp
    
    If (m1Cnt + covCnt) = 0 Then
        MsgBox U("\u5F53\u524D\u9875\u672A\u68C0\u6D4B\u5230 FFU \u8BA1\u7B97\u8868\u683C\uFF08\u6362\u6C14\u8868\u6216\u9762\u79EF\u8868\uFF09\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
    ElseIf (m1Cnt + covCnt) > 1 Then
        MsgBox U("\u5F53\u524D\u9875\u5B58\u5728 ") & (m1Cnt + covCnt) & U(" \u5F20 FFU \u8868\u683C\uFF0C\u8BF7\u5148\u9009\u4E2D\u8981\u5237\u65B0\u7684\u76EE\u6807\u8868\u683C\uFF08\u6216\u5C06\u5149\u6807\u7F6E\u4E8E\u8868\u683C\u5185\uFF09\u540E\u518D\u70B9\u51FB\u300C FFU\u91CD\u7B97\u300D\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
    ElseIf m1Cnt = 1 Then
        RecalcFFUMode1Table lastM1
    Else
        RecalcFFUCoverageTable lastCov
    End If
End Sub

Private Sub RecalcFFUMode1Table(ByRef targetTbl As Table)
    Dim ach As Double, airflow As Double, lVal As Double, wVal As Double, hVal As Double, ffuH As Double
    Dim calcH As Double, vol As Double, qty As Double
    ach = Val(targetTbl.Cell(2, 2).Shape.TextFrame.TextRange.Text)
    airflow = Val(targetTbl.Cell(3, 2).Shape.TextFrame.TextRange.Text)
    lVal = Val(targetTbl.Cell(6, 2).Shape.TextFrame.TextRange.Text)
    wVal = Val(targetTbl.Cell(7, 2).Shape.TextFrame.TextRange.Text)
    hVal = Val(targetTbl.Cell(8, 2).Shape.TextFrame.TextRange.Text)
    ffuH = Val(targetTbl.Cell(10, 2).Shape.TextFrame.TextRange.Text)
    If airflow <= 0 Then airflow = 1
    calcH = hVal - ffuH
    vol = Round((lVal * wVal * calcH) / 1000000000#, 2)
    qty = Round((vol * ach) / airflow, 2)
    targetTbl.Cell(9, 2).Shape.TextFrame.TextRange.Text = CStr(calcH)
    targetTbl.Cell(5, 2).Shape.TextFrame.TextRange.Text = Format(vol, "0.##")
    targetTbl.Cell(4, 2).Shape.TextFrame.TextRange.Text = Format(qty, "0.##")
    AutoFitTableColumnsAndRows targetTbl, 440#
    MsgBox U("\u5DF2\u5B8C\u6210\u6307\u5B9A FFU \u6362\u6C14\u578B\u8868\u683C\u6570\u636E\u5237\u65B0\uFF08\u8BA1\u7B97\u9AD8\u5EA6 / \u8BBE\u5907\u4F53\u79EF / FFU\u6570\u91CF\uFF09\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Sub RecalcFFUCoverageTable(ByRef targetTbl As Table)
    Dim r As Long
    Dim dimTxt As String, ffuTxt As String
    Dim dimNum As Double, ffuNum As Double, pct As Double
    For r = 2 To targetTbl.Rows.Count
        dimTxt = Trim(targetTbl.Cell(r, 2).Shape.TextFrame.TextRange.Text)
        ffuTxt = Trim(targetTbl.Cell(r, 3).Shape.TextFrame.TextRange.Text)
        dimNum = MultiplyStarExpr(dimTxt)
        ffuNum = MultiplyStarExpr(ffuTxt)
        If dimNum > 0 And ffuNum > 0 Then
            pct = (ffuNum / dimNum) * 100#
            targetTbl.Cell(r, 4).Shape.TextFrame.TextRange.Text = "=(" & Replace(ffuTxt, U("\u00D7"), "*") & ")/(" & Replace(dimTxt, U("\u00D7"), "*") & U(") \u2248 ") & Format(pct, "0.00") & "%"
        End If
    Next r
    FormatStandardTable targetTbl
    AutoFitTableColumnsAndRows targetTbl, ActivePresentation.PageSetup.SlideWidth - 60#
    MsgBox U("\u5DF2\u5B8C\u6210\u6307\u5B9A FFU \u9762\u79EF\u8986\u76D6\u7387\u8868\u683C\u6570\u636E\u5237\u65B0\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub DFM_InsertFFUCoverageTable()
    Dim sld As Slide
    Dim tblShape As Shape
    Dim tbl As Table
    Dim headers As Variant, segs As Variant, segW As Variant, segH As Variant, ffuQty As Variant
    Dim r As Long, c As Long
    Dim pct As Double
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    headers = Array(U("\u8BBE\u5907\u6BB5"), U("\u8BBE\u5907\u7269\u7406\u5C3A\u5BF8(mm)"), U("FFU\u89C4\u683C\u4E0E\u6570\u91CF"), U("FFU\u9762\u79EF\u8986\u76D6\u7387 (\u516C\u5F0F\u8BA1\u7B97)"), U("\u5907\u6CE8\u8BF4\u660E"))
    segs = Array(U("\u4E0A\u6599\u7AD9"), U("\u68C0\u6D4B\u7AD9"), U("\u7F13\u5B58\u590D\u6838\u6BB5"), U("\u4E0B\u6599Port\u6BB5"))
    segW = Array(1830#, 6370#, 5500#, 1650#)
    segH = Array(2700#, 2700#, 2700#, 2700#)
    ffuQty = Array(4, 3, 6, 2)
    
    Set tblShape = sld.Shapes.AddTable(5, 5, 30, 120, ActivePresentation.PageSetup.SlideWidth - 60, 150)
    Set tbl = tblShape.Table
    
    For c = 1 To 5
        tbl.Cell(1, c).Shape.TextFrame.TextRange.Text = headers(c - 1)
    Next c
    For r = 2 To 5
        pct = (1175# * 572# * ffuQty(r - 2)) / (segW(r - 2) * segH(r - 2)) * 100#
        tbl.Cell(r, 1).Shape.TextFrame.TextRange.Text = segs(r - 2)
        tbl.Cell(r, 2).Shape.TextFrame.TextRange.Text = segW(r - 2) & "*" & segH(r - 2)
        tbl.Cell(r, 3).Shape.TextFrame.TextRange.Text = "1175*572*" & ffuQty(r - 2)
        tbl.Cell(r, 4).Shape.TextFrame.TextRange.Text = "=(1175*572*" & ffuQty(r - 2) & ")/(" & segW(r - 2) & "*" & segH(r - 2) & U(") \u2248 ") & Format(pct, "0.00") & "%"
    Next r
    
    FormatStandardTable tbl
End Sub


Public Sub DFM_InsertFFUMode1Table()
    Dim sld As Slide
    Dim tblShape As Shape, noteBox As Shape, grp As Shape
    Dim tbl As Table
    Dim r As Long, c As Long
    Dim namesArr(1 To 2) As String
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    Set tblShape = sld.Shapes.AddTable(10, 4, 30, 100, 400, 260)
    tblShape.Name = "DFM_FFU_Mode1_Table_" & NextSeq()
    Set tbl = tblShape.Table
    
    tbl.Cell(1, 1).Shape.TextFrame.TextRange.Text = U("\u5E8F\u5217")
    tbl.Cell(1, 2).Shape.TextFrame.TextRange.Text = U("\u89C4\u683C")
    tbl.Cell(1, 3).Shape.TextFrame.TextRange.Text = U("\u7C7B\u578B")
    tbl.Cell(1, 4).Shape.TextFrame.TextRange.Text = U("\u5355\u4F4D")
    
    tbl.Cell(2, 1).Shape.TextFrame.TextRange.Text = U("FFU\u6362\u6C14\u6B21\u6570")
    tbl.Cell(2, 2).Shape.TextFrame.TextRange.Text = "230"
    tbl.Cell(2, 4).Shape.TextFrame.TextRange.Text = U("\u6B21/\u5C0F\u65F6")
    
    tbl.Cell(3, 1).Shape.TextFrame.TextRange.Text = U("FFU\u989D\u5B9A\u98CE\u91CF")
    tbl.Cell(3, 2).Shape.TextFrame.TextRange.Text = "2300"
    tbl.Cell(3, 4).Shape.TextFrame.TextRange.Text = "m" & ChrW(179) & U("/\u5C0F\u65F6")
    
    tbl.Cell(4, 1).Shape.TextFrame.TextRange.Text = U("FFU\u6570\u91CF")
    tbl.Cell(4, 2).Shape.TextFrame.TextRange.Text = "8.64"
    tbl.Cell(4, 4).Shape.TextFrame.TextRange.Text = U("\u4E2A")
    
    tbl.Cell(5, 1).Shape.TextFrame.TextRange.Text = U("\u8BBE\u5907\u4F53\u79EF")
    tbl.Cell(5, 2).Shape.TextFrame.TextRange.Text = "86.4"
    tbl.Cell(5, 4).Shape.TextFrame.TextRange.Text = "m" & ChrW(179)
    
    tbl.Cell(6, 1).Shape.TextFrame.TextRange.Text = U("\u8BBE\u5907\u5C3A\u5BF8")
    tbl.Cell(6, 2).Shape.TextFrame.TextRange.Text = "9000": tbl.Cell(6, 3).Shape.TextFrame.TextRange.Text = U("\u957F"): tbl.Cell(6, 4).Shape.TextFrame.TextRange.Text = "mm"
    tbl.Cell(7, 2).Shape.TextFrame.TextRange.Text = "3200": tbl.Cell(7, 3).Shape.TextFrame.TextRange.Text = U("\u5BBD"): tbl.Cell(7, 4).Shape.TextFrame.TextRange.Text = "mm"
    tbl.Cell(8, 2).Shape.TextFrame.TextRange.Text = "3200": tbl.Cell(8, 3).Shape.TextFrame.TextRange.Text = U("\u9AD8"): tbl.Cell(8, 4).Shape.TextFrame.TextRange.Text = "mm"
    tbl.Cell(9, 2).Shape.TextFrame.TextRange.Text = "3000": tbl.Cell(9, 3).Shape.TextFrame.TextRange.Text = U("\u8BA1\u7B97\u9AD8\u5EA6"): tbl.Cell(9, 4).Shape.TextFrame.TextRange.Text = "mm"
    tbl.Cell(10, 2).Shape.TextFrame.TextRange.Text = "200": tbl.Cell(10, 3).Shape.TextFrame.TextRange.Text = U("FFU\u9AD8\u5EA6"): tbl.Cell(10, 4).Shape.TextFrame.TextRange.Text = "mm"
    
    tbl.Cell(6, 1).Merge tbl.Cell(10, 1)
    FormatStandardTable tbl
    AutoFitTableColumnsAndRows tbl, 440#
    
    With tbl.Cell(4, 2).Shape
        .Fill.ForeColor.RGB = RGB(52, 199, 89)
        .TextFrame.TextRange.Font.Color.RGB = RGB(255, 255, 255)
        .TextFrame.TextRange.Font.Bold = msoTrue
    End With
    
    Set noteBox = InsertFFUMode1RefNote(sld, tblShape.Left + tblShape.Width + 16)
    ' Shape.Tags PowerPoint
    On Error Resume Next
    tblShape.Tags.Add "DFM_NOTE_NAME", noteBox.Name
    noteBox.Tags.Add "DFM_TBL_NAME", tblShape.Name
    tblShape.Select
    On Error GoTo 0
End Sub

Public Sub DFM_RecalcFFUMode1()
    Dim sld As Slide
    Dim targetTbl As Table
    Dim cnt As Long
    Dim ach As Double, airflow As Double, lVal As Double, wVal As Double, hVal As Double, ffuH As Double
    Dim calcH As Double, vol As Double, qty As Double
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    Set targetTbl = ResolveTargetTable(sld, U("\u6362\u6C14\u6B21\u6570"), 10, 4, cnt)
    If targetTbl Is Nothing Then
        If cnt > 1 Then
            MsgBox U("\u5F53\u524D\u9875\u5B58\u5728 ") & cnt & U(" \u5F20 FFU \u6362\u6C14\u578B\u8868\u683C\uFF0C\u8BF7\u5148\u9009\u4E2D\u8981\u8BA1\u7B97\u7684\u76EE\u6807\u8868\u683C\uFF08\u6216\u5C06\u5149\u6807\u7F6E\u4E8E\u8868\u683C\u5185\uFF09\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Else
            MsgBox U("\u5F53\u524D\u9875\u672A\u68C0\u6D4B\u5230 FFU \u6362\u6C14\u578B\u8868\u683C\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        End If
        Exit Sub
    End If
    
    ach = Val(targetTbl.Cell(2, 2).Shape.TextFrame.TextRange.Text)
    airflow = Val(targetTbl.Cell(3, 2).Shape.TextFrame.TextRange.Text)
    lVal = Val(targetTbl.Cell(6, 2).Shape.TextFrame.TextRange.Text)
    wVal = Val(targetTbl.Cell(7, 2).Shape.TextFrame.TextRange.Text)
    hVal = Val(targetTbl.Cell(8, 2).Shape.TextFrame.TextRange.Text)
    ffuH = Val(targetTbl.Cell(10, 2).Shape.TextFrame.TextRange.Text)
    
    If airflow <= 0 Then airflow = 1
    calcH = hVal - ffuH
    vol = Round((lVal * wVal * calcH) / 1000000000#, 2)
    qty = Round((vol * ach) / airflow, 2)
    
    targetTbl.Cell(9, 2).Shape.TextFrame.TextRange.Text = CStr(calcH)
    targetTbl.Cell(5, 2).Shape.TextFrame.TextRange.Text = Format(vol, "0.##")
    targetTbl.Cell(4, 2).Shape.TextFrame.TextRange.Text = Format(qty, "0.##")
    AutoFitTableColumnsAndRows targetTbl, 440#
    MsgBox U("\u5DF2\u5B8C\u6210\u9009\u4E2D FFU \u6362\u6C14\u578B\u8868\u683C\u91CD\u7B97\uFF08\u8BA1\u7B97\u9AD8\u5EA6 / \u8BBE\u5907\u4F53\u79EF / FFU\u6570\u91CF\uFF09\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Function InsertFFUMode1RefNote(ByRef sld As Slide, ByVal leftPos As Single) As Shape
    Dim noteBox As Shape
    Dim sw As Single
    sw = ActivePresentation.PageSetup.SlideWidth
    Set noteBox = sld.Shapes.AddShape(msoShapeRoundedRectangle, leftPos, 100, sw - leftPos - 30, 250)
    With noteBox
        .Name = "DFM_FFU_Mode1_Note_" & NextSeq()
        .Adjustments(1) = 0.06
        .Fill.Visible = msoTrue
        .Fill.Solid
        .Fill.ForeColor.RGB = C_SLATE_BG
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = C_BORDER_LT
        .Line.Weight = 0.75
        .TextFrame.WordWrap = msoTrue
        .TextFrame.VerticalAnchor = msoAnchorTop
        .TextFrame.MarginLeft = 14
        .TextFrame.MarginRight = 14
        .TextFrame.MarginTop = 12
        .TextFrame.MarginBottom = 12
        .TextFrame.AutoSize = IIf(gAutoFitStopped, ppAutoSizeNone, ppAutoSizeShapeToFitText)
        With .TextFrame.TextRange
            .Text = U("1\u3001n_FFU = (V * \u03B1) / S") & vbCrLf & _
                    U("   n_FFU\uFF1AFFU \u4F7F\u7528\u6570\u91CF\uFF08\u4E2A\uFF09") & vbCrLf & _
                    U("   V\uFF1A\u8BBE\u5907\u4F53\u79EF\uFF08m") & ChrW(179) & U("\uFF09= \u957F \u00D7 \u5BBD \u00D7 \u8BA1\u7B97\u9AD8\u5EA6 / 10^9") & vbCrLf & _
                    U("   \u03B1\uFF1AFFU \u6362\u6C14\u6B21\u6570\uFF08\u6B21/\u5C0F\u65F6\uFF09") & vbCrLf & _
                    U("   S\uFF1AFFU \u989D\u5B9A\u98CE\u91CF\uFF08m") & ChrW(179) & U("/h\uFF09\u2014 750~1200\u3001750~1500\uFF08\u901A\u5E38\u53D6 750\uFF09") & vbCrLf & vbCrLf & _
                    U("\u6D01\u51C0\u5EA6\u6362\u6C14\u6B21\u6570\u53C2\u8003\uFF1A") & vbCrLf & _
                    U("- ISO5 \u767E\u7EA7\u51C0\u5316\uFF1A\u6362\u6C14\u6B21\u6570 >= 200\uFF08\u4E00\u822C\u9009 230\uFF09") & vbCrLf & _
                    U("- ISO5 \u5343\u7EA7\u51C0\u5316\uFF1A\u6362\u6C14\u6B21\u6570 50~100\uFF08\u4E00\u822C\u9009 70\uFF09") & vbCrLf & _
                    U("- ISO5 \u4E07\u7EA7\u51C0\u5316\uFF1A\u6362\u6C14\u6B21\u6570 25~30") & vbCrLf & _
                    U("- ISO5 \u5341\u4E07\u7EA7\u51C0\u5316\uFF1A\u6362\u6C14\u6B21\u6570 15~20") & vbCrLf & _
                    U("- ISO5 \u767E\u4E07\u7EA7\u51C0\u5316\uFF1A\u6362\u6C14\u6B21\u6570 12~15")
            .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN
            .Font.Size = 10
            .Font.Color.RGB = C_TEXT_MUTED
            .Paragraphs(1).Font.Bold = msoTrue
            .Paragraphs(1).Font.Color.RGB = C_TECH_BLUE
            .Paragraphs(2).Font.Color.RGB = C_TEXT_MAIN
            .Paragraphs(3).Font.Color.RGB = C_TEXT_MAIN
            .Paragraphs(4).Font.Color.RGB = C_TEXT_MAIN
            .Paragraphs(5).Font.Color.RGB = C_TEXT_MAIN
            .Paragraphs(7).Font.Bold = msoTrue
            .Paragraphs(7).Font.Color.RGB = C_NAVY
        End With
    End With
    ApplyAppleCardShadow noteBox
    Set InsertFFUMode1RefNote = noteBox
End Function

Public Sub DFM_RecalcFFUCoverage()
    Dim sld As Slide
    Dim targetTbl As Table
    Dim r As Long, cnt As Long
    Dim dimTxt As String, ffuTxt As String
    Dim dimNum As Double, ffuNum As Double, pct As Double
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    Set targetTbl = ResolveTargetTable(sld, U("\u8986\u76D6\u7387"), 2, 4, cnt)
    If targetTbl Is Nothing Then
        If cnt > 1 Then
            MsgBox U("\u5F53\u524D\u9875\u5B58\u5728 ") & cnt & U(" \u5F20 FFU \u9762\u79EF\u516C\u5F0F\u8868\uFF0C\u8BF7\u5148\u9009\u4E2D\u8981\u91CD\u7B97\u7684\u76EE\u6807\u8868\u683C\uFF08\u6216\u5C06\u5149\u6807\u7F6E\u4E8E\u8868\u683C\u5185\uFF09\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Else
            MsgBox U("\u5F53\u524D\u9875\u672A\u68C0\u6D4B\u5230 FFU \u9762\u79EF\u8986\u76D6\u7387\u8868\u683C\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        End If
        Exit Sub
    End If
    
    For r = 2 To targetTbl.Rows.Count
        dimTxt = Trim(targetTbl.Cell(r, 2).Shape.TextFrame.TextRange.Text)
        ffuTxt = Trim(targetTbl.Cell(r, 3).Shape.TextFrame.TextRange.Text)
        dimNum = MultiplyStarExpr(dimTxt)
        ffuNum = MultiplyStarExpr(ffuTxt)
        If dimNum > 0 And ffuNum > 0 Then
            pct = (ffuNum / dimNum) * 100#
            targetTbl.Cell(r, 4).Shape.TextFrame.TextRange.Text = "=(" & Replace(ffuTxt, U("\u00D7"), "*") & ")/(" & Replace(dimTxt, U("\u00D7"), "*") & U(") \u2248 ") & Format(pct, "0.00") & "%"
        End If
    Next r
    FormatStandardTable targetTbl
    AutoFitTableColumnsAndRows targetTbl, ActivePresentation.PageSetup.SlideWidth - 60#
    MsgBox U("\u5DF2\u5B8C\u6210\u9009\u4E2D FFU \u9762\u79EF\u8986\u76D6\u7387\u516C\u5F0F\u8868\u91CD\u7B97\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Function MultiplyStarExpr(ByVal expr As String) As Double
    Dim parts As Variant, p As Variant
    Dim prod As Double
    Dim s As String
    s = Replace(Replace(Replace(expr, U("\u00D7"), "*"), "X", "*"), "x", "*")
    parts = Split(s, "*")
    prod = 1#
    For Each p In parts
        If Val(Trim(p)) > 0 Then prod = prod * Val(Trim(p))
    Next p
    If UBound(parts) < 1 Then prod = 0#
    MultiplyStarExpr = prod
End Function

Public Sub DFM_InsertChangeoverTable()
    Dim sld As Slide
    Dim tblShape As Shape
    Dim tbl As Table
    Dim headers As Variant, rowsData As Variant
    Dim r As Long, c As Long
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    ' 10 6 123~910
    Set tblShape = sld.Shapes.AddTable(10, 6, 30, 96, 470, 290)
    tblShape.Name = "DFM_ChangeoverTable_" & NextSeq()
    Set tbl = tblShape.Table
    
    tbl.Cell(1, 1).Merge tbl.Cell(1, 6)
    tbl.Cell(1, 1).Shape.TextFrame.TextRange.Text = U("\u65B0\u578B\u53F7\u4EA7\u54C1\u767B\u5165\u65F6\u95F4")
    
    headers = Array(U("\u5DE5\u5E8F"), U("\u52A8\u4F5C\u5E8F\u5217"), U("\u6240\u9700\u4EBA\u6570"), U("\u6240\u9700\u65F6\u95F4"), U("\u7C7B\u522B"), U("\u8F85\u52A9\u5DE5\u5177"))
    For c = 1 To 6
        tbl.Cell(2, c).Shape.TextFrame.TextRange.Text = headers(c - 1)
    Next c
    
    rowsData = Array( _
        Array("1", U("\u8BBE\u5907\u505C\u6B62\u8FD0\u884C\uFF0C\u4EBA\u5458\u6253\u5F00\u7EF4\u4FEE\u95E8\u8FDB\u5165"), "1", "5", U("\u5176\u5B83"), ""), _
        Array("2", U("PLC\u8C03\u6574\u70B9\u4F4D"), "1", "40", U("\u7535\u63A7"), ""), _
        Array("3", U("\u89C6\u89C9\u6A21\u7248\u5EFA\u7ACB,\u786E\u8BA4\u7B49"), "1", "20", U("\u89C6\u89C9\u5BF9\u4F4D"), ""), _
        Array("4", U("\u8C03\u6574\u5438\u76D8\u4F4D\u7F6E\u3001\u6C14\u901A\u56DE\u8DEF\u5F00\u5173\u7B49"), "1", "10", U("\u673A\u68B0"), U("\u516D\u89D2\u6273\u624B")), _
        Array("5", U("Tray\u95F4\u8DDD\u8C03\u6574"), "1", "10", U("\u673A\u68B0"), ""), _
        Array("6", U("PLC\u4E0E\u89C6\u89C9\u914D\u65B9\u7ED1\u5B9A\u7B49"), "1", "10", U("\u7A0B\u5E8F"), ""), _
        Array("7", U("\u5168\u6D41\u7A0B\u8FD0\u884C\u8C03\u8BD5"), "1", "20", U("\u5176\u5B83"), "") _
    )
    
    For r = 0 To 6
        For c = 1 To 6
            tbl.Cell(r + 3, c).Shape.TextFrame.TextRange.Text = rowsData(r)(c - 1)
        Next c
    Next r
    
    tbl.Cell(10, 1).Shape.TextFrame.TextRange.Text = U("\u5408\u8BA1")
    tbl.Cell(10, 4).Shape.TextFrame.TextRange.Text = "115"
    
    FormatChangeoverTableStyle tbl
    tblShape.Select
    DFM_RecalcChangeoverAndPie
End Sub

Public Sub DFM_InsertChangeoverRow()
    Dim sld As Slide
    Dim tblShape As Shape, grpObj As Shape
    Dim tbl As Table
    Dim sumRowIdx As Long, newRowIdx As Long, cnt As Long
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    If Not ResolveSelectedChangeover(sld, grpObj, tblShape, cnt) Then
        If cnt > 1 Then
            MsgBox U("\u5F53\u524D\u9875\u5B58\u5728 ") & cnt & U(" \u5F20\u6362\u578B\u65F6\u95F4\u8868\uFF0C\u8BF7\u5148\u9009\u4E2D\u8981\u63D2\u884C\u7684\u76EE\u6807\u8868\u683C\u6216\u7EC4\u5408\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Else
            MsgBox U("\u5F53\u524D\u9875\u672A\u627E\u5230\u300C\u65B0\u578B\u53F7\u4EA7\u54C1\u767B\u5165\u65F6\u95F4\u300D\u6362\u578B\u8868\u683C\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        End If
        Exit Sub
    End If
    
    If Not grpObj Is Nothing Then
        Dim i As Long
        Dim items As ShapeRange
        Set items = grpObj.Ungroup
        For i = 1 To items.Count
            If items(i).HasTable Then Set tblShape = items(i)
            If items(i).HasChart Then items(i).Delete
        Next i
    End If
    
    Set tbl = tblShape.Table
    sumRowIdx = tbl.Rows.Count
    tbl.Rows.Add sumRowIdx
    newRowIdx = sumRowIdx
    
    tbl.Cell(newRowIdx, 2).Shape.TextFrame.TextRange.Text = U("\u65B0\u589E\u6362\u578B\u5DE5\u5E8F")
    tbl.Cell(newRowIdx, 3).Shape.TextFrame.TextRange.Text = "1"
    tbl.Cell(newRowIdx, 4).Shape.TextFrame.TextRange.Text = "10"
    tbl.Cell(newRowIdx, 5).Shape.TextFrame.TextRange.Text = U("\u673A\u68B0")
    tbl.Cell(newRowIdx, 6).Shape.TextFrame.TextRange.Text = ""
    
    tblShape.Select
    DFM_RecalcChangeoverAndPie
End Sub

Public Sub DFM_RecalcChangeoverAndPie()
    Dim sld As Slide
    Dim tblShape As Shape, grpShape As Shape, shp As Shape
    Dim tbl As Table
    Dim r As Long, sumRowIdx As Long, seqNo As Long, cnt As Long
    Dim totalTime As Double, rowTime As Double
    Dim catName As String, oldPieName As String
    Dim cats() As String
    Dim catSums() As Double
    Dim catCount As Long, k As Long, foundIdx As Long, i As Long
    Dim chtShp As Shape, cht As Chart, wb As Object, ws As Object
    Dim sw As Single, chartLeft As Single
    Dim ungrouped As ShapeRange
    
    On Error GoTo ErrHandler
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    If Not ResolveSelectedChangeover(sld, grpShape, tblShape, cnt) Then
        If cnt > 1 Then
            MsgBox U("\u5F53\u524D\u9875\u5B58\u5728 ") & cnt & U(" \u5F20\u6362\u578B\u65F6\u95F4\u8868\uFF0C\u8BF7\u5148\u9009\u4E2D\u8981\u91CD\u7B97\u7684\u76EE\u6807\u8868\u683C\uFF08\u5BF9\u5E94\u997C\u56FE\u5C06\u72EC\u7ACB\u5237\u65B0\uFF09\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Else
            MsgBox U("\u5F53\u524D\u9875\u672A\u627E\u5230\u300C\u65B0\u578B\u53F7\u4EA7\u54C1\u767B\u5165\u65F6\u95F4\u300D\u6362\u578B\u8868\u683C\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        End If
        Exit Sub
    End If
    
    ' ---
    If Not grpShape Is Nothing Then
        On Error Resume Next
        Set ungrouped = grpShape.Ungroup
        If Err.Number = 0 Then
            For i = ungrouped.Count To 1 Step -1
                If ungrouped(i).HasTable Then Set tblShape = ungrouped(i)
                If ungrouped(i).HasChart Then ungrouped(i).Delete
            Next i
        End If
        On Error GoTo ErrHandler
    End If
    
    ' Shape.Tags PowerPoint ""
    On Error Resume Next
    oldPieName = tblShape.Tags("DFM_PIE_NAME")
    If oldPieName <> "" Then
        sld.Shapes(oldPieName).Delete
    Else
        For i = sld.Shapes.Count To 1 Step -1
            Set shp = sld.Shapes(i)
            If shp.HasChart And Left(shp.Name, 17) = "DFM_ChangeoverPie" Then
                If Abs(shp.Top - tblShape.Top) < 80# And shp.Left >= tblShape.Left + tblShape.Width - 30# Then
                    shp.Delete
                End If
            End If
        Next i
    End If
    On Error GoTo ErrHandler
    
    Set tbl = tblShape.Table
    sumRowIdx = tbl.Rows.Count
    seqNo = 0
    totalTime = 0
    catCount = 0
    
    For r = 3 To sumRowIdx - 1
        seqNo = seqNo + 1
        tbl.Cell(r, 1).Shape.TextFrame.TextRange.Text = CStr(seqNo)
        rowTime = Val(Trim(tbl.Cell(r, 4).Shape.TextFrame.TextRange.Text))
        totalTime = totalTime + rowTime
        
        catName = Trim(Replace(Replace(tbl.Cell(r, 5).Shape.TextFrame.TextRange.Text, vbCr, ""), vbLf, ""))
        If catName = "" Then catName = U("\u5176\u5B83")
        
        foundIdx = 0
        For k = 1 To catCount
            If cats(k) = catName Then foundIdx = k: Exit For
        Next k
        If foundIdx = 0 Then
            catCount = catCount + 1
            ReDim Preserve cats(1 To catCount)
            ReDim Preserve catSums(1 To catCount)
            cats(catCount) = catName
            catSums(catCount) = rowTime
        Else
            catSums(foundIdx) = catSums(foundIdx) + rowTime
        End If
    Next r
    
    tbl.Cell(sumRowIdx, 1).Shape.TextFrame.TextRange.Text = U("\u5408\u8BA1")
    tbl.Cell(sumRowIdx, 4).Shape.TextFrame.TextRange.Text = Format(totalTime, "0.##")
    FormatChangeoverTableStyle tbl
    AutoFitTableColumnsAndRows tbl, 520#
    
    If catCount > 0 Then
        sw = ActivePresentation.PageSetup.SlideWidth
        chartLeft = tblShape.Left + tblShape.Width + 14#
        If chartLeft > sw - 260# Then chartLeft = sw - 260#
        ' AddChart(5=xlPie) Office 2010/2016/2021 WPS
        Set chtShp = sld.Shapes.AddChart(5, chartLeft, tblShape.Top, sw - chartLeft - 30#, tblShape.Height)
        chtShp.Name = "DFM_ChangeoverPie_" & NextSeq()
        Set cht = chtShp.Chart
        On Error Resume Next
        cht.ChartData.Activate
        Set wb = cht.ChartData.Workbook
        Set ws = wb.Worksheets(1)
        ws.Cells.Clear
        ws.Range("A1").Value = U("\u7C7B\u522B")
        ws.Range("B1").Value = U("\u6240\u9700\u65F6\u95F4")
        For k = 1 To catCount
            ws.Cells(k + 1, 1).Value = cats(k)
            ws.Cells(k + 1, 2).Value = catSums(k)
        Next k
        cht.SetSourceData Source:="='" & ws.Name & "'!$A$1:$B$" & (catCount + 1)
        wb.Close False
        On Error GoTo ErrHandler
        
        cht.HasTitle = True
        cht.ChartTitle.Text = U("\u6362\u578B\u65F6\u95F4\u7C7B\u522B\u5360\u6BD4 (\u5408\u8BA1: ") & Format(totalTime, "0.##") & " min)"
        cht.ChartTitle.Font.Name = FONT_CN
        cht.ChartTitle.Font.Size = 12
        cht.ChartTitle.Font.Bold = True
        
        cht.HasLegend = True
        cht.Legend.Position = -4107
        On Error Resume Next
        cht.ChartArea.Format.Line.Visible = msoFalse
        cht.PlotArea.Format.Line.Visible = msoFalse
        cht.ChartTitle.Font.Color.RGB = C_NAVY
        cht.Legend.Font.Color.RGB = C_TEXT_MUTED
        Dim pIdx As Long, applePal As Variant
        applePal = Array(RGB(0, 113, 227), RGB(52, 199, 89), RGB(255, 149, 0), RGB(88, 86, 214), RGB(255, 59, 48), RGB(134, 134, 139))
        For pIdx = 1 To cht.SeriesCollection(1).Points.Count
            cht.SeriesCollection(1).Points(pIdx).Format.Fill.ForeColor.RGB = CLng(applePal((pIdx - 1) Mod 6))
        Next pIdx
        On Error GoTo 0
        cht.Legend.Font.Name = FONT_CN
        cht.Legend.Font.Size = 9
        
        cht.SeriesCollection(1).HasDataLabels = True
        With cht.SeriesCollection(1).DataLabels
            .ShowCategoryName = True
            .ShowValue = True
            .ShowPercentage = True
            .Separator = " "
            .Font.Name = FONT_CN
            .Font.Size = 9
        End With
        
        ' Tags GroupPowerPoint
        On Error Resume Next
        tblShape.Tags.Add "DFM_PIE_NAME", chtShp.Name
        chtShp.Tags.Add "DFM_TBL_NAME", tblShape.Name
        tblShape.Select
        On Error GoTo ErrHandler
    End If
    Exit Sub
ErrHandler:
    MsgBox U("\u6362\u578B\u8868\u91CD\u7B97\u6216\u997C\u56FE\u751F\u6210\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Function ResolveSelectedChangeover(ByRef sld As Slide, ByRef outGrp As Shape, ByRef outTblShp As Shape, ByRef outCount As Long) As Boolean
    Dim sel As Selection
    Dim shp As Shape, item As Shape
    Dim i As Long
    Dim lastGrp As Shape, lastTbl As Shape
    
    Set outGrp = Nothing: Set outTblShp = Nothing: outCount = 0
    On Error Resume Next
    Set sel = ActiveWindow.Selection
    If sel.Type = ppSelectionShapes Or sel.Type = ppSelectionText Then
        If sel.ShapeRange.Count >= 1 Then
            Set shp = sel.ShapeRange(1)
            If shp.Type = msoGroup Then
                For i = 1 To shp.GroupItems.Count
                    If IsChangeoverTableShape(shp.GroupItems(i)) Then
                        Set outGrp = shp
                        Set outTblShp = shp.GroupItems(i)
                        ResolveSelectedChangeover = True
                        Exit Function
                    End If
                Next i
            ElseIf IsChangeoverTableShape(shp) Then
                Set outTblShp = shp
                ResolveSelectedChangeover = True
                Exit Function
            End If
        End If
    End If
    
    ' ---
    For Each shp In sld.Shapes
        If shp.Type = msoGroup Then
            For i = 1 To shp.GroupItems.Count
                If IsChangeoverTableShape(shp.GroupItems(i)) Then
                    outCount = outCount + 1
                    Set lastGrp = shp: Set lastTbl = shp.GroupItems(i)
                    Exit For
                End If
            Next i
        ElseIf IsChangeoverTableShape(shp) Then
            outCount = outCount + 1
            Set lastGrp = Nothing: Set lastTbl = shp
        End If
    Next shp
    
    If outCount = 1 Then
        Set outGrp = lastGrp: Set outTblShp = lastTbl
        ResolveSelectedChangeover = True
    End If
End Function

Private Function IsChangeoverTableShape(ByRef shp As Shape) As Boolean
    On Error Resume Next
    If shp.HasTable Then
        If shp.Table.Rows.Count >= 4 And shp.Table.Columns.Count >= 5 Then
            If InStr(shp.Table.Cell(1, 1).Shape.TextFrame.TextRange.Text, U("\u767B\u5165\u65F6\u95F4")) > 0 Or _
               InStr(shp.Table.Cell(2, 1).Shape.TextFrame.TextRange.Text, U("\u5DE5\u5E8F")) > 0 Then
                IsChangeoverTableShape = True
            End If
        End If
    End If
End Function

Private Sub FormatChangeoverTableStyle(ByRef tbl As Table)
    Dim r As Long, c As Long
    Dim sumIdx As Long
    sumIdx = tbl.Rows.Count
    For r = 1 To sumIdx
        For c = 1 To tbl.Columns.Count
            On Error Resume Next
            With tbl.Cell(r, c).Shape
                .TextFrame.VerticalAnchor = msoAnchorMiddle
                .TextFrame.WordWrap = msoTrue
                .TextFrame.AutoSize = IIf(gAutoFitStopped, ppAutoSizeNone, ppAutoSizeShapeToFitText)
                .TextFrame.MarginLeft = 8: .TextFrame.MarginRight = 8
                .TextFrame.MarginTop = 4: .TextFrame.MarginBottom = 4
                With .TextFrame.TextRange
                    .ParagraphFormat.Alignment = ppAlignCenter
                    .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN
                    If r = 1 Then
                        .Font.Size = 14: .Font.Bold = msoTrue: .Font.Color.RGB = C_HDR_NAVY_TXT
                    ElseIf r = 2 Then
                        .Font.Size = 12.5: .Font.Bold = msoTrue: .Font.Color.RGB = C_HDR_NAVY_TXT
                    ElseIf r = sumIdx Then
                        .Font.Size = 11.5: .Font.Bold = msoTrue: .Font.Color.RGB = C_HDR_NAVY_TXT
                    Else
                        .Font.Size = 11.5: .Font.Bold = msoFalse: .Font.Color.RGB = C_TEXT_MAIN
                    End If
                End With
                If r = 1 Then
                    .Fill.Visible = msoFalse
                Else
                    .Fill.Visible = msoTrue
                    .Fill.Solid
                    If r = 2 Then
                        .Fill.ForeColor.RGB = C_HDR_BLUE_BG
                    ElseIf r = sumIdx Then
                        .Fill.ForeColor.RGB = C_ICE_BLUE
                    ElseIf r Mod 2 = 1 Then
                        .Fill.ForeColor.RGB = C_ZEBRA_ALT
                    Else
                        .Fill.ForeColor.RGB = RGB(255, 255, 255)
                    End If
                End If
            End With
            On Error GoTo 0
        Next c
    Next r
    ApplyAppleTableBorders tbl, True
End Sub


Public Sub DFM_InsertUTTable()
    Dim sld As Slide
    Dim tblShape As Shape
    Dim tbl As Table
    Dim headers As Variant, rowsData As Variant
    Dim r As Long, c As Long
    Dim sw As Single
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    sw = ActivePresentation.PageSetup.SlideWidth
    
    Set tblShape = sld.Shapes.AddTable(6, 11, 30, 100, sw - 60, 230)
    tblShape.Name = "DFM_UTTable_" & NextSeq()
    Set tbl = tblShape.Table
    
    ' 1 UT
    tbl.Cell(1, 1).Merge tbl.Cell(1, 11)
    tbl.Cell(1, 1).Shape.TextFrame.TextRange.Text = U("UT\u4FE1\u606F")
    
    ' 2
    headers = Array(U("\u4ECB\u8D28\u7C7B\u578B"), U("\u4ECB\u8D28\u540D\u79F0"), U("\u7535\u538B\u76F8\u5E8F"), U("\u9891\u7387"), U("\u7535\u6D41"), U("\u6D41\u91CF"), U("\u70B9\u4F4D\u6570"), U("\u7BA1\u5F84"), U("\u8FDE\u63A5\u65B9\u5F0F"), U("\u538B\u529B"), U("\u7528\u9014"))
    For c = 1 To 11
        tbl.Cell(2, c).Shape.TextFrame.TextRange.Text = headers(c - 1)
    Next c
    
    ' 3~6
    rowsData = Array( _
        Array("Electrical", "Normal", "208V", "50/60HZ", "160A", "", "1", "", "", "", U("\u8BBE\u5907\u5E38\u89C4\u4F7F\u7528")), _
        Array("Electrical", "UPS", "208V", "50/60HZ", "40A", "", "1", "", "", "", U("\u8BBE\u5907\u5E38\u89C4\u4F7F\u7528")), _
        Array("Vacuum", "PV", "", "", "", "", "6", U("\u03C612"), U("\u03C612\u5FEB\u63D2\u5934"), "-70Kpa", U("\u8BBE\u5907\u5E38\u89C4\u4F7F\u7528")), _
        Array("Air", "CDA", "", "", "", "", "4", U("\u03C612"), U("\u03C612\u5FEB\u63D2\u5934"), "0.5~0.7Mpa", U("\u8BBE\u5907\u5E38\u89C4\u4F7F\u7528")) _
    )
    
    For r = 0 To 3
        For c = 1 To 11
            tbl.Cell(r + 3, c).Shape.TextFrame.TextRange.Text = rowsData(r)(c - 1)
        Next c
    Next r
    
    FormatUTTableStyle tbl
    AutoFitTableColumnsAndRows tbl, sw - 60#
    ' (Top 58 .. sh-30)
    Dim sh As Single, bodyMidY As Single
    sh = ActivePresentation.PageSetup.SlideHeight
    tblShape.Left = 30#
    tblShape.Width = sw - 60#
    bodyMidY = 58# + (sh - 30# - 58#) / 2#
    tblShape.Top = bodyMidY - tblShape.Height / 2#
    If tblShape.Top < 58# Then tblShape.Top = 58#
    tblShape.Select
End Sub

Private Sub FormatUTTableStyle(ByRef tbl As Table)
    Dim r As Long, c As Long
    On Error Resume Next
    tbl.ApplyStyle "{2D5ABB26-0587-4C30-8999-92F81FD0307C}", True
    On Error GoTo 0
    For r = 1 To tbl.Rows.Count
        For c = 1 To tbl.Columns.Count
            On Error Resume Next
            With tbl.Cell(r, c).Shape
                .TextFrame.VerticalAnchor = msoAnchorMiddle
                .TextFrame.WordWrap = msoTrue
                .TextFrame.AutoSize = IIf(gAutoFitStopped, ppAutoSizeNone, ppAutoSizeShapeToFitText)
                .TextFrame.MarginLeft = 7: .TextFrame.MarginRight = 7
                .TextFrame.MarginTop = 4: .TextFrame.MarginBottom = 4
                With .TextFrame.TextRange
                    .ParagraphFormat.Alignment = ppAlignCenter
                    .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN
                    If r = 1 Then
                        .Font.Size = 14: .Font.Bold = msoTrue: .Font.Color.RGB = C_HDR_NAVY_TXT
                    ElseIf r = 2 Then
                        .Font.Size = 12.5: .Font.Bold = msoTrue: .Font.Color.RGB = C_HDR_NAVY_TXT
                    Else
                        .Font.Size = 11.5: .Font.Bold = msoFalse: .Font.Color.RGB = C_TEXT_MAIN
                    End If
                End With
                If r = 1 Then
                    .Fill.Visible = msoFalse
                Else
                    .Fill.Visible = msoTrue
                    .Fill.Solid
                    If r = 2 Then
                        .Fill.ForeColor.RGB = C_HDR_BLUE_BG
                    ElseIf r Mod 2 = 1 Then
                        .Fill.ForeColor.RGB = C_ZEBRA_ALT
                    Else
                        .Fill.ForeColor.RGB = RGB(255, 255, 255)
                    End If
                End If
            End With
            With tbl.Cell(r, c)
            End With
            On Error GoTo 0
        Next c
    Next r
    ApplyAppleTableBorders tbl, True
End Sub

Private Sub AutoFitTableColumnsAndRows(ByRef tbl As Table, Optional ByVal maxTotalW As Single = 880#)
    Dim r As Long, c As Long, cols As Long, rows As Long
    Dim maxLineW As Single, curW As Single, totalW As Single, scaleRatio As Single
    Dim txt As String, linesArr As Variant, ln As Variant
    Dim fSz As Single, charW As Single, i As Long, chCode As Long
    
    On Error Resume Next
    cols = tbl.Columns.Count
    rows = tbl.Rows.Count
    If cols = 0 Or rows = 0 Then Exit Sub
    
    totalW = 0
    For c = 1 To cols
        maxLineW = 36#
        For r = 1 To rows
            ' UT /
            If Not (r = 1 And cols >= 6 And c > 1) Then
                If Not (r = 1 And cols >= 6 And (InStr(tbl.Cell(1, 1).Shape.TextFrame.TextRange.Text, "UT") > 0 Or InStr(tbl.Cell(1, 1).Shape.TextFrame.TextRange.Text, U("\u767B\u5165\u65F6\u95F4")) > 0)) Then
                    txt = tbl.Cell(r, c).Shape.TextFrame.TextRange.Text
                    fSz = tbl.Cell(r, c).Shape.TextFrame.TextRange.Font.Size
                    If fSz <= 0 Then fSz = 12#
                    linesArr = Split(Replace(txt, vbCr, vbLf), vbLf)
                    For Each ln In linesArr
                        curW = 0
                        For i = 1 To Len(ln)
                            chCode = AscW(Mid(ln, i, 1))
                            If chCode < 0 Or chCode > 255 Then
                                curW = curW + fSz * 1.08
                            Else
                                curW = curW + fSz * 0.62
                            End If
                        Next i
                        If curW + 14# > maxLineW Then maxLineW = curW + 14#
                    Next ln
                End If
            End If
        Next r
        If maxLineW > 280# Then maxLineW = 280#
        tbl.Columns(c).Width = maxLineW
        totalW = totalW + maxLineW
    Next c
    
    ' ---
    If totalW > maxTotalW And totalW > 0 Then
        scaleRatio = maxTotalW / totalW
        For c = 1 To cols
            tbl.Columns(c).Width = tbl.Columns(c).Width * scaleRatio
        Next c
    End If
    
    ' 1ptPowerPoint
    For r = 1 To rows
        tbl.Rows(r).Height = 1#
    Next r
End Sub

Private Sub FormatStandardTable(ByRef tbl As Table)
    Dim r As Long, c As Long
    On Error Resume Next
    tbl.ApplyStyle "{2D5ABB26-0587-4C30-8999-92F81FD0307C}", True
    On Error GoTo 0
    For r = 1 To tbl.Rows.Count
        For c = 1 To tbl.Columns.Count
            On Error Resume Next
            With tbl.Cell(r, c).Shape
                .TextFrame.VerticalAnchor = msoAnchorMiddle
                .TextFrame.WordWrap = msoTrue
                .TextFrame.AutoSize = IIf(gAutoFitStopped, ppAutoSizeNone, ppAutoSizeShapeToFitText)
                .TextFrame.MarginLeft = 8
                .TextFrame.MarginRight = 8
                .TextFrame.MarginTop = 4
                .TextFrame.MarginBottom = 4
                With .TextFrame.TextRange
                    .ParagraphFormat.Alignment = ppAlignCenter
                    .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN
                    If r = 1 Then
                        .Font.Size = 13
                        .Font.Bold = msoTrue
                        .Font.Color.RGB = C_HDR_NAVY_TXT
                    ElseIf c = 1 Then
                        .Font.Size = 11.5
                        .Font.Bold = msoTrue
                        .Font.Color.RGB = C_HDR_NAVY_TXT
                    Else
                        .Font.Size = 11.5
                        .Font.Bold = msoFalse
                        .Font.Color.RGB = C_TEXT_MAIN
                    End If
                End With
                .Fill.Visible = msoTrue
                .Fill.Solid
                If r = 1 Then
                    .Fill.ForeColor.RGB = C_HDR_BLUE_BG
                ElseIf r Mod 2 = 0 Then
                    .Fill.ForeColor.RGB = RGB(255, 255, 255)
                Else
                    .Fill.ForeColor.RGB = C_ZEBRA_ALT
                End If
            End With
            With tbl.Cell(r, c)
            End With
            On Error GoTo 0
        Next c
    Next r
    ApplyAppleTableBorders tbl
End Sub

' ============================================================================
' 10. ( / / )
' ============================================================================
Public Sub DFM_SyncSelectedOverviewToAllSlides()
    Dim sel As Selection
    Dim srcShp As Shape
    Dim curIdx As Long
    Dim sld As Slide
    Dim pasted As ShapeRange
    Dim cnt As Long
    
    Set sel = ActiveWindow.Selection
    If sel.Type <> ppSelectionShapes Or sel.ShapeRange.Count <> 1 Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u5F53\u524D\u9875\u9876\u90E8\u7684\u3010\u6574\u673A\u5E03\u5C40\u7F29\u7565\u56FE\u3011\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    Set srcShp = sel.ShapeRange(1)
    curIdx = ActiveWindow.View.Slide.SlideIndex
    srcShp.Copy
    
    For Each sld In ActivePresentation.Slides
        If sld.SlideIndex > curIdx Then
            Set pasted = sld.Shapes.Paste
            pasted(1).Name = "DFM_OverviewThumb_" & NextSeq()
            pasted(1).Left = srcShp.Left
            pasted(1).Top = srcShp.Top
            pasted(1).Width = srcShp.Width
            pasted(1).Height = srcShp.Height
            pasted(1).ZOrder msoSendToBack
            cnt = cnt + 1
        End If
    Next sld
    MsgBox U("\u5DF2\u5C06\u9876\u90E8\u6574\u673A\u5B9A\u4F4D\u56FE\u540C\u6B65\u81F3\u540E\u7EED ") & cnt & U(" \u9875\u76F8\u540C\u4F4D\u7F6E\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub DFM_UnsyncOverviewFromSlides()
    Dim sel As Selection
    Dim refShp As Shape
    Dim curIdx As Long, i As Long, cnt As Long
    Dim sld As Slide, shp As Shape
    Dim refL As Single, refT As Single, refW As Single, refH As Single
    
    Set sel = ActiveWindow.Selection
    If sel.Type <> ppSelectionShapes Or sel.ShapeRange.Count <> 1 Then
        MsgBox U("\u8BF7\u5148\u5728\u5F53\u524D\u9875\u9009\u4E2D\u5DF2\u6DFB\u52A0\u7684\u3010\u6574\u673A\u7F29\u7565\u56FE\u3011\uFF0C\u518D\u70B9\u51FB\u53D6\u6D88\u540C\u6B65\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    Set refShp = sel.ShapeRange(1)
    curIdx = ActiveWindow.View.Slide.SlideIndex
    refL = refShp.Left: refT = refShp.Top: refW = refShp.Width: refH = refShp.Height
    
    ' DFM_OverviewThumb_
    For Each sld In ActivePresentation.Slides
        If sld.SlideIndex <> curIdx Then
            For i = sld.Shapes.Count To 1 Step -1
                Set shp = sld.Shapes(i)
                If Left(shp.Name, 18) = "DFM_OverviewThumb_" Or _
                   (Abs(shp.Left - refL) <= 5# And Abs(shp.Top - refT) <= 5# And Abs(shp.Width - refW) <= 5# And Abs(shp.Height - refH) <= 5#) Then
                    shp.Delete
                    cnt = cnt + 1
                End If
            Next i
        End If
    Next sld
    MsgBox U("\u5DF2\u53D6\u6D88\u540C\u6B65\u5E76\u6E05\u9664\u5176\u4ED6\u9875\u9762\u5171 ") & cnt & U(" \u5F20\u6574\u673A\u7F29\u7565\u56FE\uFF08\u5DF2\u4FDD\u7559\u5F53\u524D\u9875\u9009\u4E2D\u56FE\uFF09\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub DFM_ApplyWatermarkAllSlides()
    Dim wmText As String
    Dim sld As Slide
    Dim shp As Shape
    Dim sw As Single, sh As Single
    Dim xPos As Variant, yPos As Variant
    Dim xi As Long, yi As Long, i As Long
    
    wmText = InputBox(U("\u8BF7\u8F93\u5165\u6C34\u5370\u6587\u672C\uFF08\u9ED8\u8BA4\uFF1AGACII-JZC\uFF09:"), U("\u5168\u7BC7\u6279\u91CF\u6C34\u5370"), "GACII-JZC")
    If Trim(wmText) = "" Then Exit Sub
    
    sw = ActivePresentation.PageSetup.SlideWidth
    sh = ActivePresentation.PageSetup.SlideHeight
    xPos = Array(sw * 0.2, sw * 0.72)
    yPos = Array(sh * 0.28, sh * 0.72)
    
    For Each sld In ActivePresentation.Slides
        For i = sld.Shapes.Count To 1 Step -1
            If Left(sld.Shapes(i).Name, 13) = "DFM_Watermark" Then sld.Shapes(i).Delete
        Next i
        For xi = 0 To 1
            For yi = 0 To 1
                Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, xPos(xi) - 90, yPos(yi) - 18, 180, 36)
                With shp
                    .Name = "DFM_Watermark_" & xi & "_" & yi
                    .Rotation = -28
                    With .TextFrame.TextRange
                        .Text = wmText
                        .ParagraphFormat.Alignment = ppAlignCenter
                        .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN
                        .Font.Size = 15
                        .Font.Color.RGB = RGB(236, 236, 240)
                    End With
                    .ZOrder msoSendToBack
                End With
            Next yi
        Next xi
    Next sld
    MsgBox U("\u5168\u7BC7\u6C34\u5370\u5DF2\u66F4\u65B0\u4E3A\uFF1A") & wmText, vbInformation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub DFM_RemoveWatermarkAllSlides()
    Dim sld As Slide
    Dim i As Long, cnt As Long
    For Each sld In ActivePresentation.Slides
        For i = sld.Shapes.Count To 1 Step -1
            If Left(sld.Shapes(i).Name, 13) = "DFM_Watermark" Then
                sld.Shapes(i).Delete
                cnt = cnt + 1
            End If
        Next i
    Next sld
    MsgBox U("\u5DF2\u6E05\u9664\u5168\u7BC7 ") & cnt & U(" \u4E2A\u6C34\u5370\u5BF9\u8C61\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Sub SendPageWatermarksToBack(ByRef sld As Slide)
    Dim shp As Shape
    On Error Resume Next
    For Each shp In sld.Shapes
        If Left(shp.Name, 13) = "DFM_Watermark" Then
            shp.ZOrder msoSendToBack
        End If
    Next shp
    On Error GoTo 0
End Sub

Public Sub DFM_SoftenMasterWatermarks()
    Dim dsn As Design
    Dim lay As CustomLayout
    Dim sld As Slide
    Dim shp As Shape
    Dim mCnt As Long, sCnt As Long
    Dim txt As String
    
    On Error Resume Next
    For Each dsn In ActivePresentation.Designs
        For Each shp In dsn.SlideMaster.Shapes
            If shp.HasTextFrame Then
                If shp.TextFrame.HasText Then
                    txt = UCase(Trim(shp.TextFrame.TextRange.Text))
                    If InStr(txt, "GACII") > 0 Or InStr(txt, "JZC") > 0 Then
                        shp.TextFrame.TextRange.Font.Color.RGB = RGB(238, 238, 242)
                        shp.ZOrder msoSendToBack
                        mCnt = mCnt + 1
                    End If
                End If
            End If
        Next shp
        For Each lay In dsn.SlideMaster.CustomLayouts
            For Each shp In lay.Shapes
                If shp.HasTextFrame Then
                    If shp.TextFrame.HasText Then
                        txt = UCase(Trim(shp.TextFrame.TextRange.Text))
                        If InStr(txt, "GACII") > 0 Or InStr(txt, "JZC") > 0 Then
                            shp.TextFrame.TextRange.Font.Color.RGB = RGB(238, 238, 242)
                            shp.ZOrder msoSendToBack
                            mCnt = mCnt + 1
                        End If
                    End If
                End If
            Next shp
        Next lay
    Next dsn
    
    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            If Left(shp.Name, 13) = "DFM_Watermark" Then
                If shp.HasTextFrame Then
                    shp.TextFrame.TextRange.Font.Color.RGB = RGB(236, 236, 240)
                End If
                shp.ZOrder msoSendToBack
                sCnt = sCnt + 1
            End If
        Next shp
    Next sld
    On Error GoTo 0
    
    MsgBox U("\u5DF2\u5B8C\u6210\u6C34\u5370\u67D4\u5316\u4E0E\u7F6E\u5E95\uFF1A\u6BCD\u7248/\u7248\u5F0F ") & mCnt & _
           U(" \u5904\uFF0C\u9875\u9762\u6C34\u5370 ") & sCnt & U(" \u5904\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub DFM_UnifyFontsAllSlides()
    Dim sld As Slide
    Dim shp As Shape
    
    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            ApplyFontRecursive shp
        Next shp
    Next sld
    MsgBox U("\u5DF2\u5C06\u5168\u6587\u4EF6\u5B57\u4F53\u7EDF\u4E00\u4E3A\uFF1A\u4E2D\u6587\u3010\u5FAE\u8F6F\u96C5\u9ED1\u3011 / \u82F1\u6587\u3010Arial\u3011\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
End Sub


' ============================================================================
' 10B. Quick Export Engine (v9.9 - Export PDF & Slides to PNG in Root Folder)
' ============================================================================
Private Function GetPresRootDirAndBase(ByRef outDir As String, ByRef outBase As String) As Boolean
    Dim pPath As String, pName As String, dotPos As Long
    pPath = Trim(ActivePresentation.Path)
    If pPath = "" Then
        MsgBox U("\u5F53\u524D PPT \u5C1A\u672A\u4FDD\u5B58\uFF0C\u8BF7\u5148\u4FDD\u5B58\u6587\u4EF6\u540E\u518D\u6267\u884C\u5FEB\u6377\u5BFC\u51FA\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        GetPresRootDirAndBase = False
        Exit Function
    End If
    If Right(pPath, 1) <> "\" And Right(pPath, 1) <> "/" Then pPath = pPath & "\"
    outDir = pPath
    pName = ActivePresentation.Name
    dotPos = InStrRev(pName, ".")
    If dotPos > 1 Then
        outBase = Left(pName, dotPos - 1)
    Else
        outBase = pName
    End If
    GetPresRootDirAndBase = True
End Function

Public Sub DFM_ExportToPDF()
    Dim rootDir As String, baseName As String, pdfPath As String
    On Error GoTo ErrHandler
    If Not GetPresRootDirAndBase(rootDir, baseName) Then Exit Sub
    pdfPath = rootDir & baseName & ".pdf"
    
    On Error Resume Next
    ActivePresentation.ExportAsFixedFormat _
        Path:=pdfPath, _
        FixedFormatType:=ppFixedFormatTypePDF, _
        Intent:=ppFixedFormatIntentScreen, _
        FrameSlides:=msoFalse, _
        HandoutOrder:=ppPrintHandoutHorizontalFirst, _
        OutputType:=ppPrintOutputSlides, _
        PrintHiddenSlides:=msoFalse, _
        RangeType:=ppPrintAll, _
        IncludeDocProperties:=True, _
        KeepIRMSettings:=True, _
        DocStructureTags:=True, _
        BitmapMissingFonts:=True, _
        UseISO19005_1:=False
    If Err.Number <> 0 Then
        Err.Clear
        ActivePresentation.SaveAs pdfPath, ppSaveAsPDF
    End If
    If Err.Number <> 0 Then GoTo ErrHandler
    On Error GoTo 0
    
    MsgBox U("\u5DF2\u6210\u529F\u5BFC\u51FA PDF \u81F3\u5F53\u524D\u6587\u4EF6\u6839\u76EE\u5F55\uFF1A") & vbCrLf & pdfPath, vbInformation, U("DFM \u5DE5\u5177\u7BB1 - \u8F6CPDF")
    Exit Sub
ErrHandler:
    MsgBox U("\u5BFC\u51FA PDF \u5931\u8D25: ") & Err.Description, vbCritical, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Public Sub DFM_ExportSlidesToImages()
    Dim rootDir As String, baseName As String
    Dim fmtAns As String, fmt As String, ext As String
    Dim sld As Slide
    Dim sw As Single, sh As Single
    Dim pxW As Long, pxH As Long
    Dim imgPath As String, padFmt As String
    Dim cnt As Long
    
    On Error GoTo ErrHandler
    If Not GetPresRootDirAndBase(rootDir, baseName) Then Exit Sub
    
    fmtAns = InputBox( _
        U("\u5C06\u628A\u5F53\u524D PPT \u6BCF\u4E00\u9875\u5BFC\u51FA\u4E3A\u9AD8\u6E05\u56FE\u7247\u81F3\u6839\u76EE\u5F55\uFF08\u6309\u9875\u7801\u547D\u540D\uFF09\u3002") & vbCrLf & _
        U("\u8BF7\u786E\u8BA4\u56FE\u7247\u683C\u5F0F\uFF08\u9ED8\u8BA4 PNG\uFF0C\u4E5F\u53EF\u8F93\u5165 JPG\uFF09\uFF1A"), _
        U("DFM \u5DE5\u5177\u7BB1 - \u6BCF\u9875\u8F6C\u56FE\u7247"), "PNG")
    If Trim(fmtAns) = "" Then Exit Sub
    fmt = UCase(Trim(fmtAns))
    If fmt = "JPEG" Or fmt = "JPG" Then
        fmt = "JPG": ext = "jpg"
    Else
        fmt = "PNG": ext = "png"
    End If
    
    sw = ActivePresentation.PageSetup.SlideWidth
    sh = ActivePresentation.PageSetup.SlideHeight
    pxW = 1920
    pxH = CLng(1920# * sh / IIf(sw > 0#, sw, 1#))
    padFmt = IIf(ActivePresentation.Slides.Count >= 100, "000", "00")
    
    cnt = 0
    For Each sld In ActivePresentation.Slides
        imgPath = rootDir & baseName & "_P" & Format(sld.SlideIndex, padFmt) & "." & ext
        sld.Export imgPath, fmt, pxW, pxH
        cnt = cnt + 1
    Next sld
    
    MsgBox U("\u5DF2\u6210\u529F\u5BFC\u51FA ") & cnt & U(" \u5F20 ") & fmt & U(" \u9AD8\u6E05\u56FE\u7247\uFF08") & pxW & "x" & pxH & U("\uFF09\u81F3\u6839\u76EE\u5F55\uFF1A") & vbCrLf & _
           rootDir & vbCrLf & U("\u547D\u540D\u793A\u4F8B\uFF1A") & baseName & "_P" & Format(1, padFmt) & "." & ext, vbInformation, U("DFM \u5DE5\u5177\u7BB1 - \u6BCF\u9875\u8F6C\u56FE")
    Exit Sub
ErrHandler:
    MsgBox U("\u6BCF\u9875\u8F6C\u56FE\u7247\u5931\u8D25: ") & Err.Description, vbCritical, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Sub ApplyFontRecursive(ByRef shp As Shape)
    Dim r As Long, c As Long, i As Long
    On Error Resume Next
    If shp.Type = msoGroup Then
        For i = 1 To shp.GroupItems.Count
            ApplyFontRecursive shp.GroupItems(i)
        Next i
    End If
    If shp.HasTextFrame Then
        If shp.TextFrame.HasText Then
            shp.TextFrame.TextRange.Font.Name = FONT_EN
            shp.TextFrame.TextRange.Font.NameFarEast = FONT_CN
        End If
    End If
    If shp.HasTable Then
        For r = 1 To shp.Table.Rows.Count
            For c = 1 To shp.Table.Columns.Count
                shp.Table.Cell(r, c).Shape.TextFrame.TextRange.Font.Name = FONT_EN
                shp.Table.Cell(r, c).Shape.TextFrame.TextRange.Font.NameFarEast = FONT_CN
            Next c
        Next r
    End If
End Sub

' ============================================================================
' 11. ( .ppam )
' ============================================================================
Public Sub Auto_Open()
    On Error Resume Next
    DFM_BuildQuickToolbar
End Sub

Public Sub DFM_BuildQuickToolbar()
    Dim cb As CommandBar
    On Error Resume Next
    Application.CommandBars(U("DFM\u5FEB\u6377\u5DE5\u5177\u680F")).Delete
    On Error GoTo 0
    
    Set cb = Application.CommandBars.Add(Name:=U("DFM\u5FEB\u6377\u5DE5\u5177\u680F"), Position:=msoBarTop, Temporary:=True)
    cb.Visible = True
    
    ' --- 1. () ---
    AddBarBtn cb, U("\u52A0\u6846"), "DFM_FormatSelectedPictures", 215, True
    AddBarBtn cb, U("\u5168\u9875\u6846"), "DFM_FormatAllPicturesOnSlide", 682, False
    AddBarBtn cb, U("\u7B49\u5BBD"), "DFM_MatchPictureWidth", 668, False
    AddBarBtn cb, U("\u6279\u91CF\u5BFC\u56FE"), "DFM_BatchImportPicGrid", 554, False
    AddBarBtn cb, U("\u667A\u80FD\u6392\u56FE"), "DFM_SmartArrangePicGrid", 555, False
    AddBarBtn cb, U("\u9876\u5206\u5E03"), "DFM_AlignTopAndDistributeH", 666, False
    AddBarBtn cb, U("\u5DE6\u5206\u5E03"), "DFM_AlignLeftAndDistributeV", 664, False
    AddBarBtn cb, U("\u5782\u7FFB"), "DFM_FlipVertical", 197, True
    AddBarBtn cb, U("\u6C34\u7FFB"), "DFM_FlipHorizontal", 196, False
    AddBarBtn cb, U("\u5DE690\u00B0"), "DFM_RotateLeft90", 198, False
    AddBarBtn cb, U("\u53F390\u00B0"), "DFM_RotateRight90", 199, False
    
    ' --- 2. ---
    AddBarBtn cb, U("\u63D2\u65B0\u8282"), "DFM_InsertSectionSlideBetween", 18, True
    AddBarBtn cb, U("\u6807\u9898\u680F"), "DFM_InsertHeaderBar", 18, False
    AddBarBtn cb, U("\u5B50\u6807\u9898"), "DFM_InsertSubTitle", 18, False
    AddBarBtn cb, U("\u540C\u6B65\u6807\u9898"), "DFM_SyncTitlesAllSlides", 19, False
    AddBarBtn cb, U("\u5BF9\u6BD4\u5361"), "DFM_InsertCompareCards", 424, False
    AddBarBtn cb, U("\u5907\u6CE8\u680F"), "DFM_InsertRemarkBox", 141, False
    AddBarBtn cb, U("\u6C14\u6CE1+"), "DFM_InsertNextBubble", 11, True
    AddBarBtn cb, U("\u5207\u6C14\u6CE1"), "DFM_ToggleBubbleModeAndReset", 37, False
    AddBarBtn cb, U("\u6C14\u6CE1+"), "DFM_ScaleBubbleUp", 18, False
    AddBarBtn cb, U("\u6C14\u6CE1-"), "DFM_ScaleBubbleDown", 19, False
    AddBarBtn cb, U("\u5F15\u7EBF"), "DFM_AddPartCalloutLabel", 590, False
    AddBarBtn cb, U("\u5F15\u7EBF\u5BF9\u9F50"), "DFM_AlignCalloutLeaders", 666, False
    AddBarBtn cb, U("\u7EA2\u7BAD\u5934"), "DFM_InsertRedArrow", 133, False
    AddBarBtn cb, U("\u692D\u5706\u6846"), "DFM_AddDetailHighlightBox", 174, False
    AddBarBtn cb, U("\u77E9\u5F62\u6846"), "DFM_AddDetailRectBox", 174, False
    
    ' --- 3. ---
    AddBarBtn cb, U("\u5DE5\u827A\u6D41\u7A0B\u56FE"), "DFM_InsertProcessFlow", 159, True
    AddBarBtn cb, U("\u81EA\u52A8\u6392\u5217"), "DFM_SyncFlowBoxSizes", 668, False
    AddBarBtn cb, U("\u5149\u5B66\u65B9\u6848"), "DFM_InsertOpticalScheme", 422, False
    AddBarBtn cb, U("\u91CD\u7ED8\u5149\u5B66"), "DFM_RedrawOpticalScheme", 37, False
    AddBarBtn cb, U("FFU\u8BA1\u7B97"), "DFM_InsertFFUWizard", 556, False
    AddBarBtn cb, U("FFU\u91CD\u7B97"), "DFM_RecalcFFUAuto", 37, False
    AddBarBtn cb, U("\u6362\u578B\u8868"), "DFM_InsertChangeoverTable", 554, True
    AddBarBtn cb, U("\u6362\u578B\u997C\u56FE"), "DFM_RecalcChangeoverAndPie", 422, False
    AddBarBtn cb, U("UT\u8868"), "DFM_InsertUTTable", 554, False
    AddBarBtn cb, U("\u540C\u6B65\u56FE"), "DFM_SyncSelectedOverviewToAllSlides", 19, True
    AddBarBtn cb, U("\u53D6\u6D88\u540C\u6B65"), "DFM_UnsyncOverviewFromSlides", 47, False
    AddBarBtn cb, U("\u8FD4\u56DE\u94AE"), "DFM_AddReturnButtonAllSlides", 132, False
    AddBarBtn cb, U("\u6C34\u5370"), "DFM_ApplyWatermarkAllSlides", 292, False
    AddBarBtn cb, U("\u67D4\u5316\u6C34\u5370"), "DFM_SoftenMasterWatermarks", 292, False
    AddBarBtn cb, U("\u7EDF\u4E00\u5B57\u4F53"), "DFM_UnifyFontsAllSlides", 309, False
    AddBarBtn cb, U("\u7248\u672C\u5C65\u5386"), "DFM_ShowVersionHistory", 487, True
    AddBarBtn cb, U("\u57FA\u51C6\u7EBF"), "DFM_ToggleGuideLines", 460, True
    AddBarBtn cb, U("\u7EDF\u4E00\u57FA\u51C6"), "DFM_UnifyGuidesAllSlides", 461, False
    AddBarBtn cb, U("\u8D34\u5DE6\u7EBF"), "DFM_SnapToLeftGuide", 664, False
    AddBarBtn cb, U("\u94FA\u7248\u5FC3"), "DFM_FitToContentArea", 668, False
    AddBarBtn cb, U("\u7B49\u9AD8"), "DFM_MatchPictureHeight", 669, False
    AddBarBtn cb, U("\u5C3A\u5BF8\u8868"), "DFM_InsertDimSummaryTable", 554, False
    AddBarBtn cb, U("\u81EA\u9002\u5E94"), "DFM_ToggleAutoFitMode", 460, True
    AddBarBtn cb, U("\u8F6CPDF"), "DFM_ExportToPDF", 3, True
    AddBarBtn cb, U("\u6BCF\u9875\u8F6C\u56FE"), "DFM_ExportSlidesToImages", 682, False
End Sub

Public Sub DFM_RemoveQuickToolbar()
    On Error Resume Next
    Application.CommandBars(U("DFM\u5FEB\u6377\u5DE5\u5177\u680F")).Delete
End Sub

Private Sub AddBarBtn(ByRef cb As CommandBar, ByVal cap As String, ByVal macroName As String, ByVal faceId As Long, ByVal beginGrp As Boolean)
    Dim btn As CommandBarButton
    Set btn = cb.Controls.Add(Type:=msoControlButton, Temporary:=True)
    With btn
        .Caption = cap
        .TooltipText = cap & " (" & macroName & ")"
        .OnAction = macroName
        .FaceId = faceId
        .Style = msoButtonIconAndCaption
        .BeginGroup = beginGrp
    End With
End Sub

' ============================================================================
' 12. RibbonX ( customUI14.xml )
' ============================================================================
Public Sub Ribbon_FormatSelectedPictures(ByVal control As Object): DFM_FormatSelectedPictures: End Sub
Public Sub Ribbon_FormatAllPicturesOnSlide(ByVal control As Object): DFM_FormatAllPicturesOnSlide: End Sub
Public Sub Ribbon_MatchPictureWidth(ByVal control As Object): DFM_MatchPictureWidth: End Sub
Public Sub Ribbon_AlignPicturesGrid2Col(ByVal control As Object): DFM_AlignPicturesGrid2Col: End Sub
Public Sub Ribbon_AlignPicturesGrid3Col(ByVal control As Object): DFM_AlignPicturesGrid3Col: End Sub
Public Sub Ribbon_BatchImportPicGrid(ByVal control As Object): DFM_BatchImportPicGrid: End Sub
Public Sub Ribbon_SmartArrangePicGrid(ByVal control As Object): DFM_SmartArrangePicGrid: End Sub
Public Sub Ribbon_AlignTopAndDistributeH(ByVal control As Object): DFM_AlignTopAndDistributeH: End Sub
Public Sub Ribbon_AlignLeftAndDistributeV(ByVal control As Object): DFM_AlignLeftAndDistributeV: End Sub
Public Sub Ribbon_FlipVertical(ByVal control As Object): DFM_FlipVertical: End Sub
Public Sub Ribbon_FlipHorizontal(ByVal control As Object): DFM_FlipHorizontal: End Sub
Public Sub Ribbon_RotateLeft90(ByVal control As Object): DFM_RotateLeft90: End Sub
Public Sub Ribbon_RotateRight90(ByVal control As Object): DFM_RotateRight90: End Sub
Public Sub Ribbon_InsertHeaderBar(ByVal control As Object): DFM_InsertHeaderBar: End Sub
Public Sub Ribbon_InsertCompareCards(ByVal control As Object): DFM_InsertCompareCards: End Sub
Public Sub Ribbon_InsertNextBubble(ByVal control As Object): DFM_InsertNextBubble: End Sub
Public Sub Ribbon_ToggleBubbleModeAndReset(ByVal control As Object): DFM_ToggleBubbleModeAndReset: End Sub
Public Sub Ribbon_AddPartCalloutLabel(ByVal control As Object): DFM_AddPartCalloutLabel: End Sub
Public Sub Ribbon_AddDetailHighlightBox(ByVal control As Object): DFM_AddDetailHighlightBox: End Sub
Public Sub Ribbon_AddDetailRectBox(ByVal control As Object): DFM_AddDetailRectBox: End Sub
Public Sub Ribbon_InsertRedArrow(ByVal control As Object): DFM_InsertRedArrow: End Sub
Public Sub Ribbon_ScaleBubbleUp(ByVal control As Object): DFM_ScaleBubbleUp: End Sub
Public Sub Ribbon_ScaleBubbleDown(ByVal control As Object): DFM_ScaleBubbleDown: End Sub
Public Sub Ribbon_ShowVersionHistory(ByVal control As Object): DFM_ShowVersionHistory: End Sub
Public Sub Ribbon_InsertRemarkBox(ByVal control As Object): DFM_InsertRemarkBox: End Sub
Public Sub Ribbon_InsertProcessFlow(ByVal control As Object): DFM_InsertProcessFlow: End Sub
Public Sub Ribbon_InsertOpticalSpecTable(ByVal control As Object): DFM_InsertOpticalSpecTable: End Sub
Public Sub Ribbon_InsertOpticalScheme(ByVal control As Object): DFM_InsertOpticalScheme: End Sub
Public Sub Ribbon_RedrawOpticalScheme(ByVal control As Object): DFM_RedrawOpticalScheme: End Sub
Public Sub Ribbon_InsertFFUCoverageTable(ByVal control As Object): DFM_InsertFFUCoverageTable: End Sub
Public Sub Ribbon_InsertFFUMode1Table(ByVal control As Object): DFM_InsertFFUMode1Table: End Sub
Public Sub Ribbon_RecalcFFUMode1(ByVal control As Object): DFM_RecalcFFUMode1: End Sub
Public Sub Ribbon_RecalcFFUCoverage(ByVal control As Object): DFM_RecalcFFUCoverage: End Sub
Public Sub Ribbon_UnsyncOverviewFromSlides(ByVal control As Object): DFM_UnsyncOverviewFromSlides: End Sub
Public Sub Ribbon_InsertChangeoverTable(ByVal control As Object): DFM_InsertChangeoverTable: End Sub
Public Sub Ribbon_InsertChangeoverRow(ByVal control As Object): DFM_InsertChangeoverRow: End Sub
Public Sub Ribbon_RecalcChangeoverAndPie(ByVal control As Object): DFM_RecalcChangeoverAndPie: End Sub
Public Sub Ribbon_InsertUTTable(ByVal control As Object): DFM_InsertUTTable: End Sub
Public Sub Ribbon_SyncSelectedOverviewToAllSlides(ByVal control As Object): DFM_SyncSelectedOverviewToAllSlides: End Sub
Public Sub Ribbon_AddReturnButtonToSlide(ByVal control As Object): DFM_AddReturnButtonToSlide: End Sub
Public Sub Ribbon_AddReturnButtonAllSlides(ByVal control As Object): DFM_AddReturnButtonAllSlides: End Sub
Public Sub Ribbon_ApplyWatermarkAllSlides(ByVal control As Object): DFM_ApplyWatermarkAllSlides: End Sub
Public Sub Ribbon_RemoveWatermarkAllSlides(ByVal control As Object): DFM_RemoveWatermarkAllSlides: End Sub
Public Sub Ribbon_SoftenMasterWatermarks(ByVal control As Object): DFM_SoftenMasterWatermarks: End Sub
Public Sub Ribbon_UnifyFontsAllSlides(ByVal control As Object): DFM_UnifyFontsAllSlides: End Sub
Public Sub Ribbon_ToggleGuideLines(ByVal control As Object): DFM_ToggleGuideLines: End Sub
Public Sub Ribbon_UnifyGuidesAllSlides(ByVal control As Object): DFM_UnifyGuidesAllSlides: End Sub
Public Sub Ribbon_SnapToLeftGuide(ByVal control As Object): DFM_SnapToLeftGuide: End Sub
Public Sub Ribbon_FitToContentArea(ByVal control As Object): DFM_FitToContentArea: End Sub
Public Sub Ribbon_MatchPictureHeight(ByVal control As Object): DFM_MatchPictureHeight: End Sub
Public Sub Ribbon_InsertDimSummaryTable(ByVal control As Object): DFM_InsertDimSummaryTable: End Sub
Public Sub Ribbon_InsertSubTitle(ByVal control As Object): DFM_InsertSubTitle: End Sub
Public Sub Ribbon_InsertSectionSlideBetween(ByVal control As Object): DFM_InsertSectionSlideBetween: End Sub
Public Sub Ribbon_SyncTitlesAllSlides(ByVal control As Object): DFM_SyncTitlesAllSlides: End Sub
Public Sub Ribbon_AlignCalloutLeaders(ByVal control As Object): DFM_AlignCalloutLeaders: End Sub
Public Sub Ribbon_SyncFlowBoxSizes(ByVal control As Object): DFM_SyncFlowBoxSizes: End Sub
Public Sub Ribbon_ToggleAutoFitMode(ByVal control As Object): DFM_ToggleAutoFitMode: End Sub
Public Sub Ribbon_InsertFFUWizard(ByVal control As Object): DFM_InsertFFUWizard: End Sub
Public Sub Ribbon_RecalcFFUAuto(ByVal control As Object): DFM_RecalcFFUAuto: End Sub
Public Sub Ribbon_ExportToPDF(ByVal control As Object): DFM_ExportToPDF: End Sub
Public Sub Ribbon_ExportSlidesToImages(ByVal control As Object): DFM_ExportSlidesToImages: End Sub


' ============================================================================
' 13. 5 / / / /
' ============================================================================
Public Sub DFM_ToggleGuideLines()
    Dim isVis As Boolean, afterVis As Boolean
    Dim errCode As Long
    Dim msoName As String
    
    On Error Resume Next
    ' // ppViewNormal(9)
    If ActiveWindow.ViewType <> ppViewNormal And ActiveWindow.ViewType <> ppViewSlide Then
        ActiveWindow.ViewType = ppViewNormal
    End If
    
    If IsWPSEnv() Then
        ToggleVisualGuidesFallback
        Exit Sub
    End If
    
    Err.Clear
    msoName = "GuidesShow"
    isVis = Application.CommandBars.GetPressedMso(msoName)
    errCode = Err.Number
    If errCode <> 0 Then
        Err.Clear
        msoName = "ViewGuides"
        isVis = Application.CommandBars.GetPressedMso(msoName)
        errCode = Err.Number
    End If
    
    If errCode <> 0 Then
        ToggleVisualGuidesFallback
        Exit Sub
    End If
    
    If isVis Then
        Err.Clear
        Application.CommandBars.ExecuteMso msoName
        If Err.Number <> 0 Then
            ToggleVisualGuidesFallback
            Exit Sub
        End If
        MsgBox U("\u5DF2\u9690\u85CF\u9875\u9762\u5BF9\u9F50\u57FA\u51C6\u7EBF\uFF08\u60A8\u8C03\u6574\u7684\u57FA\u51C6\u7EBF\u4F4D\u7F6E\u5DF2\u4FDD\u7559\uFF09\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Else
        ' 2 <= 2 30pt / / 54pt
        If ActivePresentation.Guides.Count <= 2 Then
            ' 30pt 30pt 54pt
            ActivePresentation.Guides.Add ppVerticalGuide, 30#
            ActivePresentation.Guides.Add ppVerticalGuide, ActivePresentation.PageSetup.SlideWidth - 30#
            ActivePresentation.Guides.Add ppHorizontalGuide, 54#
        End If
        Err.Clear
        Application.CommandBars.ExecuteMso msoName
        afterVis = False
        afterVis = Application.CommandBars.GetPressedMso(msoName)
        If Err.Number <> 0 Or Not afterVis Then
            ' Office
            ToggleVisualGuidesFallback
            Exit Sub
        End If
        MsgBox U("\u5DF2\u5F00\u542F\u5E76\u663E\u793A\u9875\u9762\u5BF9\u9F50\u57FA\u51C6\u7EBF\uFF08\u5DE6 30pt / \u53F3\u8FB9\u8DDD / \u9876 54pt\uFF09\uFF0C\u53EF\u76F4\u63A5\u62D6\u52A8\u8C03\u6574\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    End If
End Sub

Public Sub DFM_UnifyGuidesAllSlides()
    Dim dsn As Design
    Dim lay As CustomLayout
    Dim i As Long, gCount As Long
    Dim orient() As Long
    Dim pos() As Single
    
    On Error Resume Next
    If IsWPSEnv() Then
        UnifyVisualGuidesFallback
        Exit Sub
    End If
    
    Err.Clear
    gCount = ActivePresentation.Guides.Count
    If Err.Number <> 0 Then
        UnifyVisualGuidesFallback
        Exit Sub
    End If
    
    If gCount = 0 Then
        ' 30pt 30pt 54pt
            ActivePresentation.Guides.Add ppVerticalGuide, 30#
        ActivePresentation.Guides.Add ppVerticalGuide, ActivePresentation.PageSetup.SlideWidth - 30#
        ActivePresentation.Guides.Add ppHorizontalGuide, 54#
        gCount = ActivePresentation.Guides.Count
    End If
    
    ReDim orient(1 To gCount)
    ReDim pos(1 To gCount)
    For i = 1 To gCount
        orient(i) = ActivePresentation.Guides(i).Orientation
        pos(i) = ActivePresentation.Guides(i).Position
    Next i
    
    For Each dsn In ActivePresentation.Designs
        For i = dsn.SlideMaster.Guides.Count To 1 Step -1
            dsn.SlideMaster.Guides(i).Delete
        Next i
        For Each lay In dsn.SlideMaster.CustomLayouts
            For i = lay.Guides.Count To 1 Step -1
                lay.Guides(i).Delete
            Next i
        Next lay
    Next dsn
    
    For i = ActivePresentation.Guides.Count To 1 Step -1
        ActivePresentation.Guides(i).Delete
    Next i
    For i = 1 To gCount
        ActivePresentation.Guides.Add orient(i), pos(i)
    Next i
    If Not Application.CommandBars.GetPressedMso("GuidesShow") Then
        Application.CommandBars.ExecuteMso "GuidesShow"
    End If
    
    MsgBox U("\u5DF2\u5C06\u5F53\u524D ") & gCount & U(" \u6761\u57FA\u51C6\u7EBF\u4F4D\u7F6E\u7EDF\u4E00\u5E94\u7528\u5230\u5168\u6587\u4EF6\u6240\u6709\u9875\u9762\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Function IsWPSEnv() As Boolean
    On Error Resume Next
    IsWPSEnv = (InStr(1, Application.Name, "WPS", vbTextCompare) > 0) Or (InStr(1, Application.Name, "Kingsoft", vbTextCompare) > 0)
End Function

Private Sub ToggleVisualGuidesFallback()
    Dim sld As Slide, shp As Shape
    Dim i As Long, found As Long
    Dim sw As Single, sh As Single
    
    sw = ActivePresentation.PageSetup.SlideWidth
    sh = ActivePresentation.PageSetup.SlideHeight
    found = 0
    For Each sld In ActivePresentation.Slides
        For i = sld.Shapes.Count To 1 Step -1
            If Left(sld.Shapes(i).Name, 16) = "DFM_VisualGuide_" Then
                sld.Shapes(i).Delete
                found = found + 1
            End If
        Next i
    Next sld
    
    If found > 0 Then
        MsgBox U("\u5DF2\u5173\u95ED WPS \u517C\u5BB9\u53EF\u89C6\u5316\u57FA\u51C6\u7EBF\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Else
        For Each sld In ActivePresentation.Slides
            AddVisualGuideLine sld, 30#, 0, 30#, sh, "L"
            AddVisualGuideLine sld, sw - 30#, 0, sw - 30#, sh, "R"
            AddVisualGuideLine sld, 0, 54#, sw, 54#, "T"
        Next sld
        MsgBox U("\u5DF2\u5728\u5168\u7BC7\u5F00\u542F WPS \u517C\u5BB9\u53EF\u89C6\u5316\u57FA\u51C6\u7EBF\uFF08\u7EA2\u8272\u865A\u7EBF\uFF1A\u5DE630pt/\u53F3\u8FB9\u8DDD/\u987654pt\uFF09\uFF0C\u62D6\u52A8\u8C03\u6574\u540E\u53EF\u70B9\u300C\u7EDF\u4E00\u57FA\u51C6\u7EBF\u300D\u540C\u6B65\u5168\u7BC7\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    End If
End Sub

Private Sub UnifyVisualGuidesFallback()
    Dim curSld As Slide, sld As Slide, shp As Shape
    Dim i As Long, gCnt As Long
    Dim x1() As Single, y1() As Single, x2() As Single, y2() As Single
    Dim sw As Single, sh As Single
    
    Set curSld = GetCurrentSlide()
    If curSld Is Nothing Then Exit Sub
    sw = ActivePresentation.PageSetup.SlideWidth
    sh = ActivePresentation.PageSetup.SlideHeight
    
    gCnt = 0
    For Each shp In curSld.Shapes
        If Left(shp.Name, 16) = "DFM_VisualGuide_" Then
            gCnt = gCnt + 1
            ReDim Preserve x1(1 To gCnt): ReDim Preserve y1(1 To gCnt)
            ReDim Preserve x2(1 To gCnt): ReDim Preserve y2(1 To gCnt)
            x1(gCnt) = shp.Left: y1(gCnt) = shp.Top
            x2(gCnt) = shp.Left + shp.Width: y2(gCnt) = shp.Top + shp.Height
        End If
    Next shp
    
    If gCnt = 0 Then
        ToggleVisualGuidesFallback
        Exit Sub
    End If
    
    For Each sld In ActivePresentation.Slides
        If sld.SlideIndex <> curSld.SlideIndex Then
            For i = sld.Shapes.Count To 1 Step -1
                If Left(sld.Shapes(i).Name, 16) = "DFM_VisualGuide_" Then sld.Shapes(i).Delete
            Next i
            For i = 1 To gCnt
                AddVisualGuideLine sld, x1(i), y1(i), x2(i), y2(i), CStr(i)
            Next i
        End If
    Next sld
    MsgBox U("\u5DF2\u5C06\u5F53\u524D\u9875 ") & gCnt & U(" \u6761\u57FA\u51C6\u7EBF\u4F4D\u7F6E\u540C\u6B65\u7EDF\u4E00\u81F3\u5168\u7BC7\u6240\u6709\u9875\u9762\uFF08WPS \u517C\u5BB9\u6A21\u5F0F\uFF09\uFF01"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Sub AddVisualGuideLine(ByRef sld As Slide, ByVal x1 As Single, ByVal y1 As Single, ByVal x2 As Single, ByVal y2 As Single, ByVal tag As String)
    Dim ln As Shape
    Set ln = sld.Shapes.AddLine(x1, y1, x2, y2)
    With ln
        .Name = "DFM_VisualGuide_" & tag & "_" & NextSeq()
        .Line.ForeColor.RGB = C_WARN_RED
        .Line.Weight = 1#
        .Line.DashStyle = msoLineDash
    End With
End Sub

Public Sub DFM_SnapToLeftGuide()
    Dim shp As Shape
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u9700\u8981\u8D34\u9F50\u5DE6\u57FA\u51C6\u7EBF\u7684\u5BF9\u8C61\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    For Each shp In ActiveWindow.Selection.ShapeRange
        shp.Left = 30#
    Next shp
End Sub

Public Sub DFM_FitToContentArea()
    Dim shp As Shape
    Dim targetW As Single
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u9700\u8981\u62C9\u9F50\u7248\u5FC3\u5BBD\u5EA6\u7684\u8868\u683C\u6216\u5361\u7247\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    targetW = ActivePresentation.PageSetup.SlideWidth - 60#
    For Each shp In ActiveWindow.Selection.ShapeRange
        shp.Left = 30#
        shp.Width = targetW
    Next shp
End Sub

Public Sub DFM_MatchPictureHeight()
    Dim sel As Selection
    Dim i As Long
    Dim baseH As Single
    Set sel = ActiveWindow.Selection
    If sel.Type <> ppSelectionShapes Or sel.ShapeRange.Count < 2 Then
        MsgBox U("\u8BF7\u5148\u9009\u4E2D\u81F3\u5C11 2 \u5F20\u56FE\u7247\uFF08\u4EE5\u7B2C\u4E00\u5F20\u9AD8\u5EA6\u4E3A\u57FA\u51C6\uFF09\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    baseH = sel.ShapeRange(1).Height
    For i = 2 To sel.ShapeRange.Count
        sel.ShapeRange(i).LockAspectRatio = msoFalse
        sel.ShapeRange(i).Height = baseH
    Next i
End Sub

Public Sub DFM_InsertDimSummaryTable()
    Dim sld As Slide
    Dim tblShape As Shape
    Dim tbl As Table
    Dim headers As Variant, vals As Variant
    Dim c As Long
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    headers = Array("Layout", U("\u957F (mm)"), U("\u5BBD (mm)"), U("\u9AD8 (mm)"))
    vals = Array("EQP1", "16400mm", "6500mm", U("4200mm\uFF08\u4E0D\u542B\u62A5\u8B66\u706F\uFF09"))
    Set tblShape = sld.Shapes.AddTable(2, 4, 140, ActivePresentation.PageSetup.SlideHeight - 95, ActivePresentation.PageSetup.SlideWidth - 280, 52)
    Set tbl = tblShape.Table
    For c = 1 To 4
        tbl.Cell(1, c).Shape.TextFrame.TextRange.Text = headers(c - 1)
        tbl.Cell(2, c).Shape.TextFrame.TextRange.Text = vals(c - 1)
    Next c
    FormatStandardTable tbl
End Sub


Public Sub DFM_ToggleAutoFitMode()
    Dim sel As Selection
    Dim shp As Shape
    Dim r As Long, c As Long
    Dim modeVal As Long
    
    gAutoFitStopped = Not gAutoFitStopped
    modeVal = IIf(gAutoFitStopped, ppAutoSizeNone, ppAutoSizeShapeToFitText)
    
    On Error Resume Next
    Set sel = ActiveWindow.Selection
    If sel.Type = ppSelectionShapes Then
        For Each shp In sel.ShapeRange
            If shp.HasTextFrame Then shp.TextFrame.AutoSize = modeVal
            If shp.HasTable Then
                For r = 1 To shp.Table.Rows.Count
                    For c = 1 To shp.Table.Columns.Count
                        shp.Table.Cell(r, c).Shape.TextFrame.AutoSize = modeVal
                    Next c
                Next r
            End If
        Next shp
    End If
    
    If Not gAutoFitStopped Then
        MsgBox U("\u5DF2\u3010\u542F\u7528\u3011\u8868\u683C\u4E0E\u6587\u672C\u6846\u5185\u5BB9\u81EA\u9002\u5E94\u5927\u5C0F\uFF08\u5DF2\u540C\u6B65\u5E94\u7528\u5230\u5F53\u524D\u9009\u4E2D\u5BF9\u8C61\uFF09\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    Else
        MsgBox U("\u5DF2\u3010\u505C\u6B62\u3011\u8868\u683C\u4E0E\u6587\u672C\u6846\u5185\u5BB9\u81EA\u9002\u5E94\u5927\u5C0F\uFF08\u9501\u5B9A\u56FA\u5B9A\u5C3A\u5BF8\uFF0C\u5DF2\u540C\u6B65\u5E94\u7528\u5230\u5F53\u524D\u9009\u4E2D\u5BF9\u8C61\uFF09\u3002"), vbInformation, U("DFM \u5DE5\u5177\u7BB1")
    End If
End Sub

' ============================================================================
' ---
' ============================================================================


Public Sub DFM_ShowVersionHistory()
    Dim msg As String
    msg = U("\u3010AOI / FPD DFM PPT \u5DE5\u5177\u7BB1 v10.2 Apple UI \u6781\u7B80\u5178\u96C5\u7248\u3011") & vbCrLf & _
          U("v10.2 (2026-12-18)\uFF1A\u4FEE\u590D\u540C\u6B65\u6807\u9898\u8BEF\u5E26\u504F\u5B50\u6807\u9898/\u4E0D\u540C\u5B57\u53F7\u6807\u9898\uFF1B\u5149\u5B66\u65B9\u6848\u5347\u7EA7\u9762\u9635/\u7EBF\u626B2\u90091\u6A21\u677F\u3001\u65B0\u589E\u4E3B\u76F8\u673A\u6570\u91CF\u3001\u8865\u9F50\u77ED\u8FB9FOV\u5206\u5272\u7EBF\u4E0E\u591A\u8F85\u76F8\u673A\u663E\u793A\uFF1B\u5907\u6CE8\u680F\u6062\u590D\u7EAF\u51C0\u7A7A\u884C\u3002") & vbCrLf & _
          U("v10.1 (2026-12-18)\uFF1A\u8868\u683C\u8868\u5934\u5168\u9762\u5347\u7EA7\u4E3A\u82F9\u679C\u6D45\u84DD\u79D1\u6280\u611F\uFF08#E8F2FC\u5E95+#0F2942\u5B57+#0071E3\u7EC6\u7EBF\uFF0C\u5F7B\u5E95\u6D88\u9664\u8868\u5934\u767D\u7AD6\u7EBF\uFF09\uFF1B\u5F15\u7EBF\u7EC4\u5408\u91CD\u6784\u4E3A\u6807\u51C6CAD 45\u00B0\u6298\u7EBF/\u5782\u76F4\u76F4\u7EBF\uFF1B\u5907\u6CE8\u680F\u7BAD\u5934\u95F4\u8DDD\u9501\u5B9A18pt\u6839\u6CBB\u8DF3\u4F4D\u3002") & vbCrLf & _
          U("v10.0 (2026-12-18)\uFF1A\u5DE5\u827A\u6D41\u7A0B\u56FE\u652F\u6301\u53CC\u7BA1\u9F50\u4E0B\u589E\u5220\u8282\u70B9\uFF08\u9009\u4E2D\u70B9\u6D41\u7A0B\u56FE\u652F\u6301 3+/3-/+N/-N \u7CBE\u51C6\u589E\u5220\uFF0C\u4E5F\u652F\u6301\u753B\u5E03\u624B\u52A8\u5220/\u590D\u5236\u540E\u70B9\u81EA\u52A8\u6392\u5217\uFF09\uFF1B\u5168\u5C40\u56FE\u5F62\u7BAD\u5934\u4E0E Ribbon \u56FE\u6807\u5168\u9762\u7EDF\u4E00\u4E3A\u514B\u5236\u534F\u8C03\u7684 Apple HIG \u98CE\u683C\u3002") & vbCrLf & _
          U("v9.9 (2026-12-18)\uFF1AFFU 4\u6309\u94AE\u7CBE\u7B80\u4E3A\u300CFFU\u8BA1\u7B97/FFU\u91CD\u7B97\u300D2\u6309\u94AE\uFF1B\u5F15\u7EBF\u7EC4\u5408\u5347\u7EA7\u53F3/\u5DE6/\u4E0A/\u4E0B4\u65B9\u5411\uFF1B\u6C14\u6CE1\u5E8F\u53F7\u6269\u5C55\u81F38\u79CD\u5E38\u7528\u7C7B\u578B\uFF1B\u5907\u6CE8\u680F\u7BAD\u5934\u95F4\u8DDD\u4F18\u5316\uFF1B\u79FB\u9664\u5149\u5B66\u8868\u4E0E\u6362\u578B\u63D2\u884C\uFF1B\u65B0\u589E\u300C\u8F6CPDF\u300D\u4E0E\u300C\u6BCF\u9875\u8F6C\u56FE(PNG)\u300D\u5FEB\u6377\u5BFC\u51FA\u3002") & vbCrLf & _
          U("v9.8 (2026-12-18)\uFF1A\u6279\u91CF\u5BFC\u56FE/\u667A\u80FD\u6392\u56FE\u5347\u7EA7\u4E3A\u4E25\u683C\u7B49\u9AD8\u7B49\u5BBD\uFF08cellW x cellH\uFF09\uFF0C\u5E95\u5C42\u5B9A\u754C\u6846\u6539\u4E3A100%\u900F\u660E\u53EF\u70B9\u51FB\u586B\u5145\uFF0C\u5F7B\u5E95\u6D88\u9664\u591A\u5C3A\u5BF8\u4E0D\u4E00\u4E0E\u7A7A\u767D\u5904\u65E0\u6CD5\u9009\u4E2D\u95EE\u9898\u3002") & vbCrLf & _
          U("v9.7 (2026-12-18)\uFF1A\u65B0\u589E\u300C\u6279\u91CF\u5BFC\u56FE\u300D\u4E0E\u300C\u667A\u80FD\u6392\u56FE\u300D\uFF08\u7EAF\u51C0\u6A21\u5F0FA\u96F6\u88C1\u526A/\u65E0\u6846\u7EBF\u9634\u5F71\u3001\u4EFB\u610F\u884Cx\u5217\u3001\u9876\u5BF9\u9F50+\u6C34\u5E73\u5C45\u4E2D\u3001\u672B\u884C\u5DE6\u5BF9\u9F50/\u5C45\u4E2D\u53EF\u9009\u3001\u62D6\u62FD\u7EC4\u5408\u6846\u540E\u4E00\u952E\u81EA\u9002\u5E94\u8FD8\u539F\u6BD4\u4F8B\uFF0C\u4E0E\u6D41\u7A0B\u56FE\u81EA\u52A8\u6392\u5217\u53CC\u5411\u4E92\u901A\uFF09\u3002") & vbCrLf & _
          U("v9.6 (2026-12-18)\uFF1A\u65B9\u6848C\u9632\u6C34\u5370\u906E\u6321\u5347\u7EA7\u2014\u2014\u6D41\u7A0B\u56FE\u8282\u70B9/\u5916\u6846\u5F3A\u5236\u4E0D\u900F\u660E\u767D\u5E95\u5361\u7247\u5E76\u81EA\u52A8\u7F6E\u9876\uFF1B\u9875\u9762\u6C34\u5370\u81EA\u52A8\u7F6E\u5E95\u67D4\u5316\uFF1B\u65B0\u589E\u300C\u67D4\u5316\u6C34\u5370\u300D\u4E00\u952E\u4F18\u5316\u6BCD\u7248\u4E0E\u5168\u7BC7\u6C34\u5370\u3002") & vbCrLf & _
          U("v9.5 (2026-12-16)\uFF1A\u5168\u7BC7\u6C34\u5370\u9ED8\u8BA4\u6587\u672C\u7EDF\u4E00\u66F4\u65B0\u4E3A GACII-JZC\uFF08\u542B VBA \u5B8F\u9ED8\u8BA4\u503C\u4E0E\u6BCD\u7248\u80CC\u666F\u6C34\u5370\uFF09\u3002") & vbCrLf & vbCrLf & _
          U("v9.4 (2026-12-13)\uFF1A\u5168\u9762\u6309 Apple UI \u8BBE\u8BA1\u89C4\u8303\uFF08Apple HIG\uFF09\u6DA6\u8272\u5168\u5C40\u8272\u5F69\uFF08\u6DF1\u77F3\u9ED1#1D1D1F + \u82F9\u679C\u84DD#0071E3 + \u547C\u5438\u6D45\u7070#F5F5F7 + \u6781\u7EC6\u5206\u9694\u7EBF#E5E5EA + \u82F9\u679C\u7CFB\u7EDF\u7EA2\u7EFF\u6A59\uFF09\uFF0C\u5E76\u540C\u6B65\u5347\u7EA7\u4E3A 1") & _
        U("00% \u7EAF ASCII \u7E41\u7B80/UTF-8 \u901A\u7528\u5355\u6587\u4EF6\uFF0C\u5168\u8BED\u7CFB\u5BFC\u5165\u96F6\u4E71\u7801\u3002") & vbCrLf & _
          U("v8.8 (2026-11-27)\uFF1A\u5149\u5B66\u6392\u5E03\u4E0E\u591A\u76F8\u673A\u5355\u9875\u4E13\u5BB6\u7EA7\u89C6\u56FE\u4F18\u5316\u3002") & vbCrLf & _
          U("v8.0 (2026-11-26)\uFF1A\u7528\u6237\u53C2\u6570\u6CE8\u91CA\u6307\u5F15\u3001\u5BF9\u6BD4\u680F\u5DE6\u5BF9\u9F50\u3001\u6C14\u6CE1\u7F29\u653E+/-\u3001\u7EA2\u7BAD\u3001\u692D\u5706/\u77E9\u5F62\u7EA2\u6846\u5206\u8BBE\u3001\u540C\u6B65\u6807\u9898\u4EC5\u6539\u683C\u5F0F\u4E0D\u6539\u5185\u5BB9\u3002") & vbCrLf & _
          U("v7.9 (2026-11-26)\uFF1A\u65B0\u589E\u80F6\u7247\u95F4\u300C\u63D2\u5165\u8282\u6A21\u677F\u9875\u300D\u3001\u517C\u5BB9 Office 2010~2021 \u4E0E WPS\u3002")
    MsgBox msg, vbInformation, U("DFM \u5DE5\u5177\u7BB1 - \u7248\u672C\u5C65\u5386\u8BF4\u660E")
End Sub

Private Function NextSeq() As String
    gShapeSeq = gShapeSeq + 1
    NextSeq = Format(Timer * 100, "0") & "_" & gShapeSeq
End Function


Private Function ResolveTargetTable(ByRef sld As Slide, ByVal keyword As String, ByVal minRows As Long, ByVal minCols As Long, ByRef outCount As Long) As Table
    Dim sel As Selection
    Dim shp As Shape
    Dim i As Long
    Dim lastTbl As Table
    
    outCount = 0
    On Error Resume Next
    Set sel = ActiveWindow.Selection
    If sel.Type = ppSelectionShapes Or sel.Type = ppSelectionText Then
        If sel.ShapeRange.Count >= 1 Then
            Set shp = sel.ShapeRange(1)
            If shp.HasTable Then
                If TableMatchesKeyword(shp.Table, keyword, minRows, minCols) Then
                    Set ResolveTargetTable = shp.Table
                    outCount = 1
                    Exit Function
                End If
            ElseIf shp.Type = msoGroup Then
                For i = 1 To shp.GroupItems.Count
                    If shp.GroupItems(i).HasTable Then
                        If TableMatchesKeyword(shp.GroupItems(i).Table, keyword, minRows, minCols) Then
                            Set ResolveTargetTable = shp.GroupItems(i).Table
                            outCount = 1
                            Exit Function
                        End If
                    End If
                Next i
            End If
        End If
    End If
    
    For Each shp In sld.Shapes
        If shp.HasTable Then
            If TableMatchesKeyword(shp.Table, keyword, minRows, minCols) Then
                outCount = outCount + 1
                Set lastTbl = shp.Table
            End If
        ElseIf shp.Type = msoGroup Then
            For i = 1 To shp.GroupItems.Count
                If shp.GroupItems(i).HasTable Then
                    If TableMatchesKeyword(shp.GroupItems(i).Table, keyword, minRows, minCols) Then
                        outCount = outCount + 1
                        Set lastTbl = shp.GroupItems(i).Table
                    End If
                End If
            Next i
        End If
    Next shp
    
    If outCount = 1 Then Set ResolveTargetTable = lastTbl
End Function

Private Function TableMatchesKeyword(ByRef tbl As Table, ByVal keyword As String, ByVal minRows As Long, ByVal minCols As Long) As Boolean
    Dim r As Long, c As Long
    On Error Resume Next
    If tbl.Rows.Count >= minRows And tbl.Columns.Count >= minCols Then
        For r = 1 To 2
            For c = 1 To tbl.Columns.Count
                If InStr(tbl.Cell(r, c).Shape.TextFrame.TextRange.Text, keyword) > 0 Then
                    TableMatchesKeyword = True
                    Exit Function
                End If
            Next c
        Next r
    End If
End Function

Private Function GetCurrentSlide() As Slide
    On Error Resume Next
    Set GetCurrentSlide = ActiveWindow.View.Slide
    If GetCurrentSlide Is Nothing Then
        MsgBox U("\u8BF7\u5148\u5728\u666E\u901A\u89C6\u56FE\u4E2D\u6253\u5F00\u6216\u9009\u4E2D\u4E00\u9875\u5E7B\u706F\u7247\u3002"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
    End If
End Function

Private Function IsPictureShape(ByRef shp As Shape) As Boolean
    On Error Resume Next
    If shp.Type = msoPicture Or shp.Type = msoLinkedPicture Then
        IsPictureShape = True
    ElseIf shp.Type = msoPlaceholder Then
        If shp.PlaceholderFormat.ContainedType = msoPicture Then IsPictureShape = True
    End If
End Function

' ============================================================================
' 14. AOI (v8.8 )
' ============================================================================
Private Function PickIndustrialCameraPreset(ByVal roleName As String, ByVal defaultIdx As String, _
                                            ByRef camName As String, ByRef resH As Long, ByRef resV As Long, ByRef pitchUm As Double) As Boolean
    Dim ans As String, cust As String, parts As Variant
    ans = InputBox( _
        U("\u8BF7\u9009\u62E9\u3010") & roleName & U("\u3011\u5DE5\u4E1A\u76F8\u673A\u5206\u8FA8\u7387\u89C4\u683C\uFF08\u8F93\u5165\u5E8F\u53F7\u5373\u53EF\uFF09\uFF1A") & vbCrLf & _
        U("  1 = 151M  (14192x10640, 3.76um, \u9776\u5BBD53.4mm \u00B7 IMX411)") & vbCrLf & _
        U("  2 = 100M  (11664x8750,  3.76um, \u9776\u5BBD43.9mm \u00B7 IMX461)") & vbCrLf & _
        U("  3 = 71M   (10000x7096,  3.10um, \u9776\u5BBD31.0mm \u00B7 CHR70M)") & vbCrLf & _
        U("  4 = 65M   (9344x7000,   3.20um, \u9776\u5BBD29.9mm \u00B7 GMAX3265)") & vbCrLf & _
        U("  5 = 604M  (28384x21280, \u7B49\u65481.88um, \u9776\u5BBD53.4mm \u00B7 151M 4x\u50CF\u7D20\u4F4D\u79FB)") & vbCrLf & _
        U("  6 = 25M   (5120x5120,   2.50um, \u9776\u5BBD12.8mm \u00B7 GMAX0505)") & vbCrLf & _
        U("  7 = 20M   (5472x3648,   2.40um, \u9776\u5BBD13.1mm \u00B7 IMX183)") & vbCrLf & _
        U("  8 = 12M   (4096x3000,   3.45um, \u9776\u5BBD14.1mm \u00B7 IMX304)") & vbCrLf & _
        U("  9 = 5M    (2448x2048,   3.45um, \u9776\u5BBD8.4mm  \u00B7 IMX250)") & vbCrLf & _
        U("  0 = \u81EA\u5B9A\u4E49\u8F93\u5165\uFF08\u540D\u79F0,\u5BBDpx,\u50CF\u5143um\uFF09"), _
        U("DFM \u5149\u5B66\u9009\u578B - \u5DE5\u4E1A\u76F8\u673A\u5206\u8FA8\u7387\u9009\u62E9"), defaultIdx)
    ans = Trim(ans)
    If ans = "" Then
        PickIndustrialCameraPreset = False
        Exit Function
    End If
    Select Case ans
        Case "1": camName = "151M": resH = 14192: resV = 10640: pitchUm = 3.76
        Case "2": camName = "100M": resH = 11664: resV = 8750:  pitchUm = 3.76
        Case "3": camName = "71M":  resH = 10000: resV = 7096:  pitchUm = 3.1
        Case "4": camName = "65M":  resH = 9344:  resV = 7000:  pitchUm = 3.2
        Case "5": camName = "604M": resH = 28384: resV = 21280: pitchUm = 1.88
        Case "6": camName = "25M":  resH = 5120:  resV = 5120:  pitchUm = 2.5
        Case "7": camName = "20M":  resH = 5472:  resV = 3648:  pitchUm = 2.4
        Case "8": camName = "12M":  resH = 4096:  resV = 3000:  pitchUm = 3.45
        Case "9": camName = "5M":   resH = 2448:  resV = 2048:  pitchUm = 3.45
        Case "0"
            cust = InputBox(U("\u8BF7\u6309\u683C\u5F0F\u8F93\u5165\uFF1A\u76F8\u673A\u7B80\u79F0,\u6C34\u5E73\u50CF\u7D20H,\u50CF\u5143\u5C3A\u5BF8um\uFF08\u4F8B\u5982 45M,8192,3.2\uFF09\uFF1A"), U("\u81EA\u5B9A\u4E49\u5DE5\u4E1A\u76F8\u673A"), "45M,8192,3.2")
            If Trim(cust) = "" Then PickIndustrialCameraPreset = False: Exit Function
            parts = Split(Replace(cust, U("\uFF0C"), ","), ",")
            If UBound(parts) < 2 Then PickIndustrialCameraPreset = False: Exit Function
            camName = Trim(CStr(parts(0))): resH = CLng(Val(parts(1))): resV = CLng(resH * 0.75): pitchUm = Val(parts(2))
            If resH <= 0 Or pitchUm <= 0 Then PickIndustrialCameraPreset = False: Exit Function
        Case Else
            camName = "151M": resH = 14192: resV = 10640: pitchUm = 3.76
    End Select
    PickIndustrialCameraPreset = True
End Function

Private Sub ParseCameraSpecText(ByVal specTxt As String, ByRef camName As String, ByRef resH As Long, ByRef pitchUm As Double, _
                                ByVal defName As String, ByVal defResH As Long, ByVal defPitch As Double)
    Dim s As String, parts As Variant
    s = Trim(specTxt)
    camName = defName: resH = defResH: pitchUm = defPitch
    If InStr(1, s, "|") > 0 Then
        parts = Split(s, "|")
        If UBound(parts) >= 2 Then
            camName = Trim(CStr(parts(0)))
            If Val(parts(1)) > 0 Then resH = CLng(Val(parts(1)))
            If Val(parts(2)) > 0 Then pitchUm = Val(parts(2))
            Exit Sub
        End If
    End If
    If Val(s) >= 1000 Then
        resH = CLng(Val(s))
        If resH >= 25000 Then
            camName = "604M": pitchUm = 1.88
        ElseIf resH >= 13000 Then
            camName = "151M": pitchUm = 3.76
        ElseIf resH >= 11000 Then
            camName = "100M": pitchUm = 3.76
        ElseIf resH >= 9800 Then
            camName = "71M": pitchUm = 3.1
        ElseIf resH >= 9000 Then
            camName = "65M": pitchUm = 3.2
        ElseIf resH >= 5400 Then
            camName = "20M": pitchUm = 2.4
        ElseIf resH >= 5000 Then
            camName = "25M": pitchUm = 2.5
        ElseIf resH >= 4000 Then
            camName = "12M": pitchUm = 3.45
        Else
            camName = "5M": pitchUm = 3.45
        End If
    End If
End Sub

Public Sub DFM_InsertOpticalScheme()
    Dim modeAns As String
    modeAns = InputBox( _
        U("\u8BF7\u9009\u62E9\u8981\u751F\u6210\u7684 AOI \u5149\u5B66\u6210\u50CF\u65B9\u6848\u6A21\u677F\uFF082 \u9009 1\uFF09\uFF1A") & vbCrLf & _
        U("  1 = \u9762\u9635\u76F8\u673A\u5149\u5B66\u65B9\u6848\uFF08Area-Scan\uFF1A\u542B\u4E3B\u76F8\u673A\u6570\u91CF/\u957F\u77ED\u8FB9\u4FA7\u673A/\u591A\u8F85\u673A\uFF0C\u9ED8\u8BA4\uFF09") & vbCrLf & _
        U("  2 = \u7EBF\u626B\u76F8\u673A\u5149\u5B66\u65B9\u6848\uFF08Line-Scan\uFF1A\u542B4K/8K/16K\u9009\u578B/\u591A\u673A\u62FC\u63A5/\u884C\u9891/\u5E26\u5BBD/\u5149\u8DEF\u56FE\uFF09"), _
        U("DFM \u5149\u5B66\u65B9\u6848\u6A21\u677F\u9009\u62E9"), "1")
    If Trim(modeAns) = "" Then Exit Sub
    If Trim(modeAns) = "2" Then
        InsertLineScanOpticalScheme
    Else
        InsertAreaScanOpticalScheme
    End If
End Sub

Private Sub InsertAreaScanOpticalScheme()
    Dim sld As Slide
    Dim tblShape As Shape
    Dim tbl As Table
    Dim rowsData As Variant
    Dim r As Long, c As Long
    Dim mName As String, mResH As Long, mResV As Long, mPitch As Double
    Dim sName As String, sResH As Long, sResV As Long, sPitch As Double
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    If Not PickIndustrialCameraPreset(U("\u4E3B\u76F8\u673A"), "1", mName, mResH, mResV, mPitch) Then Exit Sub
    If Not PickIndustrialCameraPreset(U("\u4FA7/\u8F85\u76F8\u673A"), "7", sName, sResH, sResV, sPitch) Then Exit Sub
    
    Set tblShape = sld.Shapes.AddTable(20, 2, 20, 54, 290, 344)
    tblShape.Name = "DFM_OpticalParamTable_" & NextSeq()
    Set tbl = tblShape.Table
    
    rowsData = Array( _
        Array(U("\u9762\u9635\u5149\u5B66\u53C2\u6570(\u53EF\u8C03)"), U("\u6570\u503C / \u6838\u7B97\u7ED3\u679C")), _
        Array(U("\u4EA7\u54C1\u5C3A\u5BF8(\u82F1\u5BF8)"), "7~19" & ChrW(34)), _
        Array(U("\u6700\u5C0F\u4EA7\u54C1\u957F(mm)"), "155"), _
        Array(U("\u6700\u5927\u4EA7\u54C1\u957F(mm)"), "421"), _
        Array(U("\u6700\u5927\u4EA7\u54C1\u5BBD(mm)"), "237"), _
        Array(U("\u4EA7\u54C1\u5206\u8FA8\u7387(H)"), "3840"), _
        Array(U("\u4E3B\u76F8\u673A\u955C\u5934(mm)"), "90"), _
        Array(U("\u4FA7\u76F8\u673A\u89C4\u683C"), sName & " | " & sResH & "px | " & Format(sPitch, "0.00") & "um"), _
        Array(U("\u8F85\u52A9\u76F8\u673A\u89C4\u683C"), sName & " | " & sResH & "px | " & Format(sPitch, "0.00") & "um"), _
        Array(U("\u4FA7/\u8F85 SAM\u955C\u5934(mm)"), "16"), _
        Array(U("\u957F\u8FB9\u4FA7\u76F8\u673A(\u5355\u4FA7)"), "2"), _
        Array(U("\u77ED\u8FB9\u4FA7\u76F8\u673A(\u5355\u4FA7)"), "1"), _
        Array(U("\u8F85\u52A9\u76F8\u673A(\u53F0)"), "1"), _
        Array(U("\u4FA7\u76F8\u673A\u6700\u5C0F/\u5927\u89D2(\u00B0)"), "35~60"), _
        Array("D1 / H1 / H2(mm)", "100 / 0~30 / 30~50"), _
        Array(U("\u4E3B\u76F8\u673A\u89C4\u683C"), mName & " | " & mResH & "px | " & Format(mPitch, "0.00") & "um"), _
        Array(U("\u4E3B\u76F8\u673A\u6570\u91CF(\u53F0)"), "1"), _
        Array(U("\u3010\u7B97\u3011\u4E3B\u76F8\u673A WD"), U("\u5F85\u91CD\u7B97")), _
        Array(U("\u3010\u7B97\u3011\u50CF\u5143\u7CBE\u5EA6(um/px)"), U("\u5F85\u91CD\u7B97")), _
        Array(U("\u3010\u7B97\u3011\u957F/\u77EDFOV & \u4FA7WD"), U("\u5F85\u91CD\u7B97")) _
    )
    
    For r = 0 To 19
        For c = 1 To 2
            tbl.Cell(r + 1, c).Shape.TextFrame.TextRange.Text = rowsData(r)(c - 1)
        Next c
    Next r
    
    FormatStandardTable tbl
    tbl.Columns(1).Width = 136#
    tbl.Columns(2).Width = 154#
    For r = 1 To 20
        tbl.Rows(r).Height = 16.5
        tbl.Cell(r, 1).Shape.TextFrame.MarginTop = 1#: tbl.Cell(r, 1).Shape.TextFrame.MarginBottom = 1#
        tbl.Cell(r, 2).Shape.TextFrame.MarginTop = 1#: tbl.Cell(r, 2).Shape.TextFrame.MarginBottom = 1#
        tbl.Cell(r, 1).Shape.TextFrame.TextRange.Font.Size = IIf(r = 1, 9#, 7.8)
        tbl.Cell(r, 2).Shape.TextFrame.TextRange.Font.Size = IIf(r = 1, 9#, 7.8)
        tbl.Cell(r, 1).Shape.TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
        tbl.Cell(r, 2).Shape.TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
        If r >= 18 Then
            tbl.Cell(r, 1).Shape.Fill.ForeColor.RGB = RGB(229, 248, 238)
            tbl.Cell(r, 2).Shape.Fill.ForeColor.RGB = RGB(229, 248, 238)
            tbl.Cell(r, 2).Shape.TextFrame.TextRange.Font.Color.RGB = C_OK_GREEN
            tbl.Cell(r, 2).Shape.TextFrame.TextRange.Font.Bold = msoTrue
        End If
    Next r
    
    tblShape.Select
    DFM_RedrawOpticalScheme
End Sub

Private Sub InsertLineScanOpticalScheme()
    Dim sld As Slide
    Dim tblShape As Shape
    Dim tbl As Table
    Dim rowsData As Variant
    Dim r As Long, c As Long
    Dim ans As String, lName As String, lRes As Long, lPitch As Double
    
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    
    ans = InputBox( _
        U("\u8BF7\u9009\u62E9\u7EBF\u626B\u76F8\u673A\u5206\u8FA8\u7387\u89C4\u683C\uFF08\u76F4\u63A5\u56DE\u8F66\u9ED8\u8BA4 8K\uFF09\uFF1A") & vbCrLf & _
        U("  1 = 4K  (4096px,  7.00um, \u9776\u5BBD 28.7mm)") & vbCrLf & _
        U("  2 = 8K  (8192px,  3.75um, \u9776\u5BBD 30.7mm \u00B7 \u9ED8\u8BA4)") & vbCrLf & _
        U("  3 = 16K (16384px, 3.50um, \u9776\u5BBD 57.3mm)"), _
        U("DFM \u7EBF\u626B\u5149\u5B66\u9009\u578B"), "2")
    If Trim(ans) = "" Then Exit Sub
    Select Case Trim(ans)
        Case "1": lName = "4K": lRes = 4096: lPitch = 7#
        Case "3": lName = "16K": lRes = 16384: lPitch = 3.5
        Case Else: lName = "8K": lRes = 8192: lPitch = 3.75
    End Select
    
    Set tblShape = sld.Shapes.AddTable(16, 2, 20, 54, 290, 336)
    tblShape.Name = "DFM_OpticalParamTable_" & NextSeq()
    Set tbl = tblShape.Table
    
    rowsData = Array( _
        Array(U("\u7EBF\u626B\u5149\u5B66\u53C2\u6570(\u53EF\u8C03)"), U("\u6570\u503C / \u6838\u7B97\u7ED3\u679C")), _
        Array(U("\u7EBF\u626B\u76F8\u673A\u89C4\u683C"), lName & " | " & lRes & "px | " & Format(lPitch, "0.00") & "um"), _
        Array(U("\u7EBF\u626B\u76F8\u673A\u6570\u91CF(\u53F0)"), "1"), _
        Array(U("\u4EA7\u54C1\u626B\u63CF\u957F\u5EA6(mm)"), "450"), _
        Array(U("\u4EA7\u54C1\u89C6\u91CE\u5BBD\u5EA6(mm)"), "280"), _
        Array(U("\u76EE\u6807\u5355\u50CF\u7D20\u7CBE\u5EA6(um)"), "40"), _
        Array(U("\u955C\u5934\u7126\u8DDD f(mm)"), "60"), _
        Array(U("\u62FC\u63A5\u91CD\u53E0\u7387(%)"), "5"), _
        Array(U("\u5355\u6B21\u626B\u63CF\u9700\u6C42TT(s)"), "2.0"), _
        Array(U("\u4F4D\u6DF1(Byte/px)"), "1"), _
        Array(U("\u5149\u6E90\u65B9\u6848"), U("\u9AD8\u4EAE\u6761\u5F62\u7EBF\u5149\u6E90 + \u540C\u8F74")), _
        Array("D1 / H1 / H2(mm)", "80 / 20~40 / 30~50"), _
        Array(U("\u3010\u7B97\u3011\u5355\u673AFOV & \u7406\u8BBAWD"), U("\u5F85\u91CD\u7B97")), _
        Array(U("\u3010\u7B97\u3011\u901F\u5EA6 & \u9700\u6C42\u884C\u9891"), U("\u5F85\u91CD\u7B97")), _
        Array(U("\u3010\u7B97\u3011\u6700\u5927\u66DD\u5149 & \u5E26\u5BBD"), U("\u5F85\u91CD\u7B97")), _
        Array(U("\u3010\u7B97\u3011\u62FC\u63A5\u8986\u76D6\u5224\u5B9A"), U("\u5F85\u91CD\u7B97")) _
    )
    
    For r = 0 To 15
        For c = 1 To 2
            tbl.Cell(r + 1, c).Shape.TextFrame.TextRange.Text = rowsData(r)(c - 1)
        Next c
    Next r
    
    FormatStandardTable tbl
    tbl.Columns(1).Width = 136#
    tbl.Columns(2).Width = 154#
    For r = 1 To 16
        tbl.Rows(r).Height = 20#
        tbl.Cell(r, 1).Shape.TextFrame.MarginTop = 1#: tbl.Cell(r, 1).Shape.TextFrame.MarginBottom = 1#
        tbl.Cell(r, 2).Shape.TextFrame.MarginTop = 1#: tbl.Cell(r, 2).Shape.TextFrame.MarginBottom = 1#
        tbl.Cell(r, 1).Shape.TextFrame.TextRange.Font.Size = IIf(r = 1, 9#, 8#)
        tbl.Cell(r, 2).Shape.TextFrame.TextRange.Font.Size = IIf(r = 1, 9#, 8#)
        tbl.Cell(r, 1).Shape.TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
        tbl.Cell(r, 2).Shape.TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
        If r >= 13 Then
            tbl.Cell(r, 1).Shape.Fill.ForeColor.RGB = RGB(229, 248, 238)
            tbl.Cell(r, 2).Shape.Fill.ForeColor.RGB = RGB(229, 248, 238)
            tbl.Cell(r, 2).Shape.TextFrame.TextRange.Font.Color.RGB = C_OK_GREEN
            tbl.Cell(r, 2).Shape.TextFrame.TextRange.Font.Bold = msoTrue
        End If
    Next r
    
    tblShape.Select
    DFM_RedrawOpticalScheme
End Sub

Public Sub DFM_RedrawOpticalScheme()
    Dim sld As Slide
    Dim tbl As Table
    Dim hdrTxt As String
    
    On Error GoTo ErrHandler
    Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub
    Set tbl = FindOpticalParamTable(sld)
    If tbl Is Nothing Then
        MsgBox U("\u5F53\u524D\u9875\u672A\u627E\u5230\u5149\u5B66\u65B9\u6848\u53C2\u6570\u8868\uFF0C\u8BF7\u5148\u70B9\u51FB\u3010\u5149\u5B66\u65B9\u6848\u3011\u751F\u6210\uFF01"), vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
        Exit Sub
    End If
    
    hdrTxt = tbl.Cell(1, 1).Shape.TextFrame.TextRange.Text
    If InStr(hdrTxt, U("\u7EBF\u626B")) > 0 Then
        RedrawLineScanOpticalScheme sld, tbl
    Else
        RedrawAreaScanOpticalScheme sld, tbl
    End If
    Exit Sub
ErrHandler:
    MsgBox U("\u5149\u5B66\u65B9\u6848\u91CD\u7ED8\u5F02\u5E38: ") & Err.Description, vbExclamation, U("DFM \u5DE5\u5177\u7BB1")
End Sub

Private Sub RedrawAreaScanOpticalScheme(ByRef sld As Slide, ByRef tbl As Table)
    Dim i As Long
    Dim prodInch As String, resProdStr As String, d1h1h2 As String, angStr As String
    Dim lMin As Double, lMax As Double, wMax As Double, resProdH As Double
    Dim fMain As Double, resSideH As Long, resAuxH As Long, fSide As Double
    Dim mainCamName As String, resMainH As Long, pitchMainUm As Double, mainCams As Long
    Dim sideCamName As String, pitchSideUm As Double, auxCamName As String, pitchAuxUm As Double
    Dim longCams As Long, shortCams As Long, auxCams As Long
    Dim aMin As Double, aMax As Double, aMid As Double
    Dim wMainSensor As Double, fovMainMin As Double, fovMainMax As Double
    Dim wdMainMin As Long, wdMainMax As Long
    Dim pxMin As Double, pxMax As Double, mapRatio As Double
    Dim wSideSensor As Double, fovLong As Double, fovShort As Double
    Dim fovEdgeMax As Double, fovEdgeMin As Double, wdSideMin As Long, wdSideMax As Long
    Dim modWarn As String
    Dim barTop As Long, barSide As Long
    Dim shp As Shape
    
    prodInch = Trim(tbl.Cell(2, 2).Shape.TextFrame.TextRange.Text)
    lMin = Val(tbl.Cell(3, 2).Shape.TextFrame.TextRange.Text)
    lMax = Val(tbl.Cell(4, 2).Shape.TextFrame.TextRange.Text)
    wMax = Val(tbl.Cell(5, 2).Shape.TextFrame.TextRange.Text)
    resProdH = Val(tbl.Cell(6, 2).Shape.TextFrame.TextRange.Text)
    fMain = Val(tbl.Cell(7, 2).Shape.TextFrame.TextRange.Text)
    ParseCameraSpecText tbl.Cell(8, 2).Shape.TextFrame.TextRange.Text, sideCamName, resSideH, pitchSideUm, "20M", 5472, 2.4
    ParseCameraSpecText tbl.Cell(9, 2).Shape.TextFrame.TextRange.Text, auxCamName, resAuxH, pitchAuxUm, "20M", 5472, 2.4
    fSide = Val(tbl.Cell(10, 2).Shape.TextFrame.TextRange.Text)
    longCams = CLng(Val(tbl.Cell(11, 2).Shape.TextFrame.TextRange.Text))
    shortCams = CLng(Val(tbl.Cell(12, 2).Shape.TextFrame.TextRange.Text))
    auxCams = CLng(Val(tbl.Cell(13, 2).Shape.TextFrame.TextRange.Text))
    angStr = Trim(tbl.Cell(14, 2).Shape.TextFrame.TextRange.Text)
    d1h1h2 = Trim(tbl.Cell(15, 2).Shape.TextFrame.TextRange.Text)
    mainCams = 1
    If tbl.Rows.Count >= 20 Then
        ParseCameraSpecText tbl.Cell(16, 2).Shape.TextFrame.TextRange.Text, mainCamName, resMainH, pitchMainUm, "151M", 14192, 3.76
        mainCams = CLng(Val(tbl.Cell(17, 2).Shape.TextFrame.TextRange.Text))
    ElseIf tbl.Rows.Count >= 19 Then
        ParseCameraSpecText tbl.Cell(16, 2).Shape.TextFrame.TextRange.Text, mainCamName, resMainH, pitchMainUm, "151M", 14192, 3.76
    Else
        mainCamName = "151M": resMainH = 14192: pitchMainUm = 3.76
    End If
    
    If lMin <= 0 Then lMin = 155
    If lMax <= 0 Then lMax = 421
    If wMax <= 0 Then wMax = 237
    If resProdH <= 0 Then resProdH = 3840
    If fMain <= 0 Then fMain = 90
    If fSide <= 0 Then fSide = 16
    If mainCams < 1 Then mainCams = 1
    If mainCams > 8 Then mainCams = 8
    If longCams < 0 Then longCams = 0
    If shortCams < 0 Then shortCams = 0
    If auxCams < 0 Then auxCams = 0
    
    ParseAngleRange angStr, aMin, aMax
    aMid = (aMin + aMax) / 2#
    
    wMainSensor = CDbl(resMainH) * pitchMainUm / 1000#
    fovMainMin = (lMin / mainCams) * IIf(mainCams > 1, 1.08, 1.05)
    fovMainMax = (lMax / mainCams) * IIf(mainCams > 1, 1.08, 1.05)
    wdMainMin = CLng(fMain * (1# + fovMainMin / wMainSensor))
    wdMainMax = CLng(fMain * (1# + fovMainMax / wMainSensor))
    pxMin = Round(fovMainMin * 1000# / CDbl(resMainH), 1)
    pxMax = Round(fovMainMax * 1000# / CDbl(resMainH), 1)
    mapRatio = Round((CDbl(resMainH) * mainCams) / resProdH, 2)
    
    wSideSensor = CDbl(resSideH) * pitchSideUm / 1000#
    If wSideSensor <= 0 Then wSideSensor = 13.1328
    fovLong = Round((lMax / IIf(longCams > 0, longCams, 1)) * IIf(longCams > 1, 1.08, 1.05), 1)
    fovShort = Round((wMax / IIf(shortCams > 0, shortCams, 1)) * IIf(shortCams > 1, 1.08, 1.05), 1)
    fovEdgeMax = IIf(fovLong > fovShort, fovLong, fovShort)
    fovEdgeMin = (lMin / IIf(longCams > 0, longCams, 1)) * IIf(longCams > 1, 1.08, 1.05)
    If fovShort < fovEdgeMin Then fovEdgeMin = fovShort
    wdSideMin = CLng(fSide * (1# + fovEdgeMin / wSideSensor))
    wdSideMax = CLng(fSide * (1# + fovEdgeMax / wSideSensor))
    modWarn = IIf(wdSideMin < 120, "(<MOD!)", "")
    
    barTop = CLng(lMax + 50#)
    barSide = CLng(wMax + 50#)
    resProdStr = IIf(resProdH >= 7600, "8K", IIf(resProdH >= 3800, "4K", IIf(resProdH >= 2500, "2K", CStr(resProdH))))
    
    If tbl.Rows.Count >= 20 Then
        tbl.Cell(18, 2).Shape.TextFrame.TextRange.Text = wdMainMin & "~" & wdMainMax & " mm"
        tbl.Cell(19, 2).Shape.TextFrame.TextRange.Text = pxMin & "~" & pxMax
        tbl.Cell(20, 2).Shape.TextFrame.TextRange.Text = fovLong & "/" & fovShort & " | " & wdSideMin & "~" & wdSideMax & "mm" & modWarn
    ElseIf tbl.Rows.Count >= 19 Then
        tbl.Cell(17, 2).Shape.TextFrame.TextRange.Text = wdMainMin & "~" & wdMainMax & " mm"
        tbl.Cell(18, 2).Shape.TextFrame.TextRange.Text = pxMin & "~" & pxMax
        tbl.Cell(19, 2).Shape.TextFrame.TextRange.Text = fovLong & "/" & fovShort & " | " & wdSideMin & "~" & wdSideMax & "mm" & modWarn
    End If
    
    For i = sld.Shapes.Count To 1 Step -1
        Set shp = sld.Shapes(i)
        If Left(shp.Name, 12) = "DFM_OptElem_" Then shp.Delete
    Next i
    
    DrawBottomLeftKPIZone sld, fMain, wdMainMin, wdMainMax, wdSideMin, wdSideMax, mapRatio, mainCamName & IIf(mainCams > 1, "x" & mainCams, "")
    DrawOpticalEnvelopeZone sld, fMain, fSide, wdMainMin, wdMainMax, wdSideMin, wdSideMax, aMin, aMax, aMid, auxCams, prodInch, resProdStr, mainCamName, mainCams
    DrawLightingThreeViewsZone sld, prodInch, resProdStr, barTop, barSide, d1h1h2
    DrawCameraTopViewZone sld, longCams, shortCams, auxCams, fovLong, fovShort, CDbl(resAuxH), fMain, mainCamName, mainCams
    DrawComparisonMatrixZone sld, prodInch, resProdStr, fMain, wdMainMin, wdMainMax, longCams, shortCams, fSide, fovLong, wdSideMin, wdSideMax
End Sub

Private Sub RedrawLineScanOpticalScheme(ByRef sld As Slide, ByRef tbl As Table)
    Dim i As Long
    Dim lName As String, lRes As Long, lPitch As Double, lCams As Long
    Dim lLen As Double, lWid As Double, pxUm As Double, fLens As Double, ovPct As Double, reqTT As Double, bytePx As Double
    Dim lightDesc As String, d1h1h2 As String
    Dim sensorW As Double, magM As Double, fovOne As Double, fovTotal As Double, wdMm As Long
    Dim speedMmS As Double, lineRateKHz As Double, maxExpUs As Double, bwMBs As Double
    Dim ifRec As String, stitchStatus As String, needCams As Long
    Dim shp As Shape
    
    ParseCameraSpecText tbl.Cell(2, 2).Shape.TextFrame.TextRange.Text, lName, lRes, lPitch, "8K", 8192, 3.75
    lCams = CLng(Val(tbl.Cell(3, 2).Shape.TextFrame.TextRange.Text))
    lLen = Val(tbl.Cell(4, 2).Shape.TextFrame.TextRange.Text)
    lWid = Val(tbl.Cell(5, 2).Shape.TextFrame.TextRange.Text)
    pxUm = Val(tbl.Cell(6, 2).Shape.TextFrame.TextRange.Text)
    fLens = Val(tbl.Cell(7, 2).Shape.TextFrame.TextRange.Text)
    ovPct = Val(tbl.Cell(8, 2).Shape.TextFrame.TextRange.Text) / 100#
    reqTT = Val(tbl.Cell(9, 2).Shape.TextFrame.TextRange.Text)
    bytePx = Val(tbl.Cell(10, 2).Shape.TextFrame.TextRange.Text)
    lightDesc = Trim(tbl.Cell(11, 2).Shape.TextFrame.TextRange.Text)
    d1h1h2 = Trim(tbl.Cell(12, 2).Shape.TextFrame.TextRange.Text)
    
    If lCams < 1 Then lCams = 1
    If lCams > 8 Then lCams = 8
    If lLen <= 0 Then lLen = 450
    If lWid <= 0 Then lWid = 280
    If pxUm <= 0 Then pxUm = 40
    If fLens <= 0 Then fLens = 60
    If ovPct < 0 Or ovPct >= 0.5 Then ovPct = 0.05
    If reqTT <= 0 Then reqTT = 2#
    If bytePx <= 0 Then bytePx = 1#
    
    sensorW = CDbl(lRes) * lPitch / 1000#
    magM = lPitch / pxUm
    fovOne = Round(CDbl(lRes) * pxUm / 1000#, 1)
    fovTotal = Round(fovOne * (1# + (lCams - 1) * (1# - ovPct)), 1)
    wdMm = CLng(fLens * (1# + 1# / IIf(magM > 0#, magM, 0.01)))
    speedMmS = Round(lLen / reqTT, 1)
    lineRateKHz = Round(speedMmS / pxUm, 2)
    maxExpUs = Round(1000# / IIf(lineRateKHz > 0#, lineRateKHz, 1#), 1)
    bwMBs = Round(CDbl(lRes) * lineRateKHz * 1000# * bytePx / 1048576#, 1)
    ifRec = IIf(bwMBs <= 100#, "GigE", IIf(bwMBs <= 500#, "5GigE/CL-B", IIf(bwMBs <= 1000#, "10GigE/CXP-6", "CXP-12")))
    
    If lWid <= fovTotal * 0.95 Then
        stitchStatus = "PASS (" & Format(lWid / fovTotal * 100#, "0.0") & "%)"
    Else
        needCams = Int((lWid - fovOne * ovPct) / (fovOne * (1# - ovPct)) + 0.999)
        If needCams < 1 Then needCams = 1
        stitchStatus = U("\u9700\u589E\u81F3") & needCams & U("\u53F0")
    End If
    
    tbl.Cell(13, 2).Shape.TextFrame.TextRange.Text = fovOne & "mm | WD " & wdMm & "mm"
    tbl.Cell(14, 2).Shape.TextFrame.TextRange.Text = speedMmS & "mm/s | " & lineRateKHz & "kHz"
    tbl.Cell(15, 2).Shape.TextFrame.TextRange.Text = maxExpUs & "us | " & bwMBs & "MB/s"
    tbl.Cell(16, 2).Shape.TextFrame.TextRange.Text = stitchStatus & " | " & ifRec
    
    For i = sld.Shapes.Count To 1 Step -1
        Set shp = sld.Shapes(i)
        If Left(shp.Name, 12) = "DFM_OptElem_" Then shp.Delete
    Next i
    
    ' 1. Bottom-Left KPI Zone
    Dim bg As Shape, hdr As Shape, card As Shape
    Dim titles As Variant, vals As Variant
    Dim idx As Long, colK As Long, rowK As Long, kx As Single, ky As Single, kw As Single
    Set bg = sld.Shapes.AddShape(msoShapeRoundedRectangle, 20, 404, 290, 100)
    With bg: .Name = "DFM_OptElem_" & NextSeq(): .Adjustments(1) = 0.08: .Fill.ForeColor.RGB = C_SLATE_BG: .Line.ForeColor.RGB = C_BORDER_LT: .Line.Weight = 0.75: End With
    Set hdr = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 26, 408, 278, 18)
    With hdr: .Name = "DFM_OptElem_" & NextSeq(): .TextFrame.MarginTop = 0: .TextFrame.MarginBottom = 0
        .TextFrame.TextRange.Text = U("\u7EBF\u626B\u5149\u5B66 KPI \u6458\u8981 (\u5B9E\u65F6\u884C\u9891\u4E0E\u5E26\u5BBD\u8054\u52A8)")
        .TextFrame.TextRange.Font.Name = FONT_EN: .TextFrame.TextRange.Font.NameFarEast = FONT_CN
        .TextFrame.TextRange.Font.Size = 8.5: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = C_HDR_NAVY_TXT: End With
    titles = Array(U("\u7EBF\u626B\u76F8\u673A / \u955C\u5934"), U("\u5355\u673A FOV / \u62FC\u63A5\u5224\u5B9A"), U("\u9700\u6C42\u884C\u9891 / \u66DD\u5149\u4E0A\u9650"), U("\u5E26\u5BBD / \u63A8\u8350\u63A5\u53E3"))
    vals = Array(lName & "x" & lCams & " (" & fLens & "mm)", fovOne & "mm | " & stitchStatus, lineRateKHz & "kHz | <=" & maxExpUs & "us", bwMBs & "MB/s (" & ifRec & ")")
    kw = 132#
    For idx = 0 To 3
        colK = idx Mod 2: rowK = idx \ 2: kx = 28# + colK * (kw + 10#): ky = 428# + rowK * 36#
        Set card = sld.Shapes.AddShape(msoShapeRoundedRectangle, kx, ky, kw, 32#)
        With card
            .Name = "DFM_OptElem_" & NextSeq(): .Adjustments(1) = 0.08
            .Fill.ForeColor.RGB = IIf(idx = 1 And InStr(stitchStatus, "PASS") = 0, C_WARN_BG, C_ICE_BLUE)
            .Line.ForeColor.RGB = IIf(idx = 1 And InStr(stitchStatus, "PASS") = 0, C_WARN_RED, C_TECH_BLUE)
            .Line.Weight = 0.75
            .TextFrame.MarginLeft = 6: .TextFrame.MarginRight = 4: .TextFrame.MarginTop = 2: .TextFrame.MarginBottom = 2: .TextFrame.VerticalAnchor = msoAnchorMiddle
            With .TextFrame.TextRange
                .Text = titles(idx) & vbCrLf & vals(idx): .ParagraphFormat.Alignment = ppAlignLeft
                .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN
                .Paragraphs(1).Font.Size = 7: .Paragraphs(1).Font.Color.RGB = C_TEXT_MUTED
                .Paragraphs(2).Font.Size = 8: .Paragraphs(2).Font.Bold = msoTrue
                .Paragraphs(2).Font.Color.RGB = IIf(idx = 1 And InStr(stitchStatus, "PASS") = 0, C_WARN_RED, C_HDR_NAVY_TXT)
            End With
        End With
    Next idx
    
    ' 2. Top-Middle: Line-Scan Side View (Camera + Fan Ray + Motion Arrow)
    Dim ttl As Shape, pnl As Shape, cam As Shape, lens As Shape, ray As Shape, txt As Shape
    Dim cx As Single, cy As Single
    Set bg = sld.Shapes.AddShape(msoShapeRoundedRectangle, 322, 54, 320, 218)
    With bg: .Name = "DFM_OptElem_" & NextSeq(): .Adjustments(1) = 0.08: .Fill.ForeColor.RGB = C_SLATE_BG: .Line.ForeColor.RGB = C_BORDER_LT: .Line.Weight = 0.75: End With
    Set ttl = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 330, 58, 304, 22)
    With ttl: .Name = "DFM_OptElem_" & NextSeq()
        .TextFrame.TextRange.Text = U("\u7EBF\u626B\u5149\u8DEF\u4FA7\u89C6\u56FE (WD=") & wdMm & "mm, " & speedMmS & "mm/s)"
        .TextFrame.TextRange.Font.Name = FONT_EN: .TextFrame.TextRange.Font.NameFarEast = FONT_CN
        .TextFrame.TextRange.Font.Size = 9.5: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = C_HDR_NAVY_TXT: End With
    cx = 482#: cy = 232#
    Set cam = sld.Shapes.AddShape(msoShapeRectangle, cx - 14, 92, 28, 18)
    cam.Name = "DFM_OptElem_" & NextSeq(): cam.Fill.ForeColor.RGB = C_NAVY: cam.Line.Visible = msoFalse
    Set lens = sld.Shapes.AddShape(msoShapeRectangle, cx - 8, 110, 16, 8)
    lens.Name = "DFM_OptElem_" & NextSeq(): lens.Fill.ForeColor.RGB = C_TEXT_MUTED: lens.Line.Visible = msoFalse
    Set ray = sld.Shapes.AddConnector(msoConnectorStraight, cx, 118, cx - 64, cy)
    With ray: .Name = "DFM_OptElem_" & NextSeq(): .Line.ForeColor.RGB = C_TECH_BLUE: .Line.Weight = 1.25: .Line.DashStyle = msoLineDash: End With
    Set ray = sld.Shapes.AddConnector(msoConnectorStraight, cx, 118, cx + 64, cy)
    With ray: .Name = "DFM_OptElem_" & NextSeq(): .Line.ForeColor.RGB = C_TECH_BLUE: .Line.Weight = 1.25: .Line.DashStyle = msoLineDash: End With
    Set ray = sld.Shapes.AddConnector(msoConnectorStraight, cx, 118, cx, cy)
    With ray: .Name = "DFM_OptElem_" & NextSeq(): .Line.ForeColor.RGB = C_WARN_RED: .Line.Weight = 1.25: .Line.DashStyle = msoLineDash: End With
    Set pnl = sld.Shapes.AddShape(msoShapeRectangle, cx - 82, cy, 164, 14)
    With pnl: .Name = "DFM_OptElem_" & NextSeq(): .Fill.ForeColor.RGB = C_NAVY: .Line.Visible = msoFalse
        .TextFrame.VerticalAnchor = msoAnchorMiddle: .TextFrame.TextRange.Text = U("\u626B\u63CF\u65B9\u5411  -->  ") & lLen & "mm"
        .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter: .TextFrame.TextRange.Font.Size = 7.5: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = RGB(255, 255, 255): End With
    Set txt = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, cx + 22, 94, 130, 42)
    With txt: .Name = "DFM_OptElem_" & NextSeq()
        .TextFrame.TextRange.Text = lName & " x " & lCams & U("\u53F0 (f=") & fLens & "mm)" & vbCrLf & "WD: " & wdMm & " mm" & vbCrLf & U("\u884C\u9891: ") & lineRateKHz & " kHz"
        .TextFrame.TextRange.Font.Name = FONT_EN: .TextFrame.TextRange.Font.NameFarEast = FONT_CN: .TextFrame.TextRange.Font.Size = 8: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = C_WARN_RED: End With
    
    ' 3. Bottom-Middle: Line-Scan Lighting Layout
    Dim b1 As Shape, b2 As Shape, pill As Shape
    Set bg = sld.Shapes.AddShape(msoShapeRoundedRectangle, 322, 280, 320, 224)
    With bg: .Name = "DFM_OptElem_" & NextSeq(): .Adjustments(1) = 0.08: .Fill.ForeColor.RGB = C_SLATE_BG: .Line.ForeColor.RGB = C_BORDER_LT: .Line.Weight = 0.75: End With
    Set ttl = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 330, 284, 304, 22)
    With ttl: .Name = "DFM_OptElem_" & NextSeq()
        .TextFrame.TextRange.Text = U("\u7EBF\u626B\u5149\u6E90\u6392\u5E03\u793A\u610F (") & lightDesc & ")"
        .TextFrame.TextRange.Font.Name = FONT_EN: .TextFrame.TextRange.Font.NameFarEast = FONT_CN
        .TextFrame.TextRange.Font.Size = 9.5: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = C_HDR_NAVY_TXT: End With
    Set b1 = sld.Shapes.AddShape(msoShapeRectangle, 360, 340, 240, 10)
    b1.Name = "DFM_OptElem_" & NextSeq(): b1.Fill.ForeColor.RGB = RGB(250, 204, 21): b1.Line.ForeColor.RGB = C_BORDER_MD
    Set b2 = sld.Shapes.AddShape(msoShapeRectangle, 380, 374, 200, 14)
    With b2: .Name = "DFM_OptElem_" & NextSeq(): .Fill.ForeColor.RGB = C_TECH_BLUE: .Line.Visible = msoFalse
        .TextFrame.VerticalAnchor = msoAnchorMiddle: .TextFrame.TextRange.Text = U("\u88AB\u6D4B\u4EA7\u54C1 (\u5BBD ") & lWid & U("mm \u00D7 \u957F ") & lLen & "mm)"
        .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter: .TextFrame.TextRange.Font.Size = 7.5: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = RGB(255, 255, 255): End With
    Set b1 = sld.Shapes.AddShape(msoShapeRectangle, 360, 412, 240, 10)
    b1.Name = "DFM_OptElem_" & NextSeq(): b1.Fill.ForeColor.RGB = C_AMBER: b1.Line.ForeColor.RGB = C_BORDER_MD
    Set pill = sld.Shapes.AddShape(msoShapeRoundedRectangle, 332, 466, 300, 26)
    With pill: .Name = "DFM_OptElem_" & NextSeq(): .Adjustments(1) = 0.08: .Fill.ForeColor.RGB = C_ICE_BLUE: .Line.ForeColor.RGB = C_BORDER_LT: .Line.Weight = 0.75
        .TextFrame.VerticalAnchor = msoAnchorMiddle: .TextFrame.TextRange.Text = U("\u673A\u6784\u51C0\u7A7A(D1/H1/H2): ") & d1h1h2 & " mm"
        .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter: .TextFrame.TextRange.Font.Name = FONT_EN: .TextFrame.TextRange.Font.NameFarEast = FONT_CN
        .TextFrame.TextRange.Font.Size = 8: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = C_WARN_RED: End With
    
    ' 4. Top-Right: Line-Scan Multi-Camera Top View (with FOV dividers)
    Dim lbl As Shape, divLn As Shape, cir As Shape
    Dim px0 As Single, py0 As Single, pw As Single, ph As Single, camX As Single
    Set bg = sld.Shapes.AddShape(msoShapeRoundedRectangle, 654, 54, 286, 266)
    With bg: .Name = "DFM_OptElem_" & NextSeq(): .Adjustments(1) = 0.08: .Fill.ForeColor.RGB = C_SLATE_BG: .Line.ForeColor.RGB = C_BORDER_LT: .Line.Weight = 0.75: End With
    Set lbl = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 662, 58, 270, 52)
    With lbl: .Name = "DFM_OptElem_" & NextSeq(): .TextFrame.MarginTop = 1: .TextFrame.MarginBottom = 1
        With .TextFrame.TextRange
            .Text = U("\u7EBF\u626B\u76F8\u673A\u5206\u5E03\u4FEF\u89C6\u56FE (") & lCams & U(" \u53F0\u62FC\u63A5\u8986\u76D6)") & vbCrLf & _
                    U("\u5355\u673AFOV:") & fovOne & U("mm | \u603BFOV:") & fovTotal & U("mm | \u91CD\u53E0:") & Format(ovPct * 100#, "0") & "%" & vbCrLf & _
                    U("\u7CBE\u5EA6:") & pxUm & U("um/px | \u500D\u7387M:") & Format(magM, "0.000")
            .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN: .Font.Size = 7.5: .Font.Color.RGB = C_TEXT_MAIN
            .Paragraphs(1).Font.Size = 9: .Paragraphs(1).Font.Bold = msoTrue: .Paragraphs(1).Font.Color.RGB = C_HDR_NAVY_TXT
        End With
    End With
    px0 = 714#: py0 = 138#: pw = 166#: ph = 136#
    Set pnl = sld.Shapes.AddShape(msoShapeRectangle, px0, py0, pw, ph)
    pnl.Name = "DFM_OptElem_" & NextSeq(): pnl.Fill.ForeColor.RGB = C_TECH_BLUE: pnl.Line.ForeColor.RGB = C_NAVY: pnl.Line.Weight = 1.25
    ' Scan line across center
    Set divLn = sld.Shapes.AddConnector(msoConnectorStraight, px0 - 6, py0 + ph / 2, px0 + pw + 6, py0 + ph / 2)
    With divLn: .Name = "DFM_OptElem_" & NextSeq(): .Line.ForeColor.RGB = C_WARN_RED: .Line.Weight = 1.5: End With
    If lCams >= 2 Then
        For i = 1 To lCams - 1
            camX = px0 + pw * (i / lCams)
            Set divLn = sld.Shapes.AddConnector(msoConnectorStraight, camX, py0, camX, py0 + ph)
            With divLn: .Name = "DFM_OptElem_" & NextSeq(): .Line.ForeColor.RGB = RGB(255, 255, 255): .Line.Weight = 1#: .Line.DashStyle = msoLineDash: End With
        Next i
    End If
    For i = 1 To lCams
        camX = px0 + pw * ((i - 0.5) / lCams)
        Set cir = sld.Shapes.AddShape(msoShapeRoundedRectangle, camX - 18, py0 + ph / 2 - 12, 36, 24)
        With cir: .Name = "DFM_OptElem_" & NextSeq(): .Adjustments(1) = 0.2: .Fill.ForeColor.RGB = RGB(255, 255, 255): .Line.ForeColor.RGB = C_NAVY: .Line.Weight = 1.5
            .TextFrame.MarginLeft = 0: .TextFrame.MarginRight = 0: .TextFrame.VerticalAnchor = msoAnchorMiddle
            .TextFrame.TextRange.Text = lName: .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
            .TextFrame.TextRange.Font.Size = 7: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = C_NAVY: End With
    Next i
    
    ' 5. Bottom-Right: Line-Scan Comparison Matrix
    Dim matShp As Shape, mat As Table, r As Long, c As Long, rowsArr As Variant
    Set bg = sld.Shapes.AddShape(msoShapeRoundedRectangle, 654, 328, 286, 176)
    With bg: .Name = "DFM_OptElem_" & NextSeq(): .Adjustments(1) = 0.08: .Fill.ForeColor.RGB = C_ICE_BLUE: .Line.ForeColor.RGB = C_TECH_BLUE: .Line.Weight = 1#: End With
    Set ttl = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 662, 332, 270, 24)
    With ttl: .Name = "DFM_OptElem_" & NextSeq()
        .TextFrame.TextRange.Text = U("\u7EBF\u626B\u9009\u578B\u901F\u67E5\u5BF9\u6BD4\u77E9\u9635 (4K/8K/16K)")
        .TextFrame.TextRange.Font.Name = FONT_EN: .TextFrame.TextRange.Font.NameFarEast = FONT_CN
        .TextFrame.TextRange.Font.Size = 9.5: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = C_HDR_NAVY_TXT: End With
    Set matShp = sld.Shapes.AddTable(4, 4, 662, 358, 270, 138)
    matShp.Name = "DFM_OptElem_" & NextSeq()
    Set mat = matShp.Table
    rowsArr = Array( _
        Array(U("\u89C4\u683C/\u53F0\u6570"), U("\u7CBE\u5EA6/FOV"), U("\u884C\u9891/\u5E26\u5BBD"), U("\u63A8\u8350\u63A5\u53E3")), _
        Array(U("\u5F53\u524D ") & lName & "x" & lCams, pxUm & "um" & vbCrLf & fovTotal & "mm", lineRateKHz & "kHz" & vbCrLf & bwMBs & "MB/s", ifRec & vbCrLf & "WD " & wdMm), _
        Array("8K x 1" & vbCrLf & "(3.75um)", "40um" & vbCrLf & "327.7mm", "5.6kHz" & vbCrLf & "44MB/s", "GigE" & vbCrLf & "WD 700"), _
        Array("16K x 1" & vbCrLf & "(3.50um)", "20um" & vbCrLf & "327.7mm", "11.3kHz" & vbCrLf & "176MB/s", "5GigE" & vbCrLf & "WD 403") _
    )
    For r = 0 To 3
        For c = 1 To 4
            mat.Cell(r + 1, c).Shape.TextFrame.TextRange.Text = rowsArr(r)(c - 1)
        Next c
    Next r
    FormatStandardTable mat
    mat.Columns(1).Width = 72#: mat.Columns(2).Width = 66#: mat.Columns(3).Width = 66#: mat.Columns(4).Width = 66#
    For r = 1 To 4
        mat.Rows(r).Height = IIf(r = 1, 22#, 38#)
        For c = 1 To 4
            With mat.Cell(r, c).Shape
                .TextFrame.MarginLeft = 2: .TextFrame.MarginRight = 2: .TextFrame.MarginTop = 2: .TextFrame.MarginBottom = 2
                .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
                .TextFrame.TextRange.Font.Size = IIf(r = 1, 7.5, 7#)
                If r = 2 Then
                    .Fill.ForeColor.RGB = RGB(254, 249, 195): .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = C_HDR_NAVY_TXT
                End If
            End With
        Next c
    Next r
End Sub

Private Sub DrawBottomLeftKPIZone(ByRef sld As Slide, ByVal fMain As Double, ByVal wdMainMin As Long, ByVal wdMainMax As Long, _
                                  ByVal wdSideMin As Long, ByVal wdSideMax As Long, Optional ByVal mapRatio As Double = 3.7, Optional ByVal mainCamName As String = "151M")
    Dim bg As Shape, hdr As Shape, card As Shape
    Dim titles As Variant, vals As Variant
    Dim idx As Long, colK As Long, rowK As Long, kx As Single, ky As Single, kw As Single
    Dim mapTxt As String
    
    mapTxt = Format(mapRatio, "0.00") & " : 1" & IIf(mapRatio < 3#, U(" (\u4E0D\u8DB33:1!)"), "")
    
    Set bg = sld.Shapes.AddShape(msoShapeRoundedRectangle, 20, 404, 290, 100)
    With bg
        .Name = "DFM_OptElem_" & NextSeq(): .Adjustments(1) = 0.08
        .Fill.ForeColor.RGB = C_SLATE_BG: .Line.ForeColor.RGB = C_BORDER_LT: .Line.Weight = 0.75
    End With
    
    Set hdr = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 26, 408, 278, 18)
    With hdr
        .Name = "DFM_OptElem_" & NextSeq()
        .TextFrame.MarginTop = 0: .TextFrame.MarginBottom = 0
        .TextFrame.TextRange.Text = U("\u6838\u5FC3\u5149\u5B66 KPI \u6458\u8981 (\u771F\u5B9E\u9776\u9762\u8054\u52A8)")
        .TextFrame.TextRange.Font.Name = FONT_EN: .TextFrame.TextRange.Font.NameFarEast = FONT_CN
        .TextFrame.TextRange.Font.Size = 8.5: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = C_HDR_NAVY_TXT
    End With
    
    titles = Array(U("\u4E3B\u76F8\u673A / \u955C\u5934"), U("\u5B9E\u6D4B Mapping \u6BD4\u4F8B"), U("\u4E3B\u76F8\u673A WD \u884C\u7A0B"), U("\u4FA7\u76F8\u673A WD (\u542B8%\u91CD\u53E0)"))
    vals = Array(mainCamName & " (" & fMain & "mm)", mapTxt, wdMainMin & "~" & wdMainMax & " mm", wdSideMin & "~" & wdSideMax & " mm")
    kw = 132#
    For idx = 0 To 3
        colK = idx Mod 2
        rowK = idx \ 2
        kx = 28# + colK * (kw + 10#)
        ky = 428# + rowK * 36#
        Set card = sld.Shapes.AddShape(msoShapeRoundedRectangle, kx, ky, kw, 32#)
        With card
            .Name = "DFM_OptElem_" & NextSeq(): .Adjustments(1) = 0.08
            .Fill.ForeColor.RGB = IIf((idx = 1 And mapRatio < 3#) Or (idx = 3 And wdSideMin < 120), C_WARN_BG, C_ICE_BLUE)
            .Line.ForeColor.RGB = IIf((idx = 1 And mapRatio < 3#) Or (idx = 3 And wdSideMin < 120), C_WARN_RED, C_TECH_BLUE)
            .Line.Weight = 0.75
            .TextFrame.MarginLeft = 6: .TextFrame.MarginRight = 4: .TextFrame.MarginTop = 2: .TextFrame.MarginBottom = 2
            .TextFrame.VerticalAnchor = msoAnchorMiddle
            With .TextFrame.TextRange
                .Text = titles(idx) & vbCrLf & vals(idx)
                .ParagraphFormat.Alignment = ppAlignLeft
                .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN
                .Paragraphs(1).Font.Size = 7: .Paragraphs(1).Font.Color.RGB = C_TEXT_MUTED
                .Paragraphs(2).Font.Size = 8.5: .Paragraphs(2).Font.Bold = msoTrue
                .Paragraphs(2).Font.Color.RGB = IIf((idx = 1 And mapRatio < 3#) Or (idx = 3 And wdSideMin < 120), C_WARN_RED, C_HDR_NAVY_TXT)
            End With
        End With
    Next idx
End Sub

Private Sub DrawOpticalEnvelopeZone(ByRef sld As Slide, ByVal fMain As Double, ByVal fSide As Double, _
                                    ByVal wdMainMin As Long, ByVal wdMainMax As Long, _
                                    ByVal wdSideMin As Long, ByVal wdSideMax As Long, _
                                    ByVal aMin As Double, ByVal aMax As Double, ByVal aMid As Double, _
                                    ByVal auxCams As Long, ByVal prodInch As String, ByVal resStr As String, _
                                    Optional ByVal mainCamName As String = "151M", Optional ByVal mainCams As Long = 1)
    Dim bg As Shape, ttl As Shape, pnl As Shape, cam As Shape, lens As Shape, ray As Shape, txt As Shape
    Dim cx As Single, cy As Single, radMid As Double, radMin As Double, radMax As Double, radAux As Double
    Dim sx As Single, sy As Single, lx As Single, ly As Single, ax As Single, ay As Single
    Dim mIdx As Long, mX As Single
    
    Set bg = sld.Shapes.AddShape(msoShapeRoundedRectangle, 322, 54, 320, 218)
    With bg
        .Name = "DFM_OptElem_" & NextSeq(): .Adjustments(1) = 0.08
        .Fill.ForeColor.RGB = C_SLATE_BG: .Line.ForeColor.RGB = C_BORDER_LT: .Line.Weight = 0.75
    End With
    
    Set ttl = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 330, 58, 304, 22)
    With ttl
        .Name = "DFM_OptElem_" & NextSeq()
        .TextFrame.TextRange.Text = U("\u5149\u8DEF\u89D2\u5EA6\u5305\u7EDC\u4E0E WD \u884C\u7A0B\u56FE (\u03B1=") & aMin & U("\u00B0~") & aMax & U("\u00B0, SAM ") & fSide & "mm)"
        .TextFrame.TextRange.Font.Name = FONT_EN: .TextFrame.TextRange.Font.NameFarEast = FONT_CN
        .TextFrame.TextRange.Font.Size = 9.5: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = C_HDR_NAVY_TXT
    End With
    
    cx = 486#: cy = 240#
    Set pnl = sld.Shapes.AddShape(msoShapeTrapezoid, cx - 72, cy, 144, 20)
    With pnl
        .Name = "DFM_OptElem_" & NextSeq(): .Adjustments(1) = 0.08
        .Fill.ForeColor.RGB = C_NAVY: .Line.ForeColor.RGB = C_TECH_BLUE: .Line.Weight = 1.2
        .TextFrame.VerticalAnchor = msoAnchorMiddle
        .TextFrame.TextRange.Text = prodInch & " | " & resStr
        .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
        .TextFrame.TextRange.Font.Size = 7.5: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = RGB(255, 255, 255)
    End With
    
    ' Main Camera(s)
    If mainCams <= 1 Then
        Set cam = sld.Shapes.AddShape(msoShapeRectangle, cx - 12, 92, 24, 18)
        cam.Name = "DFM_OptElem_" & NextSeq(): cam.Fill.ForeColor.RGB = C_NAVY: cam.Line.Visible = msoFalse
        Set lens = sld.Shapes.AddShape(msoShapeRectangle, cx - 7, 110, 14, 7)
        lens.Name = "DFM_OptElem_" & NextSeq(): lens.Fill.ForeColor.RGB = C_TEXT_MUTED: lens.Line.Visible = msoFalse
        Set ray = sld.Shapes.AddConnector(msoConnectorStraight, cx, 117, cx, cy)
        With ray: .Name = "DFM_OptElem_" & NextSeq(): .Line.ForeColor.RGB = C_WARN_RED: .Line.Weight = 1.4: .Line.DashStyle = msoLineDash: End With
    Else
        For mIdx = 1 To IIf(mainCams > 3, 3, mainCams)
            mX = cx - 22# + (mIdx - 1) * (44# / IIf(mainCams > 3, 2, mainCams - 1))
            Set cam = sld.Shapes.AddShape(msoShapeRectangle, mX - 9, 92, 18, 16)
            cam.Name = "DFM_OptElem_" & NextSeq(): cam.Fill.ForeColor.RGB = C_NAVY: cam.Line.Visible = msoFalse
            Set lens = sld.Shapes.AddShape(msoShapeRectangle, mX - 5, 108, 10, 6)
            lens.Name = "DFM_OptElem_" & NextSeq(): lens.Fill.ForeColor.RGB = C_TEXT_MUTED: lens.Line.Visible = msoFalse
            Set ray = sld.Shapes.AddConnector(msoConnectorStraight, mX, 114, mX, cy)
            With ray: .Name = "DFM_OptElem_" & NextSeq(): .Line.ForeColor.RGB = C_WARN_RED: .Line.Weight = 1.2: .Line.DashStyle = msoLineDash: End With
        Next mIdx
    End If
    
    Set txt = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, cx + 26, 90, 125, 34)
    With txt
        .Name = "DFM_OptElem_" & NextSeq()
        With .TextFrame.TextRange
            .Text = mainCamName & IIf(mainCams > 1, "x" & mainCams, "") & U(" \u4E3B\u76F8\u673A (") & fMain & "mm)" & vbCrLf & "WD: " & wdMainMin & "~" & wdMainMax & " mm"
            .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN: .Font.Size = 7.8: .Font.Bold = msoTrue: .Font.Color.RGB = C_WARN_RED
        End With
    End With
    
    radMid = aMid * 3.14159265 / 180#
    sx = cx - 102# * Cos(radMid): sy = cy - 102# * Sin(radMid)
    Set ray = sld.Shapes.AddConnector(msoConnectorStraight, sx, sy, cx, cy)
    With ray: .Name = "DFM_OptElem_" & NextSeq(): .Line.ForeColor.RGB = C_WARN_RED: .Line.Weight = 1.4: .Line.DashStyle = msoLineDash: End With
    Set cam = sld.Shapes.AddShape(msoShapeRectangle, sx - 10, sy - 14, 20, 28)
    cam.Name = "DFM_OptElem_" & NextSeq(): cam.Fill.ForeColor.RGB = C_TECH_BLUE: cam.Line.Visible = msoFalse: cam.Rotation = 90 - aMid
    
    sx = cx + 102# * Cos(radMid): sy = cy - 102# * Sin(radMid)
    Set ray = sld.Shapes.AddConnector(msoConnectorStraight, sx, sy, cx, cy)
    With ray: .Name = "DFM_OptElem_" & NextSeq(): .Line.ForeColor.RGB = C_WARN_RED: .Line.Weight = 1.4: .Line.DashStyle = msoLineDash: End With
    Set cam = sld.Shapes.AddShape(msoShapeRectangle, sx - 10, sy - 14, 20, 28)
    cam.Name = "DFM_OptElem_" & NextSeq(): cam.Fill.ForeColor.RGB = C_TECH_BLUE: cam.Line.Visible = msoFalse: cam.Rotation = -(90 - aMid)
    
    radMin = aMin * 3.14159265 / 180#
    lx = cx - 114# * Cos(radMin): ly = cy - 114# * Sin(radMin)
    Set ray = sld.Shapes.AddConnector(msoConnectorStraight, lx, ly, cx, cy)
    With ray: .Name = "DFM_OptElem_" & NextSeq(): .Line.ForeColor.RGB = C_BORDER_MD: .Line.Weight = 0.9: .Line.DashStyle = msoLineDash: End With
    radMax = aMax * 3.14159265 / 180#
    lx = cx - 114# * Cos(radMax): ly = cy - 114# * Sin(radMax)
    Set ray = sld.Shapes.AddConnector(msoConnectorStraight, lx, ly, cx, cy)
    With ray: .Name = "DFM_OptElem_" & NextSeq(): .Line.ForeColor.RGB = C_BORDER_MD: .Line.Weight = 0.9: .Line.DashStyle = msoLineDash: End With
    
    ' Aux Camera(s): 1 on left, >=2 symmetric left & right
    If auxCams >= 1 Then
        radAux = 67# * 3.14159265 / 180#
        ax = cx - 96# * Cos(radAux): ay = cy - 96# * Sin(radAux)
        Set ray = sld.Shapes.AddConnector(msoConnectorStraight, ax, ay, cx, cy)
        With ray: .Name = "DFM_OptElem_" & NextSeq(): .Line.ForeColor.RGB = RGB(88, 86, 214): .Line.Weight = 1.2: .Line.DashStyle = msoLineDash: End With
        Set cam = sld.Shapes.AddShape(msoShapeRectangle, ax - 8, ay - 11, 16, 22)
        cam.Name = "DFM_OptElem_" & NextSeq(): cam.Fill.ForeColor.RGB = RGB(88, 86, 214): cam.Line.Visible = msoFalse: cam.Rotation = -23
    End If
    If auxCams >= 2 Then
        radAux = 67# * 3.14159265 / 180#
        ax = cx + 96# * Cos(radAux): ay = cy - 96# * Sin(radAux)
        Set ray = sld.Shapes.AddConnector(msoConnectorStraight, ax, ay, cx, cy)
        With ray: .Name = "DFM_OptElem_" & NextSeq(): .Line.ForeColor.RGB = RGB(88, 86, 214): .Line.Weight = 1.2: .Line.DashStyle = msoLineDash: End With
        Set cam = sld.Shapes.AddShape(msoShapeRectangle, ax - 8, ay - 11, 16, 22)
        cam.Name = "DFM_OptElem_" & NextSeq(): cam.Fill.ForeColor.RGB = RGB(88, 86, 214): cam.Line.Visible = msoFalse: cam.Rotation = 23
    End If
    
    Set txt = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 330, 212, 130, 36)
    With txt
        .Name = "DFM_OptElem_" & NextSeq()
        With .TextFrame.TextRange
            .Text = U("\u4FA7\u76F8\u673A \u03B1=") & aMin & U("\u00B0~") & aMax & U("\u00B0") & vbCrLf & U("\u4FA7 WD: ") & wdSideMin & "~" & wdSideMax & "mm"
            .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN: .Font.Size = 8: .Font.Bold = msoTrue: .Font.Color.RGB = C_WARN_RED
        End With
    End With
End Sub

Private Sub DrawLightingThreeViewsZone(ByRef sld As Slide, ByVal prodInch As String, ByVal resStr As String, _
                                       ByVal barTop As Long, ByVal barSide As Long, ByVal d1h1h2 As String)
    Dim bg As Shape, ttl As Shape, b1 As Shape, b2 As Shape, b3 As Shape, stg As Shape, scr As Shape, lbl As Shape, pill As Shape
    
    Set bg = sld.Shapes.AddShape(msoShapeRoundedRectangle, 322, 280, 320, 224)
    With bg
        .Name = "DFM_OptElem_" & NextSeq(): .Adjustments(1) = 0.08
        .Fill.ForeColor.RGB = C_SLATE_BG: .Line.ForeColor.RGB = C_BORDER_LT: .Line.Weight = 0.75
    End With
    
    Set ttl = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 330, 284, 304, 22)
    With ttl
        .Name = "DFM_OptElem_" & NextSeq()
        .TextFrame.TextRange.Text = U("\u5149\u6E90\u6392\u5E03\u4E09\u89C6\u56FE (\u6761\u5149 = \u6700\u5927\u8FB9 + 50mm)")
        .TextFrame.TextRange.Font.Name = FONT_EN: .TextFrame.TextRange.Font.NameFarEast = FONT_CN
        .TextFrame.TextRange.Font.Size = 9.5: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = C_HDR_NAVY_TXT
    End With
    
    Set b1 = sld.Shapes.AddShape(msoShapeRectangle, 366, 332, 92, 7)
    b1.Name = "DFM_OptElem_" & NextSeq(): b1.Fill.ForeColor.RGB = RGB(250, 204, 21): b1.Line.ForeColor.RGB = C_NAVY
    Set b2 = sld.Shapes.AddShape(msoShapeRectangle, 355, 344, 7, 76)
    b2.Name = "DFM_OptElem_" & NextSeq(): b2.Fill.ForeColor.RGB = RGB(250, 204, 21): b2.Line.ForeColor.RGB = C_NAVY
    Set b3 = sld.Shapes.AddShape(msoShapeRectangle, 462, 344, 7, 76)
    b3.Name = "DFM_OptElem_" & NextSeq(): b3.Fill.ForeColor.RGB = RGB(250, 204, 21): b3.Line.ForeColor.RGB = C_NAVY
    
    Set lbl = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 376, 314, 72, 18)
    With lbl: .Name = "DFM_OptElem_" & NextSeq(): .TextFrame.TextRange.Text = barTop & "mm"
        .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
        .TextFrame.TextRange.Font.Size = 8: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = C_NAVY: End With
    Set lbl = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 326, 372, 28, 22)
    With lbl: .Name = "DFM_OptElem_" & NextSeq(): .TextFrame.TextRange.Text = CStr(barSide)
        .TextFrame.TextRange.Font.Size = 7.5: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = C_NAVY: End With
    
    Set stg = sld.Shapes.AddShape(msoShapeRectangle, 366, 344, 92, 76)
    stg.Name = "DFM_OptElem_" & NextSeq(): stg.Fill.ForeColor.RGB = C_TECH_BLUE: stg.Line.ForeColor.RGB = C_NAVY
    Set scr = sld.Shapes.AddShape(msoShapeRectangle, 378, 359, 68, 46)
    With scr
        .Name = "DFM_OptElem_" & NextSeq()
        .Fill.ForeColor.RGB = C_NAVY: .Line.Visible = msoFalse
        .TextFrame.VerticalAnchor = msoAnchorMiddle
        .TextFrame.TextRange.Text = prodInch & vbCrLf & resStr
        .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
        .TextFrame.TextRange.Font.Name = FONT_EN: .TextFrame.TextRange.Font.NameFarEast = FONT_CN
        .TextFrame.TextRange.Font.Size = 7.5: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = RGB(255, 255, 255)
    End With
    Set lbl = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 344, 424, 136, 18)
    With lbl: .Name = "DFM_OptElem_" & NextSeq(): .TextFrame.TextRange.Text = U("\u5149\u6E90\u4FEF\u89C6\u56FE(\u4E0B\u4FA7:\u538B\u63A5\u907F\u8BA9)")
        .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
        .TextFrame.TextRange.Font.Size = 8: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = C_TEXT_MAIN: End With
    
    Set b1 = sld.Shapes.AddShape(msoShapeRectangle, 492, 336, 78, 7)
    b1.Name = "DFM_OptElem_" & NextSeq(): b1.Fill.ForeColor.RGB = RGB(250, 204, 21): b1.Line.ForeColor.RGB = C_NAVY
    Set b2 = sld.Shapes.AddShape(msoShapeRectangle, 492, 360, 78, 6)
    b2.Name = "DFM_OptElem_" & NextSeq(): b2.Fill.ForeColor.RGB = C_TECH_BLUE: b2.Line.ForeColor.RGB = C_NAVY
    Set lbl = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 574, 332, 62, 36)
    With lbl: .Name = "DFM_OptElem_" & NextSeq(): .TextFrame.TextRange.Text = U("\u8D85\u8584\u4FA7\u5149\u6E90") & vbCrLf & U("\u5C4F\u5E55 (H1)"): .TextFrame.TextRange.Font.Size = 7.5: .TextFrame.TextRange.Font.Color.RGB = C_TEXT_MAIN: End With
    
    Set b1 = sld.Shapes.AddShape(msoShapeRectangle, 492, 396, 78, 6)
    b1.Name = "DFM_OptElem_" & NextSeq(): b1.Fill.ForeColor.RGB = C_TECH_BLUE: b1.Line.ForeColor.RGB = C_NAVY
    Set b2 = sld.Shapes.AddShape(msoShapeRectangle, 492, 418, 78, 9)
    b2.Name = "DFM_OptElem_" & NextSeq(): b2.Fill.ForeColor.RGB = C_AMBER: b2.Line.ForeColor.RGB = C_NAVY
    Set lbl = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 574, 394, 62, 36)
    With lbl: .Name = "DFM_OptElem_" & NextSeq(): .TextFrame.TextRange.Text = U("\u5C4F\u5E55") & vbCrLf & U("\u80CC\u5149\u6E90 (H2)"): .TextFrame.TextRange.Font.Size = 7.5: .TextFrame.TextRange.Font.Color.RGB = C_TEXT_MAIN: End With
    
    Set pill = sld.Shapes.AddShape(msoShapeRoundedRectangle, 332, 470, 300, 26)
    With pill
        .Name = "DFM_OptElem_" & NextSeq(): .Adjustments(1) = 0.08
        .Fill.ForeColor.RGB = C_ICE_BLUE: .Line.ForeColor.RGB = C_BORDER_LT: .Line.Weight = 0.75
        .TextFrame.VerticalAnchor = msoAnchorMiddle
        .TextFrame.TextRange.Text = U("\u673A\u6784\u51C0\u7A7A(D1/H1/H2): ") & d1h1h2 & " mm"
        .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
        .TextFrame.TextRange.Font.Name = FONT_EN: .TextFrame.TextRange.Font.NameFarEast = FONT_CN
        .TextFrame.TextRange.Font.Size = 8: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = C_WARN_RED
    End With
End Sub

Private Sub DrawCameraTopViewZone(ByRef sld As Slide, ByVal longCams As Long, ByVal shortCams As Long, ByVal auxCams As Long, _
                                    ByVal fovLong As Double, ByVal fovShort As Double, ByVal resAuxH As Double, ByVal fMain As Double, _
                                    Optional ByVal mainCamName As String = "151M", Optional ByVal mainCams As Long = 1)
    Dim bg As Shape, lbl As Shape, pnl As Shape, divLn As Shape, cir As Shape
    Dim px0 As Single, py0 As Single, pw As Single, ph As Single
    Dim i As Long, sideIdx As Long, cx As Single, cy As Single, auxX As Single, auxY As Single
    
    Set bg = sld.Shapes.AddShape(msoShapeRoundedRectangle, 654, 54, 286, 266)
    With bg
        .Name = "DFM_OptElem_" & NextSeq(): .Adjustments(1) = 0.08
        .Fill.ForeColor.RGB = C_SLATE_BG: .Line.ForeColor.RGB = C_BORDER_LT: .Line.Weight = 0.75
    End With
    
    Set lbl = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 662, 58, 270, 56)
    With lbl
        .Name = "DFM_OptElem_" & NextSeq()
        .TextFrame.MarginTop = 1: .TextFrame.MarginBottom = 1
        With .TextFrame.TextRange
            .Text = U("\u76F8\u673A\u5206\u5E03\u4FEF\u89C6\u56FE (\u957F 1/") & IIf(longCams > 0, longCams, 1) & U(" | \u77ED 1/") & IIf(shortCams > 0, shortCams, 1) & " FOV)" & vbCrLf & _
                    U("\u957F\u8FB9:") & longCams & U("\u53F0 (\u5355FOV ") & fovLong & U("mm) | \u77ED\u8FB9:") & shortCams & U("\u53F0 (\u5355FOV ") & fovShort & "mm)" & vbCrLf & _
                    U("\u8F85\u52A9:") & auxCams & U("\u53F0(") & resAuxH & U(") | \u4E3B\u76F8\u673A:") & mainCams & U("\u53F0 ") & mainCamName & "(" & fMain & "mm)"
            .ParagraphFormat.SpaceAfter = 1
            .Font.Name = FONT_EN: .Font.NameFarEast = FONT_CN: .Font.Size = 7.5: .Font.Color.RGB = C_TEXT_MAIN
            .Paragraphs(1).Font.Size = 9: .Paragraphs(1).Font.Bold = msoTrue: .Paragraphs(1).Font.Color.RGB = C_HDR_NAVY_TXT
        End With
    End With
    
    px0 = 724#: py0 = 134#: pw = 146#: ph = 136#
    Set pnl = sld.Shapes.AddShape(msoShapeRectangle, px0, py0, pw, ph)
    pnl.Name = "DFM_OptElem_" & NextSeq(): pnl.Fill.ForeColor.RGB = C_TECH_BLUE: pnl.Line.ForeColor.RGB = C_NAVY: pnl.Line.Weight = 1.5
    
    ' Long-edge vertical FOV divider lines
    If longCams >= 2 Then
        For i = 1 To longCams - 1
            cx = px0 + pw * (i / longCams)
            Set divLn = sld.Shapes.AddConnector(msoConnectorStraight, cx, py0, cx, py0 + ph)
            With divLn: .Name = "DFM_OptElem_" & NextSeq(): .Line.ForeColor.RGB = RGB(255, 255, 255): .Line.Weight = 1#: .Line.DashStyle = msoLineDash: End With
        Next i
    End If
    
    ' Short-edge horizontal FOV divider lines (v10.2 fix)
    If shortCams >= 2 Then
        For i = 1 To shortCams - 1
            cy = py0 + ph * (i / shortCams)
            Set divLn = sld.Shapes.AddConnector(msoConnectorStraight, px0, cy, px0 + pw, cy)
            With divLn: .Name = "DFM_OptElem_" & NextSeq(): .Line.ForeColor.RGB = RGB(255, 255, 255): .Line.Weight = 1#: .Line.DashStyle = msoLineDash: End With
        Next i
    End If
    
    ' Main Camera(s) circles evenly distributed across center
    For i = 1 To mainCams
        cx = px0 + pw * ((i - 0.5) / mainCams)
        cy = py0 + ph / 2#
        Set cir = sld.Shapes.AddShape(msoShapeOval, cx - 15, cy - 15, 30, 30)
        With cir
            .Name = "DFM_OptElem_" & NextSeq(): .Fill.ForeColor.RGB = RGB(255, 255, 255): .Line.ForeColor.RGB = C_NAVY: .Line.Weight = 1.75
            .TextFrame.MarginLeft = 0: .TextFrame.MarginRight = 0: .TextFrame.VerticalAnchor = msoAnchorMiddle
            .TextFrame.TextRange.Text = mainCamName: .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
            .TextFrame.TextRange.Font.Size = 6.5: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = C_NAVY
        End With
    Next i
    
    ' Aux Camera(s) circles: display ALL auxCams clearly (v10.2 fix)
    If auxCams > 0 Then
        For i = 1 To auxCams
            auxX = px0 + pw * ((i - 0.5) / auxCams)
            auxY = py0 + ph * 0.78
            If auxCams = 1 And mainCams = 1 Then
                auxX = px0 + pw / 2# + 28#
                auxY = py0 + ph / 2#
            End If
            Set cir = sld.Shapes.AddShape(msoShapeOval, auxX - 10, auxY - 10, 20, 20)
            With cir
                .Name = "DFM_OptElem_" & NextSeq(): .Fill.ForeColor.RGB = RGB(255, 255, 255): .Line.ForeColor.RGB = RGB(88, 86, 214): .Line.Weight = 1.5
                .TextFrame.MarginLeft = 0: .TextFrame.MarginRight = 0: .TextFrame.VerticalAnchor = msoAnchorMiddle
                .TextFrame.TextRange.Text = U("\u8F85") & IIf(auxCams > 1, CStr(i), ""): .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
                .TextFrame.TextRange.Font.Size = 6.5: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = RGB(88, 86, 214)
            End With
        Next i
    End If
    
    If longCams > 0 Then
        For i = 1 To longCams
            cx = px0 + pw * ((i - 0.5) / longCams)
            cy = py0 - 5#
            Set cir = sld.Shapes.AddShape(msoShapeOval, cx - 10, cy - 10, 20, 20)
            With cir
                .Name = "DFM_OptElem_" & NextSeq(): .Fill.ForeColor.RGB = RGB(255, 255, 255): .Line.ForeColor.RGB = C_TECH_BLUE: .Line.Weight = 1.5
                .TextFrame.MarginLeft = 0: .TextFrame.MarginRight = 0: .TextFrame.VerticalAnchor = msoAnchorMiddle
                .TextFrame.TextRange.Text = U("\u4FA7"): .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
                .TextFrame.TextRange.Font.Size = 6.5: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = C_TECH_BLUE
            End With
        Next i
    End If
    
    If shortCams > 0 Then
        For i = 1 To shortCams
            cy = py0 + ph * ((i - 0.5) / shortCams)
            For sideIdx = 0 To 1
                cx = IIf(sideIdx = 0, px0 - 5#, px0 + pw + 5#)
                Set cir = sld.Shapes.AddShape(msoShapeOval, cx - 10, cy - 10, 20, 20)
                With cir
                    .Name = "DFM_OptElem_" & NextSeq(): .Fill.ForeColor.RGB = RGB(255, 255, 255): .Line.ForeColor.RGB = C_TECH_BLUE: .Line.Weight = 1.5
                    .TextFrame.MarginLeft = 0: .TextFrame.MarginRight = 0: .TextFrame.VerticalAnchor = msoAnchorMiddle
                    .TextFrame.TextRange.Text = U("\u4FA7"): .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
                    .TextFrame.TextRange.Font.Size = 6.5: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = C_TECH_BLUE
                End With
            Next sideIdx
        Next i
    End If
End Sub

Private Sub DrawComparisonMatrixZone(ByRef sld As Slide, ByVal prodInch As String, ByVal resStr As String, _
                                     ByVal fMain As Double, ByVal wdMainMin As Long, ByVal wdMainMax As Long, _
                                     ByVal longCams As Long, ByVal shortCams As Long, ByVal fSide As Double, _
                                     ByVal fovLong As Double, ByVal wdSideMin As Long, ByVal wdSideMax As Long)
    Dim bg As Shape, ttl As Shape, matShp As Shape
    Dim mat As Table
    Dim r As Long, c As Long
    Dim rowsArr As Variant
    
    Set bg = sld.Shapes.AddShape(msoShapeRoundedRectangle, 654, 328, 286, 176)
    With bg
        .Name = "DFM_OptElem_" & NextSeq(): .Adjustments(1) = 0.08
        .Fill.ForeColor.RGB = C_ICE_BLUE: .Line.ForeColor.RGB = C_TECH_BLUE: .Line.Weight = 1#
    End With
    
    Set ttl = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 662, 332, 270, 24)
    With ttl
        .Name = "DFM_OptElem_" & NextSeq()
        .TextFrame.TextRange.Text = U("\u5BA2\u6237\u73B0\u573A\u5207\u578B\u901F\u67E5\u77E9\u9635 (\u53C2\u6570\u8054\u52A8\u5BF9\u6BD4)")
        .TextFrame.TextRange.Font.Name = FONT_EN: .TextFrame.TextRange.Font.NameFarEast = FONT_CN
        .TextFrame.TextRange.Font.Size = 9.5: .TextFrame.TextRange.Font.Bold = msoTrue: .TextFrame.TextRange.Font.Color.RGB = C_HDR_NAVY_TXT
    End With
    
    Set matShp = sld.Shapes.AddTable(4, 4, 662, 358, 270, 138)
    matShp.Name = "DFM_OptElem_" & NextSeq()
    Set mat = matShp.Table
    
    rowsArr = Array( _
        Array(U("\u89C4\u683C/\u5206\u8FA8\u7387"), U("\u4E3B\u955C/WD"), U("\u4FA7\u673A/SAM"), U("FOV/\u4FA7WD")), _
        Array(U("\u5F53\u524D ") & prodInch & vbCrLf & resStr, fMain & "mm" & vbCrLf & wdMainMin & "~" & wdMainMax, U("\u957F") & longCams & U("/\u77ED") & shortCams & vbCrLf & fSide & "mm", fovLong & vbCrLf & wdSideMin & "~" & wdSideMax), _
        Array("15.6~27" & ChrW(34) & vbCrLf & "4K(3.7:1)", "90mm" & vbCrLf & "701~1149", U("\u957F2/\u77ED1") & vbCrLf & "16mm", "323.0" & vbCrLf & "232~410"), _
        Array("10.1~15.6" & ChrW(34) & vbCrLf & "8K(1.85:1)", "80mm" & vbCrLf & "433~623", U("\u957F2/\u77ED2") & vbCrLf & "16mm", "186.0" & vbCrLf & "162~243") _
    )
    
    For r = 0 To 3
        For c = 1 To 4
            mat.Cell(r + 1, c).Shape.TextFrame.TextRange.Text = rowsArr(r)(c - 1)
        Next c
    Next r
    
    FormatStandardTable mat
    mat.Columns(1).Width = 72#: mat.Columns(2).Width = 66#: mat.Columns(3).Width = 62#: mat.Columns(4).Width = 70#
    For r = 1 To 4
        mat.Rows(r).Height = IIf(r = 1, 22#, 38#)
        For c = 1 To 4
            With mat.Cell(r, c).Shape
                .TextFrame.MarginLeft = 2: .TextFrame.MarginRight = 2: .TextFrame.MarginTop = 2: .TextFrame.MarginBottom = 2
                .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
                .TextFrame.TextRange.Font.Size = IIf(r = 1, 7.5, 7#)
                If r = 2 Then
                    .Fill.ForeColor.RGB = RGB(254, 249, 195)
                    .TextFrame.TextRange.Font.Bold = msoTrue
                    .TextFrame.TextRange.Font.Color.RGB = C_HDR_NAVY_TXT
                End If
            End With
        Next c
    Next r
End Sub

Private Sub ParseAngleRange(ByVal s As String, ByRef aMin As Double, ByRef aMax As Double)
    Dim parts As Variant
    s = Replace(Replace(Replace(s, U("\u00B0"), ""), U("\uFF5E"), "~"), "-", "~")
    parts = Split(s, "~")
    If UBound(parts) >= 1 Then
        aMin = Val(parts(0))
        aMax = Val(parts(1))
    Else
        aMin = Val(s): aMax = aMin
    End If
    If aMin <= 0 Then aMin = 35
    If aMax < aMin Then aMax = 60
End Sub

Private Function SinDeg(ByVal deg As Double) As Double
    SinDeg = Sin(deg * 3.14159265 / 180#)
End Function

Private Function CosDeg(ByVal deg As Double) As Double
    CosDeg = Cos(deg * 3.14159265 / 180#)
End Function

Private Function FindOpticalParamTable(ByRef sld As Slide) As Table
    Dim shp As Shape
    For Each shp In sld.Shapes
        If shp.HasTable Then
            If shp.Table.Rows.Count >= 15 And shp.Table.Columns.Count >= 2 Then
                If InStr(shp.Table.Cell(1, 1).Shape.TextFrame.TextRange.Text, U("\u5149\u5B66")) > 0 Then
                    Set FindOpticalParamTable = shp.Table
                    Exit Function
                End If
            End If
        End If
    Next shp
End Function
