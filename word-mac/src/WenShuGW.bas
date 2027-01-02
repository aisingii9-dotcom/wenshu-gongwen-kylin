Attribute VB_Name = "WenShuGW"
'======================================================================
' 文枢公文排版助手 — Mac 版 Microsoft Word（VBA 全局模板）
' 由 WPS JS 版 gw-core.js / main.js 移植，参数与识别规则保持一致
' GB/T 9704-2012：A4，页边距 37/35/28/26mm，版心 22 行 x 28 字
' 配置存 SaveSetting("WenShuGW","Config",...)，Mac 上落入用户偏好
'======================================================================
Option Explicit

'---------------- 配置（默认值与 JS 版 DEFAULTS 一致）----------------
Private Type GwCfg
    TopMm As Double: BottomMm As Double: LeftMm As Double: RightMm As Double
    HeaderMm As Double: FooterMm As Double
    Lines As Long: Chars As Long: UseGrid As Boolean
    FontTitle As String: FontH1 As String: FontH2 As String
    FontH3 As String: FontH4 As String: FontBody As String
    FontHead As String: FontSigner As String: FontFoot As String
    FontPage As String: FontLatin As String
    SizeTitle As Double: SizeHeading As Double: SizeBody As Double
    SizeFoot As Double: SizePage As Double
    AutoClean As Boolean: AutoPage As Boolean: AutoTitle As Boolean
    AutoHeading As Boolean: AutoBody As Boolean: AutoIndent As Boolean
    AutoPageNumber As Boolean: AutoSpacing As Boolean: AutoSign As Boolean
    PageNumberMode As String        ' outside / center
    LineSpacingMode As String       ' fixed / grid
    LineSpacingPt As Double
    BlankAfterTitle As Long: BlankBeforeSign As Long: BlankBeforeAttach As Long
    SealPath As String
End Type

Private Function Cfg() As GwCfg
    Dim c As GwCfg
    c.TopMm = CDbl(GetSetting("WenShuGW", "Config", "top", "37"))
    c.BottomMm = CDbl(GetSetting("WenShuGW", "Config", "bottom", "35"))
    c.LeftMm = CDbl(GetSetting("WenShuGW", "Config", "left", "28"))
    c.RightMm = CDbl(GetSetting("WenShuGW", "Config", "right", "26"))
    c.HeaderMm = CDbl(GetSetting("WenShuGW", "Config", "header", "15"))
    c.FooterMm = CDbl(GetSetting("WenShuGW", "Config", "footer", "24.7"))
    c.Lines = CLng(GetSetting("WenShuGW", "Config", "lines", "22"))
    c.Chars = CLng(GetSetting("WenShuGW", "Config", "chars", "28"))
    c.UseGrid = (GetSetting("WenShuGW", "Config", "useGrid", "1") = "1")
    c.FontTitle = GetSetting("WenShuGW", "Config", "fontTitle", "方正小标宋简体")
    c.FontH1 = GetSetting("WenShuGW", "Config", "fontH1", "黑体")
    c.FontH2 = GetSetting("WenShuGW", "Config", "fontH2", "楷体_GB2312")
    c.FontH3 = GetSetting("WenShuGW", "Config", "fontH3", "仿宋_GB2312")
    c.FontH4 = GetSetting("WenShuGW", "Config", "fontH4", "仿宋_GB2312")
    c.FontBody = GetSetting("WenShuGW", "Config", "fontBody", "仿宋_GB2312")
    c.FontHead = GetSetting("WenShuGW", "Config", "fontHead", "黑体")
    c.FontSigner = GetSetting("WenShuGW", "Config", "fontSigner", "楷体_GB2312")
    c.FontFoot = GetSetting("WenShuGW", "Config", "fontFoot", "仿宋_GB2312")
    c.FontPage = GetSetting("WenShuGW", "Config", "fontPage", "宋体")
    c.FontLatin = GetSetting("WenShuGW", "Config", "fontLatin", "Times New Roman")
    c.SizeTitle = CDbl(GetSetting("WenShuGW", "Config", "sizeTitle", "22"))
    c.SizeHeading = CDbl(GetSetting("WenShuGW", "Config", "sizeHeading", "16"))
    c.SizeBody = CDbl(GetSetting("WenShuGW", "Config", "sizeBody", "16"))
    c.SizeFoot = CDbl(GetSetting("WenShuGW", "Config", "sizeFoot", "14"))
    c.SizePage = CDbl(GetSetting("WenShuGW", "Config", "sizePage", "14"))
    c.AutoClean = (GetSetting("WenShuGW", "Config", "autoClean", "1") = "1")
    c.AutoPage = (GetSetting("WenShuGW", "Config", "autoPage", "1") = "1")
    c.AutoTitle = (GetSetting("WenShuGW", "Config", "autoTitle", "1") = "1")
    c.AutoHeading = (GetSetting("WenShuGW", "Config", "autoHeading", "1") = "1")
    c.AutoBody = (GetSetting("WenShuGW", "Config", "autoBody", "1") = "1")
    c.AutoIndent = (GetSetting("WenShuGW", "Config", "autoIndent", "1") = "1")
    c.AutoPageNumber = (GetSetting("WenShuGW", "Config", "autoPageNumber", "1") = "1")
    c.AutoSpacing = (GetSetting("WenShuGW", "Config", "autoSpacing", "1") = "1")
    c.AutoSign = (GetSetting("WenShuGW", "Config", "autoSign", "1") = "1")
    c.PageNumberMode = GetSetting("WenShuGW", "Config", "pageNumberMode", "outside")
    c.LineSpacingMode = GetSetting("WenShuGW", "Config", "lineSpacingMode", "fixed")
    c.LineSpacingPt = CDbl(GetSetting("WenShuGW", "Config", "lineSpacingPt", "30"))
    c.BlankAfterTitle = CLng(GetSetting("WenShuGW", "Config", "blankAfterTitle", "1"))
    c.BlankBeforeSign = CLng(GetSetting("WenShuGW", "Config", "blankBeforeSign", "2"))
    c.BlankBeforeAttach = CLng(GetSetting("WenShuGW", "Config", "blankBeforeAttach", "1"))
    c.SealPath = GetSetting("WenShuGW", "Config", "sealPath", "")
    Cfg = c
End Function

Private Sub SaveCfgKey(ByVal k As String, ByVal v As String)
    SaveSetting "WenShuGW", "Config", k, v
End Sub

'---------------- 基础工具 ----------------
Private Function Mm2Pt(ByVal mm As Double) As Double
    Mm2Pt = mm * 72 / 25.4
End Function

Private Function TextOf(ByVal p As Paragraph) As String
    Dim t As String, i As Long, ch As String, out As String
    t = p.Range.Text
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        Select Case AscW(ch)
            Case 13, 10, 7, 11, 12, 1, 19, 20, 21
            Case Else: out = out & ch
        End Select
    Next
    TextOf = out
End Function

Private Function TrimEx(ByVal s As String) As String
    s = Replace(s, ChrW(&H3000), " ")
    TrimEx = Trim$(s)
End Function

Private Function InTable(ByVal p As Paragraph) As Boolean
    InTable = (p.Range.Tables.Count > 0)
End Function

' 正文层段落集合（非表格内），以 Collection 返回
Private Function BodyParas(ByVal d As Document) As Collection
    Dim col As New Collection, p As Paragraph
    For Each p In d.Paragraphs
        If Not InTable(p) Then col.Add p
    Next
    Set BodyParas = col
End Function

' 有选区用选区段落，否则全文正文段落
Private Function TargetParas(ByVal d As Document) As Collection
    Dim col As New Collection, p As Paragraph
    If Selection.End > Selection.Start Then
        For Each p In Selection.Paragraphs
            col.Add p
        Next
        If col.Count > 0 Then Set TargetParas = col: Exit Function
    End If
    Set TargetParas = BodyParas(d)
End Function

Private Function TargetRange(ByVal d As Document) As Range
    If Selection.End > Selection.Start Then
        Set TargetRange = Selection.Range
    Else
        Set TargetRange = d.Content
    End If
End Function

Private Sub GwStatus(ByVal msg As String)
    Application.StatusBar = "【文枢】" & msg
End Sub

Private Sub GuardBegin()
    Application.ScreenUpdating = False
End Sub

Private Sub GuardEnd()
    Application.ScreenUpdating = True
End Sub

'---------------- 格式设置 ----------------
Private Sub SetFontR(ByVal rng As Range, ByVal east As String, ByVal latin As String, _
                     ByVal size As Double, Optional ByVal color As Long = -16777216)
    With rng.Font
        If Len(east) > 0 Then .NameFarEast = east
        If Len(latin) > 0 Then .NameAscii = latin: .NameOther = latin
        If size > 0 Then .Size = size
        .Bold = False
        .Italic = False
        .Color = color
    End With
End Sub

Private Sub ClearIndent(ByVal p As Paragraph)
    With p.Format
        .CharacterUnitFirstLineIndent = 0
        .CharacterUnitLeftIndent = 0
        .CharacterUnitRightIndent = 0
        .FirstLineIndent = 0
        .LeftIndent = 0
        .RightIndent = 0
    End With
End Sub

Private Sub BaseSpacing(ByVal p As Paragraph, ByVal grid As Boolean, ByRef c As GwCfg)
    With p.Format
        .SpaceBefore = 0
        .SpaceAfter = 0
        .DisableLineHeightGrid = Not grid
        If c.LineSpacingMode = "fixed" Then
            .LineSpacingRule = wdLineSpaceExactly
            .LineSpacing = c.LineSpacingPt
        Else
            .LineSpacingRule = wdLineSpaceSingle
        End If
        On Error Resume Next
        .AddSpaceBetweenFarEastAndAlpha = False
        .AddSpaceBetweenFarEastAndDigit = False
        On Error GoTo 0
    End With
End Sub

Private Sub FmtTitle(ByVal p As Paragraph, ByRef c As GwCfg)
    SetFontR p.Range, c.FontTitle, c.FontLatin, c.SizeTitle
    ClearIndent p
    p.Format.Alignment = wdAlignParagraphCenter
    p.Format.OutlineLevel = wdOutlineLevelBodyText
    BaseSpacing p, False, c
End Sub

Private Sub FmtBody(ByVal p As Paragraph, ByRef c As GwCfg, ByVal indent As Boolean, _
                    Optional ByVal grid As Boolean = True)
    SetFontR p.Range, c.FontBody, c.FontLatin, c.SizeBody
    ClearIndent p
    p.Format.Alignment = wdAlignParagraphJustify
    p.Format.OutlineLevel = wdOutlineLevelBodyText
    If indent Then
        p.Format.CharacterUnitFirstLineIndent = 2
        p.Format.FirstLineIndent = c.SizeBody * 2
    End If
    BaseSpacing p, grid, c
End Sub

Private Sub FmtHeading(ByVal p As Paragraph, ByVal level As Long, ByRef c As GwCfg)
    Dim f As String
    Select Case level
        Case 1: f = c.FontH1
        Case 2: f = c.FontH2
        Case 3: f = c.FontH3
        Case Else: f = c.FontH4
    End Select
    SetFontR p.Range, f, c.FontLatin, c.SizeHeading
    ClearIndent p
    p.Format.Alignment = wdAlignParagraphJustify
    p.Format.CharacterUnitFirstLineIndent = 2
    p.Format.FirstLineIndent = c.SizeHeading * 2
    p.Format.OutlineLevel = level
    BaseSpacing p, True, c
End Sub

Private Sub FmtFoot(ByVal p As Paragraph, ByRef c As GwCfg)
    SetFontR p.Range, c.FontFoot, c.FontLatin, c.SizeFoot
    ClearIndent p
    p.Format.Alignment = wdAlignParagraphLeft
    BaseSpacing p, True, c
End Sub

'---------------- 页面设置 ----------------
' 先定默认字体再设网格：网格字符间距以默认字号为基准，顺序不可颠倒
Private Sub SetDefaultFont(ByVal d As Document, ByRef c As GwCfg)
    On Error Resume Next
    Dim st As Style
    Set st = d.Styles(wdStyleNormal)
    With st.Font
        .NameFarEast = c.FontBody
        .NameAscii = c.FontLatin
        .NameOther = c.FontLatin
        .Size = c.SizeBody
    End With
    With st.ParagraphFormat
        .SpaceBefore = 0
        .SpaceAfter = 0
        If c.LineSpacingMode = "fixed" Then
            .LineSpacingRule = wdLineSpaceExactly
            .LineSpacing = c.LineSpacingPt
            .DisableLineHeightGrid = True
        Else
            .LineSpacingRule = wdLineSpaceSingle
            .DisableLineHeightGrid = False
        End If
    End With
    On Error GoTo 0
End Sub

Private Sub ApplyPageSetup(ByVal d As Document, ByRef c As GwCfg)
    SetDefaultFont d, c
    Dim sec As Section, ps As PageSetup
    For Each sec In d.Sections
        Set ps = sec.PageSetup
        If ps.Orientation = wdOrientLandscape Then
            ps.PageWidth = Mm2Pt(297): ps.PageHeight = Mm2Pt(210)
        Else
            ps.PageWidth = Mm2Pt(210): ps.PageHeight = Mm2Pt(297)
        End If
        ps.TopMargin = Mm2Pt(c.TopMm)
        ps.BottomMargin = Mm2Pt(c.BottomMm)
        ps.LeftMargin = Mm2Pt(c.LeftMm)
        ps.RightMargin = Mm2Pt(c.RightMm)
        ps.HeaderDistance = Mm2Pt(c.HeaderMm)
        ps.FooterDistance = Mm2Pt(c.FooterMm)
        If c.UseGrid And ps.Orientation <> wdOrientLandscape Then
            ' 横向页版心高度不足以容纳纵向行数，设网格会报 4608（2026-12-27 实测）
            ps.LayoutMode = wdLayoutModeDefault
            ps.LayoutMode = wdLayoutModeGrid
            ps.CharsLine = c.Chars
            ps.LinesPage = c.Lines
        Else
            ps.LayoutMode = wdLayoutModeDefault
        End If
    Next
End Sub

Private Function ContentWidthPt(ByRef c As GwCfg) As Double
    ContentWidthPt = Mm2Pt(210 - c.LeftMm - c.RightMm)
End Function

'---------------- 公文样式（7 个）----------------
Private Sub EnsureStyles(ByVal d As Document, ByRef c As GwCfg)
    Dim names As Variant, roles As Variant, i As Long
    names = Array("公文:标题", "公文:1级标题", "公文:2级标题", "公文:3级标题", _
                  "公文:4级标题", "公文:正文", "公文:正文(缩进)")
    roles = Array("title", "h1", "h2", "h3", "h4", "body", "bodyIndent")
    Dim st As Style, font As String, size As Double
    For i = LBound(names) To UBound(names)
        Set st = Nothing
        On Error Resume Next
        Set st = d.Styles(names(i))
        If st Is Nothing Then Set st = d.Styles.Add(names(i), wdStyleTypeParagraph)
        On Error GoTo 0
        If st Is Nothing Then GoTo NextStyle
        font = c.FontBody: size = c.SizeBody
        Select Case roles(i)
            Case "title": font = c.FontTitle: size = c.SizeTitle
            Case "h1": font = c.FontH1: size = c.SizeHeading
            Case "h2": font = c.FontH2: size = c.SizeHeading
            Case "h3": font = c.FontH3: size = c.SizeHeading
            Case "h4": font = c.FontH4: size = c.SizeHeading
        End Select
        With st.Font
            .NameFarEast = font
            .NameAscii = c.FontLatin
            .NameOther = c.FontLatin
            .Size = size
            .Bold = False: .Italic = False
            .Color = wdColorAutomatic
        End With
        With st.ParagraphFormat
            .SpaceBefore = 0: .SpaceAfter = 0
            If c.LineSpacingMode = "fixed" Then
                .LineSpacingRule = wdLineSpaceExactly
                .LineSpacing = c.LineSpacingPt
                .DisableLineHeightGrid = True
            Else
                .LineSpacingRule = wdLineSpaceSingle
                .DisableLineHeightGrid = False
            End If
            .CharacterUnitLeftIndent = 0
            .CharacterUnitRightIndent = 0
            .LeftIndent = 0
            .RightIndent = 0
            If roles(i) = "title" Then
                .Alignment = wdAlignParagraphCenter
                .CharacterUnitFirstLineIndent = 0
                .FirstLineIndent = 0
                .OutlineLevel = wdOutlineLevelBodyText
            Else
                .Alignment = wdAlignParagraphJustify
                If roles(i) = "bodyIndent" Or Left$(roles(i), 1) = "h" Then
                    .CharacterUnitFirstLineIndent = 2
                    .FirstLineIndent = size * 2
                Else
                    .CharacterUnitFirstLineIndent = 0
                    .FirstLineIndent = 0
                End If
                Select Case roles(i)
                    Case "h1": .OutlineLevel = 1
                    Case "h2": .OutlineLevel = 2
                    Case "h3": .OutlineLevel = 3
                    Case "h4": .OutlineLevel = 4
                    Case Else: .OutlineLevel = wdOutlineLevelBodyText
                End Select
            End If
        End With
NextStyle:
    Next
End Sub

Private Sub ApplyStyleSafe(ByVal p As Paragraph, ByVal styleName As String)
    On Error Resume Next
    p.Style = ActiveDocument.Styles(styleName)
    On Error GoTo 0
End Sub

'---------------- 识别规则（与 JS 版正则等价，VBA 无正则则手写判断）----------------
Private Function IsCnNum(ByVal ch As String) As Boolean
    IsCnNum = (InStr("一二三四五六七八九十百", ch) > 0)
End Function

Private Function IsDigitEx(ByVal ch As String) As Boolean
    IsDigitEx = (ch Like "[0-9]") Or (InStr("０１２３４５６７８９", ch) > 0)
End Function

' 一、 / 一.
Private Function IsH1(ByVal t As String) As Boolean
    Dim i As Long
    If Len(t) < 2 Then Exit Function
    If Not IsCnNum(Left$(t, 1)) Then Exit Function
    i = 1
    Do While i <= Len(t) And IsCnNum(Mid$(t, i, 1)): i = i + 1: Loop
    Do While i <= Len(t) And Mid$(t, i, 1) = " ": i = i + 1: Loop
    If i > Len(t) Then Exit Function
    IsH1 = (InStr("、.．", Mid$(t, i, 1)) > 0)
End Function

' （一）
Private Function IsH2(ByVal t As String) As Boolean
    Dim i As Long
    If Len(t) < 3 Then Exit Function
    If InStr("（(", Left$(t, 1)) = 0 Then Exit Function
    i = 2
    Do While i <= Len(t) And IsCnNum(Mid$(t, i, 1)): i = i + 1: Loop
    If i = 2 Or i > Len(t) Then Exit Function
    IsH2 = (InStr("）)", Mid$(t, i, 1)) > 0)
End Function

' 1． / 1.
Private Function IsH3(ByVal t As String) As Boolean
    Dim i As Long
    If Len(t) < 2 Then Exit Function
    If Not IsDigitEx(Left$(t, 1)) Then Exit Function
    i = 1
    Do While i <= Len(t) And IsDigitEx(Mid$(t, i, 1)): i = i + 1: Loop
    Do While i <= Len(t) And Mid$(t, i, 1) = " ": i = i + 1: Loop
    If i > Len(t) Then Exit Function
    IsH3 = (InStr("．.", Mid$(t, i, 1)) > 0)
End Function

' （1）
Private Function IsH4(ByVal t As String) As Boolean
    Dim i As Long
    If Len(t) < 3 Then Exit Function
    If InStr("（(", Left$(t, 1)) = 0 Then Exit Function
    i = 2
    Do While i <= Len(t) And IsDigitEx(Mid$(t, i, 1)): i = i + 1: Loop
    If i = 2 Or i > Len(t) Then Exit Function
    IsH4 = (InStr("）)", Mid$(t, i, 1)) > 0)
End Function

Private Function HasSentEnd(ByVal t As String) As Boolean
    Dim i As Long
    For i = 1 To Len(t)
        If InStr("。！？；", Mid$(t, i, 1)) > 0 Then HasSentEnd = True: Exit Function
    Next
End Function

Private Function IsPureHeading(ByVal t As String) As Boolean
    If Not (IsH1(t) Or IsH2(t) Or IsH3(t) Or IsH4(t)) Then Exit Function
    If Len(t) > 30 Then Exit Function
    IsPureHeading = Not HasSentEnd(t)
End Function

' 副标题：破折号开头（——xxx），无句末标点；属标题结构段，不参与断行合并（同步 WPS 1.0.3）
Private Function IsSubTitle(ByVal t As String) As Boolean
    If Len(t) > 60 Or Len(t) < 3 Then Exit Function
    If HasSentEnd(t) Then Exit Function
    Dim c1 As String, c2 As String
    c1 = Left$(t, 1): c2 = Mid$(t, 2, 1)
    IsSubTitle = (InStr(ChrW(&H2014) & ChrW(&H2013) & "-", c1) > 0) _
                 And (InStr(ChrW(&H2014) & ChrW(&H2013) & "-", c2) > 0)
End Function

Private Function HeadingLevel(ByVal t As String) As Long
    If Not (IsH1(t) Or IsH2(t) Or IsH3(t) Or IsH4(t)) Then Exit Function
    If HasSentEnd(t) Then Exit Function
    If Len(t) > 40 Then Exit Function
    If IsH1(t) Then HeadingLevel = 1: Exit Function
    If IsH2(t) Then HeadingLevel = 2: Exit Function
    If IsH3(t) Then HeadingLevel = 3: Exit Function
    If IsH4(t) Then HeadingLevel = 4
End Function

' 2026年12月25日 / 二〇二六年十二月二十五日
Private Function IsDateEx(ByVal t As String) As Boolean
    Dim s As String
    s = Replace(t, " ", "")
    ' 阿拉伯数字日期
    If Len(s) >= 8 And IsDigitEx(Left$(s, 1)) Then
        Dim y As Long, m As Long, dd As Long
        y = InStr(s, "年"): m = InStr(s, "月"): dd = InStr(s, "日")
        If y = 5 And m > y And dd = Len(s) Then
            IsDateEx = IsNumeric(Left$(s, 4)) And IsNumeric(Mid$(s, y + 1, m - y - 1)) _
                       And IsNumeric(Mid$(s, m + 1, dd - m - 1))
            Exit Function
        End If
    End If
    ' 中文数字日期
    If Len(s) >= 9 And Right$(s, 1) = "日" And InStr(s, "年") = 5 And InStr(s, "月") > 5 Then
        Dim i As Long, ok As Boolean
        ok = True
        For i = 1 To 4
            If InStr("二〇○零Oo0０Ｏｏ", Mid$(s, i, 1)) = 0 Then ok = False
        Next
        IsDateEx = ok
    End If
End Function

Private Function IsAttach(ByVal t As String) As Boolean
    IsAttach = (Left$(t, 2) = "附件")
End Function

' 联合署名第二行起的机关名判定（含机关/单位关键词）
Private Function IsOrgName(ByVal t As String) As Boolean
    Dim words As Variant, i As Long
    words = Array("党委", "纪委", "政府", "人大", "政协", "法院", "检察院", _
                  "宣传部", "组织部", "统战部", "办公室", "委员会", "管理局", _
                  "局", "部", "委", "办", "厅", "署", "院", "校", "会", _
                  "中心", "公司", "集团", "银行", "协会", "联合会", "总队", "支队")
    For i = LBound(words) To UBound(words)
        If InStr(t, words(i)) > 0 Then IsOrgName = True: Exit Function
    Next
End Function

Private Function EndsWithEndWord(ByVal t As String) As Boolean
    Dim words As Variant, i As Long
    words = Array("通知", "决定", "意见", "报告", "请示", "批复", "函", "纪要", _
                  "公告", "通告", "通报", "命令", "议案", "决议", "方案", "办法", "规定", "细则")
    For i = LBound(words) To UBound(words)
        If Len(t) >= Len(words(i)) Then
            If Right$(t, Len(words(i))) = words(i) Then EndsWithEndWord = True: Exit Function
        End If
    Next
End Function

'---------------- 文字工具 ----------------
Private Function FindReplace(ByVal d As Document, ByVal findText As String, _
                             ByVal replText As String, ByVal wildcards As Boolean, _
                             Optional ByVal rng As Range = Nothing) As Boolean
    Dim f As Find
    If rng Is Nothing Then Set rng = d.Content
    Set f = rng.Find
    With f
        .ClearFormatting
        .Replacement.ClearFormatting
        .Forward = True
        .Wrap = wdFindContinue
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = wildcards
        ' Mac Word: UndoRecord 内 ReplaceAll 必崩溃，逐个替换（2026-12-31 实测）
        Dim nRep As Long, lastStart As Long: lastStart = -1
        Dim origEnd As Long: origEnd = rng.End  
        Do While .Execute(findText, False, False, wildcards, False, False, _
                          True, wdFindStop, False, replText, wdReplaceOne)
            FindReplace = True: nRep = nRep + 1
            If nRep > 100000 Then Exit Do
            If rng.Start = lastStart Then Exit Do
            lastStart = rng.Start
            rng.Collapse wdCollapseEnd
            origEnd = origEnd + (Len(replText) - Len(findText))
            If origEnd < rng.Start Then origEnd = rng.Start
            If origEnd > d.Content.End Then origEnd = d.Content.End
            rng.End = origEnd
            If rng.Start >= rng.End Then Exit Do
        Loop
        .MatchWildcards = False
    End With
End Function

' 段首空白判定：半角空格、制表符、不换行空格、全角空格
Private Function IsLeadingBlankChar(ByVal ch As String) As Boolean
    Select Case AscW(ch)
        Case 9, 32, 160, &H2000 To &H200B, &H202F, &H205F, &H3000, &HFEFF
            IsLeadingBlankChar = True
    End Select
End Function

' 清除每段段首连续空白，避免与首行缩进叠加；段内空格不动
' WPS 版仅在识别时 trim，未实际删除段首空白；Word 版在此补齐
Private Function StripLeadingWhitespace(ByVal d As Document) As Long
    Dim cleaned As Long, i As Long, n As Long, tries As Long
    Dim p As Paragraph, t As String, r As Range, didClean As Boolean
    For i = d.Paragraphs.Count To 1 Step -1
        Set p = d.Paragraphs(i)
        If InTable(p) Then GoTo NextI
        didClean = False
        For tries = 1 To 5
            t = p.Range.Text
            n = 0
            Do While n < Len(t)
                If Not IsLeadingBlankChar(Mid$(t, n + 1, 1)) Then Exit Do
                n = n + 1
            Loop
            If n = 0 Then Exit For
            Set r = d.Range(p.Range.Start, p.Range.Start + n)
            If tries <= 2 Then r.Delete Else r.Text = ""
            didClean = True
        Next
        If didClean Then cleaned = cleaned + 1
NextI:
    Next
    StripLeadingWhitespace = cleaned
End Function

' 断行重排：合并被错误断开的段落（规则同 JS 版 reflow）
Private Function Reflow(ByVal d As Document) As Long
    Dim merged As Long, i As Long
    Dim cur As Paragraph, prev As Paragraph, t As String, nt As String, last As String
    For i = d.Paragraphs.Count To 2 Step -1
        Set cur = d.Paragraphs(i)
        Set prev = d.Paragraphs(i - 1)
        If InTable(cur) Or InTable(prev) Then GoTo NextI
        t = TrimEx(TextOf(prev)): nt = TrimEx(TextOf(cur))
        If Len(t) = 0 Or Len(nt) = 0 Then GoTo NextI
        last = Right$(t, 1)
        If InStr("。！？；”’》）」", last) > 0 Then GoTo NextI
        If IsPureHeading(t) Or IsPureHeading(nt) Then GoTo NextI
        If IsSubTitle(t) Or IsSubTitle(nt) Then GoTo NextI
        If last = "：" Or last = ":" Then GoTo NextI
        If IsAttach(t) Or IsAttach(nt) Then GoTo NextI
        If IsDateEx(t) Or IsDateEx(nt) Then GoTo NextI
        If EndsWithEndWord(t) Then GoTo NextI
        If Len(t) <= 20 And Not HasSentEnd(t) Then GoTo NextI
        ' 原子合并：前段起至后段段落标记前整段替换
        Dim startPos As Long, endPos As Long, r As Range
        startPos = prev.Range.Start
        endPos = cur.Range.End - 1
        If endPos <= startPos Then GoTo NextI
        Set r = d.Range(startPos, endPos)
        r.Text = TextOf(prev) & TextOf(cur)
        merged = merged + 1
NextI:
    Next
    Reflow = merged
End Function

Private Function DelEmptyParagraphs(ByVal d As Document) As Long
    Dim removed As Long, i As Long, p As Paragraph
    For i = d.Paragraphs.Count To 1 Step -1
        Set p = d.Paragraphs(i)
        If InTable(p) Then GoTo NextI
        If TrimEx(TextOf(p)) = "" Then
            On Error Resume Next
            d.Range(p.Range.Start, p.Range.End).Delete
            If Err.Number = 0 Then removed = removed + 1
            Err.Clear
            On Error GoTo 0
        End If
NextI:
    Next
    DelEmptyParagraphs = removed
End Function

' 删除全部 Unicode 空白（同步 WPS 1.0.4）：逐字符扫描，跳过结构符，返回删除处数
Private Function DelAllSpace(ByVal d As Document, Optional ByVal rng As Range = Nothing) As Long
    Dim r As Range
    If rng Is Nothing Then Set r = d.Content Else Set r = rng
    Dim raw As String, startPos As Long, i As Long, code As Long
    raw = r.Text: startPos = r.Start
    For i = Len(raw) To 1 Step -1
        code = AscW(Mid$(raw, i, 1))
        Select Case code
            Case 9, 32, 160, &H2000 To &H200B, &H202F, &H205F, &H3000, &HFEFF
                d.Range(startPos + i - 1, startPos + i).Delete
                DelAllSpace = DelAllSpace + 1
        End Select
    Next
End Function

Private Function DelGraphics(ByVal d As Document) As Long
    Dim n As Long, i As Long, s As Shape
    On Error Resume Next
    Do While d.InlineShapes.Count > 0
        d.InlineShapes(1).Delete: n = n + 1
    Loop
    For i = d.Shapes.Count To 1 Step -1
        Set s = d.Shapes(i)
        Select Case s.Type
            Case msoPicture, msoLinkedPicture, msoChart, msoSmartArt
                s.Delete: n = n + 1
        End Select
    Next
    On Error GoTo 0
    DelGraphics = n
End Function

Private Function DelHyperlinks(ByVal d As Document) As Long
    Dim n As Long
    On Error Resume Next
    Do While d.Hyperlinks.Count > 0
        d.Hyperlinks(1).Delete: n = n + 1
    Loop
    On Error GoTo 0
    DelHyperlinks = n
End Function

Private Sub ClearColor(ByVal d As Document)
    Dim p As Paragraph
    On Error Resume Next
    For Each p In d.Paragraphs
        p.Range.Font.Color = wdColorAutomatic
    Next
    On Error GoTo 0
End Sub

Private Function DelHeaderLine(ByVal d As Document) As Long
    Dim n As Long, sec As Section, k As Long, r As Range, b As Long
    For Each sec In d.Sections
        For k = 1 To 3
            On Error Resume Next
            Set r = sec.Headers(k).Range
            If TrimEx(Replace(r.Text, Chr(13), "")) = "" Then
                For b = wdBorderTop To wdBorderDiagonalUp Step -1
                    r.ParagraphFormat.Borders(b).LineStyle = wdLineStyleNone
                    n = n + 1
                Next
            End If
            On Error GoTo 0
        Next
    Next
    DelHeaderLine = n
End Function

Private Sub PunctConvert(ByVal d As Document, ByVal toChinese As Boolean)
    Dim e2c As Variant, c2e As Variant, i As Long
    e2c = Array(",", "，", ";", "；", ":", "：", "?", "？", "!", "！", _
                "(", "（", ")", "）", "[", "［", "]", "］")
    c2e = Array("，", ",", "；", ";", "：", ":", "？", "?", "！", "!", _
                "（", "(", "）", ")", "［", "[", "］", "]")
    If toChinese Then
        For i = LBound(e2c) To UBound(e2c) Step 2
            FindReplace d, e2c(i), e2c(i + 1), False
        Next
    Else
        For i = LBound(c2e) To UBound(c2e) Step 2
            FindReplace d, c2e(i), c2e(i + 1), False
        Next
    End If
End Sub

' 中英文之间加空格：Word 通配符字符类与 JS 版等价写法
Private Sub AddSpaceBetween(ByVal d As Document)
    FindReplace d, "([一-龥])([A-Za-z0-9])", "\1 \2", True
    FindReplace d, "([A-Za-z0-9])([一-龥])", "\1 \2", True
End Sub

Private Sub BracketToHex(ByVal d As Document)
    FindReplace d, "[\[【]([0-9]{1,4})[\]】]", "〔\1〕", True
End Sub

Private Function NumToCircled(ByVal d As Document) As Long
    Dim t As String, out As String, i As Long, num As String, n As Long
    Dim circled As Variant
    circled = Array("", ChrW(&H2460), ChrW(&H2461), ChrW(&H2462), ChrW(&H2463), ChrW(&H2464), ChrW(&H2465), ChrW(&H2466), ChrW(&H2467), ChrW(&H2468), ChrW(&H2469), _
                    ChrW(&H246A), ChrW(&H246B), ChrW(&H246C), ChrW(&H246D), ChrW(&H246E), ChrW(&H246F), ChrW(&H2470), ChrW(&H2471), ChrW(&H2472), ChrW(&H2473))
    t = Selection.Range.Text
    If TrimEx(t) = "" Then
        GwStatus "请先选中要转换的数字（1-20）。"
        Exit Function
    End If
    i = 1
    Do While i <= Len(t)
        If Mid$(t, i, 1) Like "[0-9]" Then
            num = ""
            Do While i <= Len(t) And Mid$(t, i, 1) Like "[0-9]"
                num = num & Mid$(t, i, 1): i = i + 1
            Loop
            If CLng(num) >= 1 And CLng(num) <= 20 Then
                out = out & circled(CLng(num)): n = n + 1
            Else
                out = out & num
            End If
        Else
            out = out & Mid$(t, i, 1): i = i + 1
        End If
    Loop
    If n = 0 Then
        GwStatus "选中内容里没有 1-20 之间的数字。"
        Exit Function
    End If
    Dim keep As Long
    keep = Selection.Range.Start
    Selection.Range.Text = out
    On Error Resume Next
    d.Range(keep, keep + Len(out)).Select
    On Error GoTo 0
    NumToCircled = n
End Function

'---------------- 页码（GB/T 9704：四号宋体，— 1 —，单页右空一字、双页左空一字）----------------
Private Sub BuildFooter(ByVal d As Document, ByVal f As HeaderFooter, _
                        ByRef c As GwCfg, ByVal mode As String)
    Dim r As Range
    Set r = f.Range
    r.Text = ""
    Dim r1 As Range
    Set r1 = f.Range
    r1.Collapse wdCollapseStart
    On Error Resume Next
    d.Fields.Add r1, wdFieldPage
    On Error GoTo 0
    f.Range.InsertBefore "— "
    Dim pos As Long, tail As Range
    pos = f.Range.End - 1
    Set tail = f.Range
    tail.SetRange pos, pos
    tail.InsertAfter " —"
    Dim rr As Range
    Set rr = f.Range
    SetFontR rr, c.FontPage, c.FontLatin, c.SizePage
    With rr.ParagraphFormat
        .SpaceBefore = 0: .SpaceAfter = 0
        .LineSpacingRule = wdLineSpaceSingle
        .DisableLineHeightGrid = True
        .CharacterUnitLeftIndent = 0
        .CharacterUnitRightIndent = 0
        .CharacterUnitFirstLineIndent = 0
        .FirstLineIndent = 0: .LeftIndent = 0: .RightIndent = 0
        Select Case mode
            Case "odd"
                .Alignment = wdAlignParagraphRight
                .CharacterUnitRightIndent = 1
                .RightIndent = c.SizePage
            Case "even"
                .Alignment = wdAlignParagraphLeft
                .CharacterUnitLeftIndent = 1
                .LeftIndent = c.SizePage
            Case Else
                .Alignment = wdAlignParagraphCenter
        End Select
    End With
End Sub

Private Sub InsertPageNumbers(ByVal d As Document, ByRef c As GwCfg, ByVal mode As String)
    Dim sec As Section
    For Each sec In d.Sections
        If mode = "outside" Then
            sec.PageSetup.OddAndEvenPagesHeaderFooter = True
            sec.PageSetup.DifferentFirstPageHeaderFooter = False
            BuildFooter d, sec.Footers(wdHeaderFooterPrimary), c, "odd"
            BuildFooter d, sec.Footers(wdHeaderFooterEvenPages), c, "even"
        Else
            sec.PageSetup.OddAndEvenPagesHeaderFooter = False
            sec.PageSetup.DifferentFirstPageHeaderFooter = False
            BuildFooter d, sec.Footers(wdHeaderFooterPrimary), c, "center"
        End If
    Next
End Sub

' 在指定段落前插入 n 个空段并套正文格式（倒序调用防引用失效）
Private Function InsertBlankBefore(ByVal d As Document, ByVal p As Paragraph, _
                                   ByVal n As Long, ByRef c As GwCfg) As Long
    If p Is Nothing Or n <= 0 Then Exit Function
    Dim made As Long, i As Long
    For i = 1 To n
        On Error Resume Next
        p.Range.InsertParagraphBefore
        If Err.Number = 0 Then made = made + 1
        Err.Clear
        On Error GoTo 0
    Next
    If made = 0 Then Exit Function
    Dim anchor As Long, fixed As Long, k As Long, cand As Paragraph
    anchor = p.Range.Start
    For k = d.Paragraphs.Count To 1 Step -1
        If fixed >= made Then Exit For
        Set cand = d.Paragraphs(k)
        If cand.Range.Start >= anchor Then GoTo NextK
        If TrimEx(TextOf(cand)) <> "" Then Exit For
        FmtBody cand, c, False, False
        cand.Format.Alignment = wdAlignParagraphLeft
        fixed = fixed + 1
NextK:
    Next
    InsertBlankBefore = made
End Function

'---------------- 一键排版（核心，逻辑同 JS 版 autoFormat）----------------
Private Function AutoFormatCore(ByVal d As Document, ByRef c As GwCfg) As String
    Dim nTitle As Long, nHead As Long, nBody As Long, nAttach As Long
    Dim nSign As Long, nDate As Long, nEmpty As Long, nReflow As Long, nLead As Long
    Dim blankTitle As Long, blankAttach As Long, blankSign As Long

    ' 1. 清理
    If c.AutoClean Then
        FindReplace d, "^l", "^p", False
        FindReplace d, "([，。；：、！？）】》”’])[ ]{1,}", "\1", True
        nLead = StripLeadingWhitespace(d)
        BracketToHex d
        nEmpty = DelEmptyParagraphs(d)
        nReflow = Reflow(d)
        nLead = nLead + StripLeadingWhitespace(d)
        nEmpty = nEmpty + DelEmptyParagraphs(d)
    End If   ' 关闭清理则保留段首空白，与 WPS 对齐

    ' 2. 版面
    If c.AutoPage Then
        ApplyPageSetup d, c
        EnsureStyles d, c
    End If

    Dim paras As Collection
    Set paras = BodyParas(d)
    Dim cnt As Long: cnt = paras.Count
    If cnt = 0 Then AutoFormatCore = "文档为空。": Exit Function
    Dim texts() As String
    ReDim texts(1 To cnt)
    Dim i As Long
    For i = 1 To cnt
        texts(i) = TrimEx(TextOf(paras(i)))
    Next
    ' 非空段索引（1-based 存入数组 idxs）
    Dim idxs() As Long, nIdx As Long
    ReDim idxs(1 To cnt)
    For i = 1 To cnt
        If Len(texts(i)) > 0 Then nIdx = nIdx + 1: idxs(nIdx) = i
    Next
    If nIdx = 0 Then AutoFormatCore = "文档为空。": Exit Function

    Dim anchorAfterTitle As Paragraph, anchorBeforeAttach As Paragraph
    Dim anchorBeforeSign As Paragraph
    Dim startPos As Long: startPos = 1   ' idxs 中的位置（1-based）

    ' 3. 主标题
    If c.AutoTitle Then
        Dim t0 As String: t0 = texts(idxs(1))
        If Len(t0) <= 60 And Not IsDateEx(t0) And Not IsAttach(t0) _
           And Right$(t0, 1) <> "：" And Right$(t0, 1) <> ":" Then
            Dim combined As String, k As Long
            combined = t0: k = 2
            Do While k <= nIdx And Len(combined) < 60 And Not EndsWithEndWord(combined)
                Dim nt As String: nt = texts(idxs(k))
                If IsSubTitle(nt) Then
                    combined = combined & nt
                    k = k + 1
                    Exit Do
                End If
                If Len(nt) > 25 Or IsDateEx(nt) Or HeadingLevel(nt) > 0 Or IsAttach(nt) _
                   Or Right$(nt, 1) = "：" Or Right$(nt, 1) = ":" Then Exit Do
                combined = combined & nt
                k = k + 1
            Loop
            Dim a As Long
            For a = 1 To k - 1
                ApplyStyleSafe paras(idxs(a)), "公文:标题"
                FmtTitle paras(idxs(a)), c
                nTitle = nTitle + 1
            Next
            If k <= nIdx Then Set anchorAfterTitle = paras(idxs(k))
            startPos = k
        End If
    End If

    ' 4. 主送机关
    If startPos <= nIdx Then
        Dim tr As String: tr = texts(idxs(startPos))
        If (Right$(tr, 1) = "：" Or Right$(tr, 1) = ":") And Len(tr) <= 60 _
           And HeadingLevel(tr) = 0 Then
            ApplyStyleSafe paras(idxs(startPos)), "公文:正文"
            FmtBody paras(idxs(startPos)), c, False, False
            ClearIndent paras(idxs(startPos))
            paras(idxs(startPos)).Format.Alignment = wdAlignParagraphLeft
            startPos = startPos + 1
        End If
    End If

    ' 5. 成文日期（最后一个日期段）
    Dim datePos As Long: datePos = 0
    Dim m As Long
    If c.AutoSign Then
        For m = nIdx To startPos Step -1
            If IsDateEx(texts(idxs(m))) Then datePos = m: Exit For
        Next
    End If

    ' 5.1 署名范围：日期上方连续机关名（联合发文多行署名，最多 6 行）
    ' 第一行沿用原识别；第二行起须含机关关键词，避免误吞正文短句
    Dim signStartPos As Long: signStartPos = 0
    If datePos > startPos Then
        Dim sp As Long, spt As String, slast As String, sCount As Long
        For sp = datePos - 1 To startPos Step -1
            spt = texts(idxs(sp)): slast = Right$(spt, 1)
            If Len(spt) > 30 Or HeadingLevel(spt) > 0 Or IsAttach(spt) _
               Or InStr("。；，：:;、", slast) > 0 Then Exit For
            If sCount >= 1 And Not IsOrgName(spt) Then Exit For
            signStartPos = sp: sCount = sCount + 1
            If sCount >= 6 Then Exit For
        Next
    End If

    ' 6. 逐段处理
    Dim q As Long, pi As Long, t As String, p As Paragraph, lv As Long
    For q = startPos To nIdx
        pi = idxs(q): t = texts(pi): Set p = paras(pi)
        If q = datePos Then
            ApplyStyleSafe p, "公文:正文"
            FmtBody p, c, False, False
            ClearIndent p
            p.Format.Alignment = wdAlignParagraphRight
            p.Format.CharacterUnitRightIndent = 4
            p.Format.RightIndent = c.SizeBody * 4
            nDate = nDate + 1
            Set anchorBeforeSign = p
            ' 署名（单行或联合多行，逐行以成文日期为准居中）
            If signStartPos > 0 Then
                Dim sq As Long, prevI As Long, pt As String, rc As Double
                For sq = signStartPos To q - 1
                    prevI = idxs(sq): pt = texts(prevI)
                    rc = 4 + (Len(t) - Len(pt)) / 2
                    If rc < 0 Then rc = 0
                    ApplyStyleSafe paras(prevI), "公文:正文"
                    FmtBody paras(prevI), c, False, False
                    ClearIndent paras(prevI)
                    paras(prevI).Format.Alignment = wdAlignParagraphRight
                    paras(prevI).Format.CharacterUnitRightIndent = rc
                    paras(prevI).Format.RightIndent = c.SizeBody * rc
                    nSign = nSign + 1
                Next
                Set anchorBeforeSign = paras(idxs(signStartPos))
            End If
            GoTo NextQ
        End If
        ' 署名段已在日期分支处理，跳过重复格式化
        If signStartPos > 0 And q >= signStartPos And q < datePos Then GoTo NextQ
        If IsAttach(t) Then
            ApplyStyleSafe p, "公文:正文"
            FmtBody p, c, False, False
            ClearIndent p
            p.Format.Alignment = wdAlignParagraphLeft
            p.Format.CharacterUnitLeftIndent = 2
            p.Format.LeftIndent = c.SizeBody * 2
            nAttach = nAttach + 1
            If anchorBeforeAttach Is Nothing Then Set anchorBeforeAttach = p
            GoTo NextQ
        End If
        lv = 0
        If c.AutoHeading Then lv = HeadingLevel(t)
        If lv > 0 Then
            ApplyStyleSafe p, "公文:" & lv & "级标题"
            FmtHeading p, lv, c
            nHead = nHead + 1
            GoTo NextQ
        End If
        If c.AutoBody Then
            ApplyStyleSafe p, IIf(c.AutoIndent, "公文:正文(缩进)", "公文:正文")
            FmtBody p, c, c.AutoIndent
            nBody = nBody + 1
        End If
NextQ:
    Next

    ' 7. 段落间距（倒序插入）
    If c.AutoSpacing Then
        If Not anchorBeforeSign Is Nothing Then _
            blankSign = InsertBlankBefore(d, anchorBeforeSign, c.BlankBeforeSign, c)
        If Not anchorBeforeAttach Is Nothing Then _
            blankAttach = InsertBlankBefore(d, anchorBeforeAttach, c.BlankBeforeAttach, c)
        If Not anchorAfterTitle Is Nothing Then _
            blankTitle = InsertBlankBefore(d, anchorAfterTitle, c.BlankAfterTitle, c)
    End If

    ' 8. 颜色恢复
    If c.AutoClean Then ClearColor d

    ' 9. 页码
    If c.AutoPageNumber Then InsertPageNumbers d, c, c.PageNumberMode

    ' 10. 段首空白兜底清理（仅开启清理时，与 WPS 对齐）
    If c.AutoClean Then
        nLead = nLead + StripLeadingWhitespace(d)
        FindReplace d, "^13[ 　^t]{1,}([“‘《（【])", "^13\1", True
        nLead = nLead + StripLeadingWhitespace(d)
    End If

    Dim msg As String
    msg = "【文枢 1.0.7】一键排版完成：标题 " & nTitle & " 段，层级标题 " & nHead & _
          " 段，正文 " & nBody & " 段，附件说明 " & nAttach & " 段，落款 " & _
          (nSign + nDate) & " 段"
    If nLead > 0 Then msg = msg & "，清理段首空白 " & nLead & " 段"
    If nReflow > 0 Then msg = msg & "，合并断行 " & nReflow & " 处"
    If nEmpty > 0 Then msg = msg & "，清理空行 " & nEmpty & " 行"
    Dim blanks As Long: blanks = blankTitle + blankAttach + blankSign
    If blanks > 0 Then msg = msg & "，插入段落间距 " & blanks & " 行"
    AutoFormatCore = msg & "。"
End Function

'---------------- 插入类 ----------------
Private Function NewParaAtSelection() As Paragraph
    Selection.Collapse wdCollapseEnd
    Selection.TypeParagraph
    Set NewParaAtSelection = Selection.Paragraphs(1)
End Function

Private Sub InsertDateCore(ByVal d As Document, ByRef c As GwCfg)
    Dim text As String
    text = Year(Date) & "年" & Month(Date) & "月" & Day(Date) & "日"
    Selection.Collapse wdCollapseEnd
    Selection.TypeParagraph
    Selection.TypeText text
    Dim p As Paragraph
    Set p = Selection.Paragraphs(1)
    FmtBody p, c, False, False
    ClearIndent p
    p.Format.Alignment = wdAlignParagraphRight
    p.Format.CharacterUnitRightIndent = 4
    p.Format.RightIndent = c.SizeBody * 4
End Sub

Private Sub InsertRedLineCore(ByVal d As Document, ByRef c As GwCfg)
    Dim p As Paragraph
    Set p = NewParaAtSelection()
    p.Range.Font.Size = 1
    ClearIndent p
    With p.Format
        .Alignment = wdAlignParagraphLeft
        .SpaceBefore = 2: .SpaceAfter = 2
        .LineSpacingRule = wdLineSpaceSingle
        .DisableLineHeightGrid = True
    End With
    With p.Borders(wdBorderBottom)
        .LineStyle = wdLineStyleSingle
        .LineWidth = wdLineWidth225pt
        .Color = wdColorRed
    End With
End Sub

Private Sub InsertFootLineCore(ByVal d As Document, ByRef c As GwCfg, ByVal rows As Long)
    Dim p As Paragraph, r As Range, t As Table, w As Double, i As Long
    Set p = NewParaAtSelection()
    Set r = p.Range
    r.Collapse wdCollapseStart
    Set t = d.Tables.Add(r, rows, 1)
    w = ContentWidthPt(c)
    On Error Resume Next
    t.PreferredWidthType = wdPreferredWidthPoints
    t.PreferredWidth = w
    t.Columns(1).Width = w
    On Error GoTo 0
    With t.Borders
        .Item(wdBorderTop).LineStyle = wdLineStyleSingle
        .Item(wdBorderTop).LineWidth = wdLineWidth050pt
        .Item(wdBorderBottom).LineStyle = wdLineStyleSingle
        .Item(wdBorderBottom).LineWidth = wdLineWidth050pt
        .Item(wdBorderLeft).LineStyle = wdLineStyleNone
        .Item(wdBorderRight).LineStyle = wdLineStyleNone
        .Item(wdBorderVertical).LineStyle = wdLineStyleNone
        If rows > 1 Then
            .Item(wdBorderHorizontal).LineStyle = wdLineStyleSingle
            .Item(wdBorderHorizontal).LineWidth = wdLineWidth050pt
        Else
            .Item(wdBorderHorizontal).LineStyle = wdLineStyleNone
        End If
    End With
    For i = 1 To rows
        On Error Resume Next
        t.Rows(i).HeightRule = wdRowHeightAtLeast
        t.Rows(i).Height = Mm2Pt(10)
        t.Cell(i, 1).VerticalAlignment = wdCellAlignVerticalCenter
        FmtFoot t.Cell(i, 1).Range.Paragraphs(1), c
        On Error GoTo 0
    Next
End Sub

Private Sub InsertLandscapeCore(ByVal d As Document, ByRef c As GwCfg)
    Selection.Collapse wdCollapseEnd
    Selection.InsertBreak wdSectionBreakNextPage
    ApplyPageSetup d, c
    Dim ps As PageSetup
    Set ps = d.Sections(d.Sections.Count).PageSetup
    ps.Orientation = wdOrientLandscape
    ps.PageWidth = Mm2Pt(297)
    ps.PageHeight = Mm2Pt(210)
    ps.LayoutMode = wdLayoutModeDefault
End Sub

Private Function InsertSealCore(ByVal d As Document, ByRef c As GwCfg) As Boolean
    If Len(Trim$(c.SealPath)) = 0 Then
        GwStatus "请先在「排版设置」里指定公章图片路径。"
        Exit Function
    End If
    Dim anchor As Paragraph, s As Shape
    Set anchor = Selection.Paragraphs(1)
    On Error GoTo Fail
    Set s = d.Shapes.AddPicture(c.SealPath, False, True, 0, 0, Mm2Pt(42), Mm2Pt(42), anchor.Range)
    With s
        .WrapFormat.Type = wdWrapBehind
        .RelativeHorizontalPosition = wdRelativeHorizontalPositionMargin
        .RelativeVerticalPosition = wdRelativeVerticalPositionParagraph
        .Left = wdShapeCenter
        .Top = Mm2Pt(-10)
        .LockAspectRatio = msoTrue
        .Width = Mm2Pt(42)
    End With
    InsertSealCore = True
    Exit Function
Fail:
    GwStatus "插入公章失败：" & Err.Description
End Function

'---------------- 公文部件（版头）----------------
Private Sub ApplyOrgFont(ByVal rng As Range, ByRef c As GwCfg)
    SetFontR rng, c.FontTitle, c.FontLatin, 36, wdColorRed
End Sub

Private Sub BlankPara(ByRef c As GwCfg)
    Dim p As Paragraph
    Set p = NewParaAtSelection()
    SetFontR p.Range, c.FontBody, c.FontLatin, c.SizeBody
    ClearIndent p
    With p.Format
        .Alignment = wdAlignParagraphCenter
        .LineSpacingRule = wdLineSpaceSingle
        .DisableLineHeightGrid = True
        .SpaceBefore = 0: .SpaceAfter = 0
    End With
End Sub

Private Sub InsertHeadSingleCore(ByVal d As Document, ByRef c As GwCfg, ByVal orgName As String)
    If Len(Trim$(orgName)) = 0 Then orgName = "请在此输入发文机关名称"
    Selection.Collapse wdCollapseEnd
    Dim i As Long
    For i = 1 To 3: BlankPara c: Next
    Selection.Collapse wdCollapseEnd
    Selection.TypeText orgName
    Dim p As Paragraph
    Set p = Selection.Paragraphs(1)
    ApplyOrgFont p.Range, c
    ClearIndent p
    With p.Format
        .Alignment = wdAlignParagraphDistribute
        .LineSpacingRule = wdLineSpaceSingle
        .DisableLineHeightGrid = True
        .SpaceBefore = 0: .SpaceAfter = 0
        .OutlineLevel = wdOutlineLevelBodyText
    End With
    For i = 1 To 3: BlankPara c: Next
End Sub

Private Sub InsertHeadMultiCore(ByVal d As Document, ByRef c As GwCfg, ByVal orgName As String)
    If Len(Trim$(orgName)) = 0 Then orgName = "此处输入单位名称"
    Dim p As Paragraph, r As Range, t As Table
    Set p = NewParaAtSelection()
    Set r = p.Range
    r.Collapse wdCollapseStart
    Set t = d.Tables.Add(r, 1, 2)
    Dim contentW As Double, leftW As Double
    contentW = ContentWidthPt(c)
    leftW = contentW * 7090 / (7090 + 1701)
    On Error Resume Next
    t.PreferredWidthType = wdPreferredWidthPoints
    t.PreferredWidth = contentW
    t.Columns(1).Width = leftW
    t.Columns(2).Width = contentW - leftW
    t.Rows.Alignment = wdAlignRowLeft
    t.Rows(1).HeightRule = wdRowHeightAtLeast
    t.Rows(1).Height = 1926 / 20
    t.TopPadding = 0: t.BottomPadding = 0
    t.LeftPadding = 0: t.RightPadding = 0
    On Error GoTo 0
    Dim b As Long
    For b = wdBorderTop To wdBorderDiagonalUp Step -1
        On Error Resume Next
        t.Borders(b).LineStyle = wdLineStyleNone
        On Error GoTo 0
    Next
    Dim cell As cell, pp As Paragraph
    Set cell = t.Cell(1, 1)
    cell.VerticalAlignment = wdCellAlignVerticalCenter
    cell.Range.Text = orgName
    ApplyOrgFont cell.Range, c
    For Each pp In cell.Range.Paragraphs
        ClearIndent pp
        With pp.Format
            .Alignment = wdAlignParagraphDistribute
            .LineSpacingRule = wdLineSpaceSingle
            .DisableLineHeightGrid = True
            .SpaceBefore = 0: .SpaceAfter = 0
            .OutlineLevel = wdOutlineLevelBodyText
        End With
    Next
    Set cell = t.Cell(1, 2)
    cell.VerticalAlignment = wdCellAlignVerticalCenter
    cell.Range.Text = "文件"
    ApplyOrgFont cell.Range, c
    For Each pp In cell.Range.Paragraphs
        ClearIndent pp
        With pp.Format
            .Alignment = wdAlignParagraphDistribute
            .LineSpacingRule = wdLineSpaceSingle
            .DisableLineHeightGrid = True
            .SpaceBefore = 0: .SpaceAfter = 0
            .OutlineLevel = wdOutlineLevelBodyText
        End With
    Next
End Sub

Private Sub InsertLetterLineCore(ByVal d As Document, ByRef c As GwCfg, ByVal position As String)
    Dim p As Paragraph
    Set p = NewParaAtSelection()
    p.Range.Font.Size = 1
    ClearIndent p
    With p.Format
        .Alignment = wdAlignParagraphLeft
        .LineSpacingRule = wdLineSpaceSingle
        .DisableLineHeightGrid = True
        .SpaceBefore = IIf(position = "bottom", 12, 2)
        .SpaceAfter = 2
    End With
    With p.Borders(wdBorderBottom)
        .LineStyle = wdLineStyleSingle
        .LineWidth = wdLineWidth225pt
        .Color = wdColorRed
    End With
End Sub

Private Function InsertBindLineCore(ByVal d As Document, ByRef c As GwCfg) As Boolean
    On Error GoTo Fallback
    Dim anchor As Paragraph, s As Shape
    Set anchor = Selection.Paragraphs(1)
    Set s = d.Shapes.AddLine(0, 0, 0, Mm2Pt(225), anchor.Range)
    With s
        .WrapFormat.Type = wdWrapNone
        .RelativeHorizontalPosition = wdRelativeHorizontalPositionMargin
        .RelativeVerticalPosition = wdRelativeVerticalPositionMargin
        .Left = 0: .Top = 0
        .Width = 0
        .Height = Mm2Pt(225)
        .Line.ForeColor.RGB = 0
        .Line.Weight = 0.75
        .Line.DashStyle = msoLineDashDot
    End With
    InsertBindLineCore = True
    Exit Function
Fallback:
    On Error Resume Next
    Dim p As Paragraph
    Set p = NewParaAtSelection()
    p.Range.Font.Size = 1
    ClearIndent p
    p.Format.Alignment = wdAlignParagraphLeft
    p.Format.LineSpacingRule = wdLineSpaceSingle
    p.Format.DisableLineHeightGrid = True
    With p.Borders(wdBorderLeft)
        .LineStyle = wdLineStyleSingle
        .LineWidth = wdLineWidth050pt
        .Color = wdColorBlack
    End With
    InsertBindLineCore = (Err.Number = 0)
End Function

'======================================================================
' 功能区回调（onAction 名字与 customUI.xml 对应）
'======================================================================
Public Sub Ribbon_Load(ribbon As IRibbonUI)
    ' 预留：需要时保存 ribbon 引用
End Sub

Public Sub gwGetPressed(control As IRibbonControl, ByRef returnedVal)
    ' VBA 的 getPressed 回调签名是 Sub + ByRef 返回值（Function 签名在
    ' Word Mac 首次点选项卡时报「参数数量错误」，2026-12-27 实测）。
    ' 注：Mac 版 Selection.Font.EmphasisMark/Hidden 读取会报错，故着重号/隐藏
    ' 不回显状态，仅限制编辑按文档保护状态回显。
    returnedVal = False
    On Error Resume Next
    If control.Id = "gwProtect" And Documents.Count > 0 Then _
        returnedVal = (ActiveDocument.ProtectionType <> wdNoProtection)
    On Error GoTo 0
End Sub

Private Function NeedDoc() As Document
    If Documents.Count = 0 Then
        GwStatus "请先在 Word 中打开一个文档。"
        Exit Function
    End If
    Set NeedDoc = ActiveDocument
End Function

Private Sub gwAutoFormatCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    On Error GoTo Fail
    Dim msg As String
    msg = AutoFormatCore(d, Cfg())
    Application.StatusBar = msg
    Exit Sub
Fail:
    GwStatus "一键排版失败：" & Err.Description
End Sub

'======================================================================
' 原生对话框（Word Mac VBA 不支持 UserForm，用 Swift/AppKit 对话框等效替代）
' 对话框程序由 install-word-mac.sh 编译到 ~/Library/Application Support/WenShuGW/
' Word 沙盒内 MacScript 无法 do shell script（2026-12-27 实测回退 InputBox），
' 必须经 AppleScriptTask 调用 ~/Library/Application Scripts/com.microsoft.Word/
' 下的 WenShuGW.applescript 桥（安装脚本一并部署）。
' 数据经 stdin/stdout 传递（base64 防中文与引号转义问题）；缺失时回退 InputBox
'======================================================================
' 运行对话框：inputText 经 stdin 传入，返回 stdout；
' 用户取消返回空字符串；桥/程序缺失或失败返回 Chr$(0) 标记
Private Function GwRunDialog(ByVal mode As String, ByVal inputText As String) As String
    Dim r As String
    On Error GoTo Fail
    r = AppleScriptTask("WenShuGW.applescript", "gwRun", _
                        mode & vbTab & GwBase64(inputText))
    If r = "GW_MISSING" Then GwRunDialog = Chr$(0): Exit Function
    Dim marker As Long: marker = InStrRev(r, "__GWEXIT__")
    If marker = 0 Then GwRunDialog = Chr$(0): Exit Function
    Dim code As Long: code = CLng(Val(Mid$(r, marker + 10)))
    If code = 2 Then GwRunDialog = "": Exit Function   ' 用户取消
    If code <> 0 Then GwRunDialog = Chr$(0): Exit Function
    r = Left$(r, marker - 1)
    ' AppleScript do shell script 回读把换行转成 vbCr，必须归一化，
    ' 否则设置 KV 整串粘连成一行、只存下第一个键（2026-12-27 实测）
    r = Replace(Replace(r, vbCrLf, vbLf), vbCr, vbLf)
    Do While Len(r) > 0 And (Right$(r, 1) = vbLf Or Right$(r, 1) = vbCr)
        r = Left$(r, Len(r) - 1)
    Loop
    GwRunDialog = r
    Exit Function
Fail:
    GwRunDialog = Chr$(0)
End Function

Private Function GwBase64(ByVal text As String) As String
    ' UTF-8 编码后 base64（纯 VBA 实现，避免 ADODB 依赖）
    Dim bytes() As Byte, n As Long, i As Long, code As Long
    ReDim bytes(0 To Len(text) * 3 + 2)
    For i = 1 To Len(text)
        code = AscW(Mid$(text, i, 1))
        If code < 0 Then code = code + 65536
        If code < 128 Then
            bytes(n) = code: n = n + 1
        ElseIf code < 2048 Then
            bytes(n) = 192 + (code \ 64): bytes(n + 1) = 128 + (code Mod 64): n = n + 2
        Else
            bytes(n) = 224 + (code \ 4096)
            bytes(n + 1) = 128 + ((code \ 64) Mod 64)
            bytes(n + 2) = 128 + (code Mod 64)
            n = n + 3
        End If
    Next
    Const B64 As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"
    Dim out As String, j As Long, v As Long
    For j = 0 To n - 1 Step 3
        v = CLng(bytes(j)) * 65536
        If j + 1 < n Then v = v + CLng(bytes(j + 1)) * 256
        If j + 2 < n Then v = v + bytes(j + 2)
        out = out & Mid$(B64, (v \ 262144) + 1, 1) & Mid$(B64, ((v \ 4096) Mod 64) + 1, 1)
        out = out & IIf(j + 1 < n, Mid$(B64, ((v \ 64) Mod 64) + 1, 1), "=")
        out = out & IIf(j + 2 < n, Mid$(B64, (v Mod 64) + 1, 1), "=")
    Next
    GwBase64 = out
End Function

Private Function GwCfgToKV(ByRef c As GwCfg) As String
    Dim s As String
    s = "top=" & c.TopMm & vbLf & "bottom=" & c.BottomMm & vbLf & _
        "left=" & c.LeftMm & vbLf & "right=" & c.RightMm & vbLf & _
        "header=" & c.HeaderMm & vbLf & "footer=" & c.FooterMm & vbLf & _
        "lines=" & c.Lines & vbLf & "chars=" & c.Chars & vbLf & _
        "useGrid=" & IIf(c.UseGrid, "1", "0") & vbLf & _
        "lineSpacingMode=" & c.LineSpacingMode & vbLf & _
        "lineSpacingPt=" & c.LineSpacingPt & vbLf & _
        "sizeTitle=" & c.SizeTitle & vbLf & "sizeHeading=" & c.SizeHeading & vbLf & _
        "sizeBody=" & c.SizeBody & vbLf & "sizeFoot=" & c.SizeFoot & vbLf & _
        "sizePage=" & c.SizePage & vbLf & "sealPath=" & c.SealPath & vbLf & _
        "fontTitle=" & c.FontTitle & vbLf & "fontH1=" & c.FontH1 & vbLf & _
        "fontH2=" & c.FontH2 & vbLf & "fontH3=" & c.FontH3 & vbLf & _
        "fontH4=" & c.FontH4 & vbLf & "fontBody=" & c.FontBody & vbLf & _
        "fontHead=" & c.FontHead & vbLf & "fontSigner=" & c.FontSigner & vbLf & _
        "fontFoot=" & c.FontFoot & vbLf & "fontPage=" & c.FontPage & vbLf & _
        "fontLatin=" & c.FontLatin & vbLf & _
        "autoClean=" & IIf(c.AutoClean, "1", "0") & vbLf & _
        "autoPage=" & IIf(c.AutoPage, "1", "0") & vbLf & _
        "autoTitle=" & IIf(c.AutoTitle, "1", "0") & vbLf & _
        "autoHeading=" & IIf(c.AutoHeading, "1", "0") & vbLf & _
        "autoBody=" & IIf(c.AutoBody, "1", "0") & vbLf & _
        "autoIndent=" & IIf(c.AutoIndent, "1", "0") & vbLf & _
        "autoSign=" & IIf(c.AutoSign, "1", "0") & vbLf & _
        "autoSpacing=" & IIf(c.AutoSpacing, "1", "0") & vbLf & _
        "autoPageNumber=" & IIf(c.AutoPageNumber, "1", "0")
    s = s & vbLf & "pageNumberMode=" & c.PageNumberMode & vbLf & _
        "blankAfterTitle=" & c.BlankAfterTitle & vbLf & _
        "blankBeforeAttach=" & c.BlankBeforeAttach & vbLf & _
        "blankBeforeSign=" & c.BlankBeforeSign
    GwCfgToKV = s
End Function

' 排版设置：可视化对话框（与 WPS 版面板同字段同默认值），应用并保存立即生效
Private Sub gwTogglePaneCore(control As IRibbonControl)
    Dim c As GwCfg: c = Cfg()
    Dim r As String
    r = GwRunDialog("settings", GwCfgToKV(c))
    If r = Chr$(0) Then
        ' 对话框程序未安装：回退 InputBox 分组输入
        GwSettingsInputBox c
        Exit Sub
    End If
    If Len(Trim$(r)) = 0 Then Exit Sub   ' 用户取消，不落盘
    Dim lines() As String, i As Long, eq As Long, k As String, v As String
    lines = Split(Replace(Replace(r, vbCrLf, vbLf), vbCr, vbLf), vbLf)
    For i = LBound(lines) To UBound(lines)
        eq = InStr(lines(i), "=")
        If eq > 1 Then
            k = Left$(lines(i), eq - 1): v = Mid$(lines(i), eq + 1)
            SaveCfgKey k, v
        End If
    Next
    ' 与 WPS 版一致：应用到当前文档
    Dim d As Document: Set d = NeedDoc()
    If Not d Is Nothing Then
        On Error Resume Next
        ApplyPageSetup d, Cfg()
        On Error GoTo 0
    End If
    GwStatus "设置已保存并应用到当前文档。"
End Sub

' 回退：InputBox 分组简化版（对话框程序缺失时）
Private Sub GwSettingsInputBox(ByRef c As GwCfg)
    Dim v As String
    v = InputBox("页边距（毫米）依次输入 上,下,左,右,页眉,页脚：" & vbCrLf & _
                 "当前：" & c.TopMm & "," & c.BottomMm & "," & c.LeftMm & "," & _
                 c.RightMm & "," & c.HeaderMm & "," & c.FooterMm, "排版设置 1/5")
    If Len(v) = 0 Then Exit Sub
    Dim parts() As String: parts = Split(v, ",")
    If UBound(parts) >= 5 Then
        SaveCfgKey "top", Trim$(parts(0)): SaveCfgKey "bottom", Trim$(parts(1))
        SaveCfgKey "left", Trim$(parts(2)): SaveCfgKey "right", Trim$(parts(3))
        SaveCfgKey "header", Trim$(parts(4)): SaveCfgKey "footer", Trim$(parts(5))
    End If
    v = InputBox("版心：每页行数,每行字数（当前 " & c.Lines & "," & c.Chars & "）", "排版设置 2/5")
    If Len(v) > 0 Then
        parts = Split(v, ",")
        If UBound(parts) >= 1 Then
            SaveCfgKey "lines", Trim$(parts(0)): SaveCfgKey "chars", Trim$(parts(1))
        End If
    End If
    v = InputBox("行距模式：fixed=固定值 / grid=单倍贴网格（当前 " & c.LineSpacingMode & _
                 "），固定值磅数 " & c.LineSpacingPt & vbCrLf & _
                 "输入格式：fixed,30 或 grid", "排版设置 3/5")
    If Len(v) > 0 Then
        parts = Split(v, ",")
        SaveCfgKey "lineSpacingMode", Trim$(parts(0))
        If UBound(parts) >= 1 Then SaveCfgKey "lineSpacingPt", Trim$(parts(1))
    End If
    v = InputBox("字号：标题,层级标题,正文,版记,页码（当前 " & c.SizeTitle & "," & _
                 c.SizeHeading & "," & c.SizeBody & "," & c.SizeFoot & "," & c.SizePage & "）", _
                 "排版设置 4/5")
    If Len(v) > 0 Then
        parts = Split(v, ",")
        If UBound(parts) >= 4 Then
            SaveCfgKey "sizeTitle", Trim$(parts(0))
            SaveCfgKey "sizeHeading", Trim$(parts(1))
            SaveCfgKey "sizeBody", Trim$(parts(2))
            SaveCfgKey "sizeFoot", Trim$(parts(3))
            SaveCfgKey "sizePage", Trim$(parts(4))
        End If
    End If
    v = InputBox("公章图片完整路径（当前：" & IIf(Len(c.SealPath) = 0, "未设置", c.SealPath) & _
                 "）" & vbCrLf & "留空不改，输入 none 清除", "排版设置 5/5")
    If v = "none" Then
        SaveCfgKey "sealPath", ""
    ElseIf Len(v) > 0 Then
        SaveCfgKey "sealPath", v
    End If
    GwStatus "设置已保存，下次一键排版生效。提示：运行 install-word-mac.sh 可安装可视化设置对话框。"
End Sub

' 发文机关多行输入：返回文本；取消返回 Chr$(0)；对话框缺失返回 Chr$(1)
Private Function GwOrgInput(ByVal title As String, ByVal hint As String) As String
    Dim r As String
    r = GwRunDialog("org", title & vbLf & hint)
    If r = Chr$(0) Then GwOrgInput = Chr$(1): Exit Function
    GwOrgInput = r
End Function

Private Sub gwIndentCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    Dim ps As Collection, p As Paragraph
    Set ps = TargetParas(d)
    For Each p In ps
        p.Format.CharacterUnitFirstLineIndent = 2
        p.Format.FirstLineIndent = p.Range.Font.Size * 2
        p.Format.CharacterUnitLeftIndent = 0
        p.Format.LeftIndent = 0
    Next
    GwStatus "已设置首行缩进 2 字符（" & ps.Count & " 段）。"
End Sub

Private Sub gwFlattenCore(control As IRibbonControl)
    ' 段落顶格：取消首行/左缩进（与 WPS 版 gwFlatten 对齐）
    Dim p As Paragraph, n As Long
    On Error Resume Next
    For Each p In Selection.Paragraphs
        p.Format.FirstLineIndent = 0
        p.Format.LeftIndent = 0
        n = n + 1
    Next p
    GwStatus "已取消缩进（" & n & " 段）。"
End Sub

Private Sub gwHeadNoLineCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    Dim n As Long: n = DelHeaderLine(d)
    GwStatus IIf(n > 0, "已清除页眉横线。", "页眉中没有需要清除的横线。")
End Sub

'---- 排版工具 ----
Private Sub gwToolsHintCore(control As IRibbonControl)
    GwStatus "点「排版工具」右侧的箭头打开菜单，选择断行重排、删空行等工具。"
End Sub
Private Sub gwReflowCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    GuardBegin: Dim n As Long: n = Reflow(d): GuardEnd
    GwStatus IIf(n > 0, "已合并 " & n & " 处错误断行。", "没有发现需要合并的断行。")
End Sub

Private Sub gwBr2pCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    FindReplace d, "^l", "^p", False
    GwStatus "软回车已转换为段落。"
End Sub

Private Sub gwDelSpaceCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    Dim n As Long: n = DelAllSpace(d)
    GwStatus "已删除全部空白字符共 " & n & " 处。"
End Sub

Private Sub gwDelSelSpaceCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    If Selection.End <= Selection.Start Then
        GwStatus "请先选中要处理的范围。": Exit Sub
    End If
    Dim n As Long: n = DelAllSpace(d, Selection.Range)
    GwStatus "已删除选定范围内的空白字符共 " & n & " 处。"
End Sub

Private Sub gwDelEmptyCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    Dim n As Long: n = DelEmptyParagraphs(d)
    GwStatus IIf(n > 0, "已删除 " & n & " 个空段落。", "文档中没有空段落。")
End Sub

Private Sub gwDelGraphicCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    Dim n As Long: n = DelGraphics(d)
    GwStatus IIf(n > 0, "已删除 " & n & " 个图片/图表对象。", "文档中没有图片或图表。")
End Sub

Private Sub gwDelLinksCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    Dim n As Long: n = DelHyperlinks(d)
    GwStatus IIf(n > 0, "已删除 " & n & " 个超链接。", "文档中没有超链接。")
End Sub

Private Sub gwAddSpaceCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    AddSpaceBetween d
    GwStatus "已在中英文之间添加空格。"
End Sub

Private Sub gwE2CCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    PunctConvert d, True
    GwStatus "半角标点已转换为全角。"
End Sub

Private Sub gwC2ECore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    PunctConvert d, False
    GwStatus "全角标点已转换为半角。"
End Sub

Private Sub gwClearColorCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    ClearColor d
    GwStatus "字体颜色已恢复为自动。"
End Sub

'---- 标题与正文 ----
Private Sub ApplyToTargets(ByVal kind As String, Optional ByVal level As Long = 0)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    Dim c As GwCfg: c = Cfg()
    ' 局部选区点标题按钮：只改选中文字字体，不动整段（同步 WPS 1.0.5）
    If (kind = "heading" Or kind = "head" Or kind = "signer" Or kind = "foot") And Selection.End > Selection.Start Then
        Dim ps0 As Collection: Set ps0 = TargetParas(d)
        Dim partial As Boolean, pp As Paragraph
        For Each pp In ps0
            If Selection.Start > pp.Range.Start Or Selection.End < pp.Range.End - 1 Then partial = True
        Next
        If partial Then
            Dim fnt As String, fsz As Single, flabel As String
            Select Case kind
                Case "heading": fnt = Choose(level, c.FontH1, c.FontH2, c.FontH3, c.FontH4): fsz = c.SizeHeading: flabel = level & " 级标题字体"
                Case "head": fnt = c.FontHead: fsz = c.SizeHeading: flabel = "三号黑体"
                Case "signer": fnt = c.FontSigner: fsz = c.SizeHeading: flabel = "三号楷体"
                Case "foot": fnt = c.FontFoot: fsz = c.SizeFoot: flabel = "四号仿宋"
            End Select
            GuardBegin
            SetFontR Selection.Range, fnt, c.FontLatin, fsz
            GuardEnd
            GwStatus "已将选中文字设为" & flabel & "（段落格式未改动）。"
            Exit Sub
        End If
    End If
    Dim ps As Collection, p As Paragraph
    Set ps = TargetParas(d)
    GuardBegin
    For Each p In ps
        Select Case kind
            Case "title": FmtTitle p, c
            Case "titleHei"
                FmtTitle p, c
                p.Range.Font.NameFarEast = "黑体"
            Case "body": FmtBody p, c, True
            Case "heading": FmtHeading p, level, c
            Case "head": SetFontR p.Range, c.FontHead, c.FontLatin, c.SizeHeading
            Case "signer": SetFontR p.Range, c.FontSigner, c.FontLatin, c.SizeHeading
            Case "foot": SetFontR p.Range, c.FontFoot, c.FontLatin, c.SizeFoot
        End Select
    Next
    GuardEnd
    GwStatus "已应用格式（" & ps.Count & " 段）。"
End Sub

Private Sub gwTitleCore(control As IRibbonControl): ApplyToTargets "title": End Sub
Private Sub gwTitleHeiCore(control As IRibbonControl): ApplyToTargets "titleHei": End Sub
Private Sub gwBodyCore(control As IRibbonControl): ApplyToTargets "body": End Sub
Private Sub gwH1Core(control As IRibbonControl): ApplyToTargets "heading", 1: End Sub
Private Sub gwH2Core(control As IRibbonControl): ApplyToTargets "heading", 2: End Sub
Private Sub gwH3Core(control As IRibbonControl): ApplyToTargets "heading", 3: End Sub
Private Sub gwH4Core(control As IRibbonControl): ApplyToTargets "heading", 4: End Sub
Private Sub gwFontHeadCore(control As IRibbonControl): ApplyToTargets "head": End Sub
Private Sub gwFontSignerCore(control As IRibbonControl): ApplyToTargets "signer": End Sub
Private Sub gwFontFootCore(control As IRibbonControl): ApplyToTargets "foot": End Sub

Private Sub FontSwitch(ByVal fromFont As String, ByVal toFont As String)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    Dim p As Paragraph, cnt As Long
    GuardBegin
    For Each p In d.Paragraphs
        On Error Resume Next
        If p.Range.Font.NameFarEast = fromFont Then
            p.Range.Font.NameFarEast = toFont
            cnt = cnt + 1
        End If
        On Error GoTo 0
    Next
    GuardEnd
    GwStatus IIf(cnt > 0, "已将 " & cnt & " 段的字体由「" & fromFont & "」替换为「" & toFont & "」。", "文档中没有使用「" & fromFont & "」的段落。")
End Sub

Private Sub gwFS2GBCore(control As IRibbonControl): FontSwitch "仿宋", "仿宋_GB2312": End Sub
Private Sub gwGB2FSCore(control As IRibbonControl): FontSwitch "仿宋_GB2312", "仿宋": End Sub
Private Sub gwKT2GBCore(control As IRibbonControl): FontSwitch "楷体", "楷体_GB2312": End Sub
Private Sub gwGB2KTCore(control As IRibbonControl): FontSwitch "楷体_GB2312", "楷体": End Sub
Private Sub gwBS2HTCore(control As IRibbonControl): FontSwitch "方正小标宋简体", "黑体": End Sub
Private Sub gwHT2BSCore(control As IRibbonControl): FontSwitch "黑体", "方正小标宋简体": End Sub

Private Sub gwMarkHintCore(control As IRibbonControl)
    GwStatus "点「文字标记」右侧的箭头打开菜单，选择着重号或隐藏文字。"
End Sub

Public Sub gwEmphasis(control As IRibbonControl, pressed As Boolean)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    Dim r As Range: Set r = TargetRange(d)
    r.Font.EmphasisMark = IIf(pressed, wdEmphasisMarkOverSolidCircle, wdEmphasisMarkNone)
End Sub

Public Sub gwHidden(control As IRibbonControl, pressed As Boolean)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    Dim r As Range: Set r = TargetRange(d)
    r.Font.Hidden = pressed
End Sub

Private Sub gwNum2TxtCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    d.Content.ListFormat.ConvertNumbersToText
    GwStatus "自动编号已转换为文字。"
End Sub

Private Sub gwStylesCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    EnsureStyles d, Cfg()
    GwStatus "公文专用样式已生成，可在「样式」面板中选用。"
End Sub

'---- 插入 ----
Private Sub gwDateCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    InsertDateCore d, Cfg()
End Sub

Private Sub gwLandscapeCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    On Error GoTo Fail
    InsertLandscapeCore d, Cfg()
    GwStatus "已插入横向页面。"
    Exit Sub
Fail:
    GwStatus "插入横页失败：" & Err.Description
End Sub

Private Sub gwPageBreakCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    Selection.Collapse wdCollapseEnd
    Selection.InsertBreak wdPageBreak
End Sub

Private Sub gwHeadSingleCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    Dim name As String
    name = GwOrgInput("单行发文机关", "请输入发文机关名称：")
    If name = Chr$(1) Then name = InputBox("请输入发文机关名称：", "单行发文机关")
    If Len(Trim$(name)) = 0 Then Exit Sub   ' 取消/空输入不改原文
    name = Replace(Replace(name, vbCr, ""), vbLf, "")
    InsertHeadSingleCore d, Cfg(), name
    If Len(Trim$(name)) = 0 Then
        GwStatus "已插入单行发文机关标志。请把占位文字改成实际机关名称。"
    Else
        GwStatus "已插入单行发文机关标志。"
    End If
End Sub

Private Sub gwHeadMultiCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    Dim name As String
    name = GwOrgInput("联合发文机关", "请输入发文机关名称（多个机关每行一个）：")
    If name = Chr$(1) Then _
        name = InputBox("请输入发文机关名称（多个机关请插入后在左格回车分行）：", "联合发文机关")
    If Len(Trim$(name)) = 0 Then Exit Sub   ' 取消/空输入不改原文
    InsertHeadMultiCore d, Cfg(), Replace(name, vbLf, vbCr)
    GwStatus "已插入联合发文机关标志。左格可回车分多个机关。"
End Sub

Private Sub gwLetterTopCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    InsertLetterLineCore d, Cfg(), "top"
End Sub

Private Sub gwLetterBottomCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    InsertLetterLineCore d, Cfg(), "bottom"
End Sub

Private Sub gwBindLineCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    If InsertBindLineCore(d, Cfg()) Then GwStatus "已插入装订线。"
End Sub

Private Sub gwRedLineCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    InsertRedLineCore d, Cfg()
End Sub

Private Sub gwFootLine1Core(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    InsertFootLineCore d, Cfg(), 1
End Sub

Private Sub gwFootLine2Core(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    InsertFootLineCore d, Cfg(), 2
End Sub

Private Sub gwPageNumCenterCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    InsertPageNumbers d, Cfg(), "center"
    GwStatus "已插入居中页码（— 1 —）。"
End Sub

Private Sub gwPageNumOutsideCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    InsertPageNumbers d, Cfg(), "outside"
    GwStatus "已插入外侧页码（奇数页右侧，偶数页左侧）。"
End Sub


' 图片排版（惯例，非国标条款）：居中、限宽版心、图下图题仿宋四号居中
Private Sub gwImageFormatCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    Dim c As GwCfg: c = Cfg()
    Dim maxW As Double: maxW = (210 - c.LeftMm - c.RightMm) * 72 / 25.4
    Dim i As Long, n As Long
    For i = 1 To d.InlineShapes.Count
        Dim sh As InlineShape: Set sh = d.InlineShapes(i)
        If sh.Width > maxW Then
            Dim r As Double: r = maxW / sh.Width
            sh.Width = maxW: sh.Height = sh.Height * r
        End If
        Dim para As Paragraph: Set para = sh.Range.Paragraphs(1)
        para.Alignment = wdAlignParagraphCenter
        para.Format.FirstLineIndent = 0
        para.Format.CharacterUnitFirstLineIndent = 0
        Dim nxt As Paragraph: Set nxt = para.Next
        Dim nt As String: nt = ""
        If Not nxt Is Nothing Then nt = Trim$(Replace(nxt.Range.Text, vbCr, ""))
        If Not (nt Like "图#*") Then
            Dim rng As Range: Set rng = para.Range
            rng.Collapse wdCollapseEnd
            rng.InsertParagraphAfter
            Set nxt = para.Next
            nxt.Range.InsertBefore "图" & i & " "
        End If
        FmtBody nxt, c, False, False
        nxt.Range.Font.Size = c.SizeFoot
        nxt.Alignment = wdAlignParagraphCenter
        nxt.Format.FirstLineIndent = 0
        nxt.Format.CharacterUnitFirstLineIndent = 0
        n = n + 1
    Next
    If n > 0 Then
        GwStatus "已排版 " & n & " 张图片（居中、限宽版心、图题）。"
    Else
        GwStatus "文档中没有嵌入式图片。"
    End If
End Sub

Private Sub gwSealCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    If InsertSealCore(d, Cfg()) Then GwStatus "已插入公章图片。"
End Sub

'---- 符号（28 个）----
Private Sub InsertSymbol(ByVal sym As String)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    Selection.TypeText sym
End Sub

Private Sub gwSym1Core(control As IRibbonControl): InsertSymbol "㎡": End Sub
Private Sub gwSym2Core(control As IRibbonControl): InsertSymbol "m" & ChrW(&HB3): End Sub
Private Sub gwSym3Core(control As IRibbonControl): InsertSymbol "‰": End Sub
Private Sub gwSym4Core(control As IRibbonControl): InsertSymbol "℃": End Sub
Private Sub gwSym5Core(control As IRibbonControl): InsertSymbol "·": End Sub
Private Sub gwSym6Core(control As IRibbonControl): InsertSymbol "……": End Sub
Private Sub gwSym7Core(control As IRibbonControl): InsertSymbol "、": End Sub
Private Sub gwSym8Core(control As IRibbonControl): InsertSymbol "——": End Sub
Private Sub gwSym9Core(control As IRibbonControl): InsertSymbol "～": End Sub
Private Sub gwSym10Core(control As IRibbonControl): InsertSymbol "〔〕": End Sub
Private Sub gwSym11Core(control As IRibbonControl): InsertSymbol "《》": End Sub
Private Sub gwSym12Core(control As IRibbonControl): InsertSymbol "〈〉": End Sub
Private Sub gwSym13Core(control As IRibbonControl): InsertSymbol "＋": End Sub
Private Sub gwSym14Core(control As IRibbonControl): InsertSymbol "－": End Sub
Private Sub gwSym15Core(control As IRibbonControl): InsertSymbol "×": End Sub
Private Sub gwSym16Core(control As IRibbonControl): InsertSymbol "÷": End Sub
Private Sub gwSym17Core(control As IRibbonControl): InsertSymbol "①": End Sub
Private Sub gwSym18Core(control As IRibbonControl): InsertSymbol "②": End Sub
Private Sub gwSym19Core(control As IRibbonControl): InsertSymbol "③": End Sub
Private Sub gwSym20Core(control As IRibbonControl): InsertSymbol "④": End Sub
Private Sub gwSym21Core(control As IRibbonControl): InsertSymbol "⑤": End Sub
Private Sub gwSym22Core(control As IRibbonControl): InsertSymbol "⑥": End Sub
Private Sub gwSym23Core(control As IRibbonControl): InsertSymbol "⑦": End Sub
Private Sub gwSym24Core(control As IRibbonControl): InsertSymbol "⑧": End Sub
Private Sub gwSym25Core(control As IRibbonControl): InsertSymbol "⑨": End Sub
Private Sub gwSym26Core(control As IRibbonControl): InsertSymbol "⑩": End Sub
Private Sub gwSym27Core(control As IRibbonControl): InsertSymbol "□": End Sub
Private Sub gwSym28Core(control As IRibbonControl): InsertSymbol "★": End Sub

Private Sub gwBracketCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    FindReplace d, "\[([0-9]{1,4})\]", "〔\1〕", True
    GwStatus "方括号已替换为六角括号。"
End Sub

Private Sub gwBracket2Core(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    FindReplace d, "【([0-9]{1,4})】", "〔\1〕", True
    GwStatus "黑括号已替换为六角括号。"
End Sub

Private Sub gwCircledCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    Dim n As Long: n = NumToCircled(d)
    If n > 0 Then GwStatus "已转换 " & n & " 个数字为带圈序号。"
End Sub

'---- 副本 / 保护 / 加密 ----
' Word for Mac 实测 ExportAsFixedFormat 报“无效的过程调用或参数”(2026-12-27)，
' 改走 SaveAs2 wdFormatPDF 后切回原文件，与 DOC/WPS 副本同一路径。
Private Sub ExportPdf(ByVal d As Document, ByVal outPath As String)
    Dim orig As String, origFmt As Long
    orig = d.FullName: origFmt = d.SaveFormat
    d.SaveAs2 outPath, wdFormatPDF
    d.SaveAs2 orig, origFmt
End Sub

Private Sub SaveCopyCore(ByVal kind As String)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    If Len(d.Path) = 0 Then
        GwStatus "文档尚未保存到磁盘，无法生成副本。"
        Exit Sub
    End If
    Dim stem As String, outPath As String
    stem = d.Name
    If InStrRev(stem, ".") > 0 Then stem = Left$(stem, InStrRev(stem, ".") - 1)
    On Error GoTo Fail
    Select Case kind
        Case "pdf"
            outPath = d.Path & "/" & stem & ".pdf"
            ExportPdf d, outPath
        Case "doc", "wps"
            ' .wps 与 WPS 版 saveCopy 一致：Word 97 格式换扩展名，WPS 可直接打开
            outPath = d.Path & "/" & stem & IIf(kind = "doc", ".doc", ".wps")
            Dim orig As String, origFmt As Long
            orig = d.FullName: origFmt = d.SaveFormat
            d.SaveAs2 outPath, wdFormatDocument
            d.SaveAs2 orig, origFmt
    End Select
    GwStatus "已生成副本：" & vbCrLf & outPath
    Exit Sub
Fail:
    GwStatus "生成副本失败：" & Err.Description
End Sub

Private Sub gwSavePDFCore(control As IRibbonControl): SaveCopyCore "pdf": End Sub
Private Sub gwSaveDocCore(control As IRibbonControl): SaveCopyCore "doc": End Sub
Private Sub gwSaveWpsCore(control As IRibbonControl): SaveCopyCore "wps": End Sub

' 整篇导出图片：导出 PDF 后逐页渲染 PNG（200dpi）到同名文件夹
Private Sub gwSaveImageCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    If Len(d.Path) = 0 Then
        GwStatus "文档尚未保存到磁盘，无法生成图片副本。"
        Exit Sub
    End If
    Dim stem As String, pdfPath As String, outDir As String
    stem = d.Name
    If InStrRev(stem, ".") > 0 Then stem = Left$(stem, InStrRev(stem, ".") - 1)
    pdfPath = d.Path & "/" & stem & "-文枢临时.pdf"
    outDir = d.Path & "/" & stem & "-图片"
    On Error GoTo Fail
    ExportPdf d, pdfPath
    Dim r As String
    r = GwRunDialog("pdf2png", pdfPath & vbTab & outDir)
    If r = Chr$(0) Or Len(r) = 0 Then
        GwStatus "图片导出需要文枢对话框程序，请运行 install-word-mac.sh 安装。"
        Exit Sub
    End If
    GwStatus "已生成图片副本（" & Trim$(r) & " 页 PNG）：" & " " & outDir
    Exit Sub
Fail:
    GwStatus "生成图片副本失败：" & Err.Description
End Sub

Public Sub gwProtect(control As IRibbonControl, pressed As Boolean)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    On Error GoTo Fail
    If d.ProtectionType = wdNoProtection Then
        d.Protect wdAllowOnlyReading, False, ""
        GwStatus "已开启限制编辑（只读）。再次点击可取消。"
    Else
        d.Unprotect ""
        GwStatus "已取消限制编辑。"
    End If
    Exit Sub
Fail:
    GwStatus "限制编辑失败：" & Err.Description
End Sub

Private Sub gwSetPWCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    Dim openPwd As String, writePwd As String, pw As String
    pw = GwRunDialog("password", "")
    If pw = Chr$(0) Then
        openPwd = InputBox("请输入打开密码（留空表示不设置）：", "文档加密")
        writePwd = InputBox("请输入修改密码（留空表示不设置）：", "文档加密")
    ElseIf Len(pw) = 0 Then
        Exit Sub   ' 取消
    Else
        Dim tabPos As Long: tabPos = InStr(pw, vbTab)
        If tabPos > 0 Then
            openPwd = Left$(pw, tabPos - 1): writePwd = Mid$(pw, tabPos + 1)
        Else
            openPwd = pw
        End If
        writePwd = Replace(Replace(writePwd, vbCr, ""), vbLf, "")
    End If
    If Len(openPwd) = 0 And Len(writePwd) = 0 Then
        GwStatus "两个密码都为空，未做任何修改。"
        Exit Sub
    End If
    On Error GoTo Fail
    d.Password = openPwd
    d.WritePassword = writePwd
    d.Save
    GwStatus "密码已设置并保存。" & " " & "请务必记住密码，丢失后文档将无法打开。"
    Exit Sub
Fail:
    GwStatus "设置密码失败：" & Err.Description
End Sub

Private Sub gwClearPWCore(control As IRibbonControl)
    Dim d As Document: Set d = NeedDoc(): If d Is Nothing Then Exit Sub
    If MsgBox("确定要清除文档的打开密码和修改密码吗？", vbYesNo + vbQuestion, "文枢") <> vbYes Then Exit Sub
    On Error GoTo Fail
    d.Password = ""
    d.WritePassword = ""
    d.Save
    GwStatus "密码已清除并保存。"
    Exit Sub
Fail:
    GwStatus "清除密码失败：" & Err.Description
End Sub

Private Sub gwHelpCore(control As IRibbonControl)
    MsgBox "使用说明" & vbCrLf & vbCrLf & _
        "1. 一键排版：打开公文后点击「一键排版」，程序会识别标题、层级、正文、落款并完成版面与页码。" & vbCrLf & _
        "2. 局部调整：选中若干段落后点「正文」「一级标题」等按钮，只作用于选中范围。" & vbCrLf & _
        "3. 排版设置：点「页面设置」打开可视化对话框，改页边距、版心、字体与一键排版选项。" & vbCrLf & _
        "4. 排版工具：断行重排、删空行、中英文加空格等全文级处理在「排版工具」菜单里。" & vbCrLf & vbCrLf & _
        "提示：一键排版的标题识别是启发式规则，正式发文前请通读校对分页与落款。", _
        vbInformation, "文枢"
End Sub

Private Sub gwAboutCore(control As IRibbonControl)
    MsgBox "文枢公文排版助手（Mac Word 版 beta）" & vbCrLf & vbCrLf & _
        "由 WPS JS 版（银河麒麟 / WPS Mac）移植为 VBA 全局模板，" & vbCrLf & _
        "源头为开源「小恐龙公文排版助手」。按 GB/T 9704-2012 一键公文排版。" & vbCrLf & vbCrLf & _
        "免费，不含恶意代码。", vbInformation, "文枢"
End Sub

'======================================================================
' 快速访问工具栏入口（无参数，可直接挂 QAT / 宏菜单）
'======================================================================
Public Sub 文枢_一键排版(): gwAutoFormat Nothing: End Sub
Public Sub 文枢_页面设置(): gwTogglePane Nothing: End Sub
Public Sub 文枢_中文缩进(): gwIndent Nothing: End Sub
Public Sub 文枢_标题(): gwTitle Nothing: End Sub
Public Sub 文枢_正文(): gwBody Nothing: End Sub
Public Sub 文枢_一级标题(): gwH1 Nothing: End Sub
Public Sub 文枢_二级标题(): gwH2 Nothing: End Sub
Public Sub 文枢_版头(): gwFontHead Nothing: End Sub
Public Sub 文枢_落款(): gwFontSigner Nothing: End Sub
Public Sub 文枢_断行重排(): gwReflow Nothing: End Sub
Public Sub 文枢_删空行(): gwDelEmpty Nothing: End Sub
Public Sub 文枢_删空格(): gwDelSpace Nothing: End Sub
Public Sub 文枢_中英文加空格(): gwAddSpace Nothing: End Sub
Public Sub 文枢_公文样式(): gwStyles Nothing: End Sub
Public Sub 文枢_插入日期(): gwDate Nothing: End Sub
Public Sub 文枢_页码居中(): gwPageNumCenter Nothing: End Sub
Public Sub 文枢_页码外侧(): gwPageNumOutside Nothing: End Sub
Public Sub 文枢_红头线(): gwRedLine Nothing: End Sub
Public Sub 文枢_版记线(): gwFootLine1 Nothing: End Sub
Public Sub 文枢_盖章(): gwSeal Nothing: End Sub
Public Sub 文枢_生成PDF副本(): gwSavePDF Nothing: End Sub
Public Sub 文枢_帮助(): gwHelp Nothing: End Sub

'---------------- 入口包装：整组撤销 ----------------
Public Sub gwAutoFormat(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwAutoFormatCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwTogglePane(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwTogglePaneCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwIndent(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwIndentCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwFlatten(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwFlattenCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwHeadNoLine(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwHeadNoLineCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwToolsHint(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwToolsHintCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwReflow(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwReflowCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwBr2p(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwBr2pCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwDelSpace(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwDelSpaceCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwDelSelSpace(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwDelSelSpaceCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwDelEmpty(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwDelEmptyCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwDelGraphic(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwDelGraphicCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwDelLinks(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwDelLinksCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwAddSpace(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwAddSpaceCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwE2C(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwE2CCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwC2E(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwC2ECore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwClearColor(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwClearColorCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwTitle(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwTitleCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwTitleHei(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwTitleHeiCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwBody(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwBodyCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwH1(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwH1Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwH2(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwH2Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwH3(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwH3Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwH4(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwH4Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwFontHead(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwFontHeadCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwFontSigner(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwFontSignerCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwFontFoot(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwFontFootCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwFS2GB(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwFS2GBCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwGB2FS(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwGB2FSCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwKT2GB(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwKT2GBCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwGB2KT(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwGB2KTCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwBS2HT(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwBS2HTCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwHT2BS(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwHT2BSCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwMarkHint(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwMarkHintCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwNum2Txt(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwNum2TxtCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwStyles(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwStylesCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwDate(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwDateCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwLandscape(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwLandscapeCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwPageBreak(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwPageBreakCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwHeadSingle(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwHeadSingleCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwHeadMulti(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwHeadMultiCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwLetterTop(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwLetterTopCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwLetterBottom(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwLetterBottomCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwBindLine(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwBindLineCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwRedLine(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwRedLineCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwFootLine1(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwFootLine1Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwFootLine2(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwFootLine2Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwPageNumCenter(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwPageNumCenterCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwPageNumOutside(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwPageNumOutsideCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwImageFormat(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwImageFormatCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSeal(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSealCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym1(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym1Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym2(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym2Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym3(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym3Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym4(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym4Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym5(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym5Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym6(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym6Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym7(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym7Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym8(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym8Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym9(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym9Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym10(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym10Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym11(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym11Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym12(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym12Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym13(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym13Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym14(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym14Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym15(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym15Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym16(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym16Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym17(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym17Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym18(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym18Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym19(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym19Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym20(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym20Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym21(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym21Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym22(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym22Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym23(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym23Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym24(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym24Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym25(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym25Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym26(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym26Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym27(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym27Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSym28(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSym28Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwBracket(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwBracketCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwBracket2(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwBracket2Core control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwCircled(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwCircledCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSavePDF(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSavePDFCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSaveDoc(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSaveDocCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSaveWps(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSaveWpsCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSaveImage(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSaveImageCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwSetPW(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwSetPWCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwClearPW(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwClearPWCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwHelp(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwHelpCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub

Public Sub gwAbout(control As IRibbonControl)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "文枢"
    On Error GoTo 0
    gwAboutCore control
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub





