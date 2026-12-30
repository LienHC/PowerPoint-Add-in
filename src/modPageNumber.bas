Attribute VB_Name = "modPageNumber"
Option Explicit

' 自動整理頁數：整份簡報改用會自動更新的頁碼，位置和樣式一致

Private Const TAG_PAGENO As String = "REPORTTOOLS_PAGENO"
Private Const HOLDER_PAGENO As Long = 13        ' ppPlaceholderSlideNumber

Private mL As Single, mT As Single, mW As Single, mH As Single
Private mFont As String, mFontFar As String, mSize As Single, mColor As Long, mBold As Long
Private mAlign As Long, mAnchor As Long

' 以第一個有頁碼的頁面為準；都沒有就用版面配置原本的頁碼位置。標題投影片當封面，不加頁碼
Public Function AutoNumberPages() As String
    Dim sld As Object, shp As Shape, found As Shape, hasStyle As Boolean
    Dim typed As Long, i As Long, done As Long, replaced As String, unsure As String

    If Application.Windows.Count = 0 Then AutoNumberPages = "請先開啟簡報。": Exit Function

    For Each sld In ActivePresentation.Slides
        If Not hasStyle And Not IsCover(sld) Then
            Set found = FindNumber(sld, typed)
            If Not found Is Nothing Then ReadStyle found: hasStyle = True
        End If
    Next

    Application.StartNewUndoEntry
    For Each sld In ActivePresentation.Slides
        If Not IsCover(sld) Then
            Set found = FindNumber(sld, typed)
            If typed > 1 Then unsure = unsure & "、" & sld.SlideIndex
            If typed = 1 Then replaced = replaced & "、" & sld.SlideIndex: found.Delete
            For i = sld.Shapes.Count To 1 Step -1
                If IsNumberField(sld.Shapes(i)) Then sld.Shapes(i).Delete
            Next

            Set shp = AddNumber(sld)
            If Not hasStyle Then ReadStyle shp: hasStyle = True
            ApplyStyle shp
            done = done + 1
        End If
    Next

    If done = 0 Then AutoNumberPages = "除了封面沒有其他頁，不需要頁碼。": Exit Function
    AutoNumberPages = "已整理 " & done & " 頁的頁碼，之後調整順序會自動更新。"
    If ActivePresentation.PageSetup.FirstSlideNumber > 1 Then
        AutoNumberPages = AutoNumberPages & vbCrLf & "這份簡報設定從 " & ActivePresentation.PageSetup.FirstSlideNumber & _
                          " 開始編號，要改請到「設計 → 投影片大小 → 自訂」。"
    End If
    If Len(replaced) > 0 Then AutoNumberPages = AutoNumberPages & vbCrLf & "手動輸入的頁碼已換掉：第 " & Mid(replaced, 2) & " 頁。"
    If Len(unsure) > 0 Then AutoNumberPages = AutoNumberPages & vbCrLf & "下方有好幾個數字，分不出哪個是舊頁碼，沒有刪除，請檢查：第 " & Mid(unsure, 2) & " 頁。"
End Function

Private Function IsCover(ByVal sld As Object) As Boolean
    IsCover = (sld.SlideIndex = 1 And sld.Layout = ppLayoutTitle)
End Function

' 找出這一頁的頁碼。沒有頁碼欄位時才找手動輸入的，typed 是找到幾個；超過一個就不猜
Private Function FindNumber(ByVal sld As Object, ByRef typed As Long) As Shape
    Dim shp As Shape, hit As Shape
    typed = 0
    For Each shp In sld.Shapes
        If IsNumberField(shp) Then Set FindNumber = shp: Exit Function
    Next
    For Each shp In sld.Shapes
        If IsTypedNumber(shp) Then typed = typed + 1: Set hit = shp
    Next
    If typed = 1 Then Set FindNumber = hit
End Function

Private Function IsNumberField(ByVal shp As Shape) As Boolean
    If shp.Type = TYPE_PLACEHOLDER Then
        IsNumberField = (shp.PlaceholderFormat.Type = HOLDER_PAGENO)
    Else
        IsNumberField = (shp.Tags(TAG_PAGENO) = "1")
    End If
End Function

' 手動輸入的頁碼：在頁面最下方的左、中、右，內容只有 12、P.12、- 12 -、12/30、第 12 頁這類文字
Private Function IsTypedNumber(ByVal shp As Shape) As Boolean
    Dim s As String, mark As Variant, x As Double, y As Double, i As Long
    If shp.Type <> msoTextBox Then Exit Function
    If Not shp.TextFrame.HasText Then Exit Function
    With ActivePresentation.PageSetup
        x = (shp.Left + shp.Width / 2) / .SlideWidth
        y = (shp.Top + shp.Height / 2) / .SlideHeight
    End With
    If y < 0.88 Then Exit Function
    If Not (x < 0.2 Or x > 0.8 Or (x > 0.45 And x < 0.55)) Then Exit Function

    s = LCase(shp.TextFrame.TextRange.Text)
    If Len(s) > 20 Then Exit Function
    For Each mark In Array("page", "p.", "p", "第", "頁", "共", " ", "　", ChrW(8211), ChrW(8212), vbCr)
        s = Replace(s, mark, "")
    Next
    If Left(s, 1) = "-" And Right(s, 1) = "-" And Len(s) > 2 Then s = Mid(s, 2, Len(s) - 2)
    i = InStr(s, "/")
    If i > 0 Then
        IsTypedNumber = IsShortNumber(Left(s, i - 1)) And IsShortNumber(Mid(s, i + 1))
    Else
        IsTypedNumber = IsShortNumber(s)
    End If
End Function

Private Function IsShortNumber(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Or Len(s) > 3 Then Exit Function
    For i = 1 To Len(s)
        If InStr("0123456789", Mid(s, i, 1)) = 0 Then Exit Function
    Next
    IsShortNumber = True
End Function

' 優先用版面配置的頁碼；版面配置沒有頁碼時改放文字框
Private Function AddNumber(ByVal sld As Object) As Shape
    Dim shp As Shape
    On Error Resume Next
    sld.HeadersFooters.SlideNumber.Visible = msoTrue
    On Error GoTo 0
    For Each shp In sld.Shapes
        If IsNumberField(shp) Then Set AddNumber = shp: Exit Function
    Next

    With ActivePresentation.PageSetup
        Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, .SlideWidth - 100, .SlideHeight - 40, 80, 24)
    End With
    shp.TextFrame.TextRange.InsertSlideNumber
    shp.TextFrame.TextRange.Font.Size = 12
    shp.TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignRight
    shp.Tags.Add TAG_PAGENO, "1"
    shp.Name = "頁碼"
    Set AddNumber = shp
End Function

Private Sub ReadStyle(ByVal shp As Shape)
    Dim mid0 As Single, pageW As Single
    mL = shp.Left: mT = shp.Top: mW = shp.Width: mH = shp.Height
    With shp.TextFrame
        mAnchor = .VerticalAnchor
        mAlign = .TextRange.ParagraphFormat.Alignment
        mFont = .TextRange.Font.Name: mFontFar = .TextRange.Font.NameFarEast
        mSize = .TextRange.Font.Size: mBold = .TextRange.Font.Bold
        mColor = .TextRange.Font.Color.RGB
    End With
    ' 太窄的框放不下三位數，加寬時靠近頁面邊緣的那一側不動
    If mW < 60 Then
        pageW = ActivePresentation.PageSetup.SlideWidth
        mid0 = mL + mW / 2
        If mid0 > pageW * 0.6 Then
            mL = mL + mW - 60: mAlign = ppAlignRight
        ElseIf mid0 < pageW * 0.4 Then
            mAlign = ppAlignLeft
        Else
            mL = mid0 - 30: mAlign = ppAlignCenter
        End If
        mW = 60
    End If
End Sub

Private Sub ApplyStyle(ByVal shp As Shape)
    With shp.TextFrame
        .AutoSize = ppAutoSizeNone
        .VerticalAnchor = mAnchor
        .TextRange.ParagraphFormat.Alignment = mAlign
        If Len(mFont) > 0 Then .TextRange.Font.Name = mFont
        If Len(mFontFar) > 0 Then .TextRange.Font.NameFarEast = mFontFar
        If mSize > 0 Then .TextRange.Font.Size = mSize
        .TextRange.Font.Bold = mBold
        .TextRange.Font.Color.RGB = mColor
    End With
    shp.LockAspectRatio = msoFalse
    shp.Width = mW: shp.Height = mH
    shp.Left = mL: shp.Top = mT
End Sub
