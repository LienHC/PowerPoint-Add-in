Attribute VB_Name = "modFonts"
Option Explicit

' 全部字型統一：整份簡報的中文、英數各用一種字型。大小、顏色、粗體都不改

Private Const DEFAULT_FAR As String = "微軟正黑體"      ' 簡報沒有指定中文字型時使用
Private Const SYMBOL_FONTS As String = "|symbol|wingdings|wingdings 2|wingdings 3|webdings|marlett|mt extra|cambria math|segoe ui symbol|segoe ui emoji|"

Private mLatin As String, mFar As String
Private mLatinCount As Object, mFarCount As Object

' 有選取文字框就以它的字型為準，否則用整份簡報用得最多的字型
Public Function UnifyFonts() As String
    Dim sld As Object, shp As Shape, dsn As Object, lay As Object

    If Application.Windows.Count = 0 Then UnifyFonts = "請先開啟簡報。": Exit Function
    Set mLatinCount = CreateObject("Scripting.Dictionary")
    Set mFarCount = CreateObject("Scripting.Dictionary")
    mLatin = "": mFar = ""

    ReadSelection
    If Len(mLatin) = 0 Or Len(mFar) = 0 Then
        For Each sld In ActivePresentation.Slides
            For Each shp In sld.Shapes
                Visit shp, False
            Next
        Next
        If Len(mLatin) = 0 Then mLatin = MostUsed(mLatinCount)
        If Len(mFar) = 0 Then mFar = MostUsed(mFarCount)
    End If
    If Len(mLatin) = 0 And Len(mFar) = 0 Then UnifyFonts = "這份簡報沒有文字。": Exit Function
    If Len(mFar) = 0 Then mFar = DEFAULT_FAR
    If Len(mLatin) = 0 Then mLatin = mFar

    Application.StartNewUndoEntry
    ' 先改佈景主題，跟著主題走的文字和之後新增的文字也會一致
    For Each dsn In ActivePresentation.Designs
        SetThemeFonts dsn.SlideMaster
        For Each shp In dsn.SlideMaster.Shapes
            Visit shp, True
        Next
        For Each lay In dsn.SlideMaster.CustomLayouts
            For Each shp In lay.Shapes
                Visit shp, True
            Next
        Next
    Next
    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            Visit shp, True
        Next
    Next
    UnifyFonts = "已統一整份簡報的字型。" & vbCrLf & "中文：" & mFar & vbCrLf & "英文和數字：" & mLatin
End Function

Private Sub SetThemeFonts(ByVal master As Object)
    On Error Resume Next
    With master.Theme.ThemeFontScheme
        .MajorFont(msoThemeLatin).Name = mLatin
        .MinorFont(msoThemeLatin).Name = mLatin
        .MajorFont(msoThemeEastAsian).Name = mFar
        .MinorFont(msoThemeEastAsian).Name = mFar
    End With
End Sub

Private Sub ReadSelection()
    Dim picked As ShapeRange, shp As Shape, i As Long, r As Object
    Set picked = SelectedShapes()
    If picked Is Nothing Then Exit Sub
    For Each shp In picked
        If shp.HasTextFrame Then
            For i = 1 To shp.TextFrame.TextRange.Runs.Count
                Set r = shp.TextFrame.TextRange.Runs(i)
                If Not IsSymbolFont(r.Font.Name) Then
                    If Len(mLatin) = 0 Then mLatin = RealName(r.Font.Name)
                    If Len(mFar) = 0 Then mFar = RealName(r.Font.NameFarEast)
                End If
            Next
        End If
    Next
End Sub

' 走過一個物件裡的所有文字。change 為 False 時只統計，True 時套用
Private Sub Visit(ByVal shp As Shape, ByVal change As Boolean)
    Dim part As Shape, r As Long, c As Long, i As Long
    If shp.Type = msoGroup Then
        For Each part In shp.GroupItems
            Visit part, change
        Next
    ElseIf shp.HasTable Then
        For r = 1 To shp.Table.Rows.Count
            For c = 1 To shp.Table.Columns.Count
                VisitText shp.Table.Cell(r, c).Shape.TextFrame.TextRange, change
            Next
        Next
    ElseIf shp.HasSmartArt Then
        For i = 1 To shp.SmartArt.AllNodes.Count
            VisitText shp.SmartArt.AllNodes(i).TextFrame2.TextRange, change
        Next
    ElseIf shp.HasChart Then
        If change Then VisitChart shp
    ElseIf shp.HasTextFrame Then
        VisitText shp.TextFrame.TextRange, change
    End If
End Sub

Private Sub VisitChart(ByVal shp As Shape)
    On Error Resume Next
    With shp.Chart.ChartArea.Format.TextFrame2.TextRange.Font
        .Name = mLatin
        .NameFarEast = mFar
    End With
End Sub

Private Sub VisitText(ByVal tr As Object, ByVal change As Boolean)
    Dim i As Long, r As Object
    If Len(tr.Text) = 0 Then Exit Sub
    If change Then
        If IsDone(tr.Font.Name, mLatin) And IsDone(tr.Font.NameFarEast, mFar) Then Exit Sub
    End If
    ' 改完字型後相鄰的文字會合併成一段，所以從最後面往前改
    For i = tr.Runs.Count To 1 Step -1
        Set r = tr.Runs(i)
        If Not IsSymbolFont(r.Font.Name) Then      ' 用符號字型打的 μ、箭頭等改了會變成別的字
            If change Then
                If Not IsDone(r.Font.Name, mLatin) Then r.Font.Name = mLatin
                If Not IsDone(r.Font.NameFarEast, mFar) Then r.Font.NameFarEast = mFar
            Else
                CountText r.Text, RealName(r.Font.Name), RealName(r.Font.NameFarEast)
            End If
        End If
    Next
End Sub

' + 開頭代表跟著佈景主題，主題已經改好了
Private Function IsDone(ByVal current As String, ByVal target As String) As Boolean
    IsDone = (current = target Or Left(current, 1) = "+")
End Function

Private Function IsSymbolFont(ByVal fontName As String) As Boolean
    If Len(fontName) > 0 Then IsSymbolFont = InStr(SYMBOL_FONTS, "|" & LCase(fontName) & "|") > 0
End Function

' 把 +mn-ea 這類名稱換成佈景主題實際的字型；主題沒指定時是空字串
Private Function RealName(ByVal fontName As String) As String
    RealName = fontName
    If Left(fontName, 1) <> "+" Then Exit Function
    RealName = ""
    On Error Resume Next
    With ActivePresentation.SlideMaster.Theme.ThemeFontScheme
        Select Case LCase(fontName)
            Case "+mj-lt": RealName = .MajorFont(msoThemeLatin).Name
            Case "+mn-lt": RealName = .MinorFont(msoThemeLatin).Name
            Case "+mj-ea": RealName = .MajorFont(msoThemeEastAsian).Name
            Case "+mn-ea": RealName = .MinorFont(msoThemeEastAsian).Name
        End Select
    End With
End Function

Private Sub CountText(ByVal s As String, ByVal latinName As String, ByVal farName As String)
    Dim i As Long, code As Long, nLatin As Long, nFar As Long
    For i = 1 To Len(s)
        code = AscW(Mid(s, i, 1))
        If code < 0 Or code >= 11904 Then      ' 中日文；AscW 超過 32767 會變負數
            nFar = nFar + 1
        ElseIf code > 32 Then
            nLatin = nLatin + 1
        End If
    Next
    If nLatin > 0 And Len(latinName) > 0 Then mLatinCount(latinName) = mLatinCount(latinName) + nLatin
    If nFar > 0 And Len(farName) > 0 Then mFarCount(farName) = mFarCount(farName) + nFar
End Sub

Private Function MostUsed(ByVal counts As Object) As String
    Dim key As Variant, best As Long
    For Each key In counts.Keys
        If counts(key) > best Then best = counts(key): MostUsed = key
    Next
End Function
