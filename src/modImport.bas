Attribute VB_Name = "modImport"
Option Explicit

' 批次匯入圖片：排成格狀，或一頁一張

Private Declare PtrSafe Function StrCmpLogicalW Lib "shlwapi" (ByVal a As LongPtr, ByVal b As LongPtr) As Long

Private Const MAX_PER_SLIDE As Long = 12
Private Const GAP As Single = 10
Private Const EDGE As Single = 24

Public Function PickAndImport(ByVal onePerSlide As Boolean) As String
    Dim files As String
    If Application.Presentations.Count = 0 Or Application.Windows.Count = 0 Then
        PickAndImport = "請先開啟一份簡報。": Exit Function
    End If
    files = PickPictureFiles("選取要匯入的圖片（可一次選多張）")
    If Len(files) > 0 Then PickAndImport = ImportPictures(files, onePerSlide)
End Function

' 傳回以 | 分隔的完整路徑；取消時是空字串
Public Function PickPictureFiles(ByVal title As String) As String
    Dim dlg As Object, i As Long
    Set dlg = Application.FileDialog(3)       ' msoFileDialogFilePicker
    dlg.Title = title
    dlg.AllowMultiSelect = True
    dlg.Filters.Clear
    dlg.Filters.Add "圖片", "*.emf;*.wmf;*.png;*.jpg;*.jpeg;*.jpe;*.jfif;*.bmp;*.dib;*.gif;*.tif;*.tiff"
    If dlg.Show = 0 Then Exit Function

    For i = 1 To dlg.SelectedItems.Count
        PickPictureFiles = PickPictureFiles & IIf(i > 1, "|", "") & dlg.SelectedItems(i)
    Next
End Function

' fileList：以 | 分隔的完整路徑
Public Function ImportPictures(ByVal fileList As String, ByVal onePerSlide As Boolean) As String
    Dim files() As String, pres As Presentation, sld As Slide, batch As Collection
    Dim i As Long, perSlide As Long, slideNo As Long, firstSlide As Long, failed As String, pic As Shape

    files = Split(fileList, "|")
    SortNaturally files
    Set pres = ActivePresentation
    perSlide = IIf(onePerSlide, 1, MAX_PER_SLIDE)
    Application.StartNewUndoEntry

    slideNo = CurrentSlideIndex()
    Set batch = New Collection
    For i = 0 To UBound(files)
        If batch.Count = 0 And sld Is Nothing Then
            Set sld = NextSlide(pres, slideNo)
            slideNo = sld.SlideIndex
            If firstSlide = 0 Then firstSlide = slideNo
        End If
        Set pic = AddPictureFile(sld, files(i))
        If pic Is Nothing Then
            failed = failed & vbCrLf & Mid$(files(i), InStrRev(files(i), "\") + 1)
        Else
            batch.Add pic
        End If
        If batch.Count = perSlide Or i = UBound(files) Then
            ArrangeOnSlide sld, batch
            Set batch = New Collection
            Set sld = Nothing
        End If
    Next

    On Error Resume Next
    ActiveWindow.View.GotoSlide firstSlide
    If Len(failed) > 0 Then ImportPictures = "以下檔案無法匯入，其他圖片已完成：" & failed
End Function

Private Function CurrentSlideIndex() As Long
    On Error Resume Next
    CurrentSlideIndex = ActiveWindow.View.Slide.SlideIndex
    If CurrentSlideIndex = 0 Then CurrentSlideIndex = ActivePresentation.Slides.Count
End Function

' 目前這頁還沒有內容就直接用，否則在後面新增一頁
Private Function NextSlide(ByVal pres As Presentation, ByVal afterIndex As Long) As Slide
    If afterIndex > 0 Then
        If IsFree(pres.Slides(afterIndex)) Then Set NextSlide = pres.Slides(afterIndex): Exit Function
    End If
    Set NextSlide = pres.Slides.Add(afterIndex + 1, ppLayoutTitleOnly)
End Function

Private Function IsFree(ByVal sld As Slide) As Boolean
    Dim shp As Shape
    For Each shp In sld.Shapes
        If shp.Type <> TYPE_PLACEHOLDER Then Exit Function
        If Not IsTitle(shp) Then
            If Not shp.HasTextFrame Then Exit Function
            If shp.TextFrame.HasText Then Exit Function
        End If
    Next
    IsFree = True
End Function

Private Function IsTitle(ByVal shp As Shape) As Boolean
    If shp.Type <> TYPE_PLACEHOLDER Then Exit Function
    Select Case shp.PlaceholderFormat.Type
        Case ppPlaceholderTitle, ppPlaceholderCenterTitle: IsTitle = True
    End Select
End Function

Public Function AddPictureFile(ByVal sld As Object, ByVal filePath As String) As Shape
    Dim guarded As Collection, pic As Shape
    Set guarded = GuardEmptyPlaceholders(sld)
    On Error Resume Next
    Set pic = sld.Shapes.AddPicture(filePath, msoFalse, msoTrue, 0, 0)
    If Not pic Is Nothing Then
        pic.AlternativeText = Mid$(filePath, InStrRev(filePath, "\") + 1)
        pic.Tags.Add TAG_FILE, pic.AlternativeText      ' 之後批次換圖用
    End If
    On Error GoTo 0
    ReleasePlaceholders guarded
    Set AddPictureFile = pic
End Function

Private Sub ArrangeOnSlide(ByVal sld As Slide, ByVal pics As Collection)
    Dim shp As Shape, n As Long, i As Long, cols As Long, rows As Long, ratio As Double
    Dim topY As Single, areaW As Single, areaH As Single, cellW As Single, cellH As Single, usedW As Single

    n = pics.Count
    If n = 0 Then Exit Sub
    topY = EDGE
    For Each shp In sld.Shapes
        If IsTitle(shp) Then If shp.Top + shp.Height + 6 > topY Then topY = shp.Top + shp.Height + 6
    Next
    With sld.Parent.PageSetup
        If topY > .SlideHeight * 0.5 Then topY = EDGE      ' 標題在頁面中間或下方的版面
        areaW = .SlideWidth - 2 * EDGE
        areaH = .SlideHeight - topY - EDGE
    End With

    For Each shp In pics
        ratio = ratio + shp.Width / shp.Height / n
    Next
    cols = BestColumns(n, ratio, areaW, areaH, GAP)
    rows = (n + cols - 1) \ cols
    cellW = (areaW - (cols - 1) * GAP) / cols
    cellH = (areaH - (rows - 1) * GAP) / rows
    If cellW > cellH * ratio Then cellW = cellH * ratio Else cellH = cellW / ratio
    usedW = cols * cellW + (cols - 1) * GAP

    For i = 1 To n
        FitInBox pics(i), EDGE + (areaW - usedW) / 2 + ((i - 1) Mod cols) * (cellW + GAP), _
                 topY + ((i - 1) \ cols) * (cellH + GAP), cellW, cellH
    Next
End Sub

' 跟檔案總管一樣的順序：圖2 排在圖10 前面
Public Sub SortNaturally(ByRef files() As String)
    Dim i As Long, j As Long, cur As String
    For i = LBound(files) + 1 To UBound(files)
        cur = files(i)
        j = i - 1
        Do While j >= LBound(files)
            If StrCmpLogicalW(StrPtr(files(j)), StrPtr(cur)) <= 0 Then Exit Do
            files(j + 1) = files(j)
            j = j - 1
        Loop
        files(j + 1) = cur
    Next
End Sub
