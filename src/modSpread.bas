Attribute VB_Name = "modSpread"
Option Explicit

' 水平均分／垂直均分：選取的圖片排成一列或一欄，大小依張數自動調整，間距相同

Private Const GAP As Single = 10           ' 圖片間距（點）
Private Const EDGE As Single = 20          ' 離投影片邊緣至少保留（點）

' 水平均分時每張同高，垂直均分時每張同寬；長寬比例不變
Public Function SpreadPictures(ByVal vertical As Boolean) As String
    Dim shapes As ShapeRange, pics() As Shape, shp As Shape, n As Long, i As Long
    Dim lengths() As Double, total As Double, thick As Double, spacing As Double, pos As Double
    Dim areaL As Double, areaT As Double, areaW As Double, areaH As Double
    Dim alongLen As Double, acrossLen As Double, acrossFrom As Double
    Dim lo As Double, hi As Double, half As Double, center As Double

    Set shapes = SelectedShapes()
    If Not shapes Is Nothing Then
        ReDim pics(1 To shapes.Count)
        For Each shp In shapes
            If IsPicture(shp) Then n = n + 1: Set pics(n) = shp
        Next
    End If
    If n < 2 Then SpreadPictures = "請先選取兩張以上的圖片。": Exit Function
    ReDim Preserve pics(1 To n)
    SortShapes pics, 1, n, vertical            ' 照目前的左右或上下順序

    areaL = EDGE: areaT = ContentTop()
    With ActivePresentation.PageSetup
        areaW = .SlideWidth - 2 * EDGE
        areaH = .SlideHeight - EDGE - areaT
    End With
    If vertical Then
        alongLen = areaH: acrossLen = areaW: acrossFrom = areaL: pos = areaT
    Else
        alongLen = areaW: acrossLen = areaH: acrossFrom = areaT: pos = areaL
    End If

    ' 每張在排列方向的長度（以另一方向為 1），以及整組目前在另一方向的範圍
    ReDim lengths(1 To n)
    For i = 1 To n
        lengths(i) = SeenSize(pics(i), Not vertical) / SeenSize(pics(i), vertical)
        total = total + lengths(i)
        half = SeenSize(pics(i), vertical) / 2
        If vertical Then center = pics(i).Left + pics(i).Width / 2 Else center = pics(i).Top + pics(i).Height / 2
        If i = 1 Or center - half < lo Then lo = center - half
        If i = 1 Or center + half > hi Then hi = center + half
    Next

    spacing = GAP
    If spacing * (n - 1) > alongLen / 4 Then spacing = alongLen / 4 / (n - 1)      ' 張數很多時縮小間距
    thick = (alongLen - (n - 1) * spacing) / total
    If thick > acrossLen Then
        ' 已經到頁面上限，剩下的空間平均分到圖片之間和兩側
        thick = acrossLen
        spacing = (alongLen - thick * total) / (n + 1)
        pos = pos + spacing
    End If

    ' 另一方向維持在原本的位置附近，不超出頁面
    center = (lo + hi) / 2
    If center > acrossFrom + acrossLen - thick / 2 Then center = acrossFrom + acrossLen - thick / 2
    If center < acrossFrom + thick / 2 Then center = acrossFrom + thick / 2

    Application.StartNewUndoEntry
    For i = 1 To n
        If vertical Then
            PlaceSeen pics(i), center, pos + lengths(i) * thick / 2, thick, lengths(i) * thick
        Else
            PlaceSeen pics(i), pos + lengths(i) * thick / 2, center, lengths(i) * thick, thick
        End If
        pos = pos + lengths(i) * thick + spacing
    Next
End Function

' 頁面有標題時從標題下方開始排，不蓋到標題
Private Function ContentTop() As Double
    Dim title As Shape, bottom As Double
    ContentTop = EDGE
    On Error Resume Next
    Set title = ActiveWindow.View.Slide.Shapes.Title
    If title Is Nothing Then Exit Function
    If Not title.TextFrame.HasText Then Exit Function
    bottom = title.Top + title.Height
    If bottom > EDGE And bottom < ActivePresentation.PageSetup.SlideHeight / 2 Then ContentTop = bottom + GAP / 2
End Function

Private Function IsSideways(ByVal shp As Shape) As Boolean
    Dim r As Double
    r = shp.Rotation
    If r >= 180 Then r = r - 180
    IsSideways = (r > 45 And r < 135)
End Function

' 畫面上看到的寬或高（轉了 90 度的圖，寬高會對調）
Private Function SeenSize(ByVal shp As Shape, ByVal wantWidth As Boolean) As Double
    If wantWidth <> IsSideways(shp) Then SeenSize = shp.Width Else SeenSize = shp.Height
End Function

Private Sub PlaceSeen(ByVal shp As Shape, ByVal midX As Double, ByVal midY As Double, _
                      ByVal seenW As Double, ByVal seenH As Double)
    Dim oldLock As Long
    oldLock = shp.LockAspectRatio
    shp.LockAspectRatio = msoFalse
    If IsSideways(shp) Then
        shp.Width = seenH: shp.Height = seenW
    Else
        shp.Width = seenW: shp.Height = seenH
    End If
    shp.Left = midX - shp.Width / 2
    shp.Top = midY - shp.Height / 2
    shp.LockAspectRatio = oldLock
End Sub
