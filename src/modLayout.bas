Attribute VB_Name = "modLayout"
Option Explicit

' 統一圖片大小並對齊、複製／貼上位置與大小

Private Const GAP As Single = 10           ' 圖片間距（點）
Private Const EDGE As Single = 20          ' 離投影片邊緣至少保留（點）

Private mHasPlacement As Boolean
Private mL As Single, mT As Single, mW As Single, mH As Single

' 以第一張選取的圖為基準，其他圖調成同尺寸，並依目前的大致位置排成整齊的列與欄
Public Function UnifyPictures() As String
    Dim shapes As ShapeRange, pics() As Shape, rowOf() As Long, colOf() As Long
    Dim shp As Shape, n As Long, i As Long, rowCount As Long, colCount As Long, perRow As Long
    Dim cellW As Single, cellH As Single, areaW As Single, areaH As Single
    Dim gridW As Single, gridH As Single, k As Double, x0 As Single, y0 As Single, odd As Long
    Dim regrid As Boolean

    Set shapes = SelectedShapes()
    If Not shapes Is Nothing Then
        ReDim pics(1 To shapes.Count)
        For Each shp In shapes
            If IsPicture(shp) Then n = n + 1: Set pics(n) = shp
        Next
    End If
    If n < 2 Then UnifyPictures = "請先選取兩張以上的圖片，第一張會當作大小的基準。": Exit Function
    ReDim Preserve pics(1 To n)

    cellW = pics(1).Width: cellH = pics(1).Height
    x0 = pics(1).Left: y0 = pics(1).Top
    For i = 2 To n
        If pics(i).Left < x0 Then x0 = pics(i).Left
        If pics(i).Top < y0 Then y0 = pics(i).Top
    Next
    With ActivePresentation.PageSetup
        areaW = .SlideWidth - 2 * EDGE
        areaH = .SlideHeight - 2 * EDGE
    End With

    GroupIntoRows pics, rowOf, colOf, rowCount, colCount
    ' 全部疊在一起或排成太長的一列時，改用最適合的欄數
    If rowCount = 1 And colCount * cellW + (colCount - 1) * GAP > areaW Then
        regrid = True
        perRow = BestColumns(n, cellW / cellH, areaW, areaH, GAP)
        For i = 1 To n
            rowOf(i) = (i - 1) \ perRow + 1
            colOf(i) = (i - 1) Mod perRow + 1
        Next
        colCount = perRow
        rowCount = (n + perRow - 1) \ perRow
    End If

    ' 超出投影片時整組等比例縮小
    k = 1
    If colCount * cellW > areaW - (colCount - 1) * GAP Then k = (areaW - (colCount - 1) * GAP) / (colCount * cellW)
    If rowCount * cellH * k > areaH - (rowCount - 1) * GAP Then k = (areaH - (rowCount - 1) * GAP) / (rowCount * cellH)
    cellW = cellW * k: cellH = cellH * k
    gridW = colCount * cellW + (colCount - 1) * GAP
    gridH = rowCount * cellH + (rowCount - 1) * GAP
    If regrid Then x0 = EDGE + (areaW - gridW) / 2: y0 = EDGE + (areaH - gridH) / 2
    x0 = Clamp(x0, EDGE, EDGE + areaW - gridW)
    y0 = Clamp(y0, EDGE, EDGE + areaH - gridH)

    Application.StartNewUndoEntry
    For i = 1 To n
        If FitInBox(pics(i), x0 + (colOf(i) - 1) * (cellW + GAP), y0 + (rowOf(i) - 1) * (cellH + GAP), cellW, cellH) Then odd = odd + 1
    Next
    If odd > 0 Then UnifyPictures = "已排好。其中 " & odd & " 張的長寬比例跟第一張不同，為了不變形，只縮放到同一格內並置中。"
End Function

' 依垂直位置分列、每列由左到右編號；陣列會重新排序
Private Sub GroupIntoRows(ByRef pics() As Shape, ByRef rowOf() As Long, ByRef colOf() As Long, _
                          ByRef rowCount As Long, ByRef colCount As Long)
    Dim n As Long, i As Long, startAt As Long, rowY As Single, limitY As Single
    n = UBound(pics)
    ReDim rowOf(1 To n): ReDim colOf(1 To n)

    For i = 1 To n
        limitY = limitY + pics(i).Height / n / 2      ' 平均高度的一半
    Next
    SortShapes pics, 1, n, True

    startAt = 1: rowCount = 1: rowY = CenterY(pics(1))
    For i = 2 To n + 1
        If i > n Then
            FinishRow pics, rowOf, colOf, startAt, n, rowCount, colCount
        ElseIf CenterY(pics(i)) - rowY > limitY Then
            FinishRow pics, rowOf, colOf, startAt, i - 1, rowCount, colCount
            startAt = i: rowCount = rowCount + 1: rowY = CenterY(pics(i))
        End If
    Next
End Sub

Private Sub FinishRow(ByRef pics() As Shape, ByRef rowOf() As Long, ByRef colOf() As Long, _
                      ByVal first As Long, ByVal last As Long, ByVal rowNo As Long, ByRef colCount As Long)
    Dim i As Long
    SortShapes pics, first, last, False
    For i = first To last
        rowOf(i) = rowNo
        colOf(i) = i - first + 1
    Next
    If last - first + 1 > colCount Then colCount = last - first + 1
End Sub

Private Sub SortShapes(ByRef pics() As Shape, ByVal first As Long, ByVal last As Long, ByVal byY As Boolean)
    Dim i As Long, j As Long, cur As Shape
    For i = first + 1 To last
        Set cur = pics(i)
        j = i - 1
        Do While j >= first
            If SortKey(pics(j), byY) <= SortKey(cur, byY) Then Exit Do
            Set pics(j + 1) = pics(j)
            j = j - 1
        Loop
        Set pics(j + 1) = cur
    Next
End Sub

Private Function SortKey(ByVal shp As Shape, ByVal byY As Boolean) As Single
    If byY Then SortKey = CenterY(shp) Else SortKey = shp.Left + shp.Width / 2
End Function

Private Function CenterY(ByVal shp As Shape) As Single
    CenterY = shp.Top + shp.Height / 2
End Function

Private Function Clamp(ByVal v As Single, ByVal lo As Single, ByVal hi As Single) As Single
    If v > hi Then v = hi
    If v < lo Then v = lo
    Clamp = v
End Function

Public Function CopyPlacement() As String
    Dim shapes As ShapeRange
    Set shapes = SelectedShapes()
    If shapes Is Nothing Then CopyPlacement = "請先選取一個圖片或物件。": Exit Function
    If shapes.Count <> 1 Then CopyPlacement = "一次只能複製一個物件的位置與大小。": Exit Function
    mL = shapes(1).Left: mT = shapes(1).Top
    mW = shapes(1).Width: mH = shapes(1).Height
    mHasPlacement = True
End Function

Public Function PastePlacement() As String
    Dim shapes As ShapeRange, shp As Shape, odd As Long, oldLock As Long

    If Not mHasPlacement Then PastePlacement = "還沒有複製位置與大小，請先選取物件並按「複製位置大小」。": Exit Function
    Set shapes = SelectedShapes()
    If shapes Is Nothing Then PastePlacement = "請先選取要套用的圖片或物件。": Exit Function

    Application.StartNewUndoEntry
    For Each shp In shapes
        If IsPicture(shp) And mW > 0 And mH > 0 Then
            If FitInBox(shp, mL, mT, mW, mH) Then odd = odd + 1
        Else
            oldLock = shp.LockAspectRatio
            shp.LockAspectRatio = msoFalse
            shp.Width = mW: shp.Height = mH
            shp.Left = mL: shp.Top = mT
            shp.LockAspectRatio = oldLock
        End If
    Next
    If odd > 0 Then PastePlacement = "已套用。其中 " & odd & " 張圖片的長寬比例不同，為了不變形，只縮放到相同範圍內並置中。"
End Function
