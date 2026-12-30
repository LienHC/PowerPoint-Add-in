Attribute VB_Name = "modShared"
Option Explicit

' 各功能共用的工具

Public Const TYPE_LINKED_PICTURE As Long = 11
Public Const TYPE_PICTURE As Long = 13
Public Const TYPE_PLACEHOLDER As Long = 14
Public Const TYPE_GRAPHIC As Long = 28      ' SVG，2016 的列舉沒有這個值

Public Const PICTURE_EXTENSIONS As String = "|emf|wmf|png|jpg|jpeg|jpe|jfif|bmp|dib|gif|tif|tiff|"

Public Function IsPicture(ByVal shp As Shape) As Boolean
    Dim t As Long
    t = shp.Type
    If t = TYPE_PLACEHOLDER Then
        On Error Resume Next
        t = shp.PlaceholderFormat.ContainedType
        On Error GoTo 0
    End If
    IsPicture = (t = TYPE_PICTURE Or t = TYPE_LINKED_PICTURE Or t = TYPE_GRAPHIC)
End Function

' 目前選取的圖形；沒有選到就傳回 Nothing
Public Function SelectedShapes() As ShapeRange
    Dim sel As Selection
    If Application.Windows.Count = 0 Then Exit Function
    On Error Resume Next
    Set sel = ActiveWindow.Selection
    If sel Is Nothing Then Exit Function
    If sel.Type <> ppSelectionShapes And sel.Type <> ppSelectionText Then Exit Function
    If sel.HasChildShapeRange Then
        Set SelectedShapes = sel.ChildShapeRange
    Else
        Set SelectedShapes = sel.ShapeRange
    End If
End Function

' 放進指定範圍。比例幾乎相同就完全對齊，不同則等比例縮放並置中，圖片不變形
' 傳回 True 代表比例不同，範圍內會留一點空白
Public Function FitInBox(ByVal shp As Shape, ByVal boxL As Single, ByVal boxT As Single, _
                         ByVal boxW As Single, ByVal boxH As Single) As Boolean
    Dim ratio As Double, newW As Single, newH As Single, oldLock As Long

    ratio = (shp.Width / shp.Height) / (boxW / boxH)
    newW = boxW: newH = boxH
    If Abs(ratio - 1) > 0.01 Then
        FitInBox = True
        If ratio > 1 Then newH = boxH / ratio Else newW = boxW * ratio
    End If

    oldLock = shp.LockAspectRatio
    shp.LockAspectRatio = msoFalse
    shp.Width = newW
    shp.Height = newH
    shp.Left = boxL + (boxW - newW) / 2
    shp.Top = boxT + (boxH - newH) / 2
    shp.LockAspectRatio = oldLock
End Function

' 找出讓圖片最大的欄數
Public Function BestColumns(ByVal n As Long, ByVal ratio As Double, ByVal areaW As Single, _
                            ByVal areaH As Single, ByVal gap As Single) As Long
    Dim c As Long, r As Long, w As Double, h As Double, best As Double
    For c = 1 To n
        r = (n + c - 1) \ c
        w = (areaW - (c - 1) * gap) / c
        h = (areaH - (r - 1) * gap) / r
        If w > 0 And h > 0 Then
            If w / ratio > h Then w = h * ratio
            If w > best + 0.01 Then best = w: BestColumns = c
        End If
    Next
    If BestColumns = 0 Then BestColumns = 1
End Function

' 空白版面配置區會自動吃掉新圖片，插入前先暫時填字佔住，插入後再清掉
Public Function GuardEmptyPlaceholders(ByVal holder As Object) As Collection
    Dim shp As Shape, found As New Collection
    On Error Resume Next
    For Each shp In holder.Shapes
        If shp.Type = TYPE_PLACEHOLDER Then
            If shp.HasTextFrame Then
                If Not shp.TextFrame.HasText Then
                    shp.TextFrame.TextRange.Text = "."
                    found.Add shp
                End If
            End If
        End If
    Next
    Set GuardEmptyPlaceholders = found
End Function

Public Sub ReleasePlaceholders(ByVal guarded As Collection)
    Dim shp As Shape
    On Error Resume Next
    For Each shp In guarded
        shp.TextFrame.TextRange.Text = ""
    Next
End Sub
