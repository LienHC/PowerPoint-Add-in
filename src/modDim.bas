Attribute VB_Name = "modDim"
Option Explicit

' 調暗圖片：把還沒更新的舊圖變暗，換上的新圖是正常亮度，還暗著的就是沒換到的
' 再按一次恢復原本亮度（原值記在圖片的標籤裡，存檔後重開也能恢復）

Private Const TAG_NAME As String = "REPORTTOOLS_BRIGHTNESS"
Private Const DIM_LEVEL As Single = 0.25   ' 0 全黑，0.5 原圖

Public Function ToggleDim() As String
    Dim pics As Collection, shp As Shape, restoring As Boolean

    Set pics = TargetPictures()
    If pics.Count = 0 Then ToggleDim = "這裡沒有可以調暗的圖片。": Exit Function

    For Each shp In pics
        If Len(shp.Tags(TAG_NAME)) > 0 Then restoring = True
    Next

    Application.StartNewUndoEntry
    For Each shp In pics
        If restoring Then
            If Len(shp.Tags(TAG_NAME)) > 0 Then
                shp.PictureFormat.Brightness = Val(shp.Tags(TAG_NAME))
                shp.Tags.Delete TAG_NAME
            End If
        Else
            shp.Tags.Add TAG_NAME, Trim$(Str$(shp.PictureFormat.Brightness))
            shp.PictureFormat.Brightness = DIM_LEVEL
        End If
    Next
End Function

' 有選取就用選取的圖片，沒選就用整頁的圖片（包含群組裡的）
Private Function TargetPictures() As Collection
    Dim found As New Collection, shapes As ShapeRange, shp As Shape, sld As Object

    Set shapes = SelectedShapes()
    If Not shapes Is Nothing Then
        For Each shp In shapes
            Collect shp, found
        Next
    Else
        On Error Resume Next
        Set sld = ActiveWindow.View.Slide
        On Error GoTo 0
        If Not sld Is Nothing Then
            For Each shp In sld.Shapes
                Collect shp, found
            Next
        End If
    End If
    Set TargetPictures = found
End Function

Private Sub Collect(ByVal shp As Shape, ByVal found As Collection)
    Dim item As Shape
    If shp.Type = msoGroup Then
        For Each item In shp.GroupItems
            If IsPicture(item) Then found.Add item
        Next
    ElseIf IsPicture(shp) Then
        found.Add shp
    End If
End Sub
