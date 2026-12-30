Attribute VB_Name = "modFrame"
Option Explicit

' 圖片外框：固定粗細，藍、黑、紅三色

Private Const FRAME_WEIGHT As Single = 3      ' 點

' 選取的圖片都已經是這個外框時，再按一次會移除
Public Function ApplyFrame(ByVal colorName As String) As String
    Dim picked As ShapeRange, shp As Shape, part As Shape, pics As Object
    Dim key As Variant, color As Long, allSame As Boolean

    Set pics = CreateObject("Scripting.Dictionary")
    Set picked = SelectedShapes()
    If Not picked Is Nothing Then
        For Each shp In picked
            If shp.Type = msoGroup Then
                For Each part In shp.GroupItems
                    If IsPicture(part) Then pics.Add pics.Count, part
                Next
            ElseIf IsPicture(shp) Then
                pics.Add pics.Count, shp
            End If
        Next
    End If
    If pics.Count = 0 Then ApplyFrame = "請先選取要加外框的圖片，可以一次選多張。": Exit Function

    Select Case colorName
        Case "blue": color = RGB(0, 112, 192)
        Case "black": color = RGB(0, 0, 0)
        Case Else: color = RGB(255, 0, 0)
    End Select

    allSame = True
    For Each key In pics.Keys
        If Not HasFrame(pics(key), color) Then allSame = False
    Next

    Application.StartNewUndoEntry
    For Each key In pics.Keys
        With pics(key).Line
            If allSame Then
                .Visible = msoFalse
            Else
                .Visible = msoTrue
                .ForeColor.RGB = color
                .Weight = FRAME_WEIGHT
                .DashStyle = msoLineSolid
                .Transparency = 0
            End If
        End With
    Next
End Function

Private Function HasFrame(ByVal shp As Object, ByVal color As Long) As Boolean
    With shp.Line
        If .Visible Then HasFrame = (.ForeColor.RGB = color And Abs(.Weight - FRAME_WEIGHT) < 0.05)
    End With
End Function

' 取代圖片時沿用舊圖的外框
Public Sub CopyFrame(ByVal source As Shape, ByVal target As Shape)
    On Error Resume Next
    If Not source.Line.Visible Then Exit Sub
    With target.Line
        .Visible = msoTrue
        .ForeColor.RGB = source.Line.ForeColor.RGB
        .Weight = source.Line.Weight
        .DashStyle = source.Line.DashStyle
        .Transparency = source.Line.Transparency
    End With
End Sub
