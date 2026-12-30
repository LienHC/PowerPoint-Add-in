Attribute VB_Name = "modTextStyle"
Option Explicit

' 藍底白字、紅底白字：文字水平垂直置中，上下留白相同

Private Const MARGIN_V As Single = 3.6     ' 上、下留白（點）
Private Const MARGIN_H As Single = 7.2     ' 左、右留白（點）

Public Function ApplyTextStyle(ByVal styleName As String) As String
    Dim shapes As ShapeRange, shp As Shape, fillColor As Long, done As Long

    If styleName = "red" Then
        fillColor = RGB(255, 0, 0)         ' Office 標準色「紅色」
    Else
        fillColor = RGB(0, 32, 96)         ' Office 標準色「深藍」
    End If

    Set shapes = SelectedShapes()
    If Not shapes Is Nothing Then
        Application.StartNewUndoEntry
        For Each shp In shapes
            done = done + StyleOne(shp, fillColor)
        Next
    End If
    If done = 0 Then ApplyTextStyle = "請先選取要套用的文字框、圖形或表格儲存格。"
End Function

Private Function StyleOne(ByVal shp As Shape, ByVal fillColor As Long) As Long
    Dim item As Shape, r As Long, c As Long

    If shp.Type = msoGroup Then
        For Each item In shp.GroupItems
            StyleOne = StyleOne + StyleOne(item, fillColor)
        Next
    ElseIf shp.HasTable Then
        For r = 1 To shp.Table.Rows.Count
            For c = 1 To shp.Table.Columns.Count
                If shp.Table.Cell(r, c).Selected Then
                    StyleText shp.Table.Cell(r, c).Shape, fillColor
                    StyleOne = StyleOne + 1
                End If
            Next
        Next
    ElseIf shp.Connector Then
        Exit Function
    ElseIf shp.HasTextFrame Then
        StyleText shp, fillColor
        StyleOne = 1
    End If
End Function

Private Sub StyleText(ByVal shp As Shape, ByVal fillColor As Long)
    shp.Fill.Visible = msoTrue
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = fillColor
    shp.Fill.Transparency = 0
    With shp.TextFrame
        .MarginTop = MARGIN_V
        .MarginBottom = MARGIN_V
        .MarginLeft = MARGIN_H
        .MarginRight = MARGIN_H
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.Font.Color.RGB = RGB(255, 255, 255)
        With .TextRange.ParagraphFormat
            .Alignment = ppAlignCenter
            .SpaceBefore = 0               ' 段落間距會讓上下看起來不等寬
            .SpaceAfter = 0
        End With
    End With
End Sub
