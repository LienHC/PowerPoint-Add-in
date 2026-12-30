Attribute VB_Name = "modCheck"
Option Explicit

' 交件前檢查：只列出問題並跳到第一個有問題的頁面，不修改內容

Private Const OUTSIDE As Single = 5        ' 超出頁面多少才算（點）

Private mDimmed As Long, mEmpty As Long, mOutside As Long

Public Function CheckDeck() As String
    Dim sld As Object, shp As Shape, found As String, report As String, first As Long, n As Long

    If Application.Windows.Count = 0 Then CheckDeck = "請先開啟簡報。": Exit Function
    For Each sld In ActivePresentation.Slides
        mDimmed = 0: mEmpty = 0: mOutside = 0
        For Each shp In sld.Shapes
            If shp.Visible Then CheckShape shp
        Next
        found = ""
        If mDimmed > 0 Then found = found & "、" & mDimmed & " 張圖還暗著"
        If mEmpty > 0 Then found = found & "、" & mEmpty & " 個空白文字框"
        If mOutside > 0 Then found = found & "、" & mOutside & " 個物件超出頁面"
        If sld.SlideShowTransition.Hidden Then found = found & "、隱藏的投影片"
        If sld.Comments.Count > 0 Then found = found & "、" & sld.Comments.Count & " 則註解"
        If Len(found) > 0 Then
            n = n + 1
            If first = 0 Then first = sld.SlideIndex
            report = report & vbCrLf & "第 " & sld.SlideIndex & " 頁：" & Mid(found, 2)
        End If
    Next

    If n = 0 Then
        CheckDeck = "檢查完成，沒有發現問題。" & vbCrLf & "檢查項目：暗著的圖、空白文字框、超出頁面的物件、隱藏的投影片、註解。"
        Exit Function
    End If
    CheckDeck = "有 " & n & " 頁需要看一下：" & FirstLines(report)
    On Error Resume Next
    ActiveWindow.View.GotoSlide first
End Function

Private Sub CheckShape(ByVal shp As Shape)
    Dim part As Shape
    With ActivePresentation.PageSetup
        If shp.Left < -OUTSIDE Or shp.Top < -OUTSIDE Or shp.Left + shp.Width > .SlideWidth + OUTSIDE _
           Or shp.Top + shp.Height > .SlideHeight + OUTSIDE Then mOutside = mOutside + 1
    End With
    If shp.Type = msoGroup Then
        For Each part In shp.GroupItems
            If Len(part.Tags(TAG_BRIGHTNESS)) > 0 Then mDimmed = mDimmed + 1
        Next
    ElseIf Len(shp.Tags(TAG_BRIGHTNESS)) > 0 Then
        mDimmed = mDimmed + 1
    ElseIf (shp.Type = msoTextBox Or shp.Type = TYPE_PLACEHOLDER) And Not IsPicture(shp) Then
        If shp.HasTextFrame Then
            If Not shp.TextFrame.HasText Then mEmpty = mEmpty + 1
        End If
    End If
End Sub
