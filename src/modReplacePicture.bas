Attribute VB_Name = "modReplacePicture"
Option Explicit

' 用剪貼簿的圖片取代目前選取的圖片（PowerPoint 2016 以上，32／64 位元）

Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function GetClipboardData Lib "user32" (ByVal uFormat As Long) As LongPtr
Private Declare PtrSafe Function IsClipboardFormatAvailable Lib "user32" (ByVal uFormat As Long) As Long
Private Declare PtrSafe Function RegisterClipboardFormatW Lib "user32" (ByVal lpszFormat As LongPtr) As Long
Private Declare PtrSafe Function DragQueryFileW Lib "shell32" (ByVal hDrop As LongPtr, ByVal iFile As Long, ByVal lpszFile As LongPtr, ByVal cch As Long) As Long

Private Const CF_BITMAP As Long = 2
Private Const CF_METAFILEPICT As Long = 3
Private Const CF_DIB As Long = 8
Private Const CF_ENHMETAFILE As Long = 14
Private Const CF_HDROP As Long = 15

' 成功時傳回空字串，否則傳回要給使用者看的訊息
Public Function ReplaceSelectedPicture() As String
    Dim target As Shape, holder As Object, newShape As Shape
    Dim msg As String, filePath As String

    Set target = GetSelectedPicture(msg)
    If target Is Nothing Then ReplaceSelectedPicture = msg: Exit Function

    If Not ClipboardHasPicture(filePath, msg) Then ReplaceSelectedPicture = msg: Exit Function

    Set holder = target.Parent
    Application.StartNewUndoEntry

    Set newShape = InsertFromClipboard(holder, filePath)
    If newShape Is Nothing Then
        ReplaceSelectedPicture = "這張圖片無法貼到 PowerPoint，原圖沒有變動。" & vbCrLf & _
                                 "請重新複製，或改存成 EMF、PNG 再試一次。"
        Exit Function
    End If

    ReplaceSelectedPicture = SwapShapes(holder, target, newShape)
End Function

' ---------- 選取 ----------

Private Function GetSelectedPicture(ByRef msg As String) As Shape
    Dim sel As Selection, shp As Shape

    msg = "請先選取一張要被取代的圖片。"
    If Application.Windows.Count = 0 Then Exit Function

    On Error Resume Next
    Set sel = ActiveWindow.Selection
    On Error GoTo 0
    If sel Is Nothing Then Exit Function
    If sel.Type <> ppSelectionShapes Then Exit Function

    If sel.HasChildShapeRange Then
        msg = "這張圖片在群組裡，請先取消群組再取代。"
        Exit Function
    End If
    If sel.ShapeRange.Count <> 1 Then
        msg = "一次只能取代一張圖片，請只選取一張。"
        Exit Function
    End If

    Set shp = sel.ShapeRange(1)
    If shp.Type = msoGroup Then
        msg = "選取的是群組，請先取消群組，再選取要取代的圖片。"
        Exit Function
    End If
    If Not IsPicture(shp) Then
        msg = "選取的不是圖片，請選取一張圖片。"
        Exit Function
    End If

    msg = ""
    Set GetSelectedPicture = shp
End Function

' ---------- 剪貼簿 ----------

Private Function HasFormat(ByVal formatId As Long) As Boolean
    HasFormat = (IsClipboardFormatAvailable(formatId) <> 0)
End Function

Private Function HasNamedFormat(ByVal formatName As String) As Boolean
    HasNamedFormat = HasFormat(RegisterClipboardFormatW(StrPtr(formatName)))
End Function

' 剪貼簿是圖片檔案時，filePath 會填入檔案路徑
Private Function ClipboardHasPicture(ByRef filePath As String, ByRef msg As String) As Boolean
    Dim fileCount As Long

    filePath = ""
    If HasFormat(CF_HDROP) Then
        filePath = ReadCopiedFile(fileCount)
        If fileCount > 1 Then
            msg = "目前複製了多個檔案，請只複製一張圖片。"
        ElseIf Not IsPictureFile(filePath) Then
            msg = "複製的檔案不是支援的圖片格式。" & vbCrLf & "支援：EMF、WMF、PNG、JPG、BMP、GIF、TIF"
        Else
            ClipboardHasPicture = True
        End If
        Exit Function
    End If

    If HasFormat(CF_ENHMETAFILE) Or HasFormat(CF_METAFILEPICT) Or HasFormat(CF_DIB) Or _
       HasFormat(CF_BITMAP) Or HasNamedFormat("PNG") Then
        ClipboardHasPicture = True
    Else
        msg = "剪貼簿裡沒有圖片，請先複製一張圖片。"
    End If
End Function

Private Function ReadCopiedFile(ByRef fileCount As Long) As String
    Dim hDrop As LongPtr, n As Long, buf As String

    fileCount = 0
    If OpenClipboard(0) = 0 Then Exit Function
    hDrop = GetClipboardData(CF_HDROP)
    If hDrop <> 0 Then
        fileCount = DragQueryFileW(hDrop, -1, 0, 0)
        If fileCount > 0 Then
            n = DragQueryFileW(hDrop, 0, 0, 0)
            buf = String$(n + 1, vbNullChar)
            DragQueryFileW hDrop, 0, StrPtr(buf), n + 1
            ReadCopiedFile = Left$(buf, n)
        End If
    End If
    CloseClipboard
End Function

' ---------- 插入 ----------

Private Function InsertFromClipboard(ByVal holder As Object, ByVal filePath As String) As Shape
    Dim guarded As Collection, result As Shape

    ' 空白版面配置區會自動吃掉貼上的圖片，先暫時填字佔住
    Set guarded = GuardEmptyPlaceholders(holder)

    If Len(filePath) > 0 Then
        On Error Resume Next
        Set result = holder.Shapes.AddPicture(filePath, msoFalse, msoTrue, 0, 0)
        On Error GoTo 0
    Else
        ' 從 Office 複製的先用一般貼上，保留原始圖片；其他依畫質順序嘗試
        If HasNamedFormat("Art::GVML ClipFormat") Then Set result = TryPaste(holder, ppPasteDefault)
        If result Is Nothing And HasFormat(CF_ENHMETAFILE) Then Set result = TryPaste(holder, ppPasteEnhancedMetafile)
        If result Is Nothing And HasNamedFormat("PNG") Then Set result = TryPaste(holder, ppPastePNG)
        If result Is Nothing Then Set result = TryPaste(holder, ppPasteBitmap)
        If result Is Nothing Then Set result = TryPaste(holder, ppPasteDefault)
    End If

    ReleasePlaceholders guarded
    Set InsertFromClipboard = result
End Function

Private Function TryPaste(ByVal holder As Object, ByVal dataType As Long) As Shape
    Dim pasted As ShapeRange

    On Error Resume Next
    If dataType = ppPasteDefault Then
        Set pasted = holder.Shapes.Paste
    Else
        Set pasted = holder.Shapes.PasteSpecial(dataType)
    End If
    On Error GoTo 0
    If pasted Is Nothing Then Exit Function

    If pasted.Count = 1 Then
        If IsPicture(pasted(1)) Then Set TryPaste = pasted(1): Exit Function
    End If
    pasted.Delete
End Function

' ---------- 取代 ----------

' keepCrop：舊圖有裁切時，新圖照同樣比例裁切
Public Function SwapShapes(ByVal holder As Object, ByVal oldShape As Shape, ByVal newShape As Shape, _
                           Optional ByVal keepCrop As Boolean = False) As String
    Dim boxL As Single, boxT As Single, boxW As Single, boxH As Single
    Dim zPos As Long, oldName As String, guard As Long
    Dim effectPos As Collection

    On Error GoTo Failed

    boxL = oldShape.Left: boxT = oldShape.Top
    boxW = oldShape.Width: boxH = oldShape.Height
    zPos = oldShape.ZOrderPosition
    oldName = oldShape.Name

    newShape.Rotation = 0
    If keepCrop Then If IsCropped(oldShape) Then CopyCrop oldShape, newShape
    FitInBox newShape, boxL, boxT, boxW, boxH
    newShape.Rotation = oldShape.Rotation

    CopyFrame oldShape, newShape
    newShape.AlternativeText = oldShape.AlternativeText
    If Len(oldShape.Tags(TAG_FILE)) > 0 Then newShape.Tags.Add TAG_FILE, oldShape.Tags(TAG_FILE)
    CopyClickActions oldShape, newShape
    Set effectPos = CopyAnimation(holder, oldShape, newShape)

    DeleteOldShape holder, oldShape
    On Error Resume Next      ' 舊圖已刪除，以下失敗也不影響結果

    RestoreAnimationOrder holder, newShape, effectPos
    Do While newShape.ZOrderPosition > zPos And guard < 2000
        newShape.ZOrder msoSendBackward
        guard = guard + 1
    Loop
    newShape.Name = oldName
    newShape.Select
    Exit Function

Failed:
    SwapShapes = "取代時發生錯誤，原圖沒有變動。" & vbCrLf & Err.Description
    On Error Resume Next
    newShape.Delete
End Function

Private Sub DeleteOldShape(ByVal holder As Object, ByVal oldShape As Shape)
    Dim shp As Shape, ids As String, i As Long, wasPlaceholder As Boolean

    wasPlaceholder = (oldShape.Type = TYPE_PLACEHOLDER)
    ids = "|"
    For Each shp In holder.Shapes
        ids = ids & shp.Id & "|"
    Next
    oldShape.Delete

    ' 刪掉版面配置區裡的圖片後會冒出空白框，一併移除
    If wasPlaceholder Then
        On Error Resume Next
        For i = holder.Shapes.Count To 1 Step -1
            Set shp = holder.Shapes(i)
            If InStr(ids, "|" & shp.Id & "|") = 0 And shp.Type = TYPE_PLACEHOLDER Then shp.Delete
        Next
    End If
End Sub

Private Sub CopyClickActions(ByVal oldShape As Shape, ByVal newShape As Shape)
    Dim i As Long, act As Long
    On Error Resume Next
    For i = ppMouseClick To ppMouseOver
        act = oldShape.ActionSettings(i).Action
        If act = ppActionHyperlink Then
            newShape.ActionSettings(i).Hyperlink.Address = oldShape.ActionSettings(i).Hyperlink.Address
            newShape.ActionSettings(i).Hyperlink.SubAddress = oldShape.ActionSettings(i).Hyperlink.SubAddress
            newShape.ActionSettings(i).Hyperlink.ScreenTip = oldShape.ActionSettings(i).Hyperlink.ScreenTip
        ElseIf act <> ppActionNone Then
            newShape.ActionSettings(i).Action = act
        End If
    Next
End Sub

' 傳回舊圖各個動畫在播放順序中的位置
Private Function CopyAnimation(ByVal holder As Object, ByVal oldShape As Shape, ByVal newShape As Shape) As Collection
    Dim found As New Collection, i As Long
    On Error Resume Next
    With holder.TimeLine.MainSequence
        For i = 1 To .Count
            If .Item(i).Shape.Id = oldShape.Id Then found.Add i
        Next
    End With
    If found.Count > 0 Then
        oldShape.PickupAnimation
        newShape.ApplyAnimation
    End If
    Set CopyAnimation = found
End Function

Private Sub RestoreAnimationOrder(ByVal holder As Object, ByVal newShape As Shape, ByVal effectPos As Collection)
    Dim seq As Object, total As Long, i As Long
    If effectPos.Count = 0 Then Exit Sub
    Set seq = holder.TimeLine.MainSequence
    total = seq.Count
    ' 新圖的動畫都排在最後，由前往後逐一搬回原位
    For i = 1 To effectPos.Count
        If seq.Item(total - effectPos.Count + i).Shape.Id <> newShape.Id Then Exit Sub
    Next
    For i = 1 To effectPos.Count
        If effectPos(i) < total - effectPos.Count + i Then
            seq.Item(total - effectPos.Count + i).MoveTo effectPos(i)
        End If
    Next
End Sub
