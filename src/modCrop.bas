Attribute VB_Name = "modCrop"
Option Explicit

' 統一裁切：把一張圖的裁切比例套用到其他圖

' 以選取的圖裡第一張有裁切的為準
Public Function UnifyCrop() As String
    Dim picked As ShapeRange, shp As Shape, base As Shape, n As Long
    Set picked = SelectedShapes()
    If Not picked Is Nothing Then
        For Each shp In picked
            If IsPicture(shp) Then
                n = n + 1
                If base Is Nothing Then If IsCropped(shp) Then Set base = shp
            End If
        Next
    End If
    If n < 2 Then UnifyCrop = "請先裁好一張圖，再把它和其他圖一起選取。": Exit Function
    If base Is Nothing Then UnifyCrop = "選取的圖都還沒有裁切，請先裁好其中一張。": Exit Function

    Application.StartNewUndoEntry
    For Each shp In picked
        If IsPicture(shp) And shp.Id <> base.Id Then CopyCrop base, shp
    Next
End Function

Public Function IsCropped(ByVal shp As Shape) As Boolean
    With shp.PictureFormat.Crop
        IsCropped = Abs(.PictureWidth - .ShapeWidth) > 0.5 Or Abs(.PictureHeight - .ShapeHeight) > 0.5
    End With
End Function

' 四邊各裁掉的比例相同；圖片內容的位置和縮放不變
Public Sub CopyCrop(ByVal source As Shape, ByVal target As Shape)
    Dim cutL As Double, cutT As Double, cutR As Double, cutB As Double, oldLock As Long
    Dim picL As Double, picT As Double, picW As Double, picH As Double
    Dim newL As Double, newT As Double, newW As Double, newH As Double

    With source.PictureFormat.Crop
        cutL = ((.PictureWidth - .ShapeWidth) / 2 - .PictureOffsetX) / .PictureWidth
        cutR = ((.PictureWidth - .ShapeWidth) / 2 + .PictureOffsetX) / .PictureWidth
        cutT = ((.PictureHeight - .ShapeHeight) / 2 - .PictureOffsetY) / .PictureHeight
        cutB = ((.PictureHeight - .ShapeHeight) / 2 + .PictureOffsetY) / .PictureHeight
    End With

    oldLock = target.LockAspectRatio
    target.LockAspectRatio = msoFalse
    With target.PictureFormat.Crop
        picW = .PictureWidth: picH = .PictureHeight
        picL = target.Left + target.Width / 2 + .PictureOffsetX - picW / 2
        picT = target.Top + target.Height / 2 + .PictureOffsetY - picH / 2
        newW = picW * (1 - cutL - cutR): newH = picH * (1 - cutT - cutB)
        newL = picL + picW * cutL: newT = picT + picH * cutT
        .ShapeWidth = newW: .ShapeHeight = newH
        .ShapeLeft = newL: .ShapeTop = newT
        .PictureWidth = picW: .PictureHeight = picH
        .PictureOffsetX = picL + picW / 2 - (newL + newW / 2)
        .PictureOffsetY = picT + picH / 2 - (newT + newH / 2)
    End With
    target.LockAspectRatio = oldLock
End Sub
