Attribute VB_Name = "modBatchReplace"
Option Explicit

' 整份批次換圖：依檔名把整份簡報的圖換成資料夾裡的新版
' 檔名記在圖片標籤；沒有標籤時，替代文字如果是圖片檔名也可以用

Public Function PickFolderAndReplace() As String
    Dim dlg As Object
    If Application.Windows.Count = 0 Then PickFolderAndReplace = "請先開啟簡報。": Exit Function
    Set dlg = Application.FileDialog(4)       ' msoFileDialogFolderPicker
    dlg.Title = "選取放新圖片的資料夾"
    If dlg.Show = 0 Then Exit Function
    PickFolderAndReplace = ReplaceFromFolder(dlg.SelectedItems(1))
End Function

' 只比對檔名，不管副檔名，所以 圖1.png 可以換成 圖1.emf；同名時優先用副檔名相同的
Public Function ReplaceFromFolder(ByVal folder As String) As String
    Dim fso As Object, f As Object, exact As Object, byBase As Object, base As String
    Dim sld As Object, shp As Shape, part As Shape, targets As New Collection
    Dim fileName As String, filePath As String, newShape As Shape
    Dim done As Long, unknown As Long, inGroup As Long, missing As String, failed As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set exact = CreateObject("Scripting.Dictionary")
    Set byBase = CreateObject("Scripting.Dictionary")
    For Each f In fso.GetFolder(folder).Files
        If IsPictureFile(f.Name) Then
            exact(LCase(f.Name)) = f.Path
            base = LCase(fso.GetBaseName(f.Name))
            If Not byBase.Exists(base) Or LCase(fso.GetExtensionName(f.Name)) = "emf" Then byBase(base) = f.Path
        End If
    Next
    If exact.Count = 0 Then ReplaceFromFolder = "這個資料夾裡沒有圖片檔。": Exit Function

    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            If shp.Type = msoGroup Then
                For Each part In shp.GroupItems
                    If IsPicture(part) Then inGroup = inGroup + 1
                Next
            ElseIf IsPicture(shp) Then
                targets.Add shp
            End If
        Next
    Next

    Application.StartNewUndoEntry
    For Each shp In targets
        fileName = SourceFileName(shp)
        If Len(fileName) = 0 Then
            unknown = unknown + 1
        Else
            filePath = ""
            If exact.Exists(LCase(fileName)) Then
                filePath = exact(LCase(fileName))
            ElseIf byBase.Exists(LCase(fso.GetBaseName(fileName))) Then
                filePath = byBase(LCase(fso.GetBaseName(fileName)))
            End If
            If Len(filePath) = 0 Then
                missing = missing & vbCrLf & "第 " & shp.Parent.SlideIndex & " 頁　" & fileName
            Else
                Set newShape = AddPictureFile(shp.Parent, filePath)
                If newShape Is Nothing Then
                    failed = failed & vbCrLf & "第 " & shp.Parent.SlideIndex & " 頁　" & fileName
                ElseIf Len(SwapShapes(shp.Parent, shp, newShape, True)) > 0 Then
                    failed = failed & vbCrLf & "第 " & shp.Parent.SlideIndex & " 頁　" & fileName
                Else
                    done = done + 1
                End If
            End If
        End If
    Next

    ReplaceFromFolder = "已換好 " & done & " 張圖片。"
    If unknown > 0 Then ReplaceFromFolder = ReplaceFromFolder & vbCrLf & unknown & " 張沒有檔名紀錄，沒有換。可以先用「記住圖片檔名」對應。"
    If inGroup > 0 Then ReplaceFromFolder = ReplaceFromFolder & vbCrLf & inGroup & " 張在群組裡，沒有換，請先取消群組。"
    If Len(missing) > 0 Then ReplaceFromFolder = ReplaceFromFolder & vbCrLf & vbCrLf & "資料夾裡找不到同名的新圖：" & FirstLines(missing)
    If Len(failed) > 0 Then ReplaceFromFolder = ReplaceFromFolder & vbCrLf & vbCrLf & "檔案無法匯入，原圖沒有變動：" & FirstLines(failed)
End Function

Public Function PickAndRemember() As String
    Dim files As String
    If Application.Windows.Count = 0 Then PickAndRemember = "請先開啟簡報。": Exit Function
    files = PickPictureFiles("選取這些圖片原本的檔案（張數要相同）")
    If Len(files) > 0 Then PickAndRemember = RememberFiles(files)
End Function

' 給不是用本工具匯入的舊圖：依左到右、上到下的順序，對應到依檔名排序的檔案。只記檔名，不換圖
Public Function RememberFiles(ByVal fileList As String) As String
    Dim files() As String, pics() As Shape, rowOf() As Long, colOf() As Long, rows As Long, cols As Long
    Dim picked As Object, shp As Shape, n As Long, i As Long

    files = Split(fileList, "|")
    SortNaturally files
    Set picked = SelectedShapes()
    On Error Resume Next
    If picked Is Nothing Then Set picked = ActiveWindow.View.Slide.Shapes
    On Error GoTo 0
    If Not picked Is Nothing Then
        If picked.Count > 0 Then ReDim pics(1 To picked.Count)
        For Each shp In picked
            If IsPicture(shp) Then n = n + 1: Set pics(n) = shp
        Next
    End If
    If n = 0 Then RememberFiles = "請先選取圖片，或切到有圖片的頁面。": Exit Function
    If n <> UBound(files) + 1 Then
        RememberFiles = "這裡有 " & n & " 張圖片，但選了 " & (UBound(files) + 1) & " 個檔案。張數相同才能對應。": Exit Function
    End If
    ReDim Preserve pics(1 To n)
    GroupIntoRows pics, rowOf, colOf, rows, cols

    Application.StartNewUndoEntry
    For i = 1 To n
        fileList = Mid(files(i - 1), InStrRev(files(i - 1), "\") + 1)
        pics(i).Tags.Add TAG_FILE, fileList
        RememberFiles = RememberFiles & vbCrLf & i & ". " & fileList
    Next
    RememberFiles = "已記住檔名，順序是由左到右、由上到下：" & FirstLines(RememberFiles)
End Function

Private Function SourceFileName(ByVal shp As Shape) As String
    SourceFileName = shp.Tags(TAG_FILE)
    If Len(SourceFileName) > 0 Then Exit Function
    If IsPictureFile(shp.AlternativeText) Then
        SourceFileName = Mid(shp.AlternativeText, InStrRev(shp.AlternativeText, "\") + 1)
    End If
End Function
