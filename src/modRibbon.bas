Attribute VB_Name = "modRibbon"
Option Explicit

' 功能區與右鍵選單的按鈕。各功能傳回要顯示的訊息，空字串代表不用提示

Private Sub Report(ByVal msg As String)
    If Len(msg) > 0 Then MsgBox msg, vbInformation, "Report Tools"
End Sub

Public Sub OnReplacePicture(ByVal control As IRibbonControl)
    Report ReplaceSelectedPicture()
End Sub

Public Sub OnImportGrid(ByVal control As IRibbonControl)
    Report PickAndImport(False)
End Sub

Public Sub OnImportOnePerSlide(ByVal control As IRibbonControl)
    Report PickAndImport(True)
End Sub

Public Sub OnUnifyPictures(ByVal control As IRibbonControl)
    Report UnifyPictures()
End Sub

Public Sub OnSpreadAcross(ByVal control As IRibbonControl)
    Report SpreadPictures(False)
End Sub

Public Sub OnSpreadDown(ByVal control As IRibbonControl)
    Report SpreadPictures(True)
End Sub

Public Sub OnCopyPlacement(ByVal control As IRibbonControl)
    Report CopyPlacement()
End Sub

Public Sub OnPastePlacement(ByVal control As IRibbonControl)
    Report PastePlacement()
End Sub

Public Sub OnBlueText(ByVal control As IRibbonControl)
    Report ApplyTextStyle("blue")
End Sub

Public Sub OnRedText(ByVal control As IRibbonControl)
    Report ApplyTextStyle("red")
End Sub

Public Sub OnToggleDim(ByVal control As IRibbonControl)
    Report ToggleDim()
End Sub

Public Sub OnPageNumbers(ByVal control As IRibbonControl)
    Report AutoNumberPages()
End Sub

Public Sub OnUnifyFonts(ByVal control As IRibbonControl)
    Report UnifyFonts()
End Sub

Public Sub OnBatchReplace(ByVal control As IRibbonControl)
    Report PickFolderAndReplace()
End Sub

Public Sub OnRememberFiles(ByVal control As IRibbonControl)
    Report PickAndRemember()
End Sub

Public Sub OnUnifyCrop(ByVal control As IRibbonControl)
    Report UnifyCrop()
End Sub

Public Sub OnCheckDeck(ByVal control As IRibbonControl)
    Report CheckDeck()
End Sub

Public Sub OnBlueFrame(ByVal control As IRibbonControl)
    Report ApplyFrame("blue")
End Sub

Public Sub OnBlackFrame(ByVal control As IRibbonControl)
    Report ApplyFrame("black")
End Sub

Public Sub OnRedFrame(ByVal control As IRibbonControl)
    Report ApplyFrame("red")
End Sub
