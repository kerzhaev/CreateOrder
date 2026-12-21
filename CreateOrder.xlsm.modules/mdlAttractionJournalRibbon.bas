Attribute VB_Name = "mdlAttractionJournalRibbon"
Option Explicit

Private Function EnsureAttractionJournalSheetActive() As Boolean
    If mdlAttractionJournal.IsAttractionJournalActive() Then
        EnsureAttractionJournalSheetActive = True
        Exit Function
    End If

    MsgBox t("attraction.ribbon.active_required", "Open the attraction journal sheet in this workbook before using this command."), _
           vbInformation, t("attraction.ribbon.title", "Attraction journal")
End Function

Public Sub OnAttractionJournalAddEmployeesClick(control As IRibbonControl)
    On Error GoTo ErrorHandler
    If Not EnsureAttractionJournalSheetActive() Then Exit Sub
    mdlAttractionJournal.AddAttractionJournalEmployees
    Exit Sub
ErrorHandler:
    MsgBox tf("attraction.ribbon.add_failed", "Error while adding journal employees: {error}", "{error}", Err.Description), _
           vbCritical, t("common.error", "Error")
End Sub

Public Sub OnAttractionJournalPreviewClick(control As IRibbonControl)
    On Error GoTo ErrorHandler
    If Not EnsureAttractionJournalSheetActive() Then Exit Sub
    mdlAttractionJournal.BuildAttractionJournalTransferPreview
    Exit Sub
ErrorHandler:
    MsgBox tf("attraction.ribbon.preview_failed", "Error while checking the journal transfer: {error}", "{error}", Err.Description), _
           vbCritical, t("common.error", "Error")
End Sub

Public Sub OnAttractionJournalConfirmClick(control As IRibbonControl)
    On Error GoTo ErrorHandler
    If Not EnsureAttractionJournalSheetActive() Then Exit Sub
    mdlAttractionJournal.ConfirmAttractionJournalTransfer
    Exit Sub
ErrorHandler:
    MsgBox tf("attraction.ribbon.confirm_failed", "Error while confirming the journal transfer: {error}", "{error}", Err.Description), _
           vbCritical, t("common.error", "Error")
End Sub

Public Sub OnAttractionJournalCancelClick(control As IRibbonControl)
    On Error GoTo ErrorHandler
    If Not EnsureAttractionJournalSheetActive() Then Exit Sub
    mdlAttractionJournal.CancelAttractionJournalTransfer
    Exit Sub
ErrorHandler:
    MsgBox tf("attraction.ribbon.cancel_failed", "Error while cancelling the journal preview: {error}", "{error}", Err.Description), _
           vbCritical, t("common.error", "Error")
End Sub
