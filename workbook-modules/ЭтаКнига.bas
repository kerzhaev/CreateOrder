Option Explicit

Private Sub Workbook_Open()
    ' Автоматическая проверка структуры файла при каждом запуске.
    Call mdlDataValidation.SilentCheckStructure

    ' После окончания встроенного trial или истечения кода сразу показываем активацию.
    Call modActivation.EnsureLicenseOnOpen
End Sub

Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
    HidePaymentTypeReferenceIfNeeded Sh
End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    mdlAttractionJournal.HandleAttractionJournalBeforeSave
    HidePaymentTypeReferenceIfNeeded Nothing
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    mdlAttractionJournal.HandleAttractionJournalBeforeClose
    HidePaymentTypeReferenceIfNeeded Nothing
End Sub

Private Sub HidePaymentTypeReferenceIfNeeded(ByVal Sh As Object)
    Dim wsRef As Worksheet

    On Error GoTo SafeExit
    Set wsRef = ThisWorkbook.Worksheets(mdlReferenceData.SHEET_REF_PAYMENT_TYPES)
    If wsRef.Visible <> xlSheetVisible Then Exit Sub
    If Not Sh Is Nothing Then
        If Not (Sh Is wsRef) Then Exit Sub
    End If

    If Application.ActiveSheet Is wsRef Then
        ThisWorkbook.Worksheets(mdlHelper.Ru(1044, 1057, 1054)).Activate
    End If
    wsRef.Visible = xlSheetHidden
    Application.StatusBar = False

SafeExit:
End Sub
