VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmAttractionPeriodsWordWizard 
   Caption         =   "Attraction list"
   ClientHeight    =   9810.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   14160
   OleObjectBlob   =   "frmAttractionPeriodsWordWizard.frx":0000
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "frmAttractionPeriodsWordWizard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mMonitorCenteredOnActivate As Boolean

Private Sub UserForm_Initialize()
    Me.Caption = t("attraction.list.title", "Attraction list")
    lblDescription.Caption = t("attraction.list.description", "Source: DSO. Enter personal numbers separated by commas, then check the preview against the paper journal.")
    lblSelection.Caption = t("attraction.list.selection", "Personal numbers")
    lblReadOnly.Caption = t("attraction.list.read_only", "Preview does not change data. Export is available after validation.")
    btnPreview.Caption = t("attraction.list.preview", "Preview")
    btnExport.Caption = t("attraction.list.export", "Create DOCX")
    btnClose.Caption = t("common.close", "Close")
    lblSummary.Caption = t("attraction.list.not_loaded", "Preview has not been built yet.")
    txtReport.Text = vbNullString
    If Len(Trim$(mdlAttractionPeriodsWordExport.CurrentAttractionMonthSpec)) = 0 Then
        mdlAttractionPeriodsWordExport.CurrentAttractionMonthSpec = Format$(Date, "yyyy-mm")
    End If
    mdlHelper.CenterUserFormOnMonitor Me
End Sub

Private Sub UserForm_Activate()
    If Not mMonitorCenteredOnActivate Then
        mMonitorCenteredOnActivate = True
        mdlHelper.CenterUserFormOnMonitor Me
    End If
End Sub

Private Sub btnPreview_Click()
    On Error GoTo Failed
    txtReport.Text = mdlAttractionPeriodsWordExport.BuildAttractionListPreview( _
        mdlAttractionPeriodsWordExport.CurrentAttractionMonthSpec, Trim$(txtEventIDs.Text))
    If Left$(txtReport.Text, 3) = "OK|" Then
        lblSummary.Caption = t("attraction.list.valid", "Data is ready for DOCX creation.")
    Else
        lblSummary.Caption = t("attraction.list.invalid", "There are errors. Correct the data shown in the report.")
    End If
    Exit Sub
Failed:
    lblSummary.Caption = tf("attraction.list.failed", "Operation failed: {error}", "{error}", Err.Description)
    txtReport.Text = vbNullString
End Sub

Private Sub btnExport_Click()
    Dim outputPath As String
    On Error GoTo Failed
    If Left$(txtReport.Text, 3) <> "OK|" Then
        txtReport.Text = mdlAttractionPeriodsWordExport.BuildAttractionListPreview( _
            mdlAttractionPeriodsWordExport.CurrentAttractionMonthSpec, Trim$(txtEventIDs.Text))
        If Left$(txtReport.Text, 3) <> "OK|" Then
            lblSummary.Caption = t("attraction.list.invalid", "There are errors. Correct the data shown in the report.")
            Exit Sub
        End If
    End If
    outputPath = mdlAttractionPeriodsWordExport.ExportAttractionList( _
        mdlAttractionPeriodsWordExport.CurrentAttractionMonthSpec, Trim$(txtEventIDs.Text))
    lblSummary.Caption = tf("attraction.list.exported", "DOCX created: {path}", "{path}", outputPath)
    txtReport.Text = mdlAttractionPeriodsWordExport.BuildAttractionListPreview( _
        mdlAttractionPeriodsWordExport.CurrentAttractionMonthSpec, Trim$(txtEventIDs.Text))
    Exit Sub
Failed:
    lblSummary.Caption = tf("attraction.list.failed", "Operation failed: {error}", "{error}", Err.Description)
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

