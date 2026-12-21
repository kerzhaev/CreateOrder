Option Explicit

Private Sub Worksheet_Activate()
    mdlAttractionJournal.HandleAttractionJournalActivate
End Sub

Private Sub Worksheet_Change(ByVal Target As Range)
    mdlAttractionJournal.HandleAttractionJournalChange Target
End Sub
