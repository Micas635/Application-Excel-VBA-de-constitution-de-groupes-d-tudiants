VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UF_Consultation 
   Caption         =   "Consultation"
   ClientHeight    =   4360
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   5660
   OleObjectBlob   =   "UF_Consultation.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UF_Consultation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub ListConsultation_Click()

End Sub

Private Sub UserForm_Initialize()
    AppliquerTheme Me

    ' Vérifier qu'un tirage a été sélectionné
    If TirageActuel < 1 Then
        MsgBox "Aucun tirage n'a été sélectionné.", _
               vbExclamation, "Consultation"
        Unload Me
        Exit Sub
    End If
    ' Afficher le tirage sélectionné
    AfficherTirageConsultation
End Sub
Private Sub AfficherTirageConsultation()

    Dim DonneesTirage As Object
    Dim GroupesTirage As Variant
    Dim TaillesTirage As Variant

    Dim i As Long
    Dim j As Long

    If HistoriqueTirages Is Nothing Then Exit Sub
    If TirageActuel > HistoriqueTirages.Count Then Exit Sub
    Set DonneesTirage = HistoriqueTirages(TirageActuel)
    GroupesTirage = DonneesTirage("Groupes")
    TaillesTirage = DonneesTirage("Tailles")
    With ListConsultation
        .Clear
        .ColumnCount = 2
        .ColumnWidths = "75 pt;180 pt"
    End With
    RemplirListeTirage ListConsultation, DonneesTirage
End Sub
Private Sub CmdRetour_Click()

    Unload Me

End Sub

'-----------------------------------------
' Fermeture par la croix rouge : confirmation Oui / Non
'-----------------------------------------
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    If CloseMode = vbFormControlMenu Then
        If MsgBox("Voulez-vous vraiment fermer cette fenêtre ?", _
                  vbYesNo + vbQuestion, "Confirmation") = vbNo Then
            Cancel = True
        End If
    End If

End Sub
