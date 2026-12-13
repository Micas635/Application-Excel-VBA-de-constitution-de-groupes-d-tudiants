VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UF_Tirage 
   Caption         =   "Tirage"
   ClientHeight    =   5150
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   7430
   OleObjectBlob   =   "UF_Tirage.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UF_Tirage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub LabResume_Click()

End Sub

Private Sub UserForm_Initialize()
    AppliquerTheme Me
    ' Initialiser l'historique si nécessaire
    If HistoriqueTirages Is Nothing Then
        Set HistoriqueTirages = New Collection
    End If
    ' Enregistrer le premier tirage
    If HistoriqueTirages.Count = 0 Then
        If NbGroupesCrees = 0 Then
            MsgBox "Aucun tirage disponible.", _
                   vbExclamation, "Tirage"
            Unload Me
            Exit Sub
        End If
        AjouterTirageHistorique
    End If
    ' Afficher le dernier tirage
    AfficherTirageHistorique HistoriqueTirages.Count
End Sub

Private Sub CmdNouveauTirage_Click()
    If NbEtudiants = 0 Or NbGroupesCrees = 0 Then
        MsgBox "Impossible de réaliser un nouveau tirage.", _
               vbExclamation, "Tirage"
        Exit Sub
    End If
    ' Effectuer un nouveau tirage
    EffectuerTirage
    ' Conserver ses résultats
    AjouterTirageHistorique
    ' Afficher le nouveau résultat
    AfficherTirageHistorique HistoriqueTirages.Count
    MsgBox "Le nouveau tirage a été effectué et enregistré.", _
           vbInformation, "Nouveau tirage"
End Sub


Private Sub CmdVoirAutresTirages_Click()

    'Vérifier si l'historique existe
    If HistoriqueTirages Is Nothing Then
        MsgBox "Aucun tirage n'est disponible dans l'historique.", _
               vbInformation, "Historique des tirages"
        Exit Sub
    End If

    'Vérifier si l'historique contient des tirages
    If HistoriqueTirages.Count = 0 Then
        MsgBox "Aucun tirage n'est disponible dans l'historique.", _
               vbInformation, "Historique des tirages"
        Exit Sub
    End If

    'Ouvrir directement la gestion des tirages
    Me.Hide
    UF_GestionTirage.Show vbModeless

End Sub

Private Sub CmdAnnuler_Click()
    Me.Hide
    UF_ApercuDonnées.Show vbModeless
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
