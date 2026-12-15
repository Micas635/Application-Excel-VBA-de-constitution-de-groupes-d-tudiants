VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UF_Vérification 
   Caption         =   "Vérification des données"
   ClientHeight    =   5380
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   8260.001
   OleObjectBlob   =   "UF_Vérification.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UF_Vérification"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub LabInfo_Click()

End Sub
Private Sub CmdContinuerCorriger_Click()

    If NbAnomalies > 0 Then
        UF_Correction.Show
    Else
        Me.Hide
        UF_Constitution.Show vbModeless
    End If

End Sub
 Private Sub UserForm_Initialize()
    AppliquerTheme Me
    ' Afficher les statistiques
    LabRapport.Caption = "Doublons supprimés : " & NbDoublons & vbCrLf & _
                         "Lignes vides : " & NbLignesVides & vbCrLf & _
                         "Noms manquants : " & NbNomsManquants
    If AvecColonnePrenom Then
        LabRapport.Caption = LabRapport.Caption & vbCrLf & _
                             "Prénoms manquants : " & NbPrenomsManquants
    End If

    ' Adapter les messages selon le résultat
    If NbAnomalies > 0 Then
        LabInfo.Caption = "Votre liste présente des anomalies."
        LabConfirmation.Caption = "Veuillez corriger les anomalies avant de continuer."
        CmdContinuerCorriger.Caption = "Corriger"
                HabillerBouton CmdContinuerCorriger
    Else
        LabInfo.Caption = "Aucune anomalie détectée."
        LabConfirmation.Caption = "Votre liste est conforme et prête pour la création des groupes."
        CmdContinuerCorriger.Caption = "Continuer"
                HabillerBouton CmdContinuerCorriger
        
    End If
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
