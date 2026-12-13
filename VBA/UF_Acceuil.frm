VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UF_Acceuil 
   Caption         =   "Acceuil"
   ClientHeight    =   6790
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   9550.001
   OleObjectBlob   =   "UF_Acceuil.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UF_Acceuil"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub UserForm_Initialize()
    AppliquerTheme Me
End Sub

Private Sub CmdNouvelleSession_Click()

    'Initialisation d'une nouvelle session
    Me.Hide
    UF_Importation.Show vbModeless

End Sub

Private Sub CmdOuvrirUneSession_Click()
    Unload Me
    UF_OuvertureDeSession.Show vbModeless
End Sub

Private Sub CmdQuitter_Click()

    Dim Reponse As VbMsgBoxResult

    Reponse = MsgBox( _
        "Voulez-vous vraiment quitter l'application ?", _
        vbYesNo + vbQuestion, _
        "Quitter")

    If Reponse = vbNo Then Exit Sub

    ' Fermer le formulaire de gestion des tirages
    Unload Me
    Unload UF_Constitution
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
