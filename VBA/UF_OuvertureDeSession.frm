VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UF_OuvertureDeSession 
   Caption         =   "Ouvrir une session"
   ClientHeight    =   3250
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   6660
   OleObjectBlob   =   "UF_OuvertureDeSession.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UF_OuvertureDeSession"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub UserForm_Initialize()
    AppliquerTheme Me
End Sub

Private Sub CmdParcourir_Click()

    Dim Dialogue As FileDialog

    Set Dialogue = Application.FileDialog(msoFileDialogFilePicker)

    With Dialogue
        .Title = "Sélectionner une session"
        .AllowMultiSelect = False

        .Filters.Clear
        .Filters.Add "Fichiers de session groupe", "*.groupe"

        If .Show = -1 Then
            TextCheminAcces.Value = .SelectedItems(1)
        End If
    End With

    Set Dialogue = Nothing

End Sub

Private Sub CmdOuvrir_Click()

    If Trim$(TextCheminAcces.Value) = "" Then

        MsgBox "Veuillez sélectionner un fichier de session.", _
               vbExclamation, "Ouverture de session"

        Exit Sub

    End If

    If Dir(TextCheminAcces.Value) = "" Then

        MsgBox "Le fichier sélectionné est introuvable.", _
               vbCritical, "Fichier introuvable"

        Exit Sub

    End If

    On Error GoTo GestionErreur
         ReinitialiserSession Me.Name
    ' Charger toutes les données de la session
    ChargerSession CStr(TextCheminAcces.Value)

    MsgBox "La session '" & NomSessionOuverte & _
           "' a été ouverte avec succès.", _
           vbInformation, "Ouverture terminée"

    ' Fermer les interfaces précédentes
    Unload Me
    Unload UF_Acceuil

    ' Afficher la gestion des tirages
    UF_GestionTirage.Show vbModeless

    Exit Sub

GestionErreur:

    MsgBox "Impossible d'ouvrir cette session :" & _
           vbCrLf & Err.Description, _
           vbCritical, "Erreur d'ouverture"

End Sub

Private Sub CmdAnnuler_Click()

    Unload Me
    UF_Acceuil.Show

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
