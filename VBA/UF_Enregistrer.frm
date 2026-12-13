VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UF_Enregistrer 
   Caption         =   "Enregistrer la session"
   ClientHeight    =   4300
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   6940
   OleObjectBlob   =   "UF_Enregistrer.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UF_Enregistrer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub UserForm_Initialize()
    AppliquerTheme Me
End Sub
Private Sub CmdEnregistrer_Click()

    Dim Chemin As Variant
    Dim NomSession As String
    Dim Description As String

    NomSession = Trim$(TextNomSession.Value)
    Description = Trim$(TextDescription.Value)

    ' Vérifier le nom de la session
    If NomSession = "" Then
        MsgBox "Veuillez saisir le nom de la session.", _
               vbExclamation, "Nom manquant"

        TextNomSession.SetFocus
        Exit Sub
    End If

    ' Choisir l'emplacement du fichier
    Chemin = Application.GetSaveAsFilename( _
        InitialFileName:=NomSession & ".groupe", _
        FileFilter:="Fichier de session (*.groupe),*.groupe", _
        Title:="Enregistrer la session")

    ' Vérifier si l'utilisateur a annulé
    If VarType(Chemin) = vbBoolean Then Exit Sub

    ' Ajouter l'extension si nécessaire
    If LCase$(Right$(CStr(Chemin), 7)) <> ".groupe" Then
        Chemin = CStr(Chemin) & ".groupe"
    End If

    ' Vérifier si le fichier existe déjà
    If Dir(CStr(Chemin)) <> "" Then

        If MsgBox("Un fichier portant ce nom existe déjà." & vbCrLf & _
                  "Voulez-vous le remplacer ?", _
                  vbYesNo + vbQuestion, "Confirmation") = vbNo Then
            Exit Sub
        End If

    End If

    ' Effectuer la sauvegarde
    On Error GoTo GestionErreur

    SauvegarderSession CStr(Chemin), NomSession, Description

    MsgBox "La session a été enregistrée avec succès.", _
           vbInformation, "Sauvegarde terminée"

    ' Revenir au classeur principal
    Unload Me
    Unload UF_Constitution

    Exit Sub

GestionErreur:

    MsgBox "Une erreur est survenue pendant la sauvegarde :" & _
           vbCrLf & Err.Description, _
           vbCritical, "Erreur de sauvegarde"

End Sub


Private Sub CmdAnnuler_Click()

    If MsgBox("Voulez-vous vraiment quitter sans sauvegarder la session ?", _
              vbYesNo + vbQuestion, "Confirmation") = vbNo Then
        Exit Sub
    End If

    ' Revenir au classeur principal sans sauvegarder
    Unload Me
    Unload UF_Constitution
End Sub


Private Sub CmdRetour_Click()
      Me.Hide
      UF_GestionTirage.Show vbModeless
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
