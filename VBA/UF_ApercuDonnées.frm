VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UF_ApercuDonnées 
   Caption         =   "Apercu des données"
   ClientHeight    =   5040
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   8670.001
   OleObjectBlob   =   "UF_ApercuDonnées.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UF_ApercuDonnées"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CmdAnnuler_Click()

    If MsgBox("Voulez-vous vraiment annuler l'importation ?", _
              vbYesNo + vbQuestion, "Confirmation") = vbNo Then
        Exit Sub
    End If

    Me.Hide
   UF_Importation.Show vbModeless
    
End Sub
Private Sub CmdContinuer_Click()

    ' Vérifier qu'une liste a bien été importée
    If ListeChargee = False Then
        MsgBox "Aucune liste d'étudiants n'a été importée.", _
               vbExclamation, "Liste manquante"
        Exit Sub
    End If

    ' Vérifier que la liste contient des étudiants
    If NbLignes <= 1 Then
        MsgBox "La liste ne contient aucun étudiant.", _
               vbExclamation, "Liste vide"
        Exit Sub
    End If

    ' Vérifier la présence des deux colonnes obligatoires
    If NbColonnes < 2 Then
        MsgBox "La liste doit contenir au moins deux colonnes :" & _
               vbCrLf & "Colonne A : Nom" & _
               vbCrLf & "Colonne B : Prénom", _
               vbExclamation, "Structure invalide"
        Exit Sub
    End If

    ' Construire la liste des étudiants
    ConstruireListeEtudiants

    ' Passer à la vérification
    Me.Hide
    UF_Vérification.Show vbModeless

End Sub



Private Sub UserForm_Initialize()
    AppliquerTheme Me

    Dim i As Long
    Dim j As Long
    Dim NbColAff As Long

    If ListeChargee = False Then
        MsgBox "Aucune liste n'a été importée.", vbExclamation, "Aperçu"
        Unload Me
        Exit Sub
    End If

    ' Vérifier la présence des deux colonnes obligatoires
    If NbColonnes < 2 Then
        MsgBox "Le fichier doit contenir au moins deux colonnes : Nom et Prénom.", _
               vbExclamation, "Format incorrect"
        Unload Me
        Exit Sub
    End If

    ' Préparer la ListBox
    ' Une ListBox accepte au maximum 10 colonnes
    NbColAff = NbColonnes
    If NbColAff > 10 Then NbColAff = 10

    With ListApercu
        .Clear
        .ColumnCount = NbColAff
    End With

    ' Afficher l'en-tete et les cinq premieres observations
    For i = 1 To Application.Min(NbLignes, 15)

        ListApercu.AddItem TexteApercu(DonneesImportees(i, 1))

        For j = 2 To NbColAff
            ListApercu.List(ListApercu.ListCount - 1, j - 1) = _
                TexteApercu(DonneesImportees(i, j))
        Next j

    Next i

    ' Afficher les informations générales
    LabInfo.Caption = "Observations : " & (NbLignes - 1) & _
                      " | Colonnes : " & NbColonnes & vbCrLf & _
                      "Colonne A : Nom | Colonne B : Prénom"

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

'-----------------------------------------
' Convertit une valeur importee en texte affichable
' (evite l'erreur "Valeur de la propriete invalide" avec Null, erreurs Excel, etc.)
'-----------------------------------------
Private Function TexteApercu(ByVal V As Variant) As String

    On Error Resume Next
    If IsError(V) Then Exit Function
    If IsNull(V) Then Exit Function
    If IsEmpty(V) Then Exit Function
    TexteApercu = CStr(V)

End Function
