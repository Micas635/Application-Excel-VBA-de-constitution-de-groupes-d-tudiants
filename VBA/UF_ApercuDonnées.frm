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
Private m_Init As Boolean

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

    ' La colonne des noms est obligatoire
    If ComboNom.ListIndex < 0 Then
        MsgBox "Veuillez choisir la colonne des noms.", _
               vbExclamation, "Colonne manquante"
        Exit Sub
    End If

    ' Mémoriser le choix (ColPrenom = 0 : pas de colonne prénom)
    ColNom = ComboNom.ListIndex + 1
    ColPrenom = ComboPrenom.ListIndex

    ' Construire la liste des étudiants
    ConstruireListeEtudiants

    ' Passer à la vérification
    Me.Hide
    UF_Vérification.Show vbModeless

End Sub

Private Sub UserForm_Initialize()

    Dim j As Long

    AppliquerTheme Me

    If ListeChargee = False Then
        MsgBox "Aucune liste n'a été importée.", vbExclamation, "Aperçu"
        Unload Me
        Exit Sub
    End If

    m_Init = True   ' évite de redessiner l'aperçu à chaque changement

    ' Listes déroulantes : choix imposé, pas de saisie libre
    ComboNom.Style = 2
    ComboPrenom.Style = 2
    ComboNom.Clear
    ComboPrenom.Clear

    ComboPrenom.AddItem "(aucune)"
    For j = 1 To NbColonnes
        ComboNom.AddItem LibelleColonne(j)
        ComboPrenom.AddItem LibelleColonne(j)
    Next j

    ' Nom = 1re colonne ; prénom = 2e colonne si elle existe
    ComboNom.ListIndex = 0
    If NbColonnes >= 2 Then
        ComboPrenom.ListIndex = 2
    Else
        ComboPrenom.ListIndex = 0
    End If

    m_Init = False
    AfficherApercu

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

' Texte affiché dans les listes : "A - Nom", "B - Prénom"...
Private Function LibelleColonne(ByVal j As Long) As String

    Dim Lettre As String
    Dim Titre As String

    Lettre = Split(Cells(1, j).Address(True, False), "$")(0)
    Titre = TexteApercu(DonneesImportees(1, j))
    If Len(Titre) > 30 Then Titre = Left$(Titre, 30) & "..."

    If Len(Titre) = 0 Then
        LibelleColonne = "Colonne " & Lettre
    Else
        LibelleColonne = Lettre & " - " & Titre
    End If

End Function

' Aperçu des 15 premières lignes selon les colonnes choisies
Private Sub AfficherApercu()

    Dim i As Long
    Dim n As Long
    Dim ColN As Long
    Dim ColP As Long

    ColN = ComboNom.ListIndex + 1     ' numéro de colonne du nom
    ColP = ComboPrenom.ListIndex      ' 0 = aucune colonne prénom
    If ColN < 1 Then Exit Sub

    n = NbLignes
    If n > 15 Then n = 15

    With ListApercu
        .Clear
        If ColP > 0 Then
            .ColumnCount = 2
        Else
            .ColumnCount = 1
        End If
        For i = 1 To n
            .AddItem TexteApercu(DonneesImportees(i, ColN))
            If ColP > 0 Then
                .List(.ListCount - 1, 1) = TexteApercu(DonneesImportees(i, ColP))
            End If
        Next i
    End With

    LabInfo.Caption = "Observations : " & (NbLignes - 1) & vbCrLf & _
                      "Nom : " & ComboNom.Text
    If ColP > 0 Then
        LabInfo.Caption = LabInfo.Caption & vbCrLf & "Prénom : " & ComboPrenom.Text
    Else
        LabInfo.Caption = LabInfo.Caption & vbCrLf & "Prénom : (aucune)"
    End If

End Sub

Private Sub RafraichirChoix()

    If m_Init Then Exit Sub

    ' Le prénom ne peut pas être la même colonne que le nom
    If ComboPrenom.ListIndex > 0 And _
       ComboPrenom.ListIndex = ComboNom.ListIndex + 1 Then
        MsgBox "La colonne du prénom doit être différente de celle du nom.", _
               vbExclamation, "Colonnes identiques"
        m_Init = True
        ComboPrenom.ListIndex = 0
        m_Init = False
    End If

    AfficherApercu

End Sub

Private Sub ComboNom_Change()
    RafraichirChoix
End Sub

Private Sub ComboPrenom_Change()
    RafraichirChoix
End Sub

