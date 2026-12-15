VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UF_Constitution 
   Caption         =   "Constitution des groupes"
   ClientHeight    =   5590
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   8580.001
   OleObjectBlob   =   "UF_Constitution.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UF_Constitution"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private m_Maj As Boolean   ' évite les boucles entre toupie et zone de texte

Private Sub UserForm_Initialize()
    AppliquerTheme Me
    PreparerBornes
End Sub

Private Sub UserForm_Activate()
    PreparerBornes
End Sub

' 0 = zone vide ; maximum = effectif total
Private Sub PreparerBornes()

    Dim Mx As Long

    Mx = NbEtudiants
    If Mx < 1 Then Mx = 1
    If Mx > 32767 Then Mx = 32767

    m_Maj = True
    SpinMembre.Min = 0
    SpinMembre.Max = Mx
    SpinGroupe.Min = 0
    SpinGroupe.Max = Mx
    m_Maj = False

End Sub

' Convertit le texte saisi en entier compris entre 0 et Mx
Private Function EntierBorne(ByVal Texte As String, ByVal Mx As Long) As Long

    Dim V As Double

    V = Val(Texte)
    If V < 0 Then V = 0
    If V > Mx Then V = Mx
    EntierBorne = CLng(V)

End Function

'--- Toupie "membres par groupe" ---
Private Sub SpinMembre_Change()

    If m_Maj Then Exit Sub
    m_Maj = True

    If SpinMembre.Value > 0 Then
        TextNbMembre.Value = CStr(SpinMembre.Value)
        ' un seul mode à la fois : on vide l'autre
        SpinGroupe.Value = 0
        TextNbGroupe.Value = ""
    Else
        TextNbMembre.Value = ""
    End If

    m_Maj = False

End Sub

'--- Toupie "nombre de groupes" ---
Private Sub SpinGroupe_Change()

    If m_Maj Then Exit Sub
    m_Maj = True

    If SpinGroupe.Value > 0 Then
        TextNbGroupe.Value = CStr(SpinGroupe.Value)
        SpinMembre.Value = 0
        TextNbMembre.Value = ""
    Else
        TextNbGroupe.Value = ""
    End If

    m_Maj = False

End Sub

'--- Saisie au clavier : la toupie suit, l'autre mode est vidé ---
Private Sub TextNbMembre_Change()

    If m_Maj Then Exit Sub
    m_Maj = True

    If Len(Trim$(TextNbMembre.Value)) > 0 Then
        SpinMembre.Value = EntierBorne(TextNbMembre.Value, SpinMembre.Max)
        SpinGroupe.Value = 0
        TextNbGroupe.Value = ""
    Else
        SpinMembre.Value = 0
    End If

    m_Maj = False

End Sub

Private Sub TextNbGroupe_Change()

    If m_Maj Then Exit Sub
    m_Maj = True

    If Len(Trim$(TextNbGroupe.Value)) > 0 Then
        SpinGroupe.Value = EntierBorne(TextNbGroupe.Value, SpinGroupe.Max)
        SpinMembre.Value = 0
        TextNbMembre.Value = ""
    Else
        SpinGroupe.Value = 0
    End If

    m_Maj = False

End Sub
Private Sub CmdAnnuler_Click()
    Unload Me
    UF_ApercuDonnées.Show
End Sub

Private Sub OptGroupe_Click()

End Sub

Private Sub TextNbGroupe_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
     Select Case KeyAscii
     Case 48, 49, 50, 51, 52, 53, 54, 55, 56, 57, 8, 46
        ' autoriser la saisie
     Case Else
       KeyAscii = 0
    End Select
End Sub


Private Sub TextNbMembre_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
   Select Case KeyAscii
     Case 48, 49, 50, 51, 52, 53, 54, 55, 56, 57, 8, 46
        ' autoriser la saisie
     Case Else
       KeyAscii = 0
    End Select
End Sub
Private Sub CmdValider_Click()

    ' Vérifier que les deux champs ne sont pas remplis simultanément
    If Trim(TextNbMembre.Value) <> "" And Trim(TextNbGroupe.Value) <> "" Then
        MsgBox "Veuillez choisir un seul mode de constitution des groupes.", vbExclamation, "Choix du mode"
        Exit Sub
    End If

    ' Vérifier qu'un mode a été choisi
    If Trim(TextNbMembre.Value) = "" And Trim(TextNbGroupe.Value) = "" Then
        MsgBox "Veuillez renseigner le nombre de membres par groupe ou le nombre de groupes.", vbExclamation, "Champ obligatoire"
        Exit Sub
    End If
    ' Vérifier le nombre de membres par groupe
If Trim(TextNbMembre.Value) <> "" Then
    If CLng(TextNbMembre.Value) > NbEtudiants Then
        MsgBox "Le nombre de membres par groupe ne peut pas dépasser l'effectif total.", _
               vbExclamation, "Valeur invalide"
        TextNbMembre.SetFocus
        Exit Sub
    End If
End If

' Vérifier le nombre de groupes
If Trim(TextNbGroupe.Value) <> "" Then
    If CLng(TextNbGroupe.Value) > NbEtudiants Then
        MsgBox "Le nombre de groupes ne peut pas dépasser le nombre d'étudiants.", _
               vbExclamation, "Valeur invalide"
        TextNbGroupe.SetFocus
        Exit Sub
    End If
End If
    ' Enregistrer le mode choisi
If Trim(TextNbMembre.Value) <> "" Then
    ModeConstitution = "MEMBRES"
    ValeurConstitution = CLng(TextNbMembre.Value)
Else
    ModeConstitution = "GROUPES"
    ValeurConstitution = CLng(TextNbGroupe.Value)
End If
 ' Traiter le mode par nombre de membres
If ModeConstitution = "MEMBRES" Then
    ' Calculer le quotient et le reste
    CalculerGroupesParMembre

    If ChoixRepartition = "AVEC_RESTE" Then
        Dim Reponse As VbMsgBoxResult
        Reponse = MsgBox( _
            "La répartition ne tombe pas juste." & vbCrLf & vbCrLf & _
            "OUI : créer un groupe supplémentaire avec les étudiants restants." & vbCrLf & _
            "NON : répartir les étudiants restants entre les groupes existants.", _
            vbYesNoCancel + vbQuestion, _
            "Choix de la répartition")

        If Reponse = vbCancel Then Exit Sub
        If Reponse = vbYes Then
            RepartirAvecReste "SUPPLEMENTAIRE"
        Else
            RepartirAvecReste "EQUILIBREE"
        End If
    End If
    Else
    CalculerGroupesParNombre
End If
' Afficher le récapitulatif de la répartition
MsgBox ConstruireRecapitulatif(), vbInformation, "Récapitulatif"
MsgBox "Parametres enregistrés avec succes.", vbInformation, "Constitution des groupes"
EffectuerTirage
UF_Tirage.Show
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
