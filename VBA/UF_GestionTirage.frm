VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UF_GestionTirage 
   Caption         =   "Gestion des tirages"
   ClientHeight    =   3890
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   6980
   OleObjectBlob   =   "UF_GestionTirage.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UF_GestionTirage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub CmdQuitter_Click()

    If MsgBox("Voulez-vous vraiment quitter l'application ?", _
              vbYesNo + vbQuestion, "Confirmation") = vbNo Then
        Exit Sub
    End If

    ' Ouvrir l'interface de sauvegarde
    Me.Hide
    UF_Enregistrer.Show vbModeless

End Sub

Private Sub UserForm_Initialize()
    AppliquerTheme Me

    ChargerListeTirages

End Sub

'-----------------------------------------
' CHARGER LES TIRAGES DANS LE COMBOBOX
'-----------------------------------------
Private Sub ChargerListeTirages()

    Dim i As Long
    Dim NombreTirages As Long

    ComboTirage.Clear

    If HistoriqueTirages Is Nothing Then
        TirageActuel = 0
        ActualiserEtatBoutons
        Exit Sub
    End If

    NombreTirages = HistoriqueTirages.Count

    If NombreTirages = 0 Then
        TirageActuel = 0
        ActualiserEtatBoutons
        Exit Sub
    End If

    For i = 1 To NombreTirages
        ComboTirage.AddItem CStr(HistoriqueTirages(i)("Nom"))
    Next i

    'Restaurer la sélection actuelle
    If TirageActuel < 1 Or TirageActuel > NombreTirages Then
        TirageActuel = 1
    End If

    ComboTirage.ListIndex = TirageActuel - 1

    ActualiserEtatBoutons

End Sub

'-----------------------------------------
' ACTUALISER L'ETAT DES BOUTONS
'-----------------------------------------
Private Sub ActualiserEtatBoutons()

    Dim Disponible As Boolean

    Disponible = False

    If Not HistoriqueTirages Is Nothing Then
        If HistoriqueTirages.Count > 0 Then
            Disponible = True
        End If
    End If

    DefinirEtatBouton CmdRenommer, Disponible
    DefinirEtatBouton CmdConsulter, Disponible
    DefinirEtatBouton CmdSupprimer, Disponible
    DefinirEtatBouton CmdExporter, Disponible

End Sub

'-----------------------------------------
' VERIFIER LA SELECTION
'-----------------------------------------
Private Function VerifierSelection() As Boolean

    VerifierSelection = False

    If HistoriqueTirages Is Nothing Then
        MsgBox "Aucun tirage n'est enregistré.", _
               vbInformation, "Historique"
        Exit Function
    End If

    If HistoriqueTirages.Count = 0 Then
        MsgBox "Aucun tirage n'est enregistré.", _
               vbInformation, "Historique"
        Exit Function
    End If

    If ComboTirage.ListIndex = -1 Then
        MsgBox "Veuillez sélectionner un tirage dans la liste.", _
               vbExclamation, "Sélection obligatoire"
        Exit Function
    End If

    TirageActuel = ComboTirage.ListIndex + 1

    VerifierSelection = True

End Function

'-----------------------------------------
' RENOMMER UN TIRAGE
'-----------------------------------------
Private Sub CmdRenommer_Click()

    Dim NouveauNom As String
    Dim Donnees As Object

    If Not VerifierSelection Then Exit Sub

    Set Donnees = HistoriqueTirages(TirageActuel)

    NouveauNom = InputBox( _
        "Saisissez le nouveau nom du tirage :", _
        "Renommer le tirage", _
        CStr(Donnees("Nom")))

    If Trim$(NouveauNom) = "" Then Exit Sub

    Donnees("Nom") = Trim$(NouveauNom)

    ChargerListeTirages

    MsgBox "Le tirage a été renommé avec succès.", _
           vbInformation, "Renommage"

End Sub

'-----------------------------------------
' CONSULTER UN TIRAGE
'-----------------------------------------
Private Sub CmdConsulter_Click()

    If Not VerifierSelection Then Exit Sub

    Me.Hide
    UF_Consultation.Show
    Me.Show

End Sub

'-----------------------------------------
' SUPPRIMER UN TIRAGE
'-----------------------------------------
Private Sub CmdSupprimer_Click()

    Dim Reponse As VbMsgBoxResult
    Dim IndexSupprime As Long

    If Not VerifierSelection Then Exit Sub

    Reponse = MsgBox( _
        "Voulez-vous vraiment supprimer le tirage sélectionné ?", _
        vbYesNo + vbQuestion, _
        "Confirmation de suppression")

    If Reponse = vbNo Then Exit Sub

    IndexSupprime = TirageActuel

    HistoriqueTirages.Remove IndexSupprime

    'Adapter l'index après la suppression
    If HistoriqueTirages.Count = 0 Then
        TirageActuel = 0
    ElseIf IndexSupprime > HistoriqueTirages.Count Then
        TirageActuel = HistoriqueTirages.Count
    Else
        TirageActuel = IndexSupprime
    End If

    ChargerListeTirages

    MsgBox "Le tirage a été supprimé.", _
           vbInformation, "Suppression"

End Sub

'-----------------------------------------
' EXPORTER UN TIRAGE
'-----------------------------------------
Private Sub CmdExporter_Click()

    If Not VerifierSelection Then Exit Sub

    Me.Hide
    UF_Exportation.Show
    Me.Show

End Sub

'-----------------------------------------
' FERMER LA GESTION DES TIRAGES
'-----------------------------------------
Private Sub CmdFermer_Click()

    Me.Hide
    UF_Tirage.Show vbModeless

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
