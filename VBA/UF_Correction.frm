VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UF_Correction 
   Caption         =   "Correction des listes"
   ClientHeight    =   4140
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   5450
   OleObjectBlob   =   "UF_Correction.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UF_Correction"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdAnnuler_Click()
    ' Masquer la fenétre de correction
    Me.Hide
    ' Réafficher le rapport de vérification
    UF_Vérification.Show
End Sub
Private Sub CmdNouvelleListe_Click()

    Dim Reponse As VbMsgBoxResult

    ' Demander confirmation
    Reponse = MsgBox( _
        "Voulez-vous abandonner la liste actuelle et en importer une nouvelle ?", _
        vbYesNo + vbQuestion, _
        "Nouvelle liste")

    If Reponse = vbNo Then Exit Sub

    ' Réinitialiser les données de l'ancienne liste
    Erase DonneesImportees
    Erase ListeEtudiants
    Erase ListeAnomalies

    NbLignes = 0
    NbColonnes = 0
    NbEtudiants = 0
    NbEtudiantsAnomalies = 0

    NbDoublons = 0
    NbLignesVides = 0
    NbNomsManquants = 0
    NbPrenomsManquants = 0
    NbAnomalies = 0

    ListeChargee = False
    AvecColonnePrenom = False
    CheminFichier = ""
    Dim FeuilleTemp As Worksheet
   Dim AnciennesAlertes As Boolean

'   Rechercher l'ancienne feuille temporaire
      On Error Resume Next
     Set FeuilleTemp = ThisWorkbook.Worksheets("Tmp_Correction")
    On Error GoTo 0

'     La supprimer si elle existe
      If Not FeuilleTemp Is Nothing Then
    AnciennesAlertes = Application.DisplayAlerts
    Application.DisplayAlerts = False
    FeuilleTemp.Delete
    Application.DisplayAlerts = AnciennesAlertes
  End If
    ' Fermer les anciennes fenétres
     Unload UF_Correction
     Unload UF_Vérification

    ' Ouvrir le formulaire d'importation
    UF_Importation.Show

End Sub

Private Sub UserForm_Initialize()
    AppliquerTheme Me
    Dim i As Long

    ' Définir les caractéristiques du ListBox
    With ListCorrection
        .Clear
        .ColumnCount = 4
        .ColumnWidths = "45 pt;100 pt;100 pt;120 pt"
    End With

    ' Charger uniquement les étudiants présentant des anomalies
    For i = 1 To NbEtudiantsAnomalies
        ListCorrection.AddItem ListeAnomalies(i, 1)
        ListCorrection.List(ListCorrection.ListCount - 1, 1) = ListeAnomalies(i, 2)
        ListCorrection.List(ListCorrection.ListCount - 1, 2) = ListeAnomalies(i, 3)
        ListCorrection.List(ListCorrection.ListCount - 1, 3) = ListeAnomalies(i, 5)
    Next i
End Sub
Private Sub CmdCorriger_Click()
    Dim Feuille As Worksheet
    Dim i As Long
    Dim NomFeuille As String
    Dim AncienScreenUpdating As Boolean

    On Error GoTo GestionErreur

    NomFeuille = "Tmp_Correction"
    AncienScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False

    ' Rechercher une ancienne feuille temporaire
    On Error Resume Next
    Set Feuille = ThisWorkbook.Worksheets(NomFeuille)
    On Error GoTo GestionErreur

    ' Créer la feuille si elle n'existe pas
    If Feuille Is Nothing Then
        Set Feuille = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        Feuille.Name = NomFeuille
    End If

    ' Préparer la feuille
    Feuille.Cells.Clear
    Feuille.Range("A1:D1").Value = Array("Ligne source", "Nom et prénom", "", "Anomalie")

    ' Transférer les étudiants à corriger
    For i = 1 To NbEtudiantsAnomalies
        Feuille.Cells(i + 1, 1).Value = ListeAnomalies(i, 1)
        Feuille.Cells(i + 1, 2).Value = ListeAnomalies(i, 2)
        Feuille.Cells(i + 1, 3).Value = ListeAnomalies(i, 3)
        Feuille.Cells(i + 1, 4).Value = ListeAnomalies(i, 5)
    Next i

    ' Mettre en forme la feuille
    With Feuille
        .Range("A1:D1").Font.Bold = True
        .Columns("A:D").AutoFit
        .Columns("C").Hidden = True
        .Range("A1:D1").AutoFilter
        .Activate
    End With

    ' Afficher la feuille à l'utilisateur
    Application.ScreenUpdating = AncienScreenUpdating
    Me.Hide
    Exit Sub

GestionErreur:
    Application.ScreenUpdating = AncienScreenUpdating
    MsgBox "Impossible de créer la feuille de correction : " & Err.Description, vbCritical, "Erreur"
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
