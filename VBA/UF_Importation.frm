VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UF_Importation 
   Caption         =   "Importation des fichiers"
   ClientHeight    =   5190
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   6280
   OleObjectBlob   =   "UF_Importation.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UF_Importation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' 1. INITIALISATION DU FORMULAIRE
Private Sub UserForm_Initialize()
    AppliquerTheme Me
    'Sélectionner CSV/TXT par défaut à l'ouverture
    OptCsvTxt.Value = True
    'Empêcher l'utilisateur de saisir manuellement un chemin dans la zone AffChemin
    AffChemin.Locked = True
    'Vider la zone du chemin au démarrage
    AffChemin.Value = ""
End Sub

' 2. BOUTON PARCOURIR

Private Sub CmdParcourir_Click()

    Dim Dialogue As FileDialog
    Dim Chemin As String

    'Créer la fenêtre de sélection de fichiers
    Set Dialogue = Application.FileDialog(msoFileDialogFilePicker)

    With Dialogue
        'Définir le titre de la fenêtre
        .Title = "Sélectionner un fichier à importer"
        'Autoriser la sélection d'un seul fichier
        .AllowMultiSelect = False
        'Supprimer les anciens filtres
        .Filters.Clear
        'Vérifier si le format CSV/TXT est sélectionné
        If OptCsvTxt.Value = True Then
            'Afficher uniquement les fichiers CSV et TXT
            .Filters.Add "Fichiers CSV et TXT", "*.csv;*.txt"
        'Vérifier si le format Excel est sélectionné
        ElseIf OptExcel.Value = True Then
            'Afficher uniquement les fichiers Excel
            .Filters.Add "Fichiers Excel", "*.xls;*.xlsx;*.xlsm"
        Else
            'Afficher un message si aucun format n'est sélectionné
            MsgBox "Veuillez sélectionner un type de fichier.", _
                   vbExclamation, "Importation"
            'Arrêter l'exécution de la procédure
            Exit Sub

        End If

        'Afficher la fenêtre de sélection
        'Show renvoie -1 si l'utilisateur valide son choix
        If .Show = -1 Then
            'Récupérer le chemin complet du fichier choisi
            Chemin = .SelectedItems(1)
            'Afficher ce chemin dans la TextBox
            AffChemin.Value = Chemin

        End If

    End With

    'Libérer l'objet utilisé
    Set Dialogue = Nothing

End Sub

' 3. BOUTON ANNULER
Private Sub CmdAnnuler_Click()

    ' Fermer le formulaire d'importation
    Me.Hide
    ' Revenir à l'accueil
    UF_Acceuil.Show vbModeless

End Sub

' 4. BOUTON IMPORTER
Private Sub CmdImporter_Click()

    Dim ClasseurSource As Workbook
    Dim FeuilleSource As Worksheet
    Dim PlageSource As Range

   ' On Error GoTo GestionErreur

    'Vérifier qu'un fichier a été sélectionné
    If Trim(AffChemin.Value) = "" Then

        MsgBox "Veuillez d'abord sélectionner un fichier.", _
               vbExclamation, "Importation"

        Exit Sub

    End If

    'Vérifier que le fichier existe
    If Dir(AffChemin.Value) = "" Then
        MsgBox "Le fichier sélectionné est introuvable.", _
               vbCritical, "Importation"

        Exit Sub
    End If

    'Ouvrir le fichier en lecture seule
    'Le fichier original ne pourra pas étre modifié
    Set ClasseurSource = Workbooks.Open( _
        Filename:=AffChemin.Value, _
        ReadOnly:=True)

    'Sélectionner la premiere feuille du classeur
    Set FeuilleSource = ClasseurSource.Worksheets(1)

    'Récupérer la zone contenant les données
    Set PlageSource = FeuilleSource.UsedRange

    'Vérifier que la feuille contient des données
    If Application.WorksheetFunction.CountA(PlageSource) = 0 Then
        ClasseurSource.Close SaveChanges:=False
        MsgBox "Le fichier ne contient aucune donnée.", _
               vbExclamation, "Importation"

        Exit Sub

    End If
      ReinitialiserSession Me.Name
    'Récupérer le nombre de lignes et de colonnes
    NbLignes = PlageSource.Rows.Count
    NbColonnes = PlageSource.Columns.Count

    'Copier toutes les données dans le tableau en mémoire
    DonneesImportees = PlageSource.Value

    'Mémoriser le chemin du fichier
    CheminFichier = AffChemin.Value
    'Indiquer qu'une liste est maintenant chargée
    ListeChargee = True

    'Fermer le fichier original sans enregistrer
    ClasseurSource.Close SaveChanges:=False

    'Fermer le formulaire d'importation
    Me.Hide
    Unload UF_ApercuDonnées   ' force le rechargement des colonnes du nouveau fichier
    'Ouvrir le formulaire d'apercu
    UF_ApercuDonnées.Show vbModeless
    
    Exit Sub

    On Error GoTo 0

    MsgBox "Une erreur est survenue lors de l'importation : " _
           & Err.Description, vbCritical, "Erreur"
    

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
