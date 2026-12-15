VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UF_Exportation 
   Caption         =   "Exporter les resultats"
   ClientHeight    =   4840
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   6690
   OleObjectBlob   =   "UF_Exportation.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UF_Exportation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub UserForm_Initialize()

    AppliquerTheme Me

    Dim Donnees As Object
    Dim GroupesTirage As Variant
    Dim Tailles As Variant
    Dim i As Long, j As Long

    ' Vérifier l'historique
    If HistoriqueTirages Is Nothing Then
        MsgBox "Aucun historique de tirage disponible.", _
               vbExclamation, "Exportation"
        Unload Me
        Exit Sub
    End If

    If TirageActuel < 1 Or TirageActuel > HistoriqueTirages.Count Then
        MsgBox "Aucun tirage valide n'a été sélectionné.", _
               vbExclamation, "Exportation"
        Unload Me
        Exit Sub
    End If

    Set Donnees = HistoriqueTirages(TirageActuel)
    GroupesTirage = Donnees("Groupes")
    Tailles = Donnees("Tailles")
    ' Afficher le tirage sélectionné
    With SelectedTirage
        .Clear
        .ColumnCount = 2
        .ColumnWidths = "75 pt;180 pt"
    End With
    RemplirListeTirage SelectedTirage, Donnees
    ' Format sélectionné par défaut
    OptExcel.Value = True
    TextCheminEnregistrement.Value = ""
End Sub


Private Sub CmdParcourir_Click()

    Dim Filtre As String
    Dim Extension As String
    Dim NomFichier As String
    Dim ChoixFiltre As Long
    Dim Chemin As Variant

    If TirageActuel < 1 Or HistoriqueTirages Is Nothing Then Exit Sub
    NomFichier = HistoriqueTirages(TirageActuel)("Nom")
    If OptExcel.Value = True Then
        Filtre = "Classeur Excel (*.xlsx),*.xlsx"
        Extension = ".xlsx"
        ChoixFiltre = 1

    ElseIf OptWord.Value = True Then
        Filtre = "Document Word (*.docx),*.docx"
        Extension = ".docx"
        ChoixFiltre = 1
    ElseIf OptPdf.Value = True Then
        Filtre = "Document PDF (*.pdf),*.pdf"
        Extension = ".pdf"
        ChoixFiltre = 1
    Else
        MsgBox "Veuillez choisir un format d'exportation.", _
               vbExclamation, "Format manquant"
        Exit Sub

    End If

    Chemin = Application.GetSaveAsFilename( _
        InitialFileName:=NomFichier & Extension, _
        FileFilter:=Filtre, _
        FilterIndex:=ChoixFiltre, _
        Title:="Choisir l'emplacement d'enregistrement")
    If VarType(Chemin) = vbBoolean Then Exit Sub
    TextCheminEnregistrement.Value = CStr(Chemin)

End Sub


Private Sub CmdExporter_Click()

    Dim Chemin As String
    Dim Extension As String
    Dim Reponse As VbMsgBoxResult

    Dim NumeroErreur As Long
    Dim DescriptionErreur As String
    Dim AncienScreen As Boolean

    If TirageActuel < 1 Or HistoriqueTirages Is Nothing Then Exit Sub

    If OptExcel.Value = False And _
       OptWord.Value = False And _
       OptPdf.Value = False Then

        MsgBox "Veuillez choisir un format d'exportation.", _
               vbExclamation, "Format manquant"
        Exit Sub
    End If

    Chemin = Trim$(TextCheminEnregistrement.Value)

    If Chemin = "" Then
        MsgBox "Veuillez choisir un emplacement d'enregistrement.", _
               vbExclamation, "Chemin manquant"
        Exit Sub
    End If

    If OptExcel.Value = True Then
        Extension = ".xlsx"
    ElseIf OptWord.Value = True Then
        Extension = ".docx"
    Else
        Extension = ".pdf"
    End If

    If LCase$(Right$(Chemin, Len(Extension))) <> Extension Then
        Chemin = Chemin & Extension
    End If

    If Dir(Chemin) <> "" Then

        Reponse = MsgBox( _
            "Ce fichier existe déjà. Voulez-vous le remplacer ?", _
            vbYesNo + vbQuestion, "Confirmation")

        If Reponse = vbNo Then Exit Sub

    End If

    On Error GoTo GestionErreur

    AncienScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False

    DefinirEtatBouton CmdExporter, False
    DefinirEtatBouton CmdAnnuler, False
    DefinirEtatBouton CmdParcourir, False

    ProgressionDemarrer Me, "Preparation de l'exportation..."

    If OptExcel.Value = True Then
        ExporterEnExcel Chemin

    ElseIf OptPdf.Value = True Then
        ExporterEnPDF Chemin

    ElseIf OptWord.Value = True Then
        ExporterEnWord Chemin

    End If

    Application.ScreenUpdating = AncienScreen

    MsgBox "Le tirage a été exporté avec succès.", _
           vbInformation, "Exportation réussie"

    ' Fin de l'exportation : la fenetre se ferme
    ProgressionTerminer Me
    Unload Me

    Exit Sub

GestionErreur:

    NumeroErreur = Err.Number
    DescriptionErreur = Err.Description

    Application.ScreenUpdating = AncienScreen
    ProgressionTerminer Me
    DefinirEtatBouton CmdExporter, True
    DefinirEtatBouton CmdAnnuler, True
    DefinirEtatBouton CmdParcourir, True

    MsgBox "Erreur n° " & NumeroErreur & vbCrLf & _
           DescriptionErreur, _
           vbCritical, "Erreur d'exportation"

End Sub


'-----------------------------------------
' Nombre total d'etudiants du tirage
'-----------------------------------------
Private Function CompterEtudiants(ByVal Donnees As Object) As Long

    Dim Tailles As Variant
    Dim i As Long
    Dim S As Long

    Tailles = Donnees("Tailles")
    For i = 1 To Donnees("NbGroupes")
        S = S + Tailles(i)
    Next i

    CompterEtudiants = S

End Function


'-----------------------------------------
' Ecriture commune des resultats dans une feuille (Excel et PDF)
'-----------------------------------------
Private Sub RemplirFeuilleResultats(ByVal Feuille As Worksheet, _
                                    ByVal Donnees As Object, _
                                    ByRef Fait As Long, _
                                    ByVal Total As Long)

    Dim GroupesTirage As Variant
    Dim Tailles As Variant
    Dim Tableau() As Variant
    Dim i As Long, j As Long
    Dim L As Long, n As Long
    Dim NbG As Long
    Dim NomGroupe As String

    GroupesTirage = Donnees("Groupes")
    Tailles = Donnees("Tailles")
    NbG = Donnees("NbGroupes")
    n = CompterEtudiants(Donnees)

    Feuille.Name = "Résultats"
    Feuille.Cells(1, 1).Value = Donnees("Nom")
    Feuille.Range("A1:B1").Merge
    Feuille.Range("A1").Font.Bold = True
    Feuille.Range("A1").Font.Size = 16

    Feuille.Cells(3, 1).Value = "Groupe"
    Feuille.Cells(3, 2).Value = "Étudiant"
    Feuille.Range("A3:B3").Font.Bold = True

    ' Construction du tableau en memoire, puis ecriture en UNE seule operation
    If n > 0 Then
        ReDim Tableau(1 To n, 1 To 2)
        L = 0
        For i = 1 To NbG
            NomGroupe = "Groupe " & i
            For j = 1 To Tailles(i)
                L = L + 1
                Tableau(L, 1) = NomGroupe
                Tableau(L, 2) = GroupesTirage(i, j, 4)
            Next j
            Fait = Fait + Tailles(i)
            ProgressionMettreAJour Me, Fait, Total, _
                "Preparation du groupe " & i & " sur " & NbG & "..."
        Next i

        ProgressionMettreAJour Me, Fait, Total, "Ecriture des donnees..."
        Feuille.Range("A4").Resize(n, 2).Value = Tableau
    End If

    ProgressionMettreAJour Me, Fait, Total, "Mise en forme..."
    Feuille.Columns("A:B").AutoFit
    Fait = Fait + 1

End Sub


Private Sub ExporterEnExcel(ByVal Chemin As String)

    Dim Donnees As Object
    Dim Classeur As Workbook
    Dim Feuille As Worksheet
    Dim Total As Long, Fait As Long
    Dim NumErr As Long, DescErr As String

    On Error GoTo ErreurExcel

    Set Donnees = HistoriqueTirages(TirageActuel)

    ' Etapes : creation + une ligne par etudiant + mise en forme + enregistrement
    Total = CompterEtudiants(Donnees) + 3
    Fait = 0

    ProgressionMettreAJour Me, Fait, Total, "Creation du classeur Excel..."
    Set Classeur = Workbooks.Add(xlWBATWorksheet)
    Set Feuille = Classeur.Worksheets(1)
    Fait = Fait + 1

    RemplirFeuilleResultats Feuille, Donnees, Fait, Total

    ProgressionMettreAJour Me, Fait, Total, "Enregistrement du fichier..."
    Classeur.SaveAs Filename:=Chemin, _
                    FileFormat:=xlOpenXMLWorkbook
    Classeur.Close SaveChanges:=False
    Fait = Fait + 1

    ProgressionMettreAJour Me, Fait, Total, "Exportation Excel terminee"
    Exit Sub

ErreurExcel:
    NumErr = Err.Number
    DescErr = Err.Description
    On Error Resume Next
    If Not Classeur Is Nothing Then Classeur.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise NumErr, "ExporterEnExcel", DescErr

End Sub


Private Sub ExporterEnPDF(ByVal Chemin As String)

    Dim Donnees As Object
    Dim Classeur As Workbook
    Dim Feuille As Worksheet
    Dim Total As Long, Fait As Long
    Dim NumErr As Long, DescErr As String

    On Error GoTo ErreurPdf

    Set Donnees = HistoriqueTirages(TirageActuel)

    Total = CompterEtudiants(Donnees) + 3
    Fait = 0

    ProgressionMettreAJour Me, Fait, Total, "Preparation du document PDF..."
    Set Classeur = Workbooks.Add(xlWBATWorksheet)
    Set Feuille = Classeur.Worksheets(1)
    Fait = Fait + 1

    RemplirFeuilleResultats Feuille, Donnees, Fait, Total

    With Feuille.PageSetup
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With

    ProgressionMettreAJour Me, Fait, Total, "Generation du PDF..."
    Feuille.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=Chemin
    Classeur.Close SaveChanges:=False
    Fait = Fait + 1

    ProgressionMettreAJour Me, Fait, Total, "Exportation PDF terminee"
    Exit Sub

ErreurPdf:
    NumErr = Err.Number
    DescErr = Err.Description
    On Error Resume Next
    If Not Classeur Is Nothing Then Classeur.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise NumErr, "ExporterEnPDF", DescErr

End Sub


Private Function LigneSure(ByVal V As Variant) As String
    LigneSure = Replace(Replace(CStr(V & ""), vbCr, " "), vbLf, " ")
End Function


Private Sub ExporterEnWord(ByVal Chemin As String)

    Dim Donnees As Object
    Dim GroupesTirage As Variant
    Dim Tailles As Variant

    Dim WordApp As Object
    Dim WordDoc As Object

    Dim Lignes() As String
    Dim DebutTitreGroupe() As Long
    Dim LongTitreGroupe() As Long
    Dim Titre As String
    Dim Entete As String
    Dim i As Long, j As Long
    Dim NbG As Long, n As Long
    Dim L As Long, Pos As Long
    Dim Total As Long, Fait As Long
    Dim NumErr As Long, DescErr As String

    On Error GoTo ErreurWord

    Set Donnees = HistoriqueTirages(TirageActuel)
    GroupesTirage = Donnees("Groupes")
    Tailles = Donnees("Tailles")
    NbG = Donnees("NbGroupes")
    n = CompterEtudiants(Donnees)

    ' Etapes : texte (1 par groupe et par etudiant) + demarrage de Word + mise en forme + enregistrement
    Total = n + NbG + 3
    Fait = 0

    ' 1) Le texte complet est construit en memoire (aucun appel a Word)
    ProgressionMettreAJour Me, Fait, Total, "Preparation du contenu..."
    ReDim Lignes(0 To n + 2 * NbG + 1)
    ReDim DebutTitreGroupe(1 To NbG)
    ReDim LongTitreGroupe(1 To NbG)

    Titre = LigneSure(Donnees("Nom"))
    Lignes(0) = Titre
    Lignes(1) = ""
    L = 2
    Pos = Len(Titre) + 1 + 1

    For i = 1 To NbG
        Entete = "Groupe " & i
        Lignes(L) = Entete
        DebutTitreGroupe(i) = Pos
        LongTitreGroupe(i) = Len(Entete)
        Pos = Pos + Len(Entete) + 1
        L = L + 1
        For j = 1 To Tailles(i)
            Lignes(L) = LigneSure(GroupesTirage(i, j, 4))
            Pos = Pos + Len(Lignes(L)) + 1
            L = L + 1
        Next j
        Lignes(L) = ""
        Pos = Pos + 1
        L = L + 1
        Fait = Fait + 1 + Tailles(i)
        ProgressionMettreAJour Me, Fait, Total, _
            "Preparation du groupe " & i & " sur " & NbG & "..."
    Next i

    ' 2) Word : le document est rempli en UNE seule operation
    ProgressionMettreAJour Me, Fait, Total, "Demarrage de Microsoft Word..."
    Set WordApp = CreateObject("Word.Application")
    WordApp.Visible = False
    Set WordDoc = WordApp.Documents.Add
    Fait = Fait + 1

    ProgressionMettreAJour Me, Fait, Total, "Mise en forme du document..."
    WordDoc.Content.Text = Join(Lignes, vbCr)
    WordDoc.Content.Font.Size = 12
    WordDoc.Content.Font.Bold = False
    With WordDoc.Range(0, Len(Titre))
        .Font.Size = 16
        .Font.Bold = True
    End With
    For i = 1 To NbG
        WordDoc.Range(DebutTitreGroupe(i), _
                      DebutTitreGroupe(i) + LongTitreGroupe(i)).Font.Bold = True
    Next i
    Fait = Fait + 1

    ProgressionMettreAJour Me, Fait, Total, "Enregistrement du document Word..."
    WordDoc.SaveAs2 Chemin, 16
    WordDoc.Close False
    WordApp.Quit
    Fait = Fait + 1

    Set WordDoc = Nothing
    Set WordApp = Nothing

    ProgressionMettreAJour Me, Fait, Total, "Exportation Word terminee"
    Exit Sub

ErreurWord:
    NumErr = Err.Number
    DescErr = Err.Description
    On Error Resume Next
    If Not WordDoc Is Nothing Then WordDoc.Close False
    If Not WordApp Is Nothing Then WordApp.Quit
    On Error GoTo 0
    Err.Raise NumErr, "ExporterEnWord", DescErr

End Sub


'-----------------------------------------
' Fermeture par la croix rouge : confirmation Oui / Non
'-----------------------------------------
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    If CloseMode <> vbFormControlMenu Then Exit Sub

    If ExportationEnCours Then
        MsgBox "Une exportation est en cours. Veuillez patienter jusqu'à la fin de l'opération.", _
               vbInformation, "Exportation en cours"
        Cancel = True
        Exit Sub
    End If

    If MsgBox("Voulez-vous vraiment fermer cette fenêtre ?", _
              vbYesNo + vbQuestion, "Confirmation") = vbNo Then
        Cancel = True
    End If

End Sub


Private Sub CmdAnnuler_Click()

    If MsgBox("Voulez-vous vraiment annuler l'exportation ?", _
              vbYesNo + vbQuestion, _
              "Confirmation") = vbNo Then Exit Sub

    Unload Me

End Sub

Private Sub OptWord_Click()
    TextCheminEnregistrement.Value = ""
End Sub

Private Sub OptExcel_Click()
    TextCheminEnregistrement.Value = ""
End Sub

Private Sub OptPdf_Click()
    TextCheminEnregistrement.Value = ""
End Sub
