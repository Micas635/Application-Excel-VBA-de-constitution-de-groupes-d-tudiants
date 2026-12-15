Attribute VB_Name = "ModDonnees"
Option Explicit

'Colonnes choisies dans l'apercu (ColPrenom = 0 : pas de colonne prénom)
Public ColNom As Long
Public ColPrenom As Long
'Tableau qui conservera toutes les données importées
Public DonneesImportees As Variant

'Nombre de lignes et de colonnes du tableau
Public NbLignes As Long
Public NbColonnes As Long

'Chemin du fichier actuellement importé
Public CheminFichier As String:
'Indique si une liste a déjà été importée
Public ListeChargee As Boolean

''Tableau contenant les informations des étudiants
Public ListeEtudiants As Variant
'Nombre total d'étudiants dans la liste
Public NbEtudiants As Long

'Nombre de noms manquants
Public NbNomsManquants As Long
'Nombre de prénoms manquants
Public NbPrenomsManquants As Long
'Nombre de doublons détectés
Public NbDoublons As Long
'Nombre total d'anomalies
Public NbAnomalies As Long

Public NbEtudiantsAnomalies As Long
Public ListeAnomalies As Variant
Public NbLignesVides As Long

Public ModeConstitution As String
Public ValeurConstitution As Long

Public NbGroupesCrees As Long
Public TaillesGroupes() As Long
Public ChoixRepartition As String

Public Groupes As Variant

Public HistoriqueTirages As Collection
Public TirageActuel As Long

Public AvecColonnePrenom  As Boolean
Public NomSessionOuverte As String
Public DescriptionSessionOuverte As String

'--- Etat de la barre de progression et du theme (ajout) ---
Public ExportationEnCours As Boolean
Private m_HauteurInitiale As Single
Private m_DernierPct As Long
Private m_DernierTexte As String

Public Sub ConstruireListeEtudiants()

    Dim i As Long
    Dim Nom As String
    Dim Prenom As String

    ' Sécurité : colonne des noms par défaut = colonne A
    If ColNom < 1 Then ColNom = 1

    ' Déterminer le nombre d'étudiants
    NbEtudiants = NbLignes - 1

    ' Une colonne prénom est utilisée seulement si l'utilisateur l'a choisie
    AvecColonnePrenom = (ColPrenom > 0)

    ' Préparer le tableau des étudiants
    ReDim ListeEtudiants(1 To NbEtudiants, 1 To 4)

    ' Parcourir les données importées
    For i = 2 To NbLignes

        Nom = TexteSecurise(DonneesImportees(i, ColNom))

        If AvecColonnePrenom Then
            Prenom = TexteSecurise(DonneesImportees(i, ColPrenom))
        Else
            Prenom = ""
        End If

        ListeEtudiants(i - 1, 1) = i
        ListeEtudiants(i - 1, 2) = Nom
        ListeEtudiants(i - 1, 3) = Prenom
        ListeEtudiants(i - 1, 4) = Trim$(Nom & " " & Prenom)
    Next i

End Sub ' NORMALISER UNE IDENTITE
Public Function NormaliserIdentite(ByVal Texte As String) As String

    ' Supprimer les espaces au début et à la fin
    Texte = Trim$(Texte)
    ' Remplacer les espaces multiples par un seul espace
    Do While InStr(Texte, "  ") > 0
        Texte = Replace(Texte, "  ", " ")
    Loop
    ' Mettre toute l'identité en majuscules
    Texte = UCase$(Texte)
    ' Retourner l'identité normalisée
    NormaliserIdentite = Texte
End Function
Public Sub VerifierListe()

    Dim Dictionnaire As Object
    Dim ListeTemp As Variant
    Dim i As Long, j As Long
    Dim Position As Long
    Dim Nom As String, Prenom As String
    Dim Cle As String

    Set Dictionnaire = CreateObject("Scripting.Dictionary")
    Dictionnaire.CompareMode = vbTextCompare

    NbDoublons = 0

    ' Vérifier que la liste contient des étudiants
    If NbEtudiants = 0 Then Exit Sub

    ReDim ListeTemp(1 To NbEtudiants, 1 To 4)

    Position = 0

    ' Détecter et retirer les doublons
    For i = 1 To NbEtudiants

        Nom = Trim$(CStr(ListeEtudiants(i, 2)))
        Prenom = Trim$(CStr(ListeEtudiants(i, 3)))

        If Nom <> "" And (Prenom <> "" Or Not AvecColonnePrenom) Then

            Cle = NormaliserIdentite(Nom & " " & Prenom)

            If Dictionnaire.Exists(Cle) Then
                NbDoublons = NbDoublons + 1
            Else
                Dictionnaire.Add Cle, True
                Position = Position + 1

                For j = 1 To 4
                    ListeTemp(Position, j) = ListeEtudiants(i, j)
                Next j
            End If

        Else

            Position = Position + 1

            For j = 1 To 4
                ListeTemp(Position, j) = ListeEtudiants(i, j)
            Next j

        End If

    Next i

    ' Reconstruire la liste sans les doublons
    If Position = 0 Then
        NbEtudiants = 0
        Erase ListeEtudiants
    Else
        ReDim ListeEtudiants(1 To Position, 1 To 4)

        For i = 1 To Position
            For j = 1 To 4
                ListeEtudiants(i, j) = ListeTemp(i, j)
            Next j
        Next i

        NbEtudiants = Position
    End If

    Set Dictionnaire = Nothing

    ' Réinitialiser les compteurs d'anomalies
    NbLignesVides = 0
    NbNomsManquants = 0
    NbPrenomsManquants = 0
    NbEtudiantsAnomalies = 0
    NbAnomalies = 0

    ' Préparer le tableau des anomalies
    If NbEtudiants > 0 Then
        ReDim ListeAnomalies(1 To NbEtudiants, 1 To 5)
    End If
    ' Identifier les champs manquants
    For i = 1 To NbEtudiants
        Nom = Trim$(CStr(ListeEtudiants(i, 2)))
        Prenom = Trim$(CStr(ListeEtudiants(i, 3)))
        If Nom = "" And Prenom = "" Then
            NbLignesVides = NbLignesVides + 1
        End If
        If Nom = "" Then
            NbNomsManquants = NbNomsManquants + 1
        End If
        If Prenom = "" And AvecColonnePrenom Then
            NbPrenomsManquants = NbPrenomsManquants + 1
        End If
        If Nom = "" Or (Prenom = "" And AvecColonnePrenom) Then
            NbEtudiantsAnomalies = NbEtudiantsAnomalies + 1
            ListeAnomalies(NbEtudiantsAnomalies, 1) = ListeEtudiants(i, 1)
            ListeAnomalies(NbEtudiantsAnomalies, 2) = Nom
            ListeAnomalies(NbEtudiantsAnomalies, 3) = Prenom
            ListeAnomalies(NbEtudiantsAnomalies, 4) = ListeEtudiants(i, 4)

            If Nom = "" And Prenom = "" And AvecColonnePrenom Then
                ListeAnomalies(NbEtudiantsAnomalies, 5) = "Nom et prénom manquants"
            ElseIf Nom = "" Then
                ListeAnomalies(NbEtudiantsAnomalies, 5) = "Nom manquant"
            Else
                ListeAnomalies(NbEtudiantsAnomalies, 5) = "Prénom manquant"
            End If
        End If
    Next i
    ' Calculer le nombre total d'anomalies
    NbAnomalies = NbDoublons + NbLignesVides + _
                  NbNomsManquants + NbPrenomsManquants

End Sub

Public Function CorrectionsCompletes() As Boolean

    Dim Feuille As Worksheet
    Dim i As Long
    Dim Nom As String
    Dim Prenom As String

    Set Feuille = ThisWorkbook.Worksheets("Tmp_Correction")
    For i = 1 To NbEtudiantsAnomalies
        Nom = Trim$(CStr(Feuille.Cells(i + 1, 2).Value))
        Prenom = Trim$(CStr(Feuille.Cells(i + 1, 3).Value))
        If Nom = "" Then
            MsgBox "Le nom de l'étudiant à la ligne " & _
                   Feuille.Cells(i + 1, 1).Value & _
                   " est manquant.", vbExclamation, "Correction incomplète"
            CorrectionsCompletes = False
            Exit Function
        End If
        If Prenom = "" And AvecColonnePrenom Then
            MsgBox "Le prénom de l'étudiant à la ligne " & _
                   Feuille.Cells(i + 1, 1).Value & _
                   " est manquant.", vbExclamation, "Correction incomplète"
            CorrectionsCompletes = False
            Exit Function
        End If
    Next i
    CorrectionsCompletes = True
End Function
 Public Sub EffectuerTirage()

    MelangerEtudiants
    RepartirEtudiants

    AjouterTirageHistorique

End Sub
Public Sub ValiderCorrections()

    Dim Feuille As Worksheet
    Dim ListeCandidate As Variant
    Dim Dictionnaire As Object
    Dim DictionnaireLignes As Object
    Dim DicoPositions As Object

    Dim i As Long, j As Long
    Dim LigneSource As Long
    Dim Position As Long

    Dim Nom As String
    Dim Prenom As String
    Dim Cle As String

    Dim DoublonsDejaSupprimes As Long
    Dim AnciennesAlertes As Boolean

    On Error GoTo GestionErreur
    If CorrectionsCompletes() = False Then Exit Sub
    Set Feuille = ThisWorkbook.Worksheets("Tmp_Correction")
    ListeCandidate = ListeEtudiants
    Set DictionnaireLignes = CreateObject("Scripting.Dictionary")
    ' Index : numero de ligne source -> position dans la liste
    Set DicoPositions = CreateObject("Scripting.Dictionary")
    For j = 1 To NbEtudiants
        Cle = CStr(CLng(ListeCandidate(j, 1)))
        If Not DicoPositions.Exists(Cle) Then DicoPositions.Add Cle, j
    Next j
    ' Reporter les corrections dans une copie de la liste
    For i = 1 To NbEtudiantsAnomalies
        If Not IsNumeric(Feuille.Cells(i + 1, 1).Value) Then
            MsgBox "Numéro de ligne source invalide.", vbCritical
            Exit Sub
        End If
        LigneSource = CLng(Feuille.Cells(i + 1, 1).Value)
        If DictionnaireLignes.Exists(CStr(LigneSource)) Then
            MsgBox "Une ligne source apparaît plusieurs fois.", vbExclamation
            Exit Sub
        End If
        DictionnaireLignes.Add CStr(LigneSource), True
        Position = 0
        If DicoPositions.Exists(CStr(LigneSource)) Then Position = DicoPositions(CStr(LigneSource))
        If Position = 0 Then
            MsgBox "Impossible de retrouver la ligne source " & _
                   LigneSource & ".", vbCritical
            Exit Sub
        End If
        Nom = TexteSecurise(Feuille.Cells(i + 1, 2).Value)
        Prenom = TexteSecurise(Feuille.Cells(i + 1, 3).Value)
        ListeCandidate(Position, 2) = Nom
        ListeCandidate(Position, 3) = Prenom
        ListeCandidate(Position, 4) = Trim$(Nom & " " & Prenom)
    Next i
    ' Vérifier les doublons dans la liste corrigée
    Set Dictionnaire = CreateObject("Scripting.Dictionary")
    Dictionnaire.CompareMode = vbTextCompare
    For i = 1 To NbEtudiants
        Nom = TexteSecurise(ListeCandidate(i, 2))
        Prenom = TexteSecurise(ListeCandidate(i, 3))
        Cle = NormaliserIdentite(Nom & " " & Prenom)
        If Dictionnaire.Exists(Cle) Then
            MsgBox "Cette correction crée un doublon : " & _
                   ListeCandidate(i, 4) & vbCrLf & _
                   "Veuillez modifier les informations concernées.", _
                   vbExclamation, "Doublon détecté"
            Exit Sub
        End If
        Dictionnaire.Add Cle, True
    Next i
    ' Valider les nouvelles données
    ListeEtudiants = ListeCandidate
    DoublonsDejaSupprimes = NbDoublons
    VerifierListe
    NbDoublons = DoublonsDejaSupprimes
    ' Supprimer la feuille temporaire
    AnciennesAlertes = Application.DisplayAlerts
    Application.DisplayAlerts = False
    Feuille.Delete
    Application.DisplayAlerts = AnciennesAlertes
    Unload UF_Correction
    Unload UF_Vérification
    UF_Vérification.Show
    Exit Sub
GestionErreur:
    On Error Resume Next
    Application.DisplayAlerts = AnciennesAlertes
    On Error GoTo 0

    MsgBox "Erreur lors de la validation : " & _
           Err.Description, vbCritical, "Validation des corrections"

End Sub

Public Sub CalculerGroupesParMembre()

    Dim Quotient As Long
    Dim Reste As Long
    Dim i As Long

    ' Calculer le quotient et le reste
    Quotient = NbEtudiants \ ValeurConstitution
    Reste = NbEtudiants Mod ValeurConstitution
    ' Aucun reste : tous les groupes ont la même taille
    If Reste = 0 Then
        NbGroupesCrees = Quotient
        ReDim TaillesGroupes(1 To NbGroupesCrees)
        For i = 1 To NbGroupesCrees
            TaillesGroupes(i) = ValeurConstitution
        Next i
        ChoixRepartition = "SANS_RESTE"
        Exit Sub
    End If
    ' Il reste des étudiants : le choix sera demandé à l'utilisateur
    ChoixRepartition = "AVEC_RESTE"
End Sub
Public Function TexteSecurise(ByVal Valeur As Variant) As String

    If IsError(Valeur) Or IsNull(Valeur) Or IsEmpty(Valeur) Then
        TexteSecurise = ""
    Else
        TexteSecurise = Trim$(CStr(Valeur))
    End If

End Function

Public Sub RepartirAvecReste(ByVal Choix As String)

    Dim EtudiantsRestants As Long
    Dim i As Long
    ' Vérifier les paramètres
    If NbEtudiants <= 0 Or ValeurConstitution <= 0 Then
        MsgBox "Impossible d'effectuer la répartition.", _
               vbExclamation, "Répartition"
        Exit Sub
    End If
    ' Déterminer le nombre de groupes nécessaires
    NbGroupesCrees = (NbEtudiants + ValeurConstitution - 1) _
                     \ ValeurConstitution
    ' Initialiser le tableau des tailles
    ReDim TaillesGroupes(1 To NbGroupesCrees)
    EtudiantsRestants = NbEtudiants
    ' Répartir les étudiants progressivement
    For i = 1 To NbGroupesCrees
        If EtudiantsRestants >= ValeurConstitution Then
            TaillesGroupes(i) = ValeurConstitution
        Else
            TaillesGroupes(i) = EtudiantsRestants
        End If
        EtudiantsRestants = EtudiantsRestants - TaillesGroupes(i)
    Next i
    ChoixRepartition = Choix
End Sub
Public Sub CalculerGroupesParNombre()

    Dim Quotient As Long
    Dim Reste As Long
    Dim i As Long

    ' Calculer le quotient et le reste
    Quotient = NbEtudiants \ ValeurConstitution
    Reste = NbEtudiants Mod ValeurConstitution
    ' Enregistrer le nombre de groupes
    NbGroupesCrees = ValeurConstitution
    ' Préparer les tailles de groupes
    ReDim TaillesGroupes(1 To NbGroupesCrees)
    ' Donner la taille minimale à chaque groupe
    For i = 1 To NbGroupesCrees
        TaillesGroupes(i) = Quotient
    Next i
    ' Distribuer automatiquement le reste
    For i = 1 To Reste
        TaillesGroupes(i) = TaillesGroupes(i) + 1
    Next i
End Sub
Public Function ConstruireRecapitulatif() As String

    Dim i As Long
    Dim Texte As String

    ' Construire le récapitulatif des groupes
    Texte = "Effectif total : " & NbEtudiants & " étudiants" & vbCrLf & _
            "Nombre de groupes : " & NbGroupesCrees & vbCrLf & vbCrLf

    For i = 1 To NbGroupesCrees
        Texte = Texte & "Groupe " & i & " : " & _
                TaillesGroupes(i) & " étudiants" & vbCrLf
    Next i

    ConstruireRecapitulatif = Texte

End Function
Public Sub MelangerEtudiants()

    Dim i As Long
    Dim j As Long
    Dim Temp(1 To 4) As Variant

    Randomize
    ' Parcourir la liste à rebours
    For i = NbEtudiants To 2 Step -1

        ' Choisir une position aléatoire
        j = Int(Rnd() * i) + 1

        ' Échanger les deux étudiants
        Dim k As Long
        For k = 1 To 4
            Temp(k) = ListeEtudiants(i, k)
            ListeEtudiants(i, k) = ListeEtudiants(j, k)
            ListeEtudiants(j, k) = Temp(k)
        Next k
    Next i
End Sub
Public Sub RepartirEtudiants()

    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim Position As Long
    Dim TailleMax As Long

    ' Rechercher la taille du plus grand groupe
    TailleMax = 0
    For i = 1 To NbGroupesCrees
        If TaillesGroupes(i) > TailleMax Then
            TailleMax = TaillesGroupes(i)
        End If
    Next i
    MsgBox "Nombre de groupes : " & NbGroupesCrees & vbCrLf & _
       "Taille maximale : " & TailleMax
    ' Préparer le tableau des groupes
    ReDim Groupes(1 To NbGroupesCrees, _
                  1 To TailleMax, 1 To 4)
    Position = 1
    ' Répartir les étudiants dans les groupes
    For i = 1 To NbGroupesCrees
        For j = 1 To TaillesGroupes(i)
            For k = 1 To 4
                Groupes(i, j, k) = ListeEtudiants(Position, k)
            Next k
            Position = Position + 1
        Next j
    Next i
End Sub
Public Sub AjouterTirageHistorique()

    Dim Nouveau As Object
    Dim CopieGroupes As Variant
    Dim CopieTailles As Variant

    If HistoriqueTirages Is Nothing Then
        Set HistoriqueTirages = New Collection
    End If

    Set Nouveau = CreateObject("Scripting.Dictionary")

    'Copier les résultats du tirage
    CopieGroupes = Groupes
    CopieTailles = TaillesGroupes

    'Enregistrer le nom
    Nouveau.Add "Nom", "Tirage " & (HistoriqueTirages.Count + 1)

    'Enregistrer les groupes et leurs tailles
    Nouveau.Add "Groupes", CopieGroupes
    Nouveau.Add "Tailles", CopieTailles

    'Enregistrer les informations générales
    Nouveau.Add "NbGroupes", NbGroupesCrees
    Nouveau.Add "NbEtudiants", NbEtudiants
    Nouveau.Add "Resume", ConstruireRecapitulatif()

    'Ajouter à l'historique
    HistoriqueTirages.Add Nouveau

    TirageActuel = HistoriqueTirages.Count

End Sub
Public Sub AfficherTirageHistorique(ByVal NumeroTirage As Long)

    Dim DonneesTirage As Object
    Dim GroupesTirage As Variant
    Dim TaillesTirage As Variant
    Dim i As Long, j As Long

    If HistoriqueTirages Is Nothing Then Exit Sub
    If NumeroTirage < 1 Or NumeroTirage > HistoriqueTirages.Count Then
        Exit Sub
    End If
    Set DonneesTirage = HistoriqueTirages(NumeroTirage)
    GroupesTirage = DonneesTirage("Groupes")
    TaillesTirage = DonneesTirage("Tailles")
    With UF_Tirage.ListTirage
        .Clear
        .ColumnCount = 2
        .ColumnWidths = "75 pt;180 pt"
    End With
    RemplirListeTirage UF_Tirage.ListTirage, DonneesTirage
    UF_Tirage.LabResume.Caption = _
        DonneesTirage("Resume") & vbCrLf & _
        "Tirage consulté : " & NumeroTirage
    TirageActuel = NumeroTirage
End Sub
Public Sub ExporterTirage(ByVal Numero As Long)

    Dim Donnees As Object
    Dim GroupesTirage As Variant
    Dim Tailles As Variant

    Dim Classeur As Workbook
    Dim Feuille As Worksheet

    Dim Chemin As Variant
    Dim TypeExport As Long
    Dim i As Long, j As Long
    Dim Ligne As Long

    Dim WordApp As Object
    Dim WordDoc As Object

    If HistoriqueTirages Is Nothing Then Exit Sub
    If Numero < 1 Or Numero > HistoriqueTirages.Count Then Exit Sub
    Set Donnees = HistoriqueTirages(Numero)
    GroupesTirage = Donnees("Groupes")
    Tailles = Donnees("Tailles")
    Chemin = Application.GetSaveAsFilename( _
        InitialFileName:=Donnees("Nom"), _
        FileFilter:="Classeur Excel (*.xlsx),*.xlsx," & _
                    "Document PDF (*.pdf),*.pdf," & _
                    "Document Word (*.docx),*.docx", _
        FilterIndex:=1)
    If VarType(Chemin) = vbBoolean Then Exit Sub
    TypeExport = 1
    If LCase$(Right$(CStr(Chemin), 4)) = ".pdf" Then
        TypeExport = 2
    ElseIf LCase$(Right$(CStr(Chemin), 5)) = ".docx" Then
        TypeExport = 3
    ElseIf LCase$(Right$(CStr(Chemin), 5)) <> ".xlsx" Then
        Chemin = CStr(Chemin) & ".xlsx"
    End If
    If Dir(CStr(Chemin)) <> "" Then
        If MsgBox("Ce fichier existe déjà. Voulez-vous le remplacer ?", _
                  vbYesNo + vbQuestion, "Confirmation") = vbNo Then
            Exit Sub
        End If
        Kill CStr(Chemin)
    End If
    ' Création du tableau temporaire
    Set Classeur = Workbooks.Add(xlWBATWorksheet)
    Set Feuille = Classeur.Worksheets(1)
    Feuille.Name = "Résultats"
    Feuille.Cells(1, 1).Value = "Groupe"
    Feuille.Cells(1, 2).Value = "Étudiant"
    Ligne = 2
    For i = 1 To Donnees("NbGroupes")
        For j = 1 To Tailles(i)
            Feuille.Cells(Ligne, 1).Value = "Groupe " & i
            Feuille.Cells(Ligne, 2).Value = GroupesTirage(i, j, 4)
            Ligne = Ligne + 1
        Next j
    Next i
    Feuille.Rows(1).Font.Bold = True
    Feuille.Columns("A:B").AutoFit
    ' Exportation selon le format choisi
    Select Case TypeExport
        Case 1
            Classeur.SaveAs Filename:=CStr(Chemin), _
                            FileFormat:=xlOpenXMLWorkbook
            Classeur.Close SaveChanges:=False
        Case 2
            Feuille.PageSetup.Orientation = xlPortrait
            Classeur.ExportAsFixedFormat _
                Type:=xlTypePDF, _
                Filename:=CStr(Chemin)
            Classeur.Close SaveChanges:=False
        Case 3
            Classeur.Close SaveChanges:=False
            Set WordApp = CreateObject("Word.Application")
            Set WordDoc = WordApp.Documents.Add
            WordApp.Visible = False
            With WordApp.Selection
                .Font.Bold = True
                .TypeText Donnees("Nom")
                .TypeParagraph
                .Font.Bold = False
                .TypeParagraph
                For i = 1 To Donnees("NbGroupes")
                    .Font.Bold = True
                    .TypeText "Groupe " & i
                    .TypeParagraph
                    .Font.Bold = False
                    For j = 1 To Tailles(i)
                        .TypeText GroupesTirage(i, j, 4)
                        .TypeParagraph
                    Next j
                    .TypeParagraph
                Next i
            End With
            WordDoc.SaveAs2 CStr(Chemin), 16
            WordDoc.Close
            WordApp.Quit
            Set WordDoc = Nothing
            Set WordApp = Nothing
    End Select
    MsgBox "Le tirage a été exporté avec succès.", _
           vbInformation, "Exportation"
End Sub
Public Function EncoderTexte(ByVal Texte As String) As String

    Texte = Replace(Texte, "%", "%25")
    Texte = Replace(Texte, vbCrLf, "%0D%0A")
    Texte = Replace(Texte, vbCr, "%0D")
    Texte = Replace(Texte, vbLf, "%0A")
    Texte = Replace(Texte, "|", "%7C")

    EncoderTexte = Texte

End Function

Public Sub EcrireLigne(ByVal Fichier As Integer, _
                       ByVal Etiquette As String, _
                       ByVal Valeur As String)

    Print #Fichier, Etiquette & "|" & EncoderTexte(Valeur)

End Sub

Public Sub SauvegarderSession(ByVal Chemin As String, _
                              ByVal NomSession As String, _
                              ByVal Description As String)

    Dim Fichier As Integer
    Dim i As Long, j As Long, k As Long
    Dim Tirage As Object
    Dim GroupesTirage As Variant
    Dim TaillesTirage As Variant

    On Error GoTo GestionErreur

    Fichier = FreeFile
    Open Chemin For Output As #Fichier

    EcrireLigne Fichier, "VERSION", "1"
    EcrireLigne Fichier, "NOM_SESSION", NomSession
    EcrireLigne Fichier, "DESCRIPTION", Description

    EcrireLigne Fichier, "CHEMIN_SOURCE", CheminFichier
    EcrireLigne Fichier, "NB_LIGNES", CStr(NbLignes)
    EcrireLigne Fichier, "NB_COLONNES", CStr(NbColonnes)
    EcrireLigne Fichier, "NB_ETUDIANTS", CStr(NbEtudiants)
    EcrireLigne Fichier, "AVEC_PRENOM", CStr(AvecColonnePrenom)

    EcrireLigne Fichier, "MODE_CONSTITUTION", ModeConstitution
    EcrireLigne Fichier, "VALEUR_CONSTITUTION", CStr(ValeurConstitution)
    EcrireLigne Fichier, "CHOIX_REPARTITION", ChoixRepartition
    EcrireLigne Fichier, "NB_GROUPES", CStr(NbGroupesCrees)

    ' Données importées
    EcrireLigne Fichier, "DONNEES_IMPORT_START", ""

    If IsArray(DonneesImportees) Then
        For i = 1 To NbLignes
            For j = 1 To NbColonnes
                EcrireLigne Fichier, "DI", CStr(i) & "|" & _
                    CStr(j) & "|" & TexteSecurise(DonneesImportees(i, j))
            Next j
        Next i
    End If

    EcrireLigne Fichier, "DONNEES_IMPORT_END", ""

    ' Liste définitive des étudiants
    EcrireLigne Fichier, "LISTE_ETUDIANTS_START", ""

    If NbEtudiants > 0 Then
        For i = 1 To NbEtudiants
            For j = 1 To 4
                EcrireLigne Fichier, "ETUDIANT", CStr(i) & "|" & _
                    CStr(j) & "|" & TexteSecurise(ListeEtudiants(i, j))
            Next j
        Next i
    End If

    EcrireLigne Fichier, "LISTE_ETUDIANTS_END", ""

    ' Tailles des groupes
    For i = 1 To NbGroupesCrees
        EcrireLigne Fichier, "TAILLE_GROUPE", CStr(i) & "|" & _
            CStr(TaillesGroupes(i))
    Next i

    ' Groupes du dernier tirage
    EcrireLigne Fichier, "GROUPES_START", ""

    If IsArray(Groupes) Then
        For i = 1 To NbGroupesCrees
            For j = 1 To TaillesGroupes(i)
                For k = 1 To 4
                    EcrireLigne Fichier, "MEMBRE", _
                        CStr(i) & "|" & CStr(j) & "|" & CStr(k) & "|" & _
                        TexteSecurise(Groupes(i, j, k))
                Next k
            Next j
        Next i
    End If

    EcrireLigne Fichier, "GROUPES_END", ""

    ' Historique complet des tirages
    If HistoriqueTirages Is Nothing Then
        EcrireLigne Fichier, "NB_TIRAGES", "0"
    Else
        EcrireLigne Fichier, "NB_TIRAGES", CStr(HistoriqueTirages.Count)

        For i = 1 To HistoriqueTirages.Count

            Set Tirage = HistoriqueTirages(i)

            EcrireLigne Fichier, "TIRAGE", CStr(i)
            EcrireLigne Fichier, "TIRAGE_NOM", Tirage("Nom")
            EcrireLigne Fichier, "TIRAGE_NB_GROUPES", CStr(Tirage("NbGroupes"))
            EcrireLigne Fichier, "TIRAGE_NB_ETUDIANTS", CStr(Tirage("NbEtudiants"))
            EcrireLigne Fichier, "TIRAGE_RESUME", Tirage("Resume")

            GroupesTirage = Tirage("Groupes")
            TaillesTirage = Tirage("Tailles")

            For j = 1 To Tirage("NbGroupes")
                EcrireLigne Fichier, "HISTORIQUE_TAILLE", _
                    CStr(i) & "|" & CStr(j) & "|" & CStr(TaillesTirage(j))

                For k = 1 To TaillesTirage(j)
                    EcrireLigne Fichier, "HISTORIQUE_MEMBRE", _
                        CStr(i) & "|" & CStr(j) & "|" & CStr(k) & "|" & _
                        EncoderTexte(TexteSecurise(GroupesTirage(j, k, 4)))
                Next k
            Next j
        Next i
    End If

    EcrireLigne Fichier, "TIRAGE_ACTUEL", CStr(TirageActuel)
    Close #Fichier
    Exit Sub
GestionErreur:
    On Error Resume Next
    Close #Fichier
    On Error GoTo 0

    Err.Raise Err.Number, "SauvegarderSession", Err.Description
End Sub

Public Function DecoderTexte(ByVal Texte As String) As String

    Texte = Replace(Texte, "%0D%0A", vbCrLf)
    Texte = Replace(Texte, "%0D", vbCr)
    Texte = Replace(Texte, "%0A", vbLf)
    Texte = Replace(Texte, "%7C", "|")
    Texte = Replace(Texte, "%25", "%")

    DecoderTexte = Texte

End Function


' Récupérer le premier champ avant le séparateur |
Public Function PrendreChamp(ByRef Texte As String) As String

    Dim Position As Long
    Position = InStr(1, Texte, "|")
    If Position = 0 Then
        PrendreChamp = Texte
        Texte = ""
    Else
        PrendreChamp = Left$(Texte, Position - 1)
        Texte = Mid$(Texte, Position + 1)
    End If
End Function


' Rechercher un étudiant dans la liste définitive
Public Function TrouverEtudiant(ByVal Identite As String) As Long

    Dim i As Long
    TrouverEtudiant = 0
    For i = 1 To NbEtudiants
        If CStr(ListeEtudiants(i, 4)) = Identite Then
            TrouverEtudiant = i
            Exit Function
        End If
    Next i
End Function


Public Sub ChargerSession(ByVal Chemin As String)

    Dim Fichier As Integer
    Dim FichierOuvert As Boolean

    Dim Ligne As String
    Dim Etiquette As String
    Dim Valeur As String
    Dim Reste As String

    Dim i As Long, j As Long, k As Long
    Dim IndexTirage As Long
    Dim IndexGroupe As Long
    Dim IndexMembre As Long
    Dim MaxTaille As Long
    Dim LigneEtudiant As Long

    Dim Version As String

    Dim DicoHistorique As Object
    Dim Tirage As Object
    Dim DicoTailles As Object
    Dim DicoMembres As Object

    Dim GroupesTirage As Variant
    Dim TaillesTirage As Variant

    Dim Identite As String

    On Error GoTo GestionErreur

  ' Nettoyer les anciennes données avant le chargement
DonneesImportees = Empty
ListeEtudiants = Empty
Groupes = Empty
Erase TaillesGroupes

NbLignes = 0
NbColonnes = 0
NbEtudiants = 0
NbGroupesCrees = 0

TirageActuel = 0
CheminFichier = ""
ModeConstitution = ""
ChoixRepartition = ""
ValeurConstitution = 0

AvecColonnePrenom = False
    ' Initialiser les variables de session
    Set HistoriqueTirages = New Collection
    Set DicoHistorique = CreateObject("Scripting.Dictionary")
    NomSessionOuverte = ""
    DescriptionSessionOuverte = ""
    Set DicoHistorique = CreateObject("Scripting.Dictionary")
    ' Ouvrir le fichier
    Fichier = FreeFile
    Open Chemin For Input As #Fichier
    FichierOuvert = True
    ' Lire chaque ligne du fichier
    Do While Not EOF(Fichier)
        Line Input #Fichier, Ligne
        If Len(Ligne) > 0 Then
            ' Séparer l'étiquette de sa valeur
            i = InStr(1, Ligne, "|")
            If i > 0 Then
                Etiquette = Left$(Ligne, i - 1)
                Valeur = Mid$(Ligne, i + 1)
                ' Décodage du niveau extérieur
                Valeur = DecoderTexte(Valeur)
                Select Case Etiquette
                    Case "VERSION"
                        Version = Valeur
                    Case "NOM_SESSION"
                        NomSessionOuverte = Valeur
                    Case "DESCRIPTION"
                        DescriptionSessionOuverte = Valeur
                    Case "CHEMIN_SOURCE"
                        CheminFichier = Valeur
                    Case "NB_LIGNES"
                        NbLignes = CLng(Valeur)
                    Case "NB_COLONNES"
                        NbColonnes = CLng(Valeur)
                    Case "NB_ETUDIANTS"
                        NbEtudiants = CLng(Valeur)
                    Case "AVEC_PRENOM"
                        AvecColonnePrenom = CBool(Valeur)
                    Case "MODE_CONSTITUTION"
                        ModeConstitution = Valeur
                    Case "VALEUR_CONSTITUTION"
                        ValeurConstitution = CLng(Valeur)
                    Case "CHOIX_REPARTITION"
                        ChoixRepartition = Valeur
                    Case "NB_GROUPES"
                        NbGroupesCrees = CLng(Valeur)
                        If NbGroupesCrees > 0 Then
                            ReDim TaillesGroupes(1 To NbGroupesCrees)
                        End If
                    Case "DI"
                        Reste = Valeur
                        i = CLng(PrendreChamp(Reste))
                        j = CLng(PrendreChamp(Reste))
                        If i >= 1 And i <= NbLignes _
                           And j >= 1 And j <= NbColonnes Then
                            If Not IsArray(DonneesImportees) Then
                                ReDim DonneesImportees(1 To NbLignes, _
                                                       1 To NbColonnes)
                            End If
                            DonneesImportees(i, j) = Reste
                        End If
                    Case "ETUDIANT"
                        Reste = Valeur
                        i = CLng(PrendreChamp(Reste))
                        j = CLng(PrendreChamp(Reste))
                        If i >= 1 And i <= NbEtudiants _
                           And j >= 1 And j <= 4 Then
                            If Not IsArray(ListeEtudiants) Then
                                ReDim ListeEtudiants(1 To NbEtudiants, 1 To 4)
                            End If
                            ListeEtudiants(i, j) = Reste
                        End If
                    Case "TAILLE_GROUPE"
                        Reste = Valeur
                        i = CLng(PrendreChamp(Reste))
                        j = CLng(PrendreChamp(Reste))
                        If i >= 1 And i <= NbGroupesCrees Then
                            TaillesGroupes(i) = j
                        End If
                    Case "GROUPES_START"
                        MaxTaille = 1
                        For i = 1 To NbGroupesCrees
                            If TaillesGroupes(i) > MaxTaille Then
                                MaxTaille = TaillesGroupes(i)
                            End If
                        Next i
                        If NbGroupesCrees > 0 Then
                            ReDim Groupes(1 To NbGroupesCrees, _
                                          1 To MaxTaille, 1 To 4)
                        End If
                    Case "MEMBRE"
                        Reste = Valeur
                        i = CLng(PrendreChamp(Reste))
                        j = CLng(PrendreChamp(Reste))
                        k = CLng(PrendreChamp(Reste))
                        If i >= 1 And i <= NbGroupesCrees _
                           And j >= 1 And j <= TaillesGroupes(i) _
                           And k >= 1 And k <= 4 Then
                            Groupes(i, j, k) = Reste
                        End If
                    Case "TIRAGE"
                        IndexTirage = CLng(Valeur)

                        Set Tirage = CreateObject("Scripting.Dictionary")
                        Set DicoTailles = CreateObject("Scripting.Dictionary")
                        Set DicoMembres = CreateObject("Scripting.Dictionary")
                        Tirage.Add "Tailles", DicoTailles
                        Tirage.Add "Membres", DicoMembres
                        DicoHistorique.Add CStr(IndexTirage), Tirage
                    Case "TIRAGE_NOM"
                        Tirage("Nom") = Valeur
                    Case "TIRAGE_NB_GROUPES"
                        Tirage("NbGroupes") = CLng(Valeur)
                    Case "TIRAGE_NB_ETUDIANTS"
                        Tirage("NbEtudiants") = CLng(Valeur)
                    Case "TIRAGE_RESUME"
                        Tirage("Resume") = Valeur
                    Case "HISTORIQUE_TAILLE"
                        Reste = Valeur
                        IndexTirage = CLng(PrendreChamp(Reste))
                        IndexGroupe = CLng(PrendreChamp(Reste))
                        j = CLng(PrendreChamp(Reste))
                        
                        Set Tirage = DicoHistorique(CStr(IndexTirage))
                        Set DicoTailles = Tirage("Tailles")
                        DicoTailles(CStr(IndexGroupe)) = j

                    Case "HISTORIQUE_MEMBRE"
                        Reste = Valeur
                        IndexTirage = CLng(PrendreChamp(Reste))
                        IndexGroupe = CLng(PrendreChamp(Reste))
                        IndexMembre = CLng(PrendreChamp(Reste))

                        ' Le membre de l'historique a été encodé
                        ' une deuxième fois lors de la sauvegarde.
                        Identite = DecoderTexte(Reste)

                        Set Tirage = DicoHistorique(CStr(IndexTirage))
                        Set DicoMembres = Tirage("Membres")
                        DicoMembres(CStr(IndexGroupe) & "|" & _
                                    CStr(IndexMembre)) = Identite
                    Case "TIRAGE_ACTUEL"
                        TirageActuel = CLng(Valeur)
                End Select
            End If
        End If
    Loop
    Close #Fichier
    FichierOuvert = False
    ' Vérifier la version du fichier
    If Version <> "1" Then
        Err.Raise vbObjectError + 1000, "ChargerSession", _
                  "La version du fichier de session est inconnue ou incompatible."
    End If
    ' Reconstruire l'historique des tirages
    Set HistoriqueTirages = New Collection

    ' Index des identites : recherche directe au lieu de parcourir la liste
    Dim DicoId As Object
    Dim Mi As Long
    Dim CleId As String
    Set DicoId = CreateObject("Scripting.Dictionary")
    For Mi = 1 To NbEtudiants
        CleId = CStr(ListeEtudiants(Mi, 4))
        If Not DicoId.Exists(CleId) Then DicoId.Add CleId, Mi
    Next Mi

    For i = 1 To DicoHistorique.Count
        Set Tirage = DicoHistorique(CStr(i))
        Set DicoTailles = Tirage("Tailles")
        Set DicoMembres = Tirage("Membres")
        MaxTaille = 1
        For j = 1 To CLng(Tirage("NbGroupes"))
            If DicoTailles.Exists(CStr(j)) Then
                If CLng(DicoTailles(CStr(j))) > MaxTaille Then
                    MaxTaille = CLng(DicoTailles(CStr(j)))
                End If
            End If
        Next j
        
        ReDim GroupesTirage(1 To CLng(Tirage("NbGroupes")), _
                            1 To MaxTaille, 1 To 4)
        ReDim TaillesTirage(1 To CLng(Tirage("NbGroupes")))
        For j = 1 To CLng(Tirage("NbGroupes"))
            If DicoTailles.Exists(CStr(j)) Then
                TaillesTirage(j) = CLng(DicoTailles(CStr(j)))
            Else
                TaillesTirage(j) = 0
            End If

            For k = 1 To TaillesTirage(j)
                If DicoMembres.Exists(CStr(j) & "|" & CStr(k)) Then
                    Identite = CStr(DicoMembres(CStr(j) & "|" & CStr(k)))
                    GroupesTirage(j, k, 4) = Identite
                    ' Retrouver les autres informations
                    LigneEtudiant = 0
                    If DicoId.Exists(Identite) Then LigneEtudiant = DicoId(Identite)
                    If LigneEtudiant > 0 Then
                        GroupesTirage(j, k, 1) = ListeEtudiants(LigneEtudiant, 1)
                        GroupesTirage(j, k, 2) = ListeEtudiants(LigneEtudiant, 2)
                        GroupesTirage(j, k, 3) = ListeEtudiants(LigneEtudiant, 3)
                    End If
                End If
            Next k
        Next j
        Tirage("Groupes") = GroupesTirage
        Tirage("Tailles") = TaillesTirage
        HistoriqueTirages.Add Tirage
    Next i
    Exit Sub
GestionErreur:
    If FichierOuvert Then
        Close #Fichier
    End If
    Err.Raise Err.Number, "ChargerSession", Err.Description
End Sub
Public Sub QuitterApplication()
  Unload UF_Acceuil
  ThisWorkbook.Activate
End Sub


''==========================================================
' THEME GRAPHIQUE DES FORMULAIRES (style "cartes bleues")
' Appelé au début de UserForm_Initialize de chaque formulaire.
' Aucun contrôle n'est déplacé : seules les couleurs, polices,
' bordures et icônes des boutons sont modifiées.
'==========================================================
Public Sub AppliquerTheme(ByVal Frm As Object)

    Dim Ctrl As Object
    Dim Fond As Long, Carte As Long, Marine As Long, Texte As Long
    Dim Bordure As Long, Bouton As Long, Accent As Long
    Dim MinTop As Single
    Dim Bandeau As Object

    Fond = RGB(234, 241, 250)       ' fond du formulaire
    Carte = RGB(255, 255, 255)      ' zones de saisie, listes, cadres
    Marine = RGB(22, 60, 112)       ' titres
    Texte = RGB(33, 43, 54)         ' texte courant
    Bordure = RGB(143, 170, 206)    ' bordures bleu acier
    Bouton = RGB(226, 235, 248)     ' face des boutons
    Accent = RGB(54, 105, 176)      ' fin bandeau du haut

    On Error Resume Next

    Frm.BackColor = Fond
    MinTop = 9999

    For Each Ctrl In Frm.Controls

        If TypeName(Ctrl.Parent) <> "Frame" Then
            If Ctrl.Top < MinTop Then MinTop = Ctrl.Top
        End If

        Select Case TypeName(Ctrl)

            Case "Label"
                If Ctrl.BackColor = &H8000000F Then Ctrl.BackStyle = 0
                If Ctrl.Font.Size >= 14 Then
                    Ctrl.ForeColor = Marine
                    Ctrl.Font.Bold = True
                Else
                    Ctrl.Font.Name = "Segoe UI"
                    If Ctrl.ForeColor = &H80000012 Then Ctrl.ForeColor = Texte
                End If

            Case "CommandButton"
                Ctrl.TakeFocusOnClick = False
                Ctrl.BackColor = Bouton
                HabillerBouton Ctrl

            Case "TextBox", "ComboBox"
                Ctrl.Font.Name = "Segoe UI"
                Ctrl.SpecialEffect = 0
                Ctrl.BorderStyle = 1
                Ctrl.BorderColor = Bordure
                Ctrl.ForeColor = Texte
                If Ctrl.Locked Then
                    Ctrl.BackColor = RGB(238, 243, 250)
                Else
                    Ctrl.BackColor = Carte
                End If

            Case "ListBox"
                Ctrl.Font.Name = "Segoe UI"
                Ctrl.SpecialEffect = 0
                Ctrl.BorderStyle = 1
                Ctrl.BorderColor = Bordure
                Ctrl.ForeColor = Texte
                Ctrl.BackColor = Carte

            Case "SpinButton"
                Ctrl.BackColor = Bouton
                Ctrl.ForeColor = Marine

            Case "OptionButton", "CheckBox"
                Ctrl.Font.Name = "Segoe UI"
                If Ctrl.BackColor = &H8000000F Then Ctrl.BackStyle = 0
                If Ctrl.ForeColor = &H80000012 Then Ctrl.ForeColor = Texte

            Case "Frame"
                Ctrl.Font.Name = "Segoe UI"
                Ctrl.Font.Bold = True
                Ctrl.BackColor = Carte
                Ctrl.ForeColor = Marine
                Ctrl.SpecialEffect = 0
                Ctrl.BorderStyle = 1
                Ctrl.BorderColor = Bordure

        End Select
    Next Ctrl

    ' Fin bandeau d'accent en haut (seulement s'il y a de la place)
    If MinTop >= 8 Then
        Set Bandeau = Frm.Controls.Add("Forms.Label.1", "LabBandeauTheme", True)
        If Not Bandeau Is Nothing Then
            Bandeau.Caption = ""
            Bandeau.BackStyle = 1
            Bandeau.BackColor = Accent
            Bandeau.Move 0, 0, Frm.InsideWidth, 4
        End If
    End If

End Sub

'==========================================================
' ICONE ET COULEUR D'UN BOUTON SELON SON NOM
' Peut être rappelée après un changement de Caption
'==========================================================
Public Sub HabillerBouton(ByVal Btn As Object)

    Dim Nom As String
    Dim Texte As String
    Dim Glyphe As String
    Dim Couleur As Long

    Const COUL_NEUTRE As Long = 5254168    ' RGB(24, 44, 80)  : bleu marine
    Const COUL_POSITIF As Long = 3959064   ' RGB(24, 105, 60) : vert
    Const COUL_DANGER As Long = 2500272    ' RGB(176, 38, 38) : rouge

    On Error Resume Next

    Nom = Btn.Name
    Texte = Btn.Caption

    ' Retirer une icône déjà posée (symbole + 2 espaces)
    If Len(Texte) > 3 Then
        If Mid$(Texte, 2, 2) = "  " And Abs(AscW(Left$(Texte, 1))) > 255 Then
            Texte = Mid$(Texte, 4)
        End If
    End If

    Couleur = COUL_NEUTRE
    Glyphe = ""

    Select Case True
        Case Nom Like "CmdQuitter*", Nom Like "CmdSupprimer*"
            Glyphe = ChrW(&H2716):  Couleur = COUL_DANGER
        Case Nom Like "CmdAnnuler*", Nom Like "CmdFermer*"
            Glyphe = ChrW(&H2716)
        Case Nom Like "CmdRetour*"
            Glyphe = ChrW(&H25C0)
        Case Nom Like "CmdNouvelleSession*"
            Glyphe = ChrW(&H25B6):  Couleur = COUL_POSITIF
        Case Nom Like "CmdOuvrirUneSession*"
            Glyphe = ChrW(&H25B8)
        Case Nom Like "CmdRenommer*"
            Glyphe = ChrW(&H270E)
        Case Nom Like "CmdConsulter*"
            Glyphe = ChrW(&H25C9)
        Case Nom Like "CmdNouveauTirage*", Nom Like "CmdNouvelleListe*"
            Glyphe = ChrW(&H21BB)
        Case Nom Like "CmdValider*", Nom Like "CmdImporter*", _
             Nom Like "CmdContinuer*", Nom Like "CmdCorriger*", _
             Nom Like "CmdEnregistrer*", Nom Like "CmdExporter*", _
             Nom Like "CmdOuvrir*"
            Glyphe = ChrW(&H2714):  Couleur = COUL_POSITIF
    End Select

    Btn.Font.Name = "Segoe UI Symbol"
    Btn.ForeColor = Couleur
    If Len(Glyphe) > 0 Then
        Btn.Caption = Glyphe & "  " & Texte
    Else
        Btn.Caption = Texte
    End If

End Sub

'==========================================================
' ETAT D'UN BOUTON (actif / inactif) EN CONSERVANT LE THEME
'==========================================================
Public Sub DefinirEtatBouton(ByVal Btn As Object, ByVal Actif As Boolean)

    Dim P As Variant

    If Actif Then
        If InStr(Btn.Tag, "|") > 0 Then
            P = Split(Btn.Tag, "|")
            Btn.BackColor = CLng(P(0))
            Btn.ForeColor = CLng(P(1))
            Btn.Tag = ""
        End If
        Btn.Enabled = True
    Else
        If InStr(Btn.Tag, "|") = 0 Then
            Btn.Tag = Btn.BackColor & "|" & Btn.ForeColor
        End If
        Btn.BackColor = RGB(220, 225, 232)
        Btn.ForeColor = RGB(135, 144, 158)
        Btn.Enabled = False
    End If

End Sub

'==========================================================
' BARRE DE PROGRESSION (creee dynamiquement au bas du formulaire)
'==========================================================
Private Function ControleProgression(ByVal Frm As Object, _
                                     ByVal Nom As String) As Object

    Dim Ctrl As Object

    On Error Resume Next
    Set Ctrl = Frm.Controls(Nom)
    On Error GoTo 0

    If Ctrl Is Nothing Then
        Set Ctrl = Frm.Controls.Add("Forms.Label.1", Nom, True)
    End If

    Set ControleProgression = Ctrl

End Function

Public Sub ProgressionDemarrer(ByVal Frm As Object, ByVal Texte As String)

    Dim Haut0 As Single
    Dim Larg As Single
    Dim Accent As Long, Texte2 As Long
    Dim C As Object

    Accent = RGB(31, 78, 140)
    Texte2 = RGB(33, 43, 54)

    ExportationEnCours = True
    m_DernierPct = -1
    m_DernierTexte = ""

    m_HauteurInitiale = Frm.Height
    Haut0 = Frm.InsideHeight
    Frm.Height = Frm.Height + 50
    Larg = Frm.InsideWidth - 24

    Set C = ControleProgression(Frm, "pgTexte")
    With C
        .Move 12, Haut0 + 4, Larg - 60, 14
        .Font.Name = "Segoe UI"
        .Font.Size = 9
        .ForeColor = Texte2
        .BackStyle = 0
        .Caption = Texte
        .Visible = True
    End With

    Set C = ControleProgression(Frm, "pgPct")
    With C
        .Move 12 + Larg - 56, Haut0 + 4, 56, 14
        .Font.Name = "Segoe UI"
        .Font.Size = 9
        .Font.Bold = True
        .ForeColor = Accent
        .BackStyle = 0
        .TextAlign = 3
        .Caption = "0 %"
        .Visible = True
    End With

    Set C = ControleProgression(Frm, "pgPiste")
    With C
        .Move 12, Haut0 + 22, Larg, 16
        .Caption = ""
        .BackStyle = 1
        .BackColor = RGB(222, 228, 237)
        .BorderStyle = 1
        .BorderColor = RGB(176, 188, 204)
        .Visible = True
    End With

    Set C = ControleProgression(Frm, "pgBarre")
    With C
        .Move 13, Haut0 + 23, 1, 14
        .Caption = ""
        .BackStyle = 1
        .BackColor = RGB(46, 160, 67)
        .Visible = False
    End With

    Frm.Repaint
    DoEvents

End Sub

Public Sub ProgressionMettreAJour(ByVal Frm As Object, ByVal Fait As Long, _
                                  ByVal Total As Long, ByVal Texte As String)

    Dim Pct As Long
    Dim Larg As Single

    If Total < 1 Then Total = 1
    If Fait < 0 Then Fait = 0
    If Fait > Total Then Fait = Total

    Pct = CLng(100 * Fait / Total)

    If Pct = m_DernierPct And Texte = m_DernierTexte Then Exit Sub
    m_DernierPct = Pct
    m_DernierTexte = Texte

    Larg = (Frm.Controls("pgPiste").Width - 2) * Pct / 100

    With Frm.Controls("pgBarre")
        If Larg >= 1 Then
            .Width = Larg
            .Visible = True
        Else
            .Visible = False
        End If
                .BackColor = RGB(46, 160, 67)
    End With

    Frm.Controls("pgPct").Caption = Pct & " %"
    Frm.Controls("pgTexte").Caption = Texte

    Frm.Repaint
    DoEvents

End Sub

Public Sub ProgressionTerminer(ByVal Frm As Object)

    On Error Resume Next

    Frm.Controls("pgTexte").Visible = False
    Frm.Controls("pgPct").Visible = False
    Frm.Controls("pgPiste").Visible = False
    Frm.Controls("pgBarre").Visible = False

    If m_HauteurInitiale > 0 Then Frm.Height = m_HauteurInitiale
    m_HauteurInitiale = 0

    ExportationEnCours = False

End Sub


'==========================================================
' Remplit une ListBox (2 colonnes : groupe / etudiant) en UNE seule
' affectation de tableau au lieu d'un AddItem par etudiant
'==========================================================
Public Sub RemplirListeTirage(ByVal Liste As Object, ByVal Donnees As Object)

    Dim G As Variant
    Dim T As Variant
    Dim Tableau() As Variant
    Dim i As Long, j As Long
    Dim n As Long, L As Long
    Dim NomGroupe As String

    G = Donnees("Groupes")
    T = Donnees("Tailles")

    For i = 1 To Donnees("NbGroupes")
        n = n + T(i)
    Next i

    If n = 0 Then Exit Sub

    ReDim Tableau(0 To n - 1, 0 To 1)

    For i = 1 To Donnees("NbGroupes")
        NomGroupe = "Groupe " & i
        For j = 1 To T(i)
            Tableau(L, 0) = NomGroupe
            Tableau(L, 1) = G(i, j, 4) & ""
            L = L + 1
        Next j
    Next i

    Liste.List = Tableau

End Sub


Public Sub ReinitialiserSession(ByVal FormulaireAConserver As String)

    Dim i As Long
    Dim F As Object
    Dim Feuille As Worksheet
    Dim AnciennesAlertes As Boolean

    ' --- Données ---
    DonneesImportees = Empty
    ListeEtudiants = Empty
    ListeAnomalies = Empty
    Groupes = Empty
    Erase TaillesGroupes

    NbLignes = 0
    NbColonnes = 0
    NbEtudiants = 0
    NbEtudiantsAnomalies = 0
    NbDoublons = 0
    NbLignesVides = 0
    NbNomsManquants = 0
    NbPrenomsManquants = 0
    NbAnomalies = 0

    NbGroupesCrees = 0
    ModeConstitution = ""
    ValeurConstitution = 0
    ChoixRepartition = ""

    TirageActuel = 0
    Set HistoriqueTirages = New Collection

    ListeChargee = False
    AvecColonnePrenom = False
    CheminFichier = ""
    NomSessionOuverte = ""
    DescriptionSessionOuverte = ""

    ' --- Feuille temporaire de correction ---
    On Error Resume Next
    Set Feuille = ThisWorkbook.Worksheets("Tmp_Correction")
    On Error GoTo 0

    If Not Feuille Is Nothing Then
        AnciennesAlertes = Application.DisplayAlerts
        Application.DisplayAlerts = False
        Feuille.Delete
        Application.DisplayAlerts = AnciennesAlertes
    End If

    ' --- Formulaires encore chargés (cachés) ---
    For i = UserForms.Count - 1 To 0 Step -1
        Set F = UserForms(i)
        If F.Name <> FormulaireAConserver Then Unload F
    Next i

End Sub
