'--------------------------------------------------------------------------------------------------------
'
'                                       Generateur Livrables SLI
'                                       Module G_SIRUS_Regles
'                                       Developpement : LE LARGE Thomas (LGM/Alstom)
'                                       SIRUS - Phase 2 : regles en dur (D1)
'                                       Pas de mini-langage : Select Case par (Table, ColonneBdD).
'                                       Juin 2026
'
'--------------------------------------------------------------------------------------------------------
Option Explicit
Option Compare Text

' =========================================================================
' CACHES PRIVES
' =========================================================================
' Cache des projets connus en ProjetSLI (BdD TRAVAIL). Chargement paresseux
' au 1er appel, reset via SIRUS_ResetCacheProjetsSLI (a appeler apres un
' refresh BdD ou re-import config). Cle = Nom projet en UCase trim.
Private projetsSLI_Cache As Object   ' Scripting.Dictionary

' =========================================================================
' API publique
' =========================================================================
'
' Les regles SIRUS sont evaluees a partir de la ligne courante en cours
' d'analyse, materialisee par un Dictionary {ColonneBdD -> valeur} (passe
' en parametre 'ligne'). Cela permet aux regles d'inspecter les autres
' champs de la meme ligne (ex. NodeType pour conditionner l'obligation
' d'un Prix SPARE manuel).
'
' Deux fonctions :
'   - SIRUS_RegleObligatoire : True si le champ DOIT etre rempli sur cette
'     ligne (regle conditionnelle - les "Obligatoire = Oui" du config sont
'     deja gerees en amont par G_SIRUS_Analyse).
'   - SIRUS_RegleAlerte : "" si pas d'alerte, sinon libelle a afficher dans
'     la colonne Statut. Sert aux coherences metier (ex. MTBF intrinseque
'     vide et MotifNonApplicabilite vide).
'
' Les regles sont rangees dans des Select Case par (Table | ColonneBdD).
' Pour ajouter une regle :
'   1. Identifier la table et la ColonneBdD exacte (cf. SIRUS_Config).
'   2. Ajouter un Case "<Table>|<ColonneBdD>" dans la bonne fonction.
'   3. Documenter dans un commentaire la regle metier verrouillee.

Public Function SIRUS_RegleObligatoire(ByVal sTable As String, _
                                       ByVal sColonneBdD As String, _
                                       ByRef ligne As Object) As Boolean
    ' Renvoie True si le champ est obligatoire pour cette ligne.
    ' ligne : Dictionary {ColonneBdD -> valeur} de la ligne en cours.

    ' ----------------- Produit -----------------
    ' Matrice MeQ Produit v0.3 (2026-12-23) : cf. EstObligatoire_Produit.
    If sTable = "Produit" Then
        SIRUS_RegleObligatoire = EstObligatoire_Produit(sColonneBdD, ligne)
        Exit Function
    End If

    ' ----------------- TachesATM -----------------
    ' Matrice MeQ TachesATM (refonte 2026-12-23) : cf. EstObligatoire_TachesATM.
    If sTable = "TachesATM" Then
        SIRUS_RegleObligatoire = EstObligatoire_TachesATM(sColonneBdD, ligne)
        Exit Function
    End If

    ' ----------------- EMMST -----------------
    ' Matrice MeQ EMMST (2026-12-23) : cf. EstObligatoire_EMMST.
    If sTable = "EMMST" Then
        SIRUS_RegleObligatoire = EstObligatoire_EMMST(sColonneBdD, ligne)
        Exit Function
    End If

    Select Case sTable & "|" & sColonneBdD

        ' ----------------- TachesATM -----------------
        ' Regles deplacees dans EstObligatoire_TachesATM (routage en tete
        ' de fonction, refonte 2026-12-23).

        ' ----------------- InfoATM -----------------
        ' TODO Phase 2.1 : Plan, Reparabilite, Poids, Temps generique
        '   (en grande partie deja Obligatoire=Oui en config).

        ' ----------------- EMMST -----------------
        ' Regles dans EstObligatoire_EMMST (routage en tete de fonction, 2026-12-23).

        ' ----------------- ProjetSLI -----------------
        ' TODO Phase 2.1 : interlocuteurs DL obligatoires selon scope, etc.

        ' ----------------- ProjetASL -----------------
        Case "ProjetASL|MTBF fonctionnel (h) issu du RAM report projet_PROJETASL"
            ' MTBF fonctionnel obligatoire post-CGR (controle metier deja
            ' present dans Main_ATM via gate). En SIRUS on retourne True
            ' systematiquement : le moteur doit toujours pousser pour la
            ' completude (l'utilisateur peut commenter dans le ticket
            ' ATMAP si justification).
            SIRUS_RegleObligatoire = True

        Case "ProjetASL|Prix repair (DEVISE du projet (SLI))_PROJETASL", _
             "ProjetASL|Lead time REPAIR (jours)_PROJETASL"
            ' Prix Repair + Lead time Repair : obligatoires uniquement si
            ' le DTR est un LRU ou un SRU (les autres NodeType n ont pas
            ' de cycle reparation - KIT, VISSERIE, ASSEMBLY, etc.).
            ' Source : regle metier ProjetASL validee Thomas 2026-06-11.
            Dim ntPjAsl As String
            ntPjAsl = UCase$(Trim$(CStr(GetVal(ligne, "Node typed PROJET_PROJETASL"))))
            SIRUS_RegleObligatoire = (ntPjAsl = "LRU" Or ntPjAsl = "SRU")

        Case Else
            ' Defaut : pas de regle conditionnelle definie -> False.
            ' (Les champs Obligatoire=Oui du config sont traites en amont
            '  par SIRUS_AnalyserFeuille, pas par cette fonction.)
            SIRUS_RegleObligatoire = False
    End Select
End Function

Public Function SIRUS_RegleAlerte(ByVal sTable As String, _
                                  ByVal sColonneBdD As String, _
                                  ByRef ligne As Object) As String
    ' Renvoie "" si pas d'alerte, sinon le libelle a afficher dans Statut.

    Select Case sTable & "|" & sColonneBdD

        ' ----------------- Produit -----------------
        ' Note 2026-06-10 : l'ancienne alerte "prix sans date de validite"
        ' a ete retiree apres refonte (champs Date Source = "Non" obligatoire,
        ' libre saisie). A reintroduire au besoin sur les nouveaux noms BdD
        ' une fois "??_DateSourceSpare/Repair_a_definir" remplaces.

        ' ----------------- TachesATM -----------------
        Case "TachesATM|NbOperateurs_TACHEATM"
            ' Alerte si > 4 operateurs : valeur metier rare, a confirmer.
            Dim nbOp As String
            nbOp = CStr(GetVal(ligne, "NbOperateurs_TACHEATM"))
            If IsNumeric(nbOp) Then
                If CDbl(nbOp) > 4 Then
                    SIRUS_RegleAlerte = "Nb operateurs > 4 : valeur a confirmer"
                End If
            End If

        ' ----------------- ProjetASL -----------------
        Case "ProjetASL|MTBF fonctionnel (h) issu du RAM report projet_PROJETASL"
            ' Alerte si MTBF fonctionnel < MTBF intrinseque du Produit
            ' (le RAM report projet doit etre >= valeur datasheet).
            Dim mtbfF As String, mtbfI As String
            mtbfF = CStr(GetVal(ligne, "MTBF fonctionnel (h) issu du RAM report projet_PROJETASL"))
            mtbfI = CStr(GetVal(ligne, "MTBF intrinseque Produit (h) issu de la datasheet _PRODUIT"))
            If IsNumeric(mtbfF) And IsNumeric(mtbfI) Then
                If CDbl(mtbfF) < CDbl(mtbfI) Then
                    SIRUS_RegleAlerte = "MTBF fonctionnel < MTBF intrinseque : verifier RAM report"
                End If
            End If

        Case "ProjetASL|PROJET_PROJETASL"
            ' Alerte si le projet ProjetASL n existe pas dans ProjetSLI.
            ' Critere bloquant a l envoi : impossible de creer un ProjetASL
            ' pour un code projet inconnu en SLI (cf. SIRUS_UI_BtnEnvoyerClick).
            ' Le blocage final est cote envoi, l alerte ici sert au radar UI.
            Dim sProjAsl As String, dictProj As Object
            sProjAsl = Trim$(CStr(GetVal(ligne, "PROJET_PROJETASL")))
            If LenB(sProjAsl) > 0 Then
                Set dictProj = SIRUS_ProjetsSLI()
                If Not dictProj Is Nothing Then
                    If Not dictProj.Exists(UCase$(sProjAsl)) Then
                        SIRUS_RegleAlerte = "Projet inconnu dans ProjetSLI : import impossible"
                    End If
                End If
            End If

        Case Else
            SIRUS_RegleAlerte = ""
    End Select
End Function

' =========================================================================
' SIRUS_ProjetsSLI : cache des projets connus en BdD ProjetSLI
' =========================================================================
' Chargement paresseux au 1er appel. Renvoie un Dictionary {NomProjetUCase
' -> Empty}. Utilise par SIRUS_RegleAlerte (ProjetASL) et par
' SIRUS_UI_BtnEnvoyerClick (blocage envoi). Reset via la sub publique
' SIRUS_ResetCacheProjetsSLI.
Public Function SIRUS_ProjetsSLI() As Object
    If projetsSLI_Cache Is Nothing Then
        Set projetsSLI_Cache = ChargerProjetsSLI()
    End If
    Set SIRUS_ProjetsSLI = projetsSLI_Cache
End Function

Public Sub SIRUS_ResetCacheProjetsSLI()
    Set projetsSLI_Cache = Nothing
End Sub

Private Function ChargerProjetsSLI() As Object
    ' Charge tous les Nom projet de Projet_SLI$ (BdD TRAVAIL) dans un
    ' Dictionary. Retourne Nothing si la connexion echoue (l alerte
    ' projet inconnu sera alors silencieusement skip - on ne casse pas
    ' l analyse).
    '
    ' Pourquoi Projet_SLI (et pas Projet_ASL) ?
    ' ----------------------------------------
    ' La validation metier est : "un ProjetASL ne peut exister que pour
    ' un projet deja declare au niveau SLI". Projet_SLI est la table-mere
    ' (referentiel projet), Projet_ASL est la table-fille (ligne par DTR
    ' rattachee a un projet). C est une integrite referentielle : avant
    ' d ajouter une ligne dans la table-fille, on verifie que la cle existe
    ' dans la table-mere. Donc on liste les projets connus en SLI pour
    ' bloquer toute Creation ProjetASL referencant un projet inconnu.
    Dim dict As Object
    Dim cnx As String
    Dim sql As String
    Dim bOpened As Boolean

    On Error GoTo Sortie

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1   ' TextCompare (case insensitive)

    cnx = Replace(CONNEXION_EXCEL_BDD_TRAVAIL, "UserProfile", Environ$("UserProfile"))
    Call Open_CONN(cnx)
    bOpened = True

    sql = "SELECT [Nom projet_PROJET SLI] FROM [Projet_SLI$] " & _
          "WHERE [Nom projet_PROJET SLI] IS NOT NULL"
    Call open_REQSEL(sql)

    Do While Not REQSEL.EOF
        Dim sNom As String
        sNom = UCase$(Trim$(CStr(REQSEL.Fields(0).Value)))
        If LenB(sNom) > 0 Then
            If Not dict.Exists(sNom) Then dict.Add sNom, Empty
        End If
        REQSEL.MoveNext
    Loop

    Call Close_CONN(cnx)
    Set ChargerProjetsSLI = dict
    Exit Function

Sortie:
    Debug.Print "ChargerProjetsSLI erreur : " & Err.description
    If bOpened Then
        On Error Resume Next
        Call Close_CONN(cnx)
        On Error GoTo 0
    End If
    Set ChargerProjetsSLI = Nothing
End Function

' =========================================================================
' HELPERS PRIVES
' =========================================================================

Private Function GetVal(ByRef ligne As Object, ByVal sColonneBdD As String) As Variant
    ' Lecture safe d'une valeur dans le Dictionary ligne. Renvoie "" si
    ' la colonne n'existe pas (cas des champs ColonneBdD vide du config).
    If ligne Is Nothing Then
        GetVal = ""
    ElseIf ligne.Exists(sColonneBdD) Then
        GetVal = ligne(sColonneBdD)
        If IsNull(GetVal) Then GetVal = ""
    Else
        GetVal = ""
    End If
End Function

Private Function EstNodeTypeIn(ByRef ligne As Object, _
                                ByVal sColonneBdD As String, _
                                ByRef tValeurs As Variant) As Boolean
    ' Test si la valeur du champ NodeType de la ligne est dans tValeurs.
    Dim v As String
    Dim i As Long
    v = UCase$(Trim$(CStr(GetVal(ligne, sColonneBdD))))
    For i = LBound(tValeurs) To UBound(tValeurs)
        If v = UCase$(CStr(tValeurs(i))) Then
            EstNodeTypeIn = True
            Exit Function
        End If
    Next i
    EstNodeTypeIn = False
End Function

' =========================================================================
' EstObligatoire_Produit
' =========================================================================
' Matrice MeQ Produit v0.3 (validee Thomas 2026-12-23) sur 18 champs.
'
' Entrees : sColonneBdD = champ evalue, ligne = Dictionary {ColonneBdD -> valeur}.
' Sortie  : True si le champ est obligatoire pour ce produit.
'
'   - 12 champs toujours obligatoires (aussi en Obligatoire = "Oui" dans le
'     config) : DTR, Designation, Node type, Fournisseur, Reference
'     fournisseur, Motif NA, Drawing number, Reference MUL maintenance,
'     4 champs SPARE.
'   - 3 champs REPAIR : obligatoires sauf si le Node type contient "NR".
'   - MTBF intrinseque, DVL HARD, DVL SOFT : selon le Motif NA
'       OK FULL          -> les trois
'       MTBF + DVL HARD  -> MTBF + DVL HARD
'       MTBF + DVL SOFT  -> MTBF + DVL SOFT
'       MTBF             -> MTBF
'       NA               -> aucun
'       vide / inconnu   -> les trois (le Motif NA est deja compte manquant)
'   - Tout autre champ (dont Motif NA Preventif, sorti du calcul) : False.
Private Function EstObligatoire_Produit(ByVal sColonneBdD As String, ByRef ligne As Object) As Boolean
    ' Nom BdD du Node type construit via ChrW (ellipse U+2026) pour eviter
    ' toute normalisation par l'editeur VBA / re-import du .bas.
    Dim sColNodeType As String
    sColNodeType = "Node type Produit (LRU/SRU" & ChrW(&H2026) & ")_PRODUIT"

    Dim motif As String
    Dim nodeType As String

    Select Case sColonneBdD

        ' --- 12 champs toujours obligatoires ---
        Case "DTR", "Designation_PRODUIT", sColNodeType, _
             "Fournisseur_PRODUIT", _
             "Reference fournisseur_PRODUIT", _
             "MotifNonApplicabilite_PRODUIT", _
             "Drawing number", _
             "Reference MUL maintenance_PRODUIT", _
             "Prix SPARE catalogue a date_PRODUIT", _
             "Dates de validite des prix SPARE connus sur Projet (ASL)_PRODUIT", _
             "MoQ spare catalogue_PRODUIT", _
             "Lead time SPARE catalogue (jours) a date_PRODUIT"
            EstObligatoire_Produit = True

        ' --- 3 champs REPAIR : sauf produit non reparable (Node type contient NR) ---
        Case "Prix REPAIR catalogue a date_PRODUIT", _
             "Dates de validite des prix REPAIR connus sur Projet (ASL)_PRODUIT", _
             "Lead time REPAIR catalogue (jours) a date_PRODUIT"
            nodeType = CStr(GetVal(ligne, sColNodeType))
            EstObligatoire_Produit = (InStr(1, nodeType, "NR", vbTextCompare) = 0)

        ' --- MTBF intrinseque : sauf Motif NA = NA ---
        Case "MTBF intrinseque Produit (h) issu de la datasheet _PRODUIT"
            motif = MotifNA_Normalise(ligne)
            EstObligatoire_Produit = (motif <> "NA")

        ' --- DVL HARD : OK FULL, MTBF + DVL HARD, ou motif vide / inconnu ---
        Case "Duree de vie generique Produit HARDWARE (annee)_PRODUIT"
            motif = MotifNA_Normalise(ligne)
            EstObligatoire_Produit = Not (motif = "NA" Or motif = "MTBF" Or motif = "MTBF+DVLSOFT")

        ' --- DVL SOFT : OK FULL, MTBF + DVL SOFT, ou motif vide / inconnu ---
        Case "Duree de vie generique Produit (annee) SOFTWARE _PRODUIT"
            motif = MotifNA_Normalise(ligne)
            EstObligatoire_Produit = Not (motif = "NA" Or motif = "MTBF" Or motif = "MTBF+DVLHARD")

        Case Else
            EstObligatoire_Produit = False
    End Select
End Function

' Motif NA du produit en majuscules et sans espaces, pour tolerer les
' variantes de saisie ("MTBF + DVL HARD" / "MTBF+DVL HARD") :
'   OKFULL / MTBF+DVLHARD / MTBF+DVLSOFT / MTBF / NA
Private Function MotifNA_Normalise(ByRef ligne As Object) As String
    MotifNA_Normalise = UCase$(Replace(CStr(GetVal(ligne, "MotifNonApplicabilite_PRODUIT")), " ", ""))
End Function

' =========================================================================
' EstObligatoire_TachesATM
' =========================================================================
' Matrice MeQ TachesATM (validee Thomas 2026-12-23). Les 5 champs toujours
' obligatoires (DTR, Langue, Rang, HARD/SOFT, Description) sont en
' Obligatoire = "Oui" dans le config et ne passent pas ici.
'
' Entrees : sColonneBdD = champ evalue, ligne = Dictionary {ColonneBdD -> valeur}
'           de la tache (+ Node type Produit injecte par l'appelant).
' Sortie  : True si le champ est obligatoire pour cette tache.
'
'   - CriteresDimensionnels : si la Description evoque un serrage au couple
'     ou de la visserie (le contenu attendu est controle par
'     SIRUS_RegleConformite).
'   - OutillageSpecifique : Rang 2-1 ou 5-1 ET Node type Produit = SRU.
'   - PiecedeRechangeConsommable : HARD/SOFT = HARD ET Rang 4-1.
'   - NbOperateurs, TempsEstimeHeures : si la Description contient une action
'     (non vide et differente des mentions "a completer par l'integrateur" / NA).
Private Function EstObligatoire_TachesATM(ByVal sColonneBdD As String, ByRef ligne As Object) As Boolean
    Dim desc As String
    Dim rang As String
    Dim nodeType As String

    desc = CStr(GetVal(ligne, "Description_TACHEATM"))
    rang = RangNormalise_TachesATM(ligne)

    Select Case sColonneBdD
        Case "CriteresDimensionnels_TACHEATM"
            EstObligatoire_TachesATM = (DescriptionEvoqueCouple(desc) Or DescriptionEvoqueVisserie(desc))

        Case "OutillageSpecifique_TACHEATM"
            nodeType = UCase$(Trim$(CStr(GetVal(ligne, "Node type Produit (LRU/SRU" & ChrW(&H2026) & ")_PRODUIT"))))
            EstObligatoire_TachesATM = ((rang = "2-1" Or rang = "5-1") And nodeType = "SRU")

        Case "PiecedeRechangeConsommable_TACHEATM"
            EstObligatoire_TachesATM = (UCase$(Trim$(CStr(GetVal(ligne, "HARD/SOFT")))) = "HARD" And rang = "4-1")

        Case "NbOperateurs_TACHEATM", "TempsEstimeHeures_TACHEATM"
            EstObligatoire_TachesATM = DescriptionContientAction(desc)

        Case Else
            EstObligatoire_TachesATM = False
    End Select
End Function

' =========================================================================
' SIRUS_RegleConformite
' =========================================================================
' Controle le CONTENU d'un champ (au-dela de rempli / vide).
' Entrees : sTable, sColonneBdD, ligne = Dictionary {ColonneBdD -> valeur}.
' Sortie  : "" si conforme, sinon le libelle de la non-conformite.
'
' Utilise par SIRUS_MeQLigne (un champ non conforme ne compte pas comme
' rempli ; un champ non obligatoire mais non conforme compte comme un
' critere manque) et par l'analyse de feuille SIRUS (alerte).
'
' Regles TachesATM (validees Thomas 2026-12-23) :
'   - CriteresDimensionnels, si renseigne :
'       * Description evoque un serrage au couple -> doit contenir "N.m"
'       * Description evoque de la visserie -> doit contenir "M" + chiffre (M4)
'   - NbOperateurs, TempsEstimeHeures : doivent etre VIDES si la Description
'     est une mention sans action ("To be completed by integrator",
'     "A completer par l'integrateur", "NA").
Public Function SIRUS_RegleConformite(ByVal sTable As String, _
                                      ByVal sColonneBdD As String, _
                                      ByRef ligne As Object) As String
    Dim sVal As String
    Dim desc As String
    Dim sMsg As String

    SIRUS_RegleConformite = ""
    If sTable <> "TachesATM" Then Exit Function

    sVal = Trim$(CStr(GetVal(ligne, sColonneBdD)))
    If LenB(sVal) = 0 Then Exit Function   ' vide : traite par la regle d'obligation

    desc = CStr(GetVal(ligne, "Description_TACHEATM"))

    Select Case sColonneBdD
        Case "CriteresDimensionnels_TACHEATM"
            If DescriptionEvoqueCouple(desc) Then
                If InStr(1, sVal, "N.m", vbTextCompare) = 0 Then sMsg = "couple attendu en N.m"
            End If
            If DescriptionEvoqueVisserie(desc) Then
                If Not ContientDiametreVis(sVal) Then
                    If LenB(sMsg) > 0 Then sMsg = sMsg & " + "
                    sMsg = sMsg & "diametre de vis attendu (ex. M4)"
                End If
            End If

        Case "NbOperateurs_TACHEATM", "TempsEstimeHeures_TACHEATM"
            If DescriptionEstSansAction(desc) Then sMsg = "doit etre vide (description sans action)"
    End Select

    SIRUS_RegleConformite = sMsg
End Function

' Rang de la tache normalise au format BdD "2-1" (tolere une saisie "2.1").
Private Function RangNormalise_TachesATM(ByRef ligne As Object) As String
    RangNormalise_TachesATM = Replace(Trim$(CStr(GetVal(ligne, "Rang_TACHEATM"))), ".", "-")
End Function

' Retire les accents sur e et normalise l'apostrophe typographique, pour
' comparer des libelles FR saisis avec ou sans accent.
Private Function SansAccentsE(ByVal s As String) As String
    s = Replace(s, ChrW(233), "e")    ' e accent aigu
    s = Replace(s, ChrW(232), "e")    ' e accent grave
    s = Replace(s, ChrW(201), "E")    ' E accent aigu
    s = Replace(s, ChrW(8217), "'")   ' apostrophe typographique
    SansAccentsE = s
End Function

' True si la Description parle d'un serrage au couple (insensible a la casse).
Private Function DescriptionEvoqueCouple(ByVal desc As String) As Boolean
    DescriptionEvoqueCouple = (InStr(1, desc, "Torque Tighten", vbTextCompare) > 0 _
                            Or InStr(1, desc, "Serrer au couple", vbTextCompare) > 0)
End Function

' True si la Description parle de visserie (insensible a la casse).
' "screw" couvre aussi "Unscrew" ; "visser" couvre aussi "Devisser".
Private Function DescriptionEvoqueVisserie(ByVal desc As String) As Boolean
    Dim d As String
    d = SansAccentsE(desc)
    DescriptionEvoqueVisserie = (InStr(1, d, "screw", vbTextCompare) > 0 _
                              Or InStr(1, d, "visser", vbTextCompare) > 0 _
                              Or InStr(1, d, "bolts", vbTextCompare) > 0 _
                              Or InStr(1, d, "elements de fixation", vbTextCompare) > 0 _
                              Or InStr(1, d, "fixing elements", vbTextCompare) > 0)
End Function

' True si la Description est une mention sans action (point final tolere).
Private Function DescriptionEstSansAction(ByVal desc As String) As Boolean
    Dim d As String
    d = UCase$(Trim$(SansAccentsE(desc)))
    If Right$(d, 1) = "." Then d = Trim$(Left$(d, Len(d) - 1))
    DescriptionEstSansAction = (d = "TO BE COMPLETED BY INTEGRATOR" _
                             Or d = "A COMPLETER PAR L'INTEGRATEUR" _
                             Or d = "NA")
End Function

' True si la Description decrit une action : non vide et pas une mention sans action.
Private Function DescriptionContientAction(ByVal desc As String) As Boolean
    If LenB(Trim$(desc)) = 0 Then
        DescriptionContientAction = False
    Else
        DescriptionContientAction = Not DescriptionEstSansAction(desc)
    End If
End Function

' True si s contient un diametre de vis : "M" suivi d'un chiffre (M4, M10x30),
' le M n'etant pas colle a une lettre, un chiffre ou un point (exclut "N.m").
Private Function ContientDiametreVis(ByVal s As String) As Boolean
    Dim i As Long
    Dim c As Long
    Dim cPrec As String

    For i = 1 To Len(s) - 1
        c = AscW(Mid$(s, i, 1))
        If c = 77 Or c = 109 Then                     ' M ou m
            If Mid$(s, i + 1, 1) Like "#" Then
                If i = 1 Then
                    ContientDiametreVis = True
                    Exit Function
                End If
                cPrec = Mid$(s, i - 1, 1)
                If Not (cPrec Like "[A-Za-z0-9.]") Then
                    ContientDiametreVis = True
                    Exit Function
                End If
            End If
        End If
    Next i
    ContientDiametreVis = False
End Function

' =========================================================================
' EstObligatoire_EMMST
' =========================================================================
' Matrice MeQ EMMST (validee Thomas 2026-12-23). Tous les champs de saisie
' sont en Obligatoire = "Oui" dans le config ; seuls les 5 conditionnels
' passent ici.
'
' Entrees : sColonneBdD = champ evalue, ligne = Dictionary {ColonneBdD -> valeur}.
' Sortie  : True si le champ est obligatoire pour cette ligne.
'
'   - DatePeremption, DureePeremption : obligatoires sauf si
'     MotifNAPeremptible_EMMST = "NA".
'   - CommentaireManutention / Stockage / Transport : obligatoires seulement
'     si la Precaution correspondante est cochee (-1).
Private Function EstObligatoire_EMMST(ByVal sColonneBdD As String, ByRef ligne As Object) As Boolean
    Select Case sColonneBdD
        Case "DatePeremption_EMMST", "DureePeremption_EMMST"
            EstObligatoire_EMMST = (UCase$(Trim$(CStr(GetVal(ligne, "MotifNAPeremptible_EMMST")))) <> "NA")

        Case "CommentaireManutention_EMMST"
            EstObligatoire_EMMST = EstCoche(GetVal(ligne, "PrecautionManutention_EMMST"))

        Case "CommentaireStockage_EMMST"
            EstObligatoire_EMMST = EstCoche(GetVal(ligne, "PrecautionStockage_EMMST"))

        Case "CommentaireTransport_EMMST"
            EstObligatoire_EMMST = EstCoche(GetVal(ligne, "PrecautionTransport_EMMST"))

        Case Else
            EstObligatoire_EMMST = False
    End Select
End Function

' True si la valeur represente une case cochee. En BdD une coche vaut -1 ;
' selon la source (ADO, cellule Excel) elle peut arriver en Boolean ou en texte.
Private Function EstCoche(ByVal v As Variant) As Boolean
    Dim s As String

    If VarType(v) = vbBoolean Then
        EstCoche = CBool(v)
        Exit Function
    End If

    s = UCase$(Trim$(CStr(v)))
    EstCoche = (s = "-1" Or s = "1" Or s = "VRAI" Or s = "TRUE" Or s = "OUI")
End Function

' =========================================================================
' TESTS
' =========================================================================

Public Sub Test_Regle_Produit_MatriceMeQ()
    ' Test : matrice MeQ v0.3 sur les 18 champs Produit.
    ' Chaque cas construit un row minimal, itere sur les 18 champs, compte
    ' nbObl et compare a la valeur attendue.
    Debug.Print "=== Test_Regle_Produit_MatriceMeQ ==="
    Call VerifierNbObl_Produit("OK FULL", "LRU", 18, "OK FULL + reparable -> 18")
    Call VerifierNbObl_Produit("OK FULL", "SRUNR", 15, "OK FULL + SRUNR -> 15")
    Call VerifierNbObl_Produit("MTBF + DVL HARD", "LRU", 17, "MTBF + DVL HARD + reparable -> 17")
    Call VerifierNbObl_Produit("MTBF + DVL SOFT", "SRU", 17, "MTBF + DVL SOFT + reparable -> 17")
    Call VerifierNbObl_Produit("MTBF", "LRU", 16, "MTBF + reparable -> 16")
    Call VerifierNbObl_Produit("MTBF", "LRUNR", 13, "MTBF + LRUNR -> 13")
    Call VerifierNbObl_Produit("NA", "LRU", 15, "NA + reparable -> 15")
    Call VerifierNbObl_Produit("NA", "LRUNR", 12, "NA + LRUNR -> 12")
    Call VerifierNbObl_Produit("", "LRU", 18, "Motif vide + reparable -> 18")

    ' Verification du champ exige par chaque motif DVL.
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("MotifNonApplicabilite_PRODUIT") = "MTBF + DVL HARD"
    Call VerifTache("MTBF + DVL HARD : DVL HARD oblig", SIRUS_RegleObligatoire("Produit", "Duree de vie generique Produit HARDWARE (annee)_PRODUIT", d), True)
    Call VerifTache("MTBF + DVL HARD : DVL SOFT non oblig", SIRUS_RegleObligatoire("Produit", "Duree de vie generique Produit (annee) SOFTWARE _PRODUIT", d), False)
    d("MotifNonApplicabilite_PRODUIT") = "MTBF + DVL SOFT"
    Call VerifTache("MTBF + DVL SOFT : DVL SOFT oblig", SIRUS_RegleObligatoire("Produit", "Duree de vie generique Produit (annee) SOFTWARE _PRODUIT", d), True)
    Call VerifTache("MTBF + DVL SOFT : DVL HARD non oblig", SIRUS_RegleObligatoire("Produit", "Duree de vie generique Produit HARDWARE (annee)_PRODUIT", d), False)
    Call VerifTache("Motif NA Preventif : sorti du calcul", SIRUS_RegleObligatoire("Produit", "Motif_NonApplicabilitePreventif_PRODUIT", d), False)
End Sub

Private Sub VerifierNbObl_Produit(ByVal sMotifNA As String, ByVal sNodeType As String, _
                                   ByVal nbAttendu As Long, ByVal sLibelle As String)
    ' Itere sur les 18 ColonneBdD et compte combien retournent True.
    Dim sColNT As String
    sColNT = "Node type Produit (LRU/SRU" & ChrW(&H2026) & ")_PRODUIT"

    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("MotifNonApplicabilite_PRODUIT") = sMotifNA
    d(sColNT) = sNodeType

    Dim champs As Variant
    champs = Array( _
        "DTR", _
        "Designation_PRODUIT", _
        sColNT, _
        "Fournisseur_PRODUIT", _
        "Reference fournisseur_PRODUIT", _
        "MotifNonApplicabilite_PRODUIT", _
        "Drawing number", _
        "MTBF intrinseque Produit (h) issu de la datasheet _PRODUIT", _
        "Duree de vie generique Produit HARDWARE (annee)_PRODUIT", _
        "Duree de vie generique Produit (annee) SOFTWARE _PRODUIT", _
        "Reference MUL maintenance_PRODUIT", _
        "Prix SPARE catalogue a date_PRODUIT", _
        "Dates de validite des prix SPARE connus sur Projet (ASL)_PRODUIT", _
        "MoQ spare catalogue_PRODUIT", _
        "Lead time SPARE catalogue (jours) a date_PRODUIT", _
        "Prix REPAIR catalogue a date_PRODUIT", _
        "Dates de validite des prix REPAIR connus sur Projet (ASL)_PRODUIT", _
        "Lead time REPAIR catalogue (jours) a date_PRODUIT")

    Dim nb As Long, i As Long
    nb = 0
    For i = LBound(champs) To UBound(champs)
        If SIRUS_RegleObligatoire("Produit", CStr(champs(i)), d) Then nb = nb + 1
    Next i

    Dim sStatut As String
    If nb = nbAttendu Then sStatut = "OK" Else sStatut = "KO"
    Debug.Print "  [" & sStatut & "] " & sLibelle & " : attendu=" & nbAttendu & " obtenu=" & nb
End Sub

Public Sub Test_Regle_TachesATM_MatriceMeQ()
    ' Test : matrice MeQ TachesATM 2026-12-23 (obligations + conformite).
    ' Chaque ligne affiche [OK] ou [KO] dans la fenetre Execution.
    Dim d As Object
    Dim sColNT As String
    sColNT = "Node type Produit (LRU/SRU" & ChrW(&H2026) & ")_PRODUIT"

    Debug.Print "=== Test_Regle_TachesATM_MatriceMeQ ==="

    ' --- Criteres dimensionnels ---
    Set d = CreateObject("Scripting.Dictionary")
    d("Description_TACHEATM") = "torque tighten the screws"
    d("CriteresDimensionnels_TACHEATM") = "M8 - 25 N.m"
    Call VerifTache("Couple + vis : criteres oblig", SIRUS_RegleObligatoire("TachesATM", "CriteresDimensionnels_TACHEATM", d), True)
    Call VerifTache("Couple + vis : 'M8 - 25 N.m' conforme", SIRUS_RegleConformite("TachesATM", "CriteresDimensionnels_TACHEATM", d) = "", True)
    d("CriteresDimensionnels_TACHEATM") = "25 N.m"
    Call VerifTache("Couple + vis : '25 N.m' sans M -> non conforme", SIRUS_RegleConformite("TachesATM", "CriteresDimensionnels_TACHEATM", d) <> "", True)
    d("Description_TACHEATM") = "Serrer au couple"
    d("CriteresDimensionnels_TACHEATM") = "25"
    Call VerifTache("Serrer au couple : '25' sans N.m -> non conforme", SIRUS_RegleConformite("TachesATM", "CriteresDimensionnels_TACHEATM", d) <> "", True)
    d("Description_TACHEATM") = "D" & ChrW(233) & "visser les 4 vis"
    d("CriteresDimensionnels_TACHEATM") = "M4"
    Call VerifTache("Devisser : criteres oblig", SIRUS_RegleObligatoire("TachesATM", "CriteresDimensionnels_TACHEATM", d), True)
    Call VerifTache("Devisser : 'M4' conforme", SIRUS_RegleConformite("TachesATM", "CriteresDimensionnels_TACHEATM", d) = "", True)
    d("Description_TACHEATM") = "Remove the bracket"
    Call VerifTache("Sans couple ni vis : criteres non oblig", SIRUS_RegleObligatoire("TachesATM", "CriteresDimensionnels_TACHEATM", d), False)

    ' --- Outillage specifique ---
    Set d = CreateObject("Scripting.Dictionary")
    d("Rang_TACHEATM") = "2-1"
    d(sColNT) = "SRU"
    Call VerifTache("Rang 2-1 + SRU : outillage spec oblig", SIRUS_RegleObligatoire("TachesATM", "OutillageSpecifique_TACHEATM", d), True)
    d(sColNT) = "LRU"
    Call VerifTache("Rang 2-1 + LRU : outillage spec non oblig", SIRUS_RegleObligatoire("TachesATM", "OutillageSpecifique_TACHEATM", d), False)
    d(sColNT) = "SRU"
    d("Rang_TACHEATM") = "3-1"
    Call VerifTache("Rang 3-1 + SRU : outillage spec non oblig", SIRUS_RegleObligatoire("TachesATM", "OutillageSpecifique_TACHEATM", d), False)

    ' --- Piece de rechange / consommable ---
    Set d = CreateObject("Scripting.Dictionary")
    d("HARD/SOFT") = "HARD"
    d("Rang_TACHEATM") = "4-1"
    Call VerifTache("HARD + rang 4-1 : piece de rechange oblig", SIRUS_RegleObligatoire("TachesATM", "PiecedeRechangeConsommable_TACHEATM", d), True)
    d("HARD/SOFT") = "SOFT"
    Call VerifTache("SOFT + rang 4-1 : piece de rechange non oblig", SIRUS_RegleObligatoire("TachesATM", "PiecedeRechangeConsommable_TACHEATM", d), False)

    ' --- Nb operateurs / Temps estime ---
    Set d = CreateObject("Scripting.Dictionary")
    d("Description_TACHEATM") = "Remove the bracket"
    Call VerifTache("Action : nb operateurs oblig", SIRUS_RegleObligatoire("TachesATM", "NbOperateurs_TACHEATM", d), True)
    Call VerifTache("Action : temps estime oblig", SIRUS_RegleObligatoire("TachesATM", "TempsEstimeHeures_TACHEATM", d), True)
    d("Description_TACHEATM") = "A compl" & ChrW(233) & "ter par l'int" & ChrW(233) & "grateur"
    d("NbOperateurs_TACHEATM") = "1"
    Call VerifTache("Mention integrateur : nb operateurs non oblig", SIRUS_RegleObligatoire("TachesATM", "NbOperateurs_TACHEATM", d), False)
    Call VerifTache("Mention integrateur : nb operateurs rempli -> non conforme", SIRUS_RegleConformite("TachesATM", "NbOperateurs_TACHEATM", d) <> "", True)
    d("NbOperateurs_TACHEATM") = ""
    Call VerifTache("Mention integrateur : nb operateurs vide -> conforme", SIRUS_RegleConformite("TachesATM", "NbOperateurs_TACHEATM", d) = "", True)
    d("Description_TACHEATM") = "NA"
    d("TempsEstimeHeures_TACHEATM") = "0.5"
    Call VerifTache("Description NA : temps rempli -> non conforme", SIRUS_RegleConformite("TachesATM", "TempsEstimeHeures_TACHEATM", d) <> "", True)
End Sub

Public Sub Test_Regle_EMMST_MatriceMeQ()
    ' Test : matrice MeQ EMMST 2026-12-23 (5 champs conditionnels).
    ' Chaque ligne affiche [OK] ou [KO] dans la fenetre Execution.
    Dim d As Object

    Debug.Print "=== Test_Regle_EMMST_MatriceMeQ ==="

    ' --- Peremption ---
    Set d = CreateObject("Scripting.Dictionary")
    d("MotifNAPeremptible_EMMST") = ""
    Call VerifTache("Motif vide : date peremption oblig", SIRUS_RegleObligatoire("EMMST", "DatePeremption_EMMST", d), True)
    Call VerifTache("Motif vide : duree peremption oblig", SIRUS_RegleObligatoire("EMMST", "DureePeremption_EMMST", d), True)
    d("MotifNAPeremptible_EMMST") = "NA"
    Call VerifTache("Motif NA : date peremption non oblig", SIRUS_RegleObligatoire("EMMST", "DatePeremption_EMMST", d), False)
    Call VerifTache("Motif NA : duree peremption non oblig", SIRUS_RegleObligatoire("EMMST", "DureePeremption_EMMST", d), False)

    ' --- Precautions / commentaires ---
    Set d = CreateObject("Scripting.Dictionary")
    d("PrecautionManutention_EMMST") = -1
    d("PrecautionStockage_EMMST") = 0
    d("PrecautionTransport_EMMST") = True
    Call VerifTache("Precaution manutention -1 : commentaire oblig", SIRUS_RegleObligatoire("EMMST", "CommentaireManutention_EMMST", d), True)
    Call VerifTache("Precaution stockage 0 : commentaire non oblig", SIRUS_RegleObligatoire("EMMST", "CommentaireStockage_EMMST", d), False)
    Call VerifTache("Precaution transport True : commentaire oblig", SIRUS_RegleObligatoire("EMMST", "CommentaireTransport_EMMST", d), True)
    d("PrecautionTransport_EMMST") = ""
    Call VerifTache("Precaution transport vide : commentaire non oblig", SIRUS_RegleObligatoire("EMMST", "CommentaireTransport_EMMST", d), False)
    d("PrecautionStockage_EMMST") = "-1"
    Call VerifTache("Precaution stockage '-1' texte : commentaire oblig", SIRUS_RegleObligatoire("EMMST", "CommentaireStockage_EMMST", d), True)
End Sub

Private Sub VerifTache(ByVal sLibelle As String, ByVal bObtenu As Boolean, ByVal bAttendu As Boolean)
    Dim sStatut As String
    If bObtenu = bAttendu Then sStatut = "OK" Else sStatut = "KO"
    Debug.Print "  [" & sStatut & "] " & sLibelle & " : attendu=" & bAttendu & " obtenu=" & bObtenu
End Sub

Public Sub Test_Regle_Alerte_MTBFInferieur()
    ' Test : alerte si MTBF fonctionnel < MTBF intrinseque
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("MTBF fonctionnel (h) issu du RAM report projet_PROJETASL") = "5000"
    d("MTBF intrinseque Produit (h) issu de la datasheet _PRODUIT") = "8000"
    Debug.Print "MTBF fct=5000 < intrins=8000 -> alerte : '" & _
        SIRUS_RegleAlerte("ProjetASL", "MTBF fonctionnel (h) issu du RAM report projet_PROJETASL", d) & "'"
    ' Attendu : libelle d'alerte

    d("MTBF fonctionnel (h) issu du RAM report projet_PROJETASL") = "10000"
    Debug.Print "MTBF fct=10000 >= intrins=8000 -> alerte : '" & _
        SIRUS_RegleAlerte("ProjetASL", "MTBF fonctionnel (h) issu du RAM report projet_PROJETASL", d) & "'"
    ' Attendu : "" (vide)
End Sub

Public Sub Test_Regle_Toutes()
    Call Test_Regle_Produit_MatriceMeQ
    Call Test_Regle_TachesATM_MatriceMeQ
    Call Test_Regle_EMMST_MatriceMeQ
    Call Test_Regle_Alerte_MTBFInferieur
End Sub


