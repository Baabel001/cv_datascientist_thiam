Sub Importer_Onglet_Excel_ODBC()

    Dim cn As Object
    Dim rs As Object
    Dim cheminSource As String
    Dim feuilleSource As String
    Dim requeteSQL As String
    Dim wsDest As Worksheet
    Dim plageDest As Range

    '--- Paramètres à adapter ---
    cheminSource = "C:\Users\TonNom\Documents\ClasseurSource.xlsx"
    feuilleSource = "Feuil1$"          ' Attention au $ obligatoire pour les feuilles Excel
    Set wsDest = ThisWorkbook.Sheets("Feuil1_Copie")
    Set plageDest = wsDest.Range("A1")
    '-----------------------------

    '--- Crée la connexion ODBC ---
    Set cn = CreateObject("ADODB.Connection")
    cn.Open "Driver={Microsoft Excel Driver (*.xls, *.xlsx, *.xlsm, *.xlsb)};" & _
            "DBQ=" & cheminSource & ";ReadOnly=True;"

    '--- Crée la requête SQL ---
    ' Ici * = toutes les colonnes, tu peux filtrer ou limiter si besoin
    requeteSQL = "SELECT * FROM [" & feuilleSource & "]"

    '--- Exécute la requête et récupère le jeu de résultats ---
    Set rs = CreateObject("ADODB.Recordset")
    rs.Open requeteSQL, cn, 1, 1  ' 1 = adOpenKeyset, 1 = adLockReadOnly

    '--- Vide l’ancienne zone avant import ---
    wsDest.Cells.Clear

    '--- Copie les données dans la feuille Excel ---
    wsDest.Range("A1").CopyFromRecordset rs

    '--- Nettoyage ---
    rs.Close
    cn.Close
    Set rs = Nothing
    Set cn = Nothing

    MsgBox "Import ODBC terminé avec succès.", vbInformation

End Sub
