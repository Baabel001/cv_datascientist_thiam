Sub Importer_ODBC_ColonnesDynamiques()

    Dim cn As Object
    Dim rs As Object
    Dim cheminSource As String
    Dim feuilleSource As String
    Dim plageSource As String
    Dim nomPlageColonnes As String
    Dim wsDest As Worksheet
    Dim plageDest As Range
    Dim plageColonnes As Range
    Dim col As Range
    Dim listeColonnes As String
    Dim requeteSQL As String

    ' --- Paramètres à personnaliser ---
    cheminSource = "C:\Users\TonNom\Documents\ClasseurSource.xlsx"
    feuilleSource = "Feuil1$"                   ' Feuille source (avec $)
    plageSource = "A1:Z500"                     ' Plage maximale de recherche (modifiable)
    nomPlageColonnes = "colonnes_a_importer"    ' Nom de la plage dans ce classeur
    Set wsDest = ThisWorkbook.Sheets("Feuil1_Copie")
    Set plageDest = wsDest.Range("A1")
    ' -----------------------------------

    ' --- Lecture de la plage nommée pour construire la liste des colonnes ---
    On Error Resume Next
    Set plageColonnes = ThisWorkbook.Names(nomPlageColonnes).RefersToRange
    On Error GoTo 0

    If plageColonnes Is Nothing Then
        MsgBox "La plage nommée '" & nomPlageColonnes & "' est introuvable.", vbExclamation
        Exit Sub
    End If

    listeColonnes = ""
    For Each col In plageColonnes
        If Trim(col.Value) <> "" Then
            listeColonnes = listeColonnes & ", [" & Trim(col.Value) & "]"
        End If
    Next col

    If listeColonnes = "" Then
        MsgBox "La plage '" & nomPlageColonnes & "' est vide.", vbExclamation
        Exit Sub
    End If

    ' Supprimer la première virgule
    listeColonnes = Mid(listeColonnes, 3)

    ' --- Connexion ODBC vers le classeur source ---
    Set cn = CreateObject("ADODB.Connection")
    cn.Open "Driver={Microsoft Excel Driver (*.xls, *.xlsx, *.xlsm, *.xlsb)};" & _
            "DBQ=" & cheminSource & ";ReadOnly=True;"

    ' --- Construire la requête SQL ---
    requeteSQL = "SELECT " & listeColonnes & " FROM [" & feuilleSource & plageSource & "]"

    ' --- Exécution et import ---
    Set rs = CreateObject("ADODB.Recordset")
    rs.Open requeteSQL, cn, 1, 1

    wsDest.Cells.Clear
    plageDest.CopyFromRecordset rs

    ' --- Nettoyage ---
    rs.Close: cn.Close
    Set rs = Nothing
    Set cn = Nothing

    MsgBox "Import ODBC terminé avec succès.", vbInformation

End Sub