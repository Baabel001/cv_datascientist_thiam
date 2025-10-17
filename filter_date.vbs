Sub Importer_ODBC_ColonnesFiltrées_DatePostérieure()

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
    Dim dateSeuil As Date
    Dim nomColonneDate As String

    ' --- Paramètres à personnaliser ---
    cheminSource = "C:\Users\TonNom\Documents\ClasseurSource.xlsx"
    feuilleSource = "Feuil1$"
    plageSource = "A1:Z1000"
    nomPlageColonnes = "colonnes_a_importer"    ' Plage nommée dans le classeur destination
    nomColonneDate = "Date"                     ' Nom exact de la colonne date dans le classeur source
    dateSeuil = DateSerial(2025, 10, 1)         ' Ne prendre que les lignes postérieures à cette date
    Set wsDest = ThisWorkbook.Sheets("Feuil1_Copie")
    Set plageDest = wsDest.Range("A1")
    ' -----------------------------------

    ' --- Lire la liste des colonnes depuis la plage nommée ---
    On Error Resume Next
    Set plageColonnes = ThisWorkbook.Names(nomPlageColonnes).RefersToRange
    On Error GoTo 0

    If plageColonnes Is Nothing Then
        MsgBox "La plage nommée '" & nomPlageColonnes & "' est introuvable.", vbExclamation
        Exit Sub
    End If

    For Each col In plageColonnes
        If Trim(col.Value) <> "" Then
            listeColonnes = listeColonnes & ", [" & Trim(col.Value) & "]"
        End If
    Next col

    If listeColonnes = "" Then
        MsgBox "La plage '" & nomPlageColonnes & "' est vide.", vbExclamation
        Exit Sub
    End If

    listeColonnes = Mid(listeColonnes, 3) ' Supprimer la première virgule

    ' --- Connexion ODBC ---
    Set cn = CreateObject("ADODB.Connection")
    cn.Open "Driver={Microsoft Excel Driver (*.xls, *.xlsx, *.xlsm, *.xlsb)};" & _
            "DBQ=" & cheminSource & ";ReadOnly=True;"

    ' --- Construction de la requête SQL ---
    requeteSQL = "SELECT " & listeColonnes & _
                 " FROM [" & feuilleSource & plageSource & "]" & _
                 " WHERE [" & nomColonneDate & "] > #" & Format(dateSeuil, "yyyy-mm-dd") & "#"

    ' --- Exécution et import ---
    Set rs = CreateObject("ADODB.Recordset")
    rs.Open requeteSQL, cn, 1, 1

    wsDest.Cells.Clear
    plageDest.CopyFromRecordset rs

    rs.Close: cn.Close
    Set rs = Nothing
    Set cn = Nothing

    MsgBox "Import terminé : données postérieures à " & Format(dateSeuil, "dd/mm/yyyy"), vbInformation

End Sub
