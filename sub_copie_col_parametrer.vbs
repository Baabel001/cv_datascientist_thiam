Public Sub ImporterDepuisExcel_ODBC( _
        ByVal cheminSource As String, _
        ByVal nomOngletSource As String, _
        ByVal nomOngletDestination As String, _
        ByVal dateSeuil As Date, _
        ByVal nomPlageColonnes As String)

    Dim cn As Object
    Dim rs As Object
    Dim wsDest As Worksheet
    Dim plageDest As Range
    Dim plageColonnes As Range
    Dim col As Range
    Dim listeColonnes As String
    Dim requeteSQL As String
    Dim nomColonneDate As String
    Dim plageSource As String

    On Error GoTo GestionErreur

    ' --- Paramètres internes ---
    nomColonneDate = "Date"     ' Nom exact de la colonne contenant les dates
    plageSource = "A1:Z10000"   ' Plage de lecture source (tu peux ajuster)
    Set wsDest = ThisWorkbook.Sheets(nomOngletDestination)
    Set plageDest = wsDest.Range("A1")

    ' --- Lire la liste de colonnes depuis la plage nommée ---
    On Error Resume Next
    Set plageColonnes = ThisWorkbook.Names(nomPlageColonnes).RefersToRange
    On Error GoTo 0

    If plageColonnes Is Nothing Then
        MsgBox "❌ La plage nommée '" & nomPlageColonnes & "' est introuvable.", vbExclamation
        Exit Sub
    End If

    For Each col In plageColonnes
        If Trim(col.Value) <> "" Then
            listeColonnes = listeColonnes & ", [" & Trim(col.Value) & "]"
        End If
    Next col

    If listeColonnes = "" Then
        MsgBox "❌ La plage '" & nomPlageColonnes & "' est vide.", vbExclamation
        Exit Sub
    End If

    listeColonnes = Mid(listeColonnes, 3) ' supprime la 1re virgule

    ' --- Connexion ODBC ---
    Set cn = CreateObject("ADODB.Connection")
    cn.Open "Driver={Microsoft Excel Driver (*.xls, *.xlsx, *.xlsm, *.xlsb)};" & _
            "DBQ=" & cheminSource & ";ReadOnly=True;"

    ' --- Construction de la requête SQL ---
    requeteSQL = "SELECT " & listeColonnes & _
                 " FROM [" & nomOngletSource & "$" & plageSource & "]" & _
                 " WHERE [" & nomColonneDate & "] > #" & Format(dateSeuil, "yyyy-mm-dd") & "#"

    ' --- Exécution et import ---
    Set rs = CreateObject("ADODB.Recordset")
    rs.Open requeteSQL, cn, 1, 1

    wsDest.Cells.Clear
    plageDest.CopyFromRecordset rs

    rs.Close: cn.Close
    Set rs = Nothing
    Set cn = Nothing

    MsgBox "✅ Import terminé : lignes postérieures à " & Format(dateSeuil, "dd/mm/yyyy"), vbInformation
    Exit Sub

GestionErreur:
    MsgBox "⚠️ Erreur : " & Err.Description, vbCritical

End Sub


Sub Test_Import()
    Dim chemin As String
    chemin = "C:\Users\Baabel\Documents\ClasseurSource.xlsx"

    Call ImporterDepuisExcel_ODBC( _
        cheminSource:=chemin, _
        nomOngletSource:="Feuil1", _
        nomOngletDestination:="Feuil1_Copie", _
        dateSeuil:=DateSerial(2025, 10, 1), _
        nomPlageColonnes:="colonnes_a_importer")
End Sub
