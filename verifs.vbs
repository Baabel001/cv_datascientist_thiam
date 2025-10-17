Public Function FichierExiste(ByVal cheminFichier As String) As Boolean
    ' Vérifie si un fichier existe sur le disque
    On Error Resume Next
    FichierExiste = (Dir(cheminFichier) <> "")
    On Error GoTo 0
End Function


Public Function ClasseurEstOuvert(ByVal cheminFichier As String) As Boolean
    Dim fnum As Integer
    On Error Resume Next

    fnum = FreeFile
    Open cheminFichier For Binary Access Read Write Lock Read Write As #fnum
    Close #fnum

    If Err.Number <> 0 Then
        ClasseurEstOuvert = True   ' impossible d'ouvrir = fichier verrouillé
        Err.Clear
    Else
        ClasseurEstOuvert = False  ' ouverture réussie = fichier libre
    End If

    On Error GoTo 0
End Function

Public Function ClasseurEstOuvert(ByVal cheminFichier As String) As Boolean
    Dim fnum As Integer
    On Error Resume Next

    fnum = FreeFile
    Open cheminFichier For Binary Access Read Write Lock Read Write As #fnum
    Close #fnum

    If Err.Number <> 0 Then
        ClasseurEstOuvert = True   ' impossible d'ouvrir = fichier verrouillé
        Err.Clear
    Else
        ClasseurEstOuvert = False  ' ouverture réussie = fichier libre
    End If

    On Error GoTo 0
End Function
