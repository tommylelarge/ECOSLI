Option Explicit

' Fonction pour le ruban (sans parametre)
Public Sub Update_AddIn()
    Call Update_AddIn_Entry(False)
End Sub

' Fonction principale
Private Sub Update_AddIn_Entry(Optional ByVal skipConfirm As Boolean = False)
    Dim sourcePath As String
    Dim destPath As String
    Dim tempPath As String
    Dim batPath As String
    Dim result As VbMsgBoxResult
    Dim wsh As Object


    Set wsh = CreateObject("WScript.Shell")

    ' Chemin source SharePoint (fixe)
    sourcePath = Environ("USERPROFILE") & "\Alstom\DIS Service VBN Pole ISR - Outils Métier ISR\01. BDD SLI\03_OutilsExcel\01_ECOSLI_Prod\ECOSLI_Complement\ecosli.xlam"

    ' Verifier que le fichier source existe
    If Dir(sourcePath) = "" Then
        MsgBox "Fichier source introuvable sur SharePoint." & vbCrLf & vbCrLf & _
               "Verifiez que le dossier est synchronise.", vbExclamation, "Erreur"
        Set wsh = Nothing
        Exit Sub
    End If

    ' Complement a remplacer : celui en cours d'execution (plus de chemin
    ' memorise dans le registre depuis le 2026-12-23).
    destPath = ThisWorkbook.FullName
    If LCase$(Left$(destPath, 4)) = "http" Then
        MsgBox "Le complement est charge depuis un dossier synchronise (OneDrive / SharePoint)." & vbCrLf & _
               "La mise a jour automatique ne peut pas le remplacer : copiez le nouveau fichier a la main.", _
               vbExclamation, "Mise a jour"
        Set wsh = Nothing
        Exit Sub
    End If

    ' Confirmation (sauf si deja confirmee)
    If Not skipConfirm Then
        Dim sourceDate As Date, destDate As Date
        sourceDate = FileDateTime(sourcePath)
        destDate = FileDateTime(destPath)

        result = MsgBox("Mise a jour de l'add-in :" & vbCrLf & vbCrLf & _
                       "Version actuelle : " & Format(destDate, "DD/MM/YYYY HH:MM") & vbCrLf & _
                       "Nouvelle version : " & Format(sourceDate, "DD/MM/YYYY HH:MM") & vbCrLf & vbCrLf & _
                       "Excel va se fermer et se rouvrir automatiquement.", _
                       vbQuestion + vbYesNo, "Mise a jour")

        If result <> vbYes Then
            Set wsh = Nothing
            Exit Sub
        End If
    End If

    ' Copier vers TEMP
    tempPath = Environ("TEMP") & "\new_addin.xlam"
    wsh.Run "cmd /c copy """ & sourcePath & """ """ & tempPath & """ /Y", 0, True

    ' Verifier copie
    If Dir(tempPath) = "" Then
        MsgBox "Erreur: La copie a echoue.", vbCritical
        Set wsh = Nothing
        Exit Sub
    End If

    ' Creer le script batch
    batPath = Environ("TEMP") & "\update_addin.bat"
    CreateUpdateBatch batPath, tempPath, destPath

    ' Lancer le batch (attend qu'Excel se ferme)
    wsh.Run """" & batPath & """", 1, False

    Set wsh = Nothing

    ' Fermer Excel
    Application.Quit
End Sub


Private Sub CreateUpdateBatch(ByVal batPath As String, ByVal tempPath As String, ByVal destPath As String)
    Dim ps1Path As String
    Dim f As Integer
    Dim stream As Object

    ' Utiliser PowerShell avec encodage UTF-8
    ps1Path = Environ("TEMP") & "\update_addin.ps1"

    ' Ecrire le script PowerShell en UTF-8
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "UTF-8"
    stream.Open

    stream.WriteText "$host.UI.RawUI.WindowTitle = 'Mise a jour Add-in'" & vbCrLf
    stream.WriteText "Write-Host 'Mise a jour de l''add-in en cours...'" & vbCrLf
    stream.WriteText "Write-Host 'Attente de la fermeture d''Excel...'" & vbCrLf
    stream.WriteText "" & vbCrLf
    stream.WriteText "while (Get-Process -Name 'EXCEL' -ErrorAction SilentlyContinue) {" & vbCrLf
    stream.WriteText "    Start-Sleep -Seconds 2" & vbCrLf
    stream.WriteText "}" & vbCrLf
    stream.WriteText "" & vbCrLf
    stream.WriteText "Write-Host 'Excel ferme. Copie du fichier...'" & vbCrLf
    stream.WriteText "Start-Sleep -Seconds 1" & vbCrLf
    stream.WriteText "" & vbCrLf
    stream.WriteText "$source = '" & tempPath & "'" & vbCrLf
    stream.WriteText "$dest = '" & destPath & "'" & vbCrLf
    stream.WriteText "" & vbCrLf
    stream.WriteText "try {" & vbCrLf
    stream.WriteText "    Copy-Item -Path $source -Destination $dest -Force" & vbCrLf
    stream.WriteText "    Write-Host 'Mise a jour reussie !' -ForegroundColor Green" & vbCrLf
    stream.WriteText "    Write-Host 'Redemarrage d''Excel...'" & vbCrLf
    stream.WriteText "    Start-Process '" & Application.Path & "\EXCEL.EXE'" & vbCrLf
    stream.WriteText "    Remove-Item $source -ErrorAction SilentlyContinue" & vbCrLf
    stream.WriteText "} catch {" & vbCrLf
    stream.WriteText "    Write-Host 'ERREUR lors de la copie !' -ForegroundColor Red" & vbCrLf
    stream.WriteText "    Write-Host $_.Exception.Message" & vbCrLf
    stream.WriteText "    Read-Host 'Appuyez sur Entree pour fermer'" & vbCrLf
    stream.WriteText "}" & vbCrLf

    stream.SaveToFile ps1Path, 2 ' adSaveCreateOverWrite
    stream.Close
    Set stream = Nothing

    ' Creer le batch qui lance PowerShell (pour contourner les restrictions)
    f = FreeFile
    Open batPath For Output As #f
    Print #f, "@echo off"
    Print #f, "powershell -ExecutionPolicy Bypass -File """ & ps1Path & """"
    Print #f, "del """ & ps1Path & """ 2>NUL"
    Print #f, "del ""%~f0"""
    Close #f
End Sub

Public Sub ResetAddinPath()
    ' Conservee pour compatibilite (macro / bouton existants). Le chemin du
    ' complement n'est plus memorise dans le registre : la mise a jour cible
    ' toujours le complement en cours d'execution.
    MsgBox "Plus necessaire : la mise a jour cible desormais le complement en cours d'execution.", vbInformation
End Sub

Public Sub CheckForUpdatesOnStartup()
    Dim sourcePath As String
    Dim destPath As String
    Dim sourceDate As Date
    Dim destDate As Date
    Dim wsh As Object
    Dim result As VbMsgBoxResult

    ' Complement a remplacer : celui en cours d'execution (plus de chemin
    ' memorise dans le registre depuis le 2026-12-23).
    destPath = ThisWorkbook.FullName
    ' Complement charge depuis une URL (dossier synchronise) : pas de mise a jour auto.
    If LCase$(Left$(destPath, 4)) = "http" Then Exit Sub

    ' Chemin du fichier source sur SharePoint
    sourcePath = Environ("USERPROFILE") & "\Alstom\DIS Service VBN Pole ISR - Outils Métier ISR\01. BDD SLI\03_OutilsExcel\01_ECOSLI_Prod\ECOSLI_Complement\ecosli.xlam"

    ' Verifier que le fichier source existe
    If Dir(sourcePath) = "" Then
        Set wsh = Nothing
        Exit Sub
    End If

    ' Comparer les dates
    sourceDate = FileDateTime(sourcePath)
    destDate = FileDateTime(destPath)

    Set wsh = Nothing

    ' Si la source est plus recente (marge de 1 minute)
    If sourceDate > DateAdd("n", 1, destDate) Then
        result = MsgBox("Une nouvelle version de l'add-in est disponible !" & vbCrLf & vbCrLf & _
                       "Version installee : " & Format(destDate, "DD/MM/YYYY HH:MM") & vbCrLf & _
                       "Nouvelle version : " & Format(sourceDate, "DD/MM/YYYY HH:MM") & vbCrLf & vbCrLf & _
                       "Voulez-vous mettre a jour maintenant ?", _
                       vbQuestion + vbYesNo, "Mise a jour disponible")

        If result = vbYes Then
            Call Update_AddIn_Entry(True)  ' True = skip confirmation (deja faite)
        End If
    End If

End Sub




