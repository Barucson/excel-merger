Attribute VB_Name = "JuntarPlanilhas"
Option Explicit

Sub JuntarPlanilhas()
    Dim pastaPrincipal As String
    Dim fso As Object
    Dim wbSaida As Workbook
    Dim wsSaida As Worksheet
    Dim ultimaLinha As Long
    Dim cabecalhoFeito As Boolean
    Dim caminhoSaida As String

    pastaPrincipal = LerCaminhoConfig()
    If pastaPrincipal = "" Then
        MsgBox "config.txt n" & Chr(227) & "o encontrado ou PATH n" & Chr(227) & "o definido.", vbExclamation
        Exit Sub
    End If

    ' Resolve caminho relativo ao local do arquivo
    If Left(pastaPrincipal, 1) = "." Then
        pastaPrincipal = ThisWorkbook.Path & Mid(pastaPrincipal, 2)
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(pastaPrincipal) Then
        MsgBox "Pasta n" & Chr(227) & "o encontrada: " & pastaPrincipal, vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Set wbSaida = Workbooks.Add
    Set wsSaida = wbSaida.Sheets(1)
    wsSaida.Name = "Dados"
    ultimaLinha = 1
    cabecalhoFeito = False

    ProcessarPasta fso.GetFolder(pastaPrincipal), wsSaida, ultimaLinha, cabecalhoFeito

    caminhoSaida = pastaPrincipal & "\planilhas_unificadas.xlsx"
    wbSaida.SaveAs caminhoSaida, xlOpenXMLWorkbook
    wbSaida.Close

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.StatusBar = False
    Application.CutCopyMode = False

    MsgBox "Conclu" & Chr(237) & "do! " & (ultimaLinha - 2) & " linhas salvas em:" & vbCrLf & caminhoSaida, vbInformation
End Sub

' ---------------------------------------------------------------------------

Function LerCaminhoConfig() As String
    Dim configPath As String
    Dim fso As Object
    Dim ts As Object
    Dim linha As String
    Dim partes() As String

    configPath = ThisWorkbook.Path & "\config.txt"
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(configPath) Then Exit Function

    Set ts = fso.OpenTextFile(configPath, 1)
    Do While Not ts.AtEndOfStream
        linha = Trim(ts.ReadLine())
        If Left(linha, 1) <> "#" And InStr(linha, "=") > 0 Then
            partes = Split(linha, "=", 2)
            If UCase(Trim(partes(0))) = "PATH" Then
                LerCaminhoConfig = Trim(partes(1))
                ts.Close
                Exit Function
            End If
        End If
    Loop
    ts.Close
End Function

' ---------------------------------------------------------------------------

Sub ProcessarPasta(pasta As Object, wsSaida As Worksheet, _
                   ByRef ultimaLinha As Long, ByRef cabecalhoFeito As Boolean)
    Dim arquivo As Object
    Dim subpasta As Object
    Dim wbOrigem As Workbook
    Dim wsOrigem As Worksheet
    Dim ultimaCol As Long
    Dim ultimaLin As Long
    Dim nLinhas As Long
    Dim ext As String

    For Each arquivo In pasta.Files
        ext = LCase(Mid(arquivo.Name, InStrRev(arquivo.Name, ".") + 1))

        If (ext = "xlsx" Or ext = "xls" Or ext = "xlsm") _
            And Left(arquivo.Name, 2) <> "~$" _
            And arquivo.Name <> "planilhas_unificadas.xlsx" Then

            Application.StatusBar = "Lendo: " & arquivo.Name
            Set wbOrigem = Workbooks.Open(arquivo.Path, ReadOnly:=True, UpdateLinks:=False)

            For Each wsOrigem In wbOrigem.Sheets
                ultimaLin = wsOrigem.Cells(wsOrigem.Rows.Count, 1).End(xlUp).Row
                If ultimaLin < 2 Then GoTo ProximaAba

                ultimaCol = wsOrigem.Cells(1, wsOrigem.Columns.Count).End(xlToLeft).Column

                ' Copia cabeçalho apenas uma vez
                If Not cabecalhoFeito Then
                    wsSaida.Cells(1, 1).Value = "_arquivo"
                    wsSaida.Cells(1, 2).Value = "_aba"
                    wsOrigem.Range(wsOrigem.Cells(1, 1), wsOrigem.Cells(1, ultimaCol)).Copy
                    wsSaida.Cells(1, 3).PasteSpecial xlPasteValues
                    ultimaLinha = 2
                    cabecalhoFeito = True
                End If

                nLinhas = ultimaLin - 1
                wsSaida.Cells(ultimaLinha, 1).Resize(nLinhas).Value = arquivo.Name
                wsSaida.Cells(ultimaLinha, 2).Resize(nLinhas).Value = wsOrigem.Name

                wsOrigem.Range(wsOrigem.Cells(2, 1), wsOrigem.Cells(ultimaLin, ultimaCol)).Copy
                wsSaida.Cells(ultimaLinha, 3).PasteSpecial xlPasteValues

                ultimaLinha = ultimaLinha + nLinhas

ProximaAba:
            Next wsOrigem

            wbOrigem.Close SaveChanges:=False
        End If
    Next arquivo

    ' Recursão nas subpastas
    For Each subpasta In pasta.SubFolders
        ProcessarPasta subpasta, wsSaida, ultimaLinha, cabecalhoFeito
    Next subpasta
End Sub
