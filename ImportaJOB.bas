Attribute VB_Name = "ImportaJOB"
Option Explicit

Public SapGuiAuto As Object
Public SAPApplication As Object
Public Connection As Object
Public session As Object
Public ThisWb As Workbook
Public wsMF As Worksheet
Public wsO As Worksheet
Public wsC As Worksheet
Public tbl1 As ListObject
Public tbl2 As ListObject
Public tbl3 As ListObject
    
Sub ImportarJOBs(Optional HideFromMacroList = True)

    Dim response As VbMsgBoxResult
    
    ' Otimiza o tempo de execução do código
    OptimizeCodeExecution True
    
    Set ThisWb = ThisWorkbook
    
    On Error Resume Next
    Set wsMF = ThisWorkbook.Sheets("Materiais Faltantes")
    Set wsO = ThisWorkbook.Sheets("Obras")
    Set wsC = ThisWorkbook.Sheets("Contatos")
    On Error GoTo 0
    
    If wsMF Is Nothing Or wsO Is Nothing Then
        MsgBox "Planilhas não encontradas.", vbInformation
        GoTo Terminate
    End If
    
    Set tbl1 = wsMF.ListObjects("Tabela1")
    Set tbl2 = wsO.ListObjects("Tabela2")
    Set tbl3 = wsC.ListObjects("Tabela3")
    
Dim temp As Long
temp = Timer

    If Not AddMateriaisToLista(TreatedDataJOB_ZTPP092_1320) Then
        MsgBox "O JOB de Materiais Faltantes não foi encontrado!", vbCritical
    End If
    
Debug.Print "It took " & Timer - temp & " for AddMateriaisToLista"
temp = Timer

    If Not UpdateDRsList(TreatedDataDIAGRAMA_FALTANTES) Then
        MsgBox "O JOB de DRs não foi encontrado!", vbCritical
    End If
    
Debug.Print "It took " & Timer - temp & " for UpdateDRsList"
temp = Timer

    If Not UpdatePMsNames(TreatedDataADCON_PM) Then
        MsgBox "O JOB de PMs não foi encontrado!", vbCritical
    End If
    
Debug.Print "It took " & Timer - temp & " for UpdatePMsNames"
    
    EnviaEmail
    
Terminate:
    
    ' Desliga a otimização
    OptimizeCodeExecution False

End Sub

Function EnviaEmail()
    Dim newWb As Workbook
    Dim outlookApp As Object
    Dim outlookMail As Object
    Dim emailCell As Range
    Dim emailList As String
    Dim newHTMLBody As String
    Dim filePath As String
    Dim fileNumber As Integer
    
    If Dir(ThisWb.Path & "\email_base.html") = "" Then
        MsgBox "O e-mail base não foi encontrado.", vbExclamation
        Exit Function
    End If
    
    ' Create an instance of Outlook
    On Error Resume Next
    Set outlookApp = GetObject(Class:="Outlook.Application")
    If outlookApp Is Nothing Then
        Set outlookApp = CreateObject(Class:="Outlook.Application")
    End If
    On Error GoTo 0
    
    If outlookApp Is Nothing Then
        MsgBox "O Outlook não está instalado nesse computador.", vbExclamation
        Exit Function
    End If
    
    ' Build the email list from the table
    emailList = ""
    For Each emailCell In tbl3.ListColumns("Contatos").DataBodyRange ' Change "Email" to the column name with email addresses
        If emailCell.Value <> "" Then
            emailList = emailList & emailCell.Value & "; "
        End If
    Next emailCell
    
    ' Remove the trailing semicolon and space
    If Len(emailList) > 2 Then
        emailList = Left(emailList, Len(emailList) - 2)
    End If
    
    ' Prepare the attachment
    Set newWb = Workbooks.Add
    
    ' Copy the first and second worksheets from the current workbook to the new workbook
    wsMF.Copy After:=newWb.Worksheets(newWb.Worksheets.Count)
    wsO.Copy After:=newWb.Worksheets(newWb.Worksheets.Count)
    newWb.Worksheets(1).Delete
    
    newWb.Worksheets("Materiais Faltantes").ListObjects("Tabela1").DataBodyRange.Cells(1, 1).Formula = "=INDEX(Tabela2[PEP],CORRESP([@Ordem],Tabela2[DR],0))"
    newWb.Worksheets("Materiais Faltantes").ListObjects("Tabela1").DataBodyRange.Cells(1, 2).Formula = "=INDEX(Tabela2[PM],CORRESP([@Ordem],Tabela2[DR],0))"
    
    newWb.SaveAs ThisWb.Path & "\Lista de Materiais Faltantes.xlsx"
    
    ' Create a new email
    Set outlookMail = outlookApp.CreateItem(0) ' 0 = olMailItem
    
    ' Path to the HTML file
    filePath = ThisWorkbook.Path & "\email_base.html"
    
    ' Open the file for reading
    fileNumber = FreeFile
    Open filePath For Input As fileNumber
    
    ' Insert the image
    newHTMLBody = Input$(LOF(fileNumber), fileNumber)
    Close fileNumber
    
    ' Replace the old image reference with the new path
    newHTMLBody = Replace(newHTMLBody, "email_base_arquivos/image002.png", ThisWorkbook.Path & "\email_base_arquivos\image.png")
    
    ' Set the email properties
    With outlookMail
        .To = emailList
        .Subject = "Lista de Materiais Faltantes"
        .BodyFormat = 2 ' 2 = olFormatHTML
        
        ' Body content and user signature
        .HTMLBody = newHTMLBody
        .Attachments.Add newWb.FullName
        ' Display the email for review before sending
        .Display
    End With
    
    ' Clean up
    Set outlookMail = Nothing
    Set outlookApp = Nothing
    
    ' Close the workbook without saving changes
    newWb.Close SaveChanges:=False
    
    'Application.Wait (Now + TimeValue("00:00:03"))
    
    ' Delete the workbook file
    On Error Resume Next ' In case the file is not found or cannot be deleted
    Kill ThisWb.Path & "\Lista de Materiais Faltantes.xlsx"
    On Error GoTo 0
    
End Function

Function UpdatePMsNames(JOBsheet As Worksheet) As Boolean
    
    Dim tblRow As ListRow
    Dim rngFound As Range
    Dim searchValue As String

    If JOBsheet Is Nothing Then
        UpdatePMsNames = False
        Exit Function
    End If
    
    ' Loop through each row in tbl2
    For Each tblRow In tbl2.ListRows
        searchValue = Trim(tblRow.Range.Cells(1, 3).Value) ' Column 3 of tbl2
        
        If Not IsEmpty(searchValue) Then
            ' Search in JOBsheet column B
            Set rngFound = JOBsheet.Columns(2).Find(What:=searchValue, LookAt:=xlPart)
            
            If Not rngFound Is Nothing Then
                ' If found, take column C value and put in tbl2 column 11
                tblRow.Range.Cells(1, 11).Value = Trim(rngFound.Offset(0, 1).Value)
            Else
                tblRow.Range.Cells(1, 11).Value = "Sem PM"
            End If
        End If
    Next tblRow
    
    ' Close the workbook without saving changes
    JOBsheet.Parent.Close SaveChanges:=False
    
    UpdatePMsNames = True
    
End Function

Function TreatedDataADCON_PM() As Worksheet

    Dim JOBwb       As Workbook
    Dim wb          As Workbook
    Dim JOBsheet    As Worksheet
    Dim txtPath     As String
    Dim targetName  As String
    Dim found       As Boolean
    Dim lastRow     As Long
    Dim lastCol     As Long
    
    txtPath = "Q:\APPS\SAP\EP0\WAU_ADCON_ACIONAMENTO\ADCON_PM.txt"
    'txtPath = "C:\Users\andre\OneDrive - WEG EQUIPAMENTOS ELETRICOS S.A\Desenvolvimentos\Acionamentos\Gerar Lista de Materiais Faltantes SAP\ADCON_PM.txt"

    Workbooks.OpenText _
        Filename:=txtPath, _
        Origin:=xlMSDOS, _
        StartRow:=1, _
        DataType:=xlDelimited, _
        TextQualifier:=xlTextQualifierDoubleQuote, _
        ConsecutiveDelimiter:=False, _
        Tab:=False, _
        Semicolon:=False, _
        Comma:=False, _
        Space:=False, _
        Other:=True, _
        OtherChar:="|"
        
    ' Name of the workbook to find
    targetName = "ADCON_PM.txt"
    found = False
    
    ' Loop through all open workbooks
    For Each wb In Application.Workbooks
        If UCase(wb.Name) = UCase(targetName) Then
            Set JOBwb = wb
            found = True
            Exit For
        End If
    Next wb
    
    If Not found Then
        TreatedDataADCON_PM = Nothing
        Exit Function
    End If
    
    Set JOBsheet = JOBwb.Sheets(1)
    
    lastRow = JOBsheet.Cells(JOBsheet.Rows.Count, "A").End(xlUp).Row
    lastCol = JOBsheet.Cells(5, JOBsheet.Columns.Count).End(xlToLeft).Column
    
    With JOBsheet.Range(JOBsheet.Cells(1, 1), JOBsheet.Cells(lastRow, lastCol))
        .AutoFilter Field:=4, Criteria1:="=", Operator:=xlOr, Criteria2:=Array("Responsßvel", "Responsßvel pelo projeto")
        On Error Resume Next
        .Offset(1).Resize(.Rows.Count - 1).SpecialCells(xlCellTypeVisible).EntireRow.Delete
        On Error GoTo 0
        .AutoFilter
    End With
    
    JOBsheet.Rows(1).Delete
    JOBsheet.Columns(1).Delete
    
    lastRow = JOBsheet.Cells(JOBsheet.Rows.Count, "A").End(xlUp).Row
    
    Set TreatedDataADCON_PM = JOBsheet
    
End Function

Function UpdateDRsList(JOBsheet As Worksheet) As Boolean
    
    If JOBsheet Is Nothing Then
        UpdateDRsList = False
        Exit Function
    End If
    
    tbl2.DataBodyRange.ClearContents
    
    tbl2.Resize wsMF.Range("A1:K" & JOBsheet.Cells(1, 1).End(xlDown).Row + 1)
    
    JOBsheet.Cells(1, 1).CurrentRegion.Copy
    
    tbl2.DataBodyRange.Cells(1, 1).PasteSpecial Paste:=xlPasteAll
    
    ' Clear the clipboard
    Application.CutCopyMode = False
    
    ' Close the workbook without saving changes
    JOBsheet.Parent.Close SaveChanges:=False
    
    UpdateDRsList = True
    
End Function

Function TreatedDataDIAGRAMA_FALTANTES() As Worksheet

    Dim JOBwb       As Workbook
    Dim wb          As Workbook
    Dim JOBsheet    As Worksheet
    Dim txtPath     As String
    Dim targetName  As String
    Dim found       As Boolean
    Dim lastRow     As Long
    Dim lastCol     As Long
    
    txtPath = "Q:\APPS\SAP\EP0\PCP_WAU_PAINEIS\MATERIAL_FALTANTE\JOB ZTPP092\DIAGRAMA_FALTANTES.txt"
    'txtPath = "C:\Users\andre\OneDrive - WEG EQUIPAMENTOS ELETRICOS S.A\Desenvolvimentos\Acionamentos\Gerar Lista de Materiais Faltantes SAP\DIAGRAMA_FALTANTES.txt"

    Workbooks.OpenText _
        Filename:=txtPath, _
        Origin:=xlMSDOS, _
        StartRow:=1, _
        DataType:=xlDelimited, _
        TextQualifier:=xlTextQualifierDoubleQuote, _
        ConsecutiveDelimiter:=False, _
        Tab:=False, _
        Semicolon:=False, _
        Comma:=False, _
        Space:=False, _
        Other:=True, _
        OtherChar:="|"
        
    ' Name of the workbook to find
    targetName = "DIAGRAMA_FALTANTES.txt"
    found = False
    
    ' Loop through all open workbooks
    For Each wb In Application.Workbooks
        If UCase(wb.Name) = UCase(targetName) Then
            Set JOBwb = wb
            found = True
            Exit For
        End If
    Next wb
    
    If Not found Then
        TreatedDataDIAGRAMA_FALTANTES = Nothing
        Exit Function
    End If
    
    Set JOBsheet = JOBwb.Sheets(1)
    
    lastRow = JOBsheet.Cells(JOBsheet.Rows.Count, "A").End(xlUp).Row
    lastCol = JOBsheet.Cells(5, JOBsheet.Columns.Count).End(xlToLeft).Column
    
    With JOBsheet.Range(JOBsheet.Cells(1, 1), JOBsheet.Cells(lastRow, lastCol))
        .AutoFilter Field:=5, Criteria1:="=", Operator:=xlOr, Criteria2:="=Network"
        On Error Resume Next
        .Offset(1).Resize(.Rows.Count - 1).SpecialCells(xlCellTypeVisible).EntireRow.Delete
        On Error GoTo 0
        .AutoFilter
    End With
    
    JOBsheet.Rows(1).Delete
    JOBsheet.Columns(1).Delete
    
    lastRow = JOBsheet.Cells(JOBsheet.Rows.Count, "A").End(xlUp).Row
    
    Set TreatedDataDIAGRAMA_FALTANTES = JOBsheet
    
End Function

Function AddMateriaisToLista(JOBsheet As Worksheet) As Boolean
    
    Dim vis As Range
    
    If JOBsheet Is Nothing Then
        AddMateriaisToLista = False
        Exit Function
    End If
    
    tbl1.DataBodyRange.ClearContents
    
    tbl1.Resize wsMF.Range("A1:U" & JOBsheet.Cells(1, 1).End(xlDown).Row + 1)

    tbl1.DataBodyRange.Cells(1, 3).Resize(JOBsheet.Cells(1, 1).CurrentRegion.Rows.Count, JOBsheet.Cells(1, 1).CurrentRegion.Columns.Count).Value = JOBsheet.Cells(1, 1).CurrentRegion.Value
    
    ' Close the workbook without saving changes
    JOBsheet.Parent.Close SaveChanges:=False
    
    tbl1.DataBodyRange.Cells(1, 1).Formula = "=INDEX(Tabela2[PEP],CORRESP([@Ordem],Tabela2[DR],0))"
    tbl1.DataBodyRange.Cells(1, 2).Formula = "=INDEX(Tabela2[PM],CORRESP([@Ordem],Tabela2[DR],0))"
    
    ' Loop each cell, test for Date, then format
     With tbl1.Range
        .AutoFilter Field:=9, Criteria1:="<=" & CLng(Date)
        On Error Resume Next
        Set vis = .Offset(1).Resize(.Rows.Count - 1).Columns(9).SpecialCells(xlCellTypeVisible)
        On Error GoTo 0
        .AutoFilter
    End With
    If Not vis Is Nothing Then
        With vis
            .Interior.Color = RGB(255, 199, 206)   ' light red
            .Font.Color = RGB(156, 0, 6)           ' dark red
        End With
    End If
    
    AddMateriaisToLista = True
    
End Function

Function TreatedDataJOB_ZTPP092_1320() As Worksheet

    Dim JOBwb       As Workbook
    Dim wb          As Workbook
    Dim JOBsheet    As Worksheet
    Dim dataArr As Variant
    Dim txtPath     As String
    Dim targetName  As String
    Dim ordem       As String
    Dim found       As Boolean
    Dim lastRow     As Long
    Dim lastCol     As Long
    Dim stopRow     As Long
    Dim i           As Long
    
    txtPath = "Q:\APPS\SAP\EP0\PCP_WAU_PAINEIS\MATERIAL_FALTANTE\JOB ZTPP092\JOB_ZTPP092_1320.txt"
    'txtPath = "C:\Users\andre\OneDrive - WEG EQUIPAMENTOS ELETRICOS S.A\Desenvolvimentos\Acionamentos\Gerar Lista de Materiais Faltantes SAP\JOB_ZTPP092_1320.txt"

    Workbooks.OpenText _
        Filename:=txtPath, _
        Origin:=xlMSDOS, _
        StartRow:=1, _
        DataType:=xlDelimited, _
        TextQualifier:=xlTextQualifierDoubleQuote, _
        ConsecutiveDelimiter:=False, _
        Tab:=False, _
        Semicolon:=False, _
        Comma:=False, _
        Space:=False, _
        Other:=True, _
        OtherChar:="|"
        
    ' Name of the workbook to find
    targetName = "JOB_ZTPP092_1320.txt"
    found = False
    
    ' Loop through all open workbooks
    For Each wb In Application.Workbooks
        If UCase(wb.Name) = UCase(targetName) Then
            Set JOBwb = wb
            found = True
            Exit For
        End If
    Next wb
    
    If Not found Then
        TreatedDataJOB_ZTPP092_1320 = Nothing
        Exit Function
    End If
    
    Set JOBsheet = JOBwb.Sheets(1)
    
    lastRow = JOBsheet.Cells(JOBsheet.Rows.Count, "A").End(xlUp).Row
    lastCol = JOBsheet.Cells(2, JOBsheet.Columns.Count).End(xlToLeft).Column

    dataArr = JOBsheet.Range(JOBsheet.Cells(1, 1), JOBsheet.Cells(lastRow, lastCol)).Value2
    
    stopRow = lastRow
    ordem = vbNullString
    
    For i = 1 To lastRow
        If Trim$(CStr(dataArr(i, 1))) = "" And Trim$(CStr(dataArr(i, 2))) = "" And Trim$(CStr(dataArr(i, 3))) = "" Then
            stopRow = i - 1
            Exit For
        ElseIf Trim$(CStr(dataArr(i, 3))) = "" And Trim$(CStr(dataArr(i, 4))) <> "" Then
            ordem = CStr(dataArr(i, 2))
        ElseIf Trim$(CStr(dataArr(i, 2))) = "" Then
            dataArr(i, 2) = ordem
        End If
    Next i
    
    JOBsheet.Range(JOBsheet.Cells(1, 1), JOBsheet.Cells(stopRow, lastCol)).Value2 = dataArr
    
    If stopRow < lastRow Then
        JOBsheet.Rows(stopRow + 1 & ":" & lastRow).ClearContents
    End If
    
    With JOBsheet.Range(JOBsheet.Cells(1, 1), JOBsheet.Cells(stopRow + 1, lastCol))
        .AutoFilter Field:=3, Criteria1:="=", Operator:=xlOr, Criteria2:="=Material"
        On Error Resume Next
        .Offset(1).Resize(.Rows.Count - 1).SpecialCells(xlCellTypeVisible).EntireRow.Delete
        On Error GoTo 0
        .AutoFilter
    End With
    
    JOBsheet.Rows(1).Delete
    JOBsheet.Columns(1).Delete
    
    lastRow = JOBsheet.Cells(JOBsheet.Rows.Count, "A").End(xlUp).Row
    
    JOBsheet.Range(JOBsheet.Cells(1, 7), JOBsheet.Cells(lastRow, 7)).Replace _
            What:=".", Replacement:="/", LookAt:=xlPart, SearchOrder:=xlByRows, MatchCase:=False
    
    Set TreatedDataJOB_ZTPP092_1320 = JOBsheet
    
End Function

Function OptimizeCodeExecution(enable As Boolean)
    With Application
        If enable Then
            ' Disable settings for optimization
            .ScreenUpdating = False
            .Calculation = xlCalculationManual
            .EnableEvents = False
        Else
            ' Re-enable settings after optimization
            .ScreenUpdating = True
            .Calculation = xlCalculationAutomatic
            .EnableEvents = True
        End If
    End With
End Function
