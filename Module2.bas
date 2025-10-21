Attribute VB_Name = "Module2"
Sub print_docs(nombre_doc As String, Tabla As String) ', rutaSave As String
Dim WDApp As Object
Dim WDDoc As Object
Dim myDocName As String
Dim dsMain As MailMergeDataSource
'Dim numRecord As Integer
'Dim impresora_actual As String
'Dim prn As Printer


'myDocName = "C:\Users\marco\Documents\Proyecto CT\Conexion - Torres\Reportes\" & nombre_doc & ".docx"
'myDocName = "\\server2\allusers\claudia\claudia\Reportes\" & nombre_doc & ".docx" ' Campana
myDocName = "C:\Users\Usuario\Documents\Reportes\" & nombre_doc & ".docx"
'myDocName = "\\10.66.68.9\allusers\claudia\claudia\Reportes\" & nombre_doc & ".docx" ' Campana
'myDocName = "\\10.66.68.9\ESCOBAR\Software\PD\Formularios\"


Set WDApp = CreateObject("Word.Application")

WDApp.Application.ScreenUpdating = False
WDApp.Application.DisplayAlerts = wdAlertsNone

'WDApp.Visible = True

Set WDDoc = WDApp.Documents.Open(FileName:=myDocName, PasswordDocument:="1237") ', PasswordDocument:="1237"

With WDDoc.MailMerge



'"C:\Program Files (x86)\Microsoft Visual Studio\VB98\Conexion\MiBase.accdb"
'        .OpenDataSource Name:=MyDataFile, LinkToSource:=True, Connection:= _
'        "Provider=Microsoft.ACE.OLEDB.12.0;User ID=Admin;Data Source=" & MyDataFile & ";Mode=Read;Extended Properties="""";" & "Jet OLEDB:Database Password=" & Form1.MyDbPassword & , SQLStatement:="SELECT * FROM `MiTabla`"   '& "Jet OLEDB:System database="""";Jet OLEDB:Registry Path="""";Jet OLEDB:Engine Type=6;J"
'        ", SQLStatement:="SELECT * FROM `MiTabla`"
        
     .OpenDataSource Name:=FormTR.MiConexion, LinkToSource:=True, PasswordDocument:="", Connection:= _
     "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & FormTR.MiConexion, SQLStatement:="SELECT * FROM `" & Tabla & "`"
     
     'User ID=Admin;
     '";Jet OLEDB:Database Password=" & Form1.MyDbPassword, _
     '"Provider=Microsoft.ACE.OLEDB.12.0;Data source=yourDatabase.accdb;Jet OLEDB:Database Password=yourPassword"

    .ViewMailMergeFieldCodes = False
    
    
    Set dsMain = .DataSource
    
    
    With dsMain
    
    'If Tabla = "tblTempRecibo" Then
        .ActiveRecord = wdFirstRecord
'    Else
'        If .FindRecord(FindText:=searchText, Field:=Campo) = True Then   '"lblItem"
'            numRecord = .ActiveRecord
'        End If
'    End If
    
    
    
    
'    Do
'        'Debug.Print .DataFields(4).Value & "/////" & Hoja2.Cells(14, 1).Text
'
'        If .DataFields(4).Value = Hoja2.Cells(14, 1).Text Then 'valor
'
'            numRecord = .ActiveRecord
'            Exit Do
'        End If
'
'        If .ActiveRecord <> .RecordCount Then .ActiveRecord = wdNextRecord
'
'    Loop Until .ActiveRecord = .RecordCount + 1

    
    End With
    Set dsMain = Nothing
    
End With


WDApp.Options.PrintBackground = True


WDDoc.PageSetup.PaperSize = wdPaperLegal 'xlPaperLegal

'impresora_actual = Printer.DeviceName
'
'If Printers.Count > 0 Then
'    For Each prn In Printers
'        If prn.DeviceName = "Microsoft Print to PDF" Then
'            Set Printer = prn
'            Exit For
'        End If
'    Next prn
'End If

WDDoc.PrintOut True

'WDDoc.PrintOut True, , , rutaSave & Form1.lblItem.Caption & "_" & nombre_doc & ".pdf", , , , , , , True

'ShellExecute hWnd, "open", rutaSave & Form1.lblItem.Caption & "_" & nombre_doc & ".pdf", vbNullString, vbNullString, SW_SHOWNORMAL


'If Printers.Count > 0 Then
'    For Each prn In Printers
'        If prn.DeviceName = impresora_actual Then
'            Set Printer = prn
'            Exit For
'        End If
'    Next prn
'End If



WDDoc.Close savechanges:=False
Set WDDoc = Nothing

WDApp.Options.PrintBackground = False
WDApp.Application.DisplayAlerts = wdAlertsAll
WDApp.Application.ScreenUpdating = True


WDApp.Quit wdDoNotSaveChanges
Set WDApp = Nothing

End Sub


