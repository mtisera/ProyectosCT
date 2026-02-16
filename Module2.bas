Attribute VB_Name = "Module2"

Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hWnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long



Function numID(FileTxt) As Long
Dim nuevo As String
Dim anterior As String
Dim rutaTxt As String
Dim filenum As Integer

filenum = FreeFile

rutaTxt = Module4.MyRutaFile & FileTxt
    
Open rutaTxt For Input As #filenum
    'While Not EOF(1)
    Line Input #filenum, anterior
    'Wend
Close #filenum

nuevo = CSng(anterior) + 1
    

Open rutaTxt For Output As #filenum
    Print #filenum, nuevo
Close #filenum

numID = anterior
End Function

Function Wmaskname(FileTxt As String, nuevo As String) As Long
Dim rutaTxt As String
Dim filenum As Integer

filenum = FreeFile

rutaTxt = Module4.MyRutaFile & FileTxt

Open rutaTxt For Output As #filenum
    Print #filenum, nuevo
Close #filenum


End Function

Function Rmaskname(FileTxt As String) As String
Dim rutaTxt As String
Dim maskname As String
Dim filenum As Integer

filenum = FreeFile

rutaTxt = Module4.MyRutaFile & FileTxt

Open rutaTxt For Input As #filenum
    Input #filenum, maskname
Close #filenum

Rmaskname = maskname

End Function



Function nombreC(nombrelbl As String)
 Select Case nombrelbl
    Case "cboServicio": nombreC = "Tipo Servicio"
    Case "txtValorServicio": nombreC = "Valor Servicio"
    Case "txtTrasladoOrigen": nombreC = "Traslado Origen"
    Case "txtTrasladoDestino": nombreC = "Traslado Destino"
    Case "txtTanatopraxia": nombreC = "Tanatopraxia"
    Case "txtImpInhumacion": nombreC = "Impuesto Inhumacion"
    Case "txtAsentarAfuera": nombreC = "Asentar Afuera"
    Case "txtTramitesJud": nombreC = "Tramites Judiciales"
    Case "txtCremacion": nombreC = "Cremacion"
    Case "txtOtros1": nombreC = "Otros 1"
    Case "txtOtros2": nombreC = "Otros 2"
    Case "txtOtros3": nombreC = "Otros 3"
    Case "txtOtros4": nombreC = "Otros 4"
    Case "txtOtros5": nombreC = "Fc I.M"
    Case "lblSumaAtenciones": nombreC = "Devolucion-Atencion"
    Case "lblSumaCoberturasNEx": nombreC = " Cobertura No Exenta"
    Case "lblSumaCoberturasEx": nombreC = "Cobertura Exenta"
End Select
End Function

Sub llenar_ceros()
    With Form1
    .txtValorServicio.Caption = 0
    .lblValorServicioIVA.Caption = 0
    .txtTrasladoOrigen.Text = 0
    .lblTrasladoOrigenIVA.Caption = 0
    .txtTrasladoDestino.Text = 0
    .lblTrasladoDestinoIVA.Caption = 0
    .txtTanatopraxia.Text = 0
    .lblTanatopraxiaIVA.Caption = 0
    .txtImpInhumacion.Text = 0
    .txtAsentarAfuera.Text = 0
    .lblAsentarAfueraIVA.Caption = 0
    .txtTramitesJud.Text = 0
    .lblTramitesJudIVA.Caption = 0
    .txtCremacion.Text = 0
    .lblCremacionIVA.Caption = 0
    .txtOtros1.Text = 0
    .lblOtros1IVA.Caption = 0
    .txtOtros2.Text = 0
    .lblOtros2IVA.Caption = 0
    .txtOtros3.Text = 0
    .lblOtros3IVA.Caption = 0
    .txtOtros4.Text = 0
    .lblOtros4IVA.Caption = 0
    .txtOtros5.Text = 0
    .lblTotalServicio.Caption = 0
    .lblTotalServicioIVA.Caption = 0
    .lblTotalTotal.Caption = 0
    .lblSumaAtenciones.Caption = 0
    .lblSumaCoberturasNEx.Caption = 0
    .lblSumCobNExIVA.Caption = 0
    .lblSumaCoberturasEx.Caption = 0

    
    End With
End Sub
Sub clearText(ElControl As Form)

Dim ctrol As Control



   'With ElControl 'Form1
    '.Label2.Caption = ""
    
    For Each ctrol In ElControl.Controls
    
        If TypeOf ctrol Is Label Then
            If Left(ctrol.Name, 3) = "lbl" Then
                ctrol.Caption = ""
            End If
    
        ElseIf TypeOf ctrol Is TextBox Then
            ctrol.Text = ""
            
        ElseIf TypeOf ctrol Is CheckBox Then
            ctrol.Value = "0"
        
        ElseIf TypeOf ctrol Is MaskEdBox Then
            ctrol.Mask = ""
            ctrol.Text = ""
            Select Case Left(ctrol.Name, 6)
            Case "txtDni": ctrol.Mask = ">a9.999.999"
            Case "txtFec": ctrol.Mask = "##/##/####"
            Case "txtHor": ctrol.Mask = "##:##"
            End Select
        
        ElseIf TypeOf ctrol Is ComboBox Then
            'Debug.Print ElControl.Name
            Select Case ctrol.Name
            Case "CboAño", "CboMes"
            Case Else: ctrol.Text = ""
            End Select
        End If
    
    Next
    
    
    'End With
End Sub

Sub print_docs(nombre_doc As String, Tabla As String) ', rutaSave As String
Dim WDApp As Object
Dim WDDoc As Object
Dim myDocName As String
Dim dsMain As MailMergeDataSource
Dim nombre_file As String
Dim numRecord As Integer
Dim impresora_actual As String
Dim prn As Printer


'myDocName = "C:\Users\marco\Documents\Proyecto CT\Conexion - Torres\Reportes\" & nombre_doc & ".docx"
myDocName = Module4.RUTA_REPORTES_WORD & nombre_doc & ".docx"  ' Usar constante centralizada
'myDocName = "\\10.66.68.9\allusers\claudia\claudia\Reportes\" & nombre_doc & ".docx" ' Campana
'myDocName = "\\10.66.68.9\ESCOBAR\Software\PD\Formularios\"
'myDocName = "C:\Users\Usuario\Documents\Reportes\" & nombre_doc & ".docx"


Set WDApp = CreateObject("Word.Application")

WDApp.Application.ScreenUpdating = False
WDApp.Application.DisplayAlerts = wdAlertsNone

'WDApp.Visible = True

Set WDDoc = WDApp.Documents.Open(filename:=myDocName, PasswordDocument:="1237") ', PasswordDocument:="1237"

With WDDoc.MailMerge



'"C:\Program Files (x86)\Microsoft Visual Studio\VB98\Conexion\MiBase.accdb"
'        .OpenDataSource Name:=MyDataFile, LinkToSource:=True, Connection:= _
'        "Provider=Microsoft.ACE.OLEDB.12.0;User ID=Admin;Data Source=" & MyDataFile & ";Mode=Read;Extended Properties="""";" & "Jet OLEDB:Database Password=" & Form1.MyDbPassword & , SQLStatement:="SELECT * FROM `MiTabla`"   '& "Jet OLEDB:System database="""";Jet OLEDB:Registry Path="""";Jet OLEDB:Engine Type=6;J"
'        ", SQLStatement:="SELECT * FROM `MiTabla`"
        
     .OpenDataSource Name:=Module4.MyDataFile, LinkToSource:=True, PasswordDocument:="", Connection:= _
     "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & Module4.MyDataFile, SQLStatement:="SELECT * FROM `" & Tabla & "`"
     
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

Function Week(dteValue As Date) As Integer
   'Monday is set as first day of week
   Dim lngDate As Long
   Dim intWeek As Integer

   'If january 1. is later then thursday, january 1. is not in week 1
   If Not Weekday("01/01/" & Year(dteValue), vbSaturday) > 4 Then 'vbMonday
      intWeek = 1
   Else
      intWeek = 0
   End If
   'Sets long-value for january 1.
   lngDate = CLng(CDate("01/01/" & Year(dteValue)))

   'Finds the first monday of year
   lngDate = lngDate + (8 - Weekday("01/01/" & Year(dteValue), vbSaturday)) 'vbMonday
   'Increases week by week until set date is passed
   While Not lngDate > CLng(CDate(dteValue))
      intWeek = intWeek + 1
      lngDate = lngDate + 7
   Wend
   'If the date set is not in week 1, this finds latest week previous year
   If intWeek = 0 Then
      intWeek = Week("31/12/" & Year(dteValue) - 1)
   End If
   Week = intWeek
End Function

