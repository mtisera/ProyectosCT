Attribute VB_Name = "Module3"

Function NumLetrasPais(valor As Currency, Pais As String) As String

    Dim lyCantidad As Currency, lyCentavos As Long, lnDigito As Byte, lnPrimerDigito As Byte, lnSegundoDigito As Byte, lnTercerDigito As Byte, lcBloque As String, lnNumeroBloques As Byte, lnBloqueCero
    Dim laUnidades As Variant, laDecenas As Variant, laCentenas As Variant, i As Variant 'Si esta como Option Explicit
    Dim ValorEntero As Long
    Dim cant_letras As String

    Pais = UCase(Pais)
    
    valor = Round(valor, 2)
    lyCantidad = Abs(Int(valor))
    ValorEntero = lyCantidad
    lyCentavos = (valor - lyCantidad) * 100
  
    cant_letras = ValorALetras(ValorEntero)
    
    Select Case Pais
    Case "MX"
        NumLetrasPais = cant_letras & " " & IIf(ValorEntero = 1, "PESO", "PESOS") & " " & Format(Str(lyCentavos), "00") & "/100 M.N."
    Case "EC"
        LetrasCentavos = Trim(ValorALetras(lyCentavos))
        NumLetrasPais = cant_letras & " " & IIf(ValorEntero = 1, "DOLAR", "DOLARES") & " con " & LetrasCentavos & " CENTAVOS DE DOLAR"
    Case "ES"
        LetrasCentavos = Trim(ValorALetras(lyCentavos))
        NumLetrasPais = cant_letras & " " & IIf(ValorEntero = 1, "EURO", "EUROS") & " con " & LetrasCentavos & " CeNTIMOS"
    Case "AR"
        
    Case Else
        NumLetrasPais = cant_letras & " con " & Format(Str(lyCentavos), "00") & "/100 "
    End Select
    
    
End Function


Function ValorALetras(valor As Long) As String

    Dim lyCantidad As Currency, lnDigito As Byte, lnPrimerDigito As Byte, lnSegundoDigito As Byte, lnTercerDigito As Byte, lcBloque As String, lnNumeroBloques As Byte, lnBloqueCero
    Dim laUnidades As Variant, laDecenas As Variant, laCentenas As Variant, i As Variant 'Si esta como Option Explicit
    Dim ValorEntero As Long

    valor = Round(valor, 2)
    lyCantidad = Int(valor)
    ValorEntero = lyCantidad
    laUnidades = Array("UN", "DOS", "TRES", "CUATRO", "CINCO", "SEIS", "SIETE", "OCHO", "NUEVE", "DIEZ", "ONCE", "DOCE", "TRECE", "CATORCE", "QUINCE", "DIECISEIS", "DIECISIETE", "DIECIOCHO", "DIECINUEVE", "VEINTE", "VEINTIUN", "VEINTIDOS", "VEINTITRES", "VEINTICUATRO", "VEINTICINCO", "VEINTISEIS", "VEINTISIETE", "VEINTIOCHO", "VEINTINUEVE")
    laDecenas = Array("DIEZ", "VEINTE", "TREINTA", "CUARENTA", "CINCUENTA", "SESENTA", "SETENTA", "OCHENTA", "NOVENTA")
    laCentenas = Array("CIENTO", "DOSCIENTOS", "TRESCIENTOS", "CUATROCIENTOS", "QUINIENTOS", "SEISCIENTOS", "SETECIENTOS", "OCHOCIENTOS", "NOVECIENTOS")
    lnNumeroBloques = 1
    
    Do
        lnPrimerDigito = 0
        lnSegundoDigito = 0
        lnTercerDigito = 0
        lcBloque = ""
        lnBloqueCero = 0
        For i = 1 To 3
            lnDigito = lyCantidad Mod 10
            If lnDigito <> 0 Then
                Select Case i
                Case 1
                    lcBloque = " " & laUnidades(lnDigito - 1)
                    lnPrimerDigito = lnDigito
                Case 2
                    If lnDigito <= 2 Then
                        lcBloque = " " & laUnidades((lnDigito * 10) + lnPrimerDigito - 1)
                    Else
                    lcBloque = " " & laDecenas(lnDigito - 1) & IIf(lnPrimerDigito <> 0, " Y", Null) & lcBloque
                    End If
                    lnSegundoDigito = lnDigito
                Case 3
                    lcBloque = " " & IIf(lnDigito = 1 And lnPrimerDigito = 0 And lnSegundoDigito = 0, "CIEN", laCentenas(lnDigito - 1)) & lcBloque
                    lnTercerDigito = lnDigito
                End Select
            Else
                lnBloqueCero = lnBloqueCero + 1
            End If
            lyCantidad = Int(lyCantidad / 10)
            If lyCantidad = 0 Then
                Exit For
            End If
        Next i
        Select Case lnNumeroBloques
            Case 1
                ValorALetras = lcBloque
            Case 2
                ValorALetras = lcBloque & IIf(lnBloqueCero = 3, Null, " MIL") & ValorALetras
            Case 3
                ValorALetras = lcBloque & IIf(lnPrimerDigito = 1 And lnSegundoDigito = 0 And lnTercerDigito = 0, " MILLON", " MILLONES") & ValorALetras
        End Select
        lnNumeroBloques = lnNumeroBloques + 1
    Loop Until lyCantidad = 0
    
End Function

Sub Reportes(wbk_name As String, sheet_name As String)

Dim Cell As Excel.Range
Dim lrow_crem As Integer
Dim i As Integer
Dim valor As String
Dim obj_Excel As Excel.Application
Dim obj_Libro As Workbook
Dim obj_Sheet As Worksheet
Dim rs1 As ADODB.Recordset
Dim sFileName As String
Dim sql As String
Dim fecha_inicio As String

Application.ScreenUpdating = False

On Error GoTo errorhandler


sFileName = Module4.RUTA_REPORTES_EXCEL & wbk_name  ' Usar constante centralizada
'sFileName = "\\10.66.68.9\ESCOBAR\Reportes" & wbk_name 'Escobar
'sFileName = "C:\Users\marco\Documents\Proyecto CT\Conexion - copia\" & wbk_name


Form1.cierre_recordset

fecha_inicio = InputBox("Fecha Comienzo Analisis", "Reportes")

Select Case sheet_name

Case "Seguimiento"



sql = "SELECT MiTabla.lblItem, " & _
        "MiTabla.txtFechaFallecim, " & _
        "MiTabla.txtNombreFallecido, " & _
        "MiTabla.txtFechaRecCD, " & _
        "MiTabla.cboAtendio, " & _
        "MiTabla.cboCobertura, " & _
        "tblAuxCob_Det.Id, " & _
        "tblAuxCob_Det.cboCobNombre, " & _
        "tblAuxCob_Det.txtReintegro, " & _
        "tblAuxCob_Det.cCobConfirmada, " & _
        "tblAuxCob_Det.txtFechaDocComp, " & _
        "tblAuxCob_Det.txtFechaEnvioDoc, " & _
        "tblAuxCob_Det.txtFechaCobro, " & _
        "tblAuxCob_Det.txtValor, " & _
        "tblAuxCob_Det.lblCondicion, " & _
        "tblAuxCob_Det.txtRealFacCob, " & _
        "tblAuxCob_Det.txtMontoCobrado, " & _
        "tblAuxCob_Det.cboFormaCobroCob, " & _
        "tblAuxCob_Det.txtFCNumeroCob, " & _
        "tblAuxCob_Det.txtDestinoEnvioDoc, " & _
        "tblAuxCob_Det.txtObsCob " & _
    "FROM MiTabla INNER JOIN tblAuxCob_Det ON MiTabla.lblItem = tblAuxCob_Det.txtItemServicio " & _
    "WHERE (MiTabla.txtFechaFallecim)>=#" & fecha_inicio & "#"  '1/1/2020

Case "Crematorio"
sql = "SELECT MiTabla.lblItem, " & _
        "MiTabla.txtFechaFallecim, " & _
        "MiTabla.FechaAlta, " & _
        "MiTabla.cboTipoOperacion, " & _
        "MiTabla.cboTipoCremacion, " & _
        "MiTabla.txtNombreFallecido, " & _
        "MiTabla.cboCrematorio, " & _
        "MiTabla.cboMetalica, " & _
        "MiTabla.lblTamañoAtaud, " & _
        "MiTabla.cboEstadoCrem, " & _
        "MiTabla.txtFechaCremacion, " & _
        "MiTabla.txtFechaFliaAvisada, " & _
        "MiTabla.txtFechaEntrega, " & _
        "MiTabla.txtNroFcCrematorio, " & _
        "MiTabla.cboAtendio " & _
        "FROM MiTabla " & _
        "WHERE (MiTabla.FechaAlta)>=#" & fecha_inicio & "#"   '#1/1/2020#"

Case "Descuentos"
sql = "SELECT MiTabla.lblItem, " & _
        "MiTabla.txtFechaFallecim, " & _
        "MiTabla.txtNombreFallecido, " & _
        "MiTabla.cboAtendio, " & _
        "tblAuxDesc_Det.cboDescTipo, " & _
        "tblAuxDesc_Det.txtValor, " & _
        "tblAuxDesc_Det.cboAutoriza, " & _
        "tblAuxDesc_Det.txtObsDesc " & _
    "FROM MiTabla INNER JOIN tblAuxDesc_Det ON MiTabla.lblItem = tblAuxDesc_Det.txtItemServicio " & _
    "WHERE (MiTabla.txtFechaFallecim)>=#" & fecha_inicio & "#"   '#1/1/2020#"

End Select


Set rs1 = Module4.Crear_Recordset(Module4.Conn, sql)


If rs1.RecordCount > 0 Then
    
    
    
    If IsFileOpen(sFileName) Then
        MsgBox "Archivo " & wbk_name & " en Uso!", vbInformation + vbOKOnly
    Else
        
        
        
    'MsgBox Left(wbk_name, Len(wbk_name) - 5)
       
    ' --  Nueva referencia a Excel y nuevo referencia al Libro
    Set obj_Excel = New Excel.Application  'CreateObject("Excel.Application")
    
    'Debug.Print sFileName
    obj_Excel.DisplayAlerts = False
        ' -- Abrir el libro
        'Set obj_Libro = .Workbooks(Left(wbk_name, Len(wbk_name) - 5))
    Set obj_Libro = obj_Excel.Workbooks.Open(sFileName) 'obj_Excel.Workbooks.Open(sFileName)
    
    Set obj_Sheet = obj_Libro.Sheets(sheet_name)
  
  
    
      
        ' -- Asignamos El valor Maximo del Progress teniendo
        ' -- como dato la cantidad de items en el ListView
        With Form1
        If Not .ProgressBar1 Is Nothing Then
            .ProgressBar1.Max = rs1.RecordCount
            If Not .ProgressBar1.Visible Then .ProgressBar1.Visible = True
        End If
        End With
   
    
        With obj_Sheet
            .AutoFilterMode = False
            
            Select Case sheet_name
            
            Case "Seguimiento"
                    
            rs1.MoveFirst
                Do Until rs1.EOF
                    
                    If rs1.Fields(6).Value <> "No Tiene" Then
                        
                        Set Cell = .Columns("A:A").Find(What:=Trim$(rs1!lblItem & "-" & rs1!ID), LookIn:=xlFormulas, _
                            LookAt:=xlWhole, SearchOrder:=xlByRows, SearchDirection:=xlNext, _
                            MatchCase:=False, SearchFormat:=False)

                        If Cell Is Nothing Then
                            lrow_crem = .Range("A" & .Rows.Count).End(xlUp).Row
                            i = lrow_crem + 1
                        Else
                            i = Cell.Row
                        End If
                        
                        'evalua en recordset si el  campo es true o false
                        If rs1!cCobConfirmada = True Then
                            valor = "SI"
                            Else
                            valor = "NO"
                        End If
                        
                        
                        .Cells(i, 1) = rs1!lblItem & "-" & rs1!ID
                        .Cells(i, 2) = rs1!lblItem
                        .Cells(i, 3) = rs1!txtFechaFallecim 'txtNombreFallecido '.Cells(celda.Row, 2)
                        .Cells(i, 4) = rs1!txtNombreFallecido '.Cells(celda.Row, 15)
                        .Cells(i, 5) = rs1!cboCobNombre '.Cells(celda.Row, 124)
                        .Cells(i, 6) = rs1!txtReintegro
                        .Cells(i, 7) = valor
                        .Cells(i, 8) = rs1!txtFechaRecCD
                        .Cells(i, 10) = rs1!txtFechaDocComp
                        .Cells(i, 12) = rs1!txtFechaEnvioDoc
                        .Cells(i, 14) = rs1!txtFechaCobro
                        .Cells(i, 17) = Val(rs1!txtValor)
                        .Cells(i, 18) = rs1!lblCondicion
                        .Cells(i, 19) = Val(rs1!txtRealFacCob) 'salta aca
                        .Cells(i, 20) = Val(rs1!txtMontoCobrado)
                        .Cells(i, 22) = rs1!cboFormaCobroCob
                        .Cells(i, 23) = rs1!txtFCNumeroCob
                        .Cells(i, 24) = rs1!txtDestinoEnvioDoc
                        .Cells(i, 25) = rs1!cboAtendio
                        .Cells(i, 27) = rs1!txtObsCob
                    End If
                    If Not Form1.ProgressBar1 Is Nothing Then
                     ' -- Aumentamos en 1 la propiedad value
                       Form1.ProgressBar1.Value = Form1.ProgressBar1.Value + 1
                    End If
                    
                rs1.MoveNext
                Loop
                .Range("A3:Y3").AutoFilter
                
            Case "Crematorio"
            
            
            rs1.MoveFirst
            
                Do Until rs1.EOF
                
                    'Select Case rs1!cboTipoOperacion
                    valor = InStr(1, rs1!cboTipoOperacion, "Cremacion", vbTextCompare)
                    If valor > 0 Then
                    
                        'Case "Cremaciï¿½n", "Sepelio y Cremaciï¿½n", "Traslado y Cremaciï¿½n", "Sepelio, Traslado y Cremaciï¿½n"
                        
                        Set Cell = .Columns("A:A").Find(What:=Trim$(rs1!lblItem), LookIn:=xlFormulas, _
                            LookAt:=xlWhole, SearchOrder:=xlByRows, SearchDirection:=xlNext, _
                            MatchCase:=False, SearchFormat:=False)

                            If Cell Is Nothing Then
                                lrow_crem = .Range("A" & .Rows.Count).End(xlUp).Row
                                i = lrow_crem + 1
                            Else
                                i = Cell.Row
                            End If
                        
                            .Cells(i, 1) = rs1!lblItem
                            .Cells(i, 2) = rs1!txtFechaFallecim
                            .Cells(i, 3) = rs1!cboTipoOperacion
                            .Cells(i, 4) = rs1!txtNombreFallecido
                            .Cells(i, 5) = rs1!cboCrematorio
                            .Cells(i, 6) = rs1!cboMetalica
                            .Cells(i, 7) = rs1!lblTamañoAtaud
                            .Cells(i, 8) = rs1!cboTipoCremacion
                            .Cells(i, 9) = rs1!cboEstadoCrem
                            .Cells(i, 10) = rs1!txtFechaCremacion
                            .Cells(i, 11) = rs1!txtFechaFliaAvisada
                            .Cells(i, 12) = rs1!txtFechaEntrega
                            .Cells(i, 13) = rs1!txtNroFcCrematorio
                            .Cells(i, 14) = rs1!cboAtendio
        
                    'End Select
                    End If
                    
                    If Not Form1.ProgressBar1 Is Nothing Then
                     ' -- Aumentamos en 1 la propiedad value
                       Form1.ProgressBar1.Value = Form1.ProgressBar1.Value + 1
                    End If
                    
                    rs1.MoveNext
                Loop
                .Range("A1:J1").AutoFilter
                
            Case "Descuentos"
            
            rs1.MoveFirst
                Do Until rs1.EOF
                
                    'Select Case rs1.Fields(5).Value
                    
                        'Case "Atenciï¿½n", "Descuento", "Deducciones"
                        
                        Set Cell = .Columns("A:A").Find(What:=Trim$(rs1!lblItem), LookIn:=xlFormulas, _
                            LookAt:=xlWhole, SearchOrder:=xlByRows, SearchDirection:=xlNext, _
                            MatchCase:=False, SearchFormat:=False)

                            If Cell Is Nothing Then
                                lrow_crem = .Range("A" & .Rows.Count).End(xlUp).Row
                                i = lrow_crem + 1
                            Else
                                i = Cell.Row
                            End If
                        
                            .Cells(i, 1) = rs1!lblItem
                            .Cells(i, 2) = rs1!txtFechaFallecim
                            .Cells(i, 3) = rs1!txtNombreFallecido
                            .Cells(i, 4) = rs1!cboDescTipo
                            .Cells(i, 5) = rs1!txtValor
                            .Cells(i, 6) = rs1!cboAutoriza
                            .Cells(i, 7) = rs1!txtObsDesc
                            .Cells(i, 8) = rs1!cboAtendio
        
                    'End Select
                    
                    If Not Form1.ProgressBar1 Is Nothing Then
                     ' -- Aumentamos en 1 la propiedad value
                       Form1.ProgressBar1.Value = Form1.ProgressBar1.Value + 1
                    End If
                    
                    rs1.MoveNext
                Loop
                .Range("A1:H1").AutoFilter
            End Select
            
        
        
        End With
        
        If Not Form1.ProgressBar1 Is Nothing Then
           Form1.ProgressBar1.Value = 0
           Form1.ProgressBar1.Visible = False
        End If
        
        
        
        obj_Libro.Save 'SaveAs "Z:\Jorge\Cremaciones.xlsm" '& Left(ThisWorkbook.Name, InStr(ThisWorkbook.Name, ".") - 1) ' & Format(Now(), "hh:mm")  '& ".xls"
        obj_Libro.Close
        
        Set Cell = Nothing
        Set obj_Sheet = Nothing
        Set obj_Libro = Nothing
        
        
        
        'Set .xlShtBase = Nothing
        
        obj_Excel.DisplayAlerts = True
        obj_Excel.Quit
        Set obj_Excel = Nothing
        
        
        
        CreateObject("wscript.shell").Popup _
            "Fin Actualizacion Archivo " & wbk_name, 2, "Mensaje Exitoso"
        
        '.refresh_records
    
    End If

End If
rs1.Close
Set rs1 = Nothing

Application.ScreenUpdating = True



'Form1.MousePointer = vbDefault

Exit Sub
errorhandler:

    MsgBox "ERROR EN REPORTE:" & wbk_name
    MsgBox Err & ": " & Error(Err)
   ' MsgBox Rs1!lblItem & "-" & Rs1!txtFechaFallecim & "-" & Rs1!txtNombreFallecido

        ' -- Abrir el libro
        'Set obj_Libro = .Workbooks(Left(wbk_name, Len(wbk_name) - 5))
    Set obj_Sheet = Nothing
    Set obj_Libro = Nothing
    Set obj_Excel = Nothing

    Form1.MousePointer = vbDefault

Application.ScreenUpdating = True
End Sub

Function IsFileOpen(filename As String)
    Dim filenum As Integer, errnum As Integer

    On Error Resume Next   ' Turn error checking off.
    filenum = FreeFile()   ' Get a free file number.
    ' Attempt to open the file and lock it.
    Open filename For Input Lock Read As #filenum
    Close filenum          ' Close the file.
    errnum = Err           ' Save the error number that occurred.
    On Error GoTo 0        ' Turn error checking back on.

    ' Check to see which error occurred.
    Select Case errnum

        ' No error occurred.
        ' File is NOT already open by another user.
        Case 0
         IsFileOpen = False

        ' Error number for "Permission Denied."
        ' File is already opened by another user.
        Case 70
            IsFileOpen = True

        ' Another error occurred.
        Case Else
            Error errnum
    End Select

End Function

Function controlNros(valor As Integer) As Boolean

'    If Form2.cboPersCobroT.Text = "Fabiï¿½n" Then
'        Select Case valor
'        Case 48 To 57, vbKeyDelete, vbKeyClear, vbKeyBack, vbKeyTab, vbKeyLeft, vbKeyRight, 45: controlNros = True
'        Case Else: controlNros = False
'        End Select
'    Else
        Select Case valor
        Case 48 To 57, vbKeyDelete, vbKeyClear, vbKeyBack, vbKeyTab, vbKeyLeft, vbKeyRight: controlNros = True
        Case Else: controlNros = False
        End Select
'    End If
End Function
