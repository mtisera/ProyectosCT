Attribute VB_Name = "Module1"

Sub CompletarLibro()



Dim ItemNro As String
Dim Servicio_N As String
'Dim libro_changas As String
Dim fecha_fallecimiento As String
Dim nombre_fallecido As String
Dim actividad As String
Dim chicos As String
Dim Control As String
Dim fila_origen As Excel.Range
Dim fila_destino As Excel.Range
Dim rango_destino As Excel.Range
'Dim Valor_Changas As Range
Dim LastRow As Integer
Dim val_manejar As Integer
Dim val_colocar As Integer
Dim c_pos As Integer
Dim fecha_habilitacion As String
Dim hora_habilitacion As String
Dim fecha_sepelio As String
Dim hora_sepelio As String
Dim Tipo_Cobertura As String
Dim hoja As String
Dim flag As Boolean

Dim myRuta As String
Dim oWB As Excel.Workbook
Dim oWCampos As Excel.Worksheet
Dim oWBase As Excel.Worksheet
Dim oWOperacion As Excel.Worksheet

On Error GoTo errorhandler

'myRuta = "C:\Users\marco\Documents\Proyecto CT\Conexion - Torres\"
myRuta = "\\server2\allusers\claudia\claudia\Nueva Changas\"

Set oWB = GetObject(myRuta & "Changas 2017.xlsx") '"C:\Users\IEN 271\Desktop\sample.xlsx"
Set oWBase = oWB.Worksheets("Base")
Set oWCampos = oWB.Worksheets("Campos")




With oWCampos.Range("D3:D11")  'xlShtCamposd3:d10
    ItemNro = .Cells(1, 1)
    Servicio_N = .Cells(2, 1)
    fecha_fallecimiento = Format(.Cells(3, 1), "dd-mmm-yy")
    nombre_fallecido = .Cells(4, 1)
    fecha_habilitacion = Format(.Cells(5, 1), "dd-mmm-yy")
    hora_habilitacion = CDate(.Cells(6, 1))
    fecha_sepelio = Format(.Cells(7, 1), "dd-mmm-yy")
    hora_sepelio = CDate(.Cells(8, 1))
    Tipo_Cobertura = .Cells(9, 1)
End With

'Abrir Libro Pago Changas
'
'TestFileOpened "Z:\archivos comunes\Claudia\Nueva Changas\" & libro_changas

'If IsFileOpen("Z:\Claudia\Claudia\Nueva Changas\" & libro_changas) Then
'        ' Display a message stating the file in use.
'        'MsgBox "File already in use!"
'        '
'        ' Add code here to handle case where file is open by another
'        ' user.
'        '
'    Else
'        Application.DisplayAlerts = False
'        ' Display a message stating the file is not in use.
'        'MsgBox "File not in use!"
'        ' Open the file in Microsoft Excel.
'        Workbooks.Open "Z:\Claudia\Claudia\Nueva Changas\" & libro_changas
'        '
'        ' Add code here to handle case where file is NOT open by another
'        ' user.
'        Application.DisplayAlerts = True
'End If

'declarar nombre sheet "Base" cells
'Set Valor_Changas = Form1.xlShtBase.Cells(39, 2)     'Workbooks(libro_changas).Sheets("Base").Cells

With oWBase 'Valor_Changas xlShtBase
drive_int_mun = .Cells(39, 2)
drive_ext_mun = .Cells(53, 2)
coloca_int_mun = .Cells(37, 2)
coloca_ext_mun = .Cells(51, 2)
drive_int = .Cells(13, 2)
drive_ext = .Cells(27, 2)
coloca_int = .Cells(11, 2)
coloca_ext = .Cells(25, 2)
lava_auto = .Cells(17, 2) 'cambiar cuando Javier empiece a cobrar fijo
lava_auto_mun = .Cells(43, 2) 'cambiar cuando Javier empiece a cobrar fijo
lava_auto_mun_ext = .Cells(31, 2)
levanta_capilla = .Cells(20, 2)
levanta_capilla_mun = .Cells(46, 2)
levanta_capilla_mun_ext = .Cells(60, 2)
soldar = .Cells(18, 2)
dirige = .Cells(12, 2)
tanato1 = .Cells(9, 2)
tanato2 = .Cells(10, 2)
traslado_crem = .Cells(19, 2)
End With


'For x = 1 To numrows
For Each fila_origen In oWCampos.Range("A12:D35").Rows         'xlShtCampos   Hoja2.Range("Nombres_Changas").Rows    'Workbooks(libro_actual).Sheets(nombre_hoja).Range("Nombres_Changas").Rows
        'Copiar datos: nombre chicos y actividad
    If fila_origen.Cells(1, 4) <> "" Then
       
        hoja = fila_origen.Cells(1, 1)
        actividad = fila_origen.Cells(1, 2)
        chicos = fila_origen.Cells(1, 4)
        Control = fecha_fallecimiento & nombre_fallecido & chicos
        
        Set oWOperacion = oWB.Worksheets(CStr(hoja)) 'set xlShtOperacion =xlApp.Sheets(CStr(hoja))
        
        With oWOperacion       'Workbooks(libro_changas).Sheets(CStr(hoja))
        LastRow = .Cells(.Rows.Count, "A").End(xlUp).Row
        End With
        
        Set rango_destino = oWOperacion.Range("A2:A" & LastRow)  'xlApp.Sheets(CStr(hoja)) 'Workbooks(libro_changas).Sheets(CStr(hoja)).Range("A2:A" & LastRow)
            
        flag = False
        If hoja = "Operaciones" Then
            For Each fila_destino In rango_destino.Rows
                With fila_destino
                    If .Cells(1, 1) = Control Then
                        fila = .Cells.Row
                        flag = True
                        Exit For
                    End If
                End With
            Next
        End If
                
        If Not flag Then fila = LastRow + 1
                
        With oWOperacion  'xlShtOperacion      'Workbooks(libro_changas).Sheets(CStr(hoja))
        If Not flag Then
        .Cells(fila, 1) = Control
        .Cells(fila, 2) = ItemNro
        .Cells(fila, 3) = chicos
        .Cells(fila, 4) = fecha_fallecimiento
        .Cells(fila, 5) = nombre_fallecido
        .Cells(fila, 6) = Servicio_N
        End If
            
        'If CStr(hoja) = "Comisiones" Then .Cells(fila, 7) = Tipo_Cobertura 'actividad
            
        If CStr(hoja) = "Azafatas" Then
            .Cells(fila, 7) = fecha_habilitacion
            .Cells(fila, 8) = hora_habilitacion
            .Cells(fila, 9) = fecha_sepelio
            .Cells(fila, 10) = hora_sepelio
        End If
            
        If CStr(hoja) = "Operaciones" Then
        
            If Left(Servicio_N, 9) = "Municipal" Then
                                             
                Select Case chicos
                Case "Panchi", "Daniel", "Cristian", "Tomás", "Jonathan": val_manejar = drive_int_mun: val_colocar = coloca_int_mun: val_lava = lava_auto_mun: val_capilla = levanta_capilla_mun: c_pos = 11
                Case Else: val_manejar = drive_ext_mun: val_colocar = coloca_ext_mun: val_lava = lava_auto_mun_ext: val_capilla = levanta_capilla_mun_ext: c_pos = 12
                End Select
                
                Select Case actividad
                'Case "Dirige": .Cells(1, 7) = 127
                Case "Coloca": .Cells(fila, 8) = val_colocar
                Case "Fúnebre", "Planchada", "Libre", "Remis": .Cells(fila, c_pos) = val_manejar
                Case "Limpieza Autos": .Cells(fila, 14) = val_lava
                Case "Levanta Capilla": .Cells(fila, 15) = val_capilla
                End Select
                    
            Else
                
                Select Case chicos
                Case "Panchi", "Daniel", "Cristian", "Tomás", "Jonathan": val_manejar = drive_int: val_colocar = coloca_int: val_lava = lava_auto: val_capilla = levanta_capilla: c_pos = 11
                Case Else: val_manejar = drive_ext: val_colocar = coloca_ext: val_lava = lava_auto_mun_ext: val_capilla = levanta_capilla_mun_ext: c_pos = 12
                End Select
                
                Select Case actividad
                Case "Dirige": .Cells(fila, 7) = dirige
                Case "Coloca": .Cells(fila, 8) = val_colocar
                Case "Fúnebre", "Planchada", "Libre", "Remis": .Cells(fila, c_pos) = val_manejar
                Case "Soldar": .Cells(fila, 13) = soldar
                Case "Limpieza Autos": .Cells(fila, 14) = val_lava
                Case "Levanta Capilla": .Cells(fila, 15) = val_capilla
                End Select
                
            End If
                    
            Select Case actividad
            Case "Tanatopraxia 1": .Cells(fila, 9) = tanato1
            Case "Tanatopraxia 2": .Cells(fila, 10) = tanato2
            Case "Traslado": .Cells(fila, 16) = "?"
            Case "Traslado Crematorio": .Cells(fila, 17) = traslado_crem
            Case "Traslado Localidad": .Cells(fila, 18) = "?"
            End Select
            
            
                    
'                        If .Cells(1, 2) < ver Then
'                            .Delete
'                        End If
    
        End If
        End With
    End If
Next
        

'If ver > 0 Then
'    ver = ver + 1
'    Workbooks(libro_actual).Sheets(nombre_hoja).Cells(15, 18) = ver
'End If

Set fila_origen = Nothing
Set fila_destino = Nothing
Set rango_destino = Nothing

Set oWCampos = Nothing
Set oWBase = Nothing
Set oWOperacion = Nothing
Set oWB = Nothing


Exit Sub
errorhandler:

    'Set xlShtOperacion = Nothing
    Set fila_origen = Nothing
    Set fila_destino = Nothing
    Set rango_destino = Nothing
    'Set Valor_Changas = Nothing
    'xlWbk.Close
Set oWCampos = Nothing
Set oWBase = Nothing
Set oWOperacion = Nothing
'oWB.Close
Set oWB = Nothing


    'Set xlRng = Nothing
    'Set xlShtCampos = Nothing
    'Set xlWbk = Nothing
    
'    xlApp.Quit
'    xlApp.DisplayAlerts = True
'    Set xlApp = Nothing
    
    MsgBox Err.Description

    MsgBox "ERROR EN PROCEDIMIENTO COMPLETARLIBRO"
    MsgBox Err & ": " & Error(Err)
    MsgBox Control & "-" & actividad

End Sub


'Function IsFileOpen(filename As String)
'    Dim filenum As Integer, errnum As Integer
'
'    On Error Resume Next   ' Turn error checking off.
'    filenum = FreeFile()   ' Get a free file number.
'    ' Attempt to open the file and lock it.
'    Open filename For Input Lock Read As #filenum
'    Close filenum          ' Close the file.
'    errnum = Err           ' Save the error number that occurred.
'    On Error GoTo 0        ' Turn error checking back on.
'
'    ' Check to see which error occurred.
'    Select Case errnum
'
'        ' No error occurred.
'        ' File is NOT already open by another user.
'        Case 0
'         IsFileOpen = False
'
'        ' Error number for "Permission Denied."
'        ' File is already opened by another user.
'        Case 70
'            IsFileOpen = True
'
'        ' Another error occurred.
'        Case Else
'            Error errnum
'    End Select
'
'End Function





