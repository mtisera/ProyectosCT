Attribute VB_Name = "Module4"
Public Const IDC_HAND = 32649&
Public Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
Public Declare Function LoadCursor Lib "user32" Alias "LoadCursorA" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long

Public MyRutaFile As String
Public MyDataFile As String
Public Conn As ADODB.Connection

' ========== SISTEMA DE CACHE PARA COMBOS (Optimizacion WiFi) ==========
Public CacheCombo As Collection  ' Cache para datos de ComboBoxes
Public CacheInicializado As Boolean  ' Flag para saber si el cache esta listo

' ========== RUTAS DEL SERVIDOR (CONFIGURACION CENTRALIZADA) ==========
Public Const RUTA_SERVIDOR As String = "\\server2\allusers\sistware\PD01\Support\"
'Public Const RUTA_SERVIDOR As String = "C:\Users\marco\Documents\Proyecto CT\Conexion - Torres\"
'Public Const RUTA_SERVIDOR As String = "\\10.66.68.9\allusers\sistware\PD01\Support\"
Public Const RUTA_LOCAL As String = "C:\temp\"
Public Const RUTA_CHANGAS As String = "\\server2\allusers\claudia\claudia\Nueva Changas\"
Public Const RUTA_REPORTES_WORD As String = "\\server2\allusers\claudia\claudia\Reportes\"
Public Const RUTA_REPORTES_EXCEL As String = "\\server2\allusers\Jorge\"
Public UsandoCacheLocal As Boolean  ' Flag para saber si estamos usando cache local

' ========== OPCION: USAR CACHE LOCAL (True = mas rapido en WiFi, False = datos siempre actualizados) ==========
' IMPORTANTE: Desactivado porque multiples usuarios usan la aplicacion
Public Const USAR_CACHE_LOCAL As Boolean = False


'Global rs As ADODB.Recordset eliminado 08/02/2024
Sub Main()
Dim MiBase As String
Dim ruta As String


ruta = "C:\temp"

On Error GoTo FormLoadErr


    If Dir(ruta, vbDirectory) = "" Then
        MkDir ruta
        If Err.Number <> 0 Then
            MsgBox "No se pudo crear el directorio", vbCritical
            Err.Clear
        End If
    End If

    If Format(Now, "dd/MM/YYYY") > CDate("05/05/2026") Then
        Exit Sub
    End If
    
    MiBase = "MiBase.accdb"


    Set Conn = Abre_Conexion(MiBase)

    ' Inicializar cache para ComboBoxes (Optimizacion WiFi)
    InicializarCache


    Form1.Show
    
    Exit Sub
   
FormLoadErr:
    MsgBox "salto de Form"

    If Not Conn Is Nothing Then
        If Conn.State = adStateOpen Then Conn.Close
    End If
    Set Conn = Nothing
    
    If Err <> 0 Then
        MsgBox Err.Source & "-->" & Err.Description, , "Error"
    End If


End Sub



Function Abre_Conexion(MiBaseT As String) As ADODB.Connection
Dim con As ADODB.Connection
Dim rutaOrigen As String
Dim rutaDestino As String

    ' Ruta original del servidor
    MyRutaFile = RUTA_SERVIDOR
    UsandoCacheLocal = False

    ' Solo intentar cache local si esta habilitado
    If USAR_CACHE_LOCAL Then
        rutaOrigen = RUTA_SERVIDOR & MiBaseT
        rutaDestino = RUTA_LOCAL & MiBaseT

        ' Intentar copiar base de datos a cache local para mejor rendimiento
        On Error Resume Next
        If Dir(rutaOrigen) <> "" Then
            ' Solo copiar si el archivo local no existe o es mas viejo
            If Dir(rutaDestino) = "" Or FileDateTime(rutaOrigen) > FileDateTime(rutaDestino) Then
                FileCopy rutaOrigen, rutaDestino
            End If

            ' Usar cache local si existe
            If Dir(rutaDestino) <> "" Then
                MyRutaFile = RUTA_LOCAL
                UsandoCacheLocal = True
            End If
        End If
        On Error GoTo 0
    End If

    Set con = New ADODB.Connection
    MyDataFile = MyRutaFile & MiBaseT

    With con
        .Provider = "Microsoft.ACE.OLEDB.12.0" & ";" & "Jet OLEDB:Database Password=;"
        .Open MyDataFile
    End With

    Set Abre_Conexion = con
    Set con = Nothing

End Function

' ========== SINCRONIZAR CAMBIOS AL SERVIDOR ==========
Sub SincronizarAlServidor()
Dim rutaLocal As String
Dim rutaServidor As String

    If Not UsandoCacheLocal Then Exit Sub

    rutaLocal = RUTA_LOCAL & "MiBase.accdb"
    rutaServidor = RUTA_SERVIDOR & "MiBase.accdb"

    On Error Resume Next
    ' Cerrar conexion antes de copiar
    If Not Conn Is Nothing Then
        If Conn.State = adStateOpen Then Conn.Close
    End If

    ' Copiar de local al servidor
    FileCopy rutaLocal, rutaServidor

    ' Reabrir conexion
    Set Conn = Abre_Conexion("MiBase.accdb")
    On Error GoTo 0
End Sub
' Crea un recorset con registros y campos determinados - Localizada en el Cliente
Function Crear_Recordset(con As ADODB.Connection, sql1 As String) As ADODB.Recordset
Dim rs_CR As ADODB.Recordset
    If con Is Nothing Then
        Set Crear_Recordset = Nothing
        Exit Function
    End If
    
    If con.State <> adStateOpen Then
       MsgBox "La conexion esta cerrada", vbCritical
       Set Crear_Recordset = Nothing
       Exit Function
    End If
    
    Set rs_CR = New ADODB.Recordset
    rs_CR.CursorLocation = adUseClient
    
    'Debug.Print sql1
    rs_CR.Open sql1, con, adOpenStatic, adLockOptimistic, adCmdText
    
    Set Crear_Recordset = rs_CR
    'Debug.Print sql1
    Set rs_CR = Nothing
End Function

'Abre tabla completa - Localizada en el Servidor

Function Abrir_Recordset(Tabla As String) As ADODB.Recordset
Dim rsAR As ADODB.Recordset
    If Conn Is Nothing Then
        Set Abrir_Recordset = Nothing
        Exit Function
    End If
    
    If Conn.State <> adStateOpen Then
       MsgBox "La conexion esta cerrada", vbCritical
       Set Abrir_Recordset = Nothing
       Exit Function
    End If
    
    Set rsAR = New ADODB.Recordset
    rsAR.CursorLocation = adUseServer  ' Optimizado: Cliente en lugar de Servidor para mejor rendimiento en WiFi
    rsAR.Open Source:=Tabla, _
        ActiveConnection:=Conn, _
        CursorType:=adOpenDynamic, _
        LockType:=adLockOptimistic, _
        Options:=adCmdTable
    
    Set Abrir_Recordset = rsAR
    
    Set rsAR = Nothing
End Function
'-----------------------------------------------------------------------------------------




Sub cierre_conexion()
If Not Conn Is Nothing Then
   If Conn.State = adStateOpen Then Conn.Close
End If
Set Conn = Nothing
End Sub


'Busca recordset-------------------------------------------------
Sub sel_combo(formulario As Form)

Dim nom_Ctrol As Control

For Each nom_Ctrol In formulario.Controls

    If TypeOf nom_Ctrol Is ComboBox Then

    'MsgBox nom_Ctrol.Name
'    If Left(nom_Ctrol.Name, 3) = "cbo" Then
       
        Select Case nom_Ctrol.Name
        
            
            Case "cboTraumatico", "cboTanatopraxia", "cboOficio", "cboDiario", "cboVaCura", "cboToque", "cboVaFamiliaCrem", "cboEsperaCeniza", "cboCeremoniaCierre", "cboVaFamiliaTraslado", "cboSabeHoraTraslado", "cboMetalica" '"cboCorregir"
                carga_combo nom_Ctrol, "tblAuxBinario" ', "SiNo"

            Case "cboColoca1", "cboColoca2", "cboColoca3", "cboColoca4", "cboTanato1", "cboTanato2", "cboColocaCapilla", "cboPlaca", "cboTrasladoColocar", "cboBuscaCura", "cboChequeaLI", "cboBuscaMasas", "cboDirige", "cboFunebre", "cboLibre", "cboPlanchada", "cboLimpiezaAuto", "cboSoldador", "cboRemise1", "cboRemise2", "cboRemise3", "cboLevantaCapilla", "cboTrasladoCrematorio", "cboTraslado"
                carga_combo nom_Ctrol, "tblAuxChicos" ', "Chicos"

            Case "cboLocalidadRealFall", "cboLocalidadFallecim", "cboLocalActualFall", "cboPartidoActualFall", "cboLocalidadDestinoFinal"
                carga_combo nom_Ctrol, "tblAuxLocalidad" ', "Localidad"

            Case "cboPartidoRealFall", "cboPartidoFallecim", "cboPartidoDestinoFinal"
                 carga_combo nom_Ctrol, "tblAuxPartido" ', "Partido"

            Case "cboTipoDniFall", "cboTipoDNITitular", "cboTipoDniAut"
                carga_combo nom_Ctrol, "tblAuxTipoDNI" ', "TipoDNI"

            Case "cboAzafata1", "cboAzafata2", "cboAzafata3", "cboAzafata4"
                carga_combo nom_Ctrol, "tblAuxAzafatas" ', "Azafata"

            Case "cboProvNacimFall", "cboProvRealFall", "cboProvFallecim", "cboProvActualFall"
                carga_combo nom_Ctrol, "tblAuxProvincia" ', "Provincia"

            Case "cboAtendio", "cboPersCobroT", "cboPersCobro" '"cboCobroForma"
                carga_combo nom_Ctrol, "tblAuxAtendio" ', "Atendio"

            Case "cboVehiculoCrematorio", "cboVehiculoTraslado"
                carga_combo nom_Ctrol, "tblAuxVehiculoTraslado" ', "cboVehiculoTraslado"
                 
            Case "cboFormaCobroCob"
                carga_combo nom_Ctrol, "tblAuxCobroForma"
            Case "CboAÒo"
                carga_combo nom_Ctrol, "tblAuxAÒo"
            Case "CboMes", "cboCondicion", "cboDescTipo", "cboAutoriza"
                
            Case "cboServicio"
                If Form1.cboMetalica.Text = "Si" Then carga_combo nom_Ctrol, "tblAuxServicioG"
                If Form1.cboMetalica.Text = "No" Then carga_combo nom_Ctrol, "tblAuxServicio"
            Case "cboCorregir"
                carga_combo nom_Ctrol, "tblAuxTimeSlots"
            Case Else
                'Debug.Print nom_Ctrol.Name
                carga_combo nom_Ctrol, "tblAux" & Right(nom_Ctrol.Name, Len(nom_Ctrol.Name) - 3) ', nom_Ctrol.Name
                
        End Select

    End If
Next
 
Set nom_Ctrol = Nothing

   
End Sub

' ========== FUNCION OPTIMIZADA CON CACHE ==========
Sub carga_combo(Ctrl As Control, tabla1 As String)
Dim rstTemp As ADODB.Recordset
Dim colDatos As Collection
Dim i As Long
Dim valor As Variant

On Error Resume Next

' Intentar obtener datos del cache
If CacheInicializado Then
    Set colDatos = CacheCombo(tabla1)
    If Not colDatos Is Nothing Then
        ' Usar datos del cache (muy rapido, sin acceso a red)
        For i = 1 To colDatos.Count
            Ctrl.AddItem colDatos(i)
        Next i
        Exit Sub
    End If
End If
On Error GoTo 0

' Si no hay cache, cargar de la base de datos y guardar en cache
Set rstTemp = Module4.Abrir_Recordset(tabla1)
If rstTemp Is Nothing Then Exit Sub

Set colDatos = New Collection

Do Until rstTemp.EOF
    valor = rstTemp.Fields(1).Value
    Ctrl.AddItem valor
    colDatos.Add valor  ' Guardar en coleccion temporal
    rstTemp.MoveNext
Loop

' Guardar en cache global para proximas cargas
On Error Resume Next
If CacheInicializado Then
    CacheCombo.Add colDatos, tabla1
End If
On Error GoTo 0

rstTemp.Close
Set rstTemp = Nothing
Set colDatos = Nothing

End Sub

' ========== INICIALIZAR CACHE AL INICIO ==========
Sub InicializarCache()
    Set CacheCombo = New Collection
    CacheInicializado = True
End Sub

' ========== LIMPIAR CACHE ==========
Sub LimpiarCache()
    If Not CacheCombo Is Nothing Then
        Set CacheCombo = Nothing
    End If
    Set CacheCombo = New Collection
End Sub

Function Cargar_ListView(valor1 As Integer)

Dim strSQL As String

Select Case valor1
        Case 1
            
            strSQL = "SELECT tblTiritas.lblItemT, " & _
                        "tblTiritas.txtFechaCobroT, " & _
                        "tblTiritas.txtHoraDepositoT, " & _
                        "tblTiritas.txtPropReciboT," & _
                        "tblTiritas.cboDetalleT, " & _
                        "tblTiritas.cboFormaCobroT, " & _
                        "tblTiritas.txtValorT, " & _
                        "tblTiritas.cboPersCobroT, " & _
                        "tblTiritas.Id, " & _
                        "tblTiritas.c_ChequeadoT " & _
                    "From tblTiritas WHERE (((tblTiritas.lblItemT)='" & Form2.lblItemT.Caption & "'));"
        Case 2
            
            strSQL = "SELECT tblAuxCob_Det.Id, " & _
                        "tblAuxCob_Det.txtItemServicio, " & _
                        "tblAuxCob_Det.cboCobNombre, " & _
                        "tblAuxCob_Det.txtValor, " & _
                        "tblAuxCob_Det.lblCondicion, " & _
                        "tblAuxCob_Det.txtFechaDocComp, " & _
                        "tblAuxCob_Det.txtFechaEnvioDoc, " & _
                        "tblAuxCob_Det.txtDestinoEnvioDoc, " & _
                        "tblAuxCob_Det.txtFechaCobro, " & _
                        "tblAuxCob_Det.cboFormaCobroCob, " & _
                        "tblAuxCob_Det.txtMontoCobrado, " & _
                        "tblAuxCob_Det.txtReintegro, " & _
                        "tblAuxCob_Det.txtFCNumeroCob, " & _
                        "tblAuxCob_Det.txtRealFacCob, " & _
                        "tblAuxCob_Det.txtObsCob, " & _
                        "tblAuxCob_Det.txtObsCobertura, " & _
                        "tblAuxCob_Det.cCobConfirmada " & _
                "FROM tblAuxCob_Det WHERE (((tblAuxCob_Det.txtItemServicio)='" & Form3.ItemC.Caption & "'));"
        
        Case 3
        
            strSQL = "SELECT tblAuxDesc_Det.Id, " & _
                        "tblAuxDesc_Det.txtItemServicio, " & _
                        "tblAuxDesc_Det.cboDescTipo, " & _
                        "tblAuxDesc_Det.txtValor, " & _
                        "tblAuxDesc_Det.cboAutoriza," & _
                        "tblAuxDesc_Det.txtObsDesc " & _
                "FROM tblAuxDesc_Det WHERE (((tblAuxDesc_Det.txtItemServicio)='" & Form1.lblItem.Caption & "'));"

'        Case 3
'
'            strSQL = "SELECT tblTiritas.lblItemT, " & _
'                        "tblTiritas.txtFechaCobroT, " & _
'                        "tblTiritas.txtHoraDepositoT, " & _
'                        "tblTiritas.txtPropReciboT," & _
'                        "tblTiritas.cboDetalleT, " & _
'                        "tblTiritas.cboFormaCobroT, " & _
'                        "tblTiritas.txtValorT, " & _
'                        "tblTiritas.cboPersCobroT, " & _
'                        "tblTiritas.Id, " & _
'                        "tblTiritas.c_ChequeadoT " & _
'                    "From tblTiritas WHERE (((tblTiritas.txtFechaCobroT)>=#" & Format(lblFechaInicio.Caption, "mm/dd/yyyy") & "#" & _
'                    "AND (tblTiritas.txtFechaCobroT)<=#" & Format(lblFechaFinal.Caption, "mm/dd/yyyy") & "#));"
    
    End Select

    Cargar_ListView = strSQL


End Function

' ========== CREAR CARPETA PREVENTIS ==========
' Crea una carpeta en la ruta de Preventis cuando el servicio tiene cobertura Preventis
' Formato: \\server2\archivos comunes\PREVENTIS\Bajas de Preventis\MM_YYYY\APELLIDO_Nombre_DDMMAA_Plan
Sub CrearCarpetaPreventis(nombreFallecido As String, fechaFallecimiento As String, tipoCobertura As String)
Dim rutaBase As String
Dim rutaMes As String
Dim nombreCarpeta As String
Dim planPreventis As String
Dim fechaFormateada As String
Dim nombreFormateado As String
Dim partes() As String
Dim apellido As String
Dim nombres As String
Dim i As Integer

    ' Solo procesar si la cobertura es de Preventis
    If Left(tipoCobertura, 9) <> "Preventis" Then Exit Sub

    ' Extraer el plan de Preventis (Bronze, Silver, Gold, etc.)
    planPreventis = Trim(Mid(tipoCobertura, 11))
    If planPreventis = "" Then planPreventis = "SinPlan"

    ' Ruta base de Preventis
    rutaBase = "\\server2\allusers\archivos comunes\PREVENTIS\Bajas de Preventis\"

    ' Crear carpeta del mes actual (formato: MM_YYYY)
    rutaMes = rutaBase & Format(Now, "mm") & "_" & Format(Now, "yyyy") & "\"

    ' Crear carpeta del mes si no existe
    On Error Resume Next
    If Dir(rutaBase, vbDirectory) = "" Then
        MkDir rutaBase
    End If
    If Dir(rutaMes, vbDirectory) = "" Then
        MkDir rutaMes
    End If
    On Error GoTo 0

    ' Formatear la fecha de fallecimiento (de dd/mm/yyyy a DDMMAA)
'    If Len(fechaFallecimiento) >= 9 And fechaFallecimiento <> "__/__/____" Then
'        fechaFormateada = Left(fechaFallecimiento, 2) & Mid(fechaFallecimiento, 4, 2) & Right(Mid(fechaFallecimiento, 7, 4), 2)
'    Else
'        fechaFormateada = Format(Now, "ddmmyy")
'    End If
    
    fechaFormateada = Format(fechaFallecimiento, "ddmmyy")
    

    ' Formatear el nombre del fallecido
    ' Asume formato: "APELLIDO, Nombre1 Nombre2" o "APELLIDO Nombre1 Nombre2"
    nombreFormateado = nombreFallecido

    ' Buscar si tiene coma (formato: APELLIDO, Nombres)
    If InStr(nombreFormateado, ",") > 0 Then
        partes = Split(nombreFormateado, ",")
        apellido = Trim(partes(0))
        If UBound(partes) >= 1 Then
            nombres = Trim(partes(1))
        Else
            nombres = ""
        End If
    Else
        ' Si no tiene coma, tomar la primera palabra como apellido
        partes = Split(nombreFormateado, " ")
        apellido = Trim(partes(0))
        nombres = ""
        For i = 1 To UBound(partes)
            If Trim(partes(i)) <> "" Then
                If nombres <> "" Then nombres = nombres & " "
                nombres = nombres & Trim(partes(i))
            End If
        Next i
    End If

    ' Reemplazar espacios por guiones bajos en los nombres
    nombres = Replace(nombres, " ", "_")

    ' Limpiar caracteres no validos para nombres de carpeta
    apellido = QuitarAcentos(apellido)
    nombres = QuitarAcentos(nombres)
    planPreventis = QuitarAcentos(planPreventis)

    ' Construir nombre de la carpeta: APELLIDO_Nombre_DDMMAA_Plan
    nombreCarpeta = apellido
    If nombres <> "" Then nombreCarpeta = nombreCarpeta & "_" & nombres
    nombreCarpeta = nombreCarpeta & "_" & fechaFormateada & "_" & planPreventis

    ' Crear la carpeta del fallecido
    On Error Resume Next
    If Dir(rutaMes & nombreCarpeta, vbDirectory) = "" Then
        MkDir rutaMes & nombreCarpeta
'        If Err.Number = 0 Then
'            Debug.Print "Carpeta Preventis creada: " & rutaMes & nombreCarpeta
'        Else
'            Debug.Print "Error al crear carpeta Preventis: " & Err.Description
'        End If
    End If
    On Error GoTo 0

End Sub

' ========== CREAR CARPETA DEFUNCIONES ==========
  Sub CrearCarpetaDefuncion(nombreFallecido As String, fechaFallecimiento As String)
  Dim rutaBase As String
  Dim rutaAnio As String
  Dim rutaMes As String
  Dim nombreCarpeta As String
  Dim fechaFormateada As String
  Dim nombreFormateado As String
  Dim anioActual As String
  Dim mesActual As String

      anioActual = Format(Now, "yyyy")
      mesActual = Format(Now, "mm")

      rutaBase = "\\server2\allusers\archivos comunes\00-OPERACIONES\01-DEFUNCIONES ASENTADAS\"
      rutaAnio = rutaBase & "DEFUNCIONES " & anioActual & "\"
      rutaMes = rutaAnio & anioActual & "-" & mesActual & "\"

      On Error Resume Next
      If Dir(rutaBase, vbDirectory) = "" Then MkDir rutaBase
      If Dir(rutaAnio, vbDirectory) = "" Then MkDir rutaAnio
      If Dir(rutaMes, vbDirectory) = "" Then MkDir rutaMes
      On Error GoTo 0

'      If Len(fechaFallecimiento) >= 10 And fechaFallecimiento <> "__/__/____" Then
'          fechaFormateada = Left(fechaFallecimiento, 2) & Mid(fechaFallecimiento, 4, 2) & Mid(fechaFallecimiento, 7, 4)
'      Else
'          fechaFormateada = Format(Now, "ddmmyyyy")
'      End If

      fechaFormateada = Format(fechaFallecimiento, "ddmmyyyy")

      nombreFormateado = Replace(nombreFallecido, " ", "_")
      nombreFormateado = Replace(nombreFormateado, ",", "")
      nombreFormateado = QuitarAcentos(nombreFormateado)

      nombreCarpeta = fechaFormateada & "_" & nombreFormateado

      On Error Resume Next
      If Dir(rutaMes & nombreCarpeta, vbDirectory) = "" Then
          MkDir rutaMes & nombreCarpeta
      End If
      On Error GoTo 0

  End Sub




Public Function QuitarAcentos(ByVal texto As String) As String
    Dim conAcentos As String
    Dim sinAcentos As String
    Dim caracteresInvalidos As String
    Dim i As Integer

    resultado = texto
    caracteresInvalidos = "\/:*?""<>|"

    For i = 1 To Len(caracteresInvalidos)
        resultado = Replace(resultado, Mid(caracteresInvalidos, i, 1), "")
    Next i
    
    
    conAcentos = "·‡‰‚¡¿ƒ¬ÈËÎÍ…»À ÌÏÔÓÕÃœŒÛÚˆÙ”“÷‘˙˘¸˚⁄Ÿ‹€Ò—"
    sinAcentos = "aaaaAAAAeeeeEEEEiiiiIIIIooooOOOOuuuuUUUUnN"

    For i = 1 To Len(conAcentos)
        texto = Replace(texto, Mid$(conAcentos, i, 1), _
                               Mid$(sinAcentos, i, 1))
    Next i

    QuitarAcentos = texto
End Function



