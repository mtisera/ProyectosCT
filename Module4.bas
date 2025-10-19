Attribute VB_Name = "Module4"
Public Const IDC_HAND = 32649&
Public Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
Public Declare Function LoadCursor Lib "user32" Alias "LoadCursorA" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long

Public MyRutaFile As String
Public MyDataFile As String
Public Conn As ADODB.Connection


'Global rs As ADODB.Recordset eliminado 08/02/2024
Sub Main()
Dim MiBase As String

   

On Error GoTo FormLoadErr

'    If Format(Now, "dd/MM/YYYY") > CDate("05/05/2021") Then
'        Exit Sub
'    End If
    
    MiBase = "MiBase.accdb"
    
    
    Set Conn = Abre_Conexion(MiBase)
   
    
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
'Dim MyRutaFile As String
'Dim MyDataFile As String
Dim con As ADODB.Connection
    
    
    'MyRutaFile = "\\server2\allusers\sistware\PD01\Support\" ' Campana
    'MyRutaFile = "\\10.66.68.9\ESCOBAR\Software\PD\Support\" ' Escobar
    MyRutaFile = "\\10.66.68.9\allusers\sistware\PD01\Support\" ' Campana
    
    'MyRutaFile = App.Path & "\"
    'MyRutaFile = "C:\Users\marco\Documents\Proyecto CT\Conexion - Torres\"
    
    Set con = New ADODB.Connection

    MyDataFile = MyRutaFile & MiBaseT
    
    With con
        .Provider = "Microsoft.ACE.OLEDB.12.0" & ";" & "Jet OLEDB:Database Password=;"
        .Open MyDataFile
    End With
    
    Set Abre_Conexion = con
    
    Set con = Nothing
  
End Function
' Crea un recorset con registros y campos determinados - Localizada en el Cliente
Function Crear_Recordset(con As ADODB.Connection, sql1 As String) As ADODB.Recordset
Dim rs_CR As ADODB.Recordset
    If con Is Nothing Then
        Set Crear_Recordset = Nothing
        Exit Function
    End If
    
    If con.State <> adStateOpen Then
       MsgBox "La conexión está cerrada", vbCritical
       Set Crear_Recordset = Nothing
       Exit Function
    End If
    
    Set rs_CR = New ADODB.Recordset
    rs_CR.CursorLocation = adUseClient
    
    'Debug.Print sql1
    rs_CR.Open sql1, con, adOpenStatic, adLockOptimistic, adCmdText
    
    Set Crear_Recordset = rs_CR
    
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
       MsgBox "La conexión está cerrada", vbCritical
       Set Abrir_Recordset = Nothing
       Exit Function
    End If
    
    Set rsAR = New ADODB.Recordset
    rsAR.CursorLocation = adUseServer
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
        
            
            Case "cboTraumatico", "cboTanatopraxia", "cboOficio", "cboDiario", "cboVaCura", "cboToque", "cboVaFamiliaCrem", "cboEsperaCeniza", "cboCeremoniaCierre", "cboVaFamiliaTraslado", "cboSabeHoraTraslado", "cboCorregir", "cboMetalica"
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
            Case "CboAño", "CboMes", "cboCondicion", "cboDescTipo", "cboAutoriza"
            
            Case "cboServicio"
                If Form1.cboMetalica.Text = "Si" Then carga_combo nom_Ctrol, "tblAuxServicioG"
                If Form1.cboMetalica.Text = "No" Then carga_combo nom_Ctrol, "tblAuxServicio"
            Case Else
                'Debug.Print nom_Ctrol.Name
                carga_combo nom_Ctrol, "tblAux" & Right(nom_Ctrol.Name, Len(nom_Ctrol.Name) - 3) ', nom_Ctrol.Name
                
        End Select

    End If
Next
 
Set nom_Ctrol = Nothing

   
End Sub

Sub carga_combo(Ctrl As Control, tabla1 As String) ', campo As String


Dim rstTemp As ADODB.Recordset

'On Error GoTo ErrCombo

Set rstTemp = Module4.Abrir_Recordset(tabla1)


Do Until rstTemp.EOF
    'Debug.Print Ctrl.Name
'    Select Case Ctrl.Name
'
'        Case "cboAutoriza" ', "cboMetalica"
'
'            Select Case rstTemp.Fields(1).Value
'
'            Case "Fabián", "Jorge", "Lorena", "Luciana", "Marcos"
'
'                Ctrl.AddItem (rstTemp.Fields(1).Value)
'
'            End Select
'        Case Else
            Ctrl.AddItem (rstTemp.Fields(1).Value)
            'Debug.Print rstTemp.Fields(1).Value
       
'    End Select
    rstTemp.MoveNext
        
Loop
    
rstTemp.Close
Set rstTemp = Nothing

'ErrCombo:
'MsgBox "ErrCombo " & Ctrl.Name
'rstTemp.Close
'Set rstTemp = Nothing
    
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

