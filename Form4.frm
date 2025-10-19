VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.OCX"
Begin VB.Form Form4 
   BackColor       =   &H8000000E&
   Caption         =   "Descuentos"
   ClientHeight    =   4755
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   12885
   LinkTopic       =   "Form4"
   ScaleHeight     =   4755
   ScaleWidth      =   12885
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame5 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   800
      Left            =   3120
      TabIndex        =   12
      Top             =   840
      Width           =   9735
      Begin VB.ComboBox cboDescTipo 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   360
         ItemData        =   "Form4.frx":0000
         Left            =   120
         List            =   "Form4.frx":0010
         TabIndex        =   15
         Top             =   360
         Width           =   4815
      End
      Begin VB.TextBox txtValor 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Reference Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   5040
         TabIndex        =   14
         Top             =   360
         Width           =   2415
      End
      Begin VB.ComboBox cboAutoriza 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   360
         ItemData        =   "Form4.frx":0044
         Left            =   7560
         List            =   "Form4.frx":0051
         TabIndex        =   13
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label11 
         Caption         =   "Autorizó"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   225
         Left            =   7560
         TabIndex        =   18
         Top             =   120
         Width           =   2055
      End
      Begin VB.Label Label4 
         Caption         =   "Valor Sin IVA"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   345
         Left            =   5040
         TabIndex        =   17
         Top             =   120
         Width           =   2415
      End
      Begin VB.Label Label9 
         Caption         =   "Concepto"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   225
         Left            =   120
         TabIndex        =   16
         Top             =   120
         Width           =   4815
      End
   End
   Begin VB.PictureBox btnDel 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000E&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   1200
      Picture         =   "Form4.frx":006C
      ScaleHeight     =   495
      ScaleWidth      =   495
      TabIndex        =   11
      ToolTipText     =   "Eliminar"
      Top             =   840
      Width           =   495
   End
   Begin VB.PictureBox btnEdit 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000E&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   600
      Picture         =   "Form4.frx":0936
      ScaleHeight     =   495
      ScaleWidth      =   495
      TabIndex        =   10
      ToolTipText     =   "Editar"
      Top             =   840
      Width           =   495
   End
   Begin VB.PictureBox btnAdd 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000E&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   0
      Picture         =   "Form4.frx":1200
      ScaleHeight     =   495
      ScaleWidth      =   495
      TabIndex        =   9
      ToolTipText     =   "Nuevo"
      Top             =   840
      Width           =   495
   End
   Begin VB.PictureBox btnSave 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000E&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   1800
      Picture         =   "Form4.frx":1ACA
      ScaleHeight     =   495
      ScaleWidth      =   495
      TabIndex        =   8
      ToolTipText     =   "Guardar"
      Top             =   840
      Width           =   495
   End
   Begin VB.TextBox txtObsDesc 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000B&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   735
      Left            =   1320
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   7
      Top             =   3240
      Width           =   11535
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00C0C0FF&
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      TabIndex        =   0
      Top             =   120
      Width           =   12855
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0FF&
         Caption         =   "Nro. Item:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   255
         Index           =   0
         Left            =   9720
         TabIndex        =   6
         Top             =   240
         Width           =   975
      End
      Begin VB.Label ItemC 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0FF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   10800
         TabIndex        =   5
         Top             =   120
         Width           =   1815
      End
      Begin VB.Label txtFechaFallecimC 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0FF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   7200
         TabIndex        =   4
         Top             =   120
         Width           =   1815
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0FF&
         Caption         =   "Fecha Fallecim:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   5640
         TabIndex        =   3
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label txtNombreFallecidoC 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0FF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   1920
         TabIndex        =   2
         Top             =   120
         Width           =   3615
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0FF&
         Caption         =   "Nombre Fallecido:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   240
         Width           =   1575
      End
   End
   Begin MSComctlLib.ListView ListViewDesc 
      Height          =   1455
      Left            =   3240
      TabIndex        =   19
      Top             =   1680
      Width           =   9495
      _ExtentX        =   16748
      _ExtentY        =   2566
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   8388608
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   3
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "Concepto"
         Object.Width           =   8705
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Text            =   "Valor"
         Object.Width           =   4471
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Text            =   "Autorizó"
         Object.Width           =   3201
      EndProperty
   End
   Begin VB.Label Salir 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "T"
      BeginProperty Font 
         Name            =   "Wingdings 2"
         Size            =   24
         Charset         =   2
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000006&
      Height          =   495
      Left            =   12000
      TabIndex        =   25
      ToolTipText     =   "Salir"
      Top             =   4200
      Width           =   615
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000E&
      Caption         =   "Total IVA:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   225
      Left            =   1920
      TabIndex        =   24
      Top             =   1560
      Width           =   975
   End
   Begin VB.Label DescuentoIVA 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0C0C0&
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   375
      Left            =   1920
      TabIndex        =   23
      Top             =   1800
      Width           =   975
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000E&
      Caption         =   "Total Descuentos:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   225
      Left            =   120
      TabIndex        =   22
      Top             =   1560
      Width           =   1575
   End
   Begin VB.Label Label7 
      Alignment       =   1  'Right Justify
      BackColor       =   &H8000000E&
      Caption         =   "Detalle:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   480
      TabIndex        =   21
      Top             =   3240
      Width           =   735
   End
   Begin VB.Label TotalDescuento 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0E0FF&
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   375
      Left            =   120
      TabIndex        =   20
      Top             =   1800
      Width           =   1695
   End
End
Attribute VB_Name = "Form4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsT As ADODB.Recordset
Dim press_btn As Boolean
Dim itSel As Integer
Dim refresh_valor As Boolean
'Dim contar_click As Integer
Dim foco As Boolean
Dim OrigColor As String
Dim OrigFont As String



Private Sub cboAutoriza_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cboDescTipo_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub Form_Load()

    With Me
    .ListViewDesc.Enabled = True
    .Frame5.Visible = False
    .txtObsDesc.Enabled = False
    .ItemC.Caption = Form1.lblItem.Caption
    .txtNombreFallecidoC.Caption = Form1.txtNombreFallecido.Text
    .txtFechaFallecimC.Caption = Form1.txtFechaFallecim.Text
    End With
    
    OrigColor = Salir.BackColor
    OrigFont = Salir.ForeColor
    
    'contar_click = 0
    foco = False
    
    refresh_valor = False
    show_coberturaDesc
    
        
    If ListViewDesc.ListItems.Count > 0 Then
        Set ListViewDesc.SelectedItem = ListViewDesc.ListItems(1)
    End If
    
    press_btn = False

End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Salir.ForeColor = OrigFont
Salir.BackColor = OrigColor
End Sub

Private Sub ListViewDesc_GotFocus()
    foco = True
End Sub

Private Sub ListViewDesc_ItemClick(ByVal Item As MSComctlLib.ListItem)
Dim sql As String

If rsT Is Nothing Then
    MsgBox "no hay recordset seleccionado", vbOKOnly
    Exit Sub
End If

If Item.Tag = "" Then
    MsgBox "no encontrò TAG"
    Exit Sub  'ListViewCob.ListItems(1)
End If

Module2.clearText Me
'Me.txtObsDesc.Text = ""

itSel = Item.Index

'sql = "SELECT * FROM tblAuxDesc_Det WHERE (((tblAuxDesc_Det.Id)=" & Item.Tag & "));"
'
'Set rsT = Module4.Crear_Recordset(Module4.Conn, sql)

rsT.MoveFirst 'anular

rsT.Find "Id='" & Item.Tag & "'" 'anular

operDesc "LVClick", False

End Sub
Sub btnAdd_Click()
   
    With Me
    .ListViewDesc.Enabled = False
    .cboDescTipo.Text = ""
    .txtValor.Text = 0
    .cboAutoriza.Text = ""
    .txtObsDesc.Text = ""
    .txtObsDesc.Enabled = True
    .Frame5.Visible = True
    .btnDel.Enabled = False
    .btnDel.BackColor = &HC0C0C0
    .btnEdit.Enabled = False
    .btnEdit.BackColor = &HC0C0C0
    End With
    press_btn = True
End Sub



Sub btnDel_Click()
Dim Rta As Integer
    
     If Not foco Then
        MsgBox "Seleccionar Concepto en la Grilla", vbInformation + vbOKOnly
        Exit Sub
    End If
    
    Rta = MsgBox("Se Eliminarà el Descuento: " & ListViewDesc.SelectedItem & ". Desea Continuar?", vbInformation + vbOKCancel)
            
        If Rta = vbOK Then

            Module4.Conn.Execute "DELETE * FROM tblAuxDesc_Det WHERE (((tblAuxDesc_Det.Id)=" & ListViewDesc.ListItems(itSel).Tag & "));"
            
            Me.txtObsDesc.Text = ""
            
            refresh_valor = True 'pendiente
            show_coberturaDesc
        End If
        
    foco = False
    
End Sub

Sub btnEdit_Click()
       
    If Not foco Then
        MsgBox "Seleccionar Concepto en la Grilla", vbInformation + vbOKOnly
        Exit Sub
    End If
    
    
    With Me
    .ListViewDesc.Enabled = False
    .btnAdd.Enabled = False
    .btnAdd.BackColor = &HC0C0C0
    .btnDel.BackColor = &HC0C0C0
    .btnDel.Enabled = False
    .Frame5.Visible = True 'llenar los 3 campos desde el recordset
    .cboDescTipo.Text = .ListViewDesc.SelectedItem
    .txtValor.Text = .ListViewDesc.SelectedItem.SubItems(1)
    .cboAutoriza.Text = .ListViewDesc.SelectedItem.SubItems(2)
    .txtObsDesc.Enabled = True
    End With
    
    press_btn = True
End Sub

Sub btnSave_Click()

If Not press_btn Then
    MsgBox "Para Grabar antes Agregar/Editar", vbOKOnly + vbInformation
    Exit Sub
End If

If txtValor.Text = "" Then txtValor.Text = 0

'If rsT Is Nothing Then
'    MsgBox "No se estableciò conexiòn al recordset", vbCritical + vbOKOnly
'    Exit Sub
'End If

With Me

If .btnAdd.Enabled = True Then

    rsT.AddNew
    operDesc "Grabar", True
    
ElseIf .btnEdit.Enabled = True Then

    operDesc "Grabar", False
    
End If

.ListViewDesc.Enabled = True

If .Frame5.Visible = True Then .Frame5.Visible = False
    .btnAdd.Enabled = True
    .btnAdd.BackColor = &HFFFFFF
    .btnDel.Enabled = True
    .btnDel.BackColor = &HFFFFFF
    .btnEdit.BackColor = &HFFFFFF
    .btnEdit.Enabled = True
    .txtObsDesc.Enabled = False
End With
show_coberturaDesc
'If itSel = 0 Then itSel = 1
'Set ListViewDesc.SelectedItem = ListViewDesc.ListItems(itSel)
'ListViewDesc.SetFocus

press_btn = False
foco = False 'nuevo

refresh_valor = False
'contar_click = 0

End Sub

'Private Sub TotalDescuento_Change()
'If Me.TotalDescuento.Caption <> "" Then
'    Form1.lblSumaAtenciones.Caption = TotalDescuento.Caption
'    Form1.suma_valores
'End If
'End Sub

Private Sub txtValor_KeyPress(KeyAscii As Integer)

    If Not Module3.controlNros(KeyAscii) Then
        KeyAscii = 0
    Else
'        If contar_click = 0 Then
            refresh_valor = True
'            contar_click = contar_click + 1
'        End If
    End If
    
End Sub
Sub operDesc(tipo As String, nuevo_regDesc As Boolean)
Dim val_txt As Control
Dim i As Integer

For i = 1 To rsT.Fields.Count - 1
        'If new_reg Then Rs1.AddNew
    With rsT.Fields(i)
    
    'Debug.Print .Name
    Select Case i
    
    Case Is = 1
        If nuevo_regDesc Then .Value = Me.ItemC.Caption
   
    Case Else
        
        Set val_txt = Me.Controls(.Name)
        'Debug.Print .Name
        Select Case tipo
        Case "LVClick"
            
            If .Value <> "" Then
                val_txt = .Value
            Else
                val_txt = ""
            End If
            
            
        Case "Grabar"

                Select Case val_txt
                Case "": .Value = Null
                Case Else: .Value = val_txt
                End Select
             
        End Select
        
    End Select
   
    
    End With
    Set val_txt = Nothing
    
Next i

 
If tipo = "Grabar" Then
    rsT.UpdateBatch
End If

If Not refresh_valor Then
    If tipo = "Grabar" Then
        CreateObject("wscript.shell").Popup _
            "Informaciòn Guardada", 1, "Mensaje Exitoso"
    End If
End If

End Sub

Sub Salir_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    SetCursor LoadCursor(0, IDC_HAND)
    Salir.BackColor = &HFF&
    Salir.ForeColor = &HFFFFFF
End Sub

Private Sub Salir_Click()
Dim Rta As Integer

If Me.btnAdd.Enabled = False Or Me.btnEdit.Enabled = False Then
    Rta = MsgBox("La informaciòn no se ha guardado, desea salir?", vbInformation + vbOKCancel)
    If Rta = vbCancel Then Exit Sub
End If

If Not rsT Is Nothing Then
  If rsT.State = adStateOpen Then rsT.Close
End If
Set rsT = Nothing

Unload Me
End Sub

Sub show_coberturaDesc()
Dim lvwItem As ListItem 'this is necessary to directly reference the ListView control
Dim i As Integer
Dim sumarE As Single
Dim strSQL As String

'Dim rs2 As ADODB.Recordset

    
    ListViewDesc.ListItems.Clear
     
    'Set rs2 = Module4.Crear_Recordset(Module4.Conn, Module4.Cargar_ListView(individual))
    strSQL = "SELECT * FROM tblAuxDesc_Det WHERE (((tblAuxDesc_Det.txtItemServicio)='" & Me.ItemC.Caption & "'));"
    
'    Set rsT = New ADODB.Recordset
'
'    rsT.Open strSQL, Module4.Conn, adOpenKeyset, adLockOptimistic, adCmdText 'nuevo
    Set rsT = Module4.Crear_Recordset(Module4.Conn, strSQL)
    
    
     Do While Not rsT.EOF
        'MsgBox Rs.Fields.Item("c_ChequeadoT").Value
      
        Set lvwItem = ListViewDesc.ListItems.Add(, , IIf(IsNull(rsT.Fields(2).Value), "", rsT.Fields(2).Value))
        
        lvwItem.Tag = rsT("Id").Value
        
'        If rs2.Fields.Item("cCobConfirmada").Value = True Then
'            lvwItem.Checked = True
'        End If
        
        lvwItem.SubItems(1) = IIf(IsNull(rsT.Fields(3).Value), "", rsT.Fields(3).Value)
        lvwItem.SubItems(2) = IIf(IsNull(rsT.Fields(4).Value), "", rsT.Fields(4).Value) 'Trim(Str())

        
        'change the date format as required
        'lvwItem.SubItems(3) = rs2.Fields.Item("").Value
        
        


        rsT.MoveNext
    Loop
    'rs2.Close
    'Module4.Conn.Close
    'Set rs2 = Nothing
    'Set Module4.Conn = Nothing
    
    
    'Recorre todos los items y para sumar los SubItems
    For i = 1 To ListViewDesc.ListItems.Count
        
        sumarE = sumarE + Round(ListViewDesc.ListItems(i).SubItems(1))
        
    Next i
    Me.TotalDescuento.Caption = sumarE
    Me.DescuentoIVA.Caption = Round(sumarE * 0.21)
    
    If refresh_valor Then
           
        
        With Form1
        .lblSumaAtenciones.Caption = sumarE
        .suma_valores
        
        .oper "Grabar", False, .rstProc
        
'        Module4.Conn.Execute "UPDATE MiTabla SET lblSumaAtenciones = '" & .lblSumaAtenciones.Caption & _
'                    "', lblTotalServicio = '" & .lblTotalServicio.Caption & _
'                    "', lblTotalServicioIVA = '" & .lblTotalServicioIVA.Caption & _
'                    "', lblTotalTotal = '" & .lblTotalTotal.Caption & _
'                    "' WHERE lblItem = '" & Me.ItemC & "'"
        
        End With
        
    End If
    
    
    
    
End Sub


