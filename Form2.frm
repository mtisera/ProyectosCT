VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.OCX"
Begin VB.Form Form2 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Depósito por Buzón"
   ClientHeight    =   9210
   ClientLeft      =   120
   ClientTop       =   765
   ClientWidth     =   14880
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form2"
   ScaleHeight     =   9210
   ScaleWidth      =   14880
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox picEdit 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   8880
      Picture         =   "Form2.frx":0000
      ScaleHeight     =   495
      ScaleWidth      =   495
      TabIndex        =   60
      Top             =   6840
      Width           =   495
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Height          =   2055
      Left            =   9480
      TabIndex        =   40
      Top             =   6600
      Width           =   5175
      Begin VB.TextBox txtIMRefin 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   3720
         TabIndex        =   55
         Top             =   1080
         Width           =   1335
      End
      Begin VB.ComboBox cboAtendioF 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   360
         Left            =   840
         TabIndex        =   42
         Top             =   120
         Width           =   2055
      End
      Begin VB.TextBox txtFechaPrimerPago 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   3120
         TabIndex        =   46
         Top             =   1560
         Width           =   1455
      End
      Begin VB.TextBox txtCuotasRefin 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   840
         TabIndex        =   45
         Top             =   1560
         Width           =   735
      End
      Begin VB.TextBox txtValorRefin 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   1560
         TabIndex        =   43
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label lblFechaRefin 
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   3720
         TabIndex        =   59
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label lblValorTotalRefin 
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   1560
         TabIndex        =   44
         Top             =   1080
         Width           =   1335
      End
      Begin VB.Label lblIVARefin 
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   3720
         TabIndex        =   56
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label Label25 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "IVA:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   3360
         TabIndex        =   54
         Top             =   720
         Width           =   375
      End
      Begin VB.Label Label24 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Valor Total Fin.:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   120
         TabIndex        =   53
         Top             =   1200
         Width           =   1455
      End
      Begin VB.Label Label23 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "I.M:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   3360
         TabIndex        =   52
         Top             =   1200
         Width           =   375
      End
      Begin VB.Label GrabaF 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0FF&
         Caption         =   "þ"
         BeginProperty Font 
            Name            =   "Wingdings"
            Size            =   21.75
            Charset         =   2
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   450
         Left            =   4560
         TabIndex        =   47
         ToolTipText     =   "Salir"
         Top             =   1560
         Width           =   495
      End
      Begin VB.Label Label22 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Atendio:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   120
         TabIndex        =   51
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label21 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Fecha 1er Pago:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   1680
         TabIndex        =   50
         Top             =   1680
         Width           =   1455
      End
      Begin VB.Label Label19 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Cuotas:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   120
         TabIndex        =   49
         Top             =   1680
         Width           =   735
      End
      Begin VB.Label Label18 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Valor Fin. s/IVA:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   120
         TabIndex        =   48
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label16 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Fecha:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   3120
         TabIndex        =   41
         Top             =   240
         Width           =   615
      End
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   4920
      Top             =   4800
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   2
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form2.frx":08CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form2.frx":0E64
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Height          =   2175
      Left            =   9480
      TabIndex        =   29
      Top             =   4320
      Width           =   5175
      Begin VB.Label lblValorCuotaRefin 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2160
         TabIndex        =   58
         Top             =   1680
         Width           =   1575
      End
      Begin VB.Label Label20 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "Valor Cuota:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   960
         TabIndex        =   57
         Top             =   1800
         Width           =   1095
      End
      Begin VB.Label lblPorcentaje 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3840
         TabIndex        =   36
         Top             =   240
         Width           =   855
      End
      Begin VB.Label lblTotalCobrado 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2160
         TabIndex        =   35
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Total Cobrado:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   720
         TabIndex        =   34
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Valor Contrato Titular:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   120
         TabIndex        =   33
         Top             =   840
         Width           =   1935
      End
      Begin VB.Label lblValorContratado 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2160
         TabIndex        =   32
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label17 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Diferencia:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   1080
         TabIndex        =   31
         Top             =   1320
         Width           =   975
      End
      Begin VB.Label lblDiferencia 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2160
         TabIndex        =   30
         Top             =   1200
         Width           =   1575
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FF8080&
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   120
      TabIndex        =   22
      Top             =   120
      Width           =   14535
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FF8080&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   11400
         TabIndex        =   28
         Top             =   240
         Width           =   975
      End
      Begin VB.Label lblItemT 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   12480
         TabIndex        =   27
         Top             =   120
         Width           =   1815
      End
      Begin VB.Label txtFechaFallecimT 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   7200
         TabIndex        =   26
         Top             =   120
         Width           =   1815
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FF8080&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   5640
         TabIndex        =   25
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label txtNombreFallecidoT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   1920
         TabIndex        =   24
         Top             =   120
         Width           =   3615
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FF8080&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   240
         TabIndex        =   23
         Top             =   240
         Width           =   1575
      End
   End
   Begin MSComctlLib.ListView ListView1 
      Height          =   3495
      Left            =   120
      TabIndex        =   17
      Top             =   720
      Width           =   14535
      _ExtentX        =   25638
      _ExtentY        =   6165
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      SmallIcons      =   "ImageList1"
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
      NumItems        =   10
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "*"
         Object.Width           =   794
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Text            =   "N° Item"
         Object.Width           =   1587
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   2
         SubItemIndex    =   2
         Text            =   "Fecha Cobro"
         Object.Width           =   2295
      EndProperty
      BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   2
         SubItemIndex    =   3
         Text            =   "Hora"
         Object.Width           =   1270
      EndProperty
      BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   2
         SubItemIndex    =   4
         Text            =   "Propuesta - N° Recibo"
         Object.Width           =   4410
      EndProperty
      BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   2
         SubItemIndex    =   5
         Text            =   "Detalle"
         Object.Width           =   5821
      EndProperty
      BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   2
         SubItemIndex    =   6
         Text            =   "Forma de Cobro"
         Object.Width           =   3351
      EndProperty
      BeginProperty ColumnHeader(8) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   1
         SubItemIndex    =   7
         Text            =   "Valor"
         Object.Width           =   1677
      EndProperty
      BeginProperty ColumnHeader(9) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   2
         SubItemIndex    =   8
         Text            =   "Usuario"
         Object.Width           =   2117
      EndProperty
      BeginProperty ColumnHeader(10) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   2
         SubItemIndex    =   9
         Text            =   "N° Sobre"
         Object.Width           =   1766
      EndProperty
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FF8080&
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
      Height          =   1215
      Left            =   120
      TabIndex        =   0
      Top             =   4320
      Width           =   4695
      Begin VB.CheckBox Check1 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
         Caption         =   "Check1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   360
         TabIndex        =   16
         Top             =   840
         Width           =   255
      End
      Begin VB.TextBox txtClaveT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   1320
         TabIndex        =   15
         Top             =   720
         Width           =   2535
      End
      Begin VB.ComboBox cboPersCobroT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   1320
         TabIndex        =   12
         Top             =   240
         Width           =   2535
      End
      Begin VB.Label lblClaveOK 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
         Caption         =   "Õ"
         BeginProperty Font 
            Name            =   "Wingdings"
            Size            =   18
            Charset         =   2
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   375
         Left            =   3840
         TabIndex        =   39
         Top             =   720
         Width           =   495
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FF8080&
         Caption         =   "Clave:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   240
         TabIndex        =   14
         Top             =   840
         Width           =   975
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FF8080&
         Caption         =   "Usuario:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   360
         TabIndex        =   13
         Top             =   360
         Width           =   855
      End
   End
   Begin VB.Frame Frame2 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   3015
      Left            =   120
      TabIndex        =   1
      Top             =   5640
      Width           =   9255
      Begin VB.TextBox cboDetalleT 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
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
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   2400
         TabIndex        =   21
         Top             =   1320
         Width           =   4695
      End
      Begin VB.TextBox txtPropReciboT 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   2400
         TabIndex        =   4
         Top             =   720
         Width           =   2535
      End
      Begin VB.ComboBox cboFormaCobroT 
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
         ForeColor       =   &H00404040&
         Height          =   360
         Left            =   2400
         TabIndex        =   3
         Top             =   1800
         Width           =   4695
      End
      Begin VB.TextBox txtValorT 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   2400
         TabIndex        =   2
         Top             =   2280
         Width           =   2535
      End
      Begin VB.Label lblRegistrar 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0FF&
         Caption         =   "þ"
         BeginProperty Font 
            Name            =   "Wingdings"
            Size            =   21.75
            Charset         =   2
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   495
         Left            =   8640
         TabIndex        =   38
         ToolTipText     =   "Registrar &  Imprimir"
         Top             =   2520
         Width           =   495
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         X1              =   0
         X2              =   9240
         Y1              =   600
         Y2              =   600
      End
      Begin VB.Label lblNroSobreT 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   375
         Left            =   8280
         TabIndex        =   20
         Top             =   120
         Width           =   735
      End
      Begin VB.Label txtHoraDepositoT 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   6000
         TabIndex        =   19
         Top             =   120
         Width           =   735
      End
      Begin VB.Label txtFechaCobroT 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   2400
         TabIndex        =   18
         Top             =   120
         Width           =   1815
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Fecha de Cobro:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   840
         TabIndex        =   11
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Hora Depòsito:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   4560
         TabIndex        =   10
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "Nro.Recibo:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   960
         TabIndex        =   9
         Top             =   840
         Width           =   1335
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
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
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   1080
         TabIndex        =   8
         Top             =   1440
         Width           =   1215
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   1800
         Width           =   2175
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         Caption         =   "Valor:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   240
         TabIndex        =   6
         Top             =   2400
         Width           =   2055
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         Caption         =   "Nro. Sobre:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   7080
         TabIndex        =   5
         Top             =   240
         Width           =   1095
      End
   End
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   375
      Left            =   5640
      TabIndex        =   61
      Top             =   4680
      Width           =   3495
      _ExtentX        =   6165
      _ExtentY        =   661
      _Version        =   393216
      Appearance      =   0
      Scrolling       =   1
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
      ForeColor       =   &H000000FF&
      Height          =   495
      Left            =   9360
      TabIndex        =   37
      ToolTipText     =   "Salir"
      Top             =   8640
      Width           =   615
   End
   Begin VB.Menu Operacion 
      Caption         =   "Operación"
      Begin VB.Menu NuevoCobro 
         Caption         =   "Cobranza"
         Index           =   1
      End
      Begin VB.Menu Reintegro 
         Caption         =   "Reintegro"
         Index           =   2
      End
      Begin VB.Menu Refinan 
         Caption         =   "Refinanciaciòn"
         Begin VB.Menu Crear 
            Caption         =   "Crear"
            Enabled         =   0   'False
         End
         Begin VB.Menu Editar 
            Caption         =   "Editar"
            Enabled         =   0   'False
         End
      End
   End
   Begin VB.Menu Imprimir 
      Caption         =   "Imprimir Comprobante"
      Index           =   6
   End
   Begin VB.Menu Exportar 
      Caption         =   "Exportar a Excel"
   End
End
Attribute VB_Name = "Form2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


'Dim rs2 As ADODB.Recordset
Dim registro_OK As Boolean
'Dim pass As String
Dim menu As Boolean
Dim crearB As Boolean
Dim financ As Boolean



Private Sub Form_Load()
Dim sql As String
Dim rs2 As ADODB.Recordset
Dim val_txt As Control
Dim i As Integer
    
    registro_OK = True
    With Me
    .Frame1.Visible = False
    .Frame2.Visible = False 'ok
    .Frame3.Enabled = False
    
    .Visible = False
    .GrabaF.Enabled = False
    .lblItemT.Caption = Form1.lblItem.Caption
    .txtNombreFallecidoT.Caption = Form1.txtNombreFallecido.Text
    .txtFechaFallecimT.Caption = Form1.txtFechaFallecim.Text
    .ProgressBar1.Visible = False
    '.Picture1.Visible = False
    '.Label12.Visible = False
    picEdit.Visible = False
    End With
    
    'buscar T/F en MiTabla
    sql = "SELECT MiTabla.txtFinan FROM MiTabla WHERE (((MiTabla.lblItem)='" & Form2.lblItemT.Caption & "'));"
    
    Set rs2 = Module4.Crear_Recordset(Module4.Conn, sql)
    financ = rs2.Fields.Item("txtFinan").Value
    rs2.Close
    Set rs2 = Nothing

        Select Case financ
            Case True
                Editar.Enabled = True
                Frame5.Visible = True
                sql = "SELECT * FROM tblAuxFinanciacion WHERE (((tblAuxFinanciacion.lblItemRefin)='" & Form2.lblItemT.Caption & "'));"
                Set rs2 = Module4.Crear_Recordset(Module4.Conn, sql)
                With rs2
                If .RecordCount > 0 Then
                    For i = 2 To .Fields.Count - 1
                        Set val_txt = Form2.Controls(.Fields(i).Name)
                        val_txt = IIf(IsNull(.Fields(i).Value), "", .Fields(i).Value)
'                        If .Fields(i).Name = "lblValorTotalRefin" Then 'borrado
'                            AjusteRefin = val_txt 'borrado
'                        End If 'borrado
                    Next
                    Set val_txt = Nothing
                Else
                    MsgBox "No se encontraron Datos de Financiacion", vbInformation
                End If
                .Close
                End With
                Set rs2 = Nothing
                
            Case False: Crear.Enabled = True: Frame5.Visible = False
        End Select
    
    

    show_cobros 1
    show_resumen
    'actualiz_valor_cuota
End Sub
Sub show_resumen()
Dim sql As String
Dim rs2 As ADODB.Recordset

     With Me
     If .lblValorTotalRefin = "" Then .lblValorTotalRefin = 0
     If Val(Form1.lblTotalTotal.Caption) > 0 Then
        If financ Then
            sql = "SELECT Id, lblItemRefin, lblTotalCobrado FROM tblAuxFinanciacion WHERE tblAuxFinanciacion.lblItemRefin ='" & Form2.lblItemT.Caption & "'"
            Set rs2 = Module4.Crear_Recordset(Module4.Conn, sql)
            .lblValorContratado.Caption = Round(CSng(.lblValorTotalRefin) + CSng(rs2.Fields!lblTotalCobrado)) 'CSng(.lblTotalCobrado.Caption)) 'AjusteRefin 'lblValorTotalRefin /////CSng(Form1.lblTotalTotal.Caption) + Round(CSng(.lblValorTotalRefin))
            rs2.Close
            Set rs2 = Nothing
        Else
            .lblValorContratado.Caption = CSng(Form1.lblTotalTotal.Caption)
        End If
        .lblDiferencia.Caption = Round(CSng(.lblTotalCobrado.Caption) - CSng(.lblValorContratado.Caption))
        If .lblValorContratado.Caption <> "0" Then lblPorcentaje.Caption = Format(.lblTotalCobrado.Caption / .lblValorContratado.Caption, "0%")
        .lblPorcentaje.ForeColor = &HFFFFFF
        
        
        
        'MsgBox Val(.lblPorcentaje.Caption)
        If Val(.lblPorcentaje.Caption) < 100 Then
            .lblPorcentaje.BackColor = &HFF&
        Else
            .lblPorcentaje.BackColor = &H8000&
        End If
        
        .lblDiferencia.ForeColor = &HFFFFFF
        If .lblDiferencia.Caption < 0 Then
            .lblDiferencia.BackColor = &HFF&
        Else
            .lblDiferencia.BackColor = &H8000&
        End If
    Else
        MsgBox "No Hay Deuda del Titular Computada", vbCritical, "FunUP!"
    End If
    End With
    
End Sub
Sub show_cobros(individual As Integer)

Dim lvwItem As ListItem 'this is necessary to directly reference the ListView control
Dim i As Integer
Dim sumar As Single
Dim valor As Integer
Dim rs2 As ADODB.Recordset
      
    
    'Module4.Abre_Conexion
    
     
    Set rs2 = Module4.Crear_Recordset(Module4.Conn, Module4.Cargar_ListView(individual))
     
     
    
    ListView1.CheckBoxes = True
    
    ListView1.SmallIcons = ImageList1
    
    'load the listview
    Do While Not rs2.EOF
        'MsgBox Rs.Fields.Item("c_ChequeadoT").Value
        
'        If Rs.Fields.Item("c_ChequeadoT").Value = True Then
'            valor = 1
'        Else
'            valor = 0
'        End If
    
        
    
        Set lvwItem = ListView1.ListItems.Add '(, , , ,)  'valor
        
        lvwItem.Tag = rs2("Id").Value
        
        With rs2
        If .Fields.Item("c_ChequeadoT").Value = True Then
            lvwItem.Checked = True
            'lvwItem.Tag = "L"
        End If
        
        lvwItem.SubItems(1) = .Fields.Item("lblItemT").Value
        lvwItem.SubItems(2) = Format(.Fields.Item("txtFechaCobroT").Value, "dd/mm/yyyy")
        lvwItem.SubItems(3) = Format(.Fields.Item("txtHoraDepositoT").Value, "hh:mm")
        lvwItem.SubItems(4) = .Fields.Item("txtPropReciboT").Value
        lvwItem.SubItems(5) = .Fields.Item("cboDetalleT").Value
        lvwItem.SubItems(6) = .Fields.Item("cboFormaCobroT").Value
        lvwItem.SubItems(7) = .Fields.Item("txtValorT").Value
        lvwItem.SubItems(8) = .Fields.Item("cboPersCobroT").Value
        lvwItem.SubItems(9) = .Fields.Item("Id").Value
        
        .MoveNext
        End With
    Loop
    rs2.Close
    'Module4.Conn.Close
    Set rs2 = Nothing
    'Set Module4.Conn = Nothing
    
    
    'Recorre todos los items y para sumar los SubItems
    For i = 1 To ListView1.ListItems.Count
        sumar = sumar + Round(ListView1.ListItems(i).SubItems(7))
    Next i
    lblTotalCobrado.Caption = sumar
    
    
    
End Sub



Private Sub cboFormaCobroT_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cboPersCobroT_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub



Private Sub Imprimir_Click(Index As Integer)
Dim mensaje As Integer
Dim strSQL As String
Dim rs2 As ADODB.Recordset
'Dim rutaDocSave As String

    With ListView1.SelectedItem
    If Left(.SubItems(4), 1) = "T" Then
        mensaje = MsgBox("Confirmar Impresiòn Recibo Nº " & .SubItems(4), vbQuestion + vbYesNo, "FunUP!")
        Select Case mensaje
'        Case vbYes: Cancel = False
        Case vbNo: Exit Sub
        End Select
        
        
        'Module4.Conn.Execute "DELETE * FROM tblTempRecibo"
        
        strSQL = "DELETE * FROM tblTempRecibo"
        
        Set rs2 = Module4.Crear_Recordset(Module4.Conn, strSQL)
        
        Set rs2 = Nothing
        
        

        strSQL = "INSERT INTO tblTempRecibo ( lblItemT, txtTitular, txtDniTitular, txtDomicilioTitular, txtPropReciboT, cboFormaCobroT, txtValorT ) " & _
                    "SELECT tblTiritas.lblItemT, MiTabla.txtTitular, MiTabla.txtDniTitular, MiTabla.txtDomicilioTitular, tblTiritas.txtPropReciboT, tblTiritas.cboFormaCobroT, tblTiritas.txtValorT " & _
                    "FROM MiTabla INNER JOIN tblTiritas ON MiTabla.lblItem = tblTiritas.lblItemT " & _
                    "WHERE (((tblTiritas.Id)=" & .SubItems(9) & "));" 'tblTiritas.lblItemT

        
        'Debug.Print strSQL
        
        Set rs2 = Module4.Crear_Recordset(Module4.Conn, strSQL)
        
        Set rs2 = Nothing
        
        'Module4.Conn.Execute strSQL
    
  
        'rutaDocSave = "\\server2\allusers\FUN Recibos\"
        'rutaDocSave = "C:\Users\marco\Documents\"
        Module2.print_docs "Recibo Servicio Fun", "tblTempRecibo" ', rutaDocSave  '///ItemBuscado,"txtPropReciboT",
    
        CreateObject("wscript.shell").Popup _
            "Fin de Impresión!!!", 1, "Mensaje temporal"
        
    Else
        MsgBox "Tiene Nº Propuesta. Emitir recibo de cobro por Jakemate"
    End If
    End With
End Sub




Sub NuevoCobro_Click(Index As Integer)
    Frame1.Visible = True
    Frame1.Enabled = True
    menu = True
    crearB = False
    abreFrame2 1
End Sub
Sub Reintegro_Click(Index As Integer)
    Frame1.Visible = True
    Frame1.Enabled = True
    menu = True
    crearB = False
    abreFrame2 2
End Sub
Private Sub Crear_Click()
'    If lblDiferencia.Caption > -1000 Then
'        MsgBox "No Es Posible Refinanciar", vbInformation
'        Exit Sub
'    End If
    Frame1.Visible = True
    Frame1.Enabled = True
    menu = False
    crearB = True
    registro_OK = False
    FiltrarUsuarios
End Sub
Private Sub Editar_Click()
    Frame1.Visible = True
    Frame1.Enabled = True
    menu = False
    crearB = False
    registro_OK = False
    FiltrarUsuarios
End Sub
Sub FiltrarUsuarios()
Dim rstTemp As ADODB.Recordset

    cboPersCobroT.Clear
    txtClaveT.Text = ""
    'Module4.Abre_Conexion ojo anulada 08/02/2024
    Set rstTemp = Module4.Abrir_Recordset("tblAuxAtendio")

    With rstTemp
    .MoveFirst
    Do Until .EOF
        
        If Not menu Then
            Select Case .Fields(1).Value
                Case "Fabián", "Jorge", "Marcos"
                    Form2.cboPersCobroT.AddItem (.Fields(1).Value)
            End Select
        End If
        
        .MoveNext
    Loop
    'pass = .Fields(2).Value
    .Close
    End With
    
    Set rstTemp = Nothing

End Sub

Private Sub lblClaveOK_Click()
Dim rstTemp As ADODB.Recordset
        'manejar q usuarios se ven dependiendo de la eleccion en el menu
        
        'If pass = txtClaveT.Text Then
            
    'Frame1.Visible = False
    'Module4.Abre_Conexion ojo anulado 08/02/2024
    Set rstTemp = Module4.Abrir_Recordset("tblAuxAtendio")


    With rstTemp
    .MoveFirst
    .Find "Atendio='" & Trim(cboPersCobroT.Text) & "'"
    If .EOF Then
        MsgBox "No Existe Usuario", vbCritical, "FunUP"
        Exit Sub
     Else
        If !Clave = txtClaveT.Text Then
        
            'poner un flag para correr lo q corresponde
            Frame1.Enabled = False
            If menu Then
                Frame2.Visible = True
                txtFechaCobroT = Format(Now, "dd/mm/yyyy")
                txtHoraDepositoT = Format(Now, "hh:mm")
                Module4.carga_combo cboFormaCobroT, "tblAuxCobroForma"
                'Label8.Caption = "Tipo de Cobro"
            Else
                If crearB Then
                    Frame5.Visible = True
                    lblFechaRefin.Caption = Format(Now(), "dd/mm/yyyy")
                    txtValorRefin.Text = 0
                    txtIMRefin.Text = 0
                    lblValorTotalRefin.Caption = 0
                    txtCuotasRefin.Text = 0
                    lblValorCuotaRefin = 0
                    
    '                Else
                    'llenar con los datos de tabla financiacion
                   
                End If
                
                Module4.carga_combo cboAtendioF, "tblAuxAtendio"
                'si editas el frame5 ya se abrio antes
                'habilitar todos los txt del frame5
                txtValorRefin.Enabled = True
                txtCuotasRefin.Enabled = True
                txtFechaPrimerPago.Enabled = True
                txtIMRefin.Enabled = True
                cboAtendioF.Enabled = True
                GrabaF.Enabled = True
                picEdit.Visible = True
            
            End If
        Else
             MsgBox "Clave Incorrecta", vbCritical, "FunUP!"
                'Exit Sub
        End If
            
    
    End If
    
    
    
    End With


    rstTemp.Close
    'Module4.Conn.Close
    Set rstTemp = Nothing
    'Set Module4.Conn = Nothing
End Sub
Private Sub lblClaveOK_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    SetCursor LoadCursor(0, IDC_HAND)
End Sub


Private Sub txtValorRefin_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    If txtValorRefin.Text = "" Then txtValorRefin.Text = 0
    SumaRef
'    financ = True
    show_resumen
    actualiz_valor_cuota
End If
End Sub

Private Sub txtValorRefin_LostFocus()
    If txtValorRefin.Text = "" Then txtValorRefin.Text = 0
    SumaRef
    'financ = True
    show_resumen
    actualiz_valor_cuota
End Sub

Private Sub txtIMRefin_LostFocus()
    If txtIMRefin.Text = "" Then txtIMRefin.Text = 0
    SumaRef
    'financ = True
    show_resumen
    actualiz_valor_cuota
End Sub
Private Sub txtIMRefin_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    If txtIMRefin.Text = "" Then txtIMRefin.Text = 0
    SumaRef
    'financ = True
    show_resumen
    actualiz_valor_cuota
End If
End Sub

Private Sub txtCuotasRefin_LostFocus()
    If txtCuotasRefin.Text = "" Then txtCuotasRefin.Text = 0
    'financ = True
    show_resumen
    actualiz_valor_cuota
End Sub
Private Sub txtCuotasRefin_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    If txtCuotasRefin.Text = "" Then txtCuotasRefin.Text = 0
    'financ = True
    show_resumen
    actualiz_valor_cuota
End If
End Sub

Sub SumaRef()

    If txtIMRefin.Text = 1 Then
        lblIVARefin.Caption = 0
    ElseIf txtIMRefin.Text > 0 Then
        lblIVARefin.Caption = Round(CSng(txtIMRefin.Text) * 0.21)
    ElseIf txtIMRefin.Text = 0 Then
        lblIVARefin.Caption = Round(CSng(txtValorRefin.Text) * 0.21)
    End If
    lblValorTotalRefin = Round(CSng(txtValorRefin.Text) + CSng(lblIVARefin.Caption))
    
End Sub


Sub actualiz_valor_cuota()
    If txtCuotasRefin.Text = "" Then Exit Sub
    
    If txtValorRefin.Text = 0 Then
        lblValorCuotaRefin.Caption = 0
        Exit Sub
    End If
    
    If txtCuotasRefin.Text > 0 Then
        lblValorCuotaRefin.Caption = -Round(CSng(lblDiferencia / txtCuotasRefin.Text))
    ElseIf txtCuotasRefin.Text = 0 Then
         lblValorCuotaRefin.Caption = -Round(CSng(lblDiferencia))
    ElseIf txtCuotasRefin.Text < 0 Then
        MsgBox "Cantidad de Cuotas No Vàlido", vbCritical
    End If
    
End Sub

Private Sub GrabaF_Click()
Dim i As Integer
Dim val_txt As Control
Dim sql As String
Dim mensaje As Integer
Dim Cancel As Boolean
Dim ctrol As Control
Dim rs2 As ADODB.Recordset

    
    mensaje = MsgBox("Confirma Grabar Financiaciòn?", vbYesNo + vbInformation, "FunUP!")

    Select Case mensaje
    Case vbYes: Cancel = False
    Case vbNo: Cancel = True: Exit Sub
    End Select
    
    
    
    For Each ctrol In Me.Controls
        'Debug.Print ctrol
        Select Case ctrol.Name
        Case "cboAtendioF", "lblFechaRefin", "txtValorRefin", "lblIVARefin", "lblValorTotalRefin", "txtIMRefin", "txtCuotasRefin", "txtFechaPrimerPago"
            If ctrol = "" Then
                MsgBox "Faltan Completar Datos en " & Right(ctrol.Name, Len(ctrol.Name) - 3), vbInformation
                Exit Sub
            End If
        End Select
    Next
        
'        If ctrol.Container.Name = "Frame5" Then
'            If TypeOf ctrol Is Label Then
'                GoTo f
'            Else
'                If ctrol = "" Then
'                    MsgBox "Faltan Completar Datos en " & Right(ctrol.Name, Len(ctrol.Name) - 3), vbInformation
'                    Exit Sub
'                End If
'            End If
'        End If
''        End If
'f:
'    Next
'
    
    sql = "SELECT * FROM tblAuxFinanciacion WHERE (((tblAuxFinanciacion.lblItemRefin)='" & Form2.lblItemT.Caption & "'));"
    Set rs2 = Module4.Crear_Recordset(Module4.Conn, sql)
    
    With rs2
'
'    For i = 2 To .Fields.Count - 1
'        If .Fields(i).Name = "lblValorCuotaRefin" Then GoTo f
'        Set val_txt = Form2.Controls(.Fields(i).Name)
'        If val_txt = "" Then
'            MsgBox "Faltan Coompletar Datos", vbInformation
'            .Close
'            Set rs2 = Nothing
'            Exit Sub
'        End If
'f:
'    Next
    
    'If crearB Then 'reemplazar crearB por rs2.EOF
    If .EOF Then
        .AddNew
        .Fields!lblItemRefin = Form2.lblItemT.Caption
        .Fields!lblTotalCobrado = Form2.lblTotalCobrado.Caption
        crearB = False
    End If

    For i = 2 To .Fields.Count - 2
        Set val_txt = Form2.Controls(.Fields(i).Name)
         .Fields(i).Value = val_txt
         'If .Fields(i).Name = "lblValorTotalRefin" Then AjusteRefin = val_txt 'borrado
         '.Update
    Next
    .UpdateBatch
    .Close
    End With
    
    Set rs2 = Nothing
    Set val_txt = Nothing
    
    GrabaF.Enabled = False
    
    sql = "SELECT Id, lblItem, txtFinan FROM MiTabla WHERE MiTabla.lblItem ='" & Form2.lblItemT.Caption & "'" 'MiTabla.txtFinan

    Set rs2 = Module4.Crear_Recordset(Module4.Conn, sql)
    With rs2
    If .Fields!txtFinan <> True Then
        .Fields!txtFinan = True
        '.Fields("lblTotalServicio").Value = Round(CSng(.Fields("lblTotalServicio").Value) + CSng(ValorTotalRefin))
        .Update
    End If
    .Close
    End With
    Set rs2 = Nothing
    
    
    txtValorRefin.Enabled = False
    txtCuotasRefin.Enabled = False
    txtFechaPrimerPago.Enabled = False
    cboAtendioF.Enabled = False
    txtIMRefin.Enabled = False
    picEdit.Visible = False
    Frame1.Visible = False
    If crearB Then
        Crear.Enabled = False
        Editar.Enabled = True
    End If
    'show_resumen
    'actualiz_valor_cuota
    registro_OK = True
End Sub

Private Sub GrabaF_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    SetCursor LoadCursor(0, IDC_HAND)
End Sub
'HABILITAR FRAME 2 CON EL PASSWORD OK--------------


Private Sub ListView1_ItemCheck(ByVal Item As MSComctlLib.ListItem)
    Item.Checked = Not Item.Checked
End Sub



Sub abreFrame2(indice As Integer)
Dim NroItem As String
Dim NroPropuesta As String

registro_OK = False


With Me
    .Label8.Caption = ""
    Select Case indice
        Case 1: .Label8.Caption = "Tipo de Cobro"
        Case 2: .Label8.Caption = "Tipo de Reintegro"
    End Select
    
    .lblRegistrar.Enabled = True
    
    If .cboPersCobroT.Text = "" Then
        .Frame1.Visible = True
        Module4.carga_combo .cboPersCobroT, "tblAuxAtendio"  ', "Atendio"
    Else
        .Frame2.Enabled = True
    End If

    
    'limpiar campos para ingresar un nuevo cobro--------------
    'If Frame2.Enabled = False Then Frame2.Enabled = True
    .txtPropReciboT.Text = ""
    .cboDetalleT.Text = ""
    .cboFormaCobroT.Text = ""
    .txtValorT.Text = ""
    .lblNroSobreT.Caption = ""
    
    'Ver si el lblItem tiene Propuesta
    NroPropuesta = Form1.lblPropuesta.Caption
    
    If IsNumeric(NroPropuesta) Then
        .txtPropReciboT.Text = NroPropuesta
        '.Picture1.Visible = True
        '.Label12.Visible = True
    Else
        NroItem = "T-0001-" & Format(Module2.numID("NR.txt"), "0000000")
        .txtPropReciboT.Text = NroItem
    End If
    
End With
    
    
End Sub




Private Sub lblRegistrar_Click()
    Dim val_txt As Control
    Dim i As Integer
    Dim strSQL As String
    'Dim ItemBuscado As String
    Dim rutaDocSave As String
    Dim rsF As ADODB.Recordset
'    Dim rstTemp As ADODB.Recordset
    
    Me.MousePointer = vbHourglass
        
   
    With Me
    
    If .txtPropReciboT = "" Or _
        .cboFormaCobroT = "" Or _
        .txtValorT = "" Then
        
        MsgBox "Faltan Completar Datos", vbCritical, "FunUP!"
        Exit Sub
    
    End If
    
    End With
    
    lblRegistrar.Enabled = False
    'Module4.Abre_Conexion
    
    'MsgBox rs2.State
    
    Set rsF = Module4.Abrir_Recordset("tblTiritas")
       
       
    With rsF
    .AddNew
        
        For i = 1 To .Fields.Count - 1
        
        
            Select Case i
            
            Case 5
                If Me.Label8.Caption = "Tipo de Reintegro" Then
                    .Fields(i).Value = "Reintegro " & Me.txtNombreFallecidoT & "+" & Me.txtFechaFallecimT
                ElseIf Me.cboDetalleT.Text = "" Then
                    .Fields(i).Value = Me.txtNombreFallecidoT & "+" & Me.txtFechaFallecimT
                Else
                    .Fields(i).Value = Me.cboDetalleT.Text
                End If
            
                
            Case 9: Me.lblNroSobreT.Caption = .Fields(0).Value
            
            Case 10: .Fields(i).Value = Module2.Week(CDate(.Fields(2).Value)) & Year(.Fields(2).Value)
            
            Case Else
                'If i = 4 Then ItemBuscado = txtPropReciboT.Text
                
                Set val_txt = Form2.Controls(.Fields(i).Name)
                If i = 7 And Me.Label8.Caption = "Tipo de Reintegro" Then
                    .Fields(i).Value = -val_txt
                Else
                    .Fields(i).Value = val_txt
                End If
                
           
            End Select
            .Update
        Next

        Set val_txt = Nothing
        
        
    .Close
    End With
    'Module4.Conn.Close
    Set rsF = Nothing
    'Set Module4.Conn = Nothing
    
   
    
    '-------------------------------------------------------------------------------
    ' ojo q tambien se podria ir agregando records a la consulta y luego con un Find: encontrar el N°de Recibo buscado. Serviria para
    ' poder imprimir los recibos ex-post
    If Me.Label8.Caption = "Tipo de Cobro" Then
    
'        If Me.Picture1.Visible = False Then
    
    '        If Not Me.ProgressBar1 Is Nothing Then
    '            Me.ProgressBar1.Max = 50
    '            If Not Me.ProgressBar1.Visible Then Me.ProgressBar1.Visible = True
    '        End If
    
            Module4.Conn.Execute "DELETE * FROM tblTempRecibo"
    
            strSQL = "INSERT INTO tblTempRecibo ( lblItemT, txtTitular, txtDniTitular, txtDomicilioTitular, txtPropReciboT, cboFormaCobroT, txtValorT ) " & _
                        "SELECT tblTiritas.lblItemT, MiTabla.txtTitular, MiTabla.txtDniTitular, MiTabla.txtDomicilioTitular, tblTiritas.txtPropReciboT, tblTiritas.cboFormaCobroT, tblTiritas.txtValorT " & _
                        "FROM MiTabla INNER JOIN tblTiritas ON MiTabla.lblItem = tblTiritas.lblItemT " & _
                        "WHERE (((tblTiritas.txtPropReciboT)='" & txtPropReciboT.Text & "'));" 'tblTiritas.lblItemT
        '
            Module4.Conn.Execute strSQL
    
    '        rstTemp.Close
    '        Set rstTemp = Nothing
            '-------------------------------------------------------------------------------
    
    '        If Not Me.ProgressBar1 Is Nothing Then
    '            ' -- Aumentamos en 1 la propiedad value
    '            Me.ProgressBar1.Value = Me.ProgressBar1.Value + 1
    '        End If
'            rutaDocSave = "\\server2\allusers\FUN Recibos\"
            'rutaDocSave = "C:\Users\marco\Documents\"
            Module2.print_docs "Recibo Servicio Fun", "tblTempRecibo" ', rutaDocSave  '///ItemBuscado,"txtPropReciboT",
            
            CreateObject("wscript.shell").Popup _
                "Fin de Impresión!!!", 1, "Mensaje temporal"
    
    '        If Not Me.ProgressBar1 Is Nothing Then
    '           Me.ProgressBar1.Value = 0
    '           Me.ProgressBar1.Visible = False
    '        End If
    
            
    
'        End If
    End If
    
    CreateObject("wscript.shell").Popup _
            "Registro Actualizado!", 1, "Mensaje temporal"
    
    Me.MousePointer = vbDefault
    
    With Me
    .Frame2.Enabled = False
    .ListView1.ListItems.Clear
    '.Picture1.Visible = False
    '.Label12.Visible = False
    .show_cobros 1
    End With
    'financ = True
    show_resumen
    registro_OK = True
   
    'Unload Me
End Sub
Private Sub lblRegistrar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    SetCursor LoadCursor(0, IDC_HAND)
End Sub


Private Sub txtClaveT_Change()
    lblClaveOK.Enabled = True
    txtClaveT.PasswordChar = "*"
End Sub

Private Sub Check1_Click()
    txtClaveT.PasswordChar = IIf(Check1, "", "*")
End Sub


Private Sub Form_Unload(Cancel As Integer)
Dim mensaje As Integer

If registro_OK = False Then
    mensaje = MsgBox("Los Datos No Registrados Se Perderán. Desea Salir De Todas Maneras?", vbYesNo + vbInformation, "FunUP!")
End If

Select Case mensaje
Case vbYes: Cancel = False
Case vbNo: Cancel = True: Exit Sub
End Select

'If Not rs2 Is Nothing Then
'    If rs2.State = adStateOpen Then rs2.Close
'End If
'   Set rs2 = Nothing
End Sub


'------------------------------------------------------------------------------

Function Exportar_Excel( _
    sFileName As String, _
    ListView As ListView, _
    Optional Progressbar As Progressbar, _
    Optional SheetIndex As Integer = 1) As Boolean
      
    On Error GoTo error_Handler
      
    Dim obj_Excel       As Object               ' -- CREAR EL OBJETO (INSTANCIAR)CON EL OBJETO APLICACION (obj_Excel)
    Dim obj_Libro       As Object
      
    Dim iCol            As Integer              ' -- Variables para las columnas y filas
    Dim iRow            As Integer
      
    ' --  Nueva referencia a Excel y nuevo referencia al Libro
    Set obj_Excel = CreateObject("Excel.Application")
    With obj_Excel
        ' -- Abrir el libro
        Set obj_Libro = .Workbooks.Add '(sFileName)
    End With
  
    With obj_Libro
      
        ' -- Asignamos El valor Maximo del Progress teniendo
        ' -- como dato la cantidad de items en el ListView
        If Not Progressbar Is Nothing Then
            Progressbar.Max = ListView.ListItems.Count
            If Not Progressbar.Visible Then Progressbar.Visible = True
        End If
      
        ' -- Referencia a la hoja con índice 1
        With .Sheets(1)
            ' -- Recorremos la cantidad de items del ListView
            
            For iCol = 1 To ListView.ColumnHeaders.Count
                .Cells(1, iCol).Value = ListView.ColumnHeaders(iCol)
            Next
            
            
            For iRow = 1 To ListView.ListItems.Count
                iCol = 1
                ' -- Asignamos el item actual en la celda
                .Cells(iRow + 1, iCol) = ListView.ListItems.Item(iRow)
                  
                ' -- Asignamos el subitem actual en la celda
                 For iCol = 1 To ListView.ColumnHeaders.Count - 1
                     .Cells(iRow + 1, iCol + 1) = ListView.ListItems(iRow).SubItems(iCol)
                 Next
  
                 If Not Progressbar Is Nothing Then
                     ' -- Aumentamos en 1 la propiedad value
                     Progressbar.Value = Progressbar.Value + 1
                 End If
            Next
        End With
    End With
  
    ' -- Destruimos las variables de objeto
    obj_Excel.Visible = True
    Set obj_Libro = Nothing
    Set obj_Excel = Nothing
    ' -- Ok
    Exportar_Excel = True
      
    If Not Progressbar Is Nothing Then
       Progressbar.Value = 0
       Progressbar.Visible = False
    End If
      
      
' -- Errores
Exit Function
error_Handler:
  
Exportar_Excel = False
MsgBox Err.Description, vbCritical
  
On Error Resume Next
Set obj_Libro = Nothing
Set obj_Excel = Nothing
  
Progressbar.Value = 0
End Function
  
  
' ------------------------------------------------------------------
' \\ -- Botón para exportar los datos al libro
' ------------------------------------------------------------------
Private Sub Exportar_Click()
     Dim ret As Boolean
      
    ' -- Le pasa el path donde está ubicado el libro, _
      -- el control ListView, opcional un Progressbar, _
      -- y lo exporta en la hoja con índice 2
    ret = Exportar_Excel("c:\libro1.xls", ListView1, ProgressBar1, 2)
      
'    If ret Then
'       ' -- OK
'       MsgBox " Datos exportados a Excel OK ", vbInformation
'    End If
End Sub

Sub Salir_Click()
    'MsgBox "Los Datos Ingresados No Serán Registrados", vbInformation, "FunUP"
    Unload Me
End Sub

Sub Salir_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    SetCursor LoadCursor(0, IDC_HAND)
End Sub




Private Sub txtPropReciboT_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub




Private Sub txtValorT_KeyPress(KeyAscii As Integer)
    
    If Not Module3.controlNros(KeyAscii) Then KeyAscii = 0
   
End Sub
