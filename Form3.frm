VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form Form3 
   BackColor       =   &H00FFFFFF&
   Caption         =   "Cobeturas"
   ClientHeight    =   9960
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   12645
   FillColor       =   &H00C0C0C0&
   LinkTopic       =   "Form3"
   ScaleHeight     =   9960
   ScaleWidth      =   12645
   StartUpPosition =   2  'CenterScreen
   Begin MSComCtl2.MonthView MonthView1 
      Height          =   2310
      Left            =   8880
      TabIndex        =   54
      Top             =   4200
      Visible         =   0   'False
      Width           =   2535
      _ExtentX        =   4471
      _ExtentY        =   4075
      _Version        =   393216
      ForeColor       =   8388608
      BackColor       =   16777215
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MonthBackColor  =   16777215
      StartOfWeek     =   138936322
      TitleBackColor  =   16744576
      TitleForeColor  =   16777215
      CurrentDate     =   43944
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   800
      Left            =   2880
      TabIndex        =   44
      Top             =   740
      Width           =   9615
      Begin VB.ComboBox cboCobNombre 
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
         ItemData        =   "Form3.frx":0000
         Left            =   120
         List            =   "Form3.frx":0002
         TabIndex        =   50
         Top             =   360
         Width           =   4815
      End
      Begin VB.TextBox txtValor 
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
         TabIndex        =   47
         Top             =   360
         Width           =   2415
      End
      Begin VB.Label lblCondicion 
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
         Height          =   375
         Left            =   7560
         TabIndex        =   51
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label11 
         Caption         =   "Condición"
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
         TabIndex        =   48
         Top             =   120
         Width           =   2055
      End
      Begin VB.Label Label10 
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
         TabIndex        =   46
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
         TabIndex        =   45
         Top             =   120
         Width           =   4815
      End
   End
   Begin MSComctlLib.ListView ListViewCob 
      Height          =   1455
      Left            =   3000
      TabIndex        =   1
      Top             =   1560
      Width           =   9615
      _ExtentX        =   16960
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
         Text            =   "Cobertura"
         Object.Width           =   8705
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Text            =   "Valor"
         Object.Width           =   4471
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Text            =   "Condicion"
         Object.Width           =   3201
      EndProperty
   End
   Begin VB.PictureBox btnDel 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   1200
      Picture         =   "Form3.frx":0004
      ScaleHeight     =   495
      ScaleWidth      =   495
      TabIndex        =   38
      ToolTipText     =   "Eliminar"
      Top             =   840
      Width           =   495
   End
   Begin VB.PictureBox btnEdit 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   600
      Picture         =   "Form3.frx":08CE
      ScaleHeight     =   495
      ScaleWidth      =   495
      TabIndex        =   37
      ToolTipText     =   "Editar"
      Top             =   840
      Width           =   495
   End
   Begin VB.PictureBox btnAdd 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   0
      Picture         =   "Form3.frx":1198
      ScaleHeight     =   495
      ScaleWidth      =   495
      TabIndex        =   36
      ToolTipText     =   "Nuevo"
      Top             =   840
      Width           =   495
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Height          =   1935
      Left            =   120
      TabIndex        =   29
      Top             =   6120
      Width           =   4935
      Begin VB.TextBox txtMontoCobrado 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0E0FF&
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
         Left            =   2760
         TabIndex        =   31
         Top             =   1200
         Width           =   2055
      End
      Begin VB.ComboBox cboFormaCobroCob 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2760
         TabIndex        =   30
         Top             =   720
         Width           =   2055
      End
      Begin MSMask.MaskEdBox txtFechaCobro 
         Height          =   375
         Left            =   2760
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   240
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         _Version        =   393216
         BorderStyle     =   0
         Appearance      =   0
         BackColor       =   -2147483633
         ForeColor       =   8388608
         AutoTab         =   -1  'True
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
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
         ForeColor       =   &H00800000&
         Height          =   255
         Index           =   193
         Left            =   1200
         TabIndex        =   35
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "Forma de Cobro:"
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
         Index           =   195
         Left            =   1080
         TabIndex        =   34
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "Monto Final Cobrado:"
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
         Index           =   201
         Left            =   720
         TabIndex        =   33
         Top             =   1200
         Width           =   1935
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   2175
      Left            =   5160
      TabIndex        =   18
      Top             =   3960
      Width           =   7455
      Begin VB.TextBox txtRealFacCob 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0E0FF&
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
         Left            =   5160
         TabIndex        =   28
         Top             =   1680
         Width           =   2175
      End
      Begin VB.TextBox txtFCNumeroCob 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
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
         Height          =   375
         Left            =   1920
         TabIndex        =   25
         Top             =   1680
         Width           =   2175
      End
      Begin VB.TextBox txtReintegro 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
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
         Height          =   375
         Left            =   1920
         TabIndex        =   23
         Top             =   1200
         Width           =   5415
      End
      Begin VB.TextBox txtDestinoEnvioDoc 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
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
         Height          =   375
         Left            =   1920
         TabIndex        =   21
         Top             =   720
         Width           =   5415
      End
      Begin MSMask.MaskEdBox txtFechaEnvioDoc 
         Height          =   375
         Left            =   1920
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   240
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         _Version        =   393216
         BorderStyle     =   0
         Appearance      =   0
         BackColor       =   -2147483633
         ForeColor       =   8388608
         AutoTab         =   -1  'True
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "Monto FC:"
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
         Index           =   1
         Left            =   4080
         TabIndex        =   27
         Top             =   1680
         Width           =   975
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "FC Nº:"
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
         Index           =   203
         Left            =   1080
         TabIndex        =   26
         Top             =   1680
         Width           =   735
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "Facturado a:"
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
         Height          =   375
         Index           =   9
         Left            =   720
         TabIndex        =   24
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "Destino Envío Doc:"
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
         Index           =   198
         Left            =   120
         TabIndex        =   22
         Top             =   720
         Width           =   1695
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "Fecha Envío Doc:"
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
         Index           =   194
         Left            =   120
         TabIndex        =   20
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   2175
      Left            =   120
      TabIndex        =   14
      Top             =   3960
      Width           =   4935
      Begin VB.CheckBox cCobConfirmada 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Aviso Sepelio:"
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
         Left            =   1320
         TabIndex        =   40
         Top             =   240
         Width           =   1575
      End
      Begin MSMask.MaskEdBox txtFechaDocComp 
         Height          =   375
         Left            =   2760
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   1080
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         _Version        =   393216
         BorderStyle     =   0
         Appearance      =   0
         BackColor       =   -2147483633
         ForeColor       =   8388608
         AutoTab         =   -1  'True
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label FechaRecCD 
         BackColor       =   &H80000000&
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
         Height          =   375
         Left            =   2760
         TabIndex        =   49
         Top             =   600
         Width           =   1695
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "Fecha Resto Doc. Completa:"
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
         Index           =   197
         Left            =   120
         TabIndex        =   17
         Top             =   1080
         Width           =   2535
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "Fecha Recep. Defunción:"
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
         Index           =   196
         Left            =   480
         TabIndex        =   16
         Top             =   600
         Width           =   2175
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FF8080&
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      TabIndex        =   7
      Top             =   120
      Width           =   12615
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
         TabIndex        =   13
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label txtNombreFallecidoC 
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
         TabIndex        =   12
         Top             =   120
         Width           =   3615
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
         TabIndex        =   11
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label txtFechaFallecimC 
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
         TabIndex        =   10
         Top             =   120
         Width           =   1815
      End
      Begin VB.Label ItemC 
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
         Left            =   10200
         TabIndex        =   9
         Top             =   120
         Width           =   1815
      End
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
         Index           =   0
         Left            =   9120
         TabIndex        =   8
         Top             =   240
         Width           =   975
      End
   End
   Begin VB.TextBox txtObsCob 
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
      Left            =   960
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   6
      Top             =   3120
      Width           =   11655
   End
   Begin VB.TextBox txtObsCobertura 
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
      Height          =   2415
      Left            =   5280
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   3
      Top             =   6840
      Width           =   7335
   End
   Begin VB.PictureBox btnSave 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   1800
      Picture         =   "Form3.frx":1A62
      ScaleHeight     =   495
      ScaleWidth      =   495
      TabIndex        =   0
      ToolTipText     =   "Guardar"
      Top             =   840
      Width           =   495
   End
   Begin VB.Label Label4 
      BackColor       =   &H00FFFFFF&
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
      TabIndex        =   53
      Top             =   1560
      Width           =   975
   End
   Begin VB.Label NExIVA 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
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
      TabIndex        =   52
      Top             =   1800
      Width           =   975
   End
   Begin VB.Label Label8 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Total Exento:"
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
      TabIndex        =   43
      Top             =   2400
      Width           =   1575
   End
   Begin VB.Label Label5 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Total No Exento:"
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
      TabIndex        =   42
      Top             =   1560
      Width           =   1575
   End
   Begin VB.Label Exento 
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
      TabIndex        =   41
      Top             =   2640
      Width           =   1695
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
      Left            =   11640
      TabIndex        =   39
      ToolTipText     =   "Salir"
      Top             =   9240
      Width           =   615
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Caption         =   "Documentación Requerida / Estado:"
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
      Index           =   199
      Left            =   5160
      TabIndex        =   5
      Top             =   6360
      Width           =   3135
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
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
      Left            =   120
      TabIndex        =   4
      Top             =   3120
      Width           =   735
   End
   Begin VB.Label NoExento 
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
      TabIndex        =   2
      Top             =   1800
      Width           =   1695
   End
End
Attribute VB_Name = "Form3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rsT As ADODB.Recordset
Dim press_btn As Boolean
'Dim refresh_valor As Boolean
Dim itSel As Integer
'Dim myDay As String
'Dim myMonth As String
'Dim myYear As String
Dim foco As Boolean
Dim OrigColor As String
Dim OrigFont As String


Sub btnAdd_Click()
    Module2.clearText Me
    
    ListViewCob.Enabled = False
    With Me
    .txtRealFacCob.Text = 0
    .txtMontoCobrado.Text = 0
    .txtValor.Text = 0
    .Frame5.Visible = True
    .btnDel.Enabled = False
    .btnDel.BackColor = &HC0C0C0
    .btnEdit.Enabled = False
    .btnEdit.BackColor = &HC0C0C0
    End With
    habilitar_frames True
    press_btn = True
End Sub



Sub btnDel_Click()
Dim Rta As Integer
'    MsgBox ListViewCob.ListItems(itSel).Tag
'    MsgBox ListViewCob.ListItems(itSel).Text
    
    If Not foco Then
        MsgBox "Seleccionar Cobertura en la Grilla", vbInformation + vbOKOnly
        Exit Sub
    End If
    foco = False
    
    If ListViewCob.ListItems.Count = 1 Then
        MsgBox "No se puede eliminar cuando hay una sola Cobertura. Se puede modificar desde Editar ó agregar una nueva cobertura", vbInformation
        Exit Sub
    End If
    
    
    Rta = MsgBox("Se Eliminarà la Cobertura: " & ListViewCob.SelectedItem & ". Desea Continuar?", vbInformation + vbOKCancel)
            
        If Rta = vbOK Then

            Module4.Conn.Execute "DELETE * FROM tblAuxCob_Det WHERE (((tblAuxCob_Det.Id)=" & ListViewCob.ListItems(itSel).Tag & "));"
            rsT.Requery
            Module2.clearText Me
            'ListViewCob.ListItems.Clear
            show_cobertura
            refresh_valor
                       
            With Form1
                .lblSumaCoberturasNEx.Caption = NoExento.Caption
                .lblSumCobNExIVA.Caption = Round(NoExento.Caption * 0.21)
                .lblSumaCoberturasEx.Caption = Exento.Caption
                .suma_valores
                
                .oper "Grabar", False, .rstProc
            End With

        End If
    
    
End Sub

Sub btnEdit_Click()
       
    If Not foco Then
        MsgBox "Seleccionar Cobertura en la Grilla", vbInformation + vbOKOnly
        Exit Sub
    End If
    foco = False
    
    habilitar_frames True
    ListViewCob.Enabled = False
    
    'MsgBox Me.ItemC.Caption
    
    
    With Me
    .btnAdd.Enabled = False
    .btnAdd.BackColor = &HC0C0C0
    .btnDel.BackColor = &HC0C0C0
    .btnDel.Enabled = False
    .Frame5.Visible = True 'llenar los 3 campos desde el recordset
    .cboCobNombre.Text = ListViewCob.SelectedItem
    .txtValor.Text = ListViewCob.SelectedItem.SubItems(1)
    .lblCondicion.Caption = ListViewCob.SelectedItem.SubItems(2)
    End With
    habilitar_frames True
    press_btn = True
End Sub

Sub btnSave_Click()
Dim strSQL As String
'Dim rst1 As ADODB.Recordset

If Not press_btn Then
    MsgBox "Para Grabar antes Agregar/Editar", vbOKOnly + vbInformation
    Exit Sub
End If

If txtValor.Text = "" Then txtValor.Text = 0
If txtRealFacCob.Text = "" Then txtRealFacCob.Text = 0
If txtMontoCobrado.Text = "" Then txtMontoCobrado.Text = 0
If Me.MonthView1.Visible = True Then Me.MonthView1.Visible = False



'If rsT Is Nothing Then
'    MsgBox "No se estableciò conexiòn al recordset", vbCritical + vbOKOnly
'    Exit Sub
'End If

With Me

If .btnAdd.Enabled = True Then
    
'    strSQL = "SELECT * FROM tblAuxCob_Det ORDER by Id"
'    Set rsT = Module4.Crear_Recordset(Module4.Conn, strSQL)
    'If rsT.State = 1 Then MsgBox "abierto"
    rsT.AddNew
    oper "Grabar", True
'    rsT.Close
'    Set rsT = Nothing
'
    
    
ElseIf .btnEdit.Enabled = True Then

'    strSQL = "SELECT * FROM tblAuxCob_Det WHERE (((tblAuxCob_Det.txtItemServicio)='" & Me.ItemC.Caption & "'));" 'nuevo
'
'    Set rsT = Module4.Crear_Recordset(Module4.Conn, strSQL)

    oper "Grabar", False
    
'    rsT.Close
'    Set rsT = Nothing
    
    
End If


 

ListViewCob.Enabled = True

If .Frame5.Visible = True Then .Frame5.Visible = False
    .btnAdd.Enabled = True
    .btnAdd.BackColor = &HFFFFFF
    .btnDel.Enabled = True
    .btnDel.BackColor = &HFFFFFF
    .btnEdit.BackColor = &HFFFFFF
    .btnEdit.Enabled = True
End With

show_cobertura
refresh_valor

With Form1
    .lblSumaCoberturasNEx.Caption = NoExento.Caption
    .lblSumCobNExIVA.Caption = Round(NoExento.Caption * 0.21)
    .lblSumaCoberturasEx.Caption = Exento.Caption
    .suma_valores
    
    .oper "Grabar", False, .rstProc
End With

'If itSel = 0 Then itSel = 1
'Set ListViewCob.SelectedItem = ListViewCob.ListItems(itSel)
'ListViewCob.SetFocus
habilitar_frames False
press_btn = False
foco = False 'nuevo



End Sub

Sub cboCobNombre_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
'    rsT.MoveFirst
'    rsT.Find "Id='" & ListViewCob.ListItems(itSel).Tag & "'"
    
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Salir.ForeColor = OrigFont
Salir.BackColor = OrigColor
End Sub

Sub Form_Load()
Dim strSQL As String

    Module2.clearText Me
    
    Module4.sel_combo Me
    
    OrigColor = Salir.BackColor
    OrigFont = Salir.ForeColor
    foco = False
    
    With Me
    .Frame5.Visible = False
    .ItemC.Caption = Form1.lblItem.Caption
    .txtNombreFallecidoC.Caption = Form1.txtNombreFallecido.Text
    .txtFechaFallecimC.Caption = Form1.txtFechaFallecim.Text
    .FechaRecCD.Caption = Form1.txtFechaRecCD.Text
  
    End With
    
    habilitar_frames False
    
    ListViewCob.ListItems.Clear
    strSQL = "SELECT * FROM tblAuxCob_Det WHERE tblAuxCob_Det.txtItemServicio ='" & Me.ItemC.Caption & "'" 'nuevo
    Set rsT = Module4.Crear_Recordset(Module4.Conn, strSQL)
    
    show_cobertura 'nuevo
    refresh_valor
    
    If Me.ListViewCob.ListItems.Count > 0 Then
        Set ListViewCob.SelectedItem = ListViewCob.ListItems(1)
    End If

    
    press_btn = False
End Sub
Sub habilitar_frames(valor As Boolean)
With Me
    .Frame1.Enabled = valor
    .Frame2.Enabled = valor
    .Frame4.Enabled = valor
    .txtObsCob.Enabled = valor
    .txtObsCobertura.Enabled = valor
    End With
End Sub



Private Sub ListViewCob_GotFocus()
    foco = True
End Sub

Sub ListViewCob_ItemClick(ByVal Item As MSComctlLib.ListItem)

If rsT Is Nothing Then
    MsgBox "no hay recordset seleccionado", vbOKOnly
    Exit Sub
End If


If Item.Tag = "" Then
    MsgBox "no encontrò TAG"
    Exit Sub  'ListViewCob.ListItems(1)
End If

Module2.clearText Me

itSel = Item.Index


'sql = "SELECT * FROM tblAuxCob_Det WHERE (((tblAuxCob_Det.Id)=" & Item.Tag & "));" anulado

'Set rsT = Module4.Crear_Recordset(Module4.Conn, sql) anulado

'Module4.Conn.Execute "SELECT * FROM  tblAuxCob_Det " & _
'                    "WHERE tblAuxCob_Det.Id = " & Item.Tag



'MsgBox rsT.RecordCount
rsT.MoveFirst 'anular

rsT.Find "Id='" & Item.Tag & "'" 'anular


'Set ListViewCob.SelectedItem = ListViewCob.ListItems(itSel) 'nuevo
'ListViewCob.SetFocus    'nuevo

oper "LVClick", False
ListViewCob.SetFocus
'rs2.Close
'Set rs2 = Nothing

End Sub

Sub oper(tipo As String, nuevo_reg As Boolean)
Dim val_txt As Control
Dim i As Integer
Dim valor As Integer

'MsgBox rsT!ID

For i = 1 To rsT.Fields.Count - 1

    With rsT.Fields(i)
    Select Case i
    
    Case Is = 1
        If nuevo_reg Then .Value = ItemC.Caption
    Case Else 'Is >= 5
        
        Set val_txt = Me.Controls(.Name)
        'Debug.Print .Name
        Select Case tipo
        Case "LVClick"
            
            If .Value <> "" Then
                If Left(val_txt.Name, 6) = "txtFec" Then
                    val_txt.Mask = ""
                    val_txt.Text = .Value
                ElseIf val_txt.Name = "cCobConfirmada" Then
                    Select Case .Value
                    Case True: valor = 1
                    Case False: valor = 0
                    End Select
                    cCobConfirmada.Value = valor
                Else
                    val_txt = .Value
                End If

            Else
                
                If Left(val_txt.Name, 6) = "txtFec" Then
                    val_txt.Mask = ""
                    val_txt.Text = ""
                    val_txt.Mask = "##/##/####"
                Else
                     val_txt = ""
                End If
                
            End If
            
            
        Case "Grabar"
                
            
'            If i = 3 Or i = 10 Or i = 13 Then
'                .Value = CInt(val_txt)
'            ElseIf i = 16 Then
'                Select Case val_txt
'                Case 1: .Value = True
'                Case 0: .Value = False
'                End Select
'            Else
                Select Case val_txt
                Case "", "__/__/____": .Value = Null
                Case Else: .Value = val_txt
                End Select
'            End If
        End Select
        
    End Select
    
    
    
    'Debug.Print i, .Name, .Value
    End With
    Set val_txt = Nothing
    
Next i

If tipo = "Grabar" Then
    rsT.UpdateBatch
End If
'If Not refresh_valor Then
'    If tipo = "Grabar" Then
'        CreateObject("wscript.shell").Popup _
'            "Informaciòn Guardada", 1, "Mensaje Exitoso"
'    End If
'End If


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

Sub show_cobertura()

Dim lvwItem As ListItem 'this is necessary to directly reference the ListView control
'Dim strSQL As String
    
    ListViewCob.ListItems.Clear
'
'    strSQL = "SELECT * FROM tblAuxCob_Det WHERE tblAuxCob_Det.txtItemServicio ='" & Me.ItemC.Caption & "'" 'nuevo
'
'    Set rsT = Module4.Crear_Recordset(Module4.Conn, strSQL)
    
    With rsT
    .MoveFirst
    If .RecordCount > 0 Then
        Do While Not .EOF 'rs2
            'MsgBox Rs.Fields.Item("c_ChequeadoT").Value
            
        
            Set lvwItem = ListViewCob.ListItems.Add(, , IIf(IsNull(.Fields(2).Value), "", .Fields(2).Value)) 'rs2
            
            lvwItem.Tag = rsT("Id").Value 'rs2
            
    '        If rs2.Fields.Item("cCobConfirmada").Value = True Then
    '            lvwItem.Checked = True
    '        End If
            
            lvwItem.SubItems(1) = IIf(IsNull(.Fields(3).Value), "", .Fields(3).Value) 'rs2
            lvwItem.SubItems(2) = IIf(IsNull(.Fields(4).Value), "", .Fields(4).Value) 'rs2
    
            
            'change the date format as required
            'lvwItem.SubItems(3) = rs2.Fields.Item("").Value
            
            
    
    
            .MoveNext 'rs2
        Loop
    End If
    End With
    
End Sub
Sub refresh_valor()
Dim i As Integer
Dim sumarE As Single
Dim sumarNE As Single

        For i = 1 To ListViewCob.ListItems.Count
            Select Case ListViewCob.ListItems(i).SubItems(2)
            
            Case "Exento": sumarE = sumarE + Round(ListViewCob.ListItems(i).SubItems(1))
            Case "No Exento": sumarNE = sumarNE + Round(ListViewCob.ListItems(i).SubItems(1))
            
            End Select
        Next i
        
        Exento.Caption = sumarE
        NoExento.Caption = sumarNE
        NExIVA.Caption = Round(sumarNE * 0.21)
        
        
        
'        Module4.Conn.Execute "UPDATE MiTabla SET lblSumaCoberturasEx = '" & .lblSumaCoberturasEx.Caption & _
'                "', lblSumaCoberturasNEx = '" & .lblSumaCoberturasNEx.Caption & _
'                "', lblSumCobNExIVA = '" & .lblSumCobNExIVA.Caption & _
'                "', lblTotalServicio = '" & .lblTotalServicio.Caption & _
'                "', lblTotalServicioIVA = '" & .lblTotalServicioIVA.Caption & _
'                "', lblTotalTotal = '" & .lblTotalTotal.Caption & _
'                "' WHERE MiTabla.lblItem = '" & Me.ItemC.Caption & "'"
                
'        End With

End Sub


Sub cboCobNombre_Click()
Dim rs2 As ADODB.Recordset
Dim sql As String

sql = "SELECT * FROM tblAuxCobNombre WHERE (((tblAuxCobNombre.Nombre)='" & Me.cboCobNombre.Text & "'));"

Set rs2 = Module4.Crear_Recordset(Module4.Conn, sql)

Me.lblCondicion.Caption = rs2.Fields(2).Value

rs2.Close
Set rs2 = Nothing

End Sub

'Private Sub txtValor_LostFocus()
'    If txtValor.Text = "" Then txtValor.Text = 0
''    show_cobertura
''    refresh_valor
'End Sub
Private Sub txtValor_KeyPress(KeyAscii As Integer)

    If Not Module3.controlNros(KeyAscii) Then
        KeyAscii = 0
'    Else
'        If KeyAscii = 13 Then
'            show_cobertura
'            refresh_valor
'        End If
    End If
    
End Sub


Private Sub txtFechaDocComp_GotFocus()
     With Me.MonthView1
    .Visible = True
    .Left = 4680
    .Top = 5040
    End With
    'ingreso_fecha Me.txtFechaDocComp.Name
    Module2.Wmaskname "Fecha.txt", Me.txtFechaDocComp.Name
End Sub
Private Sub txtFechaDocComp_KeyDown(KeyCode As Integer, Shift As Integer)
    mascara KeyCode, Me.txtFechaDocComp.Name
End Sub
Private Sub txtFechaDocComp_Validate(Cancel As Boolean)
    validar_fecha Me.txtFechaDocComp.Name, Cancel
End Sub

Private Sub txtFechaCobro_GotFocus()
     With Me.MonthView1
    .Visible = True
    .Left = 4680
    .Top = 6360
    End With
    'ingreso_fecha Me.txtFechaCobro.Name
     Module2.Wmaskname "Fecha.txt", Me.txtFechaCobro.Name
End Sub
Private Sub txtFechaCobro_KeyDown(KeyCode As Integer, Shift As Integer)
    mascara KeyCode, Me.txtFechaCobro.Name
End Sub
Private Sub txtFechaCobro_Validate(Cancel As Boolean)
    validar_fecha Me.txtFechaCobro.Name, Cancel
End Sub

Private Sub txtFechaEnvioDoc_GotFocus()
     With Me.MonthView1
    .Visible = True
    .Left = 8880
    .Top = 4200
    End With
    'ingreso_fecha Me.txtFechaEnvioDoc.Name
    Module2.Wmaskname "Fecha.txt", Me.txtFechaEnvioDoc.Name
End Sub
Private Sub txtFechaEnvioDoc_KeyDown(KeyCode As Integer, Shift As Integer)
    mascara KeyCode, Me.txtFechaEnvioDoc.Name
End Sub
Private Sub txtFechaEnvioDoc_Validate(Cancel As Boolean)
    validar_fecha Me.txtFechaEnvioDoc.Name, Cancel
End Sub

Private Sub MonthView1_DateClick(ByVal DateClicked As Date)


    ingreso_fecha Module2.Rmaskname("Fecha.txt")
    
    
    Me.MonthView1.Visible = False
End Sub

Private Sub MonthView1_LostFocus()
    If Me.MonthView1.Visible = True Then Me.MonthView1.Visible = False
End Sub

Sub ingreso_fecha(nombre_ctrol As String)
Dim ctrol As Control
Set ctrol = Me.Controls(nombre_ctrol)

ctrol.Format = "dd/mm/yyyy"
ctrol.Mask = "##/##/####"
ctrol.Text = Format(MonthView1.Value, ctrol.Format)

Set ctrol = Nothing
End Sub


Sub mascara(valor As Integer, name_Ctrol As String)
Dim ctrol As MaskEdBox
Set ctrol = Me.Controls(name_Ctrol)
    
    If valor = vbKeyReturn Then
        Me.MonthView1.Visible = False
        ctrol.Mask = ""
        ctrol.Text = ""
        Select Case Left(name_Ctrol, 6)
        Case "txtFec": ctrol.Mask = "##/##/####"
        End Select
    End If
Set ctrol = Nothing
End Sub


Sub validar_fecha(name_Ctrol As String, Cancel As Boolean)
Dim ctrol As MaskEdBox
Set ctrol = Me.Controls(name_Ctrol)

If ctrol.Text = "__/__/____" Then Exit Sub

If Not IsDate(ctrol.FormattedText) Or InStr(1, ctrol.Text, "_") > 0 Then
    MsgBox " La Fecha no es válida ", vbCritical, " Error al ingresar la Fecha "
    If Me.MonthView1.Visible = True Then Me.MonthView1.Visible = False
    ctrol.Mask = ""
    ctrol.Text = ""
    ctrol.Mask = "##/##/####"
    Cancel = True
End If

Set ctrol = Nothing
End Sub
