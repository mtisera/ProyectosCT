VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TabCtl32.Ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form Form1 
   Appearance      =   0  'Flat
   Caption         =   "Gestion Operativa Funeraria"
   ClientHeight    =   10635
   ClientLeft      =   5400
   ClientTop       =   2475
   ClientWidth     =   15465
   ForeColor       =   &H00800000&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   10635
   ScaleWidth      =   15465
   StartUpPosition =   1  'CenterOwner
   WindowState     =   2  'Maximized
   Begin VB.ComboBox CboAño 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      ItemData        =   "Form1.frx":0000
      Left            =   2000
      List            =   "Form1.frx":0002
      TabIndex        =   464
      Top             =   600
      Width           =   1695
   End
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   1695
      Left            =   0
      Picture         =   "Form1.frx":0004
      ScaleHeight     =   1665
      ScaleWidth      =   1905
      TabIndex        =   399
      Top             =   90
      Width           =   1935
   End
   Begin MSComctlLib.ImageList ImageListTree 
      Left            =   2760
      Top             =   2880
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   7
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":9FD6
            Key             =   "imgGuardar"
            Object.Tag             =   "Guardar"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":A8B0
            Key             =   "imgNuevo"
            Object.Tag             =   "Nuevo"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":B18A
            Key             =   "imgEditar"
            Object.Tag             =   "Editar"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":BA64
            Key             =   "imgCerrar"
            Object.Tag             =   "Cerrar"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":C33E
            Key             =   "imgExpandir"
            Object.Tag             =   "Expandir"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":CC18
            Key             =   "imgContraer"
            Object.Tag             =   "Contraer"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":D4F2
            Key             =   "imgFecha"
            Object.Tag             =   "Fecha"
         EndProperty
      EndProperty
   End
   Begin MSComCtl2.MonthView MonthView1 
      Height          =   2310
      Left            =   7320
      TabIndex        =   85
      TabStop         =   0   'False
      Top             =   3240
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
      StartOfWeek     =   141099010
      TitleBackColor  =   16744576
      TitleForeColor  =   16777215
      CurrentDate     =   43944
   End
   Begin VB.ComboBox CboMes 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      ItemData        =   "Form1.frx":DDCC
      Left            =   2000
      List            =   "Form1.frx":DDF4
      TabIndex        =   2
      Top             =   1320
      Width           =   1695
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   600
      Left            =   0
      ScaleHeight     =   570
      ScaleWidth      =   3675
      TabIndex        =   65
      Top             =   1890
      Width           =   3700
      Begin MSComctlLib.Toolbar Toolbar1 
         Height          =   570
         Left            =   0
         TabIndex        =   66
         Top             =   0
         Width           =   3705
         _ExtentX        =   6535
         _ExtentY        =   1005
         ButtonWidth     =   1032
         ButtonHeight    =   1005
         Style           =   1
         ImageList       =   "ImageListTree"
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   6
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "imgNuevo"
               Object.ToolTipText     =   "Ingresar Nuevo"
               ImageIndex      =   2
            EndProperty
            BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "imgEditar"
               Object.ToolTipText     =   "Editar"
               ImageIndex      =   3
            EndProperty
            BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "imgExpandir"
               Object.ToolTipText     =   "Expandir"
               ImageIndex      =   5
            EndProperty
            BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "imgContraer"
               Object.ToolTipText     =   "Contraer"
               ImageIndex      =   6
            EndProperty
            BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "imgGuardar"
               Object.ToolTipText     =   "Guardar"
               ImageIndex      =   1
            EndProperty
            BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "imgCerrar"
               Object.ToolTipText     =   "Salir"
               ImageIndex      =   4
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H8000000D&
      Height          =   690
      Index           =   1
      Left            =   3720
      TabIndex        =   64
      Top             =   1800
      Width           =   16455
      Begin VB.ComboBox cboTipoOperacion 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0E0FF&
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
         ItemData        =   "Form1.frx":DE5D
         Left            =   2280
         List            =   "Form1.frx":DE5F
         TabIndex        =   3
         Top             =   240
         Width           =   4335
      End
      Begin VB.Label lblPropuesta 
         BackColor       =   &H80000016&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   8760
         TabIndex        =   396
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Propuesta:"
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
         Index           =   204
         Left            =   7680
         TabIndex        =   395
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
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
         ForeColor       =   &H00800000&
         Height          =   255
         Index           =   11
         Left            =   13680
         TabIndex        =   80
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Item Nï¿½:"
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
         Index           =   7
         Left            =   10800
         TabIndex        =   78
         Top             =   360
         Width           =   735
      End
      Begin VB.Label FechaHoy 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000016&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   14400
         TabIndex        =   70
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label lblItem 
         BackColor       =   &H80000016&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   11640
         TabIndex        =   69
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Tipo de Operaciï¿½n:"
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
         Index           =   0
         Left            =   360
         TabIndex        =   68
         Top             =   360
         Width           =   1815
      End
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   1790
      Index           =   0
      Left            =   3720
      TabIndex        =   61
      Top             =   0
      Width           =   16455
      Begin VB.TextBox txtEstado 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   765
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   63
         Top             =   960
         Width           =   16215
      End
      Begin VB.CommandButton btnEstado 
         BackColor       =   &H80000004&
         Caption         =   "ESTADO: NORMAL"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   120
         MaskColor       =   &H8000000A&
         Style           =   1  'Graphical
         TabIndex        =   62
         Top             =   240
         Width           =   16215
      End
      Begin VB.TextBox txtFinan 
         Appearance      =   0  'Flat
         BackColor       =   &H000000FF&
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
         Left            =   1560
         TabIndex        =   443
         Text            =   "No"
         Top             =   1200
         Width           =   1335
      End
      Begin VB.Label lblLetras 
         BackColor       =   &H0000FFFF&
         Height          =   255
         Left            =   840
         TabIndex        =   82
         Top             =   1320
         Width           =   375
      End
      Begin VB.Label lblEstado 
         BackColor       =   &H000080FF&
         Caption         =   "no"
         Height          =   375
         Left            =   840
         TabIndex        =   81
         Top             =   1080
         Width           =   375
      End
   End
   Begin MSComctlLib.TreeView TreeView1 
      Height          =   8055
      Left            =   0
      TabIndex        =   0
      Top             =   2610
      Width           =   3705
      _ExtentX        =   6535
      _ExtentY        =   14208
      _Version        =   393217
      Sorted          =   -1  'True
      Style           =   6
      BorderStyle     =   1
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Cambria"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Frame Frame1 
      Height          =   2685
      Index           =   2
      Left            =   3720
      TabIndex        =   67
      Top             =   2520
      Width           =   16455
      Begin VB.ComboBox cboMetalica 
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
         ItemData        =   "Form1.frx":DE61
         Left            =   11640
         List            =   "Form1.frx":DE63
         TabIndex        =   425
         Top             =   1680
         Width           =   1095
      End
      Begin VB.ComboBox cboTanatopraxia 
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
         Left            =   15000
         TabIndex        =   8
         Top             =   1680
         Width           =   1095
      End
      Begin VB.ComboBox cboTraumatico 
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
         Left            =   15000
         TabIndex        =   9
         Top             =   2160
         Width           =   1095
      End
      Begin VB.ComboBox cboAtendio 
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
         Left            =   10200
         TabIndex        =   10
         Top             =   2160
         Width           =   2535
      End
      Begin VB.ComboBox cboTipoAtaud 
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
         Left            =   1920
         TabIndex        =   6
         Top             =   1680
         Width           =   3015
      End
      Begin VB.ComboBox cboCobertura 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0E0FF&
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
         Left            =   8400
         TabIndex        =   7
         Top             =   360
         Width           =   2655
      End
      Begin VB.ComboBox cboServicio 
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
         Left            =   1920
         TabIndex        =   5
         Tag             =   "Audit"
         Top             =   1200
         Width           =   3015
      End
      Begin VB.TextBox txtNombreFallecido 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0E0FF&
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
         TabIndex        =   4
         Top             =   240
         Width           =   4695
      End
      Begin MSMask.MaskEdBox txtFechaFallecim 
         Height          =   375
         Left            =   1920
         TabIndex        =   400
         TabStop         =   0   'False
         Top             =   720
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         BorderStyle     =   0
         Appearance      =   0
         BackColor       =   12640511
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
      Begin MSComctlLib.ProgressBar ProgressBar1 
         Height          =   375
         Left            =   5520
         TabIndex        =   421
         Top             =   1560
         Width           =   4575
         _ExtentX        =   8070
         _ExtentY        =   661
         _Version        =   393216
         Appearance      =   0
         Scrolling       =   1
      End
      Begin VB.Label lblTamañoAtaud 
         BackColor       =   &H80000016&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   1920
         TabIndex        =   465
         Top             =   2160
         Width           =   3015
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "S.G.:"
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
         Height          =   300
         Index           =   82
         Left            =   10680
         TabIndex        =   426
         Top             =   1800
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Tamaño Servicio:"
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
         Index           =   118
         Left            =   120
         TabIndex        =   394
         Top             =   2280
         Width           =   1695
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Tanatopraxia:"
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
         Index           =   8
         Left            =   13680
         TabIndex        =   79
         Top             =   1800
         Width           =   1215
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Traumatico:"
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
         Index           =   10
         Left            =   13800
         TabIndex        =   77
         Top             =   2280
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Tipo de Ataud:"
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
         Index           =   6
         Left            =   480
         TabIndex        =   76
         Top             =   1800
         Width           =   1335
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000003&
         Caption         =   "Cobertura:"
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
         Height          =   300
         Index           =   5
         Left            =   7320
         TabIndex        =   75
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Nro. Servicio:"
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
         Index           =   4
         Left            =   240
         TabIndex        =   74
         Top             =   1320
         Width           =   1575
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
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
         ForeColor       =   &H00800000&
         Height          =   255
         Index           =   3
         Left            =   9240
         TabIndex        =   73
         Top             =   2280
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Fecha Fallecim.:"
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
         Index           =   2
         Left            =   240
         TabIndex        =   72
         Top             =   840
         Width           =   1575
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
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
         Height          =   375
         Index           =   1
         Left            =   240
         TabIndex        =   71
         Top             =   360
         Width           =   1575
      End
      Begin VB.Shape Shape2 
         BackColor       =   &H80000003&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H8000000A&
         Height          =   615
         Left            =   7200
         Top             =   240
         Width           =   3975
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   5400
      Left            =   3840
      TabIndex        =   86
      Top             =   5280
      Width           =   16410
      _ExtentX        =   28945
      _ExtentY        =   9525
      _Version        =   393216
      Tabs            =   11
      Tab             =   6
      TabsPerRow      =   11
      TabHeight       =   758
      ForeColor       =   8388608
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Localizacion"
      TabPicture(0)   =   "Form1.frx":DE65
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Frame1(3)"
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Datos Fallecido"
      TabPicture(1)   =   "Form1.frx":DE81
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame1(4)"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "Datos Familiares"
      TabPicture(2)   =   "Form1.frx":DE9D
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame1(5)"
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "Valores"
      TabPicture(3)   =   "Form1.frx":DEB9
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Check2"
      Tab(3).Control(1)=   "txtClave"
      Tab(3).Control(2)=   "cboPersCobro"
      Tab(3).Control(3)=   "btnCobros"
      Tab(3).Control(4)=   "Frame1(6)"
      Tab(3).Control(5)=   "btnClaveOK"
      Tab(3).Control(6)=   "Shape4"
      Tab(3).ControlCount=   7
      TabCaption(4)   =   "Cert.Med/Muni"
      TabPicture(4)   =   "Form1.frx":DED5
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "Frame1(7)"
      Tab(4).ControlCount=   1
      TabCaption(5)   =   "Colocar"
      TabPicture(5)   =   "Form1.frx":DEF1
      Tab(5).ControlEnabled=   0   'False
      Tab(5).Control(0)=   "Frame1(8)"
      Tab(5).ControlCount=   1
      TabCaption(6)   =   "Velatorio"
      TabPicture(6)   =   "Form1.frx":DF0D
      Tab(6).ControlEnabled=   -1  'True
      Tab(6).Control(0)=   "Frame1(11)"
      Tab(6).Control(0).Enabled=   0   'False
      Tab(6).Control(1)=   "Frame1(10)"
      Tab(6).Control(1).Enabled=   0   'False
      Tab(6).ControlCount=   2
      TabCaption(7)   =   "Sepelio"
      TabPicture(7)   =   "Form1.frx":DF29
      Tab(7).ControlEnabled=   0   'False
      Tab(7).Control(0)=   "Frame1(12)"
      Tab(7).ControlCount=   1
      TabCaption(8)   =   "Crematorio"
      TabPicture(8)   =   "Form1.frx":DF45
      Tab(8).ControlEnabled=   0   'False
      Tab(8).Control(0)=   "Frame1(13)"
      Tab(8).ControlCount=   1
      TabCaption(9)   =   "Traslado"
      TabPicture(9)   =   "Form1.frx":DF61
      Tab(9).ControlEnabled=   0   'False
      Tab(9).Control(0)=   "Frame1(14)"
      Tab(9).ControlCount=   1
      TabCaption(10)  =   "Notas"
      TabPicture(10)  =   "Form1.frx":DF7D
      Tab(10).ControlEnabled=   0   'False
      Tab(10).Control(0)=   "Frame1(15)"
      Tab(10).Control(1)=   "Frame1(17)"
      Tab(10).Control(2)=   "Frame1(16)"
      Tab(10).Control(3)=   "Frame1(18)"
      Tab(10).ControlCount=   4
      Begin VB.Frame Frame1 
         Height          =   4725
         Index           =   10
         Left            =   120
         TabIndex        =   446
         Top             =   480
         Width           =   4215
         Begin VB.ComboBox cboCorregir 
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
            ItemData        =   "Form1.frx":DF99
            Left            =   1680
            List            =   "Form1.frx":DF9B
            TabIndex        =   449
            Text            =   "1"
            Top             =   840
            Width           =   855
         End
         Begin VB.ComboBox cboAzafata4 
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
            Left            =   1680
            TabIndex        =   448
            Top             =   3360
            Width           =   2055
         End
         Begin VB.ComboBox cboLugarServicio 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFC0C0&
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
            ItemData        =   "Form1.frx":DF9D
            Left            =   1680
            List            =   "Form1.frx":DF9F
            TabIndex        =   447
            Top             =   360
            Width           =   2415
         End
         Begin MSMask.MaskEdBox txtHoraCierreSala 
            Height          =   375
            Left            =   1680
            TabIndex        =   450
            Top             =   2880
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   661
            _Version        =   393216
            BorderStyle     =   0
            Appearance      =   0
            BackColor       =   16777215
            ForeColor       =   8388608
            AutoTab         =   -1  'True
            MaxLength       =   5
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "hh:mm"
            Mask            =   "##:##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox txtFechaHabVelatorio 
            Height          =   375
            Left            =   1680
            TabIndex        =   451
            TabStop         =   0   'False
            Top             =   1320
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   661
            _Version        =   393216
            BorderStyle     =   0
            Appearance      =   0
            BackColor       =   16777215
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
         Begin MSMask.MaskEdBox txtFechaCierreSala 
            Height          =   375
            Left            =   1680
            TabIndex        =   452
            TabStop         =   0   'False
            Top             =   2400
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   661
            _Version        =   393216
            BorderStyle     =   0
            Appearance      =   0
            BackColor       =   16777215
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
         Begin MSMask.MaskEdBox txtHoraHabVelatorio 
            Height          =   375
            Left            =   1680
            TabIndex        =   453
            Top             =   1800
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   661
            _Version        =   393216
            BorderStyle     =   0
            Appearance      =   0
            BackColor       =   16777215
            ForeColor       =   8388608
            AutoTab         =   -1  'True
            MaxLength       =   5
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "hh:mm"
            Mask            =   "##:##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblSaveTable 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H80000002&
            Caption         =   "<"
            BeginProperty Font 
               Name            =   "Wingdings"
               Size            =   18
               Charset         =   2
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   375
            Left            =   2880
            TabIndex        =   1
            Top             =   840
            Width           =   495
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00800000&
            Height          =   255
            Index           =   115
            Left            =   13680
            TabIndex        =   442
            Top             =   360
            Width           =   615
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000016&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   14400
            TabIndex        =   463
            Top             =   240
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Turno:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Index           =   95
            Left            =   840
            TabIndex        =   462
            Top             =   960
            Width           =   735
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Fecha Habilit.:"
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
            Index           =   128
            Left            =   240
            TabIndex        =   461
            Top             =   1440
            Width           =   1335
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Hora Cierre:"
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
            Index           =   129
            Left            =   360
            TabIndex        =   460
            Top             =   3000
            Width           =   1215
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Hora Habilit.:"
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
            Index           =   132
            Left            =   360
            TabIndex        =   459
            Top             =   1920
            Width           =   1215
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Fecha Cierre:"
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
            Index           =   136
            Left            =   360
            TabIndex        =   458
            Top             =   2520
            Width           =   1215
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Asistente Turno:"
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
            Index           =   141
            Left            =   120
            TabIndex        =   457
            Top             =   3480
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "hs."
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
            Index           =   145
            Left            =   2400
            TabIndex        =   456
            Top             =   3000
            Width           =   375
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "hs."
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
            Index           =   146
            Left            =   2400
            TabIndex        =   455
            Top             =   1920
            Width           =   375
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Lugar Velatorio:"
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
            Index           =   127
            Left            =   120
            TabIndex        =   454
            Top             =   480
            Width           =   1455
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H008080FF&
         Caption         =   "Pendientes"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   1455
         Index           =   15
         Left            =   -74880
         TabIndex        =   439
         Top             =   720
         Width           =   16215
         Begin VB.TextBox txtPendientes 
            Appearance      =   0  'Flat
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
            Height          =   1095
            Left            =   120
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   440
            Top             =   240
            Width           =   15975
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H0080FFFF&
         Caption         =   "Comentarios"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   1455
         Index           =   17
         Left            =   -74880
         TabIndex        =   437
         Top             =   3840
         Width           =   16215
         Begin VB.TextBox txtComentarios 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Height          =   1095
            Left            =   120
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   438
            Top             =   240
            Width           =   15975
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H0080FF80&
         Caption         =   "Finalizados"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   1455
         Index           =   16
         Left            =   -74880
         TabIndex        =   435
         Top             =   2280
         Width           =   16215
         Begin VB.TextBox txtFinalizados 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Height          =   1095
            Left            =   120
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   436
            Top             =   240
            Width           =   15975
         End
      End
      Begin VB.CheckBox Check2 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   -62640
         TabIndex        =   419
         Top             =   4800
         Width           =   255
      End
      Begin VB.TextBox txtClave 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   -61680
         TabIndex        =   416
         Top             =   4680
         Width           =   2295
      End
      Begin VB.ComboBox cboPersCobro 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   360
         Left            =   -61680
         TabIndex        =   415
         Top             =   4200
         Width           =   2295
      End
      Begin VB.CommandButton btnCobros 
         Appearance      =   0  'Flat
         Caption         =   "4"
         BeginProperty Font 
            Name            =   "Wingdings 2"
            Size            =   18
            Charset         =   2
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3285
         Left            =   -59160
         MaskColor       =   &H00FFC0C0&
         Style           =   1  'Graphical
         TabIndex        =   412
         ToolTipText     =   "Ingreso Cobros"
         Top             =   480
         Width           =   495
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Height          =   4695
         Index           =   18
         Left            =   -74880
         TabIndex        =   393
         Top             =   600
         Width           =   16215
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000003&
         BorderStyle     =   0  'None
         Height          =   4815
         Index           =   5
         Left            =   -74910
         TabIndex        =   366
         Top             =   480
         Width           =   16215
         Begin VB.Frame Frame1 
            Appearance      =   0  'Flat
            BackColor       =   &H0080FFFF&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1335
            Index           =   9
            Left            =   9480
            TabIndex        =   368
            Top             =   3480
            Width           =   6855
            Begin VB.TextBox txtDefuncionNro 
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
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
               TabIndex        =   59
               Top             =   720
               Width           =   2175
            End
            Begin VB.CheckBox Check1 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Esta en Sobre:"
               BeginProperty Font 
                  Name            =   "Tahoma"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   255
               Index           =   37
               Left            =   4800
               TabIndex        =   369
               Top             =   960
               Width           =   1695
            End
            Begin MSMask.MaskEdBox txtFechaRecCD 
               Height          =   375
               Left            =   2400
               TabIndex        =   427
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
               BackColor       =   &H0080FFFF&
               Caption         =   "Fecha Recep. Defunciï¿½n:"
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
               Left            =   120
               TabIndex        =   428
               Top             =   360
               Width           =   2175
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H0080FFFF&
               Caption         =   "Defuncion Nro:"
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
               Index           =   60
               Left            =   480
               TabIndex        =   370
               Top             =   840
               Width           =   1335
            End
         End
         Begin VB.ComboBox cboTipoDNITitular 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0E0FF&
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
            Left            =   9480
            TabIndex        =   42
            Top             =   120
            Width           =   1095
         End
         Begin VB.ComboBox cboTipoDniAut 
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
            Left            =   1920
            TabIndex        =   57
            Top             =   3480
            Width           =   1095
         End
         Begin VB.TextBox txtTelAutRetiro 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   9480
            TabIndex        =   56
            Top             =   3000
            Width           =   4815
         End
         Begin VB.TextBox txtParentescoRetiro 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   9480
            TabIndex        =   54
            Top             =   2520
            Width           =   4815
         End
         Begin VB.TextBox txtTelOtros 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   9480
            TabIndex        =   52
            Top             =   2040
            Width           =   4815
         End
         Begin VB.TextBox txtMailTit 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0E0FF&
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
            Left            =   9480
            TabIndex        =   49
            Top             =   1560
            Width           =   3135
         End
         Begin VB.TextBox txtTelCelTitular 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0E0FF&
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
            Left            =   9480
            TabIndex        =   48
            Top             =   1080
            Width           =   4815
         End
         Begin VB.TextBox txtTelFijoTitular 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0E0FF&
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
            Left            =   9480
            TabIndex        =   47
            Top             =   600
            Width           =   4815
         End
         Begin VB.TextBox txtDomicilioRetiro 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            TabIndex        =   55
            Top             =   3000
            Width           =   4815
         End
         Begin VB.TextBox txtAutorizaRetiroFall 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            TabIndex        =   53
            Top             =   2520
            Width           =   4815
         End
         Begin VB.TextBox txtContactoOtros 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            TabIndex        =   51
            Top             =   2040
            Width           =   4815
         End
         Begin VB.TextBox txtParentescoTitular 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            TabIndex        =   50
            Top             =   1560
            Width           =   4815
         End
         Begin VB.TextBox txtLocalidadTitular 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0E0FF&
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
            TabIndex        =   46
            Top             =   1080
            Width           =   4815
         End
         Begin VB.TextBox txtDomicilioTitular 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0E0FF&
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
            TabIndex        =   45
            Top             =   600
            Width           =   4815
         End
         Begin VB.TextBox txtTitular 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0E0FF&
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
            TabIndex        =   41
            Top             =   120
            Width           =   4815
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "Fotoc. DNI:"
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
            Index           =   24
            Left            =   12960
            TabIndex        =   367
            Top             =   1680
            Width           =   1335
         End
         Begin MSMask.MaskEdBox txtFecha_nacim_tit 
            Height          =   375
            Left            =   14760
            TabIndex        =   44
            Top             =   120
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   661
            _Version        =   393216
            BorderStyle     =   0
            Appearance      =   0
            BackColor       =   12640511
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
         Begin MSMask.MaskEdBox txtDniAutorizaRetiro 
            Height          =   375
            Left            =   4560
            TabIndex        =   58
            Top             =   3480
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   661
            _Version        =   393216
            BorderStyle     =   0
            Appearance      =   0
            BackColor       =   16777215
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
            Mask            =   ">a9.999.999"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox txtDniTitular 
            Height          =   375
            Left            =   11520
            TabIndex        =   43
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   661
            _Version        =   393216
            BorderStyle     =   0
            Appearance      =   0
            BackColor       =   12640511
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
            Mask            =   ">a9.999.999"
            PromptChar      =   "_"
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Nombre Titular:"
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
            Index           =   42
            Left            =   240
            TabIndex        =   388
            Top             =   240
            Width           =   1575
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Tel. Fijo Titular:"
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
            Index           =   43
            Left            =   7800
            TabIndex        =   387
            Top             =   720
            Width           =   1575
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Domicilio Autoriza:"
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
            Index           =   44
            Left            =   120
            TabIndex        =   386
            Top             =   3120
            Width           =   1695
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Autoriza Retiro:"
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
            Height          =   495
            Index           =   45
            Left            =   240
            TabIndex        =   385
            Top             =   2640
            Width           =   1575
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Contacto Otros:"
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
            Index           =   46
            Left            =   240
            TabIndex        =   384
            Top             =   2160
            Width           =   1575
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Parentezco con Fall:"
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
            Index           =   47
            Left            =   0
            TabIndex        =   383
            Top             =   1680
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Localidad Titular:"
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
            Index           =   48
            Left            =   240
            TabIndex        =   382
            Top             =   1200
            Width           =   1575
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Domicilio Titular:"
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
            Index           =   49
            Left            =   240
            TabIndex        =   381
            Top             =   720
            Width           =   1575
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Tipo Doc.:"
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
            Index           =   50
            Left            =   8400
            TabIndex        =   380
            Top             =   240
            Width           =   975
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Tipo Doc.:"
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
            Index           =   51
            Left            =   840
            TabIndex        =   379
            Top             =   3600
            Width           =   975
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Telefonos Autorizante:"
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
            Index           =   52
            Left            =   7200
            TabIndex        =   378
            Top             =   3120
            Width           =   2175
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Parentezco Retiro:"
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
            Index           =   53
            Left            =   7440
            TabIndex        =   377
            Top             =   2640
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Tel. Contacto Otros:"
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
            Index           =   54
            Left            =   7560
            TabIndex        =   376
            Top             =   2160
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Mail Titular:"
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
            Index           =   55
            Left            =   7800
            TabIndex        =   375
            Top             =   1680
            Width           =   1575
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Tel. Celular Titular:"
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
            Index           =   56
            Left            =   7560
            TabIndex        =   374
            Top             =   1200
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Nro. Doc:"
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
            Index           =   57
            Left            =   3480
            TabIndex        =   373
            Top             =   3600
            Width           =   975
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Nro. Doc:"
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
            Index           =   58
            Left            =   10560
            TabIndex        =   372
            Top             =   240
            Width           =   855
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Fecha Nac.:"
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
            Index           =   59
            Left            =   13560
            TabIndex        =   371
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000003&
         BorderStyle     =   0  'None
         Height          =   4815
         Index           =   3
         Left            =   -74910
         TabIndex        =   354
         Top             =   480
         Width           =   16215
         Begin VB.TextBox txtDomicilioFallecim 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            TabIndex        =   12
            Top             =   600
            Width           =   4815
         End
         Begin VB.TextBox txtObservaciones 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Height          =   1695
            Left            =   120
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   21
            Top             =   3000
            Width           =   15975
         End
         Begin VB.ComboBox cboLugarFallecim 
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
            Left            =   1920
            TabIndex        =   11
            Top             =   120
            Width           =   4815
         End
         Begin VB.ComboBox cboLocalidadFallecim 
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
            Left            =   1920
            TabIndex        =   13
            Top             =   1080
            Width           =   4815
         End
         Begin VB.ComboBox cboPartidoFallecim 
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
            Left            =   1920
            TabIndex        =   14
            Top             =   1560
            Width           =   4815
         End
         Begin VB.ComboBox cboProvFallecim 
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
            Left            =   1920
            TabIndex        =   15
            Top             =   2040
            Width           =   4815
         End
         Begin VB.ComboBox cboDestinoFinal 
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
            Left            =   8880
            TabIndex        =   16
            Top             =   120
            Width           =   4815
         End
         Begin VB.ComboBox cboPartidoDestinoFinal 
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
            Left            =   8880
            TabIndex        =   18
            Top             =   1080
            Width           =   4815
         End
         Begin VB.ComboBox cboUbicacionGral 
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
            Left            =   8880
            TabIndex        =   19
            Top             =   1560
            Width           =   4815
         End
         Begin VB.ComboBox cboUbicacionEsp 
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
            Left            =   8880
            TabIndex        =   20
            Top             =   2040
            Width           =   4815
         End
         Begin VB.ComboBox cboLocalidadDestinoFinal 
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
            Left            =   8880
            TabIndex        =   17
            Top             =   600
            Width           =   4815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Lugar Fallecimiento:"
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
            Index           =   12
            Left            =   0
            TabIndex        =   365
            Top             =   240
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Domicilio Fallecim.:"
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
            Index           =   13
            Left            =   -120
            TabIndex        =   364
            Top             =   720
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Destino Final:"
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
            Index           =   14
            Left            =   6840
            TabIndex        =   363
            Top             =   240
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Pertenencias de Valor:"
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
            Index           =   15
            Left            =   0
            TabIndex        =   362
            Top             =   2640
            Width           =   2055
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Provincia Fallecim.:"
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
            Index           =   16
            Left            =   -120
            TabIndex        =   361
            Top             =   2160
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Partido Fallecim.:"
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
            Index           =   17
            Left            =   -120
            TabIndex        =   360
            Top             =   1680
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Localidad Fallecim.:"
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
            Index           =   18
            Left            =   -120
            TabIndex        =   359
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Ubicacion Especifica:"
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
            Index           =   21
            Left            =   6840
            TabIndex        =   358
            Top             =   2160
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Ubicacion General:"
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
            Index           =   22
            Left            =   6840
            TabIndex        =   357
            Top             =   1680
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Partido Dest. Final:"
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
            Index           =   23
            Left            =   6840
            TabIndex        =   356
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Localidad Dest. Final:"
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
            Index           =   24
            Left            =   6840
            TabIndex        =   355
            Top             =   720
            Width           =   1935
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000003&
         BorderStyle     =   0  'None
         Height          =   4815
         Index           =   4
         Left            =   -74910
         TabIndex        =   329
         Top             =   480
         Width           =   16215
         Begin MSMask.MaskEdBox txtDniFallecido 
            Height          =   375
            Left            =   4680
            TabIndex        =   31
            Top             =   2520
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   661
            _Version        =   393216
            BorderStyle     =   0
            Appearance      =   0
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
            Mask            =   ">a9.999.999"
            PromptChar      =   "_"
         End
         Begin VB.ComboBox cboLocalActualFall 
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
            Left            =   8880
            TabIndex        =   27
            Top             =   600
            Width           =   4815
         End
         Begin VB.ComboBox cboProvNacimFall 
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
            Left            =   8880
            TabIndex        =   39
            Top             =   3000
            Width           =   4815
         End
         Begin VB.ComboBox cboProvActualFall 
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
            Left            =   8880
            TabIndex        =   29
            Top             =   1560
            Width           =   4815
         End
         Begin VB.ComboBox cboPartidoActualFall 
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
            Left            =   8880
            TabIndex        =   28
            Top             =   1080
            Width           =   4815
         End
         Begin VB.ComboBox cboOcupacion 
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
            Left            =   4680
            TabIndex        =   33
            Top             =   3000
            Width           =   2175
         End
         Begin VB.ComboBox cboProvRealFall 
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
            Left            =   2040
            TabIndex        =   25
            Top             =   1560
            Width           =   4815
         End
         Begin VB.ComboBox cboPartidoRealFall 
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
            Left            =   2040
            TabIndex        =   24
            Top             =   1080
            Width           =   4815
         End
         Begin VB.ComboBox cboLocalidadRealFall 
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
            Left            =   2040
            TabIndex        =   23
            Top             =   600
            Width           =   4815
         End
         Begin VB.TextBox txtDomicilioRealFall 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   2040
            TabIndex        =   22
            Top             =   120
            Width           =   4815
         End
         Begin VB.TextBox txtDomicilioActualFall 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   8880
            TabIndex        =   26
            Top             =   120
            Width           =   4815
         End
         Begin VB.ComboBox cboTipoDniFall 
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
            Left            =   1920
            TabIndex        =   30
            Top             =   2520
            Width           =   1095
         End
         Begin VB.TextBox txtEdadFall 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            TabIndex        =   34
            Top             =   3480
            Width           =   975
         End
         Begin VB.ComboBox cboSexoFall 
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
            Left            =   1920
            TabIndex        =   36
            Top             =   3960
            Width           =   1455
         End
         Begin VB.ComboBox cboNacionalidad 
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
            Left            =   4680
            TabIndex        =   35
            Top             =   3480
            Width           =   2175
         End
         Begin VB.ComboBox cboEstadoCivil 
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
            Left            =   4680
            TabIndex        =   60
            Top             =   3960
            Width           =   2175
         End
         Begin VB.TextBox txtLugarNacimFall 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   8880
            TabIndex        =   38
            Top             =   2520
            Width           =   4815
         End
         Begin VB.ComboBox cboDiario 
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
            Left            =   8760
            TabIndex        =   40
            Top             =   3960
            Width           =   855
         End
         Begin VB.ComboBox cboContextura 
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
            Left            =   4680
            TabIndex        =   37
            Top             =   4440
            Width           =   2175
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "Tenemos DNI Fallecido:"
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
            Index           =   23
            Left            =   2760
            TabIndex        =   333
            Top             =   2160
            Width           =   2415
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "Diario Enviado:"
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
            Index           =   31
            Left            =   9720
            TabIndex        =   332
            Top             =   4080
            Width           =   1695
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "WEB Subida:"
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
            Index           =   32
            Left            =   9720
            TabIndex        =   331
            Top             =   4440
            Width           =   1695
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "Chequeado:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   36
            Left            =   12360
            TabIndex        =   330
            Top             =   4080
            Width           =   1335
         End
         Begin MSMask.MaskEdBox txtFechaNacimFall 
            Height          =   375
            Left            =   1920
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   3000
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   661
            _Version        =   393216
            BorderStyle     =   0
            Appearance      =   0
            BackColor       =   16777215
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
            BackColor       =   &H80000003&
            Caption         =   "Domicilio Real:"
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
            Index           =   20
            Left            =   0
            TabIndex        =   353
            Top             =   240
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Localidad Real:"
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
            Index           =   19
            Left            =   0
            TabIndex        =   352
            Top             =   720
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Localidad Actual:"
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
            Index           =   25
            Left            =   6840
            TabIndex        =   351
            Top             =   720
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Domicilio Actual:"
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
            Index           =   26
            Left            =   6840
            TabIndex        =   350
            Top             =   240
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Provincia Real:"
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
            Index           =   27
            Left            =   0
            TabIndex        =   349
            Top             =   1680
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Partido Real:"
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
            Index           =   28
            Left            =   0
            TabIndex        =   348
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Partido Actual:"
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
            Index           =   29
            Left            =   6840
            TabIndex        =   347
            Top             =   1200
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Provincia Actual:"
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
            Index           =   30
            Left            =   6840
            TabIndex        =   346
            Top             =   1680
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Nro. Doc:"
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
            Index           =   31
            Left            =   3240
            TabIndex        =   345
            Top             =   2640
            Width           =   1335
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Ocupacion:"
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
            Index           =   32
            Left            =   3480
            TabIndex        =   344
            Top             =   3120
            Width           =   1095
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Fecha Nac.:"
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
            Index           =   33
            Left            =   480
            TabIndex        =   343
            Top             =   3120
            Width           =   1335
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Tipo Doc.:"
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
            Index           =   34
            Left            =   840
            TabIndex        =   342
            Top             =   2640
            Width           =   975
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Estado Civil:"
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
            Index           =   35
            Left            =   3480
            TabIndex        =   341
            Top             =   4080
            Width           =   1095
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Nacionalidad:"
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
            Index           =   36
            Left            =   3240
            TabIndex        =   340
            Top             =   3600
            Width           =   1335
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Sexo:"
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
            Index           =   37
            Left            =   720
            TabIndex        =   339
            Top             =   4080
            Width           =   1095
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Edad:"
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
            Index           =   38
            Left            =   720
            TabIndex        =   338
            Top             =   3600
            Width           =   1095
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Diario:"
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
            Index           =   39
            Left            =   7320
            TabIndex        =   337
            Top             =   4080
            Width           =   1335
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Provincia Nacimiento:"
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
            Index           =   40
            Left            =   6840
            TabIndex        =   336
            Top             =   3120
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Lugar de Nacimiento:"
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
            Index           =   41
            Left            =   6840
            TabIndex        =   335
            Top             =   2640
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Contextura Corporal:"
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
            Index           =   109
            Left            =   2640
            TabIndex        =   334
            Top             =   4440
            Width           =   1935
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Height          =   4815
         Index           =   7
         Left            =   -74880
         TabIndex        =   310
         Top             =   480
         Width           =   16215
         Begin VB.TextBox txtLugarFirmaCert 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   2040
            TabIndex        =   320
            Top             =   1080
            Width           =   8655
         End
         Begin VB.TextBox txtAsentar 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   8160
            TabIndex        =   319
            Top             =   2520
            Width           =   6255
         End
         Begin VB.TextBox txtNotasMedico 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Height          =   1095
            Left            =   5160
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   318
            Top             =   3120
            Width           =   9375
         End
         Begin VB.TextBox txtFirmaCertMedico 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   5880
            TabIndex        =   317
            Top             =   600
            Width           =   4815
         End
         Begin VB.TextBox txtCausaFallecim 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   2040
            TabIndex        =   316
            Top             =   120
            Width           =   8655
         End
         Begin VB.ComboBox cboCertMedico 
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
            Left            =   2040
            TabIndex        =   315
            Top             =   600
            Width           =   2535
         End
         Begin VB.ComboBox cboOficio 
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
            Left            =   13200
            TabIndex        =   314
            Top             =   120
            Width           =   1215
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "Certificado Medico:"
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
            Index           =   25
            Left            =   1560
            TabIndex        =   313
            Top             =   2640
            Width           =   2055
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "Firmado por el Familiar:"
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
            Index           =   26
            Left            =   1200
            TabIndex        =   312
            Top             =   3120
            Width           =   2415
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "Completar HDAC con Cert. Medico:"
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
            Index           =   27
            Left            =   240
            TabIndex        =   311
            Top             =   3600
            Width           =   3375
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Causa de Fallecim.:"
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
            Index           =   78
            Left            =   240
            TabIndex        =   328
            Top             =   240
            Width           =   1695
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Firma Cert. Medico:"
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
            Index           =   79
            Left            =   120
            TabIndex        =   327
            Top             =   720
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Lugar de Firma:"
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
            Index           =   80
            Left            =   120
            TabIndex        =   326
            Top             =   1200
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Quien Firma:"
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
            Index           =   81
            Left            =   3960
            TabIndex        =   325
            Top             =   720
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Oficio Liberado:"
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
            Index           =   83
            Left            =   11640
            TabIndex        =   324
            Top             =   240
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Corregir:"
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
            Index           =   96
            Left            =   4200
            TabIndex        =   323
            Top             =   2640
            Width           =   855
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Notas:"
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
            Index           =   104
            Left            =   4200
            TabIndex        =   322
            Top             =   3120
            Width           =   855
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Asienta Def.:"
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
            Index           =   105
            Left            =   6840
            TabIndex        =   321
            Top             =   2640
            Width           =   1215
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Height          =   4815
         Index           =   8
         Left            =   -74880
         TabIndex        =   203
         Top             =   480
         Width           =   16215
         Begin VB.ComboBox cboColocaCapilla 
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
            Left            =   1560
            TabIndex        =   226
            Top             =   3600
            Width           =   2055
         End
         Begin VB.ComboBox cboTanato1 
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
            Left            =   1560
            TabIndex        =   225
            Top             =   2640
            Width           =   2055
         End
         Begin VB.ComboBox cboTanato2 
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
            Left            =   1560
            TabIndex        =   224
            Top             =   3120
            Width           =   2055
         End
         Begin VB.TextBox txtNosEsperaAlli 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFC0C0&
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
            Left            =   10800
            TabIndex        =   223
            Top             =   1200
            Width           =   5175
         End
         Begin VB.TextBox txtReligion 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFC0C0&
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
            Left            =   5640
            TabIndex        =   222
            Top             =   2160
            Width           =   3015
         End
         Begin VB.ComboBox cboColoca3 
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
            Left            =   1560
            TabIndex        =   221
            Top             =   1680
            Width           =   2055
         End
         Begin VB.TextBox txtAdicionalesColocar 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFC0C0&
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
            Left            =   10800
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   220
            Top             =   2280
            Width           =   5175
         End
         Begin VB.ComboBox cboColoca1 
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
            Left            =   1560
            TabIndex        =   219
            Top             =   720
            Width           =   2055
         End
         Begin VB.ComboBox cboColoca2 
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
            Left            =   1560
            TabIndex        =   218
            Top             =   1200
            Width           =   2055
         End
         Begin VB.ComboBox cboColoca4 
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
            Left            =   1560
            TabIndex        =   217
            Top             =   2160
            Width           =   2055
         End
         Begin VB.ComboBox cboColorAtaud 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFC0C0&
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
            Left            =   5640
            TabIndex        =   216
            Top             =   1200
            Width           =   1935
         End
         Begin VB.ComboBox cboTipoMetalica 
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
            Left            =   5640
            TabIndex        =   215
            Top             =   3600
            Width           =   5055
         End
         Begin VB.ComboBox cboPlaca 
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
            Left            =   5640
            TabIndex        =   214
            Top             =   3120
            Width           =   2295
         End
         Begin VB.ComboBox cboTapaAtaud 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFC0C0&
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
            Left            =   5640
            TabIndex        =   213
            Top             =   1680
            Width           =   1935
         End
         Begin VB.ComboBox cboTrasladoColocar 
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
            Left            =   10800
            TabIndex        =   212
            Top             =   720
            Width           =   2655
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   0
            Left            =   3600
            TabIndex        =   211
            Top             =   840
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   1
            Left            =   3600
            TabIndex        =   210
            Top             =   1320
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   2
            Left            =   3600
            TabIndex        =   209
            Top             =   1800
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   3
            Left            =   3600
            TabIndex        =   208
            Top             =   2280
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   4
            Left            =   3600
            TabIndex        =   207
            Top             =   2760
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   5
            Left            =   3600
            TabIndex        =   206
            Top             =   3240
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   6
            Left            =   13440
            TabIndex        =   205
            Top             =   840
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   39
            Left            =   3600
            TabIndex        =   204
            Top             =   3720
            Width           =   255
         End
         Begin VB.Label cboDescAtaud 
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
            Height          =   375
            Left            =   1560
            TabIndex        =   423
            Top             =   240
            Width           =   9135
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Tipo Metalica:"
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
            Index           =   106
            Left            =   4320
            TabIndex        =   244
            Top             =   3600
            Width           =   1215
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Tel. Contacto Retiro:"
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
            Index           =   107
            Left            =   8760
            TabIndex        =   243
            Top             =   1800
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Religion:"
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
            Index           =   108
            Left            =   4200
            TabIndex        =   242
            Top             =   2280
            Width           =   1335
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Coloca Capilla:"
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
            Index           =   110
            Left            =   0
            TabIndex        =   241
            Top             =   3720
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Tapa Ataud:"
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
            Index           =   111
            Left            =   4200
            TabIndex        =   240
            Top             =   1800
            Width           =   1335
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Placa:"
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
            Index           =   112
            Left            =   4800
            TabIndex        =   239
            Top             =   3240
            Width           =   735
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Coloca 4:"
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
            Index           =   113
            Left            =   480
            TabIndex        =   238
            Top             =   2280
            Width           =   975
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Tanatopraxia 2:"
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
            Index           =   114
            Left            =   0
            TabIndex        =   237
            Top             =   3240
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Tanatopraxia 1:"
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
            Index           =   116
            Left            =   0
            TabIndex        =   236
            Top             =   2760
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Color Ataud:"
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
            Index           =   117
            Left            =   4200
            TabIndex        =   235
            Top             =   1320
            Width           =   1335
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Coloca 2:"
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
            Index           =   119
            Left            =   -480
            TabIndex        =   234
            Top             =   1320
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Coloca 3:"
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
            Index           =   120
            Left            =   -480
            TabIndex        =   233
            Top             =   1800
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Traslado Origen:"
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
            Index           =   121
            Left            =   9120
            TabIndex        =   232
            Top             =   840
            Width           =   1575
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Familiar Contacto:"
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
            Index           =   122
            Left            =   8760
            TabIndex        =   231
            Top             =   1320
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Coloca 1:"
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
            Index           =   123
            Left            =   -480
            TabIndex        =   230
            Top             =   840
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Desc. Ataï¿½d:"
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
            Index           =   124
            Left            =   120
            TabIndex        =   229
            Top             =   360
            Width           =   1335
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Detalles Preparacion Fallecido:"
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
            Height          =   495
            Index           =   125
            Left            =   8760
            TabIndex        =   228
            Top             =   2280
            Width           =   1935
         End
         Begin VB.Label lblCodAtaud 
            BackColor       =   &H00FFC0FF&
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
            Left            =   10800
            TabIndex        =   227
            Top             =   240
            Width           =   2655
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000004&
         Height          =   4725
         Index           =   11
         Left            =   4440
         TabIndex        =   172
         Top             =   480
         Width           =   11775
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   7
            Left            =   4080
            TabIndex        =   445
            Top             =   2640
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   8
            Left            =   4080
            TabIndex        =   444
            Top             =   3120
            Width           =   255
         End
         Begin VB.ComboBox cboBuscaMasas 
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
            Left            =   6480
            TabIndex        =   190
            Top             =   1920
            Width           =   2055
         End
         Begin VB.ComboBox cboBuscaCura 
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
            Left            =   6480
            TabIndex        =   189
            Top             =   2400
            Width           =   2055
         End
         Begin VB.ComboBox cboLimpiaSala 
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
            Left            =   6480
            TabIndex        =   188
            Top             =   3480
            Width           =   2055
         End
         Begin VB.ComboBox cboTipoCeremonia 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFC0C0&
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
            Left            =   2040
            TabIndex        =   187
            Top             =   840
            Width           =   2415
         End
         Begin VB.ComboBox cboChequeaLI 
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
            Left            =   6480
            TabIndex        =   186
            Top             =   1440
            Width           =   2055
         End
         Begin VB.ComboBox cboCafeteria 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFC0C0&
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
            Left            =   2040
            TabIndex        =   185
            Top             =   1800
            Width           =   2415
         End
         Begin VB.ComboBox cboVaCura 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFC0C0&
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
            Left            =   2040
            TabIndex        =   184
            Top             =   1320
            Width           =   1095
         End
         Begin VB.ComboBox cboAzafata1 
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
            Left            =   2040
            TabIndex        =   183
            Top             =   2520
            Width           =   2055
         End
         Begin VB.TextBox txtLugarCeremonia 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFC0C0&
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
            Left            =   6600
            ScrollBars      =   2  'Vertical
            TabIndex        =   182
            Top             =   840
            Width           =   3855
         End
         Begin VB.TextBox txtDomicilioCapilla 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFC0C0&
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
            Left            =   2040
            TabIndex        =   181
            Top             =   240
            Width           =   8415
         End
         Begin VB.ComboBox cboAzafata3 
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
            Left            =   2040
            TabIndex        =   180
            Top             =   3480
            Width           =   2055
         End
         Begin VB.ComboBox cboAzafata2 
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
            Left            =   2040
            TabIndex        =   179
            Top             =   3000
            Width           =   2055
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   10
            Left            =   3240
            TabIndex        =   178
            Top             =   1440
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   9
            Left            =   4080
            TabIndex        =   177
            Top             =   3600
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   11
            Left            =   8520
            TabIndex        =   176
            Top             =   3600
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   12
            Left            =   8520
            TabIndex        =   175
            Top             =   1560
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   13
            Left            =   8520
            TabIndex        =   174
            Top             =   2040
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   33
            Left            =   8520
            TabIndex        =   173
            Top             =   2520
            Width           =   255
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Tipo de Cafeterï¿½a:"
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
            Index           =   126
            Left            =   120
            TabIndex        =   202
            Top             =   1920
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Busca Masas:"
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
            Index           =   130
            Left            =   4920
            TabIndex        =   201
            Top             =   2040
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Tipo Ceremonia:"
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
            Index           =   133
            Left            =   120
            TabIndex        =   200
            Top             =   960
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Responso:"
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
            Index           =   134
            Left            =   120
            TabIndex        =   199
            Top             =   1440
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Asistente 2:"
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
            Index           =   135
            Left            =   600
            TabIndex        =   198
            Top             =   3120
            Width           =   1335
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Asistente 3:"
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
            Index           =   137
            Left            =   480
            TabIndex        =   197
            Top             =   3600
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Asistente 1:"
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
            Index           =   138
            Left            =   720
            TabIndex        =   196
            Top             =   2640
            Width           =   1215
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Limpieza Sala:"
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
            Index           =   139
            Left            =   5040
            TabIndex        =   195
            Top             =   3600
            Width           =   1335
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Busca Cura:"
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
            Index           =   140
            Left            =   5040
            TabIndex        =   194
            Top             =   2520
            Width           =   1335
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Dir. Capilla Ardiente:"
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
            Index           =   142
            Left            =   120
            TabIndex        =   193
            Top             =   360
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Lugar Ceremonia:"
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
            Index           =   143
            Left            =   4560
            TabIndex        =   192
            Top             =   960
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Quien Chequea:"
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
            Index           =   144
            Left            =   4920
            TabIndex        =   191
            Top             =   1560
            Width           =   1455
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Height          =   4815
         Index           =   12
         Left            =   -74880
         TabIndex        =   126
         Top             =   480
         Width           =   16215
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   22
            Left            =   8280
            TabIndex        =   397
            Top             =   4440
            Width           =   255
         End
         Begin VB.ComboBox cboPlanchada 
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
            Left            =   2160
            TabIndex        =   151
            Top             =   3840
            Width           =   2055
         End
         Begin VB.ComboBox cboFunebre 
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
            Left            =   2160
            TabIndex        =   150
            Top             =   2880
            Width           =   2055
         End
         Begin VB.ComboBox cboLibre 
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
            Left            =   2160
            TabIndex        =   149
            Top             =   3360
            Width           =   2055
         End
         Begin VB.TextBox txtSeccion 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   6240
            TabIndex        =   148
            Top             =   600
            Width           =   8415
         End
         Begin VB.ComboBox cboSoldador 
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
            Left            =   6240
            TabIndex        =   147
            Top             =   2400
            Width           =   2055
         End
         Begin VB.ComboBox cboCeremoniaCierre 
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
            Left            =   2160
            TabIndex        =   146
            Top             =   1560
            Width           =   975
         End
         Begin VB.ComboBox cboDirige 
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
            Left            =   2160
            TabIndex        =   145
            Top             =   2400
            Width           =   2055
         End
         Begin VB.ComboBox cboRecorrido 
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
            Left            =   6240
            TabIndex        =   144
            Top             =   1560
            Width           =   6975
         End
         Begin VB.ComboBox cboToque 
            Appearance      =   0  'Flat
            BackColor       =   &H80000003&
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
            Left            =   13560
            TabIndex        =   143
            Top             =   120
            Width           =   1095
         End
         Begin VB.ComboBox cboLimpiezaAuto 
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
            Left            =   2160
            TabIndex        =   142
            Top             =   4320
            Width           =   2055
         End
         Begin VB.ComboBox cboRemise1 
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
            Left            =   6240
            TabIndex        =   141
            Top             =   2880
            Width           =   2055
         End
         Begin VB.ComboBox cboRemise3 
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
            Left            =   6240
            TabIndex        =   140
            Top             =   3840
            Width           =   2055
         End
         Begin VB.ComboBox cboRemise2 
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
            Left            =   6240
            TabIndex        =   139
            Top             =   3360
            Width           =   2055
         End
         Begin VB.ComboBox cboLevantaCapilla 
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
            Left            =   6240
            TabIndex        =   138
            Top             =   4320
            Width           =   2055
         End
         Begin VB.TextBox txtPorton 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   6240
            TabIndex        =   137
            Top             =   1080
            Width           =   8415
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   14
            Left            =   4200
            TabIndex        =   136
            Top             =   2520
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   15
            Left            =   4200
            TabIndex        =   135
            Top             =   3000
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   16
            Left            =   4200
            TabIndex        =   134
            Top             =   3480
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   17
            Left            =   4200
            TabIndex        =   133
            Top             =   3960
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   18
            Left            =   4200
            TabIndex        =   132
            Top             =   4440
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   19
            Left            =   8280
            TabIndex        =   131
            Top             =   3000
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   20
            Left            =   8280
            TabIndex        =   130
            Top             =   3480
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   21
            Left            =   8280
            TabIndex        =   129
            Top             =   3960
            Width           =   255
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "Mail Enviado al Cementerio:"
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
            Index           =   34
            Left            =   6000
            TabIndex        =   128
            Top             =   240
            Width           =   2775
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "Notificado Panteon:"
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
            Index           =   35
            Left            =   9120
            TabIndex        =   127
            Top             =   240
            Width           =   2055
         End
         Begin MSMask.MaskEdBox txtHoraSepelio 
            Height          =   375
            Left            =   2160
            TabIndex        =   402
            Top             =   1080
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   661
            _Version        =   393216
            BorderStyle     =   0
            Appearance      =   0
            BackColor       =   16777215
            ForeColor       =   8388608
            AutoTab         =   -1  'True
            MaxLength       =   5
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "hh:mm"
            Mask            =   "##:##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox txtHoraSalidaRecorrido 
            Height          =   375
            Left            =   14640
            TabIndex        =   403
            Top             =   1560
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   661
            _Version        =   393216
            BorderStyle     =   0
            Appearance      =   0
            BackColor       =   16777215
            ForeColor       =   8388608
            AutoTab         =   -1  'True
            MaxLength       =   5
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "hh:mm"
            Mask            =   "##:##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox txtFechaSepelio 
            Height          =   375
            Left            =   2160
            TabIndex        =   405
            TabStop         =   0   'False
            Top             =   600
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   661
            _Version        =   393216
            BorderStyle     =   0
            Appearance      =   0
            BackColor       =   16777215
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
            BackColor       =   &H80000004&
            Caption         =   "hs."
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
            Index           =   147
            Left            =   2880
            TabIndex        =   171
            Top             =   1200
            Width           =   375
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "hs."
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
            Index           =   148
            Left            =   15360
            TabIndex        =   170
            Top             =   1680
            Width           =   375
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Seccion:"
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
            Index           =   151
            Left            =   5280
            TabIndex        =   169
            Top             =   720
            Width           =   855
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Planchada:"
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
            Index           =   152
            Left            =   600
            TabIndex        =   168
            Top             =   3960
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Remise 1:"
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
            Index           =   153
            Left            =   5160
            TabIndex        =   167
            Top             =   3000
            Width           =   975
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Limpieza Auto:"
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
            Index           =   154
            Left            =   720
            TabIndex        =   166
            Top             =   4440
            Width           =   1335
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Dirige:"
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
            Index           =   155
            Left            =   1080
            TabIndex        =   165
            Top             =   2520
            Width           =   975
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Libre:"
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
            Index           =   156
            Left            =   600
            TabIndex        =   164
            Top             =   3480
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Funebre:"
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
            Index           =   158
            Left            =   600
            TabIndex        =   163
            Top             =   3000
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Recorrido:"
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
            Index           =   159
            Left            =   4320
            TabIndex        =   162
            Top             =   1680
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Ubicacion Porton:"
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
            Index           =   160
            Left            =   4320
            TabIndex        =   161
            Top             =   1200
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Hora Sepelio:"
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
            Index           =   161
            Left            =   0
            TabIndex        =   160
            Top             =   1200
            Width           =   2055
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Soldador:"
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
            Index           =   162
            Left            =   5040
            TabIndex        =   159
            Top             =   2520
            Width           =   1095
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Hora Salida:"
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
            Index           =   164
            Left            =   13440
            TabIndex        =   158
            Top             =   1680
            Width           =   1095
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Fecha Sepelio:"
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
            Index           =   165
            Left            =   0
            TabIndex        =   157
            Top             =   720
            Width           =   2055
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Ceremonia de Cierre:"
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
            Index           =   166
            Left            =   0
            TabIndex        =   156
            Top             =   1680
            Width           =   2055
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Toque de Campana:"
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
            Index           =   167
            Left            =   11640
            TabIndex        =   155
            Top             =   240
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Remise 3:"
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
            Index           =   168
            Left            =   5160
            TabIndex        =   154
            Top             =   3960
            Width           =   975
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Remise 2:"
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
            Index           =   169
            Left            =   5160
            TabIndex        =   153
            Top             =   3480
            Width           =   975
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Levanta Cap:"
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
            Index           =   170
            Left            =   4920
            TabIndex        =   152
            Top             =   4440
            Width           =   1215
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Height          =   4815
         Index           =   13
         Left            =   -74880
         TabIndex        =   101
         Top             =   480
         Width           =   16215
         Begin VB.TextBox txtNroFcCrematorio 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0FF&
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
            Left            =   7680
            TabIndex        =   391
            Top             =   3600
            Width           =   2895
         End
         Begin VB.ComboBox cboVaFamiliaCrem 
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
            Left            =   2040
            TabIndex        =   113
            Top             =   1680
            Width           =   975
         End
         Begin VB.ComboBox cboTipoUrna 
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
            Left            =   7680
            TabIndex        =   112
            Top             =   2640
            Width           =   4095
         End
         Begin VB.ComboBox cboTipoCremacion 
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
            Left            =   2040
            TabIndex        =   111
            Top             =   240
            Width           =   3015
         End
         Begin VB.TextBox txtDestinoCenizas 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   7680
            ScrollBars      =   2  'Vertical
            TabIndex        =   110
            Top             =   3120
            Width           =   5655
         End
         Begin VB.ComboBox cboEsperaCeniza 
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
            Left            =   2040
            TabIndex        =   109
            Top             =   2160
            Width           =   975
         End
         Begin VB.ComboBox cboEstadoCrem 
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
            Left            =   13080
            TabIndex        =   108
            Top             =   240
            Width           =   3015
         End
         Begin VB.ComboBox cboTrasladoCrematorio 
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
            Left            =   2040
            TabIndex        =   107
            Top             =   2640
            Width           =   2175
         End
         Begin VB.ComboBox cboVehiculoCrematorio 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFC0C0&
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
            Left            =   2040
            TabIndex        =   106
            Top             =   3120
            Width           =   2175
         End
         Begin VB.ComboBox cboCrematorio 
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
            Left            =   7680
            TabIndex        =   105
            Top             =   240
            Width           =   4095
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "Declaracion Jurada:"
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
            Index           =   28
            Left            =   5880
            TabIndex        =   104
            Top             =   1320
            Width           =   2055
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "Acreditacion Vïnculo:"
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
            Index           =   29
            Left            =   5760
            TabIndex        =   103
            Top             =   1800
            Width           =   2175
         End
         Begin VB.CheckBox Check1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "Aprobacion Municipal:"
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
            Index           =   30
            Left            =   5640
            TabIndex        =   102
            Top             =   2280
            Width           =   2295
         End
         Begin MSMask.MaskEdBox txtHoraCremacion 
            Height          =   375
            Left            =   2040
            TabIndex        =   404
            Top             =   1200
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   661
            _Version        =   393216
            BorderStyle     =   0
            Appearance      =   0
            BackColor       =   16777215
            ForeColor       =   8388608
            AutoTab         =   -1  'True
            MaxLength       =   5
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "hh:mm"
            Mask            =   "##:##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox txtFechaCremacion 
            Height          =   375
            Left            =   2040
            TabIndex        =   406
            TabStop         =   0   'False
            Top             =   720
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   661
            _Version        =   393216
            BorderStyle     =   0
            Appearance      =   0
            BackColor       =   16777215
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
         Begin MSMask.MaskEdBox txtFechaEntrega 
            Height          =   375
            Left            =   13080
            TabIndex        =   407
            TabStop         =   0   'False
            Top             =   720
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   661
            _Version        =   393216
            BorderStyle     =   0
            Appearance      =   0
            BackColor       =   16777215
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
         Begin MSMask.MaskEdBox txtFechaFliaAvisada 
            Height          =   375
            Left            =   7680
            TabIndex        =   408
            TabStop         =   0   'False
            Top             =   720
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   661
            _Version        =   393216
            BorderStyle     =   0
            Appearance      =   0
            BackColor       =   16777215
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
            BackColor       =   &H80000004&
            Caption         =   "Fecha Entrega Urna:"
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
            Index           =   186
            Left            =   11160
            TabIndex        =   398
            Top             =   840
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Nro FC del Crematorio:"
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
            Index           =   191
            Left            =   5520
            TabIndex        =   392
            Top             =   3720
            Width           =   2055
         End
         Begin VB.Label Label1 
            BackColor       =   &H80000004&
            Caption         =   "Urna en Cocheria"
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
            Index           =   181
            Left            =   9480
            TabIndex        =   390
            Top             =   840
            Width           =   1575
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Fecha Familia Avisada:"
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
            Index           =   179
            Left            =   5520
            TabIndex        =   389
            Top             =   840
            Width           =   2055
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Destino Cenizas:"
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
            Index           =   150
            Left            =   6000
            TabIndex        =   125
            Top             =   3240
            Width           =   1575
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Acompaña Familia:"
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
            Index           =   157
            Left            =   120
            TabIndex        =   124
            Top             =   1800
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Tipo de Urna:"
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
            Index           =   163
            Left            =   6120
            TabIndex        =   123
            Top             =   2760
            Width           =   1455
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Hora Cremacion:"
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
            Index           =   171
            Left            =   120
            TabIndex        =   122
            Top             =   1320
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Fecha de Cremacion:"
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
            Index           =   172
            Left            =   0
            TabIndex        =   121
            Top             =   840
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Tipo de Cremacion:"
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
            Index           =   173
            Left            =   120
            TabIndex        =   120
            Top             =   360
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "hs."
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
            Index           =   174
            Left            =   2760
            TabIndex        =   119
            Top             =   1320
            Width           =   375
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Estado:"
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
            Index           =   175
            Left            =   12240
            TabIndex        =   118
            Top             =   360
            Width           =   735
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Espera Cenizas:"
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
            Index           =   176
            Left            =   120
            TabIndex        =   117
            Top             =   2280
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Traslado:"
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
            Index           =   177
            Left            =   720
            TabIndex        =   116
            Top             =   2760
            Width           =   1215
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Vehiculo:"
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
            Index           =   178
            Left            =   1080
            TabIndex        =   115
            Top             =   3240
            Width           =   855
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Crematorio:"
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
            Index           =   180
            Left            =   5760
            TabIndex        =   114
            Top             =   360
            Width           =   1815
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000003&
         BorderStyle     =   0  'None
         Height          =   4815
         Index           =   14
         Left            =   -74880
         TabIndex        =   87
         Top             =   480
         Width           =   16215
         Begin VB.ComboBox cboVaFamiliaTraslado 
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
            Left            =   2040
            TabIndex        =   92
            Top             =   2040
            Width           =   1215
         End
         Begin VB.ComboBox cboTraslado 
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
            Left            =   2040
            TabIndex        =   91
            Top             =   2520
            Width           =   2655
         End
         Begin VB.TextBox txtDestinoTraslado 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   2040
            TabIndex        =   90
            Top             =   120
            Width           =   8655
         End
         Begin VB.TextBox txtEmpresaTraslado 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   2040
            TabIndex        =   89
            Top             =   1560
            Width           =   5175
         End
         Begin VB.ComboBox cboVehiculoTraslado 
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
            Left            =   2040
            TabIndex        =   88
            Top             =   3000
            Width           =   2655
         End
         Begin MSMask.MaskEdBox txtHoraTraslado 
            Height          =   375
            Left            =   2040
            TabIndex        =   401
            Top             =   1080
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   661
            _Version        =   393216
            BorderStyle     =   0
            Appearance      =   0
            BackColor       =   16777215
            ForeColor       =   8388608
            AutoTab         =   -1  'True
            MaxLength       =   5
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "hh:mm"
            Mask            =   "##:##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox txtFechaTraslado 
            Height          =   375
            Left            =   2040
            TabIndex        =   409
            TabStop         =   0   'False
            Top             =   600
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   661
            _Version        =   393216
            BorderStyle     =   0
            Appearance      =   0
            BackColor       =   16777215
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
            BackColor       =   &H80000003&
            Caption         =   "Empresa Traslado:"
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
            Index           =   149
            Left            =   240
            TabIndex        =   100
            Top             =   1680
            Width           =   1695
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Acompaña la familia:"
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
            Index           =   182
            Left            =   0
            TabIndex        =   99
            Top             =   2160
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Traslado Destino:"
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
            Index           =   183
            Left            =   120
            TabIndex        =   98
            Top             =   2640
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Fecha Traslado:"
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
            Index           =   184
            Left            =   120
            TabIndex        =   97
            Top             =   720
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Hora Traslado:"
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
            Index           =   185
            Left            =   120
            TabIndex        =   96
            Top             =   1200
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Destino Traslado:"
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
            Index           =   187
            Left            =   240
            TabIndex        =   95
            Top             =   240
            Width           =   1695
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "hs."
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
            Index           =   188
            Left            =   2760
            TabIndex        =   94
            Top             =   1200
            Width           =   375
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Vehiculo:"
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
            Index           =   189
            Left            =   1080
            TabIndex        =   93
            Top             =   3120
            Width           =   855
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000003&
         BorderStyle     =   0  'None
         Height          =   4815
         Index           =   6
         Left            =   -74880
         TabIndex        =   245
         Top             =   480
         Width           =   15615
         Begin VB.TextBox txtFCParticular 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   12840
            TabIndex        =   410
            Top             =   240
            Width           =   2655
         End
         Begin VB.TextBox txtTrasladoOrigen 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   2040
            TabIndex        =   262
            Tag             =   "Audit"
            Top             =   1440
            Width           =   2000
         End
         Begin VB.TextBox txtTrasladoDestino 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   2040
            TabIndex        =   261
            Tag             =   "Audit"
            Top             =   1920
            Width           =   2000
         End
         Begin VB.TextBox txtTanatopraxia 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   2040
            TabIndex        =   260
            Tag             =   "Audit"
            Top             =   2400
            Width           =   2000
         End
         Begin VB.TextBox txtImpInhumacion 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   2040
            TabIndex        =   259
            Tag             =   "Audit"
            Top             =   2880
            Width           =   2000
         End
         Begin VB.TextBox txtAsentarAfuera 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   2040
            TabIndex        =   258
            Tag             =   "Audit"
            Top             =   3360
            Width           =   2000
         End
         Begin VB.TextBox txtTramitesJud 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   2040
            TabIndex        =   257
            Tag             =   "Audit"
            Top             =   3840
            Width           =   2000
         End
         Begin VB.TextBox txtOtrosDescrip1 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   10080
            TabIndex        =   256
            Top             =   960
            Width           =   5535
         End
         Begin VB.TextBox txtCremacion 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   2040
            TabIndex        =   255
            Tag             =   "Audit"
            Top             =   4320
            Width           =   2000
         End
         Begin VB.TextBox txtOtros1 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   6360
            TabIndex        =   254
            Tag             =   "Audit"
            Top             =   960
            Width           =   2000
         End
         Begin VB.TextBox txtOtros2 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   6360
            TabIndex        =   253
            Tag             =   "Audit"
            Top             =   1440
            Width           =   2000
         End
         Begin VB.TextBox txtOtros3 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   6360
            TabIndex        =   252
            Tag             =   "Audit"
            Top             =   1920
            Width           =   2000
         End
         Begin VB.TextBox txtOtros4 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   6360
            TabIndex        =   251
            Tag             =   "Audit"
            Top             =   2400
            Width           =   2000
         End
         Begin VB.TextBox txtOtros5 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFC0C0&
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   6360
            TabIndex        =   250
            Tag             =   "Audit"
            Top             =   2880
            Width           =   2000
         End
         Begin VB.TextBox txtOtrosDescrip5 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   10080
            TabIndex        =   249
            Top             =   2880
            Width           =   5535
         End
         Begin VB.TextBox txtOtrosDescrip4 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   10080
            TabIndex        =   248
            Top             =   2400
            Width           =   5535
         End
         Begin VB.TextBox txtOtrosDescrip3 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   10080
            TabIndex        =   247
            Top             =   1920
            Width           =   5535
         End
         Begin VB.TextBox txtOtrosDescrip2 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   10080
            TabIndex        =   246
            Top             =   1440
            Width           =   5535
         End
         Begin VB.Frame Frame11 
            BackColor       =   &H80000002&
            BorderStyle     =   0  'None
            Height          =   735
            Left            =   120
            TabIndex        =   263
            Top             =   120
            Width           =   10695
            Begin VB.PictureBox Picture5 
               Appearance      =   0  'Flat
               BackColor       =   &H80000003&
               BorderStyle     =   0  'None
               ForeColor       =   &H80000008&
               Height          =   495
               Left            =   240
               Picture         =   "Form1.frx":DFA1
               ScaleHeight     =   495
               ScaleWidth      =   495
               TabIndex        =   422
               ToolTipText     =   "Guardar"
               Top             =   120
               Width           =   495
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H80000002&
               Caption         =   "$"
               BeginProperty Font 
                  Name            =   "Tahoma"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Index           =   94
               Left            =   10320
               TabIndex        =   270
               Top             =   240
               Width           =   135
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H80000002&
               Caption         =   "TOTAL:"
               BeginProperty Font 
                  Name            =   "Tahoma"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00800000&
               Height          =   375
               Index           =   77
               Left            =   7200
               TabIndex        =   269
               Top             =   240
               Width           =   855
            End
            Begin VB.Label lblTotalServicio 
               Alignment       =   1  'Right Justify
               BackColor       =   &H80000016&
               BeginProperty Font 
                  Name            =   "MS Reference Sans Serif"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00004000&
               Height          =   315
               Left            =   2880
               TabIndex        =   268
               Top             =   180
               Width           =   2055
            End
            Begin VB.Label lblTotalTotal 
               Alignment       =   1  'Right Justify
               BackColor       =   &H80000016&
               BeginProperty Font 
                  Name            =   "MS Reference Sans Serif"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00404000&
               Height          =   315
               Left            =   8160
               TabIndex        =   267
               Top             =   180
               Width           =   2055
            End
            Begin VB.Label lblTotalServicioIVA 
               Alignment       =   1  'Right Justify
               BackColor       =   &H80000016&
               BeginProperty Font 
                  Name            =   "MS Reference Sans Serif"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00004000&
               Height          =   315
               Left            =   5880
               TabIndex        =   266
               Top             =   180
               Width           =   1335
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H80000002&
               Caption         =   "Valor Total Neto:"
               BeginProperty Font 
                  Name            =   "Tahoma"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00800000&
               Height          =   255
               Index           =   190
               Left            =   960
               TabIndex        =   265
               Top             =   240
               Width           =   1695
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H80000002&
               Caption         =   "I.V.A.:"
               BeginProperty Font 
                  Name            =   "Tahoma"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00800000&
               Height          =   375
               Index           =   192
               Left            =   5040
               TabIndex        =   264
               Top             =   240
               Width           =   735
            End
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Devoluciones de dinero no es por aca. Preguntar"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000006&
            Height          =   495
            Left            =   9480
            TabIndex        =   441
            Top             =   4200
            Width           =   2235
         End
         Begin VB.Label lblSumCobNExIVA 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   7800
            TabIndex        =   434
            Top             =   3720
            Width           =   1215
         End
         Begin VB.Label lblSumaCoberturasEx 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   5760
            TabIndex        =   433
            Top             =   4320
            Width           =   1995
         End
         Begin VB.Label lblSumaCoberturasNEx 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   5760
            TabIndex        =   432
            Top             =   3720
            Width           =   1995
         End
         Begin VB.Label lblSumaAtenciones 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   9480
            TabIndex        =   431
            Top             =   3720
            Width           =   2235
         End
         Begin VB.Label Label1 
            BackColor       =   &H80000003&
            Caption         =   "Desc. Coberturas Exe:"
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
            Index           =   93
            Left            =   5760
            TabIndex        =   430
            Top             =   4080
            Width           =   1935
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "$"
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
            Index           =   9
            Left            =   7800
            TabIndex        =   429
            Top             =   4320
            Width           =   135
         End
         Begin VB.Label txtValorServicio 
            BackColor       =   &H80000016&
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   2040
            TabIndex        =   424
            Tag             =   "Audit"
            Top             =   960
            Width           =   2000
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFC0C0&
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
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   12480
            TabIndex        =   418
            Top             =   4320
            Width           =   615
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFC0C0&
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
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   12360
            TabIndex        =   417
            Top             =   3840
            Width           =   735
         End
         Begin VB.Shape Shape5 
            BackColor       =   &H80000003&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H80000006&
            Height          =   1470
            Left            =   12120
            Top             =   3345
            Width           =   3495
         End
         Begin VB.Label lblOtros1IVA 
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   8400
            TabIndex        =   414
            Top             =   960
            Width           =   1215
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "$"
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
            Index           =   85
            Left            =   9720
            TabIndex        =   413
            Top             =   1080
            Width           =   135
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            Caption         =   "Nro. FC Particular:"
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
            Index           =   61
            Left            =   11040
            TabIndex        =   411
            Top             =   360
            Width           =   1695
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Valor Servicio:"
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
            Index           =   62
            Left            =   360
            TabIndex        =   309
            Top             =   1080
            Width           =   1575
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Otros:"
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
            Index           =   63
            Left            =   5520
            TabIndex        =   308
            Top             =   1080
            Width           =   735
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Cremacion:"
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
            Index           =   64
            Left            =   360
            TabIndex        =   307
            Top             =   4440
            Width           =   1575
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Tramites Judiciales:"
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
            Index           =   65
            Left            =   120
            TabIndex        =   306
            Top             =   3960
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Asentar Afuera:"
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
            Index           =   66
            Left            =   360
            TabIndex        =   305
            Top             =   3480
            Width           =   1575
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Impuesto Inhumac.:"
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
            Index           =   67
            Left            =   120
            TabIndex        =   304
            Top             =   3000
            Width           =   1815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Tanatopraxia:"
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
            Index           =   68
            Left            =   360
            TabIndex        =   303
            Top             =   2520
            Width           =   1575
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Traslado Destino:"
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
            Index           =   69
            Left            =   360
            TabIndex        =   302
            Top             =   2040
            Width           =   1575
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Traslado Origen:"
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
            Index           =   70
            Left            =   360
            TabIndex        =   301
            Top             =   1560
            Width           =   1575
         End
         Begin VB.Label Label1 
            BackColor       =   &H80000003&
            Caption         =   "Atencion/Desc. sin IVA:"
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
            Index           =   71
            Left            =   9480
            TabIndex        =   300
            Top             =   3480
            Width           =   2535
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Fc I.M:"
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
            Index           =   72
            Left            =   5520
            TabIndex        =   299
            Top             =   3000
            Width           =   735
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Otros:"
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
            Index           =   73
            Left            =   5640
            TabIndex        =   298
            Top             =   2520
            Width           =   615
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Otros:"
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
            Index           =   74
            Left            =   5640
            TabIndex        =   297
            Top             =   2040
            Width           =   615
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "Otros:"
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
            Index           =   75
            Left            =   5640
            TabIndex        =   296
            Top             =   1560
            Width           =   615
         End
         Begin VB.Label Label1 
            BackColor       =   &H80000003&
            Caption         =   "Desc. Coberturas No Exe:"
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
            Index           =   76
            Left            =   5760
            TabIndex        =   295
            Top             =   3480
            Width           =   2295
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "$"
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
            Index           =   84
            Left            =   5400
            TabIndex        =   294
            Top             =   1080
            Width           =   135
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "$"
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
            Index           =   86
            Left            =   5400
            TabIndex        =   293
            Top             =   4440
            Width           =   135
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "$"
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
            Index           =   87
            Left            =   5400
            TabIndex        =   292
            Top             =   3960
            Width           =   135
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "$"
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
            Index           =   88
            Left            =   5400
            TabIndex        =   291
            Top             =   3480
            Width           =   135
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "$"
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
            Index           =   89
            Left            =   5400
            TabIndex        =   290
            Top             =   3000
            Width           =   135
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "$"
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
            Index           =   90
            Left            =   5400
            TabIndex        =   289
            Top             =   2520
            Width           =   135
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "$"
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
            Index           =   91
            Left            =   5400
            TabIndex        =   288
            Top             =   2040
            Width           =   135
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "$"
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
            Index           =   92
            Left            =   5400
            TabIndex        =   287
            Top             =   1560
            Width           =   135
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "$"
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
            Index           =   97
            Left            =   9000
            TabIndex        =   286
            Top             =   3720
            Width           =   135
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "$"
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
            Index           =   98
            Left            =   11880
            TabIndex        =   285
            Top             =   3840
            Width           =   135
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "$"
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
            Index           =   99
            Left            =   8400
            TabIndex        =   284
            Top             =   3000
            Width           =   135
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "$"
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
            Index           =   100
            Left            =   9720
            TabIndex        =   283
            Top             =   2520
            Width           =   135
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "$"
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
            Index           =   101
            Left            =   9720
            TabIndex        =   282
            Top             =   2040
            Width           =   135
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000003&
            Caption         =   "$"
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
            Index           =   102
            Left            =   9720
            TabIndex        =   281
            Top             =   1560
            Width           =   135
         End
         Begin VB.Label lblValorServicioIVA 
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   4080
            TabIndex        =   280
            Top             =   960
            Width           =   1215
         End
         Begin VB.Label lblTrasladoOrigenIVA 
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   4080
            TabIndex        =   279
            Top             =   1440
            Width           =   1215
         End
         Begin VB.Label lblTrasladoDestinoIVA 
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   4080
            TabIndex        =   278
            Top             =   1920
            Width           =   1215
         End
         Begin VB.Label lblTanatopraxiaIVA 
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   4080
            TabIndex        =   277
            Top             =   2400
            Width           =   1215
         End
         Begin VB.Label lblOtros3IVA 
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   8400
            TabIndex        =   276
            Top             =   1920
            Width           =   1215
         End
         Begin VB.Label lblOtros2IVA 
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   8400
            TabIndex        =   275
            Top             =   1440
            Width           =   1215
         End
         Begin VB.Label lblCremacionIVA 
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   4080
            TabIndex        =   274
            Top             =   4320
            Width           =   1215
         End
         Begin VB.Label lblTramitesJudIVA 
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   4080
            TabIndex        =   273
            Top             =   3840
            Width           =   1215
         End
         Begin VB.Label lblAsentarAfueraIVA 
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   4080
            TabIndex        =   272
            Top             =   3360
            Width           =   1215
         End
         Begin VB.Label lblOtros4IVA 
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Reference Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   375
            Left            =   8400
            TabIndex        =   271
            Top             =   2400
            Width           =   1215
         End
         Begin VB.Shape Shape3 
            BackColor       =   &H00C0E0FF&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H80000010&
            Height          =   735
            Left            =   10800
            Top             =   120
            Width           =   4815
         End
         Begin VB.Shape Shape6 
            BackColor       =   &H80000003&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H80000006&
            Height          =   1470
            Left            =   5640
            Top             =   3340
            Width           =   3615
         End
         Begin VB.Shape Shape7 
            BackColor       =   &H80000003&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H80000006&
            Height          =   1470
            Left            =   9300
            Top             =   3340
            Width           =   2775
         End
      End
      Begin VB.Label btnClaveOK 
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
         Left            =   -59280
         TabIndex        =   420
         Top             =   4680
         Width           =   495
      End
      Begin VB.Shape Shape4 
         BackColor       =   &H80000003&
         BackStyle       =   1  'Opaque
         BorderStyle     =   0  'Transparent
         Height          =   4815
         Left            =   -59280
         Top             =   480
         Width           =   615
      End
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Año:"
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
      Left            =   2040
      TabIndex        =   84
      Top             =   360
      Width           =   435
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Mes:"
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
      Left            =   2040
      TabIndex        =   83
      Top             =   1080
      Width           =   495
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H8000000F&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00008000&
      FillColor       =   &H00008000&
      Height          =   1695
      Left            =   1920
      Top             =   90
      Width           =   1815
   End
   Begin VB.Menu Comisiones 
      Caption         =   "Comisiones"
      Begin VB.Menu Seleccionar 
         Caption         =   "Seleccionar"
         Begin VB.Menu Check 
            Caption         =   "Ver Check"
            Index           =   1
         End
         Begin VB.Menu Check 
            Caption         =   "Seleccion Completa"
            Index           =   2
         End
      End
      Begin VB.Menu Operaciones 
         Caption         =   "Procesar"
      End
   End
   Begin VB.Menu Reportes 
      Caption         =   "Reportes"
      Index           =   0
      Begin VB.Menu Rpt 
         Caption         =   "Cremaciones"
         Index           =   1
      End
      Begin VB.Menu Rpt 
         Caption         =   "Coberturas"
         Index           =   2
      End
      Begin VB.Menu Rpt 
         Caption         =   "Descuentos"
         Index           =   3
      End
   End
   Begin VB.Menu padre 
      Caption         =   "Imprimir"
      Index           =   0
      Begin VB.Menu sel_print 
         Caption         =   "Hoja Colocar"
         Index           =   1
      End
      Begin VB.Menu sel_print 
         Caption         =   "Hoja Velatorio y Sepelio"
         Index           =   2
      End
      Begin VB.Menu sel_print 
         Caption         =   "Conforme"
         Index           =   3
      End
      Begin VB.Menu sel_print 
         Caption         =   "Constancia Defuncion"
         Index           =   4
      End
      Begin VB.Menu sel_print 
         Caption         =   "Detalle Servicio"
         Index           =   5
      End
      Begin VB.Menu sel_print 
         Caption         =   "Autorizacion Retiro"
         Index           =   6
      End
      Begin VB.Menu sel_print 
         Caption         =   "Caratula Cobetura"
         Index           =   7
      End
      Begin VB.Menu sel_print 
         Caption         =   "DJ Servicios Indigentes"
         Index           =   8
      End
   End
   Begin VB.Menu Herramientas 
      Caption         =   "Herramientas"
      Begin VB.Menu CargaMasiva 
         Caption         =   "Carga Masiva"
      End
   End
   Begin VB.Menu Adicionales 
      Caption         =   "Adicionales"
      Begin VB.Menu Coberturas 
         Caption         =   "Coberturas"
      End
      Begin VB.Menu Descuentos 
         Caption         =   "Descuentos"
      End
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)


'Global MyDbPassword  As String


Dim expandido As Boolean
Dim flag_Nuevo As Boolean
'Dim myDay As String
'Dim myMonth As String
'Dim myYear As String
Dim lupa As Boolean
Dim editando As Boolean
Dim NroItem As String
Dim FechaAlta As String
'Dim valor_txt(15) As String
Public rstProc As ADODB.Recordset
Dim strSQL As String

'Dim procesar As Boolean

'Z:\archivos comunes\FUN Documentos
'Z:\archivos comunes\FUN Recibos


Private Sub btnCobros_Click()

    If txtNombreFallecido.Text = "" Then
        MsgBox "Seleccionar un Servicio", vbCritical, "FunUP!"
        Exit Sub
    End If
  
    Form2.Show (1)

End Sub
Private Sub btnCobros_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    SetCursor LoadCursor(0, IDC_HAND)
End Sub

Private Sub cboCobertura_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub


Private Sub cboDestinoFinal_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub



Private Sub cboEstadoCrem_Click()
Dim mensaje As Integer
Dim sqlStr As String
'Dim rs As ADODB.Recordset

If Me.cboEstadoCrem.Text = "Cenizas Entregadas" Then

    mensaje = MsgBox("Confirmar Impresion Entrega Cenizas?", vbQuestion + vbYesNo, "FunUP!")
            Select Case mensaje
            Case vbYes
                Module4.Conn.Execute "DELETE * FROM tblTempImprimir"
                sqlStr = "INSERT INTO tblTempImprimir " & _
                            "SELECT * FROM MiTabla WHERE ((MiTabla.lblItem)='" & lblItem.Caption & "');" 'tblTiritas.lblItemT
                
                Module4.Conn.Execute sqlStr
                'Set rs = Crear_Recordset(Module4.Conn, sqlStr)
                print_docs "Recibo Entrega Cenizas", "tblTempImprimir" ', rutaDocSave
                
               CreateObject("wscript.shell").Popup _
                        "Fin de Impresion!!!", 1, "Mensaje temporal"
                
            Case vbNo: Exit Sub
            End Select
End If
End Sub


Private Sub cboLugarServicio_KeyPress(KeyAscii As Integer)
     KeyAscii = 0
End Sub

'Private Sub cboDestinoFinal_Change()
'    Select Case cboDestinoFinal.Text
'    Case "Nicho", "Bï¿½veda": cboMetalica.Text = "Si"
'    Case Else
'        cboMetalica.Text = "No"
'        cboTipoMetalica = "No"
'    End Select
'End Sub

Private Sub CboMes_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub CboAño_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub CboAño_Click()
    refresh_records
End Sub

Private Sub CboMes_Click()
    refresh_records
End Sub

Sub refresh_records()
 
    Module2.clearText Me
    
    Me.TreeView1.Nodes.Clear
    
    cierre_recordset
    
    FillTreeview
    
End Sub


Private Sub cboMetalica_Click()
Dim ctrol As Control
    cboServicio.Clear
    Set ctrol = Me.Controls("cboServicio")
    If cboMetalica.Text = "Si" Then Module4.carga_combo ctrol, "tblAuxServicioG"
    If cboMetalica.Text = "No" Then Module4.carga_combo ctrol, "tblAuxServicio"
    Set ctrol = Nothing
End Sub

Private Sub cboMetalica_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub



Private Sub cboServicio_Click()
Dim WshShell As Object
    Set WshShell = CreateObject("wscript.shell")
    WshShell.SendKeys vbTab
    Set WshShell = Nothing
End Sub

Private Sub cboServicio_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cboServicio_LostFocus()
Dim rstTemp As ADODB.Recordset
Dim sql As String
Dim resultado As Boolean


If cboServicio.Text = "" Then Exit Sub

If cboMetalica.Text = "" Then
    MsgBox "Seleccionar Servicio S.G 'Si' / 'No'", vbInformation
    Exit Sub
End If

'If procesar Then
    
    Select Case cboMetalica.Text
    Case "No"
        sql = "SELECT * From tblAuxServicio " & _
            "Where((tblAuxServicio.cboServicio) = '" & cboServicio.Text & "');"
    Case "Si"
        sql = "SELECT * From tblAuxServicioG " & _
            "Where((tblAuxServicioG.cboServicio) = '" & cboServicio.Text & "');"
    End Select
    
    Set rstTemp = Module4.Crear_Recordset(Module4.Conn, sql)
    
        With rstTemp
            cboDescAtaud.Caption = !cboDescAtaud
            lblCodAtaud.Caption = !lblCodAtaud
            txtValorServicio.Caption = !txtValorServicio
            lblTamañoAtaud.Caption = !lblTamañoAtaud
            .Close
        End With
        lblValorServicioIVA.Caption = Round(CSng(txtValorServicio.Caption) * 0.21)
    
    Set rstTemp = Nothing
    
    suma_valores
    
'    cboServicio.Enabled = False
'    cboMetalica.Enabled = False
    resultado = compara_tamaño(lblTamañoAtaud.Caption)
    
    If Not resultado Then
        MsgBox "Cuidado: Contextura no definida en el servicio o no coincide con el tamaño de ataud definido", vbInformation + vbOKOnly
    End If
    
'End If
End Sub

Function compara_tamaño(tamaño As String)

    If tamaño = "" Then
        compara_tamaño = False
        Exit Function
    End If
    
    If tamaño = cboContextura.Text Then
        compara_tamaño = True
    ElseIf tamaño = "Semi Extraordinario" And cboContextura.Text = "Semi Grande" Then
        compara_tamaño = True
    ElseIf tamaño = "Extraordinario" And cboContextura.Text = "Extra Grande" Then
        compara_tamaño = True
    ElseIf tamaño = "Super Extraordinario" And cboContextura.Text = "Super Extra Grande" Then
        compara_tamaño = True
    Else
        compara_tamaño = False
    End If
    

End Function



Private Sub cboTipoAtaud_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub





Private Sub Coberturas_Click()
    
    
    If Picture5.Visible = True Then
        MsgBox "Grabar Valores Para Modificar Cobertura", vbInformation
        Exit Sub
    End If
    
    If Me.cboCobertura.Text = "No tiene" Then
        MsgBox "Modificar Estado para Habilitar Coberturas", vbCritical, "Cobertura"
        Exit Sub
    End If
    
    If Me.lblItem.Caption = "" Then
        MsgBox "Seleccionar Nombre Fallecido", vbInformation
        Exit Sub
    End If
    
    
    If rstProc Is Nothing Then
        MsgBox "Seleccionar Nombre Fallecido", vbInformation
        Exit Sub
    End If
    Form3.Show (1)
End Sub

Private Sub Descuentos_Click()
'esto
    If Picture5.Visible = True Then
        MsgBox "Grabar Valores Para Modificar Descuentos", vbInformation
        Exit Sub
    End If
    
    If rstProc Is Nothing Then
        MsgBox "Seleccionar Nombre Fallecido", vbInformation
        Exit Sub
    End If
    If Me.lblItem.Caption = "" Then
        MsgBox "Seleccionar Nombre Fallecido", vbInformation
        Exit Sub
    End If
    Form4.Show (1)
End Sub


Sub Form_Load()

    
    
    Me.MousePointer = vbHourglass
   
'    Me.Height = Screen.Height
'    Me.Width = Screen.Width

    lblEstado.Caption = "No"
    cboMetalica.Text = "No"
    Module4.sel_combo Me
    
    'Picture4.Visible = False
   
    FechaHoy.Caption = Format(Now, "dd-mmm-yyyy h:mm;@")
    
   
'    mes = Format(Month(Now), "00")
    CboAño.Text = Year(Now)
    CboMes.Text = StrConv(MonthName(Month(Now)), vbProperCase) 'MonthName(Month(Now)) 'buscaMes(Now)
    
    
    MonthView1.Value = Format(Now, "dd/mm/yyyy")
    
    
    flag_Nuevo = False
    editando = False
   
    FillTreeview
    
    ctrol_botones False, True, False, lupa, lupa, False
    'Me.Frame1(10).Enabled = True
    Me.cboCorregir.Text = "1"
    'Me.cboCorregir.AddItem ("1")
    Picture5.Visible = False
    
   
    
    Me.MousePointer = vbDefault
   

 
End Sub



Sub FillTreeview()
Dim nParent As Node
Dim nChild As Node
Dim sql As String
Dim mes As String
Dim rsT As ADODB.Recordset
Dim buscaUltDiaMes As String

mes = CStr(Month(DateValue("01 " & CboMes.Text & " " & CboAño.Text)))

buscaUltDiaMes = Left(DateSerial(CboAño.Text, mes + 1, 1) - 1, 2)



sql = "SELECT lblItem, txtNombreFallecido, FechaAlta From MiTabla " & _
    "Where(((MiTabla.FechaAlta) >= #" & mes & "/1/" & CboAño.Text & "#" & _
    "And " & _
    "(MiTabla.FechaAlta) <= #" & mes & "/" & buscaUltDiaMes & "/" & CboAño.Text & "#))"


Set rsT = Module4.Crear_Recordset(Module4.Conn, sql)

If rsT.RecordCount > 0 Then 'apertura_recordset

    With Toolbar1.Buttons
           .Item("imgExpandir").Visible = True
           .Item("imgContraer").Visible = True
    End With
    
    With rsT
        If .RecordCount > 0 Then
            lupa = True
        Else
            lupa = False
        End If
    
    
        .Sort = "FechaAlta"
        .MoveFirst
        '.MoveLast
      On Error Resume Next
    Do
        
        Set nParent = Me.TreeView1.Nodes.Add(, , CStr(Format(.Fields("FechaAlta"), "dd-mm-yy")), CStr(Format(.Fields("FechaAlta"), "dd-mm-yy"))) '"imgBullet"
        Set nChild = Me.TreeView1.Nodes.Add(nParent, tvwChild, .Fields("lblItem"), .Fields("txtNombreFallecido")) '",imgFall" "txtNombreFallecido"
        
        nChild.Tag = "Records"
        Err.Clear
        
    
        If expandido Then
            nParent.Expanded = True
        Else
            nParent.Expanded = False
        End If
        nParent.ForeColor = RGB(51, 51, 51)
        nChild.ForeColor = RGB(0, 0, 128)
        .MoveNext
    Loop Until .EOF
    End With
    
    
    nParent.Sorted = True
    
    Set nParent = Nothing
    Set nChild = Nothing
    
Else
    With Toolbar1.Buttons
    .Item("imgExpandir").Visible = False
    .Item("imgContraer").Visible = False
    End With
    
    MsgBox "No hay Registros para esta busqueda", vbOKOnly + vbInformation, "Atencion!"
        
End If

rsT.Close
Set rsT = Nothing
End Sub



Private Sub lblSaveTable_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    SetCursor LoadCursor(0, IDC_HAND)
End Sub

Private Sub lblSaveTable_Click()
Dim rstPro As ADODB.Recordset
Dim sql As String
Dim fecha_inicio As Date
Dim fecha_fin As Date
Dim procesa As Boolean
Dim fechaHora(3) As String
Dim i As Integer

    lblSaveTable.BackColor = &H80000002 'celeste
    TreeView1.Enabled = True

    'If cboLugarServicio.Text = "No se vela" Then Exit Sub 'ver donde queda
    
    '---------------------------------------------------------------------------
    'todo el impacto de aca para abajo es solo sobre MiTablaTpo
    procesa = True
    Select Case cboLugarServicio
    Case "No se vela"  ', "Formosa 111"
        procesa = False
    End Select
    
    fechaHora(0) = txtFechaHabVelatorio.Text
    fechaHora(1) = txtHoraHabVelatorio.Text
    fechaHora(2) = txtFechaCierreSala.Text
    fechaHora(3) = txtHoraCierreSala.Text
    
    For i = 0 To 3
        If fechaHora(i) = "__:__" Or fechaHora(i) = "__/__/____" Then
            'MsgBox "Falta cargar alguna Fecha/Hora!", vbExclamation
            'Exit Sub
            procesa = False
        End If
    Next i
    
    If procesa Then
        
        fecha_inicio = CDate(fechaHora(0) & " " & fechaHora(1))
        fecha_fin = CDate(fechaHora(2) & " " & fechaHora(3))
        
        'fechaSinHora = DateValue(fecha_inicio)
    
        If fechaHora(2) <> "__/__/____" And fechaHora(0) <> "__/__/____" Then
            If fecha_fin <= fecha_inicio Then
                MsgBox "Las Fechas Ingresadas No Corresponden O Falta cargar alguna Fecha!", vbExclamation
                'Exit Sub
            End If
        End If
    
        If cboCorregir.Text = "" Or cboCorregir.Text > "2" Then
            MsgBox "Ingresar Periodo Correspondiente!", vbExclamation
            'Exit Sub
        End If
        
        'sql = "SELECT ItemPD, Room, StartTime, EndTime FROM MiTablaTpo WHERE MiTablaTpo.Room = '" & cboLugarServicio.Text & "' AND DateValue(MiTablaTpo.StartTime) = #" & Format(fechaSinHora, "mm/dd/yyyy") & "#;"
        If cboCorregir.Text = 1 Then
            cboAzafata1.Text = cboAzafata4.Text
        Else
            cboAzafata2.Text = cboAzafata4.Text
        End If
    
        'cboAzafata4.Text = ""
    
        
        sql = "SELECT ItemPD, Room, StartTime, EndTime FROM MiTablaTpo " & _
                "WHERE MiTablaTpo.Room = '" & cboLugarServicio.Text & "' AND ((#" & _
                Format(fecha_inicio, "mm/dd/yyyy hh:mm") & "# BETWEEN StartTime AND EndTime) OR (#" & _
                Format(fecha_fin, "mm/dd/yyyy hh:mm") & "# BETWEEN StartTime AND EndTime) OR " & _
                "(StartTime BETWEEN #" & Format(fecha_inicio, "mm/dd/yyyy hh:mm") & "# AND #" & Format(fecha_fin, "mm/dd/yyyy hh:mm") & "#) OR " & _
                "(EndTime BETWEEN #" & Format(fecha_inicio, "mm/dd/yyyy hh:mm") & "# AND #" & Format(fecha_fin, "mm/dd/yyyy hh:mm") & "#))"
    
        'Debug.Print sql
     
        Set rstPro = Module4.Crear_Recordset(Module4.Conn, sql)
        
        With rstPro
            If .RecordCount > 0 Then
                If .Fields!ItemPD <> Me.lblItem.Caption Then
                    MsgBox "Hay un conflicto con las fechas o con el Nro de Item!", vbExclamation
                    .Close
                    Set rstPro = Nothing
                    Exit Sub
                End If
            End If
        .Close
        End With
        Set rstPro = Nothing
        
        
        sql = "SELECT * From MiTablaTpo " & _
        "WHERE(MiTablaTpo.ItemPD = '" & Me.lblItem.Caption & "');" 'AND MiTablaTpo.SlotIndex = 1)
        
        Set rstPro = Module4.Crear_Recordset(Module4.Conn, sql)
    
        With rstPro
        'MsgBox .RecordCount
        If .RecordCount = 0 Then
            .AddNew
            .Fields!ItemPD = lblItem.Caption
        ElseIf .RecordCount = 1 And cboCorregir.Text = "2" Then
            .AddNew
            .Fields!ItemPD = lblItem.Caption
        Else
            .MoveFirst
            .Find ("SlotIndex = '" & cboCorregir.Text & "'")
        End If
        
        .Fields!Room = cboLugarServicio.Text
        .Fields!EventName = txtNombreFallecido.Text
        .Fields!slotindex = cboCorregir.Text
        .Fields!StartTime = fecha_inicio
        .Fields!EndTime = fecha_fin
        .Fields!Asistente = cboAzafata4.Text
        .Update
        .Close
        End With
    
    
        Set rstPro = Nothing
        
        'si interviene alguna sala del centro genera el cartel
        Select Case Right(cboLugarServicio.Text, 1)
                Case "A", "B", "C", "D", "E": genera_txt
        End Select
        
    End If
    
oper "Grabar", False, rstProc

End Sub

Sub genera_txt()

Dim rs As ADODB.Recordset
Dim f As Integer
Dim sql As String
Dim nombre As String
Dim salaLetra As String
Dim destino As String
Dim slot As Integer
'Dim rutaBase As String
Dim fecha As String
Dim carteleraOK As Boolean
Dim rutaBat As String
Dim rutaTemp As String
Dim contenido As String
Dim MyRutaFoto As String
Dim recordString As String

    '--- Abrir archivo TXT ---
    f = FreeFile
    
    
    rutaTemp = "C:\temp\datos.txt"
    Open rutaTemp For Output As #f

    '--- Consulta ---
'     sql = "SELECT MiTablaTpo.Room, " & _
'            "MiTablaTpo.EventName, " & _
'            "MiTablaTpo.SlotIndex, " & _
'            "MiTablaTpo.StartTime, " & _
'            "MiTablaTpo.EndTime " & _
'            "FROM MiTablaTpo WHERE MiTablaTpo.EndTime >= #" & Format(Now(), "mm/dd/yyyy hh:nn:ss") & "# " & _
'            "ORDER BY MiTablaTpo.Room, MiTablaTpo.EventName, MiTablaTpo.SlotIndex;"
    
    sql = "SELECT MiTablaTpo.Room, " & _
            "MiTablaTpo.EventName, " & _
            "MiTablaTpo.SlotIndex, " & _
            "MiTablaTpo.StartTime, " & _
            "MiTablaTpo.EndTime, " & _
            "MiTabla.cboUbicacionGral " & _
        "FROM MiTablaTpo INNER JOIN MiTabla ON MiTablaTpo.ItemPD = MiTabla.lblItem " & _
        "WHERE MiTablaTpo.EndTime >= #" & Format(Now(), "mm/dd/yyyy hh:nn:ss") & "# " & _
        "ORDER BY MiTablaTpo.Room, MiTablaTpo.EventName, MiTablaTpo.SlotIndex;"

    
    'Debug.Print sql
    
    Set rs = Module4.Crear_Recordset(Module4.Conn, sql)
    
    'MsgBox rs.RecordCount
'
'    If Not rs.EOF Then
'        rs.MoveFirst
'        Do While Not rs.EOF
'            recordString = ""
'            For Each Field In rs.Fields
'                recordString = recordString & Field.Name & ": " & Field.Value & " | "
'            Next Field
'            Debug.Print recordString
'            rs.MoveNext
'        Loop
'    End If
    
    
    
    If rs.EOF And rs.BOF Then
        rs.Close
        Set rs = Nothing
        Close #f  ' Cerrar archivo antes de salir
        Exit Sub
    End If
    
    'nombrefall = rs!EventName
    
    carteleraOK = False
    
    Do While Not rs.EOF
        
        
        ' Sala B -> B
        salaLetra = Right(rs!Room, 1)
        'guarda el ultimo nombre
        
        nombre = Module4.QuitarAcentos(rs!EventName)
        destino = Module4.QuitarAcentos(rs!cboUbicacionGral)
       
        ' Destino segï¿½n sala (AJUSTï¿½ si cambia)
        Select Case salaLetra
            Case "A", "B", "C", "D", "E"
        
                slot = rs!slotindex
        
                '--- Nombre y Destino (solo una vez por sala) ---
                If slot = 1 Then
                    Print #f, "Nombre" & salaLetra & "=" & nombre
                    Print #f, "Destino" & salaLetra & "=" & destino 'rs!cboUbicacionGral
                    carteleraOK = True
                ElseIf slot = 2 And carteleraOK = False Then
                    Print #f, "Nombre" & salaLetra & "=" & nombre
                    Print #f, "Destino" & salaLetra & "=" & destino 'rs!cboUbicacionGral
                End If
        
                '--- Fecha y Horarios ---
                fecha = Format(rs!StartTime, "ddd dd")
                fecha = Replace(fecha, ".", "")
                fecha = Module4.QuitarAcentos(fecha)
                fecha = UCase(Left(fecha, 1)) & Mid(fecha, 2)
                Print #f, "Fecha" & salaLetra & slot & "=" & fecha
                'Format(valor, "ddd dd", vbSpanish)
                Print #f, "Hi" & salaLetra & slot & "=" & Format(rs!StartTime, "hh:nn")
                Print #f, "Hf" & salaLetra & slot & "=" & Format(rs!EndTime, "hh:nn")
        
                
        End Select
    
        rs.MoveNext
        
         ' Lï¿½nea en blanco entre salas/slots
        If Not rs.EOF Then
            If rs!EventName <> nombre Then
                Print #f, ""
                carteleraOK = False
            End If
        End If
        
        
        
    Loop

    '--- Cierre ---
    rs.Close
    Close #f
    
    
    'cambiar nombre de la foto
    MyRutaFoto = "\\server2\allusers\Fotos_Cartelera\" ' Campana
    'MyRutaFoto = "\\10.66.68.9\allusers\Fotos_Cartelera\" ' Campana
    
    
    nombre = LCase(nombre)
    nombre = Replace(Replace(nombre, " ", "_"), ",", "")
    nombre = nombre & ".png"
    
    
    If Dir(MyRutaFoto & nombre) = "" Then
        If Dir(MyRutaFoto & "nueva.png") <> "" Then
            Name MyRutaFoto & "nueva.png" As MyRutaFoto & nombre
        Else
            FileCopy MyRutaFoto & "no borrar\" & "palomita.png", MyRutaFoto & nombre
        End If
    End If
    

    'MsgBox "Archivo TXT generado correctamente", vbInformation
    
'    rutaBase = App.Path
'    If Right(rutaBase, 1) <> "\" Then rutaBase = rutaBase & "\"
    
    

'    comando = """winscp.com"" /command " & _
'              """option batch abort"" " & _
'              """option confirm off"" " & _
'              """open ftp://u210385038.cocheriatorres.com.ar:SalasCT1234%2A%40151.106.104.104"" " & _
'              """put """ & rutaBase & "datoshgg.txt"" ""/public_html/servicios/"" " & _
'              """exit"""

    contenido = "@echo off" & vbCrLf & _
                """C:\Program Files (x86)\WinSCP\winscp.com"" /command " & _
                """option batch abort"" " & _
                """option confirm off"" " & _
                """open ftp://u210385038.cocheriatorres.com.ar:SalasCT1234*@151.106.104.104"" " & _
                """put C:\temp\datos.txt /public_html/servicios/"" " & _
                """put " & MyRutaFoto & nombre & " /public_html/servicios/fotos/"" " & _
                """exit"""
    
   
    '"""put " & rutaBase & "datoshgg.txt /public_html/servicios/"" " & _
    ' Crear el archivo
    'f = FreeFile
    
    'Debug.Print contenido
    
    rutaBat = "C:\temp\ftp.bat"
    Open rutaBat For Output As #f
        Print #f, contenido
    Close #f
    
    Sleep 2000

    'Shell "cmd.exe /c """ & App.Path & "\ftp.bat""", vbHide
    Shell "cmd.exe /k """ & rutaBat & """", vbHide

'    If carteleraOK Then
        CreateObject("wscript.shell").Popup _
                   "Actualizacion Cartelera OK", 1, "Mensaje Exitoso"
'    End If

    Sleep 1000

    'If Dir(rutaBat) <> "" Then Kill rutaBat
    'If Dir(rutaTemp) <> "" Then Kill rutaTemp
    
End Sub


Sub TreeView1_NodeClick(ByVal Node As MSComctlLib.Node)
'Dim nodTag As String
'Dim item_nro As String
Dim sql As String

If Node.Tag <> "Records" Then Exit Sub

On Error GoTo NodeClickErr

cierre_recordset

sql = "SELECT * From MiTabla " & _
    "Where((MiTabla.lblItem) = '" & Node.Key & "');"


Set rstProc = Module4.Crear_Recordset(Module4.Conn, sql)

oper "nodeClick", False, rstProc  'flag_Nuevo rs,
      
Toolbar1.Buttons.Item("imgEditar").Visible = True
   
Exit Sub
   
NodeClickErr:
    MsgBox "Error al clicklear TreeView"
    MsgBox Err.Description
    
    cierre_recordset

    
End Sub

Private Sub Picture5_Click()
Dim Ctl As Control
Dim i As Integer
'Dim rstTemp As ADODB.Recordset
    'poner acï¿½ registro de cambios anteriores vs. nuevos valores

    Me.MousePointer = vbHourglass

    On Error GoTo GrabarValoresErr

'    Set rstTemp = Module4.Abrir_Recordset("tblAuxControl")
'    i = 0
'    For Each Ctl In Me.Controls
'        'If TypeOf Ctl Is TextBox Then
'            If Ctl.Tag = "Audit" Then
'                'MsgBox Ctl.Name
'                If Ctl <> valor_txt(i) Then
'                    'Debug.Print Ctl & "--" & valor_txt(i)
'
'                     With rstTemp
'                    .AddNew
'                    !FechaCambio = Format(Now, "dd/mm/yyyy hh:mm")
'                    !cboPersCobroT = cboPersCobro.Text
'                    !Item = lblItem.Caption
'                    !txtNombreFallecido = txtNombreFallecido.Text
'                    !txtFechaFallecim = txtFechaFallecim.Text
'                    !Campo = Module2.nombreC(Ctl.Name)
'                    !ValorAnterior = valor_txt(i)
'                    !ValorNuevo = Ctl
'                    .Update
'                    End With
'                End If
'                i = i + 1
'            End If
'        'End If
'    Next
'    Set Ctl = Nothing
'
'    rstTemp.Close
'    Set rstTemp = Nothing
'    Erase valor_txt

    
    
    oper "Grabar", False, rstProc  'Module4.rs, VER SI ESTA EL rstPROc abierto
    
    With Me
    '.Picture4.Visible = False
    .Picture5.Visible = False
    .Frame1(6).Enabled = False
    .Frame1(2).Enabled = False
    .cboServicio.Enabled = False
    .cboMetalica.Enabled = False
    .cboPersCobro.Text = ""
    .txtClave.Text = ""
    .btnClaveOK.Enabled = True
    .CboMes.Enabled = True
    .CboAño.Enabled = True
    End With
    
    With Toolbar1.Buttons
    .Item("imgEditar").Enabled = True
    .Item("imgNuevo").Enabled = True
    .Item("imgExpandir").Enabled = True
    .Item("imgContraer").Enabled = True
    .Item("imgGuardar").Enabled = True
    End With
    TreeView1.Enabled = True
    
    For i = 0 To 10
        If i <> 3 Then
            SSTab1.TabEnabled(i) = True
        End If
    Next
    
    Me.MousePointer = vbDefault
    
Exit Sub
GrabarValoresErr:

MsgBox "Error al Grabar Valores", vbExclamation, "FunUP!"
MsgBox Err.Description
rstProc.Close
'
'rstTemp.Close
Set rstProc = Nothing
'Set rstTemp = Nothing

End Sub

Private Sub Picture5_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    SetCursor LoadCursor(0, IDC_HAND)
End Sub




Private Sub sel_print_Click(Index As Integer)

'Dim rutaDocSave As String
Dim rs1 As ADODB.Recordset
Dim sqlStr As String

Me.MousePointer = vbHourglass
If txtNombreFallecido.Text <> "" Then

'Borra record anterior------------------------
sqlStr = "DELETE * FROM tblTempImprimir"
Set rs1 = Module4.Crear_Recordset(Module4.Conn, sqlStr)
Set rs1 = Nothing
'Module4.Conn.Execute "DELETE * FROM tblTempImprimir"


'Genera nuevo record temporal a imprimir en tabla-----------------
sqlStr = "INSERT INTO tblTempImprimir " & _
        "SELECT * FROM MiTabla WHERE ((MiTabla.lblItem)='" & lblItem.Caption & "');" 'tblTiritas.lblItemT

Set rs1 = Module4.Crear_Recordset(Module4.Conn, sqlStr)
Set rs1 = Nothing
'Module4.Conn.Execute sqlStr

'rutaDocSave = "\\server2\allusers\FUN Documentos\"
'rutaDocSave = "C:\Users\marco\Documents\"
    Select Case Index
    Case 1: print_docs "Planilla de Colocar", "tblTempImprimir" ', rutaDocSave
    Case 2: print_docs "Planilla Velatorio y Sepelio", "tblTempImprimir" ', rutaDocSave
    Case 3: print_docs "Conforme de Servicios - Copy", "tblTempImprimir" ', rutaDocSave
    Case 4: print_docs "Constancia de Defuncion", "tblTempImprimir" ', rutaDocSave
    Case 5: print_docs "Detalle del Servicio Contratado", "tblTempImprimir" ', rutaDocSave
    Case 6: print_docs "Autorizacion de Retiro", "tblTempImprimir" ', rutaDocSave
    'Case 7: print_docs "Caratula Cobertura", "tblTempImprimir", rutaDocSave
    Case 8: print_docs "Declaracion Jurada Indigentes", "tblTempImprimir" ', rutaDocSave
    End Select
CreateObject("wscript.shell").Popup _
            "Fin de Impresion!!!", 1, "Mensaje temporal"
Else
    MsgBox "Seleccionar un Servicio", vbCritical, "FunUP!"
            
End If
Me.MousePointer = vbDefault

'rs1.Close
'Set rs1 = Nothing
End Sub

Sub ctrol_botones(f As Boolean, a As Boolean, b As Boolean, C As Boolean, d As Boolean, e As Boolean)

Dim X As Integer
    For X = 0 To Me.Frame1.Count - 1
        'If X <> 10 Then
            Me.Frame1(X).Enabled = f
        'End If
    Next
    With Toolbar1.Buttons
    .Item("imgNuevo").Visible = a
    .Item("imgEditar").Visible = b
    .Item("imgExpandir").Visible = C
    .Item("imgContraer").Visible = d
    .Item("imgGuardar").Visible = e
    End With
            
End Sub



'revisar flag_nuevo

Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim nd As Node
Dim Rta As Integer
Dim rstNew As ADODB.Recordset
Dim sql As String
Dim objform As Form
Dim tipoCobPreventis As String



    Select Case Button.Key
    
    Case "imgGuardar":
        
        lblSaveTable.Visible = True
        
        If Me.MonthView1.Visible = True Then Me.MonthView1.Visible = False
        
     'agregar condicion de grabar si tiene nombre fallecido, fecha fallecim, etc.
        If Not Ctrl_Datos_Obligatorios Then
            
            If flag_Nuevo = False Then
                                
                'oper "Grabar", False, rstProc 'rs, rstproc
                lblSaveTable_Click
                
                                
                Select Case cboCobertura.Text
                Case Is <> "No tiene", "Pre Necesidad", "": tipoCobPreventis = check_cob_recordset(cboCobertura.Text)
                
                End Select
                
                'Crea la carpeta de Preventis
                If cboCobertura.Text = "Preventis" Then
                
                
                     Module4.CrearCarpetaPreventis Me.txtNombreFallecido.Text, _
                                    Me.txtFechaFallecim.Text, _
                                    tipoCobPreventis
                End If
                
                Toolbar1.Buttons.Item("imgEditar").Enabled = True
            
            'MsgBox Rs.Fields(1) & "-" & Rs.Fields(3)
            
            Else
                cierre_recordset
'                Set rstNew = New ADODB.Recordset
'                rstNew.Open "MiTabla", Module4.Conn, adOpenKeyset, adLockOptimistic, adCmdTable  'rstProc abre tabla
                Set rstNew = Module4.Abrir_Recordset("MiTabla")
                rstNew.AddNew
                oper "Grabar", True, rstNew 'cambiar nombre recordset
                rstNew.Close
                Set rstNew = Nothing
                
                
                Set rstNew = Module4.Abrir_Recordset("tblAuxWeekMiTabla")
                With rstNew
                .AddNew
                .Fields!lblItem = NroItem
                .Fields!txtFechaFallecim = CDate(txtFechaFallecim.Text)
                .Fields!FechaAlta = CDate(FechaAlta)
                .Fields!Week = Module2.Week(CDate(FechaAlta)) & Year(FechaAlta)
                .Fields!Hora = FormatDateTime(Now, vbShortTime)
                '.Fields!Aï¿½o = Year(FechaAlta)
                .Update
                .Close
                End With
                Set rstNew = Nothing
                
                'Crea la carpeta con el nuevo fallecido para guardar documentacion digital
                Module4.CrearCarpetaDefuncion Me.txtNombreFallecido.Text, Me.txtFechaFallecim.Text
                
                With Me.TreeView1
                 .Nodes.Clear
                ' expandido = True
                
                'ver que hacemos de acï¿½ en mas
                
                 FillTreeview
                 .Sorted = True
                End With
                
                cboServicio.Enabled = False
                cboMetalica.Enabled = False
                
               
'                sql = "SELECT * From MiTabla " & _
'                    "Where((MiTabla.lblItem) = '" & Me.lblItem.Caption & "');"
'
'                Set rstProc = Module4.Crear_Recordset(Module4.Conn, sql)
'                rstProc.Close
'                Set rstProc = Nothing
                
                                   
                
            End If
            Toolbar1.Buttons.Item("imgNuevo").Enabled = True
            flag_Nuevo = False
            TreeView1.Enabled = True
            ctrol_botones False, True, True, True, True, False
            
            editando = False
            btnClaveOK.Enabled = Not editando
            
        End If

    Case "imgNuevo":
        
        'borrar info completa de Form1
        ctrol_botones True, True, False, False, False, True
        Toolbar1.Buttons.Item("imgNuevo").Enabled = False
        
        'carga de datos en cajas etc. Sin codificaciï¿½n
        
        Module2.clearText Me
        
        'llenar con ceros valores
        Module2.llenar_ceros
        
        With Me
        .TreeView1.Nodes.Clear
        .TreeView1.Enabled = False
        End With
        
        cboServicio.Enabled = True
        cboMetalica.Enabled = True
        
        editando = True
        flag_Nuevo = True
        btnClaveOK.Enabled = Not editando
        'registrar info en recordset aprentando "Grabar"
        
    
    Case "imgEditar"
        
        If SSTab1.Tab = 3 Then
            MsgBox "Si Desea Editar Valores Ingresar Usuario y Password en esta Solapa", vbInformation, "FunUP!"
            Exit Sub
        End If
        
        lblSaveTable.Visible = False
        
        If Not rstProc Is Nothing Then
        
            ctrol_botones True, False, True, False, False, True
            
            'No Habilita valores si ya fue generado el Conforme----------
            
            
            
            'If Me.lblTotalTotal.Caption <> "0" Then
                Me.Frame1(6).Enabled = False
                Me.cboServicio.Enabled = False
                Me.cboMetalica.Enabled = False
            'End If
            
            Toolbar1.Buttons.Item("imgEditar").Enabled = False
            Me.TreeView1.Enabled = False
            
            editando = True
            flag_Nuevo = False
            btnClaveOK.Enabled = Not editando
        Else
            MsgBox "Seleccionar Nombre a modificar", vbInformation
        End If
        
        
        
    Case "imgExpandir"
        expandido = True
        TreeView1.Nodes.Clear
        FillTreeview
    
    Case "imgContraer"
        'Module2.oper Rs, "clearText", False original
        Module2.clearText Me
        
        With Toolbar1.Buttons
        .Item("imgEditar").Visible = False
        .Item("imgGuardar").Visible = False
        End With
        
        expandido = False
        TreeView1.Nodes.Clear
        FillTreeview
    
    Case "imgCerrar"
    
        If Me.MonthView1.Visible = True Then Me.MonthView1.Visible = False
        If editando Then
            Rta = MsgBox("Los Datos No Se Guardaran. Desea Continuar?", vbExclamation + vbOKCancel)
            
            If Rta = vbOK Then
                
                If flag_Nuevo Then
                    If Not rstNew Is Nothing Then
                        rstNew.CancelUpdate
                        rstNew.Close
                        Set rstNew = Nothing
                    End If
                    Toolbar1.Buttons.Item("imgNuevo").Enabled = True
                    refresh_records
                    flag_Nuevo = False
                Else
                    rstProc.CancelUpdate
                    Toolbar1.Buttons.Item("imgEditar").Enabled = True
                End If
                TreeView1.Enabled = True
                ctrol_botones False, True, True, True, True, False
                
            End If
            editando = False
        Else
            
            cierre_recordset
            
            Module4.cierre_conexion
                        
            
            For Each objform In Forms
                 If Not objform Is Nothing Then
                     Unload objform
                     Set objform = Nothing
                 End If
            Next objform
            
            Unload Me
        
        End If
        
    
        
    End Select
End Sub

Sub oper(tipo As String, nuevo_reg As Boolean, rstB As ADODB.Recordset)  'rs1 As ADODB.Recordset,

Dim i As Integer
Dim val_txt As Control
Dim valor As Integer
Dim valorBD As Boolean
Dim valorRef As String
Dim sql As String


    
If Not rstB Is Nothing Then
    For i = 1 To rstB.Fields.Count - 1
            'If new_reg Then Rs1.AddNew
        With rstB.Fields(i)
        
    '    If i = 175 Then
    '        MsgBox i
    '    End If
        
    
        Select Case i
        
        Case 1
            If nuevo_reg Then
                
                NroItem = "2-" & Format(Module2.numID("datos.txt"), "00000")
                .Value = NroItem
                Form1.lblItem.Caption = NroItem
                
            End If
            'MsgBox .Fields(i).Name
            If tipo = "nodeClick" Then Form1.lblItem.Caption = .Value
        Case 4
            
            If nuevo_reg Then
                FechaAlta = Format(Now, "dd-mm-yy")
                .Value = FechaAlta
                
                
                
                
    '            If Now > CSng(Rs1.Fields(3).Value) + 5 Then
    '
    '            Else
    '                .Value = CStr(Format(Rs1.Fields(3).Value, "dd-mm-yy"))
    '            End If
            End If
            
        Case 49
            If nuevo_reg Then .Value = False
        
        Case Is >= 192 '205
        
            Select Case tipo
            Case "nodeClick"
                Select Case .Value
                Case True: valor = 1
                Case False: valor = 0
                End Select
                Form1.Check1(i - 192).Value = valor
            
            Case "Grabar"
                Select Case Form1.Check1(i - 192).Value
                Case 1: valorBD = True
                Case 0: valorBD = False
                End Select
                
                If .Value <> valorBD Then
                    .Value = valorBD
                End If
                
            End Select
        
        Case Else
            
            Set val_txt = Form1.Controls(.Name)
            'Debug.Print .Name
            Select Case tipo
            Case "nodeClick"
                
                If .Value <> "" Then
                
                    Frame1(10).Enabled = True
                    
                    Select Case Left(val_txt.Name, 6) 'valorRef
                    Case "txtDni"
                        If Len(.Value) = 9 Then val_txt = "0" & .Value
                        If Len(.Value) = 10 Then val_txt = .Value
    
                    Case "txtFec"
                        val_txt.Mask = ""
                        val_txt.Text = .Value
    
                    Case "txtHor"
                        val_txt.Mask = ""
                        val_txt.Text = .Value
    
                    Case Else
                        val_txt = .Value
                    End Select
    
                Else
                    
                    Select Case Left(val_txt.Name, 6)
                    Case "txtDni"
                        val_txt.Mask = ""
                        val_txt.Text = ""
                        val_txt.Mask = ">a9.999.999"
    
                    Case "txtFec"
                        val_txt.Mask = ""
                        val_txt.Text = ""
                        val_txt.Mask = "##/##/####"
    
                    Case "txtHor"
                        val_txt.Mask = ""
                        val_txt.Text = ""
                        val_txt.Mask = "##:##"
    
                    Case Else
                         val_txt = ""
                    End Select
                    
                End If
                
                If .Name = "lblEstado" Then Form1.levanta_estado Form1.lblEstado.Caption  '12 x c.Row
                
            Case "Grabar"
        
                    Select Case val_txt
                    Case "", "__/__/____", "__.___.___", "__:__": .Value = Null
                    Case Else: .Value = val_txt
                    End Select
                 
            End Select
            
        End Select
        
        If tipo = "Grabar" Then
            'Debug.Print i, .Name, .Value
            rstB.Update
            'rs1.Requery
        End If
        
        'Debug.Print i, .Name, .Value
        End With
        Set val_txt = Nothing
    
    Next i
    

    If tipo = "Grabar" Then
        CreateObject("wscript.shell").Popup _
                "Informacion Guardada", 1, "Mensaje Exitoso"

        ' Crear carpeta de Preventis si corresponde
       
    End If

Else
    MsgBox "No se encontro recordset", vbCritical

End If

    
'Set rs1 = Nothing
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
        ctrol.Mask = ""
        ctrol.Text = ""
        Select Case Left(name_Ctrol, 6)
        Case "txtFec": ctrol.Mask = "##/##/####": Me.MonthView1.Visible = False
        Case "txtHor": ctrol.Mask = "##:##"
        End Select
    End If
Set ctrol = Nothing
End Sub


Sub validar_fecha(name_Ctrol As String, Cancel As Boolean)
Dim ctrol As MaskEdBox
Set ctrol = Me.Controls(name_Ctrol)

If ctrol.Text = "__/__/____" Then Exit Sub


If Not IsDate(ctrol.FormattedText) Or InStr(1, ctrol.Text, "_") > 0 Then
    MsgBox " La Fecha no es valida ", vbCritical, " Error al ingresar la Fecha "
    If Me.MonthView1.Visible = True Then Me.MonthView1.Visible = False
    ctrol.Mask = ""
    ctrol.Text = ""
    ctrol.Mask = "##/##/####"
    Cancel = True
End If
    

Set ctrol = Nothing
End Sub

Sub validar_hora(name_Ctrol As String, Cancel As Boolean)
Dim ctrol As MaskEdBox
Set ctrol = Me.Controls(name_Ctrol)

If ctrol.Text = "__:__" Then Exit Sub

If Not IsDate(ctrol.FormattedText) Or InStr(1, ctrol.Text, "_") > 0 Then
    MsgBox " La Hora no es valida ", vbCritical, " Error al ingresar la Hora "
    ctrol.Mask = ""
    ctrol.Text = ""
    ctrol.Mask = "##:##"
    Cancel = True
End If

Set ctrol = Nothing
End Sub


Private Sub txtClave_Change()
    btnClaveOK.Enabled = True
    txtClave.PasswordChar = "*"
End Sub

Private Sub Check2_Click()
    txtClave.PasswordChar = IIf(Check2, "", "*")
End Sub
'------desde acï¿½ validaciones campos factura

'Private Sub txtFCNumeroCob_LostFocus()
'    If txtReintegro.Text = "" Or txtRealFacCob.Text = "" Then
'    MsgBox "Por favor completar: a quiï¿½n se facturï¿½ y el monto facturado"
'    End If
'End Sub

Private Sub txtFechaNacimFall_KeyDown(KeyCode As Integer, Shift As Integer)
    mascara KeyCode, Me.txtFechaNacimFall.Name
End Sub
Private Sub txtFechaNacimFall_Validate(Cancel As Boolean)
    validar_fecha Me.txtFechaNacimFall.Name, Cancel
End Sub

'Private Sub txtFechaNacimFall_GotFocus()
'    If txtFechaNacimFall = "" Then Me.txtFechaNacimFall.Mask = "__/__/____"
'End Sub

Private Sub txtFecha_nacim_tit_KeyDown(KeyCode As Integer, Shift As Integer)
    mascara KeyCode, Me.txtFecha_nacim_tit.Name
End Sub
Private Sub txtFecha_nacim_tit_Validate(Cancel As Boolean)
    validar_fecha Me.txtFecha_nacim_tit.Name, Cancel
End Sub
'Private Sub txtFecha_nacim_tit_GotFocus()
'    If Me.txtFecha_nacim_tit = "" Then Me.txtFecha_nacim_tit.Mask = "__/__/____"
'End Sub


'Private Sub txtFechaDocComp_GotFocus()
'    With Me.MonthView1
'    .Visible = True
'    .Left = 8640
'    .Top = 6600
'    fecha = True
'    End With
'    ingreso_fecha Me.txtFechaDocComp.Name
'End Sub
'Private Sub txtFechaDocComp_KeyPress(KeyAscii As Integer)
'    KeyAscii = 0
'End Sub

'Private Sub txtFechaDocComp_KeyDown(KeyCode As Integer, Shift As Integer)
'    mascara KeyCode, Me.txtFechaDocComp.Name
'End Sub
'Private Sub txtFechaDocComp_Validate(Cancel As Boolean)
'    validar_fecha Me.txtFechaDocComp.Name, Cancel
'End Sub

Private Sub txtFechaFliaAvisada_GotFocus()
    With Me.MonthView1
    .Visible = True
    .Left = 13200
    .Top = 6120
    End With
    'ingreso_fecha Me.txtFechaFliaAvisada.Name
    Module2.Wmaskname "Fecha.txt", Me.txtFechaFliaAvisada.Name
End Sub
'Private Sub txtFechaFliaAvisada_KeyPress(KeyAscii As Integer)
'    KeyAscii = 0
'End Sub
Private Sub txtFechaFliaAvisada_KeyDown(KeyCode As Integer, Shift As Integer)
    mascara KeyCode, Me.txtFechaFliaAvisada.Name
End Sub
Private Sub txtFechaFliaAvisada_Validate(Cancel As Boolean)
    validar_fecha Me.txtFechaFliaAvisada.Name, Cancel
End Sub

Private Sub txtFechaCierreSala_GotFocus()
     With Me.MonthView1
    .Visible = True
    .Left = 7200
    .Top = 7560
    End With
    'ingreso_fecha Me.txtFechaCierreSala.Name
    Module2.Wmaskname "Fecha.txt", Me.txtFechaCierreSala.Name
End Sub
'Private Sub txtFechaCierreSala_KeyPress(KeyAscii As Integer)
'    KeyAscii = 0
'End Sub
Private Sub txtFechaCierreSala_KeyDown(KeyCode As Integer, Shift As Integer)
    mascara KeyCode, Me.txtFechaCierreSala.Name
End Sub
Private Sub txtFechaCierreSala_Validate(Cancel As Boolean)
    validar_fecha Me.txtFechaCierreSala.Name, Cancel
    lblSaveTable.BackColor = &HFF&
    TreeView1.Enabled = False
End Sub

Private Sub txtFechaCremacion_GotFocus()
    With Me.MonthView1
    .Visible = True
    .Left = 7680
    .Top = 6000
    End With
    'ingreso_fecha Me.txtFechaCremacion.Name
    Module2.Wmaskname "Fecha.txt", Me.txtFechaCremacion.Name
End Sub
'Private Sub txtFechaCremacion_KeyPress(KeyAscii As Integer)
'    KeyAscii = 0
'End Sub
Private Sub txtFechaCremacion_KeyDown(KeyCode As Integer, Shift As Integer)
    mascara KeyCode, Me.txtFechaCremacion.Name
End Sub
Private Sub txtFechaCremacion_Validate(Cancel As Boolean)
    validar_fecha Me.txtFechaCremacion.Name, Cancel
End Sub

Private Sub txtFechaEntrega_GotFocus()
    With Me.MonthView1
    .Visible = True
    .Left = 16560
    .Top = 7200
    End With
    'ingreso_fecha Me.txtFechaEntrega.Name
    Module2.Wmaskname "Fecha.txt", Me.txtFechaEntrega.Name
End Sub
'Private Sub txtFechaEntrega_KeyPress(KeyAscii As Integer)
'    KeyAscii = 0
'End Sub
Private Sub txtFechaEntrega_KeyDown(KeyCode As Integer, Shift As Integer)
     mascara KeyCode, Me.txtFechaEntrega.Name
End Sub
Private Sub txtFechaEntrega_Validate(Cancel As Boolean)
    validar_fecha Me.txtFechaEntrega.Name, Cancel
End Sub

Private Sub txtFechaFallecim_GotFocus()
    With Me.MonthView1
    .Visible = True  '1
    .Left = 7440
    .Top = 3360
    End With
    Module2.Wmaskname "Fecha.txt", txtFechaFallecim.Name
    'ingreso_fecha Me.txtFechaFallecim.Name
End Sub
'Private Sub txtFechaFallecim_KeyPress(KeyAscii As Integer)
'    KeyAscii = 0
'End Sub
Private Sub txtFechaFallecim_KeyDown(KeyCode As Integer, Shift As Integer)
    mascara KeyCode, Me.txtFechaFallecim.Name
End Sub
Private Sub txtFechaFallecim_Validate(Cancel As Boolean)
    validar_fecha Me.txtFechaFallecim.Name, Cancel
End Sub

Private Sub txtFechaHabVelatorio_GotFocus()
    With Me.MonthView1
    .Visible = True
    .Left = 7200
    .Top = 5760
    End With
'    ingreso_fecha Me.txtFechaHabVelatorio.Name
    Module2.Wmaskname "Fecha.txt", Me.txtFechaHabVelatorio.Name
End Sub
'Private Sub txtFechaHabVelatorio_KeyPress(KeyAscii As Integer)
'    KeyAscii = 0
'End Sub
Private Sub txtFechaHabVelatorio_KeyDown(KeyCode As Integer, Shift As Integer)
     mascara KeyCode, Me.txtFechaHabVelatorio.Name
End Sub
Private Sub txtFechaHabVelatorio_Validate(Cancel As Boolean)
    validar_fecha Me.txtFechaHabVelatorio.Name, Cancel
    lblSaveTable.BackColor = &HFF&
    TreeView1.Enabled = False
End Sub

'Private Sub txtFechaEnvioDoc_GotFocus()
'    With Me.MonthView1
'    .Visible = True
'    .Left = 8640
'    .Top = 6600
'    fecha = True
'    End With
'    ingreso_fecha Me.txtFechaEnvioDoc.Name
'End Sub
'Private Sub txtFechaEnvioDoc_KeyPress(KeyAscii As Integer)
'    KeyAscii = 0
'End Sub
'Private Sub txtFechaEnvioDoc_KeyDown(KeyCode As Integer, Shift As Integer)
'    mascara KeyCode, Me.txtFechaEnvioDoc.Name
'End Sub
'Private Sub txtFechaEnvioDoc_Validate(Cancel As Boolean)
'    validar_fecha Me.txtFechaEnvioDoc.Name, Cancel
'End Sub

'Private Sub txtFechaCobro_GotFocus()
'    With Me.MonthView1
'    .Visible = True
'    .Left = 8640
'    .Top = 7560
'    fecha = True
'    End With
'    ingreso_fecha Me.txtFechaCobro.Name
'End Sub
'Private Sub txtFechaCobro_KeyPress(KeyAscii As Integer)
'    KeyAscii = 0
'End Sub
'Private Sub txtFechaCobro_KeyDown(KeyCode As Integer, Shift As Integer)
'    mascara KeyCode, Me.txtFechaCobro.Name
'End Sub
'Private Sub txtFechaCobro_Validate(Cancel As Boolean)
'    validar_fecha Me.txtFechaCobro.Name, Cancel
'End Sub

Private Sub txtFechaRecCD_GotFocus()
    With Me.MonthView1
    .Visible = True
    .Left = 15480
    .Top = 7560
    End With
    Module2.Wmaskname "Fecha.txt", Me.txtFechaRecCD.Name
    'ingreso_fecha Me.txtFechaRecCD.Name
End Sub
'Private Sub txtFechaRecCD_KeyPress(KeyAscii As Integer)
'    KeyAscii = 0
'End Sub
Private Sub txtFechaRecCD_KeyDown(KeyCode As Integer, Shift As Integer)
    mascara KeyCode, Me.txtFechaRecCD.Name
End Sub
Private Sub txtFechaRecCD_Validate(Cancel As Boolean)
    validar_fecha Me.txtFechaRecCD.Name, Cancel
End Sub

Private Sub txtFechaSepelio_GotFocus()
     With Me.MonthView1
    .Visible = True
    .Left = 7800
    .Top = 5640
    End With
    'ingreso_fecha Me.txtFechaSepelio.Name
    Module2.Wmaskname "Fecha.txt", Me.txtFechaSepelio.Name
End Sub
'Private Sub txtFechaSepelio_KeyPress(KeyAscii As Integer)
'    KeyAscii = 0
'End Sub
Private Sub txtFechaSepelio_KeyDown(KeyCode As Integer, Shift As Integer)
    mascara KeyCode, Me.txtFechaSepelio.Name
End Sub
Private Sub txtFechaSepelio_Validate(Cancel As Boolean)
    validar_fecha Me.txtFechaSepelio.Name, Cancel
End Sub

Private Sub txtFechaTraslado_GotFocus()
     With Me.MonthView1
    .Visible = True
    .Left = 7800
    .Top = 5640
    End With
    'ingreso_fecha Me.txtFechaTraslado.Name
    Module2.Wmaskname "Fecha.txt", Me.txtFechaTraslado.Name
End Sub
'Private Sub txtFechaTraslado_KeyPress(KeyAscii As Integer)
'    KeyAscii = 0
'End Sub
Private Sub txtFechaTraslado_KeyDown(KeyCode As Integer, Shift As Integer)
    mascara KeyCode, Me.txtFechaTraslado.Name
End Sub
Private Sub txtFechaTraslado_Validate(Cancel As Boolean)
    validar_fecha Me.txtFechaTraslado.Name, Cancel
End Sub


'Horas---------------------------------------------------------------
Private Sub txtHoraCierreSala_GotFocus()
    If txtHoraCierreSala.Text <> "" Then txtHoraCierreSala.Mask = "##:##"
End Sub
Private Sub txtHoraCierreSala_Validate(Cancel As Boolean)
    validar_hora Me.txtHoraCierreSala.Name, Cancel
    lblSaveTable.BackColor = &HFF&
    TreeView1.Enabled = False
End Sub
Private Sub txtHoraCierreSala_KeyDown(KeyCode As Integer, Shift As Integer)
    mascara KeyCode, Me.txtHoraCierreSala.Name
End Sub

Private Sub txtHoraCremacion_GotFocus()
    If txtHoraCremacion.Text <> "" Then txtHoraCremacion.Mask = "##:##"
End Sub
Private Sub txtHoraCremacion_Validate(Cancel As Boolean)
    validar_hora Me.txtHoraCremacion.Name, Cancel
End Sub
Private Sub txtHoraCremacion_KeyDown(KeyCode As Integer, Shift As Integer)
    mascara KeyCode, Me.txtHoraCremacion.Name
End Sub

Private Sub txtHoraHabVelatorio_GotFocus()
    If txtHoraHabVelatorio.Text <> "" Then txtHoraHabVelatorio.Mask = "##:##"
End Sub
Private Sub txtHoraHabVelatorio_Validate(Cancel As Boolean)
    validar_hora Me.txtHoraHabVelatorio.Name, Cancel
    lblSaveTable.BackColor = &HFF&
    TreeView1.Enabled = False
End Sub
Private Sub txtHoraHabVelatorio_KeyDown(KeyCode As Integer, Shift As Integer)
    mascara KeyCode, Me.txtHoraHabVelatorio.Name
End Sub

Private Sub txtHoraSalidaRecorrido_GotFocus()
    If txtHoraSalidaRecorrido.Text <> "" Then txtHoraSalidaRecorrido.Mask = "##:##"
End Sub
Private Sub txtHoraSalidaRecorrido_Validate(Cancel As Boolean)
    validar_hora Me.txtHoraSalidaRecorrido.Name, Cancel
End Sub
Private Sub txtHoraSalidaRecorrido_KeyDown(KeyCode As Integer, Shift As Integer)
    mascara KeyCode, Me.txtHoraSalidaRecorrido.Name
End Sub

Private Sub txtHoraSepelio_GotFocus()
    If txtHoraSepelio.Text <> "" Then txtHoraSepelio.Mask = "##:##"
End Sub
Private Sub txtHoraSepelio_Validate(Cancel As Boolean)
    validar_hora Me.txtHoraSepelio.Name, Cancel
End Sub
Private Sub txtHoraSepelio_KeyDown(KeyCode As Integer, Shift As Integer)
    mascara KeyCode, Me.txtHoraSepelio.Name
End Sub

Private Sub txtHoraTraslado_GotFocus()
    If txtHoraTraslado.Text <> "" Then txtHoraTraslado.Mask = "##:##"
End Sub
Private Sub txtHoraTraslado_Validate(Cancel As Boolean)
    validar_hora Me.txtHoraTraslado.Name, Cancel
End Sub
Private Sub txtHoraTraslado_KeyDown(KeyCode As Integer, Shift As Integer)
    mascara KeyCode, Me.txtHoraTraslado.Name
End Sub






Private Sub txtNombreFallecido_DblClick()
Dim apellido As String
Dim nombre_fall As String
Dim nombre_completo As String

    apellido = InputBox("Ingrese APELLIDO ", "FALLECIDO", txtNombreFallecido)
    nombre_fall = InputBox("Ingrese NOMBRE", "FALLECIDO", txtNombreFallecido)
    
    nombre_completo = UCase(apellido) & ", " & nombre_fall
    
    Me.txtNombreFallecido.Text = nombre_completo

End Sub
Private Sub txtNombreFallecido_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub


Private Sub txtMontoCobrado_KeyPress(KeyAscii As Integer)
    If Not Module3.controlNros(KeyAscii) Then KeyAscii = 0
End Sub

Private Sub txtRealFacCob_KeyPress(KeyAscii As Integer)
    If Not Module3.controlNros(KeyAscii) Then KeyAscii = 0
End Sub

Private Sub txtTitular_DblClick()
Dim apellido As String
Dim nombre_fall As String
Dim nombre_completo As String

    apellido = InputBox("Ingrese APELLIDO ", "FALLECIDO", txtTitular)
    nombre_fall = InputBox("Ingrese NOMBRE", "FALLECIDO", txtTitular)
    
    nombre_completo = UCase(apellido) & ", " & nombre_fall
    
    txtTitular = nombre_completo

End Sub
Private Sub txtTitular_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

'SUMA VALORES----------------------------------------------------------------------

'Private Sub txtValorServicio_LostFocus()
'    If txtValorServicio.Text = "" Then txtValorServicio.Text = 0
'    lblValorServicioIVA.Caption = Round(CSng(txtValorServicio.Text) * 0.21)
'    suma_valores
'End Sub

'Private Sub lblSumaAtenciones_Change()
'If lblSumaAtenciones.Caption = "" Then lblSumaAtenciones.Caption = 0
'    suma_valores
'End Sub
'Private Sub lblSumaCoberturasNEx_Change()
'If lblSumaAtenciones.Caption = "" Then lblSumaAtenciones.Caption = 0
'If lblSumaCoberturasEx.Caption = "" Then lblSumaCoberturasEx.Caption = 0
'If lblSumaCoberturasNEx.Caption = "" Then lblSumaCoberturasNEx.Caption = 0
'
'lblSumCobNExIVA.Caption = Round(CSng(lblSumaCoberturasNEx.Caption) * 0.21)
'suma_valores
'
'End Sub
'Private Sub lblSumaCoberturasEx_Change()
'If lblSumaCoberturasEx.Caption = "" Then lblSumaCoberturasEx.Caption = 0
'    suma_valores
'End Sub


Private Sub txtTrasladoOrigen_LostFocus()
    If txtTrasladoOrigen.Text = "" Then txtTrasladoOrigen.Text = 0
    lblTrasladoOrigenIVA.Caption = Round(CSng(txtTrasladoOrigen.Text) * 0.21)
    suma_valores
End Sub
Private Sub txtTrasladoDestino_LostFocus()
    If txtTrasladoDestino.Text = "" Then txtTrasladoDestino.Text = 0
    lblTrasladoDestinoIVA.Caption = Round(CSng(txtTrasladoDestino.Text) * 0.21)
    suma_valores
End Sub
Private Sub txtAsentarAfuera_LostFocus()
    If txtAsentarAfuera.Text = "" Then txtAsentarAfuera.Text = 0
    lblAsentarAfueraIVA.Caption = Round(CSng(txtAsentarAfuera.Text) * 0.21)
    suma_valores
End Sub
Private Sub txtCremacion_LostFocus()
    If txtCremacion.Text = "" Then txtCremacion.Text = 0
    lblCremacionIVA.Caption = Round(CSng(txtCremacion.Text) * 0.21)
    suma_valores
End Sub
'Private Sub txtSumaAtenciones_LostFocus()
'    If txtSumaAtenciones.Text = "" Then txtSumaAtenciones.Text = 0
'    'lblDctoCoberturaIVA.Caption = Round(CSng(txtSumaAtenciones.Text) * 0.21)
'    suma_valores
'End Sub
'Private Sub txtSumaCoberturas_LostFocus()
'    If txtSumaCoberturas.Text = "" Then txtSumaCoberturas.Text = 0
'    'lblDctoPreventisIVA.Caption = Round(CSng(txtSumaCoberturas.Text) * 0.21)
'    suma_valores
'End Sub
Private Sub txtImpInhumacion_LostFocus()
    If txtImpInhumacion.Text = "" Then txtImpInhumacion.Text = 0
    suma_valores
End Sub
Private Sub txtOtros1_LostFocus()
    If txtOtros1.Text = "" Then txtOtros1.Text = 0
    lblTotalServicioIVA.Caption = Round(CSng(txtOtros1.Text) * 0.21)
    suma_valores
End Sub
Private Sub txtOtros2_LostFocus()
    If txtOtros2.Text = "" Then txtOtros2.Text = 0
    lblOtros2IVA.Caption = Round(CSng(txtOtros2.Text) * 0.21)
    suma_valores
End Sub
Private Sub txtOtros3_LostFocus()
    If txtOtros3.Text = "" Then txtOtros3.Text = 0
    lblOtros3IVA.Caption = Round(CSng(txtOtros3.Text) * 0.21)
    suma_valores
End Sub
Private Sub txtOtros4_LostFocus()
    If txtOtros4.Text = "" Then txtOtros4.Text = 0
    lblOtros4IVA.Caption = Round(CSng(txtOtros4.Text) * 0.21)
    suma_valores
End Sub
Private Sub txtOtros5_LostFocus()
    If txtOtros5.Text = "" Then txtOtros5.Text = 0
    'lblOtros5IVA.Caption = Round(CSng(txtOtros5.Text) * 0.21)
    suma_valores
End Sub
Private Sub txtTanatopraxia_LostFocus()
    If txtTanatopraxia.Text = "" Then txtTanatopraxia.Text = 0
    lblTanatopraxiaIVA.Caption = Round(CSng(txtTanatopraxia.Text) * 0.21)
    suma_valores
End Sub
Private Sub txtTramitesJud_LostFocus()
    If txtTramitesJud.Text = "" Then txtTramitesJud.Text = 0
    lblTramitesJudIVA.Caption = Round(CSng(txtTramitesJud.Text) * 0.21)
    suma_valores
End Sub
'-----------------------------------------------------------------------------
'Private Sub txtValorServicio_KeyDown(KeyCode As Integer, Shift As Integer)
'If KeyCode = 13 Then
'    If txtValorServicio.Text = "" Then txtValorServicio = 0
'    lblValorServicioIVA.Caption = Round(CSng(txtValorServicio.Text) * 0.21)
'    suma_valores
'End If
'End Sub
Private Sub txtTrasladoOrigen_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    If txtTrasladoOrigen.Text = "" Then txtTrasladoOrigen.Text = 0
    lblTrasladoOrigenIVA.Caption = Round(CSng(txtTrasladoOrigen.Text) * 0.21)
    suma_valores
End If
End Sub
'Private Sub txtSumaCoberturas_KeyDown(KeyCode As Integer, Shift As Integer)
'If KeyCode = 13 Then
'    If txtSumaCoberturas.Text = "" Then txtSumaCoberturas.Text = 0
'    'lblDctoPreventisIVA.Caption = Round(CSng(txtSumaCoberturas.Text) * 0.21)
'    suma_valores
'End If
'End Sub
Private Sub txtCremacion_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    If txtCremacion.Text = "" Then txtCremacion.Text = 0
    lblCremacionIVA.Caption = Round(CSng(txtCremacion.Text) * 0.21)
    suma_valores
End If
End Sub
Private Sub txtImpInhumacion_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    If txtImpInhumacion.Text = "" Then txtImpInhumacion.Text = 0
    suma_valores
End If
End Sub
Private Sub txtOtros1_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    If txtOtros1.Text = "" Then txtOtros1.Text = 0
    lblOtros1IVA.Caption = Round(CSng(txtOtros1.Text) * 0.21)
    suma_valores
End If
End Sub
Private Sub txtOtros2_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    If txtOtros2.Text = "" Then txtOtros2.Text = 0
    lblOtros2IVA.Caption = Round(CSng(txtOtros2.Text) * 0.21)
    suma_valores
End If
End Sub
Private Sub txtOtros3_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    If txtOtros3.Text = "" Then txtOtros3.Text = 0
    lblOtros3IVA.Caption = Round(CSng(txtOtros3.Text) * 0.21)
    suma_valores
End If
End Sub
Private Sub txtOtros4_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    If txtOtros4.Text = "" Then txtOtros4.Text = 0
    lblOtros4IVA.Caption = Round(CSng(txtOtros4.Text) * 0.21)
    suma_valores
End If
End Sub
Private Sub txtOtros5_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    If txtOtros5.Text = "" Then txtOtros5.Text = 0
    'lblTotalServicioIVA.Caption = Round(CSng(txtOtros1.Text) * 0.21)
    suma_valores
End If
End Sub
Private Sub txtTanatopraxia_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    If txtTanatopraxia.Text = "" Then txtTanatopraxia.Text = 0
    lblTanatopraxiaIVA.Caption = Round(CSng(txtTanatopraxia.Text) * 0.21)
    suma_valores
End If
End Sub
Private Sub txtTramitesJud_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    If txtTramitesJud.Text = "" Then txtTramitesJud.Text = 0
    lblTramitesJudIVA.Caption = Round(CSng(txtTramitesJud.Text) * 0.21)
    suma_valores
End If
End Sub
Private Sub txtTrasladoDestino_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    If txtTrasladoDestino.Text = "" Then txtTrasladoDestino.Text = 0
    lblTrasladoDestinoIVA.Caption = Round(CSng(txtTrasladoDestino.Text) * 0.21)
    suma_valores
End If
End Sub
Private Sub txtAsentarAfuera_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    If txtAsentarAfuera.Text = "" Then txtAsentarAfuera.Text = 0
    lblAsentarAfueraIVA.Caption = Round(CSng(txtAsentarAfuera.Text) * 0.21)
    suma_valores
End If
End Sub
'Private Sub txtSumaAtenciones_KeyDown(KeyCode As Integer, Shift As Integer)
'If KeyCode = 13 Then
'    If txtSumaAtenciones.Text = "" Then txtSumaAtenciones.Text = 0
'    'lblDctoCoberturaIVA.Caption = Round(CSng(txtSumaAtenciones.Text) * 0.21)
'    suma_valores
'End If
'End Sub




Sub suma_valores()

'On Error GoTo InvalidTypes:
    
    lblTotalServicio.Caption = Round(CSng(txtValorServicio.Caption) + _
                            CSng(txtTrasladoOrigen.Text) + _
                            CSng(txtTrasladoDestino.Text) + _
                            CSng(txtTanatopraxia.Text) + _
                            CSng(txtAsentarAfuera.Text) + _
                            CSng(txtTramitesJud.Text) + _
                            CSng(txtCremacion.Text) + _
                            CSng(txtOtros1.Text) + _
                            CSng(txtOtros2.Text) + _
                            CSng(txtOtros3.Text) + _
                            CSng(txtOtros4.Text)) - _
                            CSng(lblSumaCoberturasNEx.Caption) - _
                            CSng(lblSumaCoberturasEx.Caption) - _
                            CSng(lblSumaAtenciones.Caption)
                            
'CSng(lblSumaCoberturasEx.Caption)

    'lblTotalServicio.Caption = Format(lblTotalServicio.Caption, "#,##0")
    
    
    If txtOtros5.Text <> 0 Then
        lblTotalServicioIVA.Caption = Round(CSng(txtOtros5.Text) * 0.173553719)
    Else
        lblTotalServicioIVA.Caption = Round(CSng(lblTotalServicio.Caption) * 0.21)
    End If
    
    lblTotalServicio.Caption = Round(CSng(lblTotalServicio.Caption) + _
                                CSng(txtImpInhumacion.Text)) '- CSng(lblSumaCoberturasEx.Caption)
        
        
        
    lblTotalTotal.Caption = Round(CSng(lblTotalServicio.Caption) + _
                                CSng(lblTotalServicioIVA.Caption))
                                
    If Val(lblTotalTotal.Caption) < 0 Then
        MsgBox "El Valor Resultante es negativo!", vbExclamation, "FunUP"
    End If
    
    lblLetras.Caption = Module3.NumLetrasPais(lblTotalTotal.Caption, "")
    
'CSng(txtOtros1.Text) + _
'InvalidTypes:
'txtTotalServicio.Value = "ERROR"
End Sub
'Private Sub txtValorServicio_KeyPress(KeyAscii As Integer)
'    If Not controlNros(KeyAscii) Then KeyAscii = 0
'End Sub


Private Sub txtTrasladoOrigen_KeyPress(KeyAscii As Integer)
    If Not Module3.controlNros(KeyAscii) Then KeyAscii = 0
End Sub
Private Sub txtTrasladoDestino_KeyPress(KeyAscii As Integer)
    If Not Module3.controlNros(KeyAscii) Then KeyAscii = 0
End Sub
Private Sub txtTanatopraxia_KeyPress(KeyAscii As Integer)
   If Not Module3.controlNros(KeyAscii) Then KeyAscii = 0
End Sub
Private Sub txtImpInhumacion_KeyPress(KeyAscii As Integer)
    If Not Module3.controlNros(KeyAscii) Then KeyAscii = 0
End Sub
Private Sub txtAsentarAfuera_KeyPress(KeyAscii As Integer)
    If Not Module3.controlNros(KeyAscii) Then KeyAscii = 0
End Sub
Private Sub txtTramitesJud_KeyPress(KeyAscii As Integer)
    If Not Module3.controlNros(KeyAscii) Then KeyAscii = 0
End Sub
Private Sub txtCremacion_KeyPress(KeyAscii As Integer)
    If Not Module3.controlNros(KeyAscii) Then KeyAscii = 0
End Sub
Private Sub txtOtros1_KeyPress(KeyAscii As Integer)
    If Not Module3.controlNros(KeyAscii) Then KeyAscii = 0
End Sub
Private Sub txtOtros2_KeyPress(KeyAscii As Integer)
    If Not Module3.controlNros(KeyAscii) Then KeyAscii = 0
End Sub
Private Sub txtOtros3_KeyPress(KeyAscii As Integer)
    If Not Module3.controlNros(KeyAscii) Then KeyAscii = 0
End Sub
Private Sub txtOtros4_KeyPress(KeyAscii As Integer)
   If Not Module3.controlNros(KeyAscii) Then KeyAscii = 0
End Sub
Private Sub txtOtros5_KeyPress(KeyAscii As Integer)
    If Not Module3.controlNros(KeyAscii) Then KeyAscii = 0
End Sub
Private Sub txtSumaCoberturas_KeyPress(KeyAscii As Integer)
    If Not Module3.controlNros(KeyAscii) Then KeyAscii = 0
End Sub
Private Sub txtSumaAtenciones_KeyPress(KeyAscii As Integer)
    If Not Module3.controlNros(KeyAscii) Then KeyAscii = 0
End Sub


'Private Sub txtCobro_LostFocus()
'    'porcentaje
'End Sub


'Sub porcentaje()
'Dim perc As Single
'    Me.Label2.BackColor = &H8000000F
'    Me.Label2.Caption = ""
'    If CSng(lblTotalTotal.Caption) > 0 And txtCobro.Text <> "" Then
'        perc = CSng(txtCobro.Text) / CSng(lblTotalTotal.Caption)
'        If Str(perc) <> "" Then
'            Select Case perc
'            Case Is >= 0.5: Me.Label2.BackColor = &H8000&
'            Case Is < 0.5: Me.Label2.BackColor = &HFF&
'            'Case Else: Label245.BackColor = &H8000000B
'            End Select
'            Me.Label2.Caption = Format(perc, "Percent")
'        End If
'    End If
'End Sub


Sub levanta_estado(valor As String)
    With btnEstado
    If valor = "si" Then
        .BackColor = &HFF&
        .Caption = "ESTADO: CON PROBLEMAS"
    Else
        .BackColor = &H8000000F
        .Caption = "ESTADO: NORMAL"
    End If
    End With
End Sub

Sub btnEstado_Click()

    With btnEstado
    If lblEstado.Caption = "no" Then
        lblEstado.Caption = "si"
        .BackColor = RGB(255, 0, 0) '&HFF&
        .Caption = "ESTADO: CON PROBLEMAS"
    Else
        lblEstado.Caption = "no"
        .BackColor = &H8000000F
        .Caption = "ESTADO: NORMAL"
    End If
    End With
End Sub



'Function apertura_recordset() As Boolean
''    Set rs = New ADODB.Recordset
''    rs.Open strSQL, cn, adOpenStatic, adLockOptimistic
'
'    If rstA Is Nothing Then
'        'Set Abrir_Recordset = Nothing
'        MsgBox "No hay Recordset Abierto", vbInformation, "FunUP!"
'        Exit Function
'    End If
'
'    If rstA.EOF = False Then
'       'Debug.Print Rs.Fields(3).Value
'       If rstA.RecordCount > 0 Then
'           apertura_recorset = True
'       End If
'    Else
'        MsgBox "No hay Registros para esta bï¿½squeda", vbOKOnly + vbInformation, "Atenciï¿½n!"
'        'apertura_recorset = False
'    End If
'
'
'End Function



Sub cierre_recordset()
    
    If Not rstProc Is Nothing Then
      If rstProc.State = adStateOpen Then rstProc.Close
    End If
    Set rstProc = Nothing
End Sub



'Private Sub Form_Unload(Cancel As Integer)
'Dim objform As Form
'
'   cierre_recordset
'
'   If Not Module4.Conn Is Nothing Then
'      If Module4.Conn.State = adStateOpen Then Module4.Conn.Close
'   End If
'   Set Module4.Conn = Nothing
'
'
'   For Each objform In Forms
'        If Not objform Is Nothing Then
'            Unload objform
'            Set objform = Nothing
'        End If
'   Next objform

'End Sub

Private Sub Check_Click(Index As Integer)
Dim i As Integer
Dim a As Integer
Dim nd As Node



Select Case Index

Case 1
    With Me.TreeView1
        If .CheckBoxes = True Then
            .CheckBoxes = False
        Else
            .CheckBoxes = True
        End If
    End With
Case 2
    For Each nd In Me.TreeView1.Nodes
        i = nd.Children
        If i <> 0 Then
            Set nd = nd.Child
            For a = 1 To i
                If nd.Checked = True Then
                    nd.Checked = False
                Else
                    nd.Checked = True
                End If
                Set nd = nd.Next
            Next
        End If
    Next
End Select

Set nd = Nothing

End Sub


Sub Operaciones_Click()
Dim i As Integer
Dim a As Integer
Dim nd As Node
Dim sql As String
Dim X As Integer
Dim xlApp As Excel.Application
Dim xlWbk As Workbook
Dim xlShtCampos As Worksheet
Dim xlRng As Excel.Range
Dim myRuta As String
Dim valor As Variant
'Dim total_servicio As Single
'Dim Cobertura As Single
'Dim sumaCobertura As Single
'Dim sumaSinIva As Single
Dim fecha_week As Date
Dim rstP As ADODB.Recordset
'Dim Q As Integer
Dim nroitm As String
'On Error GoTo ChangasErr
Dim connTemp As ADODB.Connection

Me.MousePointer = vbHourglass


If Not ProgressBar1 Is Nothing Then
    ProgressBar1.Max = Me.TreeView1.Nodes.Count
    If Not ProgressBar1.Visible Then ProgressBar1.Visible = True
End If

'myRuta = "C:\Users\marco\Documents\Proyecto CT\Conexion - Torres\"
myRuta = "\\server2\allusers\claudia\claudia\Nueva Changas\"

Set xlApp = New Excel.Application
Set xlWbk = xlApp.Workbooks.Open(myRuta & "Changas 2017.xlsx")
xlApp.DisplayAlerts = False
Set xlShtCampos = xlWbk.Sheets("Campos")
xlShtCampos.Unprotect "1237"
Set xlRng = xlShtCampos.Range("D3:D35")

'Q = 0
'sumaSinIva = 0
'sumaCobertura = 0

For Each nd In Me.TreeView1.Nodes
    i = nd.Children
    'MsgBox nd.Text & " - " & nd.Children
    If i > 0 Then
        Set nd = nd.Child
        'MsgBox nd.Text
        
        For a = 1 To i
            If nd.Checked = True Then
            
                sql = "SELECT * From MiTabla " & _
                    "Where((MiTabla.lblItem) = '" & nd.Key & "');"
                Set rstP = Module4.Crear_Recordset(Module4.Conn, sql)
'                total_servicio = rstP.Fields!lblTotalServicio
'                sumaSinIva = sumaSinIva + total_servicio
                
'                nroitm = rstP.Fields!lblItem
                
                For X = 3 To 35
                    valor = rstP.Fields(xlShtCampos.Cells(X, 3).Text).Value
                    'Debug.Print xlShtCampos.Cells(X, 3), valor
                    If valor <> "" Then
                        xlShtCampos.Cells(X, 4) = valor
                    End If
                Next
                'MsgBox rstP.Fields!txtNombreFallecido
                rstP.Close
                Set rstP = Nothing
                
'                sql = "SELECT * From tblAuxCob_Det " & _
'                    "WHERE((tblAuxCob_Det.txtItemServicio) = '" & nd.Key & "');"
'                Set rstP = Module4.Crear_Recordset(Module4.Conn, sql)
'
'                Cobertura = 0
'                If rstP.RecordCount > 0 Then
'                    'If Left(rstP.Fields!cboCobNombre.Value, 4) <> "Muni" Then
'                    Cobertura = rstP.Fields!txtValor
'                    'End If
'                    sumaCobertura = sumaCobertura + Cobertura
'                End If
                
'                rstP.Close
'                Set rstP = Nothing
             
'                If Cobertura <> 0 Then
'                    Debug.Print nroitm, total_servicio, Cobertura
'                Else
'                    Debug.Print nroitm, total_servicio
'                End If
                
                'Q = Q + 1
'                ref = nd.Key
'                'If Len(ref) > 8 Then
'                    With Module4.rs
'                    .MoveFirst
'                    .Find ("lblItem = " & "'" & ref & "'")
'                    End With
                    Module1.CompletarLibro
                    xlRng.ClearContents

                    If Not ProgressBar1 Is Nothing Then
                     ' -- Aumentamos en 1 la propiedad value
                       ProgressBar1.Value = ProgressBar1.Value + 1
                    End If
                'End If
            End If
            Set nd = nd.Next
        Next
    End If
   
Next

Set connTemp = Module4.Abre_Conexion("MiBaseCostos.accdb")

sql = "SELECT * From tblAuxCantidades" 'cambiar a tblAuxDates

'Debug.Print sumaSinIva, sumaCobertura
fecha_week = Format(Now, "dd/mm/yyyy")
Set rstP = Module4.Crear_Recordset(connTemp, sql)
With rstP
    .AddNew
    .Fields(1) = fecha_week
    '.Fields(2) = Q
    .Fields(2) = Module2.Week(fecha_week) & Year(fecha_week) 'sumaSinIva + sumaCobertura
    .Update
    .Close
End With
Set rstP = Nothing
connTemp.Close
Set connTemp = Nothing
'Debug.Print fecha_week, Module2.Week(fecha_week) & Year(fecha_week)

If Not ProgressBar1 Is Nothing Then
   ProgressBar1.Value = 0
   ProgressBar1.Visible = False
End If

     CreateObject("wscript.shell").Popup _
            "Registrado!!!", 1, "Mensaje temporal"

xlShtCampos.Protect "1237"

Set nd = Nothing


Set xlRng = Nothing
Set xlShtCampos = Nothing


xlWbk.SaveAs myRuta & "Changas 2017_" & Format(Now, "dd_mm_yyyy_hhmmss") & ".xlsx"
xlWbk.Close
Set xlWbk = Nothing

xlApp.DisplayAlerts = True
xlApp.Quit
Set xlApp = Nothing

Me.MousePointer = vbDefault


Exit Sub
'ChangasErr:
'
'MsgBox Err.Description
'rstP.Close
'Set rstP = Nothing
'
'Set xlRng = Nothing
'Set xlShtCampos = Nothing
'xlWbk.Close
'Set xlWbk = Nothing
'xlApp.DisplayAlerts = True
'
'xlApp.Quit
'Set xlApp = Nothing
'Me.MousePointer = vbDefault

End Sub
Function Ctrl_Datos_Obligatorios() As Boolean

With Form1
    If .txtNombreFallecido.Text = "" Or _
        .txtFechaFallecim.Text = "__/__/____" Or _
        .cboTipoOperacion.Text = "" Or _
        .cboCobertura.Text = "" Or _
        .txtTitular.Text = "" Or _
        .txtDniTitular.Text = "__.___.___" Or _
        .txtFecha_nacim_tit.Text = "__/__/____" Or _
        .txtDomicilioTitular.Text = "" Or _
        .txtTelFijoTitular.Text = "" Or _
        .txtTelCelTitular.Text = "" Then
        MsgBox "Falta Ingresar alguno de estos Datos:" & Chr(13) & _
            "- Tipo de Operacion" & Chr(13) & _
            "- Nombre Fallecido" & Chr(13) & _
            "- Fecha Fallecimiento" & Chr(13) & _
            "- Nombre del Titular" & Chr(13) & _
            "- DNI del Titular" & Chr(13) & _
            "- Telefono Fijo del Titular" & Chr(13) & _
            "- Telefono Celular del Titular" & Chr(13) & _
            "- Domicilio del Titular" & Chr(13) & _
            "- Fecha de Nacimiento del Titular", vbInformation + vbOKOnly
        Ctrl_Datos_Obligatorios = True
    End If
End With

End Function


Private Sub btnClaveOK_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    SetCursor LoadCursor(0, IDC_HAND)
End Sub
Private Sub btnClaveOK_Click()
Dim rsTemp As ADODB.Recordset
Dim i As Integer
Dim ctrol As Control
Dim serv_actual As String

    
    'Module4.Abre_Conexion
    If Me.cboPersCobro.Text = "" Then Exit Sub
    If Me.txtClave.Text = "" Then Exit Sub
    
    
'    strSQL = "SELECT MiTabla.lblItem FROM MiTabla WHERE (((MiTabla.lblItem)='" & Me.lblItem.Caption & "'));" 'nuevo
'
'    Set rsTemp = Module4.Crear_Recordset(Module4.Conn, strSQL)
'
'    If rsTemp.EOF = True Then
'
'        rsTemp.Close
'        Set rsTemp = Nothing
'        MsgBox "Por favor Guardar Servicio antes abrir Valores", vbCritical, "FunUP!"
'        Exit Sub
'    End If
    
    
    If Me.lblItem.Caption <> "" Then
    
        
'        For i = 0 To 15
'            valor_txt(i) = ""
'        Next
'        valor_txt(0) = cboServicio.Text
'        valor_txt(1) = txtValorServicio.Caption
'        valor_txt(2) = txtTrasladoOrigen.Text
'        valor_txt(3) = txtTrasladoDestino.Text
'        valor_txt(4) = txtTanatopraxia.Text
'        valor_txt(5) = txtImpInhumacion.Text
'        valor_txt(6) = txtAsentarAfuera.Text
'        valor_txt(7) = txtTramitesJud.Text
'        valor_txt(8) = txtCremacion.Text
'        valor_txt(9) = txtOtros1.Text
'        valor_txt(10) = txtOtros2.Text
'        valor_txt(11) = txtOtros3.Text
'        valor_txt(12) = txtOtros4.Text
'        valor_txt(13) = txtOtros5.Text
'        valor_txt(14) = lblSumaAtenciones.Caption
'        valor_txt(15) = lblSumaCoberturasNEx.Caption
        
    
        Set rsTemp = Module4.Abrir_Recordset("tblAuxAtendio")
        
        
         With rsTemp
            .MoveFirst
            .Find "Atendio='" & Trim(cboPersCobro.Text) & "'"
            If .EOF Then
                MsgBox "No Existe Usuario", vbCritical, "FunUP"
                Exit Sub
            Else
                If !Clave = txtClave.Text Then
                    MsgBox "Habilitado Modo Edicion Valores", vbInformation, "FunUP!"
                    Frame1(6).Enabled = True
                    Frame1(2).Enabled = True
                    cboServicio.Enabled = True
                    cboMetalica.Enabled = True
                    'Picture4.Visible = True
                    Picture5.Visible = True
                    btnClaveOK.Enabled = False
                    CboMes.Enabled = False
                    CboAño.Enabled = False
                    For i = 0 To 10
                        If i <> 3 Then
                            SSTab1.TabEnabled(i) = False
                        End If
                    Next
                    
                    serv_actual = cboServicio.Text
                    cboServicio.Clear
                    Set ctrol = Me.Controls("cboServicio")
                        If cboMetalica.Text = "Si" Then Module4.carga_combo ctrol, "tblAuxServicioG"
                        If cboMetalica.Text = "No" Then Module4.carga_combo ctrol, "tblAuxServicio"
                    Set ctrol = Nothing
                    cboServicio.Text = serv_actual
                Else
                    MsgBox "Clave Incorrecta", vbCritical, "FunUP!"
                    Exit Sub
                End If
            
            End If
          End With
                       
        rsTemp.Close
        Set rsTemp = Nothing
        
        
        
        With Toolbar1.Buttons
        .Item("imgEditar").Enabled = False
        
        .Item("imgNuevo").Enabled = False
        .Item("imgExpandir").Enabled = False
        .Item("imgContraer").Enabled = False
        .Item("imgGuardar").Enabled = False
        End With
        TreeView1.Enabled = False
        'Module4.Conn.Close
    Else
        MsgBox "No se ha Creado el ITEM Todavia", vbCritical, "FunUP!"
    End If
    
'Set Module4.Conn = Nothing
  

End Sub



Private Sub CargaMasiva_Click()
MsgBox "Proceso no activado", vbInformation + vbOKOnly
'Dim dbPath As String
'Dim max_row As Integer
'Dim max_col As Integer
'Dim row As Integer
'Dim col As Integer
'Dim statement As String
'Dim new_value As String
'Dim i As Integer
'
'Dim conn As ADODB.Connection
'
'Set xlApp = New excel.Application
'
'With CommonDialog1
'    .Filter = "Apps (*.xls)|*.xls|All files (*.*)|*.*"
'    .DefaultExt = "xls"
'    .DialogTitle = "Select File"
'    .ShowOpen
'    MsgBox .FileName
'    Set xlWbk = xlApp.Workbooks.Open(.FileName) 'App.Path & "\Changas 2017.xls"
'
'    xlApp.DisplayAlerts = False
'    xlApp.Workbooks.Open (.FileName) 'App.Path & "\Changas 2017.xls"
'End With
'Set xlShtBase = xlApp.Sheets("Base")
'
'
'dbPath = App.Path & "\Database3.accdb"
'
'
'max_row = xlShtBase.UsedRange.Rows.Count
'max_col = xlShtBase.UsedRange.Columns.Count
'
'Set conn = New ADODB.Connection
'conn.ConnectionString = _
'    "Provider=Microsoft.ACE.OLEDB.12.0;" & _
'    "Data Source=" & dbPath & ";" & _
'    "Persist Security Info=False"
'conn.Open
'
' For row = 2 To max_row
'
'    statement = "INSERT INTO Tabla1 VALUES ("
'    i = 1
'    For col = 1 To max_col
'        If col > 1 Then statement = statement & ","
'        new_value = Trim$(xlShtBase.Cells(row, _
'            col).Value)
'
'        Select Case new_value
'        Case "VERDADERO": statement = statement & True
'        Case "FALSO": statement = statement & False
'        Case Else: statement = statement & "'" & new_value & "'"
'        End Select
'        i = i + 1
'    Next col
'    statement = statement & ")"
'    'MsgBox i
'    'Debug.Print statement
'    ' Execute the INSERT statement.
'    'conn.Execute statement, , adCmdText
'Next row
'
'conn.Close
'Set conn = Nothing
'
'' Comment the Close and Quit lines to keep
'' Excel running so you can see it.
'
'' Close the workbook saving changes.
'xlApp.ActiveWorkbook.Close True
'xlApp.Quit
'
'Set xlShtBase = Nothing
'Set xlApp = Nothing
'
'
End Sub
Private Sub Rpt_Click(Index As Integer)

Select Case Index

Case 1: Module3.Reportes "Cremaciones.xlsm", "Crematorio" 'Escobar

Case 2: Module3.Reportes "Coberturas.xlsm", "Seguimiento" 'Escobar

Case 3: Module3.Reportes "Descuentos.xlsm", "Descuentos" 'Escobar



End Select

CreateObject("wscript.shell").Popup _
            "Reporte Exitoso!!!", 1, "Mensaje temporal"
refresh_records
End Sub


Function check_cob_recordset(nombreCob As String)
Dim rsT As ADODB.Recordset

    strSQL = "SELECT * FROM tblAuxCob_Det WHERE (((tblAuxCob_Det.txtItemServicio)='" & Me.lblItem.Caption & "'));" 'nuevo
    
'    Set rsT = New ADODB.Recordset
'
'    rsT.Open strSQL, Module4.Conn, adOpenKeyset, adLockOptimistic, adCmdText 'nuevo

    Set rsT = Module4.Crear_Recordset(Module4.Conn, strSQL)
    
    If rsT.EOF = True Then
        rsT.AddNew
        rsT!txtItemServicio = Me.lblItem.Caption
        
        If Left(nombreCob, 4) = "Muni" Then
            rsT!cboCobNombre = nombreCob
        Else
            rsT!cboCobNombre = "Definir Nombre Cobertura"
        End If
        
        rsT!txtValor = 0
        rsT!lblCondicion = "No Exento"
        rsT!txtMontoCobrado = 0
        rsT!txtRealFacCob = 0
        rsT.Update
    End If
    
    check_cob_recordset = rsT!cboCobNombre
    
    rsT.Close
    Set rsT = Nothing
        
    
End Function
'-------------------------------------------------------------
'-------------------------------------------------------------

