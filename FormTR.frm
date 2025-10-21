VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.OCX"
Begin VB.Form FormTR 
   BackColor       =   &H00FFFFFF&
   Caption         =   "FUN! Tiritas"
   ClientHeight    =   7350
   ClientLeft      =   225
   ClientTop       =   780
   ClientWidth     =   16695
   ForeColor       =   &H80000011&
   LinkTopic       =   "Form1"
   ScaleHeight     =   7350
   ScaleWidth      =   16695
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame6 
      BackColor       =   &H00FFFFFF&
      Height          =   855
      Left            =   8640
      TabIndex        =   42
      Top             =   3000
      Width           =   7815
      Begin VB.Label lblPorc 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H000000FF&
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
         ForeColor       =   &H80000005&
         Height          =   375
         Left            =   6360
         TabIndex        =   47
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label lblSaldo 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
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
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   4320
         TabIndex        =   46
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Deuda:"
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
         Left            =   3600
         TabIndex        =   45
         Top             =   360
         Width           =   615
      End
      Begin VB.Label lblTotalContrato 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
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
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   1560
         TabIndex        =   44
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Total Contrato:"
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
         TabIndex        =   43
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.PictureBox Anular 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   720
      Picture         =   "FormTR.frx":0000
      ScaleHeight     =   495
      ScaleWidth      =   495
      TabIndex        =   40
      ToolTipText     =   "Anular Sobre"
      Top             =   3120
      Width           =   495
   End
   Begin VB.PictureBox Editar 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   120
      Picture         =   "FormTR.frx":08CA
      ScaleHeight     =   495
      ScaleWidth      =   495
      TabIndex        =   39
      ToolTipText     =   "Arreglar Datos"
      Top             =   3120
      Width           =   495
   End
   Begin MSComCtl2.MonthView MonthView2 
      Height          =   2310
      Left            =   1200
      TabIndex        =   34
      Top             =   3000
      Width           =   2640
      _ExtentX        =   4657
      _ExtentY        =   4075
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   16777215
      Appearance      =   0
      StartOfWeek     =   126943234
      CurrentDate     =   44154
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Height          =   855
      Left            =   4920
      TabIndex        =   31
      Top             =   3000
      Width           =   3615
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
         Left            =   120
         TabIndex        =   33
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label lblTotalCobrado 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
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
         Left            =   1560
         TabIndex        =   32
         Top             =   240
         Width           =   1935
      End
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00FF8080&
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   120
      TabIndex        =   10
      Top             =   2280
      Width           =   4695
      Begin VB.Label lblFechaFinal 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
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
         Left            =   2640
         TabIndex        =   15
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label lblFechaInicio 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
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
         Left            =   720
         TabIndex        =   14
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label16 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
         Caption         =   "Inicio:"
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
         Left            =   0
         TabIndex        =   13
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label18 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
         Caption         =   "Fin:"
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
         Left            =   2160
         TabIndex        =   12
         Top             =   240
         Width           =   375
      End
      Begin VB.Label lblGenerar 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
         Caption         =   "þ"
         BeginProperty Font 
            Name            =   "Wingdings"
            Size            =   24
            Charset         =   2
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   495
         Left            =   4080
         TabIndex        =   11
         Top             =   45
         Width           =   495
      End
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
      TabIndex        =   4
      Top             =   240
      Width           =   4695
      Begin VB.ComboBox cboPersCobroT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   1560
         TabIndex        =   7
         Top             =   240
         Width           =   2535
      End
      Begin VB.TextBox txtClaveT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   1560
         TabIndex        =   6
         Top             =   720
         Width           =   2535
      End
      Begin VB.CheckBox Check1 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF8080&
         Caption         =   "Check1"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   600
         TabIndex        =   5
         Top             =   840
         Width           =   255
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
         Left            =   4080
         TabIndex        =   38
         Top             =   720
         Width           =   495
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
         Left            =   600
         TabIndex        =   9
         Top             =   360
         Width           =   855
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
         Left            =   480
         TabIndex        =   8
         Top             =   840
         Width           =   975
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FF8080&
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   120
      TabIndex        =   1
      Top             =   1560
      Width           =   4695
      Begin VB.ComboBox Combo1 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         ItemData        =   "FormTR.frx":1194
         Left            =   1560
         List            =   "FormTR.frx":1196
         TabIndex        =   3
         Top             =   120
         Width           =   2535
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FF8080&
         Caption         =   "Tipo de Cobro:"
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
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   1335
      End
   End
   Begin MSComctlLib.ListView ListView1 
      Height          =   5055
      Left            =   120
      TabIndex        =   0
      Top             =   3960
      Width           =   14535
      _ExtentX        =   25638
      _ExtentY        =   8916
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483634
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
         Text            =   "Concepto"
         Object.Width           =   1764
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   2
         SubItemIndex    =   2
         Text            =   "Fecha Cobro"
         Object.Width           =   2293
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
         Text            =   "N° Recibo JkMate"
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
         Object.Width           =   1676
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
         Object.Width           =   1764
      EndProperty
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   8400
      Top             =   3000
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
            Picture         =   "FormTR.frx":1198
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FormTR.frx":1732
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   375
      Left            =   6240
      TabIndex        =   35
      Top             =   9240
      Width           =   3495
      _ExtentX        =   6165
      _ExtentY        =   661
      _Version        =   393216
      Appearance      =   0
      Scrolling       =   1
   End
   Begin VB.Frame Frame2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   2775
      Left            =   4920
      TabIndex        =   16
      Top             =   120
      Width           =   9855
      Begin VB.TextBox txtValorT 
         Appearance      =   0  'Flat
         BackColor       =   &H80000014&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   2400
         TabIndex        =   20
         Top             =   2280
         Width           =   2535
      End
      Begin VB.ComboBox cboFormaCobroT 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   390
         Left            =   2400
         TabIndex        =   19
         Top             =   1800
         Width           =   4695
      End
      Begin VB.TextBox txtPropReciboT 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   2400
         TabIndex        =   18
         Top             =   840
         Width           =   2775
      End
      Begin VB.TextBox cboDetalleT 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   2400
         TabIndex        =   17
         Top             =   1320
         Width           =   4695
      End
      Begin VB.Label Label12 
         BackColor       =   &H00C0E0FF&
         Caption         =   "Titular Nicho si corresponde"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   7200
         TabIndex        =   48
         Top             =   1440
         Width           =   2535
      End
      Begin VB.Label Label2 
         BackColor       =   &H00C0E0FF&
         Caption         =   "Nº de Nicho si corresponde"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5400
         TabIndex        =   41
         Top             =   960
         Width           =   2535
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   10560
         Y1              =   720
         Y2              =   720
      End
      Begin VB.Label lblRegistrar 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
         Caption         =   "þ"
         BeginProperty Font 
            Name            =   "Wingdings"
            Size            =   24
            Charset         =   2
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   495
         Left            =   9120
         TabIndex        =   37
         ToolTipText     =   "Registrar"
         Top             =   2040
         Width           =   495
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000005&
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
         Left            =   7560
         TabIndex        =   30
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000005&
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
         Left            =   720
         TabIndex        =   29
         Top             =   2400
         Width           =   1575
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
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
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   120
         TabIndex        =   28
         Top             =   1920
         Width           =   2175
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000005&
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
         TabIndex        =   27
         Top             =   1440
         Width           =   1215
      End
      Begin VB.Label Label6 
         BackColor       =   &H80000005&
         Caption         =   "Recibo - Contrato - Nicho:"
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
         TabIndex        =   26
         Top             =   960
         Width           =   2295
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000005&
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
         TabIndex        =   25
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000005&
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
         Left            =   840
         TabIndex        =   24
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label txtFechaCobroT 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   2400
         TabIndex        =   23
         Top             =   240
         Width           =   1815
      End
      Begin VB.Label txtHoraDepositoT 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   6000
         TabIndex        =   22
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lblNroSobreT 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   375
         Left            =   8760
         TabIndex        =   21
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.Label lblSalir 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H8000000B&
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
      ForeColor       =   &H00404040&
      Height          =   495
      Left            =   13080
      TabIndex        =   36
      ToolTipText     =   "Salir"
      Top             =   9240
      Width           =   495
   End
   Begin VB.Menu Operacion 
      Caption         =   "Operación"
      Begin VB.Menu NuevoCobro 
         Caption         =   "Cobranza/Reintegro"
         Index           =   1
      End
      Begin VB.Menu NuevaBusqueda 
         Caption         =   "Buscar"
         Index           =   2
      End
   End
   Begin VB.Menu ExportarExcel 
      Caption         =   "Exportar a Excel"
   End
End
Attribute VB_Name = "FormTR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Public MiConexion As String
Dim Conn As ADODB.Connection
Dim rs As ADODB.Recordset
Dim MiBase As String
Dim usuario As Integer
Dim tipo As String
Dim strSQL  As String
Dim myDay As String
Dim myMonth As String
Dim myYear As String
Dim fecha As Boolean
Dim flag14 As Boolean
Dim registro_OK As Boolean
Dim nuevo As Boolean
Dim pre As Boolean
Dim TheIndex As Integer
Dim PersonaCobro As String
Dim OrigColor As String
Dim OrigFont As String
Dim origColorOK As String


Private Sub Anular_Click()
Dim mensaje As Integer
Dim strSQL As String
Dim rstTemp As ADODB.Recordset

If TheIndex = 0 Then
   MsgBox "Debe Seleccionar un Sobre", vbInformation, "FunUP!"
   Exit Sub
End If
 
 With ListView1.SelectedItem
    
        mensaje = MsgBox("Confirmar Anular Sobre Nº " & .SubItems(9), vbQuestion + vbYesNo, "FunUP!")
        Select Case mensaje
'        Case vbYes: Cancel = False
        Case vbNo: Exit Sub
        End Select
        

       strSQL = "SELECT * From tblTiritas " & _
                "Where((tblTiritas.Id) = " & .SubItems(9) & ");"
        
        
        Set rstTemp = Crear_Recordset(Conn, strSQL)
        
        rstTemp("lblItemT") = "x" & .SubItems(1)
        
        rstTemp.Update
        rstTemp.Close
        Set rstTemp = Nothing
        
 
 
 CreateObject("wscript.shell").Popup _
            "Sobre " & .SubItems(9) & " Anulado!", vbInformation, "FunUP!"
End With

show_cobros 3
        
End Sub


Private Sub Anular_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    SetCursor LoadCursor(0, IDC_HAND)
End Sub







Private Sub Editar_Click()
Dim rstTemp As ADODB.Recordset
Dim i As Integer
Dim val_txt As Control
Dim mensaje As Integer

If TheIndex = 0 Then
    MsgBox "Debe Seleccionar un Sobre", vbInformation, "FunUP!"
    Exit Sub
End If

Frame2.Visible = True
limpiaFrame2
With ListView1.SelectedItem
    
        mensaje = MsgBox("Confirmar Editar Sobre Nº " & .SubItems(9), vbQuestion + vbYesNo, "FunUP!")
        Select Case mensaje
'        Case vbYes: Cancel = False
        Case vbNo
            Frame2.Visible = False
            Exit Sub
        End Select
        
        'Frame1.Enabled = False
        Frame2.Enabled = True
        Frame3.Enabled = False
        Frame5.Enabled = False
        ListView1.Enabled = False

       strSQL = "SELECT * From tblTiritas " & _
                "Where((tblTiritas.Id) = " & .SubItems(9) & ");"
        
        
        Set rstTemp = Crear_Recordset(Conn, strSQL)
        
        For i = 2 To rstTemp.Fields.Count - 1
            With rstTemp.Fields(i)
                Select Case i
                Case 8: PersonaCobro = ListView1.SelectedItem.SubItems(i)
                Case 9: Me.lblNroSobreT.Caption = rstTemp.Fields(0).Value
                Case 10:
                Case Else
                    Set val_txt = Me.Controls(.Name)
                    val_txt = .Value
                End Select
            End With
        Next
        
        'rstTemp.Update
        rstTemp.Close
        Set rstTemp = Nothing
End With
    
End Sub

Private Sub Editar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
     SetCursor LoadCursor(0, IDC_HAND)
End Sub

Private Sub Form_Load()

'    If Format(Now, "dd/MM/YYYY") > CDate("11/05/2021") Then
'        Exit Sub
'    End If

    With Me
    .Frame1.Visible = True
    .Frame2.Visible = False 'ok
    .Frame3.Visible = False
    .Frame4.Visible = False
    .Frame5.Visible = False 'ok
    .Frame6.Visible = False
    .ListView1.Visible = False
    .MonthView2.Visible = False 'ok
    .Editar.Visible = False
    .Anular.Visible = False
    
    .MonthView2.Value = Format(Now, "dd/mm/yyyy")
    
    OrigColor = lblSalir.BackColor
    OrigFont = lblSalir.ForeColor
    origColorOK = lblGenerar.BackColor
    
        
    .Operacion.Enabled = False
    .ExportarExcel.Enabled = False
    
    .ProgressBar1.Visible = False 'ok
    End With
    
    registro_OK = True
    
    Abre_Conexion
    Set rs = Abrir_Recordset(Conn, "tblAuxAtendio")
    carga_combo Me.cboPersCobroT, "tblAuxAtendio", "Atendio"
    
End Sub




Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblSalir.ForeColor = OrigFont
lblSalir.BackColor = OrigColor
lblGenerar.BackColor = origColorOK
lblClaveOK.BackColor = origColorOK
lblRegistrar.BackColor = OrigColor
lblRegistrar.ForeColor = OrigFont
End Sub





Private Sub ListView1_ItemClick(ByVal Item As MSComctlLib.ListItem)
    TheIndex = Item.Index
End Sub




Private Sub txtClaveT_Change()
    'lblClaveOK.Enabled = True
    txtClaveT.PasswordChar = "*"
End Sub

Private Sub Check1_Click()
    txtClaveT.PasswordChar = IIf(Check1, "", "*")
End Sub
Private Sub lblClaveOK_Click()
    Set rs = Abrir_Recordset(Conn, "tblAuxAtendio")
      
    flag14 = False
    
    With Me
    
    Do While Not rs.EOF
    
        If .cboPersCobroT = rs.Fields(1).Value Then
            If .txtClaveT.Text = rs.Fields(2).Value Then
            
                
                If .cboPersCobroT.Text = "Fabián" Then
                    flag14 = True
                End If
                
                .Frame1.Enabled = False
                .Frame3.Visible = True
                .Frame3.Enabled = True
                
                .Operacion.Enabled = True
                
                            
                Select Case .cboPersCobroT
                Case "Fabián", "Jorge", "Marcos"
                    .Combo1.AddItem "Servicios Fúnebres"
                    .Combo1.AddItem "Ni-Col Campana I"
                    .Combo1.AddItem "Ni-Col Sta.Floren"
                    .Combo1.AddItem "Pre-Necesidad"
                    .Combo1.AddItem "Otros Cobros"
                    .Combo1.AddItem "Preventis"
                    .Combo1.AddItem "Anulados"
                    .Combo1.AddItem "Sin Filtrar"
                    .Combo1.AddItem "Otros Reintegros"
                Case "Sandra", "Florencia"
                    .Combo1.Text = "Preventis"
                    .Combo1.AddItem "Ni-Col Campana I"
                    .Combo1.AddItem "Ni-Col Sta.Floren"
                    tipo = "Preventis"
                    .Frame3.Enabled = False
                Case Else
                    .Combo1.AddItem "Servicios Fúnebres"
                    .Combo1.AddItem "Pre-Necesidad"
                    .Combo1.AddItem "Otros Cobros"
                    '.Combo1.AddItem "Sin Filtrar"
                    .Combo1.AddItem "Otros Reintegros"
                    .Combo1.AddItem "Ni-Col Campana I"
                    .Combo1.AddItem "Ni-Col Sta.Floren"
                End Select
                
            Else
                MsgBox "Clave Incorrecta", vbCritical, "FunUP!"
            End If
            Exit Do
        End If
        rs.MoveNext
    Loop

    End With
   
    rs.Close
    'Conn.Close
    Set rs = Nothing
    'Set Conn = Nothing
End Sub

Private Sub lblClaveOK_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    SetCursor LoadCursor(0, IDC_HAND)
    lblClaveOK.BackColor = &HFF&
End Sub


Private Sub Combo1_Click()
    tipo = Combo1.Text
    With Me
    If tipo = "Pre-Necesidad" Then
        pre = True
        .lblFechaInicio.Caption = Format(Now, "dd/mm/yyyy")
        .lblFechaFinal.Caption = Format(Now, "dd/mm/yyyy")
    Else
        pre = False
        lblTotalContrato.Caption = ""
        lblSaldo.Caption = ""
        lblPorc.Caption = ""
        Frame6.Visible = False
    End If
    End With
    'Frame3.Enabled = False
End Sub
Private Sub Combo1_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Sub show_cobros(individual As Integer)
Dim lvwItem As ListItem 'this is necessary to directly reference the ListView control
Dim i As Integer
Dim sumar As Single
Dim valor As Integer
    

 'On Error GoTo error_Handler2
 
    Abre_Conexion
    
    If individual = 1 Then
        Set rs = Crear_Recordset(Conn, Cargar_SQL1)
    Else
        Set rs = Crear_Recordset(Conn, Cargar_SQLVarios(individual))
    End If
     
    If rs.RecordCount > 0 Then Me.ExportarExcel.Enabled = True
    
    ListView1.ListItems.Clear
    
    ListView1.CheckBoxes = True
    
    ListView1.SmallIcons = ImageList1
    
    'load the listview
    
    Do While Not rs.EOF
        'MsgBox Rs.Fields.Item("c_ChequeadoT").Value
        
'        If Rs.Fields.Item("c_ChequeadoT").Value = True Then
'            valor = 1
'        Else
'            valor = 0
'        End If
    
        'With ListView1
    
        Set lvwItem = ListView1.ListItems.Add '(, , , ,)  'valor
        
        With lvwItem
        
        .Tag = rs("Id").Value
        
        If rs.Fields.Item("c_ChequeadoT").Value = True Then
            .Checked = True
            'lvwItem.Tag = "L"
        End If
        
        
        .SubItems(1) = rs.Fields.Item("lblItemT").Value
        .SubItems(2) = Format(rs.Fields.Item("txtFechaCobroT").Value, "dd/mm/yyyy")
        'change the date format as required
        .SubItems(3) = Format(rs.Fields.Item("txtHoraDepositoT").Value, "hh:mm")
        .SubItems(4) = rs.Fields.Item("txtPropReciboT").Value
        'change the date format as required
        .SubItems(5) = rs.Fields.Item("cboDetalleT").Value
        If Not IsNull(rs.Fields.Item("cboFormaCobroT").Value) Then .SubItems(6) = rs.Fields.Item("cboFormaCobroT").Value
        If Not IsNull(rs.Fields.Item("txtValorT").Value) Then .SubItems(7) = rs.Fields.Item("txtValorT").Value
        If Not IsNull(rs.Fields.Item("cboPersCobroT").Value) Then .SubItems(8) = rs.Fields.Item("cboPersCobroT").Value
        .SubItems(9) = rs.Fields.Item("Id").Value
        
         'Debug.Print .SubItems(9) & " " & .SubItems(7)
        
        End With

       
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
    
    'Recorre todos los items y para sumar los SubItems
    For i = 1 To ListView1.ListItems.Count
        sumar = sumar + Round(ListView1.ListItems(i).SubItems(7))
    Next i
    lblTotalCobrado.Caption = sumar
    
    'hacer aparecer varios label con el valor total, el saldo y % q falta pagar
    If individual = 1 And pre Then
        strSQL = "SELECT valorTotal FROM tblAuxPreneed " & _
                "WHERE ((tblAuxPreneed.nrocontrato)='" & txtPropReciboT.Text & "')"

        Set rs = Crear_Recordset(Conn, strSQL)
        If rs.RecordCount > 0 Then
            Frame6.Visible = True
            lblTotalContrato.Caption = rs.Fields(0).Value
            lblSaldo.Caption = lblTotalContrato.Caption - sumar
            If lblTotalContrato.Caption <> "0" Then lblPorc.Caption = Format(lblTotalCobrado.Caption / lblTotalContrato.Caption, "0%")
            lblPorc.ForeColor = &HFFFFFF
        
            'MsgBox Val(.lblPorcentaje.Caption)
            If Val(lblPorc.Caption) < 100 Then
                lblPorc.BackColor = &HFF&
            Else
                lblPorc.BackColor = &H8000&
            End If
        End If
        rs.Close
        Set rs = Nothing
    End If
    
    
    'Set Conn = Nothing
    
'    Exit Sub
'error_Handler2:
'
'MsgBox "Error en Sobre Nº " & rs.Fields.Item("Id").Value, vbExclamation
'
'rs.Close
'Set rs = Nothing
  
End Sub
Sub Abre_Conexion()
    MiBase = "MiBase.accdb"
    'MiBase = "MiBaseSandBox.accdb"
    
    Set Conn = New ADODB.Connection
    
    'MiConexion = "\\server2\allusers\sistware\PD01\Support\" & MiBase
    MiConexion = "C:\Users\Usuario\Documents\Support\" & MiBase
    'MiConexion = "C:\Users\marco\Documents\Proyecto CT\Tiritas2 - Torres - Prenecesidad\" & MiBase
    'MiConexion = App.Path & "\" & MiBase
    
    With Conn
        .Provider = "Microsoft.ACE.OLEDB.12.0" & ";" 'Jet OLEDB:Database Password=" & "juanito" & ";"
        .Open MiConexion
    End With
End Sub
Function Crear_Recordset(con As ADODB.Connection, sql As String) As ADODB.Recordset
Dim rs As ADODB.Recordset
    If con Is Nothing Then
        Set Crear_Recordset = Nothing
        Exit Function
    End If
    
    If con.State <> adStateOpen Then
       MsgBox "La conexión está cerrada", vbCritical
       Set Crear_Recordset = Nothing
       Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open sql, con, adOpenStatic, adLockOptimistic, adCmdText
    
    Set Crear_Recordset = rs
    
    Set rs = Nothing
End Function

Function Cargar_SQL1()
Dim strSQL As String

If nuevo Then PersonaCobro = cboPersCobroT.Text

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
                    "From tblTiritas WHERE ((tblTiritas.txtPropReciboT)='" & txtPropReciboT.Text & "')"

If Not pre Then
    strSQL = strSQL & " AND ((tblTiritas.cboPersCobroT)='" & PersonaCobro & "');"
End If

Cargar_SQL1 = strSQL

End Function

Function Cargar_SQLVarios(valor1 As Integer)

Dim strSQL As String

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
                    "From tblTiritas WHERE ((tblTiritas.txtFechaCobroT)>=#" & Format(lblFechaInicio.Caption, "mm/dd/yyyy") & "#" & _
                    " AND (tblTiritas.txtFechaCobroT)<=#" & Format(lblFechaFinal.Caption, "mm/dd/yyyy") & "#"

If Me.Combo1.Text = "Sin Filtrar" Then

    If valor1 = 2 Then
        strSQL = strSQL & " AND (tblTiritas.cboPersCobroT)='" & cboPersCobroT.Text & "'" & _
                " AND (tblTiritas.lblItemT) Not Like '" & "x%" & "');"
    End If
      
    If valor1 = 3 Then strSQL = strSQL & ");"
        
Else

        Select Case tipo
        Case "Servicios Fúnebres": strSQL = strSQL & " AND (tblTiritas.lblItemT) Like '" & "2-%" & "'"
        Case "Anulados": strSQL = strSQL & " AND (tblTiritas.lblItemT) Like '" & "x%" & "'"
        Case Else: strSQL = strSQL & " AND (tblTiritas.lblItemT)='" & tipo & "'"
        End Select
        
        If valor1 = 2 Then strSQL = strSQL & " AND (tblTiritas.cboPersCobroT)='" & cboPersCobroT.Text & "');"
            
    
        If valor1 = 3 Then strSQL = strSQL & ");"
  
End If
    
    'Debug.Print strSQL
    Cargar_SQLVarios = strSQL


End Function
Function Abrir_Recordset(con As ADODB.Connection, Tabla As String) As ADODB.Recordset
Dim rs As ADODB.Recordset
    If con Is Nothing Then
        Set Abrir_Recordset = Nothing
        Exit Function
    End If
    
    If con.State <> adStateOpen Then
       MsgBox "La conexión está cerrada", vbCritical
       Set Abrir_Recordset = Nothing
       Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseServer
    rs.Open Source:=Tabla, _
        ActiveConnection:=Conn, _
        CursorType:=adOpenDynamic, _
        LockType:=adLockOptimistic, _
        Options:=adCmdTable
    
    Set Abrir_Recordset = rs
    
    Set rs = Nothing
End Function


Private Sub lblFechaInicio_Click()
    With Me.MonthView2
    .Visible = True  '1
    fecha = True
    End With
    ingreso_fecha2 "lblFechaInicio"
End Sub

Private Sub lblFechaInicio_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    SetCursor LoadCursor(0, IDC_HAND)
End Sub

Private Sub lblFechaFinal_Click()
    With Me.MonthView2
    .Visible = True  '1
    fecha = True
    End With
    ingreso_fecha2 "lblFechaFinal"
End Sub

Private Sub lblFechaFinal_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    SetCursor LoadCursor(0, IDC_HAND)
End Sub



Private Sub lblGenerar_Click()
If lblFechaInicio.Caption = "" Or lblFechaFinal.Caption = "" Then
    MsgBox "Completar con Fechas", vbCritical, "FunUP"
    Exit Sub
End If

If CDate(lblFechaInicio.Caption) > CDate(lblFechaFinal.Caption) Then
    MsgBox "Corregir Fechas", vbCritical, "FunUP"
    Exit Sub
End If


Select Case Me.cboPersCobroT.Text
    Case "Fabián", "Jorge", "Marcos": usuario = 3
    Case Else: usuario = 2
End Select

If Me.Combo1.Text = "Pre-Necesidad" Then
    usuario = 3
End If



With Me
.ListView1.Visible = True
.Frame4.Visible = True
'.Frame3.Enabled = False
'.Frame5.Enabled = False

Select Case cboPersCobroT.Text
    Case "Fabián", "Jorge", "Marcos"
        .Editar.Visible = True
        .Anular.Visible = True
    Case Else
        .Editar.Visible = False
        .Anular.Visible = False
    End Select


.show_cobros usuario

'.Combo1.Text = ""
'tipo = ""

End With
End Sub

Private Sub lblGenerar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    SetCursor LoadCursor(0, IDC_HAND)
    lblGenerar.BackColor = &HFF&
End Sub


Private Sub lblRegistrar_Click()
    Dim val_txt As Control
    Dim i As Integer
    Dim a As Integer
    Dim mensaje As Integer
    Dim nro_contrato As String
    Dim imprimir As Boolean
    Dim reciboNicho As String
    
    With Me
    
    If .txtPropReciboT = "" Or _
        .cboFormaCobroT = "" Or _
        .Combo1.Text = "" Or _
        .txtValorT = "" Then
        mensaje = MsgBox("Faltan Completar Datos. Desea Salir De Todas Maneras?", vbYesNo + vbInformation, "e!-Tiritas!")
        Select Case mensaje
        Case vbYes: Me.Frame2.Visible = False:  Exit Sub
        Case vbNo: Exit Sub
        End Select
        
        'MsgBox "Faltan Completar Datos", vbCritical, "FunUP!"
'        Exit Sub
    
    End If
    
    End With
    
    registro_OK = True
    
    If Not pre Then
         strSQL = "SELECT * From tblTiritas " & _
                "WHERE((tblTiritas.Id) = " & lblNroSobreT.Caption & ");"
    Else
         strSQL = "SELECT * From tblTiritas " & _
                "WHERE((tblTiritas.txtPropReciboT) = '" & txtPropReciboT.Text & "' AND (tblTiritas.txtValorT) = 0);"
    End If
    
    nro_contrato = txtPropReciboT.Text
    
    If nuevo Then
        Set rs = Abrir_Recordset(Conn, "tblTiritas")
        rs.AddNew
        a = 1
    Else
        'strSQL = "SELECT * From tblTiritas " & _
        '        "WHERE((tblTiritas.Id) = " & lblNroSobreT.Caption & ");"   'ojo subitem
        Set rs = Crear_Recordset(Conn, strSQL)
        a = 2
        
        Frame2.Visible = False
        Frame3.Enabled = True
        Frame5.Enabled = True
        ListView1.Enabled = True
    End If
    
    reciboNicho = Format(Now, "ddmmyyyy") & "-" & txtPropReciboT.Text
    
    For i = a To rs.Fields.Count - 1
        
        With rs.Fields(i)
        Select Case i
        Case 1: If nuevo Then .Value = Me.Combo1.Text
        Case 4
            If nuevo And Left(Combo1.Text, 6) = "Ni-Col" Then
                .Value = reciboNicho
            Else
                .Value = txtPropReciboT.Text
            End If
        Case 5
            If nuevo And Left(Combo1.Text, 6) = "Ni-Col" Then
                .Value = cboDetalleT.Text & " por " & Combo1.Text
            Else
                .Value = cboDetalleT.Text
            End If
        Case 8: If nuevo Or pre = True Then .Value = Me.cboPersCobroT.Text
        Case 9: If nuevo Then Me.lblNroSobreT.Caption = rs.Fields(0).Value
        Case 10: If nuevo Or pre Then .Value = Module1.Week(CDate(rs.Fields(2).Value)) & Year(rs.Fields(2).Value)
        Case Else
            Set val_txt = Me.Controls(.Name)
            If i = 7 And Me.Label8.Caption = "Forma de Reintegro:" Then
                .Value = -val_txt
            Else
                 .Value = val_txt
            End If
            
        End Select
        rs.Update
        End With
    Next
        
    Set val_txt = Nothing
        
        
    rs.Close
    'Conn.Close
    Set rs = Nothing
    'Set Conn = Nothing
    
     CreateObject("wscript.shell").Popup _
            "Registro Actualizado!", vbInformation, "Módulo de Cobranza"
            
'-------------------------------------------------------------------------------------------------
    'Aqui arranca el modulo de impresión
    
    'If Me.Label8.Caption = "Tipo de Cobro" Then
    imprimir = False
    'Debug.Print Left(Combo1.Text, 3)
    
    Select Case cboPersCobroT.Text
        Case "Sandra", "Florencia"
        Case Else
            Select Case Left(Combo1.Text, 4)
           
                
                Case "Pre-"
                
                    strSQL = "INSERT INTO tblTempRecibo (lblItemT, txtTitular, txtDniTitular, txtDomicilioTitular, txtPropReciboT, cboFormaCobroT, txtValorT ) " & _
                                "SELECT Ti.lblItemT, Pre.txtTitular, Pre.txtDniTitular, Pre.txtDomicilioTitular, Ti.txtPropReciboT, Ti.cboFormaCobroT, Ti.txtValorT " & _
                                "FROM tblAuxPreneed AS Pre, tblTiritas AS Ti WHERE Ti.txtPropReciboT = '" & nro_contrato & "' AND Pre.nrocontrato = '" & nro_contrato & "' " & _
                                "AND Ti.txtFechaCobroT = (SELECT MAX(Ti2.txtFechaCobroT) FROM tblTiritas AS Ti2 " & _
                                "WHERE Ti2.txtPropReciboT = '" & nro_contrato & "');"
                    
                    imprimir = True
                
                Case "Ni-C"
                
                    strSQL = "INSERT INTO tblTempRecibo (lblItemT, txtTitular, txtPropReciboT, cboFormaCobroT, txtValorT) " & _
                                "SELECT tblTiritas.lblItemT, tblTiritas.cboDetalleT, tblTiritas.txtPropReciboT, tblTiritas.cboFormaCobroT, tblTiritas.txtValorT " & _
                                "FROM tblTiritas " & _
                                "WHERE (((tblTiritas.txtPropReciboT)='" & reciboNicho & "'));" 'tblTiritas.lblItemT
                                
                    'txtDniTitular, txtDomicilioTitular, , MiTabla.txtDniTitular, MiTabla.txtDomicilioTitular
                    imprimir = True
        
            End Select
    End Select
    If imprimir Then
        'Debug.Print strSQL
        Conn.Execute "DELETE * FROM tblTempRecibo"
        Conn.Execute strSQL
    
    
        Module2.print_docs "Recibo Servicio Fun", "tblTempRecibo" ', rutaDocSave  '///ItemBuscado,"txtPropReciboT",
        
        CreateObject("wscript.shell").Popup _
            "Fin de Impresión!!!", 1, "Mensaje temporal"
    
    End If
    
    
   
    
    With Me
    .Frame2.Enabled = False
    .ListView1.Visible = True
    .Frame4.Visible = True
    
'    If .lblNuevoCobro.Enabled = False Then .lblNuevoCobro.Enabled = True
'    If .lblNuevaBusqueda.Enabled = False Then .lblNuevaBusqueda.Enabled = True
    
    .show_cobros 1
    
'    If cboPersCobroT.Text <> "Sandra" Then
        .Combo1.Text = ""
        tipo = ""
'    End If
    End With
'    Me.lblImprimir.Visible = True

End Sub

Private Sub lblRegistrar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    SetCursor LoadCursor(0, IDC_HAND)
    lblRegistrar.BackColor = &HFF&
    lblRegistrar.ForeColor = &HFFFFFF
End Sub

Private Sub MonthView2_DateClick(ByVal DateClicked As Date)
    myDay = Format(MonthView2.Day, "00")
    myMonth = Format(MonthView2.Month, "00")
    myYear = Format(MonthView2.Year, "0000")
    'MsgBox myDay & "/" & myMonth & "/" & myYear
    Me.MonthView2.Visible = False
    
End Sub

Sub ingreso_fecha2(nombre_ctrol As String)
Dim Ctrol As Label
Set Ctrol = Me.Controls(nombre_ctrol)

'Select Case nombre_ctrol
'Case "txtFechaNacimFall", "txtFecha_nacim_tit", "txtFechaFallecim"
'    Ctrol.Mask = "__/__/____"
'End Select

While Me.MonthView2.Visible
    DoEvents
Wend


If fecha Then Ctrol.Caption = myDay & "/" & myMonth & "/" & myYear  'If fecha Then "__/__/____" '

If lblFechaInicio.Caption <> "" And lblFechaFinal.Caption <> "" Then
    Me.lblGenerar.Enabled = True
End If


Set Ctrol = Nothing
End Sub






Private Sub NuevaBusqueda_Click(Index As Integer)

Select Case cboPersCobroT.Text
Case "Sandra", "Florencia"
    Combo1.Text = "Preventis"
End Select
    

Select Case Combo1.Text
Case ""
    MsgBox "Seleccionar un tipo de Cobro", vbInformation, "FunUP!"
    Exit Sub
End Select


With Me
'    .NuevaBusqueda.Enabled = False
'    .NuevoCobro.Enabled = False
    
    ListView1.ListItems.Clear
    
    .Frame3.Visible = True
    .Frame3.Enabled = True
'    .Frame1.Enabled = True
    
    If .Frame5.Visible = False Then
        .Frame5.Visible = True
    Else
'        If cboPersCobroT.Text <> "Sandra" Then .Combo1.Text = ""
        .Combo1.Text = "" ' al agregar a Anna
        .Frame5.Enabled = True
        .lblFechaInicio.Caption = ""
        .lblFechaFinal.Caption = ""
        .MonthView2.Visible = False
        .lblTotalCobrado.Caption = ""
    End If
    
    
    
    If .Frame2.Visible = True Then
        .Frame2.Visible = False
        .Frame3.Enabled = True
        .Frame5.Visible = True
        .Frame5.Enabled = True
    End If
    
End With

nuevo = False
End Sub

Private Sub NuevoCobro_Click(Index As Integer)

Select Case Combo1.Text
Case ""
    MsgBox "Seleccionar un tipo de Cobro/Reintegro", vbInformation, "FunUP!"
    Exit Sub
Case "Servicios Fúnebres"
    MsgBox "Cobrar/Reintegrar Servicios por Planillas Diarias!", vbInformation, "FunUP!"
    Exit Sub
End Select

    With Me
    .Label8.Caption = ""
    If Combo1.Text = "Otros Reintegros" Then
        .Label8.Caption = "Forma de Reintegro:"
    Else
        .Label8.Caption = "Forma de Cobro:"
    End If
    
    
    If .Frame2.Visible = False Then Frame2.Visible = True
    If .Frame3.Visible = False Then .Frame3.Visible = True
    '.Frame1.Enabled = False
    .Frame2.Enabled = True
    
  '   agregado al agregar a Anna
    Select Case cboPersCobroT.Text
    Case "Sandra", "Florencia"
        Combo1.Text = "Preventis"
        .Frame3.Enabled = False
    Case Else
        .Frame3.Enabled = True
    End Select
    
'   anulado al agregar a Anna
'    If cboPersCobroT.Text = "Sandra" Then
'        Combo1.Text = "Preventis"
'        .Frame3.Enabled = False
'    Else
'        .Frame3.Enabled = True
'    End If
    
    limpiaFrame2
    
    .txtFechaCobroT = Format(Now, "dd/mm/yyyy")
    .txtHoraDepositoT = Format(Now, "hh:mm")
    
'   Cuando existe Pre-Necesidad
    If pre Then
        If ListView1.ListItems.Count = 0 Then
            MsgBox "Para cobrar Pre-Necesidad buscar por FECHA un item ya cargado!", vbInformation, "FunUP!"
            .Frame2.Visible = False
            Exit Sub
        End If
        .txtPropReciboT.Enabled = False
        .txtPropReciboT.Text = .ListView1.ListItems(1).SubItems(4)
        .cboDetalleT.Text = .ListView1.ListItems(1).SubItems(5)
        If .ListView1.ListItems.Count = 1 Then .lblNroSobreT.Caption = .ListView1.ListItems(1).SubItems(9)
    End If
    
    
    .carga_combo .cboFormaCobroT, "tblAuxCobroForma", "cboCobroForma"
    
    If .Frame3.Enabled = False Then .Frame3.Enabled = True
    .Frame5.Visible = False
    .MonthView2.Visible = False
    '.ListView1.ListItems.Clear
        
    End With
    
    registro_OK = False
    If pre Then
        nuevo = False
    Else
        nuevo = True
    End If
End Sub
Sub limpiaFrame2()
With Me
    .lblTotalCobrado.Caption = ""
    .txtFechaCobroT.Caption = ""
    .txtHoraDepositoT.Caption = ""
    .txtPropReciboT.Text = ""
    .cboDetalleT.Text = ""
    .txtValorT.Text = ""
    .lblNroSobreT.Caption = ""
    .cboFormaCobroT.Clear
End With
End Sub
Private Sub lblSalir_Click()
    Unload Me
End Sub

'Private Sub Timer1_Timer()
'    If lblIngresoRecibo.Visible = True Then
'        lblIngresoRecibo.Visible = False
'    Else
'        lblIngresoRecibo.Visible = True
'    End If
'End Sub



Sub carga_combo(Ctrl As Control, Tabla As String, campo As String)
Dim Rs2 As ADODB.Recordset

Set Rs2 = New ADODB.Recordset
    strSQL = "SELECT " & campo & " From " & Tabla
    Rs2.Open strSQL, Conn, adOpenForwardOnly, adLockReadOnly 'adLockOptimistic
    
    Do Until Rs2.EOF
        Ctrl.AddItem (Rs2.Fields(0).Value)
        Rs2.MoveNext
    Loop
    Rs2.Close
    Set Rs2 = Nothing

End Sub

Private Sub ListView1_ItemCheck(ByVal Item As MSComctlLib.ListItem)
    
    
    If Not flag14 Then
        Item.Checked = Not Item.Checked
        Exit Sub
    Else
        'If Item.SubItems(0) = True Then Item.Checked = Not Item.Checked
    End If
    
    
    Call Actualizar_ListView(Item)
    
     If Item.Checked Then
        Item.SmallIcon = 1
    Else
        Item.SmallIcon = 2
    End If
    
    
    'If Item.Tag = "L" Then Item.Checked = False
    'Item.Checked = False
'    If Frame3.Enabled = False Then
'         Item.Checked = Not Item.Checked
'    End If
End Sub

Sub Actualizar_ListView(Item As ListItem)

    Dim rs As New ADODB.Recordset
    Dim sql As String
    
    sql = "UPDATE tblTiritas set lblItemT = '" & Item.SubItems(1) & _
                           "', txtFechaCobroT = '" & Item.SubItems(2) & _
                           "', txtHoraDepositoT = '" & Item.SubItems(3) & _
                           "', txtPropReciboT = '" & Item.SubItems(4) & _
                           "', cboDetalleT = '" & Item.SubItems(5) & _
                           "', cboFormaCobroT = '" & Item.SubItems(6) & _
                           "', txtValorT = '" & Item.SubItems(7) & _
                           "', cboPersCobroT = '" & Item.SubItems(8) & _
                           "', c_ChequeadoT = " & Abs(Item.Checked) & _
                            " where id=" & CLng(Item.Tag) & ""
    
        
    Set rs = Crear_Recordset(Conn, sql)

    Set rs = Nothing
End Sub

Private Sub ExportarExcel_Click()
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
Private Sub Form_Unload(Cancel As Integer)
Dim mensaje As Integer

If Not registro_OK Then
    mensaje = MsgBox("Los Datos No Registrados Se Perderán. Desea Salir De Todas Maneras?", vbYesNo + vbInformation, "e!-Tiritas!")
End If

Select Case mensaje
Case vbYes: Cancel = False
Case vbNo: Cancel = True: Exit Sub
End Select
    
    If Not rs Is Nothing Then
      If rs.State = adStateOpen Then rs.Close
    End If
    Set rs = Nothing
    
    If Not Conn Is Nothing Then
      If Conn.State = adStateOpen Then Conn.Close
    End If
    Set Conn = Nothing

End Sub




Private Sub lblSalir_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    SetCursor LoadCursor(0, IDC_HAND)
    lblSalir.BackColor = &HFF&
    lblSalir.ForeColor = &HFFFFFF
End Sub


'Private Sub txtPropReciboT_Change()
'    Timer1.Enabled = False
'    With Me
'    If .lblIngresoRecibo.Visible = True Then
'        Me.lblIngresoRecibo.Visible = False
'        Me.Picture7.Visible = False
'    End If
'    End With
'End Sub



Function controlNros(valor As Integer) As Boolean
    Select Case valor
    Case 48 To 57, vbKeyDelete, vbKeyClear, vbKeyBack, vbKeyTab, vbKeyLeft, vbKeyRight: controlNros = True
    Case Else: controlNros = False
    End Select
End Function

Private Sub txtValorT_KeyPress(KeyAscii As Integer)
     If Not controlNros(KeyAscii) Then KeyAscii = 0
End Sub
