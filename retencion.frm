VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Form34 
   Caption         =   "Retención del I.V.A."
   ClientHeight    =   8220
   ClientLeft      =   1596
   ClientTop       =   2388
   ClientWidth     =   14052
   LinkTopic       =   "Form34"
   Picture         =   "retencion.frx":0000
   ScaleHeight     =   8220
   ScaleWidth      =   14052
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame5 
      BackColor       =   &H80000003&
      Caption         =   "Datos de las Facturas a Retener"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   3135
      Left            =   840
      TabIndex        =   21
      Top             =   3360
      Width           =   11055
      Begin VB.TextBox Text9 
         Height          =   375
         Left            =   9720
         TabIndex        =   44
         Top             =   480
         Width           =   1215
      End
      Begin VB.TextBox Text8 
         Height          =   375
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   42
         Top             =   600
         Width           =   615
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         Height          =   375
         Left            =   1080
         TabIndex        =   41
         Top             =   1560
         Width           =   1095
         _ExtentX        =   1926
         _ExtentY        =   656
         _Version        =   393216
         MaxLength       =   10
         Mask            =   "99/99/9999"
         PromptChar      =   "_"
      End
      Begin VB.TextBox Text17 
         Height          =   375
         Left            =   9360
         TabIndex        =   38
         Text            =   "12"
         Top             =   1200
         Width           =   615
      End
      Begin VB.TextBox Text16 
         Height          =   375
         Left            =   9480
         TabIndex        =   37
         Text            =   "75"
         Top             =   2040
         Width           =   615
      End
      Begin VB.TextBox Text15 
         Height          =   375
         Left            =   6840
         TabIndex        =   35
         Top             =   2160
         Width           =   1455
      End
      Begin VB.TextBox Text14 
         Height          =   375
         Left            =   6840
         TabIndex        =   34
         Top             =   1320
         Width           =   1455
      End
      Begin VB.TextBox Text13 
         Height          =   375
         Left            =   6840
         TabIndex        =   33
         Top             =   480
         Width           =   1455
      End
      Begin VB.TextBox Text12 
         Height          =   375
         Left            =   3720
         TabIndex        =   32
         Top             =   2160
         Width           =   1335
      End
      Begin VB.TextBox Text11 
         Height          =   375
         Left            =   3720
         TabIndex        =   31
         Top             =   1320
         Width           =   1335
      End
      Begin VB.TextBox Text10 
         Height          =   375
         Left            =   3720
         TabIndex        =   30
         Top             =   480
         Width           =   1335
      End
      Begin VB.Label Label19 
         BackStyle       =   0  'Transparent
         Caption         =   "Compras sin derecho Credito"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   855
         Left            =   8520
         TabIndex        =   45
         Top             =   360
         Width           =   1065
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "Incluye I.V.A."
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   8.4
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   510
         Left            =   5520
         TabIndex        =   43
         Top             =   2400
         Width           =   1695
      End
      Begin VB.Label Label17 
         BackStyle       =   0  'Transparent
         Caption         =   "% Alic."
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   630
         Left            =   8640
         TabIndex        =   40
         Top             =   1200
         Width           =   705
      End
      Begin VB.Label Label16 
         BackStyle       =   0  'Transparent
         Caption         =   "%  A  Retener"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   510
         Left            =   8640
         TabIndex        =   39
         Top             =   2040
         Width           =   795
      End
      Begin VB.Label Label15 
         BackStyle       =   0  'Transparent
         Caption         =   "Total Compras"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   510
         Left            =   5280
         TabIndex        =   29
         Top             =   2160
         Width           =   1455
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Nro. Fact. Afectada"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   510
         Left            =   5400
         TabIndex        =   28
         Top             =   1320
         Width           =   1155
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "Nro. Nota de Credito"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   630
         Left            =   5400
         TabIndex        =   27
         Top             =   480
         Width           =   1185
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "Nro. Nota de Debito"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   615
         Left            =   2520
         TabIndex        =   26
         Top             =   2040
         Width           =   1140
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nro. Factura"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   2520
         TabIndex        =   25
         Top             =   1320
         Width           =   1140
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nro. Control"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   2520
         TabIndex        =   24
         Top             =   480
         Width           =   1155
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha Emision de fact."
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   855
         Left            =   240
         TabIndex        =   23
         Top             =   1320
         Width           =   840
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "# Oper."
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   240
         TabIndex        =   22
         Top             =   600
         Width           =   660
      End
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Height          =   3255
      Left            =   120
      TabIndex        =   10
      Top             =   3360
      Visible         =   0   'False
      Width           =   13815
      _ExtentX        =   24363
      _ExtentY        =   5736
      _Version        =   393216
      Cols            =   13
      FixedCols       =   0
      RowHeightMin    =   100
      BackColor       =   -2147483628
      BackColorBkg    =   -2147483645
      GridColor       =   0
      WordWrap        =   -1  'True
      GridLinesFixed  =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Data Data3 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\retencioncov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   240
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   120
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.TextBox Text19 
      Height          =   375
      Left            =   240
      TabIndex        =   49
      Text            =   "0"
      Top             =   240
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox Text18 
      Height          =   495
      Left            =   120
      TabIndex        =   48
      Text            =   "Text18"
      Top             =   240
      Visible         =   0   'False
      Width           =   3255
   End
   Begin VB.CommandButton guardar 
      BackColor       =   &H8000000E&
      Caption         =   "Imprimir"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   4560
      Picture         =   "retencion.frx":3724AA
      Style           =   1  'Graphical
      TabIndex        =   47
      ToolTipText     =   "Imprimir la Consulta Realizada"
      Top             =   7080
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CommandButton Agregar 
      BackColor       =   &H8000000E&
      Caption         =   "Agregar otra Oper."
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   5520
      Picture         =   "retencion.frx":373B3C
      Style           =   1  'Graphical
      TabIndex        =   46
      ToolTipText     =   "Guardar el Regstro"
      Top             =   7080
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.CommandButton listo 
      BackColor       =   &H8000000E&
      Caption         =   "Listo"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   5520
      Picture         =   "retencion.frx":3770AF
      Style           =   1  'Graphical
      TabIndex        =   36
      ToolTipText     =   "Guardar el Regstro"
      Top             =   7080
      Width           =   1935
   End
   Begin VB.TextBox Text7 
      Height          =   495
      Left            =   -1560
      TabIndex        =   20
      Text            =   "Text7"
      Top             =   -360
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox Text6 
      Height          =   495
      Left            =   -1800
      TabIndex        =   19
      Text            =   "Text6"
      Top             =   -360
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H80000003&
      Caption         =   "Periodo Impositivo"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   855
      Left            =   7680
      TabIndex        =   17
      Top             =   120
      Width           =   2415
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Nro"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.8
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   120
         TabIndex        =   18
         Top             =   360
         Width           =   2145
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H80000003&
      Caption         =   "Fecha y Hora"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   855
      Left            =   10560
      TabIndex        =   14
      Top             =   120
      Width           =   2415
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "hora"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.8
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   16
         Top             =   600
         Width           =   2175
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Label1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.8
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   15
         Top             =   360
         Width           =   2145
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H80000003&
      Caption         =   "Nro. de Comprobante"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   855
      Left            =   4920
      TabIndex        =   12
      Top             =   120
      Width           =   2415
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Nro"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.8
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   120
         TabIndex        =   13
         Top             =   360
         Width           =   2145
      End
   End
   Begin VB.TextBox Text4 
      Height          =   495
      Left            =   -1800
      TabIndex        =   11
      Text            =   "Text4"
      Top             =   -360
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\retencioncov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   120
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "retencion"
      Top             =   720
      Visible         =   0   'False
      Width           =   1860
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H80000003&
      Caption         =   "Datos Relevantes del Proveedor"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   2055
      Left            =   1680
      TabIndex        =   3
      Top             =   1080
      Width           =   9015
      Begin VB.TextBox Text3 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   735
         Left            =   1080
         Locked          =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   6
         Top             =   1080
         Width           =   7695
      End
      Begin VB.TextBox Text2 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   495
         Left            =   4080
         Locked          =   -1  'True
         TabIndex        =   5
         Top             =   360
         Width           =   4695
      End
      Begin VB.TextBox Text1 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   390
         Left            =   960
         Locked          =   -1  'True
         TabIndex        =   4
         Top             =   480
         Width           =   2055
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dirección"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   120
         TabIndex        =   9
         Top             =   1080
         Width           =   885
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nombre"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   3240
         TabIndex        =   8
         Top             =   480
         Width           =   765
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rif"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   240
         TabIndex        =   7
         Top             =   480
         Width           =   270
      End
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\retencioncov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   372
      Left            =   120
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "proveedor"
      Top             =   120
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.TextBox Text5 
      Height          =   288
      Left            =   1200
      TabIndex        =   2
      Text            =   "Text5"
      Top             =   120
      Visible         =   0   'False
      Width           =   492
   End
   Begin VB.CommandButton SALIR 
      BackColor       =   &H8000000E&
      Caption         =   "Salir"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.4
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   7440
      Picture         =   "retencion.frx":37A622
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Salir y Volver a la Menú Principal"
      Top             =   7080
      Width           =   975
   End
   Begin VB.CommandButton cancelar 
      BackColor       =   &H8000000E&
      Caption         =   "Cancelar"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.4
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   7440
      Picture         =   "retencion.frx":37AD24
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Cancelar la Operación en Proceso"
      Top             =   7080
      Width           =   975
   End
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   -1560
      Top             =   -360
   End
End
Attribute VB_Name = "Form34"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim año As String
Dim mes As String
Dim cod As String
Dim cod2 As String
Dim cod3 As String
Dim añoe As Integer
Dim añoo As Integer
Dim diae As String
Dim mese As String
Dim prueba As Integer
Dim prueba1 As String
Dim Entre As String
Dim error As Integer
Dim PORT As Single
Dim BASE As Single
Dim iva As Single
Dim RET As Single
Dim F As Integer
Dim ini As Integer
Dim MAYOR As String
Dim Report As New CrystalReport10
Private Sub presentacionpreliminar()
Dim Conexion As ADODB.Connection
    Dim rsFactura As ADODB.Recordset
    
    
    Dim sql As String
    Dim Conecta As String
    Dim NumFac As Integer
    
    
    Conecta = "Provider=Microsoft.Jet.Oledb.4.0;Persist Security Info=False;" _
            & "Data Source=" & App.Path & "\retencioncov.mdb; Mode=Read"
    
    Set Conexion = New ADODB.Connection
    Set rsFactura = New ADODB.Recordset
    
    Conexion.Open Conecta
    
    Data3.RecordSource = "SELECT agente.*, proveedor.*, retencion.* FROM proveedor INNER JOIN (agente INNER JOIN retencion ON agente.rif_agente = retencion.rif_agente) ON proveedor.rifprov = retencion.rifprov Where(retencion.codret) = '" & Label5.Caption & "' "
    Data3.Refresh
   
    
        
    
    Set Report = Nothing
    Report.PrinterSetup Me.hWnd

            Screen.MousePointer = vbHourglass
                Report.Database.SetDataSource Data3.Recordset
                Report.DiscardSavedData
                Report.PrintOut False, 1
              
                
            
                'CrystalReport1.ReportSource = Report
                'CrystalReport1.ViewReport
                'CrystalReport1.Zoom 1
            Screen.MousePointer = vbDefault
End Sub
Private Sub agregar_Click()

GUARDAR.Visible = False
AGREGAR.Visible = False
listo.Visible = True
SALIR.Visible = False
cancelar.Visible = True
MSFlexGrid1.Visible = False
Frame5.Visible = True
MaskEdBox1.SetFocus
MaskEdBox1.Text = "__/__/____"

Text8.Text = F + 1
Text10.Text = ""
Text11.Text = ""
Text12.Text = ""
Text13.Text = ""
Text14.Text = ""
Text15.Text = ""
Text9.Text = ""
Text16.Text = "75"
Text17.Text = "12"

End Sub

Private Sub ANTERIOR_Click()
If Not (Data1.Recordset.BOF) Then
Text1.Locked = True
Text2.Locked = True
Text3.Locked = True
Text4.Locked = True

Data1.Recordset.MovePrevious
If Not (Data1.Recordset.BOF) Then
SIGUIENTE.Enabled = True
ANTERIOR.Enabled = True
If Data1.Recordset("ANULADO") = False Then
Text1.Text = Data1.Recordset("rif")
Text2.Text = Data1.Recordset("nomcli")
Text3.Text = Data1.Recordset("dircli")
Text4.Text = Data1.Recordset("tlfcli")
precio.Visible = True
Else
Data1.Recordset.MovePrevious
If Not (Data1.Recordset.BOF) Then
SIGUIENTE.Enabled = True
ANTERIOR.Enabled = True
If Data1.Recordset("ANULADO") = False Then
Text1.Text = Data1.Recordset("rif")
Text2.Text = Data1.Recordset("nomcli")
Text3.Text = Data1.Recordset("dircli")
Text4.Text = Data1.Recordset("tlfcli")
precio.Visible = True
End If
Else
Data1.Recordset.MoveNext
SIGUIENTE.Enabled = True
ANTERIOR.Enabled = False
End If
End If
Else
Data1.Recordset.MoveNext
SIGUIENTE.Enabled = True
ANTERIOR.Enabled = False
End If
End If
End Sub









Private Sub cancelar_Click()
GUARDAR.Visible = True
AGREGAR.Visible = True
listo.Visible = False
SALIR.Visible = True
cancelar.Visible = False
MSFlexGrid1.Visible = True
Frame5.Visible = False
AGREGAR.SetFocus
MaskEdBox1.Text = "__/__/____"

Text10.Text = ""
Text11.Text = ""
Text12.Text = ""
Text13.Text = ""
Text14.Text = ""
Text15.Text = ""
Text9.Text = ""
Text16.Text = "75"
Text17.Text = "12"

End Sub

Private Sub Form_Activate()
Label1.Caption = Date
año = Mid(Label1.Caption, 7, 4)
mes = Mid(Label1.Caption, 4, 2) 'Mid extrae una catidad de caracteres de una expresión
Text18.Text = "J-31510962-0"
Data2.Recordset.MoveFirst
If (Data2.Recordset.EOF) Then
 Text7.Text = "00000001"
 Label5.Caption = ((año) & (mes) & (Text7.Text))
 Else
e = 100000
MAYOR = 0
Data2.Recordset.MoveFirst
 For I = 1 To e
  If Not Data2.Recordset.EOF Then
   cod3 = Mid(Data2.Recordset("codret"), 7, 8)
   If MAYOR <= cod3 Then
    MAYOR = cod3
    Data2.Recordset.MoveNext
   Else
    Data2.Recordset.MoveNext
   End If
  Else
   I = e
  End If
  Next I

Text4.Text = MAYOR
Text6.Text = Text4.Text + 1

Text7.Text = Text6.Text
cod2 = Len(Text7.Text) ' Len cuenta el nro de caracteres en una expresión

If cod2 = 1 Then
Label5.Caption = ((año) & (mes) & (("0000000") & (Text7.Text)))
End If

If cod2 = 2 Then
Label5.Caption = ((año) & (mes) & (("000000") & (Text7.Text)))
End If

If cod2 = 3 Then
Label5.Caption = ((año) & (mes) & (("00000") & (Text7.Text)))
End If

If cod2 = 4 Then
Label5.Caption = ((año) & (mes) & (("0000") & (Text7.Text)))
End If

If cod2 = 5 Then
Label5.Caption = ((año) & (mes) & (("000") & (Text7.Text)))
End If

If cod2 = 6 Then
Label5.Caption = ((año) & (mes) & (("00") & (Text7.Text)))
End If

If cod2 = 7 Then
Label5.Caption = ((año) & (mes) & (("0") & (Text7.Text)))
End If

If cod2 = 8 Then
Label5.Caption = ((año) & (mes) & (Text7.Text))
End If
End If

Label7.Caption = ((año) & (mes))
MSFlexGrid1.Cols = 14
MSFlexGrid1.ColWidth(0) = 700
MSFlexGrid1.ColWidth(1) = 1000
MSFlexGrid1.ColWidth(2) = 1000
MSFlexGrid1.ColWidth(3) = 1000
MSFlexGrid1.ColWidth(4) = 1000
MSFlexGrid1.ColWidth(5) = 1000
MSFlexGrid1.ColWidth(6) = 1000
MSFlexGrid1.ColWidth(7) = 1000
MSFlexGrid1.ColWidth(8) = 1000
MSFlexGrid1.ColWidth(9) = 1000
MSFlexGrid1.ColWidth(10) = 800
MSFlexGrid1.ColWidth(11) = 1000
MSFlexGrid1.ColWidth(12) = 1000
MSFlexGrid1.ColWidth(13) = 1000
MSFlexGrid1.ColAlignment(1) = 4
MSFlexGrid1.ColAlignment(2) = 4
MSFlexGrid1.ColAlignment(3) = 4
MSFlexGrid1.ColAlignment(4) = 4
MSFlexGrid1.ColAlignment(5) = 4
MSFlexGrid1.ColAlignment(6) = 4
MSFlexGrid1.ColAlignment(7) = 4
MSFlexGrid1.ColAlignment(8) = 4
MSFlexGrid1.ColAlignment(9) = 4
MSFlexGrid1.ColAlignment(10) = 4
MSFlexGrid1.ColAlignment(11) = 4
MSFlexGrid1.ColAlignment(12) = 4
MSFlexGrid1.ColAlignment(13) = 4

MSFlexGrid1.Cols = 14
MSFlexGrid1.RowHeight(0) = 1000


MSFlexGrid1.TextMatrix(0, 0) = "# oper."
MSFlexGrid1.TextMatrix(0, 1) = "Fecha emisión de fact."
MSFlexGrid1.TextMatrix(0, 2) = "Nro Control"
MSFlexGrid1.TextMatrix(0, 3) = "Nro. Factura"
MSFlexGrid1.TextMatrix(0, 4) = "Nro. Nota de Debito"
MSFlexGrid1.TextMatrix(0, 5) = "Nro. Nota de Credito"
MSFlexGrid1.TextMatrix(0, 6) = "Nro. Fact. Afectada"
MSFlexGrid1.TextMatrix(0, 7) = "Total Compras Incluye Iva"
MSFlexGrid1.TextMatrix(0, 8) = "Compra sin derecho a Credito"
MSFlexGrid1.TextMatrix(0, 9) = "Base imponible"
MSFlexGrid1.TextMatrix(0, 10) = "% Alic."
MSFlexGrid1.TextMatrix(0, 11) = "Impuesto I.V.A."
MSFlexGrid1.TextMatrix(0, 12) = "I.V.A. Retenido"
MSFlexGrid1.TextMatrix(0, 13) = "% Retenc."

Text1.Locked = False
ini = ini + 1
If ini = 1 Then
j = MsgBox("Introduzca el Nro. de Rif del Agente Retenido", vbOKOnly, "Información")
Text1.SetFocus
End If


End Sub

Private Sub Form_Load()
F = 0
Text8.Text = F + 1
ini = 0
End Sub
Private Sub GUARDAR_Click()

j = MsgBox("¿Verificó que todos los Campos esten correctamente llenos?, Presione Si Para Guardar e Imprimir la Retención ó Presione No para rectificar", vbYesNo, "Advertencia")
If j = vbYes Then
 Y = F
 For F = 1 To Y
  Data2.Recordset.AddNew
  Data2.Recordset("codret") = Label5.Caption
  Data2.Recordset("fecharet") = Label1.Caption
  Data2.Recordset("periodo") = Label7.Caption
  Data2.Recordset("nrooperacion") = (MSFlexGrid1.TextMatrix(F, 0))
  Data2.Recordset("fechaemifac") = (MSFlexGrid1.TextMatrix(F, 1))
  Data2.Recordset("ncontrol") = (MSFlexGrid1.TextMatrix(F, 2))
  Data2.Recordset("nfactura") = MSFlexGrid1.TextMatrix(F, 3)
  Data2.Recordset("nnotadebito") = (MSFlexGrid1.TextMatrix(F, 4))
  Data2.Recordset("nnotacredito") = (MSFlexGrid1.TextMatrix(F, 5))
  Data2.Recordset("nfactafect") = (MSFlexGrid1.TextMatrix(F, 6))
  Data2.Recordset("tot_comp_inc_liva") = CSng(MSFlexGrid1.TextMatrix(F, 7))
  If (MSFlexGrid1.TextMatrix(F, 8)) <> "" Then
   Data2.Recordset("compra_sin_credito") = (MSFlexGrid1.TextMatrix(F, 8))
  Else
   Data2.Recordset("compra_sin_credito") = 0
  End If
  Data2.Recordset("base") = CSng(MSFlexGrid1.TextMatrix(F, 9))
  Data2.Recordset("alic") = (MSFlexGrid1.TextMatrix(F, 10))
  Data2.Recordset("imp_iva") = CSng(MSFlexGrid1.TextMatrix(F, 11))
  Data2.Recordset("ivaret") = CSng(MSFlexGrid1.TextMatrix(F, 12))
  Data2.Recordset("rif_agente") = Text18.Text
  Data2.Recordset("rifprov") = Text1.Text
  Data2.Recordset("porc_ret") = (MSFlexGrid1.TextMatrix(F, 13))
  Data2.Recordset.Update
  Data2.Refresh
  GUARDAR.Enabled = False
 Next F
      
      
AGREGAR.Enabled = False

j = MsgBox("¿Desea Imprimir la Retención?", vbYesNo, "Aviso")

If j = vbYes Then
 presentacionpreliminar
 j = MsgBox("¿Desea Imprimir la Retención?", vbYesNo, "Aviso")

If j = vbYes Then
 presentacionpreliminar
 End If
End If
End If
End Sub

Private Sub listo_Click()

j = MsgBox("¿Verificó que todos los campos esten correctamente llenos?, Presione Sí para continuar ó No para verificar y corregir", vbYesNo, "Aviso")
If j = vbYes Then
F = F + 1
 PORT = (CSng(Text17.Text) / 100) + 1
 BASE = (CSng(Text15.Text) / PORT)
 iva = ((CSng(BASE) * CSng(Text17.Text)) / 100)
 RET = ((CSng(iva) * CSng(Text16.Text)) / 100)
 
 MSFlexGrid1.Rows = F + 1

 MSFlexGrid1.TextMatrix(F, 0) = F
 MSFlexGrid1.TextMatrix(F, 1) = MaskEdBox1.Text
 MSFlexGrid1.TextMatrix(F, 2) = Text10.Text
 MSFlexGrid1.TextMatrix(F, 3) = Text11.Text
 MSFlexGrid1.TextMatrix(F, 4) = Text12.Text
 MSFlexGrid1.TextMatrix(F, 5) = Text13.Text
 MSFlexGrid1.TextMatrix(F, 6) = Text14.Text
 MSFlexGrid1.TextMatrix(F, 7) = Text15.Text
 MSFlexGrid1.TextMatrix(F, 8) = Text9.Text
 MSFlexGrid1.TextMatrix(F, 9) = BASE
 MSFlexGrid1.TextMatrix(F, 10) = Text17.Text
 MSFlexGrid1.TextMatrix(F, 11) = iva
 MSFlexGrid1.TextMatrix(F, 12) = RET
MSFlexGrid1.TextMatrix(F, 13) = Text16.Text



 


Frame5.Visible = False
MSFlexGrid1.Visible = True
AGREGAR.Visible = True
listo.Visible = False
GUARDAR.Enabled = True
GUARDAR.Visible = True
GUARDAR.SetFocus
cancelar.Visible = False
SALIR.Visible = True
Text19.Text = 0
End If
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 On Error GoTo manejar
 prueba1 = MaskEdBox1.Text
 If prueba1 <> "__/__/____" Then
 añoe = año - 1
 añoo = año + 1
 diae = Mid(MaskEdBox1.Text, 1, 2)
 mese = Mid(MaskEdBox1.Text, 4, 2)
 dig = Len(MaskEdBox1.Text)
 Entre = (añoe) & (" y ") & (añoo)
 prueba = Mid(MaskEdBox1.Text, 7, 4)
 error = 0
 If diae <> "__" Then
  If diae > 31 Or diae = 0 Then
   error = 1
   j = MsgBox("Verifique la Fecha porque los 2 primeros digitos de este campo corresponde al dia y no debe ser mayor que 31, DD/MM/AAAA", vbCritical)
  End If
 Else
  error = 1
  j = MsgBox("Verifique la Fecha porque los 2 primeros digitos de este campo corresponde al dia y no debe estar vacio, DD/MM/AAAA", vbCritical)
 End If
 
 If mese <> "  " Then
  If mese > 12 Or mese = 0 Then
   j = MsgBox("Verifique la Fecha porque los digitos correspondientes al mes no debe ser mayor a 12 ni menor que 1, DD/MM/AAAA", vbCritical)
   error = 1
  End If
 Else
  j = MsgBox("Verifique la Fecha porque los 2 digitos correspondientes al mes no debe estar vacio, DD/MM/AAAA", vbCritical)
  error = 1
 End If
 
 
 If prueba < añoe Then
  j = MsgBox("Verifique la Fecha porque los 4 digitos correspondientes al año no coinciden, debe estar entre " & Entre, vbCritical)
  error = 1
 End If
 
 If prueba > añoo Then
  j = MsgBox("Verifique la Fecha porque los 4 digitos correspondientes al año no coinciden, debe estar entre " & Entre, vbCritical)
  error = 1
 End If
 If error = 0 Then
  Text10.SetFocus
  Text19.Text = Val(Text19.Text) + 1
 End If
 Else
  j = MsgBox("Verifique la Fecha porque este campo no debe estar vacio, DD/MM/AAAA", vbCritical)
  error = 1
  End If
Exit Sub
manejar:
    Select Case Err.Number
        Case Is = 13
         MsgBox "Este Campo Fecha no Puede tener espacios Vacios, el Formato es 2 digitos para el Dia, 2 para el mes y 4 para el año, DD/MM/AAAA!, los digitos menor de 10 se rellenan con cero (0), Ej. 02/05/2011 ", vbExclamation, "SISTEMA"
        Case Else
         MsgBox Err.Description
    End Select

End If
End Sub

Private Sub SALIR_Click()
j = MsgBox("             ¿Desea Salir?", vbOKCancel, "Aviso")
If j = vbOK Then
Unload Me
End If
End Sub

Private Sub SIGUIENTE_Click()
If Not (Data1.Recordset.EOF) Then
Text1.Locked = True
Text2.Locked = True
Text3.Locked = True
Text4.Locked = True

Data1.Recordset.MoveNext
If Not (Data1.Recordset.EOF) Then
SIGUIENTE.Enabled = True
ANTERIOR.Enabled = True
If Data1.Recordset("ANULADO") = False Then
Text1.Text = Data1.Recordset("rif")
Text2.Text = Data1.Recordset("nomcli")
Text3.Text = Data1.Recordset("dircli")
Text4.Text = Data1.Recordset("tlfcli")
precio.Visible = True
Else
Data1.Recordset.MoveNext
If Not (Data1.Recordset.EOF) Then
SIGUIENTE.Enabled = True
ANTERIOR.Enabled = True
Text1.Text = Data1.Recordset("rif")
Text2.Text = Data1.Recordset("nomcli")
Text3.Text = Data1.Recordset("dircli")
Text4.Text = Data1.Recordset("tlfcli")
precio.Visible = True
Else
Data1.Recordset.MovePrevious
SIGUIENTE.Enabled = False
ANTERIOR.Enabled = True
End If
End If
Else
Data1.Recordset.MovePrevious
SIGUIENTE.Enabled = False
ANTERIOR.Enabled = True
End If
End If
End Sub



Private Sub Text1_Change()
If Mid(Text1.Text, 2, 1) <> "-" And Mid(Text1.Text, 2, 1) <> "" Then
 j = MsgBox("Debe escribir la letra J,V,etc y Luego El Guión, J-99999999-9")
 End If
 If Mid(Text1.Text, 11, 1) <> "-" And Mid(Text1.Text, 11, 1) <> "" Then
 j = MsgBox("Falta el 2do guion")
 End If
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
 If Text1.Text <> "" Then
  Data1.Refresh
  Text1.Text = StrConv(Text1.Text, 1)
  X = "(rifprov='" + Text1.Text + "')"
  Data1.Recordset.FindFirst X
  If Not (Data1.Recordset.NoMatch) Then
   Text1.Text = Data1.Recordset("rifprov")
   Text2.Text = Data1.Recordset("nomprov")
   Text3.Text = Data1.Recordset("direcprov")
   Text1.Locked = True
   Text2.Locked = True
   Text3.Locked = True
   MaskEdBox1.SetFocus
   SALIR.Visible = False
   cancelar.Visible = True
   cancelar.Enabled = True
  Else
   j = MsgBox("ESTE NRO. DE RIF. NO ESTA REGISTRADO, ¿DESEA REGISTRARLO?", vbYesNo, "AVISO")
   If j = vbNo Then
    j = MsgBox("VERIFIQUE EL NRO. DE RIF Y VUELVA A INTENTARLO", vbOKOnly, "AVISO")
   Else
    Form35.Show
    Form35.Text1.Locked = False
    Form35.Text2.Locked = False
    Form35.Text3.Locked = False
    Form35.Text4.Text = 1

    Form35.Text6.Visible = False
    Form35.buscar.Visible = False
    Form35.AGREGAR.Visible = False
    Form35.SIGUIENTE.Visible = False
    Form35.ANTERIOR.Visible = False
    Form35.GUARDAR.Visible = True
    Form35.GUARDAR.Enabled = True
    Form35.cancelar.Visible = True
    Form35.modificar.Visible = False
    Form35.SALIR.Visible = False
    Form35.Text2.SetFocus
    Form35.Text1.Text = ""
    Form35.Text1.Text = Text1.Text
    Form35.Text3.Text = ""
    Form35.Text5.Text = 1

   End If
  End If
 Else
  j = MsgBox("PRIMERO DEBE ESCRIBIR EL Nº DE RIF O C.I. DEL REGISTRO A BUSCAR")
 End If
End If

End Sub






Private Sub Text10_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If Text10.Text <> "" Then
 Text11.SetFocus
 Text19.Text = Val(Text19.Text) + 1
 Else
  MsgBox ("Este Campo no debe de estar Vacio")
 End If
End If
End Sub


Private Sub Text11_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If Text11.Text <> "" Then
 Text12.SetFocus
 Text19.Text = Val(Text19.Text) + 1
 Else
  MsgBox ("Este Campo no debe de estar Vacio")
 End If
End If
End Sub



Private Sub Text12_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 Text13.SetFocus
End If
End Sub


Private Sub Text13_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 Text14.SetFocus
End If
End Sub
Private Sub Text14_Change()
If Text14.Text <> "" Then
If Not IsNumeric(Text14.Text) Then
 j = MsgBox("En este campo solo se no puede introducir letras ni caracteres especiales (*,/,-,+,',?), solo numeros", vbCritical, "Información")
 Text14.Text = ""
End If
End If
End Sub

Private Sub Text14_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 Text15.SetFocus
End If
End Sub

Private Sub Text15_Change()
'If Text15.Text <> "" Then
'If Not IsNumeric(Text15.Text) Then
' j = MsgBox("En este campo solo se no puede introducir letras ni caracteres especiales (*,/,-,+,',?), solo numeros y los decimales se separan con coma (,)", vbCritical, "Información")
' Text15.Text = ""
'End If
'End If
End Sub

Private Sub Text15_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If Text15.Text <> "" Then
  Text9.SetFocus
  Text19.Text = Val(Text19.Text) + 1
 Else
  j = MsgBox("Este Campo no debe estar Vacio", vbCritical, "Advertencia")
 End If
End If
End Sub
Private Sub Text9_Change()
If Text9.Text <> "" Then
If Not IsNumeric(Text9.Text) Then
 j = MsgBox("En este campo solo se no puede introducir letras ni caracteres especiales (*,/,-,+,',?), solo numeros y los decimales se separan con coma (,)", vbCritical, "Información")
 Text9.Text = ""
End If
End If
End Sub

Private Sub Text9_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 Text17.SetFocus
End If
End Sub




Private Sub Text17_Change()
If Text17.Text <> "" Then
If Not IsNumeric(Text17.Text) Then
 j = MsgBox("En este campo solo se no puede introducir letras ni caracteres especiales (*,/,-,+,',?), solo numeros y los decimales se separan con coma (,)", vbCritical, "Información")
 Text17.Text = 12
End If
End If
End Sub

Private Sub Text17_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text17.Text <> "" Then
  Text16.SetFocus
  Text19.Text = Val(Text19.Text) + 1
 Else
  j = MsgBox("Este Campo no debe estar Vacio", vbCritical, "Advertencia")
 End If
End If
End Sub
Private Sub Text16_Change()
If Text16.Text <> "" Then
If Not IsNumeric(Text16.Text) Then
 j = MsgBox("En este campo solo se no puede introducir letras ni caracteres especiales (*,/,-,+,',?), solo numeros y los decimales se separan con coma (,)", vbCritical, "Información")
 Text16.Text = 75
End If
End If
End Sub

Private Sub Text16_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text16.Text <> "" Then
 If Text16.Text <= 100 Then
  Text19.Text = Val(Text19.Text) + 1
  listo.Enabled = True
  listo.SetFocus
 Else
  j = MsgBox("El Valor del porcentaje retenido no puede ser mayor que 100", vbCritical, "Información")
 End If
Else
  j = MsgBox("Este Campo no debe estar Vacio", vbCritical, "Advertencia")
 End If
End If
End Sub
Private Sub Timer1_Timer()
Label6.Caption = Time
End Sub



