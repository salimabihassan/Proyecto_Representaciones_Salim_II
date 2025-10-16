VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{8E27C92E-1264-101C-8A2F-040224009C02}#7.0#0"; "MSCAL.OCX"
Begin VB.Form Form48 
   Caption         =   "Calculo de Pago del Bono Alimenticio Mensual"
   ClientHeight    =   9804
   ClientLeft      =   5820
   ClientTop       =   2112
   ClientWidth     =   8796
   LinkTopic       =   "Form48"
   Picture         =   "pago bonoalimenticio.frx":0000
   ScaleHeight     =   9804
   ScaleWidth      =   8796
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Text15 
      Height          =   375
      Left            =   840
      TabIndex        =   40
      Text            =   "0"
      Top             =   840
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Data Data5 
      Caption         =   "Data5"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\nominacov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   855
      Left            =   360
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   360
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Data Data4 
      Caption         =   "Data4"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\nominacov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   600
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "asistencia"
      Top             =   840
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Data Data3 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\nominacov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   855
      Left            =   600
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "bonoalim"
      Top             =   480
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\nominacov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   720
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "prestamo"
      Top             =   960
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\nominacov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   360
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "trabajador"
      Top             =   840
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox Text1 
      Height          =   495
      Left            =   840
      TabIndex        =   39
      Text            =   "0"
      Top             =   840
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Data Data6 
      Caption         =   "Data6"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\nominacov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   720
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "horastrabdia"
      Top             =   840
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Frame Frame7 
      BackColor       =   &H80000003&
      Caption         =   "Dias no Laborados"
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
      Height          =   3975
      Left            =   4560
      TabIndex        =   34
      Top             =   3600
      Visible         =   0   'False
      Width           =   3735
      Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
         Height          =   3375
         Left            =   240
         TabIndex        =   35
         Top             =   360
         Width           =   3255
         _ExtentX        =   5736
         _ExtentY        =   5948
         _Version        =   393216
         FixedCols       =   0
         BackColorBkg    =   -2147483645
         WordWrap        =   -1  'True
         ScrollBars      =   2
         SelectionMode   =   1
         AllowUserResizing=   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label28 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   420
         Left            =   2040
         TabIndex        =   38
         Top             =   3360
         Width           =   75
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         Height          =   270
         Left            =   1680
         TabIndex        =   37
         Top             =   360
         Width           =   45
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         Height          =   270
         Left            =   1680
         TabIndex        =   36
         Top             =   840
         Width           =   45
      End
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
      Height          =   1095
      Left            =   5040
      Picture         =   "pago bonoalimenticio.frx":3724AA
      Style           =   1  'Graphical
      TabIndex        =   33
      ToolTipText     =   "Salir y Volver a la Menú Principal"
      Top             =   8280
      Width           =   1335
   End
   Begin VB.CommandButton guardar 
      BackColor       =   &H8000000E&
      Caption         =   "Guardas e Imprimir"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   3720
      Picture         =   "pago bonoalimenticio.frx":372BAC
      Style           =   1  'Graphical
      TabIndex        =   32
      ToolTipText     =   "Imprimir la Consulta Realizada"
      Top             =   8280
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H8000000E&
      Caption         =   "Siguiente Trabajador"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   2520
      Picture         =   "pago bonoalimenticio.frx":37423E
      Style           =   1  'Graphical
      TabIndex        =   31
      ToolTipText     =   "Mostrar Siguiente Registro"
      Top             =   8280
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H80000003&
      Caption         =   "Elija el Mes a Pagar"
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
      Height          =   1215
      Left            =   3000
      TabIndex        =   28
      Top             =   2400
      Width           =   2895
      Begin VB.ComboBox Combo1 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         ItemData        =   "pago bonoalimenticio.frx":374670
         Left            =   1080
         List            =   "pago bonoalimenticio.frx":37469B
         TabIndex        =   29
         Text            =   "Combo1"
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cédula"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   270
         Left            =   240
         TabIndex        =   30
         Top             =   480
         Width           =   645
      End
   End
   Begin VB.CommandButton SIGUIENTE 
      BackColor       =   &H8000000E&
      Caption         =   "Continuar"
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
      Left            =   3720
      Picture         =   "pago bonoalimenticio.frx":374704
      Style           =   1  'Graphical
      TabIndex        =   27
      ToolTipText     =   "Mostrar Siguiente Registro"
      Top             =   4200
      Width           =   1215
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H80000003&
      Caption         =   "Nº Recibo Pago"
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
      Height          =   615
      Left            =   2520
      TabIndex        =   25
      Top             =   600
      Width           =   1695
      Begin VB.Label Label15 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Label15"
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
         Left            =   60
         TabIndex        =   26
         Top             =   360
         Width           =   1545
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H80000003&
      Caption         =   "Nº de Trab. Activos"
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
      Height          =   615
      Left            =   4320
      TabIndex        =   23
      Top             =   600
      Width           =   2055
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Label5"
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
         Left            =   705
         TabIndex        =   24
         Top             =   360
         Width           =   615
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H80000003&
      Caption         =   "Periodo Mensual a Pagar"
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
      Height          =   975
      Left            =   1920
      TabIndex        =   18
      Top             =   1320
      Width           =   5295
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Desde"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   11.4
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   300
         Left            =   480
         TabIndex        =   22
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Hasta"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   11.4
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   300
         Left            =   2880
         TabIndex        =   21
         Top             =   360
         Width           =   555
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   11.4
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   270
         Left            =   1200
         TabIndex        =   20
         Top             =   360
         Width           =   1245
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   11.4
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   270
         Left            =   3600
         TabIndex        =   19
         Top             =   360
         Width           =   1125
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H80000003&
      Caption         =   "Datos Relevantes Identificación"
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
      Height          =   1095
      Left            =   840
      TabIndex        =   13
      Top             =   2400
      Visible         =   0   'False
      Width           =   6855
      Begin VB.TextBox Text11 
         Height          =   375
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   15
         Top             =   480
         Width           =   1095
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
         Height          =   375
         Left            =   3360
         Locked          =   -1  'True
         TabIndex        =   14
         Top             =   480
         Width           =   3375
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cédula"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   270
         Left            =   240
         TabIndex        =   17
         Top             =   480
         Width           =   645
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
         ForeColor       =   &H80000001&
         Height          =   270
         Left            =   2520
         TabIndex        =   16
         Top             =   480
         Width           =   885
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H80000003&
      Caption         =   "Datos Relevantes al Bono Alimenticio"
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
      Height          =   3975
      Left            =   600
      TabIndex        =   0
      Top             =   3600
      Visible         =   0   'False
      Width           =   3735
      Begin VB.TextBox Text10 
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "#.##0,00;(#.##0,00)"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   8202
            SubFormatType   =   0
         EndProperty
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
         Height          =   375
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   3
         Top             =   2880
         Width           =   1095
      End
      Begin VB.TextBox Text6 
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
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   2
         Text            =   "0"
         Top             =   1440
         Width           =   1095
      End
      Begin VB.TextBox Text12 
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
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   1
         Text            =   "0"
         Top             =   2160
         Width           =   1095
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dias Lab."
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   270
         Left            =   600
         TabIndex        =   12
         Top             =   840
         Width           =   870
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         Height          =   270
         Left            =   1680
         TabIndex        =   11
         Top             =   840
         Width           =   45
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         Height          =   270
         Left            =   1680
         TabIndex        =   10
         Top             =   360
         Width           =   45
      End
      Begin VB.Label Label25 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mes:"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   270
         Left            =   960
         TabIndex        =   9
         Top             =   360
         Width           =   450
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Bs x Dia"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   270
         Left            =   840
         TabIndex        =   8
         Top             =   2880
         Width           =   735
      End
      Begin VB.Label Label17 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Horas Trab. Mes"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   510
         Left            =   600
         TabIndex        =   7
         Top             =   1320
         Width           =   1005
      End
      Begin VB.Label Label18 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Dias Trab. Mes"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   510
         Left            =   600
         TabIndex        =   6
         Top             =   2040
         Width           =   1005
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   420
         Left            =   2040
         TabIndex        =   5
         Top             =   3360
         Width           =   75
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Neto Pagado"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   330
         Left            =   480
         TabIndex        =   4
         Top             =   3480
         Width           =   1410
      End
   End
   Begin MSACAL.Calendar Calendar1 
      Height          =   2412
      Left            =   7680
      TabIndex        =   41
      Top             =   -1200
      Visible         =   0   'False
      Width           =   3612
      _Version        =   524288
      _ExtentX        =   6371
      _ExtentY        =   4255
      _StockProps     =   1
      BackColor       =   -2147483645
      Year            =   2011
      Month           =   10
      Day             =   5
      DayLength       =   1
      MonthLength     =   1
      DayFontColor    =   0
      FirstDay        =   1
      GridCellEffect  =   0
      GridFontColor   =   10485760
      GridLinesColor  =   -2147483630
      ShowDateSelectors=   -1  'True
      ShowDays        =   -1  'True
      ShowHorizontalGrid=   -1  'True
      ShowTitle       =   -1  'True
      ShowVerticalGrid=   -1  'True
      TitleFontColor  =   10485760
      ValueIsNull     =   0   'False
      BeginProperty DayFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty GridFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   8.4
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty TitleFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label22 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label5"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   11.4
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   312
      Left            =   3960
      TabIndex        =   43
      Top             =   120
      Width           =   708
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Escoja el Mes a Pagar y haga un click sobre el botón Continuar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000001&
      Height          =   336
      Left            =   1440
      TabIndex        =   42
      Top             =   3720
      Width           =   5772
   End
End
Attribute VB_Name = "Form48"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Deduc As Single
Dim Horastrabsem As Single
Dim Horasextra As Single
Dim Costohora As Single
Dim Diasmes As Single
Dim diasmes1 As Single
Dim mes As String
Dim Report As New CrystalReport14
Dim A As Integer
Dim Horatrab As Single
Dim horasman As Single
Dim horastar As Single
Dim io As Integer
Private Sub presentacionpreliminar()
Dim Conexion As ADODB.Connection
    Dim rsFactura As ADODB.Recordset
    
    
    Dim sql As String
    Dim Conecta As String
    Dim NumFac As Integer
    
    
    Conecta = "Provider=Microsoft.Jet.Oledb.4.0;Persist Security Info=False;" _
            & "Data Source=" & App.Path & "\facturacionconv.mdb; Mode=Read"
    
    Set Conexion = New ADODB.Connection
    Set rsFactura = New ADODB.Recordset
    
    Conexion.Open Conecta
    
    Data5.RecordSource = "SELECT bonoalim.cod, bonoalim.ced, trabajador.nom, bonoalim.diasmes, bonoalim.diastrab, bonoalim.bsxdia, bonoalim.totalpagado, bonoalim.mes, bonoalim.fecha FROM bonoalim INNER JOIN trabajador ON bonoalim.ced = trabajador.ced Where bonoalim.cod = " + Form48.Label15.Caption
    Data5.Refresh
   
    
        
    
    Set Report = Nothing
    Report.PrinterSetup Me.hWnd
    
        
            Screen.MousePointer = vbHourglass
                Report.Database.SetDataSource Data5.Recordset
                Report.DiscardSavedData
                Report.PrintOut False, 1
                
            
                'CrystalReport1.ReportSource = Report
                'CrystalReport1.ViewReport
                'CrystalReport1.Zoom 1
            Screen.MousePointer = vbDefault
            

End Sub
Private Sub Calendar1_DblClick()
If (Label4.Caption = "") And (Label8.Caption = "") Then
 Label4.Caption = Calendar1.Value
 Label6.Caption = "Escoja la Fecha Final del Periodo a Pagar ó si la fecha de inicio no es correcta, Haga un Click sobre el botón Corregir"
Else
 Label8.Caption = Calendar1.Value
 Label6.Caption = "Sí las Fechas del Periodo son correctas, Haga un Click sobre el botón Continuar, de lo contrario Haga click en el botón Corregir"

End If

End Sub
Private Sub Periodomes()

If Combo1.Text = "Enero" Then
Calendar1.Month = 1
End If

If Combo1.Text = "Febrero" Then
Calendar1.Month = 2
End If

If Combo1.Text = "Marzo" Then
Calendar1.Month = 3
End If

If Combo1.Text = "Abril" Then
Calendar1.Month = 4
End If

If Combo1.Text = "Mayo" Then
Calendar1.Month = 5
End If

If Combo1.Text = "Junio" Then
Calendar1.Month = 6
End If

If Combo1.Text = "Julio" Then
Calendar1.Month = 7
End If

If Combo1.Text = "Agosto" Then
Calendar1.Month = 8
End If
If Combo1.Text = "Septiembre" Then
Calendar1.Month = 9
End If
If Combo1.Text = "Octubre" Then
Calendar1.Month = 10
End If
If Combo1.Text = "Noviembre" Then
Calendar1.Month = 11
End If
If Combo1.Text = "Diciembre" Then
Calendar1.Month = 12
End If
Y = 20000
Text1.Text = Calendar1.Month
Calendar1.Day = 1
Label4.Caption = Calendar1.Value
For I = 0 To Y
If Calendar1.Month = Text1.Text Then
 Calendar1.NextDay
Else
Calendar1.PreviousDay
I = Y
End If
Next I
Label8.Caption = Calendar1.Value




End Sub
Private Sub Cuentadias()
Y = 20000
Diasmes = 0
diasmes1 = 0
Data4.Recordset.MoveFirst
For I = 0 To Y
If Not Data4.Recordset.EOF Then
 If Data4.Recordset("ced") = "V-16764763" Then
  If (Data4.Recordset("fecha") >= CDate(Label4.Caption)) And (Data4.Recordset("fecha") <= CDate(Label8.Caption)) Then
   If Data4.Recordset("diaferiado") = False Then
    diasmes1 = diasmes1 + Data4.Recordset("horatrabman") + Data4.Recordset("horatrabtar")
    Diasmes = ((diasmes1) / Horatrab)
    Data4.Recordset.MoveNext
   Else
    diasmes1 = diasmes1 + Horatrab
    Data4.Recordset.MoveNext
   End If
  Else
   Data4.Recordset.MoveNext
  End If
 Else
  Data4.Recordset.MoveNext
 End If
Else
 I = Y
End If
Next I


End Sub
Private Sub Horastrabajadas()
Text6.Text = 0
Y = 20000
io = 1
Horastrabsem = 0
Data4.Recordset.MoveFirst
For I = 0 To Y
If Not Data4.Recordset.EOF Then
 If Data4.Recordset("ced") = Text11.Text Then
  If (Data4.Recordset("fecha") >= CDate(Label4.Caption)) And (Data4.Recordset("fecha") <= CDate(Label8.Caption)) Then
   If Data4.Recordset("diaferiado") = False Then
    If Data4.Recordset("diajusti") = False Then
     Horastrabsem = Horastrabsem + Data4.Recordset("horatrabman") + Data4.Recordset("horatrabtar")
     Text6.Text = Horastrabsem
     If Data4.Recordset("horatrabman") < horasman Then
     w = 20000
      For e = 0 To w
       MSFlexGrid1.Rows = io + 1
       MSFlexGrid1.TextMatrix(io, 0) = Data4.Recordset("fecha")
       MSFlexGrid1.TextMatrix(io, 1) = Data4.Recordset("horatrabman")
       MSFlexGrid1.TextMatrix(io, 2) = Data4.Recordset("horatrabtar")
       io = io + 1
       e = w
      Next e
     Else
      If Data4.Recordset("horatrabtar") < horastar Then
       For e = 0 To io
        MSFlexGrid1.TextMatrix(io, 1) = Data4.Recordset("horatrabman")
        MSFlexGrid1.TextMatrix(io, 2) = Data4.Recordset("horatrabtar")
       Next e
      io = io + 1
      End If
      End If
     Data4.Recordset.MoveNext
    Else
     Horastrabsem = Horastrabsem + Horatrab
     Text6.Text = Horastrabsem
     Data4.Recordset.MoveNext
    End If
   Else
    Horastrabsem = Horastrabsem + Horatrab
    Text6.Text = Horastrabsem
    Data4.Recordset.MoveNext
   End If
  Else
   Data4.Recordset.MoveNext
  End If
 Else
  Data4.Recordset.MoveNext
 End If
Else
 I = Y
End If
Next I

End Sub






Private Sub Combo1_Change()
Periodomes
End Sub

Private Sub Combo1_Click()
Periodomes

End Sub

Private Sub Command1_Click()
Y = 20000
MSFlexGrid1.Rows = 2
MSFlexGrid1.TextMatrix(1, 0) = ""
MSFlexGrid1.TextMatrix(1, 1) = ""
MSFlexGrid1.TextMatrix(1, 2) = ""

If Not Data1.Recordset.EOF Then
Data1.Recordset.MoveNext
End If
For I = 0 To Y
 If Not Data1.Recordset.EOF Then
  If Data1.Recordset("retirado") = False Then
   Text11.Text = Data1.Recordset("ced")
   Text2.Text = Data1.Recordset("nom")
   Text10.Text = Data1.Recordset("costodiaalimen")
   I = Y
   Cuentadias
   Horastrabajadas
   
   Text12.Text = CInt((Text6.Text) / Horatrab)
   Label21.Caption = CSng(Text10.Text) * CInt(Text12.Text)
   GUARDAR.Visible = True
   Label13.Caption = Diasmes
  Else
   Data1.Recordset.MoveNext
  End If
 Else
  I = Y
  I = Y
  j = MsgBox("Ya se le pagó a todos los trabajadores esta pantalla se cerrará", vbExclamation)
  Unload Me
 End If
Next I
End Sub

Private Sub Form_Activate()
Calendar1.Value = Date
Horatrab = Data6.Recordset("horastrabdia")
Horatar = Data6.Recordset("horastar")
horasman = Data6.Recordset("horasman")


MSFlexGrid1.Cols = 3
MSFlexGrid1.RowHeight(0) = 1000

MSFlexGrid1.ColWidth(0) = 1100
MSFlexGrid1.ColWidth(1) = 1000
MSFlexGrid1.ColWidth(2) = 1000

MSFlexGrid1.TextMatrix(0, 0) = "Fecha"
MSFlexGrid1.TextMatrix(0, 1) = "Horas Trab. Mañana"
MSFlexGrid1.TextMatrix(0, 2) = "Horas Trab. Tarde"

MSFlexGrid1.ColAlignment(0) = 4
MSFlexGrid1.ColAlignment(1) = 4
MSFlexGrid1.ColAlignment(2) = 4
 

If Calendar1.Month = 1 Then
Combo1.Text = "Enero"
End If
If Calendar1.Month = 2 Then
Combo1.Text = "Febrero"
End If
If Calendar1.Month = 3 Then
Combo1.Text = "Marzo"
End If
If Calendar1.Month = 4 Then
Combo1.Text = "Abril"
End If
If Calendar1.Month = 5 Then
Combo1.Text = "Mayo"
End If
If Calendar1.Month = 6 Then
Combo1.Text = "Junio"
End If
If Calendar1.Month = 7 Then
Combo1.Text = "Julio"
End If
If Calendar1.Month = 8 Then
Combo1.Text = "Agosto"
End If
If Calendar1.Month = 9 Then
Combo1.Text = "Septiembre"
End If
If Calendar1.Month = 10 Then
Combo1.Text = "Octubre"
End If
If Calendar1.Month = 11 Then
Combo1.Text = "Noviembre"
End If
If Calendar1.Month = 12 Then
Combo1.Text = "Diciembre"
End If


Data3.Recordset.MoveLast
Label15.Caption = Data3.Recordset("cod") + 1
Label22.Caption = Date
Label5.Caption = 0

Y = 20000
Data1.Recordset.MoveFirst
For u = 0 To Y
 If Not Data1.Recordset.EOF Then
  If Data1.Recordset("retirado") = False Then
   Label5.Caption = Label5.Caption + 1
   Data1.Recordset.MoveNext
  Else
   Data1.Recordset.MoveNext
  End If
 Else
  u = Y
 End If
 Next u

End Sub



Private Sub GUARDAR_Click()
Y = 20000
j = MsgBox("Si los datos introducidos son correctos presione Sí para guardar e Imprimir y continuar con el siguiente trabajador, de lo contrario presione no para verificar", vbYesNo)
If j = vbYes Then
 Data3.Recordset.AddNew
 Data3.Recordset("ced") = Text11.Text
 Data3.Recordset("cod") = Label15.Caption
 Data3.Recordset("fecha") = Label22.Caption
 Data3.Recordset("diastrab") = Label13.Caption
 Data3.Recordset("bsxdia") = CSng(Text10.Text)
 Data3.Recordset("diasmes") = (Text12.Text)
 'Label21.Caption = CSng(Text3.Text)
 Data3.Recordset("totalpagado") = CSng(Label21.Caption)
 Data3.Recordset("mes") = (Label11.Caption)
 Data3.Recordset.Update
 Data3.Refresh
 
 j = MsgBox("¿Desea Imprimir el Recibo de Pago?", vbYesNo)
 If j = vbYes Then
  presentacionpreliminar
 End If
 Label15.Caption = Label15.Caption + 1
 Y = 20000
If Not Data1.Recordset.EOF Then
Data1.Recordset.MoveNext
End If
For I = 0 To Y
 If Not Data1.Recordset.EOF Then
  If Data1.Recordset("retirado") = False Then
   Text11.Text = Data1.Recordset("ced")
   Text2.Text = Data1.Recordset("nom")
   Text10.Text = Data1.Recordset("costodiaalimen")
   MSFlexGrid1.Rows = 2
   MSFlexGrid1.TextMatrix(1, 0) = ""
   MSFlexGrid1.TextMatrix(1, 1) = ""
   MSFlexGrid1.TextMatrix(1, 2) = ""
   I = Y
   Horastrabajadas
   Cuentadias
   Text12.Text = CInt((Text6.Text) / Horatrab)
   Label21.Caption = CSng(Text10.Text) * CInt(Text12.Text)
   GUARDAR.Visible = True
   Label13.Caption = Diasmes
  Else
   Data1.Recordset.MoveNext
  End If
 Else
  I = Y
  j = MsgBox("Ya se le pagó a todos los trabajadores esta pantalla se cerrará", vbExclamation)
  Unload Me
 End If
Next I
 End If


End Sub



Private Sub SALIR_Click()
Unload Me
End Sub

Private Sub SIGUIENTE_Click()
If (Label4.Caption <> "") And (Label8.Caption <> "") Then
Label6.Visible = False
Calendar1.Visible = False
Label11.Caption = Combo1.Text
SIGUIENTE.Visible = False
Frame1.Visible = True
Frame2.Visible = True
Frame6.Visible = False
Command1.Visible = True
SALIR.Visible = True
Y = 20000
Cuentadias
Data1.Recordset.MoveFirst
For I = 0 To Y
   If Data1.Recordset("retirado") = False Then
    Text11.Text = Data1.Recordset("ced")
    Text2.Text = Data1.Recordset("nom")
    Text10.Text = Data1.Recordset("costodiaalimen")
    I = Y
    Frame7.Visible = True
    Horastrabajadas
    
    Text12.Text = CInt((Text6.Text) / Horatrab)
    Label21.Caption = CSng(Text10.Text) * CInt(Text12.Text)
    GUARDAR.Visible = True
    Label13.Caption = Diasmes
   Else
    Data1.Recordset.MoveNext
   End If
   Next I
Else
 j = MsgBox("PRIMERO DEBE ESCOGER EL PERIODO A PAGAR", vbCritical)
 End If
End Sub





