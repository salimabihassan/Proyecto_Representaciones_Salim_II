VERSION 5.00
Object = "{8E27C92E-1264-101C-8A2F-040224009C02}#7.0#0"; "MSCAL.OCX"
Begin VB.Form Form42 
   Caption         =   "Calculo del Salario Semanal para Los Trabajadores"
   ClientHeight    =   10020
   ClientLeft      =   3585
   ClientTop       =   1440
   ClientWidth     =   7935
   LinkTopic       =   "Form42"
   Picture         =   "salario.frx":0000
   ScaleHeight     =   10020
   ScaleWidth      =   7935
   StartUpPosition =   1  'CenterOwner
   Begin MSACAL.Calendar Calendar1 
      Height          =   2415
      Left            =   1920
      TabIndex        =   5
      Top             =   1680
      Width           =   4095
      _Version        =   524288
      _ExtentX        =   7223
      _ExtentY        =   4260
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
         Size            =   8.25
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
   Begin VB.Data Data6 
      Caption         =   "Data6"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\nominacov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   615
      Left            =   0
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "horastrabdia"
      Top             =   0
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox Text15 
      Height          =   375
      Left            =   480
      TabIndex        =   51
      Text            =   "0"
      Top             =   1680
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H8000000E&
      Caption         =   "Siguiente Trabajador"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   1560
      Picture         =   "salario.frx":3724AA
      Style           =   1  'Graphical
      TabIndex        =   50
      ToolTipText     =   "Mostrar Siguiente Registro"
      Top             =   8640
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Data Data5 
      Caption         =   "Data5"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\nominacov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   855
      Left            =   -240
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   1680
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
      Left            =   240
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "asistencia"
      Top             =   1680
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.CommandButton guardar 
      BackColor       =   &H8000000E&
      Caption         =   "Guardar e Imprimir"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   2760
      Picture         =   "salario.frx":3728DC
      Style           =   1  'Graphical
      TabIndex        =   36
      ToolTipText     =   "Imprimir la Consulta Realizada"
      Top             =   8640
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Data Data3 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\nominacov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   855
      Left            =   120
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "sueldo"
      Top             =   1080
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H80000003&
      Caption         =   "Nº Recibo Pago"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   615
      Left            =   1680
      TabIndex        =   34
      Top             =   120
      Width           =   1695
      Begin VB.Label Label15 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Label15"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   60
         TabIndex        =   35
         Top             =   360
         Width           =   1545
      End
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\nominacov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   0
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "prestamo"
      Top             =   1920
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CommandButton SALIR 
      BackColor       =   &H8000000E&
      Caption         =   "Salir"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   4080
      Picture         =   "salario.frx":373F6E
      Style           =   1  'Graphical
      TabIndex        =   24
      ToolTipText     =   "Salir y Volver a la Menú Principal"
      Top             =   8640
      Width           =   1335
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\nominacov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   -240
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "trabajador"
      Top             =   1680
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.CommandButton SIGUIENTE 
      BackColor       =   &H8000000E&
      Caption         =   "Continuar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   4440
      Picture         =   "salario.frx":374670
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Mostrar Siguiente Registro"
      Top             =   5280
      Width           =   1215
   End
   Begin VB.CommandButton modificar 
      BackColor       =   &H8000000E&
      Caption         =   "Corregir"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   1920
      Picture         =   "salario.frx":374AA2
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Modificar Datos del Registro"
      Top             =   5280
      Width           =   1335
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H80000003&
      Caption         =   "Periodo Semanal a Pagar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   1455
      Left            =   3720
      TabIndex        =   8
      Top             =   120
      Width           =   2535
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   960
         TabIndex        =   12
         Top             =   960
         Width           =   1125
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   960
         TabIndex        =   11
         Top             =   480
         Width           =   1245
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Hasta"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   300
         Left            =   240
         TabIndex        =   10
         Top             =   960
         Width           =   555
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Desde"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   300
         Left            =   240
         TabIndex        =   9
         Top             =   480
         Width           =   615
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H80000003&
      Caption         =   "Nº de Trab. Activos"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   615
      Left            =   1560
      TabIndex        =   6
      Top             =   840
      Width           =   2055
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Label5"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   705
         TabIndex        =   7
         Top             =   360
         Width           =   615
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H80000003&
      Caption         =   "Datos Relevantes Identificación"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   1695
      Left            =   1920
      TabIndex        =   0
      Top             =   1800
      Visible         =   0   'False
      Width           =   4095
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
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   1080
         Width           =   2295
      End
      Begin VB.TextBox Text11 
         Height          =   375
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   480
         Width           =   1335
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nombre"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   240
         TabIndex        =   4
         Top             =   1080
         Width           =   765
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cédula"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   240
         TabIndex        =   3
         Top             =   480
         Width           =   645
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H80000003&
      Caption         =   "Datos Relevantes Sueldo"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   3975
      Left            =   360
      TabIndex        =   16
      Top             =   3600
      Visible         =   0   'False
      Width           =   7215
      Begin VB.TextBox Text5 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   390
         Left            =   5880
         Locked          =   -1  'True
         TabIndex        =   48
         Text            =   "0"
         Top             =   2760
         Width           =   1095
      End
      Begin VB.TextBox Text14 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   390
         Left            =   3600
         Locked          =   -1  'True
         TabIndex        =   43
         Text            =   "0"
         Top             =   2760
         Width           =   1095
      End
      Begin VB.TextBox Text13 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   390
         Left            =   3600
         Locked          =   -1  'True
         TabIndex        =   41
         Text            =   "0"
         Top             =   2040
         Width           =   1095
      End
      Begin VB.TextBox Text12 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   390
         Left            =   3600
         Locked          =   -1  'True
         TabIndex        =   39
         Text            =   "0"
         Top             =   1320
         Width           =   1095
      End
      Begin VB.TextBox Text6 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   390
         Left            =   3600
         Locked          =   -1  'True
         TabIndex        =   37
         Text            =   "0"
         Top             =   600
         Width           =   1095
      End
      Begin VB.CheckBox Check3 
         BackColor       =   &H80000003&
         Caption         =   "Descontar Prestamo"
         Height          =   375
         Left            =   4920
         TabIndex        =   33
         Top             =   480
         Width           =   1815
      End
      Begin VB.CheckBox Check2 
         BackColor       =   &H80000003&
         Caption         =   "Aplicar Deducciones"
         Height          =   375
         Left            =   360
         TabIndex        =   32
         Top             =   480
         Width           =   1815
      End
      Begin VB.CheckBox Check1 
         BackColor       =   &H80000003&
         Caption         =   "LPH"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   31
         Top             =   2400
         Width           =   735
      End
      Begin VB.TextBox Text4 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   390
         Left            =   2520
         Locked          =   -1  'True
         TabIndex        =   29
         Top             =   3360
         Width           =   1335
      End
      Begin VB.TextBox Text3 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   390
         Left            =   5880
         Locked          =   -1  'True
         TabIndex        =   27
         Text            =   "0"
         Top             =   1560
         Width           =   1095
      End
      Begin VB.TextBox Text1 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   390
         Left            =   5880
         Locked          =   -1  'True
         TabIndex        =   25
         Text            =   "0"
         Top             =   960
         Width           =   1095
      End
      Begin VB.TextBox Text7 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   390
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   20
         Text            =   "0"
         Top             =   2400
         Width           =   1095
      End
      Begin VB.TextBox Text8 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   390
         Left            =   1080
         Locked          =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   19
         Top             =   1920
         Width           =   1095
      End
      Begin VB.TextBox Text9 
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
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   18
         Top             =   1440
         Width           =   1095
      End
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
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   17
         Top             =   960
         Width           =   1095
      End
      Begin VB.Label Label23 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Bs x Horas Extras"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   510
         Left            =   4800
         TabIndex        =   49
         Top             =   2640
         Width           =   1125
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
         ForeColor       =   &H80000006&
         Height          =   330
         Left            =   4200
         TabIndex        =   46
         Top             =   3360
         Width           =   1410
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   420
         Left            =   5760
         TabIndex        =   45
         Top             =   3240
         Width           =   75
      End
      Begin VB.Label Label20 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Horas Extras"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   510
         Left            =   2520
         TabIndex        =   44
         Top             =   2640
         Width           =   1125
      End
      Begin VB.Label Label19 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Bs x Horas Descont."
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   630
         Left            =   2280
         TabIndex        =   42
         Top             =   1920
         Width           =   1365
      End
      Begin VB.Label Label18 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Horas Descont."
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   510
         Left            =   2520
         TabIndex        =   40
         Top             =   1200
         Width           =   1005
      End
      Begin VB.Label Label17 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Horas Trab. Sem."
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   510
         Left            =   2520
         TabIndex        =   38
         Top             =   480
         Width           =   1005
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Deducciones"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   720
         TabIndex        =   30
         Top             =   3360
         Width           =   1710
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cuota Nº"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   4920
         TabIndex        =   28
         Top             =   1560
         Width           =   810
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Prestamo"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   4920
         TabIndex        =   26
         Top             =   960
         Width           =   855
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "SPF"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   360
         TabIndex        =   23
         Top             =   1920
         Width           =   360
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sueldo"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   360
         TabIndex        =   22
         Top             =   960
         Width           =   645
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "IVSS"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   360
         TabIndex        =   21
         Top             =   1440
         Width           =   465
      End
   End
   Begin VB.Label Label22 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label5"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   6720
      TabIndex        =   47
      Top             =   240
      Width           =   615
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Escoja la Fecha del Inicio del Periodo a Pagar con un doble click sobre el dia"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000006&
      Height          =   810
      Left            =   1440
      TabIndex        =   13
      Top             =   4440
      Width           =   4935
   End
End
Attribute VB_Name = "Form42"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Deduc As Single
Dim pres As Single
Dim Horastrabsem As Single
Dim horastrabsem2 As Single
Dim Horasextra As Single
Dim Costohora As Single
Dim horastrabdia As Single
Dim horasman As Single
Dim horastar As Single
Dim Report As New CrystalReport12
Dim A As Integer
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
    
    Data5.RecordSource = "SELECT sueldo.cod, sueldo.ced, trabajador.nom, sueldo.periodo, sueldo.fecha, sueldo.toldev, sueldo.totdeduc, trabajador.ivss, trabajador.spf, trabajador.lph, sueldo.cuotapres, sueldo.nrocuota, sueldo.netpaga, sueldo.horastrabsem, sueldo.horasnotrab, sueldo.bshorasnotrab, sueldo.costohora FROM sueldo INNER JOIN trabajador ON sueldo.ced = trabajador.ced Where sueldo.cod = " + Form42.Label15.Caption
    Data5.Refresh
   
    
        
    
    Set Report = Nothing
    'Report.PrinterSetup Me.hWnd
    
        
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

Private Sub Check1_Click()

If (Text4.Text <> 0) Then
 If Check1.Value = 1 Then
  Text7.Text = Data1.Recordset("LPH")
  Deduc = CSng(Text7.Text) + Deduc
  Text4.Text = Deduc
  Label21.Caption = CSng(Text10.Text) - Deduc
 Else
  Deduc = Deduc - CSng(Text7.Text)
  If Deduc < 0.001 Then
  Deduc = 0
 End If
  Text4.Text = Deduc
  Label21.Caption = CSng(Text10.Text) - Deduc
  Text7.Text = 0
 End If
End If
End Sub

Private Sub Check2_Click()
If (Text9.Text <> "") And (Text8.Text <> "") Then
 If Check2.Value = 1 Then
  Deduc = Deduc + CSng(Text9.Text) + CSng(Text8.Text)
  Text4.Text = Deduc
  Label21.Caption = CSng(Text10.Text) - Deduc
 Else
  Deduc = Deduc - CSng(Text9.Text)
  Deduc = Deduc - CSng(Text8.Text)
  Check1.Value = 0
  If Deduc > 0.001 Then
   Text4.Text = Deduc
  Else
   Text4.Text = 0
   Deduc = 0
  End If
  Label21.Caption = CSng(Text10.Text) - Deduc
 End If
End If
End Sub

Private Sub Check3_Click()

If Check3.Value = 1 Then
 Data2.Recordset.MoveFirst
 Y = 20000
 For I = 0 To Y
  If Not Data2.Recordset.EOF Then
  If Data2.Recordset("ced") = Text11.Text Then
   If Data2.Recordset("cancelado") = False Then
    Text1.Text = Data2.Recordset("cuotabs")
    Text3.Text = Data2.Recordset("nrocuota") + 1
    pres = CSng(Text1.Text) * CSng(Text3.Text)
    If pres > Data2.Recordset("cant") Then
    Text1.Text = CSng(pres - Data2.Recordset("cant"))
    End If
    
    Text15.Text = Data2.Recordset("codpres")
    I = Y
    Deduc = Deduc + CSng(Text1.Text)
    Text4.Text = Deduc
    Label21.Caption = CSng(Text10.Text) - Deduc
   Else
    Data2.Recordset.MoveNext
   End If
  Else
   Data2.Recordset.MoveNext
  End If
  Else
   I = Y
   Check3.Value = 0
  
  End If
 Next I
Else
 Deduc = Deduc - CSng(Text1.Text)
 If Deduc < 0 Then
  Deduc = 0
 End If
 Text4.Text = Deduc
 Label21.Caption = CSng(Text10.Text) - Deduc
 Text1.Text = 0
 Text3.Text = 0
 
End If
End Sub



Private Sub Command1_Click()
Y = 20000
j = MsgBox("Esta Seguro que desea pasar el Proximo trabajador,Sin Guardar ni Imprimir", vbYesNo)
If j = vbYes Then

  Deduc = 0
  Horastrabsem = 0
  Horasextra = 0
  Costohora = 0
  Check3.Value = 0
  Label21.Caption = 0
  Data1.Recordset.MoveNext
  
  For I = 0 To Y
   If Not Data1.Recordset.EOF Then
   If (Data1.Recordset("retirado")) = False Then
    Text11.Text = Data1.Recordset("ced")
    Text2.Text = Data1.Recordset("nom")
    Text10.Text = Data1.Recordset("salario")
    Text9.Text = Data1.Recordset("ivss")
    Text8.Text = Data1.Recordset("spf")
    If Check2.Value = 1 Then
    Deduc = CSng(Text9.Text) + CSng(Text8.Text)
    Text4.Text = Deduc
    End If
    Label21.Caption = CSng(Text10.Text) - Deduc
    I = Y
    SALIR.Visible = False
    Horastrabajadas
    horastrabsem2 = horastrabdia * 5
    Text12.Text = CSng(horastrabsem2) - CSng(Text6.Text)
    Costohora = CSng((CSng(Text10.Text) / 7) / horastrabdia)
    Text5.Text = ((((CSng(Costohora) * 50) / 100) + Costohora) * CSng(Text14.Text))
    Text13.Text = CSng(Text12.Text) * Costohora
    Deduc = Deduc + CSng(Text13.Text)
    GUARDAR.Visible = True
    Text4.Text = Deduc
    If Check1.Value = 1 Then
     Text7.Text = Data1.Recordset("LPH")
     Deduc = CSng(Text7.Text) + Deduc
     Text4.Text = Deduc
    End If
    Label21.Caption = CSng(Text10.Text) - Deduc
   Else
    Data1.Recordset.MoveNext
   End If
   Else
    I = Y
    j = MsgBox("Ya se realizó el pago de todos los Trabajadores, Esta Pantalla se Cerrará, Gracias", vbExclamation)
    Unload Me
    End If
   Next I

 
 End If

End Sub



Private Sub GUARDAR_Click()
Y = 20000
j = MsgBox("Si los datos introducidos son correctos presione Sí para guardar e Imprimir y continuar con el siguiente trabajador, de lo contrario presione no para verificar y corregir", vbYesNo)
If j = vbYes Then
 Data3.Recordset.AddNew
 Data3.Recordset("ced") = Text11.Text
 Data3.Recordset("cod") = Label15.Caption
 Data3.Recordset("fecha") = Label22.Caption
 Data3.Recordset("periodo") = (Label4.Caption) & (" - ") & (Label8.Caption)
 Data3.Recordset("toldev") = CSng(Text10.Text)
 Data3.Recordset("totdeduc") = CSng(Text4.Text)
 Data3.Recordset("netpaga") = CSng(Label21.Caption)
 Data3.Recordset("cuotapres") = CSng(Text1.Text)
 Data3.Recordset("codpres") = (Text15.Text)
 Data3.Recordset("nrocuota") = CSng(Text3.Text)
 Data3.Recordset("horastrabsem") = CSng(Text6.Text)
 Data3.Recordset("horasnotrab") = CSng(Text12.Text)
 Data3.Recordset("bshorasnotrab") = CSng(Text13.Text)
 Data3.Recordset("costohora") = Costohora
 Data3.Recordset.Update
 Data3.Refresh
 If Check3.Value = 1 Then
 If Data2.Recordset("totalcuota") = Text3.Text Then
  Data2.Recordset.Edit
  Data2.Recordset("nrocuota") = Text3.Text
  Data2.Recordset("cancelado") = True
  Data2.Recordset.Update
  Data2.Refresh
 Else
  Data2.Recordset.Edit
  Data2.Recordset("nrocuota") = Text3.Text
  Data2.Recordset.Update
  Data2.Refresh
 End If
 End If
 j = MsgBox("¿Desea Imprimir el Recibo de Pago?", vbYesNo)
 If j = vbYes Then
  presentacionpreliminar
 End If
 Label15.Caption = Label15.Caption + 1
  Deduc = 0
  Horastrabsem = 0
  Horasextra = 0
  Costohora = 0
  Check3.Value = 0
  Label21.Caption = 0
  Data1.Recordset.MoveNext
  
  For I = 0 To Y
   If Not Data1.Recordset.EOF Then
   If (Data1.Recordset("retirado")) = False Then
    Text11.Text = Data1.Recordset("ced")
    Text2.Text = Data1.Recordset("nom")
    Text10.Text = Data1.Recordset("salario")
    Text9.Text = Data1.Recordset("ivss")
    Text8.Text = Data1.Recordset("spf")
    If Check2.Value = 1 Then
    Deduc = CSng(Text9.Text) + CSng(Text8.Text)
    Text4.Text = Deduc
    End If
    Label21.Caption = CSng(Text10.Text) - Deduc
    I = Y
    
    Horastrabajadas
    horastrabsem2 = horastrabdia * 5
    Text12.Text = CSng(horastrabsem2) - CSng(Text6.Text)
    
    Costohora = CSng((CSng(Text10.Text) / 7) / horastrabdia)
    Text5.Text = ((((CSng(Costohora) * 50) / 100) + Costohora) * CSng(Text14.Text))
    Text13.Text = CSng(Text12.Text) * Costohora
    Deduc = Deduc + CSng(Text13.Text)
    GUARDAR.Visible = True
    Text4.Text = Deduc
    If Check1.Value = 1 Then
     Text7.Text = Data1.Recordset("LPH")
     Deduc = CSng(Text7.Text) + Deduc
     Text4.Text = Deduc
    End If
    Label21.Caption = CSng(Text10.Text) - Deduc
   Else
    Data1.Recordset.MoveNext
   End If
   Else
    I = Y
    j = MsgBox("Ya se realizó el pago de todos los Trabajadores, Esta Pantalla se Cerrará, Gracias", vbExclamation)
    Unload Me
    End If
   Next I

 
 End If

End Sub

Private Sub modificar_Click()
Label4.Caption = ""
Label8.Caption = ""
Label6.Caption = "Escoja la Fecha del Inicio del Periodo a Pagar con un doble click sobre el dia"
End Sub


Private Sub SALIR_Click()
Unload Me
End Sub

Private Sub SIGUIENTE_Click()
If (Label4.Caption <> "") And (Label8.Caption <> "") Then
Label6.Visible = False
Calendar1.Visible = False
modificar.Visible = False
SIGUIENTE.Visible = False
Frame1.Visible = True
Frame2.Visible = True
Command1.Visible = True
SALIR.Visible = True
Y = 20000
Data1.Recordset.MoveFirst
For I = 0 To Y
   If (Data1.Recordset("retirado")) = False Then
    Text11.Text = Data1.Recordset("ced")
    Text2.Text = Data1.Recordset("nom")
    Text10.Text = Data1.Recordset("salario")
    Text9.Text = Data1.Recordset("ivss")
    Text8.Text = Data1.Recordset("spf")
    Deduc = CSng(Text9.Text) + CSng(Text8.Text)
    Text4.Text = Deduc
    Label21.Caption = CSng(Text10.Text) - Deduc
    I = Y
    
    Horastrabajadas
    
    horastrabsem2 = horastrabdia * 5
    Text12.Text = CSng(horastrabsem2) - CSng(Text6.Text)
    Costohora = CSng((CSng(Text10.Text) / 7) / horastrabdia)
    Text5.Text = ((((CSng(Costohora) * 50) / 100) + Costohora) * CSng(Text14.Text))
    Text13.Text = CSng(Text12.Text) * Costohora
    Deduc = Deduc + CSng(Text13.Text)
    Label21.Caption = CSng(Text10.Text) - Deduc
    GUARDAR.Visible = True
   Else
    Data1.Recordset.MoveNext
   End If
   Next I
Else
 j = MsgBox("PRIMERO DEBE ESCOGER EL PERIODO A PAGAR", vbCritical)
 End If
End Sub
Private Sub Horastrabajadas()
Text6.Text = 0
Y = 20000
Horastrabsem = 0
Horasextra = 0
Data4.Recordset.MoveFirst
For I = 0 To Y
If Not Data4.Recordset.EOF Then
 If Data4.Recordset("ced") = Text11.Text Then
  If (Data4.Recordset("fecha") >= CDate(Label4.Caption)) And (Data4.Recordset("fecha") <= CDate(Label8.Caption)) Then
   Horastrabsem = Horastrabsem + Data4.Recordset("horatrabman") + Data4.Recordset("horatrabtar")
   Text6.Text = Horastrabsem
   Horasextra = Horasextra + Data4.Recordset("horaextra")
   Text14.Text = Horasextra
   Data4.Recordset.MoveNext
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

Private Sub Form_Activate()
Calendar1.Value = Date
Check2.Value = 1
horastrabdia = Data6.Recordset("horastrabdia")
horasman = Data6.Recordset("horasman")
horastar = Data6.Recordset("horastar")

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




