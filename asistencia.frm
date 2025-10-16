VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{8E27C92E-1264-101C-8A2F-040224009C02}#7.0#0"; "MSCAL.OCX"
Begin VB.Form Form41 
   Caption         =   "Asistencia Diaria de los Trabajadores"
   ClientHeight    =   9540
   ClientLeft      =   3096
   ClientTop       =   1332
   ClientWidth     =   11484
   ForeColor       =   &H8000000D&
   LinkTopic       =   "Form41"
   Picture         =   "asistencia.frx":0000
   ScaleHeight     =   9540
   ScaleWidth      =   11484
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Justi 
      BackColor       =   &H8000000E&
      Caption         =   "Dia Justificado"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   5160
      Picture         =   "asistencia.frx":3724AA
      Style           =   1  'Graphical
      TabIndex        =   31
      ToolTipText     =   "Modificar Datos del Registro"
      Top             =   7440
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Data Data4 
      Caption         =   "Data4"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\nominacov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   0
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "horastrabdia"
      Top             =   0
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H80000003&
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
      Height          =   2175
      Left            =   7680
      TabIndex        =   29
      Top             =   120
      Width           =   3735
      Begin MSACAL.Calendar Calendar1 
         Height          =   2172
         Left            =   0
         TabIndex        =   30
         Top             =   0
         Width           =   3732
         _Version        =   524288
         _ExtentX        =   6583
         _ExtentY        =   3831
         _StockProps     =   1
         BackColor       =   -2147483645
         Year            =   2012
         Month           =   4
         Day             =   18
         DayLength       =   1
         MonthLength     =   1
         DayFontColor    =   0
         FirstDay        =   1
         GridCellEffect  =   1
         GridFontColor   =   10485760
         GridLinesColor  =   -2147483632
         ShowDateSelectors=   -1  'True
         ShowDays        =   -1  'True
         ShowHorizontalGrid=   -1  'True
         ShowTitle       =   -1  'True
         ShowVerticalGrid=   -1  'True
         TitleFontColor  =   10485760
         ValueIsNull     =   0   'False
         BeginProperty DayFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.4
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty GridFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.4
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty TitleFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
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
      Height          =   1695
      Left            =   3360
      TabIndex        =   22
      Top             =   2640
      Visible         =   0   'False
      Width           =   4095
      Begin VB.TextBox Text11 
         Height          =   375
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   24
         Top             =   480
         Width           =   1335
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
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   23
         Top             =   1080
         Width           =   2295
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
         TabIndex        =   26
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
         Left            =   240
         TabIndex        =   25
         Top             =   1080
         Width           =   765
      End
   End
   Begin VB.CommandButton Feriado 
      BackColor       =   &H8000000E&
      Caption         =   "Dia Feriado"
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
      Picture         =   "asistencia.frx":3728DC
      Style           =   1  'Graphical
      TabIndex        =   20
      ToolTipText     =   "Modificar Datos del Registro"
      Top             =   2520
      Width           =   1575
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\nominacov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   960
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "asistencia"
      Top             =   960
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H80000002&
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
      TabIndex        =   18
      Top             =   0
      Width           =   2055
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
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
         Left            =   0
         TabIndex        =   19
         Top             =   360
         Width           =   2025
      End
   End
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   1680
      Top             =   0
   End
   Begin VB.CommandButton EMPEZAR 
      BackColor       =   &H8000000E&
      Caption         =   "Empezar"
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
      Left            =   5280
      Picture         =   "asistencia.frx":373A70
      Style           =   1  'Graphical
      TabIndex        =   17
      ToolTipText     =   "Agregar Nuevo Registro"
      Top             =   2520
      Width           =   1575
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H80000003&
      Caption         =   "Fecha a Registrar para la Asistencia Diaria"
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
      Height          =   1455
      Left            =   3360
      TabIndex        =   12
      Top             =   960
      Width           =   4095
      Begin VB.OptionButton optcredito 
         BackColor       =   &H80000003&
         Caption         =   "Otra Fecha"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2040
         Picture         =   "asistencia.frx":374544
         TabIndex        =   14
         Top             =   480
         Width           =   1332
      End
      Begin VB.OptionButton optcontado 
         BackColor       =   &H80000003&
         Caption         =   "Hoy"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   720
         Picture         =   "asistencia.frx":377AF6
         TabIndex        =   13
         Top             =   480
         Width           =   852
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         Height          =   375
         Left            =   1800
         TabIndex        =   15
         Top             =   840
         Width           =   1215
         _ExtentX        =   2138
         _ExtentY        =   656
         _Version        =   393216
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "99/99/9999"
         PromptChar      =   "_"
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha"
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
         Height          =   315
         Left            =   960
         TabIndex        =   16
         Top             =   840
         Width           =   615
      End
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\nominacov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   372
      Left            =   600
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "trabajador"
      Top             =   1440
      Visible         =   0   'False
      Width           =   1710
   End
   Begin VB.Data Data3 
      Caption         =   "Data3"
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
      RecordSource    =   ""
      Top             =   120
      Visible         =   0   'False
      Width           =   1335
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
      Height          =   975
      Left            =   5520
      Picture         =   "asistencia.frx":37B0A8
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Salir y Volver a la Menú Principal"
      Top             =   8400
      Width           =   1095
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H80000003&
      Caption         =   "Datos para la Asistencia"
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
      Height          =   2895
      Left            =   3960
      TabIndex        =   4
      Top             =   4440
      Visible         =   0   'False
      Width           =   2895
      Begin VB.TextBox Text8 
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
         Left            =   1440
         ScrollBars      =   2  'Vertical
         TabIndex        =   7
         Top             =   2160
         Width           =   735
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
         Left            =   1440
         TabIndex        =   6
         Top             =   1440
         Width           =   735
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
         Left            =   1440
         TabIndex        =   5
         Top             =   720
         Width           =   735
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Horas Extras"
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
         Left            =   120
         TabIndex        =   10
         Top             =   2160
         Width           =   1140
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Horas Trab. Mañana"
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
         Left            =   240
         TabIndex        =   9
         Top             =   600
         Width           =   1170
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Horas Trab. Tarde"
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
         Left            =   240
         TabIndex        =   8
         Top             =   1320
         Width           =   1200
      End
   End
   Begin VB.CommandButton asistencia 
      BackColor       =   &H8000000E&
      Caption         =   "Listo"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.4
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   3480
      Picture         =   "asistencia.frx":37B7AA
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Mostrar Siguiente Registro"
      Top             =   7440
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.CommandButton atras 
      BackColor       =   &H80000005&
      Caption         =   "Atrás"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   120
      Picture         =   "asistencia.frx":37BC82
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Volver a Empezar el Proceso, Empezar una Factura para otro Cliente"
      Top             =   8400
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox Text1 
      Height          =   495
      Left            =   240
      TabIndex        =   1
      Text            =   "0"
      Top             =   960
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton GUARDAR 
      BackColor       =   &H8000000E&
      Caption         =   "Guardar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.4
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   4560
      Picture         =   "asistencia.frx":37C0B4
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Guardar el Regstro"
      Top             =   8400
      Visible         =   0   'False
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Bindings        =   "asistencia.frx":37CB88
      Height          =   4815
      Left            =   600
      TabIndex        =   21
      Top             =   2640
      Visible         =   0   'False
      Width           =   10215
      _ExtentX        =   18013
      _ExtentY        =   8488
      _Version        =   393216
      FixedCols       =   0
      BackColorBkg    =   -2147483645
      WordWrap        =   -1  'True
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
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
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
      Left            =   3000
      TabIndex        =   28
      Top             =   120
      Width           =   585
   End
   Begin VB.Label Label11 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Sí desea modificar alguno de los datos de este cuadro, haga dobleclick o enter sobre la fila que desea modificar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   690
      Left            =   1200
      TabIndex        =   27
      Top             =   7680
      Visible         =   0   'False
      Width           =   9255
   End
End
Attribute VB_Name = "Form41"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim año As String
Dim mes As String
Dim cod As String
Dim cod2 As String
Dim añoe As Integer
Dim añoo As Integer
Dim diae As String
Dim mese As String
Dim fecha1 As Date
Dim prueba As String
Dim prueba1 As String
Dim Entre As String
Dim error As Integer
Dim Sifra As String
Dim rc As Integer
Dim F As Integer
Dim guardado As Boolean
Dim cambio As Boolean
Dim MAYOR As String
Dim dig2 As Integer
Dim pto As String
Dim horastrabdia As Single
Dim horasman As Single
Dim horastar As Single

Private Sub pruebafecha()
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
   EMPEZAR.Enabled = False
   MaskEdBox1.SetFocus
  End If
 Else
  error = 1
  j = MsgBox("Verifique la Fecha porque los 2 primeros digitos de este campo corresponde al dia y no debe estar vacio, DD/MM/AAAA", vbCritical)
  EMPEZAR.Enabled = False
  MaskEdBox1.SetFocus
 
 End If
 
 If mese <> "  " Then
  If mese > 12 Or mese = 0 Then
   j = MsgBox("Verifique la Fecha porque los digitos correspondientes al mes no debe ser mayor a 12 ni menor que 1, DD/MM/AAAA", vbCritical)
   EMPEZAR.Enabled = False
   MaskEdBox1.SetFocus
   error = 1
  End If
 Else
  j = MsgBox("Verifique la Fecha porque los 2 digitos correspondientes al mes no debe estar vacio, DD/MM/AAAA", vbCritical)
  EMPEZAR.Enabled = False
  MaskEdBox1.SetFocus
  error = 1
 End If
 
 
 If prueba > año Then
  j = MsgBox("Verifique la Fecha porque los 4 digitos correspondientes al año no coinciden, ya que el año de ingreso no puede ser mayor que el presente año", vbCritical)
  EMPEZAR.Enabled = False
  MaskEdBox1.SetFocus
  error = 1
 End If
 
 
 Else
  j = MsgBox("Verifique la Fecha porque este campo no debe estar vacio, DD/MM/AAAA", vbCritical)
  EMPEZAR.Enabled = False
  MaskEdBox1.SetFocus
  error = 1
  EMPEZAR.Enabled = False
  End If
Exit Sub
manejar:
    Select Case Err.Number
        Case Is = 13
         MsgBox "Este Campo Fecha no Puede tener espacios Vacios, el Formato es 2 digitos para el Dia, 2 para el mes y 4 para el año, DD/MM/AAAA!, los digitos menor de 10 se rellenan con cero (0), Ej. 02/05/2011 ", vbExclamation, "SISTEMA"
         EMPEZAR.Enabled = False
         MaskEdBox1.SetFocus
        
        Case Else
         MsgBox Err.Description
    End Select

End Sub


Private Sub asistencia_Click()
Frame1.Visible = False
Frame2.Visible = False
GUARDAR.Visible = True
SALIR.Visible = True

MSFlexGrid1.Visible = True
h = 200000
io = 0
For I = 0 To h
If MSFlexGrid1.TextMatrix(io, 0) = Text11.Text Then
 MSFlexGrid1.TextMatrix(io, 1) = Text2.Text
 MSFlexGrid1.TextMatrix(io, 2) = Text10.Text
 MSFlexGrid1.TextMatrix(io, 3) = Text9.Text
 MSFlexGrid1.TextMatrix(io, 4) = Text8.Text
 I = h
 cambio = True
Else
 io = io + 1
End If
Next I
asistencia.Visible = False
Label11.Visible = True
MSFlexGrid1.SetFocus
Justi.Visible = False
End Sub
Private Sub atras_Click()
If cambio = True Then
 If guardado = False Then
  j = MsgBox("¿Desea introducir otra fecha sin guardar los cambios realizados?", vbYesNo)
  If j = vbYes Then
   MSFlexGrid1.Visible = False
   atras.Visible = False
   Frame3.Enabled = True
   Frame5.Enabled = True
   EMPEZAR.Visible = True
   Feriado.Visible = True
   optcredito.SetFocus
   GUARDAR.Visible = False
   Label11.Visible = False
  End If
 End If
Else
 j = MsgBox("¿Desea introducir otra fecha?", vbYesNo)
 If j = vbYes Then
  MSFlexGrid1.Visible = False
  atras.Visible = False
  Frame3.Enabled = True
  Frame5.Enabled = True
  EMPEZAR.Visible = True
  Feriado.Visible = True
  GUARDAR.Visible = False
  optcredito.SetFocus
  Label11.Visible = False
 End If
End If
End Sub





Private Sub Calendar1_DblClick()
MaskEdBox1.Text = Calendar1.Value
End Sub

Private Sub EMPEZAR_Click()
Text1.Text = 0
Y = 20000
If MaskEdBox1.Text = "__/__/____" Then
 optcredito.Value = True
 MaskEdBox1.SetFocus
Else
 pruebafecha
 If error = 0 Then
  Frame5.Enabled = False
 
  Data2.Recordset.MoveFirst
  rc = 0
  For Z = 0 To Y
   If Not Data2.Recordset.EOF Then
    If Data2.Recordset("fecha") = CDate(MaskEdBox1.Text) Then
     rc = rc + 1
     Data2.Recordset.MoveNext
    Else
     Data2.Recordset.MoveNext
    End If
   Else
    Z = Y
   End If
  Next Z
  cambio = False
  guardado = False
  Calendar1.Value = MaskEdBox1.Text
  Frame3.Enabled = False
  atras.Visible = True
  GUARDAR.Visible = True
  SALIR.Visible = True
  If (rc > 0) And (rc <= Label5.Caption) Then
   j = MsgBox("Con esta fecha ya Fue Registrado todos los Trabajadores", vbCritical)
   fecha1 = CDate(MaskEdBox1.Text)
   Feriado.Visible = False
   EMPEZAR.Visible = False
   Label11.Visible = True
   Text1.Text = 1
   
   MSFlexGrid1.Visible = True
   MSFlexGrid1.Cols = 6
   MSFlexGrid1.RowHeight(0) = 700
   
   h = 200000
 MSFlexGrid1.ColWidth(0) = 1500
  MSFlexGrid1.ColWidth(1) = 4000
  MSFlexGrid1.ColWidth(2) = 1500
  MSFlexGrid1.ColWidth(3) = 1500
  MSFlexGrid1.ColWidth(4) = 1500
  MSFlexGrid1.ColWidth(5) = 1100




MSFlexGrid1.TextMatrix(0, 0) = "Cédula"
MSFlexGrid1.TextMatrix(0, 1) = "Nombre y Apellido"
MSFlexGrid1.TextMatrix(0, 2) = "Horas Trab. Mañana"
MSFlexGrid1.TextMatrix(0, 3) = "Horas Trab. Tarde"
MSFlexGrid1.TextMatrix(0, 4) = "Horas Trab. Extras"
MSFlexGrid1.TextMatrix(0, 5) = "Dia Justificado"

MSFlexGrid1.ColAlignment(0) = 4
MSFlexGrid1.ColAlignment(1) = 4
MSFlexGrid1.ColAlignment(2) = 4
MSFlexGrid1.ColAlignment(3) = 4
MSFlexGrid1.ColAlignment(4) = 4
MSFlexGrid1.ColAlignment(5) = 4
 
 Data2.Recordset.MoveFirst
 io = 1
   For I = 0 To h
   If Not Data2.Recordset.EOF Then
   If Data2.Recordset("fecha") = fecha1 Then
   MSFlexGrid1.Rows = io + 1
  
   MSFlexGrid1.TextMatrix(io, 0) = Data2.Recordset("ced")
   X = "(ced='" + MSFlexGrid1.TextMatrix(io, 0) + "')"
   Data1.Recordset.FindFirst X
   If Not (Data1.Recordset.NoMatch) Then
    MSFlexGrid1.TextMatrix(io, 1) = Data1.Recordset("nom")
    End If
    
    MSFlexGrid1.TextMatrix(io, 2) = Data2.Recordset("horatrabman")
    MSFlexGrid1.TextMatrix(io, 3) = Data2.Recordset("horatrabtar")
    MSFlexGrid1.TextMatrix(io, 4) = Data2.Recordset("horaextra")
    MSFlexGrid1.TextMatrix(io, 5) = Data2.Recordset("diajusti")
    
    io = io + 1
    If Not Data2.Recordset.EOF Then
    Data2.Recordset.MoveNext
    Else
    I = h
    End If
   Else
    Data2.Recordset.MoveNext
    End If
    Else
    I = h
    End If
    Next I

   MSFlexGrid1.SetFocus
   
   
   
   'MaskEdBox1.Enabled = True
   'optcredito.Value = False
   'optcontado.Value = False
  Else
   cambio = False
  guardado = False
  MSFlexGrid1.Visible = True
   Data3.RecordSource = "SELECT trabajador.ced, trabajador.nom FROM trabajador where trabajador.retirado=false"
   Data3.Refresh
   
   Feriado.Visible = False
   EMPEZAR.Visible = False
   Label11.Visible = True
   Text1.Text = 0
   MSFlexGrid1.Visible = True
   MSFlexGrid1.Cols = 6
   MSFlexGrid1.RowHeight(0) = 700
   
   h = 200000
  MSFlexGrid1.ColWidth(0) = 1500
  MSFlexGrid1.ColWidth(1) = 4000
  MSFlexGrid1.ColWidth(2) = 1500
  MSFlexGrid1.ColWidth(3) = 1500
  MSFlexGrid1.ColWidth(4) = 1500
  MSFlexGrid1.ColWidth(5) = 1100




MSFlexGrid1.TextMatrix(0, 0) = "Cédula"
MSFlexGrid1.TextMatrix(0, 1) = "Nombre y Apellido"
MSFlexGrid1.TextMatrix(0, 2) = "Horas Trab. Mañana"
MSFlexGrid1.TextMatrix(0, 3) = "Horas Trab. Tarde"
MSFlexGrid1.TextMatrix(0, 4) = "Horas Trab. Extras"
MSFlexGrid1.TextMatrix(0, 5) = "Dia Justificado"

MSFlexGrid1.ColAlignment(0) = 4
MSFlexGrid1.ColAlignment(1) = 4
MSFlexGrid1.ColAlignment(2) = 4
MSFlexGrid1.ColAlignment(3) = 4
MSFlexGrid1.ColAlignment(4) = 4
MSFlexGrid1.ColAlignment(5) = 4
 
 Data2.Recordset.MoveFirst
 io = 1
   For I = 0 To h
    If io < MSFlexGrid1.Rows Then
  
    MSFlexGrid1.TextMatrix(io, 2) = horasman
    MSFlexGrid1.TextMatrix(io, 3) = horastar
    MSFlexGrid1.TextMatrix(io, 4) = "0"
    io = io + 1
    Else
    I = h
    End If
   Next I

   MSFlexGrid1.SetFocus
   EMPEZAR.Visible = False
   
  
   Feriado.Visible = False
   
    SALIR.Visible = False
  End If
 End If
End If
End Sub

Private Sub Feriado_Click()
Y = 20000
If MaskEdBox1.Text = "__/__/____" Then
 optcredito.Value = True
 MaskEdBox1.SetFocus
Else
 pruebafecha
 If error = 0 Then
  Data2.Recordset.MoveFirst
  rc = 0
  For Z = 0 To Y
   If Not Data2.Recordset.EOF Then
    If Data2.Recordset("fecha") = MaskEdBox1.Text Then
     rc = rc + 1
     Data2.Recordset.MoveNext
    Else
     Data2.Recordset.MoveNext
    End If
   Else
    Z = Y
   End If
  Next Z
  If (rc > 0) And (rc <= Label5.Caption) Then
   j = MsgBox("Con esta fecha ya Fue Registrado todos los Trabajadores", vbCritical)
   MaskEdBox1.Enabled = True
   optcredito.Value = False
   optcontado.Value = False
  Else
   j = MsgBox("¿Está Seguro que desea colocar esta fecha como Dia Feriado?", vbYesNo)
   If j = vbYes Then
    Data1.Recordset.MoveFirst
    For I = 0 To Y
     If Not Data1.Recordset.EOF Then
      If Data1.Recordset("retirado") = False Then
       Data2.Recordset.AddNew
       Data2.Recordset("ced") = Data1.Recordset("ced")
       Data2.Recordset("horatrabman") = horasman
       Data2.Recordset("horatrabtar") = horastar
       Data2.Recordset("horaextra") = 0
       Data2.Recordset("diaferiado") = True
       Data2.Recordset("fecha") = MaskEdBox1.Text
       Data2.Recordset.Update
       Data2.Refresh
       Data1.Recordset.MoveNext
      Else
       Data1.Recordset.MoveNext
      End If
     Else
      SALIR.Visible = True
      I = Y
      j = MsgBox("El Dia Feriado se Almacenó con Éxito, ¿Desea Registrar la Asistencia de otro día?", vbYesNo)
      SALIR.Visible = False
      asistencia.Enabled = False
      If j = vbYes Then
       asistencia.Enabled = True
       Frame3.Enabled = True
       Frame1.Visible = False
       Frame2.Visible = False
       SALIR.Visible = True
       EMPEZAR.Visible = True
       Feriado.Visible = True
       optcredito.Value = True
       optcontado.Value = False
       MaskEdBox1.Text = "__/__/____"
       Text10.Text = ""
       Text9.Text = ""
       Text8.Text = ""
       MaskEdBox1.SetFocus
      Else
       j = MsgBox("Esta Pantalla se Cerrará", vbExclamation)
       Unload Me
      End If
     End If
    Next I
   End If
  End If
 End If
End If
End Sub

Private Sub Form_Activate()
horastrabdia = Data4.Recordset("horastrabdia")
horasman = Data4.Recordset("horasman")
horastar = Data4.Recordset("horastar")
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
 optcredito.SetFocus
 Calendar1.Today
 
 
End Sub

Private Sub Form_Load()
Label4.Caption = Date
año = Mid(Label4.Caption, 7, 4)
mes = Mid(Label4.Caption, 4, 2) 'Mid extrae una catidad de caracteres de una expresión
End Sub

Private Sub GUARDAR_Click()
Y = 20000
j = MsgBox("Si los datos introducidos son correctos, presione Sí para guardar y continuar, de lo contrario presione no para verificar y corregir", vbYesNo)
If j = vbYes Then
guardado = True
 If Text1.Text = 0 Then
  h = 20000
  io = 1
  For I = 0 To h
   If io < MSFlexGrid1.Rows Then
    Data2.Recordset.AddNew
    Data2.Recordset("ced") = MSFlexGrid1.TextMatrix(io, 0)
    Data2.Recordset("horatrabman") = MSFlexGrid1.TextMatrix(io, 2)
    Data2.Recordset("horatrabtar") = MSFlexGrid1.TextMatrix(io, 3)
    Data2.Recordset("horaextra") = MSFlexGrid1.TextMatrix(io, 4)
    If MSFlexGrid1.TextMatrix(io, 5) = "" Then
     Data2.Recordset("diajusti") = False
    Else
     If MSFlexGrid1.TextMatrix(io, 5) = False Then
      Data2.Recordset("diajusti") = False
     Else
      Data2.Recordset("diajusti") = True
     End If
    End If
    Data2.Recordset("fecha") = MaskEdBox1.Text
    If MSFlexGrid1.TextMatrix(io, 5) <> "" Then
     If MSFlexGrid1.TextMatrix(io, 5) = True Then
      Data2.Recordset("diajusti") = True
     End If
    Else
    Data2.Recordset("diajusti") = False
    End If
    Data2.Recordset.Update
    Data2.Refresh
    io = io + 1
   Else
    I = h
    j = MsgBox("¿Desea Registrar la Asistencia de otro día?", vbYesNo)
    If j = vbYes Then
     Frame5.Enabled = True
 
     MSFlexGrid1.Visible = False
     atras.Visible = False
     Frame3.Enabled = True
     EMPEZAR.Visible = True
     Feriado.Visible = True
     optcredito.SetFocus
     GUARDAR.Visible = False
     Label11.Visible = False
    Else
     Unload Me
    End If
   End If
  Next I
 Else
  If Text1.Text = 1 Then
   h = 200000
   io = 1
   Data2.Recordset.MoveFirst
   For I = 0 To h
    If io < MSFlexGrid1.Rows Then
     If Not Data2.Recordset.EOF Then
      If (MSFlexGrid1.TextMatrix(io, 0) = Data2.Recordset("ced")) And (MaskEdBox1.Text = Data2.Recordset("fecha")) Then
       Data2.Recordset.Edit
       Data2.Recordset("horatrabman") = MSFlexGrid1.TextMatrix(io, 2)
       Data2.Recordset("horatrabtar") = MSFlexGrid1.TextMatrix(io, 3)
       Data2.Recordset("horaextra") = MSFlexGrid1.TextMatrix(io, 4)
       If MSFlexGrid1.TextMatrix(io, 5) = False Then
        Data2.Recordset("diajusti") = False
       Else
        Data2.Recordset("diajusti") = True
       End If
       Data2.Recordset.Update
       Data2.Refresh
       io = io + 1
      Else
       Data2.Recordset.MoveNext
      End If
     Else
      I = h
     End If
    Else
     I = h
     j = MsgBox("¿Desea Registrar la Asistencia de otro día?", vbYesNo)
     If j = vbYes Then
     Frame5.Enabled = True
 
      MSFlexGrid1.Visible = False
      atras.Visible = False
      Frame3.Enabled = True
      EMPEZAR.Visible = True
      Feriado.Visible = True
      optcredito.SetFocus
      GUARDAR.Visible = False
      Label11.Visible = False
     Else
      Unload Me
     End If
    End If
   Next I
  End If
 End If
End If
 End Sub

Private Sub Justi_Click()

j = MsgBox("¿Está Seguro que desea colocar esta fecha como Dia Justificado?", vbYesNo)
If j = vbYes Then
 
Frame1.Visible = False
Frame2.Visible = False
GUARDAR.Visible = True
SALIR.Visible = True

MSFlexGrid1.Visible = True
h = 200000
io = 0
For I = 0 To h
If MSFlexGrid1.TextMatrix(io, 0) = Text11.Text Then
 MSFlexGrid1.TextMatrix(io, 1) = Text2.Text
 MSFlexGrid1.TextMatrix(io, 2) = Text10.Text
 MSFlexGrid1.TextMatrix(io, 3) = Text9.Text
 MSFlexGrid1.TextMatrix(io, 4) = Text8.Text
 MSFlexGrid1.TextMatrix(io, 5) = True
 I = h
 cambio = True
Else
 io = io + 1
End If
Next I
asistencia.Visible = False
Label11.Visible = True
MSFlexGrid1.SetFocus
Justi.Visible = False
End If
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
 'On Error GoTo manejar
 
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
 
 
 If prueba > año Then
  j = MsgBox("Verifique la Fecha porque los 4 digitos correspondientes al año no coinciden, ya que el año de ingreso no puede ser mayor que el presente año", vbCritical)
  error = 1
 End If
 
 If error = 0 Then
 EMPEZAR.Enabled = True
  EMPEZAR.SetFocus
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






Private Sub MSFlexGrid1_DblClick()
Text11.Text = (MSFlexGrid1.Text)
If Text11.Text <> "" Then

Label11.Visible = False
GUARDAR.Visible = False
SALIR.Visible = False
MSFlexGrid1.Visible = False
Frame1.Visible = True
Frame2.Visible = True
io = 0
h = 200000
For I = 0 To h
If MSFlexGrid1.TextMatrix(io, 0) = Text11.Text Then
 Text2.Text = MSFlexGrid1.TextMatrix(io, 1)
 Text10.Text = MSFlexGrid1.TextMatrix(io, 2)
 Text9.Text = MSFlexGrid1.TextMatrix(io, 3)
 Text8.Text = MSFlexGrid1.TextMatrix(io, 4)
 asistencia.Visible = True
 Text10.SetFocus
 Justi.Visible = True
 I = h
 Else
 io = io + 1
 End If
 Next I
 
End If
End Sub

Private Sub MSFlexGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Text11.Text = (MSFlexGrid1.Text)
If Text11.Text <> "" Then
GUARDAR.Visible = False
SALIR.Visible = False

Label11.Visible = False
MSFlexGrid1.Visible = False
Frame1.Visible = True
Frame2.Visible = True
io = 0
h = 200000
For I = 0 To h
If MSFlexGrid1.TextMatrix(io, 0) = Text11.Text Then
 Text2.Text = MSFlexGrid1.TextMatrix(io, 1)
 Text10.Text = MSFlexGrid1.TextMatrix(io, 2)
 Text9.Text = MSFlexGrid1.TextMatrix(io, 3)
 Text8.Text = MSFlexGrid1.TextMatrix(io, 4)
 asistencia.Visible = True
 Justi.Visible = True
 Text10.SetFocus
 I = h
 Else
 io = io + 1
 End If
 Next I
 
End If
End If
End Sub

Private Sub optcontado_Click()
MaskEdBox1.Enabled = False
MaskEdBox1.Text = Date
EMPEZAR.SetFocus
End Sub

Private Sub optcredito_Click()
MaskEdBox1.Enabled = True

MaskEdBox1.Text = "__/__/____"
MaskEdBox1.SetFocus
    MaskEdBox1.SelStart = 0 'estas dos lineas son para cuando se coloca el foco
    MaskEdBox1.SelLength = Len(MaskEdBox1.Text) 'en la textbox se seleccione todo el texto
    End Sub

Private Sub SALIR_Click()
j = MsgBox("             ¿Desea Salir?", vbOKCancel, "Aviso")
If j = vbOK Then
Unload Me
End If
End Sub

Private Sub SIGUIENTE_Click()
Y = 20000
j = MsgBox("Si los datos introducidos son correctos presione Sí para guardar y continuar con el siguiente trabajador, de lo contrario presione no para verificar y corregir", vbYesNo)
If j = vbYes Then
If Text8.Text = "" Then
 Text8.Text = 0
 End If
 Data2.Recordset.AddNew
 Data2.Recordset("ced") = Text11.Text
 Data2.Recordset("horatrabman") = Text10.Text
 Data2.Recordset("horatrabtar") = Text9.Text
 Data2.Recordset("horaextra") = Text8.Text
 Data2.Recordset("fecha") = MaskEdBox1.Text
 Data2.Recordset.Update
 Data2.Refresh
 
 If Not Data1.Recordset.EOF Then
  Data1.Recordset.MoveNext
 End If
 For I = 0 To Y
 If Not Data1.Recordset.EOF Then
  If Data1.Recordset("retirado") = False Then
   Text11.Text = Data1.Recordset("ced")
   Text2.Text = Data1.Recordset("nom")
   I = Y
   Text10.Text = ""
   Text9.Text = ""
   Text8.Text = ""
   Text10.SetFocus
  Else
   Data1.Recordset.MoveNext
  End If
 Else
  j = MsgBox("¿Desea Registrar la Asistencia de otro día?", vbYesNo)
  I = Y
  SIGUIENTE.Enabled = False
  SALIR.Visible = False
  asistencia.Enabled = False
  If j = vbYes Then
  Frame5.Enabled = True
 
   asistencia.Enabled = True
   Frame3.Enabled = True
   Frame1.Visible = False
   Frame2.Visible = False
   Label1.Visible = True
   EMPEZAR.Visible = True
   Feriado.Visible = True
   optcredito.Value = True
   optcontado.Value = False
   MaskEdBox1.Text = "__/__/____"
   Text10.Text = ""
   Text9.Text = ""
   Text8.Text = ""
  Else
   j = MsgBox("Esta Pantalla se Cerrará", vbExclamation)
   Unload Me
  End If
 End If
 Next I
Else
 Text10.SetFocus
End If
End Sub



Private Sub Text10_Change()
If Not IsNumeric(Text10.Text) Then
 If Text10.Text <> "" Then
  j = MsgBox("En este campo solo se no puede introducir letras ni caracteres especiales (*,/,-,+,',?), solo numeros", vbCritical, "Información")
  Text10.Text = ""
 End If
End If
End Sub
Private Sub Coma()
dig2 = Len(Sifra)
  If dig2 > 1 Then
   pto = Mid(Sifra, 2, 1)
  End If
  If pto = "." Then
   pto = ","
   cod = Mid(Sifra, 1, 1)
   cod2 = Mid(Sifra, 3, 1)
   Sifra = (cod) & (pto) & (cod2)
   
  End If
End Sub
Private Sub Text10_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If Text10.Text <> "" Then
  Sifra = Text10.Text
  Coma
  Text10.Text = Sifra
  If Text10.Text < 6 Then
   Text9.SetFocus
  Else
   j = MsgBox("Verifique las horas trabajadas en la mañana ya que no puede exceder de las 5 horas", vbCritical)
   Text10.SetFocus
   Text10.SelStart = 0 'estas dos lineas son para cuando se coloca el foco
   Text10.SelLength = Len(Text10.Text) 'en la textbox se seleccione todo el texto
  End If
 Else
  Text10 = 0
  Text9.SetFocus
 End If
End If
End Sub
Private Sub Text9_Change()
If Not IsNumeric(Text9.Text) Then
 If Text9.Text <> "" Then
  j = MsgBox("En este campo solo se no puede introducir letras ni caracteres especiales (*,/,-,+,',?), solo numeros", vbCritical, "Información")
  Text9.Text = ""
 End If
End If
End Sub

Private Sub Text9_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If Text9.Text <> "" Then
  Sifra = Text9.Text
  Coma
  Text9.Text = Sifra

  If Text9.Text < 6 Then
   Text8.SetFocus
  Else
   j = MsgBox("Verifique las horas trabajadas en la tarde ya que no puede exceder de las 5 horas", vbCritical)
   Text9.SetFocus
   Text9.SelStart = 0 'estas dos lineas son para cuando se coloca el foco
   Text9.SelLength = Len(Text9.Text) 'en la textbox se seleccione todo el texto
  End If
 Else
  Text9 = 0
  Text8.SetFocus
 End If
End If


End Sub

Private Sub Text8_Change()
If Not IsNumeric(Text8.Text) Then
 If Text8.Text <> "" Then
  j = MsgBox("En este campo solo se no puede introducir letras ni caracteres especiales (*,/,-,+,',?), solo numeros", vbCritical, "Información")
  Text8.Text = ""
 End If
End If
End Sub

Private Sub Text8_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If Text8.Text <> "" Then
  Sifra = Text8.Text
  Coma
  Text8.Text = Sifra
  asistencia.Visible = True
  asistencia.Enabled = True
  asistencia.SetFocus
 Else
  Text8 = 0
  asistencia.SetFocus
  
 End If
End If

End Sub




