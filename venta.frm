VERSION 5.00
Object = "{FAEEE763-117E-101B-8933-08002B2F4F5A}#1.1#0"; "DBLIST32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Form7 
   Caption         =   "Ventas"
   ClientHeight    =   10020
   ClientLeft      =   4050
   ClientTop       =   1155
   ClientWidth     =   10395
   ControlBox      =   0   'False
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   Picture         =   "venta.frx":0000
   ScaleHeight     =   10020
   ScaleWidth      =   10395
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Text25 
      Height          =   375
      Left            =   240
      TabIndex        =   49
      Text            =   "Text25"
      Top             =   120
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Data Data9 
      Caption         =   "Data9"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   615
      Left            =   -600
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "orden1"
      Top             =   0
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox Text24 
      Height          =   375
      Left            =   240
      TabIndex        =   47
      Text            =   "Text24"
      Top             =   120
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Data Data7 
      Caption         =   "Data7"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   615
      Left            =   0
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "orden"
      Top             =   0
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CommandButton aceptar 
      BackColor       =   &H8000000E&
      Caption         =   "Aceptar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2160
      Style           =   1  'Graphical
      TabIndex        =   46
      ToolTipText     =   "Seguir Agregando Productos a la Factura"
      Top             =   1440
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.CommandButton imprimir 
      BackColor       =   &H80000004&
      Caption         =   "Volver a Imprimir"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   1680
      MaskColor       =   &H00FFFFFF&
      Picture         =   "venta.frx":3724AA
      Style           =   1  'Graphical
      TabIndex        =   45
      Top             =   8880
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CommandButton buscar 
      BackColor       =   &H8000000E&
      Caption         =   "Buscar Empresa por Nombre"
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
      Left            =   4200
      Picture         =   "venta.frx":373B3C
      Style           =   1  'Graphical
      TabIndex        =   43
      ToolTipText     =   "Seguir Agregando Productos a la Factura"
      Top             =   720
      Width           =   2415
   End
   Begin VB.TextBox Text23 
      Height          =   375
      Left            =   480
      TabIndex        =   42
      Text            =   "0"
      Top             =   120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H80000003&
      Caption         =   "Total a Pagar en Letras"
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
      Left            =   960
      TabIndex        =   39
      Top             =   7800
      Visible         =   0   'False
      Width           =   8655
      Begin VB.TextBox Text22 
         Height          =   375
         Left            =   600
         TabIndex        =   40
         Top             =   360
         Width           =   7932
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Son:"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000007&
         Height          =   270
         Left            =   120
         TabIndex        =   41
         Top             =   360
         Width           =   375
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H80000003&
      Caption         =   "Condiciones de Pago"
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
      Left            =   6840
      TabIndex        =   36
      Top             =   1920
      Visible         =   0   'False
      Width           =   2895
      Begin VB.OptionButton optcontado 
         BackColor       =   &H80000003&
         Caption         =   "Contado"
         BeginProperty Font 
            Name            =   "Book Antiqua"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   120
         Picture         =   "venta.frx":373EDF
         TabIndex        =   38
         ToolTipText     =   "Condición de pago de Contado"
         Top             =   360
         Width           =   1215
      End
      Begin VB.OptionButton optcredito 
         BackColor       =   &H80000003&
         Caption         =   "Credito"
         BeginProperty Font 
            Name            =   "Book Antiqua"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   1440
         Picture         =   "venta.frx":377491
         TabIndex        =   37
         ToolTipText     =   "Condición de pago Credito"
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H80000003&
      Caption         =   "Orden de Compra"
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
      Left            =   1800
      TabIndex        =   31
      Top             =   1920
      Visible         =   0   'False
      Width           =   4935
      Begin MSDBCtls.DBCombo DBCombo1 
         Bindings        =   "venta.frx":37AA43
         Height          =   390
         Left            =   600
         TabIndex        =   48
         Top             =   480
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   688
         _Version        =   393216
         ListField       =   "n_orden"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.TextBox Text21 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   600
         TabIndex        =   33
         Top             =   480
         Visible         =   0   'False
         Width           =   1695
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
         Height          =   390
         Left            =   3120
         Locked          =   -1  'True
         TabIndex        =   32
         Top             =   480
         Width           =   1695
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nro."
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000007&
         Height          =   270
         Left            =   120
         TabIndex        =   35
         Top             =   600
         Width           =   405
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000007&
         Height          =   270
         Left            =   2520
         TabIndex        =   34
         Top             =   600
         Width           =   510
      End
   End
   Begin VB.TextBox Text14 
      Height          =   285
      Left            =   720
      TabIndex        =   30
      Text            =   "Text14"
      Top             =   0
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox Text16 
      Height          =   285
      Left            =   240
      TabIndex        =   29
      Text            =   "Text16"
      Top             =   0
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox Text15 
      Height          =   375
      Left            =   240
      TabIndex        =   28
      Text            =   "Text15"
      Top             =   0
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox Text10 
      Height          =   285
      Left            =   240
      TabIndex        =   27
      Text            =   "Text10"
      Top             =   0
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox Text13 
      Height          =   285
      Left            =   480
      TabIndex        =   26
      Text            =   "Text13"
      Top             =   240
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox Text5 
      Height          =   285
      Left            =   240
      TabIndex        =   25
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox Text17 
      Height          =   375
      Left            =   240
      TabIndex        =   24
      Text            =   "Text17"
      Top             =   720
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox Text19 
      Height          =   375
      Left            =   240
      TabIndex        =   23
      Text            =   "Text19"
      Top             =   0
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox Text18 
      Height          =   375
      Left            =   240
      TabIndex        =   22
      Text            =   "Text18"
      Top             =   0
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox Text11 
      Height          =   375
      Left            =   240
      TabIndex        =   21
      Text            =   "Text11"
      Top             =   0
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Data Data6 
      Caption         =   "Data6"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   360
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "precio"
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox Text12 
      Height          =   375
      Left            =   1440
      TabIndex        =   20
      Text            =   "Text12"
      Top             =   0
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Timer Timer1 
      Interval        =   100
      Left            =   2520
      Top             =   120
   End
   Begin VB.TextBox Text7 
      Height          =   375
      Left            =   1200
      TabIndex        =   19
      Text            =   "Text7"
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Data Data5 
      Caption         =   "Data5"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   720
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   240
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Data Data4 
      Caption         =   "Data4"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   360
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "detallesventa"
      Top             =   0
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Data Data3 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   360
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "venta"
      Top             =   240
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   360
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "cliente"
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   600
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "producto"
      Top             =   -120
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.TextBox Text9 
      Alignment       =   2  'Center
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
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
      Height          =   270
      Left            =   8880
      Locked          =   -1  'True
      TabIndex        =   10
      Text            =   " "
      Top             =   240
      Width           =   735
   End
   Begin VB.CommandButton atras 
      BackColor       =   &H8000000B&
      Caption         =   "Atrás"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   600
      Picture         =   "venta.frx":37AA6E
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Volver a Empezar el Proceso, Empezar una Factura para otro Cliente"
      Top             =   2040
      Visible         =   0   'False
      Width           =   975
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
      Height          =   390
      Left            =   2040
      TabIndex        =   8
      Top             =   840
      Width           =   1815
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
      Height          =   390
      Left            =   6600
      TabIndex        =   7
      Top             =   1320
      Visible         =   0   'False
      Width           =   2055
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
      Height          =   390
      Left            =   2040
      TabIndex        =   6
      Top             =   1320
      Visible         =   0   'False
      Width           =   3255
   End
   Begin VB.TextBox Text2 
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   6600
      TabIndex        =   5
      Top             =   840
      Visible         =   0   'False
      Width           =   2895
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
      Height          =   390
      Left            =   2040
      TabIndex        =   4
      Top             =   840
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox Text20 
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   -240
      TabIndex        =   3
      Top             =   -600
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton guardar 
      BackColor       =   &H8000000E&
      Caption         =   "Imprimir"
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
      Left            =   3120
      Picture         =   "venta.frx":37AEA0
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Imprimir la Consulta Realizada"
      Top             =   8880
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CommandButton salir 
      BackColor       =   &H8000000E&
      Caption         =   "Salir"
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
      Left            =   6480
      Picture         =   "venta.frx":37C532
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Salir al Menú Principal"
      Top             =   8880
      Width           =   855
   End
   Begin VB.CommandButton agregar 
      BackColor       =   &H8000000E&
      Caption         =   "Insertar otros Productos"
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
      Left            =   4080
      Picture         =   "venta.frx":37CC34
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Seguir Agregando Productos a la Factura"
      Top             =   8880
      Visible         =   0   'False
      Width           =   2415
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Height          =   4455
      Left            =   720
      TabIndex        =   11
      Top             =   3120
      Visible         =   0   'False
      Width           =   9135
      _ExtentX        =   16113
      _ExtentY        =   7858
      _Version        =   393216
      Cols            =   5
      FixedCols       =   0
      RowHeightMin    =   100
      BackColor       =   -2147483628
      BackColorBkg    =   -2147483645
      GridColor       =   0
      WordWrap        =   -1  'True
      GridLinesFixed  =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label11 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Escriba El Rif.  y Presione Entre Para Continuar ó Presione el boton Buscar Empresa si no tiene el Rif."
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1170
      Left            =   960
      TabIndex        =   44
      Top             =   2040
      Width           =   5415
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Codigo de Venta"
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
      Left            =   7200
      TabIndex        =   18
      Top             =   240
      Width           =   1530
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Telefono"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000007&
      Height          =   270
      Left            =   5520
      TabIndex        =   17
      Top             =   1440
      Visible         =   0   'False
      Width           =   840
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Dirección"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000007&
      Height          =   270
      Left            =   840
      TabIndex        =   16
      Top             =   1440
      Visible         =   0   'False
      Width           =   885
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
      ForeColor       =   &H80000007&
      Height          =   270
      Left            =   5520
      TabIndex        =   15
      Top             =   960
      Visible         =   0   'False
      Width           =   765
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Rif"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000007&
      Height          =   270
      Left            =   960
      TabIndex        =   14
      Top             =   960
      Width           =   270
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   3600
      TabIndex        =   13
      Top             =   240
      Width           =   615
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label7"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   5160
      TabIndex        =   12
      Top             =   240
      Width           =   615
   End
End
Attribute VB_Name = "Form7"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Report As New CrystalReport1
Dim A As Integer
Dim Total As Single
Dim Cuentaorden As Integer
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
    
    Data5.RecordSource = "SELECT venta.rif, cliente.nomcli, cliente.dircli, cliente.tlfcli, venta.modprod, venta.cant, venta.precio, venta.subtotal, venta.monto_iva, detallesventa.total, detallesventa.subtotal2, iva.iva, detallesventa.orden, detallesventa.fecha_orden, detallesventa.credito, detallesventa.contado, detallesventa.son FROM iva, producto INNER JOIN ((cliente INNER JOIN detallesventa ON cliente.rif=detallesventa.rif) INNER JOIN venta ON (cliente.rif=venta.rif) AND (detallesventa.codventa=venta.codventa)) ON producto.codprod=venta.codprod Where venta.codventa = " + Form7.Text9.Text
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
Private Sub borrarorden()
Y = 20000
If Not Data9.Recordset.EOF Then
Data9.Recordset.MoveFirst
End If
For I = 0 To Y
If Not Data9.Recordset.EOF Then
 Data9.Recordset.Delete
 
 Data9.Refresh
 
Else
 I = Y
 End If
Next I
End Sub
Private Sub grabarorden()
Y = 20000
Data7.Recordset.MoveFirst


For I = 0 To Y
If Not Data7.Recordset.EOF Then
 If Data7.Recordset("rif") = Text8.Text Then
  If Data7.Recordset("entregado") = False And Data7.Recordset("anulado") = False Then
   Text25.Text = Data7.Recordset("n_orden")
   X = "n_orden=" + Text25.Text + ""
   Data9.Recordset.FindFirst X
   If (Data9.Recordset.NoMatch) Then
    Data9.Recordset.AddNew
    Data9.Recordset("n_orden") = Data7.Recordset("n_orden")
    Data9.Recordset.Update
    Data9.Refresh
    Data7.Recordset.MoveNext
   Else
    Data7.Recordset.MoveNext
   End If
  Else
   Data7.Recordset.MoveNext
  End If
 Else
  Data7.Recordset.MoveNext
 End If
Else
 I = Y
End If
   
Next I

End Sub

Private Sub aceptar_Click()
borrarorden
grabarorden
Data2.Refresh
If Text8.Text <> "" Then
X = "(rif='" + Text8.Text + "')"
Data2.Recordset.FindFirst X
If (Data2.Recordset.NoMatch) Then
j = MsgBox("Este Rif no Existe,¿Desea Agregar?", vbYesNo, "Aviso")
If j = vbYes Then
Form1.Show
End If
Else
buscar.Visible = False
Text1.Text = Data2.Recordset("rif")
Text2.Text = Data2.Recordset("nomcli")
Text3.Text = Data2.Recordset("dircli")
Text4.Text = Data2.Recordset("tlfcli")
Text8.Visible = False
aceptar.Visible = False
Text1.Enabled = False
Text2.Enabled = False
Text3.Enabled = False
Text4.Enabled = False
Text1.Visible = True
Text2.Visible = True
Text3.Visible = True
Text4.Visible = True
Label5.Visible = True
Label2.Visible = True
Label3.Visible = True
Label4.Visible = True
atras.Visible = True
Frame1.Visible = True
Frame2.Visible = True
Frame3.Visible = True
Label11.Visible = False
Text21.Enabled = True
   Text6.Enabled = True
   Frame2.Enabled = True
   Frame3.Enabled = True


MSFlexGrid1.Visible = True
Form8.Text7.Text = 1
DBCombo1.SetFocus
AGREGAR.Visible = True
GUARDAR.Visible = True
GUARDAR.Enabled = True
AGREGAR.Enabled = True
End If
Else
j = MsgBox("Primero debe que ubicar el registro a buscar")
End If
Text8.Text = ""

End Sub

Private Sub agregar_Click()
If Form7.Text7.Text = 10 Then
j = MsgBox("Se agotó los campos de la factura, si desea seguir facturando culmine esta factura e inicie otra", vbOKOnly, "AVISO")
Form8.Hide
Form7.Show

Else
Form8.Show
Form8.Text7.Text = 1
Form8.Text9.SetFocus
End If
End Sub

Private Sub atras_Click()
t = Val(Text7.Text) + 3
If Val(Text12.Text) = 1 Then
If Text7.Text > 0 Then
Text7.Text = 0
For F = 1 To t
MSFlexGrid1.TextMatrix(F, 0) = ""
MSFlexGrid1.TextMatrix(F, 1) = ""
MSFlexGrid1.TextMatrix(F, 2) = ""
MSFlexGrid1.TextMatrix(F, 3) = ""
MSFlexGrid1.TextMatrix(F, 4) = ""
Next F

Data3.Recordset.MoveLast
Text10.Text = Data3.Recordset("codventa")
Text9.Text = Val(Text10.Text) + 1

Form7.MSFlexGrid1.Rows = 2
'MSFlexGrid1.TextMatrix(a, 4) = ""
'MSFlexGrid1.TextMatrix(b, 4) = ""
'MSFlexGrid1.TextMatrix(c, 4) = ""
Text21.Text = ""
Text22.Text = ""
Text6.Text = ""
buscar.Visible = True
Label11.Visible = True
Text23.Text = 1


Text8.Visible = True
Text1.Enabled = False
Text2.Enabled = False
Text3.Enabled = False
Text4.Enabled = False

Text1.Visible = False
Text2.Visible = False
Text3.Visible = False
Text4.Visible = False
Frame1.Visible = False
Frame2.Visible = False
Frame3.Visible = False
Label5.Visible = False
Label2.Visible = True
Label3.Visible = False
Label4.Visible = False
imprimir.Visible = False


atras.Visible = False
MSFlexGrid1.Visible = False

AGREGAR.Visible = False
Text8.SetFocus
GUARDAR.Visible = False
End If
Else
j = MsgBox("¡Se perderan los datos!,¿Desea volver?", vbOKCancel, "AVISO")
If j = vbOK Then
If Text7.Text >= 1 Then
Text7.Text = 0
For F = 1 To t
MSFlexGrid1.TextMatrix(F, 0) = ""
MSFlexGrid1.TextMatrix(F, 1) = ""
MSFlexGrid1.TextMatrix(F, 2) = ""
MSFlexGrid1.TextMatrix(F, 3) = ""
MSFlexGrid1.TextMatrix(F, 4) = ""

Next F

Data3.Recordset.MoveLast
Text10.Text = Data3.Recordset("codventa")
Text9.Text = Val(Text10.Text) + 1

Form7.MSFlexGrid1.Rows = 2
'MSFlexGrid1.TextMatrix(a, 4) = ""
'MSFlexGrid1.TextMatrix(b, 4) = ""
'MSFlexGrid1.TextMatrix(c, 4) = ""
End If
Text8.Visible = True
Text1.Enabled = False
Text2.Enabled = False
Text3.Enabled = False
Text4.Enabled = False

Text1.Visible = False
Text2.Visible = False
Text3.Visible = False
Text4.Visible = False
Frame1.Visible = False
Frame2.Visible = False
Frame3.Visible = False
buscar.Visible = True
Label11.Visible = True
Text23.Text = 1



Label5.Visible = False
Label2.Visible = True
Label3.Visible = False
Label4.Visible = False

Text21.Text = ""
Text22.Text = ""
Text6.Text = ""

atras.Visible = False
MSFlexGrid1.Visible = False

AGREGAR.Visible = False
Text8.SetFocus
GUARDAR.Visible = False
End If
End If
End Sub



Private Sub buscar_Click()
Form15.Show
Form15.Text1.Text = 1
End Sub


Private Sub DBCombo1_Change()
If DBCombo1.Text <> "" Then
 Text21.Text = DBCombo1.Text
Else
Text21.Text = ""
End If

End Sub

Private Sub DBCombo1_Click(Area As Integer)
If DBCombo1.Text <> "" Then
 Text21.Text = DBCombo1.Text
 Data7.Refresh
  X = "n_orden=" + Text21.Text + ""
  Data7.Recordset.FindFirst X
  If Not (Data7.Recordset.NoMatch) Then
   Text6.Text = Data7.Recordset("fecha_orden")
   
   End If
Else
Text21.Text = ""
End If
End Sub

Private Sub DBCombo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If DBCombo1.Text <> "" Then
 Text21.Text = DBCombo1.Text
 Data7.Refresh
  X = "n_orden=" + Text21.Text + ""
  Data7.Recordset.FindFirst X
  If Not (Data7.Recordset.NoMatch) Then
   Text6.Text = Data7.Recordset("fecha_orden")
   optcredito.SetFocus
   End If
Else
Text21.Text = ""
optcontado.SetFocus
End If
End If
End Sub

Private Sub Form_Activate()
If Text1.Text = "" Then
Text8.SetFocus

If (Data3.Recordset.BOF) Then
Text9.Text = 1

Else
Data4.Recordset.MoveLast
Text10.Text = Data4.Recordset("codventa")
Text9.Text = Val(Text10.Text) + 1
End If
End If
End Sub
Private Sub Form_Load()

Text7.Text = 0
Label1.Caption = Date

MSFlexGrid1.ColWidth(0) = 900
MSFlexGrid1.ColWidth(1) = 5300
MSFlexGrid1.ColWidth(2) = 800
MSFlexGrid1.ColWidth(3) = 1000
MSFlexGrid1.ColWidth(4) = 1000


Form7.MSFlexGrid1.Rows = F + 6
A = Val(Form7.Text7.Text) + 1
b = Val(Form7.Text7.Text) + 2
c = Val(Form7.Text7.Text) + 3

MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Descripción"
MSFlexGrid1.TextMatrix(0, 2) = "Precio Unit."
MSFlexGrid1.TextMatrix(0, 3) = "Cantidad"
MSFlexGrid1.TextMatrix(0, 4) = "Total"
MSFlexGrid1.TextMatrix(A, 3) = "SubTotal"
MSFlexGrid1.TextMatrix(b, 3) = "IVA"
MSFlexGrid1.TextMatrix(c, 3) = "Total Bs."

End Sub

Private Sub GUARDAR_Click()
 j = MsgBox("¿Desea Guardar la factura?,Si ya Facturó todos los productos oprima Sí, oprima NO para continuar agregando porductos a la Factura.", vbYesNo)
 If j = vbYes Then
 If (Form7.MSFlexGrid1.TextMatrix(c, 4)) <> "" Then
  t = Val(Text7.Text)
  A = Val(Text18.Text) + 1
  Y = 11
   For F = 1 To Y
   
   Data3.Recordset.AddNew
   If F <= t Then
   Data3.Recordset("codprod") = Val(Form7.MSFlexGrid1.TextMatrix(F, 0))
   Data3.Recordset("modprod") = (Form7.MSFlexGrid1.TextMatrix(F, 1))
   Data3.Recordset("rif") = (Text1.Text)
   Data3.Recordset("codventa") = Text9.Text
   Data3.Recordset("subtotal") = CSng(MSFlexGrid1.TextMatrix(F, 4))
   Data3.Recordset("cant") = Val(MSFlexGrid1.TextMatrix(F, 3))
   Data3.Recordset("precio") = CSng(MSFlexGrid1.TextMatrix(F, 2))
   Data3.Recordset("monto_iva") = CSng((MSFlexGrid1.TextMatrix(A, 4)))
   
   
   
   prod = 0
   prod = Val(Form7.MSFlexGrid1.TextMatrix(F, 0))
   canti = Val(MSFlexGrid1.TextMatrix(F, 3))
   te = 20000
    
Data7.Recordset.MoveFirst
     
   For Z = 1 To te
    If Not Data7.Recordset.EOF Then
     If Data7.Recordset("n_orden") = Val(Text21.Text) Then
      Text24.Text = 0
      dif = 0
      If prod = Data7.Recordset("codprod") Then
       Text24.Text = Data7.Recordset("cantent") + canti
       dif = Data7.Recordset("cantped") - Val(Text24.Text)
       Data7.Recordset.Edit
       Data7.Recordset("cantent") = Val(Text24.Text)
       Data7.Recordset("diferencia") = Val(dif)
       If Data7.Recordset("cantped") <= Val(Text24.Text) Then
        Data7.Recordset("entregado") = True
       End If
       Data7.Recordset.Update
       Z = 20000
      Else
        Data7.Recordset.MoveNext
      End If
     Else
      Data7.Recordset.MoveNext
     End If
    Else
     Z = 20000
    End If
    
   Next Z
    Data7.Refresh
   
       
   
   End If
   If t < 11 Then
   If F > t Then
   Data3.Recordset("modprod") = "-----------------"
   Data3.Recordset("codprod") = "0"
   Data3.Recordset("rif") = (Text1.Text)
   Data3.Recordset("codventa") = Text9.Text
   Data3.Recordset("subtotal") = 0
   Data3.Recordset("cant") = 0
   Data3.Recordset("precio") = 0
   Data3.Recordset("monto_iva") = (MSFlexGrid1.TextMatrix(A, 4))

   
   
   End If
   End If
   
   
   
   
   Data3.Recordset.Update
   Data3.Refresh
   GUARDAR.Enabled = False
  
      
   Next F
   Data4.Recordset.AddNew
   Data4.Recordset("codventa") = Text9.Text
   Data4.Recordset("fecha") = Label1.Caption
   Data4.Recordset("hora") = Label7.Caption
   Total = CSng(Text17.Text)
   Data4.Recordset("total") = CSng(Total)
   Data4.Recordset("orden") = Val(Text21.Text)
   If Text6.Text <> "" Then
   Data4.Recordset("fecha_orden") = Text6.Text
   Else
   Data4.Recordset("fecha_orden") = Label1.Caption
   End If
   
   
   Data4.Recordset("son") = Text22.Text
   
   If optcontado.Value = True Then
   Data4.Recordset("contado") = "X"
   End If
   If optcredito.Value = True Then
   Data4.Recordset("credito") = "X"
   End If
   
   Data4.Recordset("rif") = (Text1.Text)
   Data4.Recordset("F") = Val(Text7.Text)
   Data4.Recordset("subtotal2") = CSng(Text11.Text)
   Data4.Recordset.Update
   Data4.Refresh
   
      
      
AGREGAR.Enabled = False
Text12.Text = 1
j = MsgBox("¿Desea Imprimir la Factura?", vbYesNo, "Aviso")
If j = vbYes Then
   presentacionpreliminar
   imprimir.Visible = True
   Text21.Enabled = False
   Text6.Enabled = False
   Frame2.Enabled = False
   Frame3.Enabled = False
   
   End If
   End If
 End If
End Sub

Private Sub borrarregistro()


Data3.Recordset.MoveFirst
 Y = 20000

   For F = 1 To Y
   If Not Data3.Recordset.EOF Then
   If Data3.Recordset("codprod") = 0 Then
    
    Z = Data3.Recordset("codventa")
    Data3.Recordset.Edit
    Data3.Recordset.Delete
    
    
    

   End If
   If Not Data3.Recordset.EOF Then
    Data3.Recordset.MoveNext
   Else
    F = 20000
   End If
   Else
    F = 20000

   End If
 Next F
 Data3.Refresh
End Sub
Private Sub imprimir_Click()
j = MsgBox("¿Desea Volver a Imprimir la Factura?", vbYesNo, "Aviso")
If j = vbYes Then
   presentacionpreliminar
End If
End Sub

Private Sub optcontado_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Form8.Show
Form8.Text7 = 1
Form8.MSFlexGrid1.SetFocus
End If
End Sub
Private Sub optcredito_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Form8.Show
Form8.Text7 = 1
Form8.MSFlexGrid1.SetFocus
End If
End Sub

Private Sub SALIR_Click()
j = MsgBox("           ¿Desea Salir?", vbOKCancel, "Aviso")
If j = vbOK Then
 Unload Me
 Form8.Hide
 borrarregistro
 Text11.Text = 0
 subtotal = 0
 subt = 0
   subtotal = 0
   tot = 0

 t = Val(Text7.Text) + 3
 If Val(Text12.Text) = 1 Then
  If Text7.Text > 2 Then
   Text7.Text = 0
   For F = 1 To t
    MSFlexGrid1.TextMatrix(F, 0) = ""
    MSFlexGrid1.TextMatrix(F, 1) = ""
    MSFlexGrid1.TextMatrix(F, 2) = ""
    MSFlexGrid1.TextMatrix(F, 3) = ""
    MSFlexGrid1.TextMatrix(F, 4) = ""
   Next F
   Data3.Recordset.MoveLast
   Text10.Text = Data3.Recordset("codventa")
   Text9.Text = Val(Text10.Text) + 1

   Form7.MSFlexGrid1.Rows = 2
   Text21.Text = ""
   Text22.Text = ""
   Text6.Text = ""
   Text23.Text = 1
   
   subt = 0
   subtotal = 0
   tot = 0

   Text8.Visible = True
   Text1.Enabled = False
   Text2.Enabled = False
   Text3.Enabled = False
   Text4.Enabled = False
   
   Text1.Visible = False
   Text2.Visible = False
   Text3.Visible = False
   Text4.Visible = False
   Frame1.Visible = False
   Frame2.Visible = False
   Frame3.Visible = False
   Label5.Visible = False
   Label2.Visible = True
   Label3.Visible = False
   Label4.Visible = False


   atras.Visible = False
   MSFlexGrid1.Visible = False

   AGREGAR.Visible = False
   Text8.SetFocus
   GUARDAR.Visible = False
  End If
 Else
If Text7.Text >= 1 Then
Text7.Text = 0
For F = 1 To t
MSFlexGrid1.TextMatrix(F, 0) = ""
MSFlexGrid1.TextMatrix(F, 1) = ""
MSFlexGrid1.TextMatrix(F, 2) = ""
MSFlexGrid1.TextMatrix(F, 3) = ""
MSFlexGrid1.TextMatrix(F, 4) = ""

Next F

Data3.Recordset.MoveLast
Text10.Text = Data3.Recordset("codventa")
Text9.Text = Val(Text10.Text) + 1

Form7.MSFlexGrid1.Rows = 2
'MSFlexGrid1.TextMatrix(a, 4) = ""
'MSFlexGrid1.TextMatrix(b, 4) = ""
'MSFlexGrid1.TextMatrix(c, 4) = ""
End If
Text8.Visible = True
Text1.Enabled = False
Text2.Enabled = False
Text3.Enabled = False
Text4.Enabled = False

Text1.Visible = False
Text2.Visible = False
Text3.Visible = False
Frame1.Visible = False
Frame2.Visible = False
Frame3.Visible = False
Text23.Text = 1



Label5.Visible = False
Label2.Visible = True
Label3.Visible = False
Label4.Visible = False

Text21.Text = ""
Text22.Text = ""
Text6.Text = ""

atras.Visible = False
MSFlexGrid1.Visible = False

End If
End If



End Sub



Private Sub Text21_Change()
If Text21.Text = "" Then
 Text6.Text = ""
End If
End Sub

Private Sub Text21_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If Text21.Text <> "" Then
 Data7.Refresh
  X = "n_orden=" + Text21.Text + ""
  Data7.Recordset.FindFirst X
  If Not (Data7.Recordset.NoMatch) Then
   Text6.Text = Data7.Recordset("fecha_orden")
   optcredito.SetFocus
  Else
   j = MsgBox("Este Nro. de Orden no existe, ¿Desea Agregar este Nro de Orden?", vbYesNo)
   If j = vbYes Then
    Form24.Show
    Form24.Text21.Text = Text21.Text
    Form24.MaskEdBox1.SetFocus
   End If
  End If
 Else
  optcredito.SetFocus
 End If
End If
End Sub



Private Sub Text8_Change()
If Text8.Text <> "" Then
aceptar.Visible = True
Label11.Caption = "Presione Enter Para Continuar"
Else
Label11.Caption = "Escriba El Rif. y Presione Entre Para Continuar"
End If
End Sub

Private Sub Text8_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
borrarorden
grabarorden
Data2.Refresh
If Text8.Text <> "" Then
X = "(rif='" + Text8.Text + "')"
Data2.Recordset.FindFirst X
If (Data2.Recordset.NoMatch) Then
j = MsgBox("Este Rif no Existe,¿Desea Agregar?", vbYesNo, "Aviso")
If j = vbYes Then
Form1.Show
End If
Else
buscar.Visible = False
Text1.Text = Data2.Recordset("rif")
Text2.Text = Data2.Recordset("nomcli")
Text3.Text = Data2.Recordset("dircli")
Text4.Text = Data2.Recordset("tlfcli")
Text8.Visible = False
aceptar.Visible = False
Text1.Enabled = False
Text2.Enabled = False
Text3.Enabled = False
Text4.Enabled = False
Text1.Visible = True
Text2.Visible = True
Text3.Visible = True
Text4.Visible = True
Label5.Visible = True
Label2.Visible = True
Label3.Visible = True
Label4.Visible = True
atras.Visible = True
Frame1.Visible = True
Frame2.Visible = True
Frame3.Visible = True
Label11.Visible = False
Text21.Enabled = True
   Text6.Enabled = True
   Frame2.Enabled = True
   Frame3.Enabled = True


MSFlexGrid1.Visible = True
Form8.Text7.Text = 1
DBCombo1.SetFocus
AGREGAR.Visible = True
GUARDAR.Visible = True
GUARDAR.Enabled = True
AGREGAR.Enabled = True
End If
Else
j = MsgBox("Primero debe que ubicar el registro a buscar")
End If
Text8.Text = ""
End If
End Sub

Private Sub Timer1_Timer()
Label7.Caption = Time
End Sub


