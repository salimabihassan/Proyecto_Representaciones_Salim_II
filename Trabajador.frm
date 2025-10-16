VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Form40 
   Caption         =   "Trabajador"
   ClientHeight    =   8025
   ClientLeft      =   4215
   ClientTop       =   3045
   ClientWidth     =   9390
   LinkTopic       =   "Form40"
   Picture         =   "Trabajador.frx":0000
   ScaleHeight     =   8025
   ScaleWidth      =   9390
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Text11 
      Height          =   375
      Left            =   1440
      TabIndex        =   37
      Top             =   1080
      Width           =   1335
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
      Height          =   4935
      Left            =   5760
      TabIndex        =   22
      Top             =   600
      Width           =   3375
      Begin VB.TextBox Text14 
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
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   43
         Top             =   1080
         Width           =   1335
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
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   36
         Top             =   480
         Width           =   1335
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
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   25
         Top             =   1800
         Width           =   1335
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
         Left            =   1320
         Locked          =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   24
         Top             =   2520
         Width           =   1335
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
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   23
         Top             =   3600
         Width           =   1335
      End
      Begin VB.Label Label17 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Bono Alim. Bs x Dia"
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
         Left            =   120
         TabIndex        =   44
         Top             =   960
         Width           =   1215
      End
      Begin VB.Label Label13 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Ley Politica Habitacional"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   720
         Left            =   120
         TabIndex        =   32
         Top             =   3840
         Width           =   1215
      End
      Begin VB.Label Label12 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Seguro de Paro Forzoso"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   720
         Left            =   120
         TabIndex        =   31
         Top             =   2880
         Width           =   1185
      End
      Begin VB.Label Label11 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Seguro Social"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   360
         Left            =   120
         TabIndex        =   30
         Top             =   2040
         Width           =   1095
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
         TabIndex        =   29
         Top             =   1800
         Width           =   465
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
         TabIndex        =   28
         Top             =   480
         Width           =   645
      End
      Begin VB.Label Label8 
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
         Left            =   480
         TabIndex        =   27
         Top             =   2640
         Width           =   360
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "LPH"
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
         Left            =   480
         TabIndex        =   26
         Top             =   3600
         Width           =   405
      End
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
      Left            =   6600
      TabIndex        =   19
      Top             =   5760
      Width           =   1215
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
      Height          =   5775
      Left            =   240
      TabIndex        =   10
      Top             =   600
      Width           =   5415
      Begin VB.TextBox Text13 
         Height          =   735
         Left            =   1200
         TabIndex        =   40
         Top             =   1920
         Width           =   3975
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
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   39
         Top             =   3720
         Width           =   2535
      End
      Begin VB.ComboBox Combo1 
         Enabled         =   0   'False
         Height          =   315
         ItemData        =   "Trabajador.frx":1FA442
         Left            =   1200
         List            =   "Trabajador.frx":1FA44F
         TabIndex        =   35
         ToolTipText     =   "Nacionalidad"
         Top             =   480
         Visible         =   0   'False
         Width           =   735
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         Height          =   375
         Left            =   1200
         TabIndex        =   34
         Top             =   5160
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   661
         _Version        =   393216
         MaxLength       =   10
         Mask            =   "99/99/9999"
         PromptChar      =   "_"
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
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   14
         Top             =   3000
         Width           =   2535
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
         Height          =   735
         Left            =   1200
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   13
         Top             =   1920
         Width           =   3975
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
         TabIndex        =   12
         Top             =   1200
         Width           =   2535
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
         Left            =   2040
         Locked          =   -1  'True
         TabIndex        =   11
         Top             =   480
         Visible         =   0   'False
         Width           =   1455
      End
      Begin MSMask.MaskEdBox MaskEdBox2 
         Height          =   375
         Left            =   1200
         TabIndex        =   41
         Top             =   4440
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   661
         _Version        =   393216
         MaxLength       =   10
         Mask            =   "99/99/9999"
         PromptChar      =   "_"
      End
      Begin VB.Label Label16 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha de Nacim."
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
         Left            =   240
         TabIndex        =   42
         Top             =   4320
         Width           =   840
      End
      Begin VB.Label Label15 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Cargo"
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
         TabIndex        =   38
         Top             =   3720
         Width           =   840
      End
      Begin VB.Label Label14 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha de Ingreso"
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
         Left            =   240
         TabIndex        =   33
         Top             =   5040
         Width           =   840
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Teléfonos"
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
         TabIndex        =   18
         Top             =   3000
         Width           =   930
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
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   240
         TabIndex        =   17
         Top             =   2040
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
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   240
         TabIndex        =   16
         Top             =   1200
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
         TabIndex        =   15
         Top             =   480
         Width           =   645
      End
   End
   Begin VB.CommandButton AGREGAR 
      BackColor       =   &H8000000E&
      Caption         =   "Agregar"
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
      Left            =   1440
      Picture         =   "Trabajador.frx":1FA45F
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Agregar Nuevo Registro"
      Top             =   6840
      Width           =   975
   End
   Begin VB.CommandButton GUARDAR 
      BackColor       =   &H8000000E&
      Caption         =   "Guardar"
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
      Left            =   3360
      Picture         =   "Trabajador.frx":1FAF33
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Guardar el Regstro"
      Top             =   6840
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CommandButton SIGUIENTE 
      BackColor       =   &H8000000E&
      Caption         =   "Siguiente"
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
      Left            =   4320
      Picture         =   "Trabajador.frx":1FBA07
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Mostrar Siguiente Registro"
      Top             =   6840
      Width           =   975
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\nominacov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   372
      Left            =   2040
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "trabajador"
      Top             =   0
      Visible         =   0   'False
      Width           =   1710
   End
   Begin VB.CommandButton ANTERIOR 
      BackColor       =   &H8000000E&
      Caption         =   "Anterior"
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
      Left            =   3360
      Picture         =   "Trabajador.frx":1FBE39
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Mostrar el Registro Anterior"
      Top             =   6840
      Width           =   975
   End
   Begin VB.TextBox Text5 
      Height          =   288
      Left            =   1080
      TabIndex        =   5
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
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   6600
      Picture         =   "Trabajador.frx":1FC26B
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Salir y Volver a la Menú Principal"
      Top             =   6840
      Width           =   975
   End
   Begin VB.CommandButton cancelar 
      BackColor       =   &H8000000E&
      Caption         =   "Cancelar"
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
      Left            =   4320
      Picture         =   "Trabajador.frx":1FC96D
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Cancelar la Operación en Proceso"
      Top             =   6840
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CommandButton modificar 
      BackColor       =   &H8000000E&
      Caption         =   "Modificar"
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
      Left            =   2400
      Picture         =   "Trabajador.frx":1FD1D1
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Modificar Datos del Registro"
      Top             =   6840
      Width           =   975
   End
   Begin VB.CommandButton buscar 
      BackColor       =   &H8000000E&
      Caption         =   "Buscar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   720
      Left            =   7920
      Picture         =   "Trabajador.frx":1FDCA5
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Busqueda Rápida Registro"
      Top             =   5640
      Width           =   975
   End
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   1560
      Top             =   0
   End
   Begin VB.CommandButton salario 
      BackColor       =   &H8000000E&
      Caption         =   "Cambio de Salario"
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
      Left            =   5280
      Picture         =   "Trabajador.frx":1FE779
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Cancelar la Operación en Proceso"
      Top             =   6840
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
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
      TabIndex        =   21
      Top             =   120
      Width           =   585
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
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
      Left            =   8160
      TabIndex        =   20
      Top             =   120
      Width           =   1035
   End
End
Attribute VB_Name = "Form40"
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
Dim prueba As Integer
Dim prueba1 As String
Dim Entre As String
Dim error As Integer
Dim PORT As Single
Dim BASE As Single
Dim iva As Single
Dim RET As Single
Dim Z As Integer
Dim F As Integer
Dim ini As Integer
Dim MAYOR As String
Private Sub agregar_Click()

Text1.Locked = False
Text2.Locked = False
Text13.Visible = True
Text13.Locked = False
Text3.Visible = False
Text4.Locked = False
Text10.Locked = False
Text12.Locked = False
Text14.Locked = False
MaskEdBox1.Enabled = True
MaskEdBox2.Enabled = True
salario.Visible = False

Text6.Visible = False
buscar.Visible = False
AGREGAR.Visible = False
SIGUIENTE.Visible = False
ANTERIOR.Visible = False
guardar.Visible = True
guardar.Enabled = True
cancelar.Visible = True
modificar.Visible = False
SALIR.Visible = False
Combo1.Enabled = True

Text11.Visible = False
Combo1.Visible = True
Text1.Visible = True
Combo1.SetFocus
Text1.Text = ""
Text2.Text = ""
Text13.Text = ""
Text14.Text = ""
Text3.Text = ""
Text4.Text = ""
Text10.Text = ""
Text9.Text = ""
Text8.Text = ""
Text7.Text = ""
Combo1.Text = ""
Text12.Text = ""
MaskEdBox1.Text = "__/__/____"
MaskEdBox2.Text = "__/__/____"

Text5.Text = 1

End Sub

Private Sub ANTERIOR_Click()

If Z = 0 Then
Data1.Recordset.MoveFirst
End If


 Text1.Locked = True
 Text2.Locked = True
 Text13.Visible = False
 Text3.Visible = True

 Text3.Locked = True
 Text4.Locked = True
 Text12.Locked = True
 Text14.Locked = True
 MaskEdBox1.Enabled = False
 MaskEdBox2.Enabled = False

 Text10.Locked = True
 Text9.Locked = True
 Text8.Locked = True
 Text7.Locked = True
 Text1.Visible = False
 Combo1.Visible = False
 Text11.Visible = True
 If Z <> 0 Then
  Data1.Recordset.MovePrevious
 End If
 If Not (Data1.Recordset.BOF) Then
 Z = Z + 1
 p = 200000
 I = 0
 For I = 0 To p
  If Data1.Recordset("retirado") = False Then
   I = p
  Else
   If Not (Data1.Recordset.BOF) Then
    Data1.Recordset.MovePrevious
   Else
    I = p
    Data1.Recordset.MoveNext
    SIGUIENTE.Enabled = True
    ANTERIOR.Enabled = False
   End If
  End If
 Next I
 
 SIGUIENTE.Enabled = True
 ANTERIOR.Enabled = True
 Text11.Text = Data1.Recordset("ced")
 Text2.Text = Data1.Recordset("nom")
 Text3.Text = Data1.Recordset("direc")
 Text4.Text = Data1.Recordset("tlf")
 Text12.Text = Data1.Recordset("cargo")
 MaskEdBox1.Text = Data1.Recordset("fechaing")
 MaskEdBox2.Text = Data1.Recordset("fechanac")
 Text10.Text = Data1.Recordset("salario")
 Text9.Text = Data1.Recordset("ivss")
 Text14.Text = Data1.Recordset("costodiaalimen")
 Text8.Text = Data1.Recordset("spf")
 Text7.Text = Data1.Recordset("lph")
 salario.Visible = True
Else
Data1.Recordset.MoveNext
    SIGUIENTE.Enabled = True
    ANTERIOR.Enabled = False
End If
End Sub

Private Sub buscar_Click()
If KeyAscii = 13 Then
 If Text6.Text <> "" Then
  Text6.Text = StrConv(Text6.Text, 1)
  X = "(ced='" + Text6.Text + "')"
  Data1.Recordset.FindFirst X
  If Not (Data1.Recordset.NoMatch) Then
  Text11.Text = Data1.Recordset("ced")
  Text2.Text = Data1.Recordset("nom")
  Text3.Text = Data1.Recordset("direc")
  Text4.Text = Data1.Recordset("tlf")
  Text12.Text = Data1.Recordset("cargo")
  MaskEdBox1.Text = Data1.Recordset("fechaing")
  MaskEdBox2.Text = Data1.Recordset("fechanac")
  Text10.Text = Data1.Recordset("salario")
  Text9.Text = Data1.Recordset("ivss")
  Text8.Text = Data1.Recordset("spf")
  Text7.Text = Data1.Recordset("lph")
  Text14.Text = Data1.Recordset("costodiabonoalimen")
  salario.Visible = True
  Text1.Locked = True
  Text2.Locked = True
  Text13.Visible = False
  Text3.Visible = True
  
  Text3.Locked = True
  Text14.Locked = True
  Text4.Locked = True
  Text12.Locked = True
  MaskEdBox1.Enabled = False
  MaskEdBox2.Enabled = False
  Text10.Locked = True
  Text9.Locked = True
  Text8.Locked = True
  Text7.Locked = True
  Text1.Visible = False
  Combo1.Visible = False
  Text11.Visible = True
 Else
  j = MsgBox("ESTE REGISTRO NO EXISTE")
 End If
Else
j = MsgBox("PRIMERO DEBE ESCRIBIR EL Nº C.I. DEL REGISTRO A BUSCAR,Ej.:V-99999999")
End If
Text6.Text = ""
End If

End Sub

Private Sub cancelar_Click()
j = MsgBox("Si Cancela Se Perderan los Datos, ¿Desea Cancelar?", vbYesNo, "Aviso")
If j = vbYes Then
guardar.Visible = False
AGREGAR.Visible = True
SIGUIENTE.Visible = True
ANTERIOR.Visible = True
cancelar.Visible = False
modificar.Visible = True
SALIR.Visible = True
buscar.Visible = True
Text1.Visible = False
 Combo1.Visible = False
 Text11.Visible = True
Text1.Locked = True
 Text2.Locked = True
 Text13.Visible = False
 Text3.Visible = True

 Text3.Locked = True
 Text4.Locked = True
 Text12.Locked = True
 Text14.Locked = True
 MaskEdBox1.Enabled = False
 MaskEdBox2.Enabled = False
 Text10.Locked = True
 Text9.Locked = True
 Text8.Locked = True
 Text7.Locked = True
 salario.Visible = True
 Text6.Visible = True
Text6.SetFocus
End If
End Sub


Private Sub Combo1_Change()

If Combo1.Text <> "" Then
If (StrConv(Combo1.Text, 1)) = "V" Then
 Combo1.Text = "V-"
 Text1.SetFocus
Else
 If (StrConv(Combo1.Text, 1)) = "E" Then
  Combo1.Text = "E-"
  Text1.SetFocus
 Else
  If (StrConv(Combo1.Text, 1)) = "P" Then
   Combo1.Text = "P-"
   Text1.SetFocus
  Else
   If Combo1.Text <> "V-" Then
    If Combo1.Text <> "E-" Then
     If Combo1.Text <> "P-" Then
      j = MsgBox("Los Valores permitidos en este campo son: V,E y P. Venezolano, Extranjero y Pasaporte", vbCritical, "Información")
      Combo1.Text = ""
     End If
    End If
   End If
  End If
 End If
End If
End If
End Sub

Private Sub Combo1_Click()
Text1.SetFocus
End Sub
Private Sub Form_Activate()
Z = 0
Label1.Caption = Date
año = Mid(Label1.Caption, 7, 4)
mes = Mid(Label1.Caption, 4, 2) 'Mid extrae una catidad de caracteres de una expresión
If Text6.Enabled = True Then
If Text6.Visible = True Then
Text6.SetFocus
End If
End If

End Sub

Private Sub GUARDAR_Click()

Text1.Text = StrConv(Text1.Text, 1)
Text2.Text = StrConv(Text2.Text, 1)
Text13.Text = StrConv(Text13.Text, 1)
Text4.Text = StrConv(Text4.Text, 1)
Text3.Text = Text13.Text
If Text5.Text = 1 Then
 If (Text1.Text <> "") And (Text10.Text <> "") Then
  X = "(ced='" + Text11.Text + "')"
  Data1.Recordset.FindFirst X
  If (Data1.Recordset.NoMatch) Then
   Data1.Recordset.AddNew
   Data1.Recordset("ced") = Text11.Text
   Data1.Recordset("nom") = Text2.Text
   Data1.Recordset("direc") = Text3.Text
   Data1.Recordset("tlf") = Text4.Text
   Data1.Recordset("cargo") = Text12.Text
   Data1.Recordset("salario") = CSng(Text10.Text)
   Data1.Recordset("ivss") = CSng(Text9.Text)
   Data1.Recordset("spf") = CSng(Text8.Text)
   Data1.Recordset("lph") = CSng(Text7.Text)
   Data1.Recordset("fechaing") = MaskEdBox1.Text
   Data1.Recordset("fechanac") = MaskEdBox2.Text
   Data1.Recordset("costodiaalimen") = CSng(Text14.Text)
   Data1.Recordset.Update
   Data1.Refresh
   Text5.Text = 0
   Text1.Visible = False
   Combo1.Visible = False
   Text11.Visible = True
   guardar.Visible = False
   AGREGAR.Visible = True
   SIGUIENTE.Visible = True
   ANTERIOR.Visible = True
   cancelar.Visible = False
   modificar.Visible = True
   SALIR.Visible = True
   buscar.Visible = True
   Text6.Visible = True
   Text6.SetFocus
   Text1.Locked = True
   Text2.Locked = True
   Text13.Visible = False
   Text14.Locked = True
   Text3.Visible = True

   Text3.Locked = True
   Text4.Locked = True
   MaskEdBox1.Enabled = False
   MaskEdBox2.Enabled = False
   Text10.Locked = True
   Text9.Locked = True
   Text8.Locked = True
   Text7.Locked = True
  Else
   j = MsgBox("Este Nro de Cédula ya ha sido registrado", vbOKCancel, "MENSAJE")
  End If
 Else
  j = MsgBox("DATOS INCOMPLETOS", vbOKCancel, "MENSAJE")
 End If
Else
If Text5.Text = 0 Then
 Data1.Recordset.Edit
 Data1.Recordset("ced") = Text11.Text
 Data1.Recordset("nom") = Text2.Text
 Data1.Recordset("direc") = Text3.Text
 Data1.Recordset("tlf") = Text4.Text
 Data1.Recordset("cargo") = Text12.Text
 Data1.Recordset("salario") = CSng(Text10.Text)
 Data1.Recordset("ivss") = CSng(Text9.Text)
 Data1.Recordset("spf") = CSng(Text8.Text)
 Data1.Recordset("lph") = CSng(Text7.Text)
 Data1.Recordset("costodiaalimen") = CSng(Text14.Text)
 Data1.Recordset("fechaing") = MaskEdBox1.Text
 Data1.Recordset("fechanac") = MaskEdBox2.Text
 Data1.Recordset.Update
 Data1.Refresh
 Text1.Locked = True
 Text2.Locked = True
 Text13.Visible = False
 Text3.Visible = True

 Text3.Locked = True
 Text4.Locked = True
 MaskEdBox1.Enabled = False
 MaskEdBox2.Enabled = False
 Text12.Locked = True
 Text14.Locked = True
 salario.Visible = True
 Text1.Visible = False
 Combo1.Visible = False
 Text11.Visible = True
 guardar.Visible = False
 AGREGAR.Visible = True
 SIGUIENTE.Visible = True
 SALIR.Visible = True
 ANTERIOR.Visible = True
 cancelar.Visible = False
 modificar.Visible = True
 
 Text6.Visible = True
 Text6.SetFocus
 buscar.Visible = True
End If
If Text5.Text = 2 Then
 Data1.Recordset.Edit
 Data1.Recordset("salario") = CSng(Text10.Text)
 Data1.Recordset("costodiaalimen") = CSng(Text14.Text)
 Data1.Recordset("ivss") = CSng(Text9.Text)
 Data1.Recordset("spf") = CSng(Text8.Text)
 Data1.Recordset("lph") = CSng(Text7.Text)
 Data1.Recordset.Update
 Data1.Refresh
 salario.Visible = True
 Text1.Visible = False
 Combo1.Visible = False
 Text11.Visible = True
 guardar.Visible = False
 AGREGAR.Visible = True
 SIGUIENTE.Visible = True
 SALIR.Visible = True
 ANTERIOR.Visible = True
 cancelar.Visible = False
 modificar.Visible = True
  Text6.Visible = True
 Text6.SetFocus
 buscar.Visible = True

End If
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
 
 
 If prueba > año Then
  j = MsgBox("Verifique la Fecha porque los 4 digitos correspondientes al año no coinciden, ya que el año de ingreso no puede ser mayor que el presente año", vbCritical)
  error = 1
 End If
 
 If error = 0 Then
  Text10.SetFocus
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
Private Sub MaskEdBox2_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
 On Error GoTo manejar
 
 prueba1 = MaskEdBox2.Text
 If prueba1 <> "__/__/____" Then
 añoe = año - 1
 añoo = año + 1
 diae = Mid(MaskEdBox2.Text, 1, 2)
 mese = Mid(MaskEdBox2.Text, 4, 2)
 dig = Len(MaskEdBox2.Text)
 Entre = (añoe) & (" y ") & (añoo)
 prueba = Mid(MaskEdBox2.Text, 7, 4)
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
  
  MaskEdBox1.SetFocus
  MaskEdBox1.SelStart = 0 'estas dos lineas son para cuando se coloca el foco
  MaskEdBox1.SelLength = Len(MaskEdBox1.Text) 'en la textbox se seleccione todo el texto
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
Private Sub modificar_Click()
If Text11.Text <> "" Then
Text5.Text = 0

Text2.Locked = False
Text3.Locked = False
Text13.Text = Text3.Text
Text13.Visible = True
Text3.Visible = False

Text4.Locked = False
Text12.Locked = False
Text10.Locked = False
Text14.Locked = False
Text9.Locked = False
Text8.Locked = False
Text7.Locked = False
MaskEdBox1.Enabled = True
MaskEdBox2.Enabled = True

salario.Visible = False
Text11.Locked = True
Text6.Visible = False
buscar.Visible = False
AGREGAR.Visible = False
SIGUIENTE.Visible = False
ANTERIOR.Visible = False
guardar.Visible = True
guardar.Enabled = True
cancelar.Visible = True
modificar.Visible = False

SALIR.Visible = False
Combo1.Enabled = True
Text2.SetFocus


Else
j = MsgBox("Tiene que ubicar el registro a modificar")
End If
End Sub



Private Sub salario_Click()
If Text11.Text <> "" Then
Text5.Text = 2

Text10.Locked = False
Text10.SetFocus
salario.Visible = False
Text11.Locked = True
Text14.Locked = False
Text6.Visible = False
buscar.Visible = False
AGREGAR.Visible = False
SIGUIENTE.Visible = False
ANTERIOR.Visible = False
guardar.Visible = True
guardar.Enabled = True
cancelar.Visible = True
modificar.Visible = False
SALIR.Visible = False
Combo1.Enabled = True
Else
j = MsgBox("Tiene que ubicar el registro a modificar")
End If
End Sub

Private Sub SALIR_Click()
j = MsgBox("             ¿Desea Salir?", vbOKCancel, "Aviso")
If j = vbOK Then
Unload Me
End If
End Sub

Private Sub SIGUIENTE_Click()
If Z = 0 Then
Data1.Recordset.MoveFirst
End If


 Text1.Locked = True
 Text2.Locked = True
 Text13.Visible = False
 Text3.Visible = True

 Text3.Locked = True
 Text4.Locked = True
 Text12.Locked = True
 Text14.Locked = True
 MaskEdBox1.Enabled = False
 MaskEdBox2.Enabled = False

 Text10.Locked = True
 Text9.Locked = True
 Text8.Locked = True
 Text7.Locked = True
 Text1.Visible = False
 Combo1.Visible = False
 Text11.Visible = True
 If Z <> 0 Then
  Data1.Recordset.MoveNext
 End If
 If Not (Data1.Recordset.EOF) Then
 Z = Z + 1
 p = 200000
 I = 0
 For I = 0 To p
  If Data1.Recordset("retirado") = False Then
   I = p
  Else
   If Not (Data1.Recordset.EOF) Then
    Data1.Recordset.MoveNext
   Else
    I = p
    Data1.Recordset.MovePrevious
    SIGUIENTE.Enabled = False
    ANTERIOR.Enabled = True
   End If
  End If
 Next I
 
 SIGUIENTE.Enabled = True
 ANTERIOR.Enabled = True
 Text11.Text = Data1.Recordset("ced")
 Text2.Text = Data1.Recordset("nom")
 Text3.Text = Data1.Recordset("direc")
 Text4.Text = Data1.Recordset("tlf")
 Text12.Text = Data1.Recordset("cargo")
 MaskEdBox1.Text = Data1.Recordset("fechaing")
 MaskEdBox2.Text = Data1.Recordset("fechanac")
 Text10.Text = Data1.Recordset("salario")
 Text9.Text = Data1.Recordset("ivss")
 Text14.Text = Data1.Recordset("costodiaalimen")
 Text8.Text = Data1.Recordset("spf")
 Text7.Text = Data1.Recordset("lph")
 salario.Visible = True
Else
Data1.Recordset.MovePrevious
    SIGUIENTE.Enabled = False
    ANTERIOR.Enabled = True
End If
End Sub





Private Sub Text1_Change()
If Combo1.Enabled = True Then
 If Combo1.Text <> "" Then
  If Not IsNumeric(Text1.Text) Then
   If Text1.Text <> "" Then
    j = MsgBox("En este campo solo se no puede introducir letras ni caracteres especiales (*,/,-,+,',?), solo numeros", vbCritical, "Información")
    Text1.Text = ""
   End If
  End If
 Else
  If Text1.Text <> "" Then
   j = MsgBox("Datos incompletos, La casilla de nacionalidad está vacia,(V-, E- ó P-)", vbCritical, "información")
   Combo1.SetFocus
   Text1.Text = ""
  End If
 End If
End If
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
 If Text1.Text <> "" Then
  Text1.Text = StrConv(Text1.Text, 1)
  Text11.Text = ((Combo1.Text) & (Text1.Text))
  X = "(ced='" + Text11.Text + "')"
  Data1.Recordset.FindFirst X
  If Not (Data1.Recordset.NoMatch) Then
  j = MsgBox("Este Trabajador ya esta registrado", vbCritical)
  Text11.Text = Data1.Recordset("ced")
  Text2.Text = Data1.Recordset("nom")
  Text3.Text = Data1.Recordset("direc")
  Text4.Text = Data1.Recordset("tlf")
  Text12.Text = Data1.Recordset("cargo")
  MaskEdBox1.Text = Data1.Recordset("fechaing")
  Text10.Text = Data1.Recordset("salario")
  Text9.Text = Data1.Recordset("ivss")
  Text8.Text = Data1.Recordset("spf")
  Text7.Text = Data1.Recordset("lph")
  salario.Visible = True
  Text1.Visible = False
  Combo1.Visible = False
  Text11.Visible = True
  guardar.Visible = False
  AGREGAR.Visible = True
  SIGUIENTE.Visible = True
  ANTERIOR.Visible = True
  cancelar.Visible = False
  modificar.Visible = True
  SALIR.Visible = True
  buscar.Visible = True
  Text6.Visible = True
  Text6.SetFocus
  Text1.Locked = True
  Text2.Locked = True
  Text3.Locked = True
  Text13.Visible = False
  Text3.Visible = True

  Text4.Locked = True
  Text12.Locked = True
  MaskEdBox1.Enabled = False
  MaskEdBox2.Enabled = False
  Text10.Locked = True
  Text9.Locked = True
  Text8.Locked = True
  Text7.Locked = True
 Else
  Text2.SetFocus
 End If
End If
End If

End Sub



Private Sub Text10_Change()
If Not IsNumeric(Text10.Text) Then
 If Text10.Text <> "" Then
  j = MsgBox("En este campo solo se no puede introducir letras ni caracteres especiales (*,/,-,+,',?), solo numeros", vbCritical, "Información")
  Text10.Text = ""
 Else
  Text9.Text = ""
  Text8.Text = ""
  Text7.Text = ""
 End If
Else
 If Text10.Text <> "" Then
  Text9.Text = CSng((Text10.Text * 4) / 100)
  Text8.Text = CSng((Text10.Text * 0.5) / 100)
  Text7.Text = CSng(((Text10.Text / 7) * 30) / 100)
 
 End If
End If
End Sub

Private Sub Text10_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If Text10.Text <> "" Then
  Text9.Text = CSng((Text10.Text * 4) / 100)
  Text8.Text = CSng((Text10.Text * 0.5) / 100)
  Text7.Text = CSng(((Text10.Text / 7) * 30) / 100)
  Text14.SetFocus
 End If
End If

End Sub
Private Sub Text14_Change()
If Not IsNumeric(Text14.Text) Then
 If Text14.Text <> "" Then
  j = MsgBox("En este campo solo se no puede introducir letras ni caracteres especiales (*,/,-,+,',?), solo numeros", vbCritical, "Información")
  Text14.Text = ""
 End If
End If
End Sub

Private Sub Text14_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If Text14.Text <> "" Then
  guardar.SetFocus
 End If
End If

End Sub




Private Sub Text12_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If Text12.Text <> "" Then
  Text12.Text = StrConv(Text12.Text, 1)
  MaskEdBox2.SetFocus
 End If
End If


End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text11.Text <> "" Then
Text2.Text = StrConv(Text2.Text, 1)
Text13.SetFocus

End If
End If
End Sub

Private Sub Text13_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text13.Text <> "" Then
Text13.Text = StrConv(Text13.Text, 1)
Text3.Text = Text13.Text
Text4.SetFocus

End If
End If
End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text4.Text <> "" Then
Text4.Text = StrConv(Text4.Text, 1)
Text12.SetFocus
End If
End If

End Sub



Private Sub Text6_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
 If Text6.Text <> "" Then
  Text6.Text = StrConv(Text6.Text, 1)
  X = "(ced='" + Text6.Text + "')"
  Data1.Recordset.FindFirst X
  If Not (Data1.Recordset.NoMatch) Then
  Text11.Text = Data1.Recordset("ced")
  Text2.Text = Data1.Recordset("nom")
  Text3.Text = Data1.Recordset("direc")
  Text4.Text = Data1.Recordset("tlf")
  Text12.Text = Data1.Recordset("cargo")
  MaskEdBox1.Text = Data1.Recordset("fechaing")
  MaskEdBox2.Text = Data1.Recordset("fechanac")
  Text10.Text = Data1.Recordset("salario")
  Text9.Text = Data1.Recordset("ivss")
  Text8.Text = Data1.Recordset("spf")
  Text7.Text = Data1.Recordset("lph")
  Text14.Text = Data1.Recordset("costodiabonoalimen")
  salario.Visible = True
  Text1.Locked = True
  Text2.Locked = True
  Text13.Visible = False
  Text3.Visible = True
  
  Text3.Locked = True
  Text14.Locked = True
  Text4.Locked = True
  Text12.Locked = True
  MaskEdBox1.Enabled = False
  MaskEdBox2.Enabled = False
  Text10.Locked = True
  Text9.Locked = True
  Text8.Locked = True
  Text7.Locked = True
  Text1.Visible = False
  Combo1.Visible = False
  Text11.Visible = True
 Else
  j = MsgBox("ESTE REGISTRO NO EXISTE")
 End If
Else
j = MsgBox("PRIMERO DEBE ESCRIBIR EL Nº C.I. DEL REGISTRO A BUSCAR,Ej.:V-99999999")
End If
Text6.Text = ""
End If

End Sub
Private Sub Text7_Change()
If Not IsNumeric(Text7.Text) Then
 If Text7.Text <> "" Then
  j = MsgBox("En este campo solo se no puede introducir letras ni caracteres especiales (*,/,-,+,',?), solo numeros", vbCritical, "Información")
  Text7.Text = ""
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

Private Sub Text9_Change()
If Not IsNumeric(Text9.Text) Then
 If Text9.Text <> "" Then
  j = MsgBox("En este campo solo se no puede introducir letras ni caracteres especiales (*,/,-,+,',?), solo numeros", vbCritical, "Información")
  Text9.Text = ""
 End If
End If
End Sub

Private Sub Timer1_Timer()
Label6.Caption = Time
End Sub



