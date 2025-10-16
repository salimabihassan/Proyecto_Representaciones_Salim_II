VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Form46 
   Caption         =   "Egreso de Trabajador"
   ClientHeight    =   7116
   ClientLeft      =   3252
   ClientTop       =   2772
   ClientWidth     =   9396
   LinkTopic       =   "Form46"
   Picture         =   "Egreso Trabajador.frx":0000
   ScaleHeight     =   7116
   ScaleWidth      =   9396
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton eliminar 
      BackColor       =   &H8000000E&
      Caption         =   "Egresar Trabajador"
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
      Left            =   4680
      Picture         =   "Egreso Trabajador.frx":1FA442
      Style           =   1  'Graphical
      TabIndex        =   36
      ToolTipText     =   "Eliminar Registro"
      Top             =   6000
      Width           =   975
   End
   Begin VB.CommandButton buscar 
      BackColor       =   &H8000000E&
      Caption         =   "Buscar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.4
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   720
      Left            =   7800
      Picture         =   "Egreso Trabajador.frx":1FBEC8
      Style           =   1  'Graphical
      TabIndex        =   33
      ToolTipText     =   "Busqueda Rápida Registro"
      Top             =   5040
      Width           =   975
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
      Left            =   5640
      Picture         =   "Egreso Trabajador.frx":1FC99C
      Style           =   1  'Graphical
      TabIndex        =   32
      ToolTipText     =   "Salir y Volver a la Menú Principal"
      Top             =   6000
      Width           =   975
   End
   Begin VB.TextBox Text5 
      Height          =   288
      Left            =   1080
      TabIndex        =   31
      Text            =   "Text5"
      Top             =   240
      Visible         =   0   'False
      Width           =   492
   End
   Begin VB.CommandButton ANTERIOR 
      BackColor       =   &H8000000E&
      Caption         =   "Anterior"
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
      Left            =   2760
      Picture         =   "Egreso Trabajador.frx":1FD09E
      Style           =   1  'Graphical
      TabIndex        =   30
      ToolTipText     =   "Mostrar el Registro Anterior"
      Top             =   6000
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
      Top             =   120
      Visible         =   0   'False
      Width           =   1710
   End
   Begin VB.CommandButton SIGUIENTE 
      BackColor       =   &H8000000E&
      Caption         =   "Siguiente"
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
      Left            =   3720
      Picture         =   "Egreso Trabajador.frx":1FD4D0
      Style           =   1  'Graphical
      TabIndex        =   29
      ToolTipText     =   "Mostrar Siguiente Registro"
      Top             =   6000
      Width           =   975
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
      Height          =   855
      Left            =   2760
      Picture         =   "Egreso Trabajador.frx":1FD902
      Style           =   1  'Graphical
      TabIndex        =   28
      ToolTipText     =   "Guardar el Regstro"
      Top             =   6000
      Visible         =   0   'False
      Width           =   975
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
      Height          =   5055
      Left            =   240
      TabIndex        =   13
      Top             =   720
      Width           =   5415
      Begin VB.TextBox Text11 
         Height          =   375
         Left            =   1200
         TabIndex        =   37
         Top             =   480
         Width           =   1695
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
         TabIndex        =   19
         Top             =   1080
         Width           =   2535
      End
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
         Left            =   1200
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   18
         Top             =   1680
         Width           =   3975
      End
      Begin VB.TextBox Text4 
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
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   17
         Top             =   2640
         Width           =   2535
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
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   15
         Top             =   3240
         Width           =   2535
      End
      Begin VB.TextBox Text13 
         Height          =   735
         Left            =   1200
         TabIndex        =   14
         Top             =   1680
         Width           =   3975
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         Height          =   375
         Left            =   1200
         TabIndex        =   16
         Top             =   4440
         Width           =   1095
         _ExtentX        =   1926
         _ExtentY        =   656
         _Version        =   393216
         MaxLength       =   10
         Mask            =   "99/99/9999"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox2 
         Height          =   375
         Left            =   1200
         TabIndex        =   20
         Top             =   3840
         Width           =   1095
         _ExtentX        =   1926
         _ExtentY        =   656
         _Version        =   393216
         MaxLength       =   10
         Mask            =   "99/99/9999"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox3 
         Height          =   375
         Left            =   3720
         TabIndex        =   38
         Top             =   4440
         Width           =   1095
         _ExtentX        =   1926
         _ExtentY        =   656
         _Version        =   393216
         MaxLength       =   10
         Mask            =   "99/99/9999"
         PromptChar      =   "_"
      End
      Begin VB.Label Label17 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha de Egreso"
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
         Left            =   2760
         TabIndex        =   39
         Top             =   4320
         Width           =   840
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
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   240
         TabIndex        =   27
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
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   240
         TabIndex        =   26
         Top             =   1080
         Width           =   765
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
         Left            =   240
         TabIndex        =   25
         Top             =   1800
         Width           =   885
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Teléfonos"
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
         TabIndex        =   24
         Top             =   2640
         Width           =   930
      End
      Begin VB.Label Label14 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha de Ingreso"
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
         Left            =   240
         TabIndex        =   23
         Top             =   4320
         Width           =   840
      End
      Begin VB.Label Label15 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Cargo"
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
         Top             =   3240
         Width           =   840
      End
      Begin VB.Label Label16 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha de Nacim."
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
         Left            =   240
         TabIndex        =   21
         Top             =   3720
         Width           =   840
      End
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
      Left            =   6480
      TabIndex        =   12
      Top             =   5160
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H80000003&
      Caption         =   "Datos Relevantes Sueldo"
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
      Height          =   4095
      Left            =   5760
      TabIndex        =   0
      Top             =   720
      Width           =   3375
      Begin VB.TextBox Text7 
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
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   4
         Top             =   3000
         Width           =   1335
      End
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
         Left            =   1320
         Locked          =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   3
         Top             =   1920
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
         TabIndex        =   2
         Top             =   1200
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
         TabIndex        =   1
         Top             =   480
         Width           =   1335
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "LPH"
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
         Left            =   480
         TabIndex        =   11
         Top             =   3000
         Width           =   405
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "SPF"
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
         Left            =   480
         TabIndex        =   10
         Top             =   2040
         Width           =   360
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sueldo"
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
         Left            =   360
         TabIndex        =   9
         Top             =   480
         Width           =   645
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "IVSS"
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
         Left            =   360
         TabIndex        =   8
         Top             =   1200
         Width           =   465
      End
      Begin VB.Label Label11 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Seguro Social"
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
         Height          =   360
         Left            =   120
         TabIndex        =   7
         Top             =   1440
         Width           =   1095
      End
      Begin VB.Label Label12 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Seguro de Paro Forzoso"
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
         Height          =   720
         Left            =   120
         TabIndex        =   6
         Top             =   2280
         Width           =   1185
      End
      Begin VB.Label Label13 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Ley Politica Habitacional"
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
         Height          =   720
         Left            =   120
         TabIndex        =   5
         Top             =   3240
         Width           =   1215
      End
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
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
      Left            =   8160
      TabIndex        =   35
      Top             =   240
      Width           =   1035
   End
   Begin VB.Label Label1 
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
      Left            =   6720
      TabIndex        =   34
      Top             =   240
      Width           =   585
   End
End
Attribute VB_Name = "Form46"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Marca As Integer
Private Sub eliminar_Click()
If Text11.Text <> "" Then
If Data1.Recordset("retirado") = False Then
MaskEdBox3.Enabled = True
MaskEdBox3.SetFocus
Marca = Marca + 1
If Marca <= 1 Then
MaskEdBox3.Text = "__/__/____"
SIGUIENTE.Visible = False
ANTERIOR.Visible = False
SALIR.Visible = False
buscar.Visible = False
Text6.Visible = False
End If
If Marca = 2 Then
j = MsgBox("¿Esta Seguro que Desea Retirar este Trabajador?", vbYesNo, "aviso")
If j = vbYes Then
Data1.Recordset.Edit
Data1.Recordset("retirado") = True
Data1.Recordset("fechaegr") = MaskEdBox3.Text
Data1.Recordset.Update
Data1.Refresh

Text11.Text = ""
Text2.Text = ""
Text13.Text = ""
Text3.Text = ""
Text4.Text = ""
Text10.Text = ""
Text9.Text = ""
Text8.Text = ""
Text7.Text = ""
SIGUIENTE.Visible = True
ANTERIOR.Visible = True
SALIR.Visible = True
buscar.Visible = True
Text6.Visible = True
Text6.SetFocus
Text12.Text = ""
MaskEdBox1.Text = "__/__/____"
MaskEdBox2.Text = "__/__/____"
MaskEdBox3.Text = "__/__/____"
MaskEdBox3.Enabled = False
j = MsgBox("El trabajador fue Retirado con Exito")
End If
End If
Else
 j = MsgBox("Este Trabajador ya Fue Retirado de nómina", vbExclamation)
End If
Else
j = MsgBox("Primero Tiene que ubicar el Trabajador a Retirar de nomina, con los botones Siguiente y Anterior", vbExclamation)
End If
End Sub


Private Sub Form_Load()
Label1.Caption = Date
End Sub

Private Sub SALIR_Click()
Unload Me
End Sub

Private Sub SIGUIENTE_Click()
Marca = 0
If Not (Data1.Recordset.EOF) Then
 
 Text2.Locked = True
 Text13.Visible = False
 Text3.Visible = True

 Text3.Locked = True
 Text4.Locked = True
 Text12.Locked = True
 MaskEdBox1.Enabled = False
 MaskEdBox2.Enabled = False

 Text10.Locked = True
 Text9.Locked = True
 Text8.Locked = True
 Text7.Locked = True

 
 Text11.Visible = True
 Data1.Recordset.MoveNext
 If Not (Data1.Recordset.EOF) Then
  SIGUIENTE.Enabled = True
  ANTERIOR.Enabled = True
  Text11.Text = Data1.Recordset("ced")
  Text2.Text = Data1.Recordset("nom")
  Text3.Text = Data1.Recordset("direc")
  Text4.Text = Data1.Recordset("tlf")
  Text12.Text = Data1.Recordset("cargo")
  MaskEdBox1.Text = Data1.Recordset("fechaing")
  MaskEdBox2.Text = Data1.Recordset("fechanac")
  If Data1.Recordset("fechaegr") <> "" Then
   MaskEdBox3.Text = Data1.Recordset("fechaegr")
  Else
  MaskEdBox3.Text = "__/__/____"
  End If
  Text10.Text = Data1.Recordset("salario")
  Text9.Text = Data1.Recordset("ivss")
  Text8.Text = Data1.Recordset("spf")
  Text7.Text = Data1.Recordset("lph")
  
 Else
  Data1.Recordset.MovePrevious
  SIGUIENTE.Enabled = False
  ANTERIOR.Enabled = True
 End If
Else
Data1.Recordset.MovePrevious
SIGUIENTE.Enabled = False
ANTERIOR.Enabled = True
End If
End Sub
Private Sub ANTERIOR_Click()
Marca = 0

If Not (Data1.Recordset.BOF) Then
 
 Text2.Locked = True
 Text13.Visible = False
 Text3.Visible = True
 Text3.Locked = True
 Text4.Locked = True
 Text12.Locked = True
 MaskEdBox1.Enabled = False
 MaskEdBox2.Enabled = False
 Text10.Locked = True
 Text9.Locked = True
 Text8.Locked = True
 Text7.Locked = True
 
 
 Text11.Visible = True
 Data1.Recordset.MovePrevious
 If Not (Data1.Recordset.BOF) Then
  SIGUIENTE.Enabled = True
  ANTERIOR.Enabled = True
  Text11.Text = Data1.Recordset("ced")
  Text2.Text = Data1.Recordset("nom")
  Text3.Text = Data1.Recordset("direc")
  Text4.Text = Data1.Recordset("tlf")
  Text12.Text = Data1.Recordset("cargo")
  MaskEdBox1.Text = Data1.Recordset("fechaing")
  MaskEdBox2.Text = Data1.Recordset("fechanac")
  If Data1.Recordset("fechaegr") <> "" Then
   MaskEdBox3.Text = Data1.Recordset("fechaegr")
  Else
  MaskEdBox3.Text = "__/__/____"
  End If
  Text10.Text = Data1.Recordset("salario")
  Text9.Text = Data1.Recordset("ivss")
  Text8.Text = Data1.Recordset("spf")
  Text7.Text = Data1.Recordset("lph")
  
 Else
  Data1.Recordset.MoveNext
  SIGUIENTE.Enabled = True
  ANTERIOR.Enabled = False
 End If
Else
Data1.Recordset.MoveNext
SIGUIENTE.Enabled = True
ANTERIOR.Enabled = False
End If
End Sub

Private Sub buscar_Click()
Marca = 0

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
  salario.Visible = True
  Text1.Locked = True
  Text2.Locked = True
  Text13.Visible = False
  Text3.Visible = True
  
  Text3.Locked = True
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

Private Sub Text6_KeyPress(KeyAscii As Integer)
Marca = 0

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
  MaskEdBox1.Text = Data1.Recordset("fechaing")
  MaskEdBox2.Text = Data1.Recordset("fechanac")
  Text10.Text = Data1.Recordset("salario")
  Text9.Text = Data1.Recordset("ivss")
  Text8.Text = Data1.Recordset("spf")
  Text7.Text = Data1.Recordset("lph")
  salario.Visible = True
  Text1.Locked = True
  Text2.Locked = True
  Text13.Visible = False
  Text3.Visible = True

  Text3.Locked = True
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


