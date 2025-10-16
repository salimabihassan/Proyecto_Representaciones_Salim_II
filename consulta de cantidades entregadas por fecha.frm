VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Form38 
   Caption         =   "Consulta de Cantidades Entregadas por Fecha"
   ClientHeight    =   8520
   ClientLeft      =   60
   ClientTop       =   456
   ClientWidth     =   12516
   LinkTopic       =   "Form38"
   Picture         =   "consulta de cantidades entregadas por fecha.frx":0000
   ScaleHeight     =   8520
   ScaleWidth      =   12516
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Text4 
      Height          =   285
      Left            =   240
      TabIndex        =   18
      Text            =   "Text4"
      Top             =   480
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   1440
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "ventasfecha"
      Top             =   0
      Visible         =   0   'False
      Width           =   2100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H80000003&
      Caption         =   "Desde"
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
      Left            =   3840
      TabIndex        =   13
      Top             =   1800
      Visible         =   0   'False
      Width           =   3975
      Begin VB.CommandButton Command3 
         Caption         =   "OK"
         Height          =   255
         Left            =   1560
         TabIndex        =   17
         Top             =   1200
         Width           =   855
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Left            =   360
         TabIndex        =   16
         Text            =   "Dia"
         Top             =   600
         Width           =   855
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Left            =   1560
         TabIndex        =   15
         Text            =   "Mes"
         Top             =   600
         Width           =   855
      End
      Begin VB.ComboBox Combo5 
         Height          =   315
         Left            =   2760
         TabIndex        =   14
         Text            =   "Año"
         Top             =   600
         Width           =   855
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H80000013&
      Caption         =   "Hasta"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   1695
      Left            =   3840
      TabIndex        =   8
      Top             =   1800
      Visible         =   0   'False
      Width           =   3975
      Begin VB.CommandButton Command4 
         Caption         =   "Ok"
         Height          =   255
         Left            =   1680
         TabIndex        =   12
         Top             =   1200
         Width           =   855
      End
      Begin VB.ComboBox Combo3 
         Height          =   315
         Left            =   360
         TabIndex        =   11
         Text            =   "Dia"
         Top             =   600
         Width           =   975
      End
      Begin VB.ComboBox Combo4 
         Height          =   315
         Left            =   1680
         TabIndex        =   10
         Text            =   "Mes"
         Top             =   600
         Width           =   855
      End
      Begin VB.ComboBox Combo6 
         Height          =   315
         Left            =   2880
         TabIndex        =   9
         Text            =   "Año"
         Top             =   600
         Width           =   855
      End
   End
   Begin VB.CommandButton Command7 
      BackColor       =   &H8000000B&
      Caption         =   "&Imprimir"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   870
      Left            =   6600
      Picture         =   "consulta de cantidades entregadas por fecha.frx":3724AA
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Imprimir la Consulta Realizada"
      Top             =   7440
      Width           =   1335
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   1080
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   480
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.CommandButton Command6 
      BackColor       =   &H8000000B&
      Caption         =   "&Salir"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   870
      Left            =   7920
      Picture         =   "consulta de cantidades entregadas por fecha.frx":373B3C
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Salir al Menú Principal"
      Top             =   7440
      Width           =   1095
   End
   Begin VB.CommandButton Command5 
      BackColor       =   &H8000000B&
      Caption         =   "Consultar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   870
      Left            =   5400
      Picture         =   "consulta de cantidades entregadas por fecha.frx":37423E
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Ejecutar la Consulta (Solo Funciona Si las Casillas Superiores Desde y Hasta Tienen Fechas)"
      Top             =   7440
      Width           =   1215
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
      Height          =   375
      Left            =   5040
      TabIndex        =   4
      Top             =   360
      Width           =   1335
   End
   Begin VB.TextBox Text2 
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3480
      TabIndex        =   3
      Top             =   360
      Width           =   1335
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   1320
      TabIndex        =   2
      Top             =   120
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H8000000B&
      Caption         =   "Hasta"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   870
      Left            =   4200
      Picture         =   "consulta de cantidades entregadas por fecha.frx":3745E1
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Fecha Final de la Consulta"
      Top             =   7440
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H8000000B&
      Caption         =   "Desde"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   870
      Left            =   3000
      Picture         =   "consulta de cantidades entregadas por fecha.frx":374A13
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Fecha Inicio de la Consulta"
      Top             =   7440
      Width           =   1215
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Bindings        =   "consulta de cantidades entregadas por fecha.frx":374E45
      Height          =   6015
      Left            =   240
      TabIndex        =   19
      Top             =   960
      Width           =   12015
      _ExtentX        =   21188
      _ExtentY        =   10605
      _Version        =   393216
      FixedCols       =   0
      BackColorBkg    =   -2147483645
      ScrollTrack     =   -1  'True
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
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      BackStyle       =   0  'Transparent
      Caption         =   "Hasta"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   5280
      TabIndex        =   21
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      BackStyle       =   0  'Transparent
      Caption         =   "Desde"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3720
      TabIndex        =   20
      Top             =   120
      Width           =   975
   End
End
Attribute VB_Name = "Form38"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim desde As String
Dim codventa As Integer
Dim hasta As String
Dim rst As String
Dim parametro As String
Dim dia As Integer
Dim mes As Integer
Dim año As Integer
Dim F As String
Dim h As String
Dim Report As New CrystalReport11

Private Sub Command1_Click()
Frame1.Visible = True
End Sub

Private Sub Command2_Click()
If Text1.Text <> "" Then
Frame2.Visible = True
Else
MsgBox ("Primero seleccione el paramatro desde")
End If
End Sub

Private Sub Command3_Click()
If IsNumeric(Combo1.Text) = True And IsNumeric(Combo2.Text) = True And IsNumeric(Combo5.Text) = True Then
dia = Combo1.Text
mes = Combo2.Text
año = Combo5.Text
Frame1.Visible = False
Text1.Text = 1
desde = "#" & mes & "/" & dia & "/" & año & "#"
F = dia & "/" & mes & "/" & año
End If
End Sub

Private Sub Command4_Click()
If IsNumeric(Combo3.Text) = True And IsNumeric(Combo4.Text) = True And IsNumeric(Combo6.Text) = True Then
dia = Combo3.Text
mes = Combo4.Text
año = Combo5.Text
hasta = "#" & mes & "/" & dia & "/" & año & "#"
h = dia & "/" & mes & "/" & año
Frame2.Visible = False
Text2.Text = F
Text3.Text = h
End If
End Sub

Private Sub Command5_Click()



Text4.Text = 0

On Error Resume Next
If Text1.Text <> "" Then

Data1.RecordSource = "SELECT cliente.rif, cliente.nomcli,venta.modprod,venta.cant,venta.precio, detallesventa.codventa, detallesventa.fecha, detallesventa.orden FROM (cliente INNER JOIN detallesventa ON cliente.rif = detallesventa.rif) INNER JOIN venta ON (cliente.rif = venta.rif) AND (detallesventa.codventa = venta.codventa) WHERE (detallesventa.anulada=false and ((detallesventa.fecha) between " & desde & " and " & hasta & "));"
Data1.Refresh

MSFlexGrid1.TextMatrix(0, 0) = "Rif"
MSFlexGrid1.TextMatrix(0, 1) = "Razón Social"
MSFlexGrid1.TextMatrix(0, 2) = "Modelo"
MSFlexGrid1.TextMatrix(0, 3) = "Cantidad"
MSFlexGrid1.TextMatrix(0, 4) = "Precio"
MSFlexGrid1.TextMatrix(0, 5) = "Nº Factura"
MSFlexGrid1.TextMatrix(0, 6) = "Fecha"
MSFlexGrid1.TextMatrix(0, 7) = "Nº Orden"
MSFlexGrid1.ColWidth(1) = 4000
MSFlexGrid1.ColWidth(2) = 5000
MSFlexGrid1.ColWidth(5) = 1200

Else
MsgBox ("Debe Elegir los parametros de fecha correctos")
End If
End Sub

Private Sub Command6_Click()
    Text1.Text = ""
    Unload Me
    
End Sub


Private Sub Command7_Click()
Dim Conexion As ADODB.Connection
Dim rsusuario As ADODB.Recordset
Dim sql As String
Dim Conecta As String
Dim resi As String

'resi = "'" & DBCombo1.Text & "'"

Conecta = "Provider=Microsoft.Jet.Oledb.4.0;Persist Security Info=False;" _
            & " Data Source=" & App.Path & "\facturacionconv.mdb; Mode=Read"
Set Conexion = New ADODB.Connection
Set rsusuario = New ADODB.Recordset

Conexion.Open Conecta

sql = "SELECT cliente.rif, cliente.nomcli,venta.modprod,venta.cant,venta.precio, detallesventa.codventa, detallesventa.fecha, detallesventa.orden FROM (cliente INNER JOIN detallesventa ON cliente.rif = detallesventa.rif) INNER JOIN venta ON (cliente.rif = venta.rif) AND (detallesventa.codventa = venta.codventa) WHERE (detallesventa.anulada=false and ((detallesventa.fecha) between " & desde & " and " & hasta & "));"
Data1.Refresh
rsusuario.Open sql, Conexion, adOpenStatic, adLockReadOnly

Set Report = Nothing
Report.PrinterSetup Me.hWnd

With rsusuario
        If Not (.BOF And .EOF) Then
            Screen.MousePointer = vbHourglass
                Report.Database.SetDataSource rsusuario
                Report.DiscardSavedData
                Report.PrintOut False, 1
                'vwFactura.ReportSource = Report
                'vwFactura.
                'vwFactura.Zoom 75
            Screen.MousePointer = vbDefault
            
        End If
    End With
    rsusuario.Close
End Sub



Private Sub Form_Load()
Me.Data1.DatabaseName = App.Path & "\facturacionconv.mdb"
    Dim dd As Integer
    For dd = 1 To 31
        Combo1.AddItem dd
    Next dd
    
    Dim md As Integer
    For md = 1 To 12
        Combo2.AddItem md
    Next md
    
    Dim ad As Integer
    For ad = 2007 To 2020
        Combo5.AddItem ad
    Next ad
    
    Dim dh As Integer
    For dh = 1 To 31
        Combo3.AddItem dh
    Next dh
    
    Dim mh As Integer
    For mh = 1 To 12
        Combo4.AddItem mh
    Next mh
    
       Dim ah As Integer
    For ah = 2007 To 2020
        Combo6.AddItem ah
    Next ah

MSFlexGrid1.Cols = 7







End Sub






