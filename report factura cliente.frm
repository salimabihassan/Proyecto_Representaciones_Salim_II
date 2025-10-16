VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Form11 
   Caption         =   "Consulta de Facturas por Clientes"
   ClientHeight    =   7635
   ClientLeft      =   1425
   ClientTop       =   2010
   ClientWidth     =   12195
   LinkTopic       =   "Form11"
   Picture         =   "report factura cliente.frx":0000
   ScaleHeight     =   7635
   ScaleWidth      =   12195
   StartUpPosition =   1  'CenterOwner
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
      Left            =   3480
      Picture         =   "report factura cliente.frx":3724AA
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Seguir Agregando Productos a la Factura"
      Top             =   240
      Width           =   2055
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
      Left            =   360
      Picture         =   "report factura cliente.frx":37284D
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Imprimir la Consulta Realizada"
      Top             =   6720
      Width           =   975
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   1440
      TabIndex        =   0
      Top             =   600
      Width           =   1575
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   480
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   0
      Visible         =   0   'False
      Width           =   2295
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Bindings        =   "report factura cliente.frx":373EDF
      Height          =   5055
      Left            =   240
      TabIndex        =   2
      Top             =   1560
      Width           =   11655
      _ExtentX        =   20558
      _ExtentY        =   8916
      _Version        =   393216
      FixedCols       =   0
      BackColorBkg    =   -2147483629
      ScrollTrack     =   -1  'True
      SelectionMode   =   1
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
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Presione Escape para Salir"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   420
      Left            =   4320
      TabIndex        =   4
      Top             =   6960
      Width           =   3690
   End
   Begin VB.Label Label3 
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
      Height          =   270
      Left            =   840
      TabIndex        =   3
      Top             =   720
      Width           =   270
   End
End
Attribute VB_Name = "Form11"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rst As String
Dim Report As New CrystalReport3

Private Sub buscar_Click()
Form15.Show
Form15.Text1.Text = 2
End Sub

Private Sub Form_Activate()
Data1.RecordSource = "SELECT cliente.rif, cliente.nomcli, venta.modprod, venta.cant, venta.precio, detallesventa.codventa, detallesventa.fecha, detallesventa.orden, detallesventa.total FROM (cliente INNER JOIN detallesventa ON cliente.rif = detallesventa.rif) INNER JOIN venta ON (cliente.rif = venta.rif) AND (detallesventa.codventa = venta.codventa) where precio>0 and detallesventa.anulada=false and venta.rif = '" & Text1.Text & "'  "
Data1.Refresh
MSFlexGrid1.TextMatrix(0, 0) = "Rif"
MSFlexGrid1.TextMatrix(0, 1) = "Razón Social"
MSFlexGrid1.TextMatrix(0, 2) = "Modelo"
MSFlexGrid1.TextMatrix(0, 3) = "Cantidad"
MSFlexGrid1.TextMatrix(0, 4) = "Precio"
MSFlexGrid1.TextMatrix(0, 5) = "Nº Factura"
MSFlexGrid1.TextMatrix(0, 6) = "Fecha"
MSFlexGrid1.TextMatrix(0, 7) = "Nº Orden"
MSFlexGrid1.TextMatrix(0, 8) = "Total a Pagar"
MSFlexGrid1.ColWidth(1) = 5000
MSFlexGrid1.ColWidth(2) = 4000
MSFlexGrid1.ColWidth(5) = 1200
End Sub


Private Sub GUARDAR_Click()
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

sql = "SELECT cliente.rif, cliente.nomcli, venta.modprod, venta.precio, detallesventa.codventa, detallesventa.fecha, detallesventa.orden, detallesventa.total FROM (cliente INNER JOIN detallesventa ON cliente.rif = detallesventa.rif) INNER JOIN venta ON (cliente.rif = venta.rif) AND (detallesventa.codventa = venta.codventa) where precio>0 and venta.rif = '" & Text1.Text & "'  "
Data1.Refresh
rsusuario.Open sql, Conexion, adOpenStatic, adLockReadOnly

Set Report = Nothing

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



Private Sub MSFlexGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me
End If
End Sub

Private Sub Text1_Change()
If Text1 <> "" Then
Data1.RecordSource = "SELECT cliente.rif, cliente.nomcli, venta.modprod, venta.cant, venta.precio, detallesventa.codventa, detallesventa.fecha, detallesventa.orden, detallesventa.total FROM (cliente INNER JOIN detallesventa ON cliente.rif = detallesventa.rif) INNER JOIN venta ON (cliente.rif = venta.rif) AND (detallesventa.codventa = venta.codventa) where precio>0 and detallesventa.anulada=false and venta.rif = '" & Text1.Text & "'  "
Data1.Refresh
MSFlexGrid1.TextMatrix(0, 0) = "Rif"
MSFlexGrid1.TextMatrix(0, 1) = "Razón Social"
MSFlexGrid1.TextMatrix(0, 2) = "Modelo"
MSFlexGrid1.TextMatrix(0, 3) = "Cantidad"
MSFlexGrid1.TextMatrix(0, 4) = "Precio"
MSFlexGrid1.TextMatrix(0, 5) = "Nº Factura"
MSFlexGrid1.TextMatrix(0, 6) = "Fecha"
MSFlexGrid1.TextMatrix(0, 7) = "Nº Orden"
MSFlexGrid1.TextMatrix(0, 8) = "Total a Pagar"
MSFlexGrid1.ColWidth(1) = 5000
MSFlexGrid1.ColWidth(2) = 4000
MSFlexGrid1.ColWidth(5) = 1200
End If
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me
End If
End Sub



