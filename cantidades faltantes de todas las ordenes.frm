VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Form31 
   Caption         =   "Cantidades Faltantes de todas la ordenes"
   ClientHeight    =   7584
   ClientLeft      =   60
   ClientTop       =   456
   ClientWidth     =   12012
   LinkTopic       =   "Form31"
   Picture         =   "cantidades faltantes de todas las ordenes.frx":0000
   ScaleHeight     =   7584
   ScaleWidth      =   12012
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton buscar 
      BackColor       =   &H8000000E&
      Caption         =   "Buscar Empresa por Nombre"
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
      Left            =   4200
      Picture         =   "cantidades faltantes de todas las ordenes.frx":3724AA
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Seguir Agregando Productos a la Factura"
      Top             =   120
      Width           =   2415
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   1560
      TabIndex        =   5
      Top             =   600
      Width           =   1455
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   495
      Left            =   -720
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   -120
      Visible         =   0   'False
      Width           =   1815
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
      Left            =   360
      Picture         =   "cantidades faltantes de todas las ordenes.frx":37284D
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Imprimir la Consulta Realizada"
      Top             =   6600
      Width           =   975
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H8000000E&
      Caption         =   "Mostrar Precios"
      Height          =   435
      Left            =   9480
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   240
      Width           =   1695
   End
   Begin VB.TextBox Text2 
      Height          =   495
      Left            =   -720
      TabIndex        =   0
      Text            =   "Text2"
      Top             =   -240
      Visible         =   0   'False
      Width           =   1095
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Bindings        =   "cantidades faltantes de todas las ordenes.frx":373EDF
      Height          =   5055
      Left            =   240
      TabIndex        =   3
      Top             =   1320
      Width           =   11535
      _ExtentX        =   20341
      _ExtentY        =   8911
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
   Begin VB.Label Label1 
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
      ForeColor       =   &H80000007&
      Height          =   270
      Left            =   1080
      TabIndex        =   7
      Top             =   600
      Width           =   270
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Presione Escape para Salir"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   420
      Left            =   4200
      TabIndex        =   4
      Top             =   6840
      Width           =   3690
   End
End
Attribute VB_Name = "Form31"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Report As New CrystalReport9
Dim A As Integer
Dim sql As String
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
    
    Data1.RecordSource = Text2.Text
    Data1.Refresh
   
    
        
    
    Set Report = Nothing
    Report.PrinterSetup Me.hWnd

            Screen.MousePointer = vbHourglass
                Report.Database.SetDataSource Data1.Recordset
                Report.DiscardSavedData
                Report.PrintOut False, 1
                
            
                'CrystalReport1.ReportSource = Report
                'CrystalReport1.ViewReport
                'CrystalReport1.Zoom 1
            Screen.MousePointer = vbDefault
End Sub

Private Sub buscar_Click()
Form15.Show
Form15.Text1.Text = 4
End Sub

Private Sub Check1_Click()
If Check1.Value = 1 Then
   Data1.RecordSource = "SELECT orden.n_orden,producto.modprod, orden.precio, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli,orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.anulado)=false and (orden.entregado)=false and orden.rif = '" & Text1.Text & "'order by orden.n_orden"
   Data1.Refresh
   sql = "SELECT producto.modprod, orden.precio, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.anulado)=false and (orden.entregado)=false and orden.rif = '" & Text1.Text & "'order by orden.n_orden"
  
   MSFlexGrid1.TextMatrix(0, 0) = "Nro. Orden"
   MSFlexGrid1.TextMatrix(0, 1) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 2) = "Precio"
   MSFlexGrid1.TextMatrix(0, 3) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 4) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 5) = "Diferencia"

   MSFlexGrid1.ColWidth(0) = 1200
   MSFlexGrid1.ColWidth(1) = 5000
   MSFlexGrid1.ColWidth(2) = 1100
   MSFlexGrid1.ColWidth(3) = 1500
   MSFlexGrid1.ColWidth(4) = 1600
   MSFlexGrid1.ColWidth(5) = 1100
   MSFlexGrid1.SetFocus
  
  
  Else
  MSFlexGrid1.Cols = 5

   Data1.RecordSource = "SELECT orden.n_orden,producto.modprod, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.anulado)=false and (orden.entregado)=false and orden.rif = '" & Text1.Text & "'order by orden.n_orden"
   Data1.Refresh
   sql = "SELECT orden.n_orden,producto.modprod, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.anulado)=false and (orden.entregado)=false and orden.rif = '" & Text1.Text & "'order by orden.n_orden"
   
   MSFlexGrid1.TextMatrix(0, 0) = "Nro. Orden"
   MSFlexGrid1.TextMatrix(0, 1) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 3) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 4) = "Diferencia"
   
   MSFlexGrid1.ColWidth(0) = 1200
   MSFlexGrid1.ColWidth(1) = 5000
   MSFlexGrid1.ColWidth(2) = 1500
   MSFlexGrid1.ColWidth(3) = 1600
   MSFlexGrid1.ColWidth(4) = 1500
   MSFlexGrid1.SetFocus

  End If
End Sub

Private Sub Form_Activate()
MSFlexGrid1.SetFocus
End Sub

Private Sub guardar_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me

End If
End Sub

Private Sub MSFlexGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me

End If
End Sub

Private Sub GUARDAR_Click()

Text2.Text = sql
j = MsgBox("¿Desea Imprimir la Consulta?", vbYesNo, "Aviso")
If j = vbYes Then
 presentacionpreliminar
End If
End Sub
Private Sub Form_Load()
   
   MSFlexGrid1.Cols = 5

   Data1.RecordSource = "SELECT orden.n_orden,producto.modprod, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.anulado)=false and (orden.entregado)=false and orden.rif = '" & Text1.Text & "'order by orden.n_orden"
   Data1.Refresh
   sql = "SELECT orden.n_orden,producto.modprod, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.anulado)=false and (orden.entregado)=false and orden.rif = '" & Text1.Text & "'order by orden.n_orden"
   
   MSFlexGrid1.TextMatrix(0, 0) = "Nro. Orden"
   MSFlexGrid1.TextMatrix(0, 1) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 3) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 4) = "Diferencia"
   
   MSFlexGrid1.ColWidth(0) = 1200
   MSFlexGrid1.ColWidth(1) = 5000
   MSFlexGrid1.ColWidth(2) = 1500
   MSFlexGrid1.ColWidth(3) = 1600
   MSFlexGrid1.ColWidth(4) = 1500
   
   
  
End Sub



Private Sub Text1_Change()
MSFlexGrid1.Cols = 5

   Data1.RecordSource = "SELECT orden.n_orden,producto.modprod, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.anulado)=false and (orden.entregado)=false and orden.rif = '" & Text1.Text & "'order by orden.n_orden"
   Data1.Refresh
   sql = "SELECT orden.n_orden,producto.modprod, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.anulado)=false and (orden.entregado)=false and orden.rif = '" & Text1.Text & "'order by orden.n_orden"
   
   MSFlexGrid1.TextMatrix(0, 0) = "Nro. Orden"
   MSFlexGrid1.TextMatrix(0, 1) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 3) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 4) = "Diferencia"
   
   MSFlexGrid1.ColWidth(0) = 1200
   MSFlexGrid1.ColWidth(1) = 5000
   MSFlexGrid1.ColWidth(2) = 1500
   MSFlexGrid1.ColWidth(3) = 1600
   MSFlexGrid1.ColWidth(4) = 1500
   
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me
End If
End Sub
