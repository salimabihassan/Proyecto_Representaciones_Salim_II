VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Form26 
   Caption         =   "Cantidades Faltantes"
   ClientHeight    =   6972
   ClientLeft      =   4176
   ClientTop       =   4476
   ClientWidth     =   10464
   LinkTopic       =   "Form26"
   Picture         =   "consulta cantidades faltante.frx":0000
   ScaleHeight     =   6972
   ScaleWidth      =   10464
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Text2 
      Height          =   495
      Left            =   1920
      TabIndex        =   8
      Text            =   "Text2"
      Top             =   0
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H80000003&
      Caption         =   "Precios"
      Height          =   435
      Left            =   7800
      TabIndex        =   7
      Top             =   840
      Value           =   1  'Checked
      Width           =   1095
   End
   Begin VB.OptionButton Option2 
      BackColor       =   &H80000003&
      Caption         =   "Mostrar solo Cantidades Pendientes"
      Height          =   495
      Left            =   5640
      TabIndex        =   6
      Top             =   840
      Width           =   2175
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H80000003&
      Caption         =   "Mostrar todas las  Cantidades"
      Height          =   495
      Left            =   3960
      TabIndex        =   5
      Top             =   840
      Value           =   -1  'True
      Width           =   1695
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
      Picture         =   "consulta cantidades faltante.frx":1FA442
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Imprimir la Consulta Realizada"
      Top             =   6000
      Width           =   975
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   2040
      TabIndex        =   0
      Top             =   960
      Width           =   1575
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   495
      Left            =   840
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   0
      Visible         =   0   'False
      Width           =   1815
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Bindings        =   "consulta cantidades faltante.frx":1FBAD4
      Height          =   4335
      Left            =   240
      TabIndex        =   2
      Top             =   1560
      Width           =   9975
      _ExtentX        =   17590
      _ExtentY        =   7641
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
      Left            =   3240
      TabIndex        =   4
      Top             =   6240
      Width           =   3690
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Nº de Orden"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   840
      TabIndex        =   3
      Top             =   960
      Width           =   1125
   End
End
Attribute VB_Name = "Form26"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Report As New CrystalReport7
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
Private Sub Check1_Click()
If Option1.Value = True Then
 If Text1.Text <> "" Then
  If Check1.Value = 1 Then
   MSFlexGrid1.Cols = 5
   Data1.RecordSource = "SELECT producto.modprod, orden.precio, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where(orden.n_orden) = " + Text1.Text
   Data1.Refresh
   sql = "SELECT producto.modprod, orden.precio, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where(orden.n_orden) = " + Text1.Text

   MSFlexGrid1.TextMatrix(0, 0) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 1) = "Precio"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 3) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 4) = "Diferencia"

   MSFlexGrid1.ColWidth(0) = 4000
   MSFlexGrid1.ColWidth(1) = 1100
   MSFlexGrid1.ColWidth(2) = 1500
   MSFlexGrid1.ColWidth(3) = 1600
   MSFlexGrid1.ColWidth(4) = 1500

  Else
   MSFlexGrid1.Cols = 4

   Data1.RecordSource = "SELECT producto.modprod,orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where(orden.n_orden) = " + Text1.Text
   Data1.Refresh
   sql = "SELECT producto.modprod, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where(orden.n_orden) = " + Text1.Text
   
   MSFlexGrid1.TextMatrix(0, 0) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 1) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 3) = "Diferencia"

MSFlexGrid1.ColWidth(0) = 4000
MSFlexGrid1.ColWidth(1) = 1500
MSFlexGrid1.ColWidth(2) = 1600
MSFlexGrid1.ColWidth(3) = 1500

   End If
 End If
End If
If Option2.Value = True Then
 If Text1.Text <> "" Then
  If Check1.Value = 1 Then
   Data1.RecordSource = "SELECT producto.modprod, orden.precio, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.entregado)=false and (orden.n_orden) = " + Text1.Text
   Data1.Refresh
   sql = "SELECT producto.modprod, orden.precio, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.entregado)=false and (orden.n_orden) = " + Text1.Text
  
   MSFlexGrid1.TextMatrix(0, 0) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 1) = "Precio"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 3) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 4) = "Diferencia"

   MSFlexGrid1.ColWidth(0) = 4000
   MSFlexGrid1.ColWidth(1) = 1100
   MSFlexGrid1.ColWidth(2) = 1500
   MSFlexGrid1.ColWidth(3) = 1600
   MSFlexGrid1.ColWidth(4) = 1500

  
  
  Else
  MSFlexGrid1.Cols = 4

   Data1.RecordSource = "SELECT producto.modprod, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.entregado)=false and (orden.n_orden) = " + Text1.Text
   Data1.Refresh
   sql = "SELECT producto.modprod, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.entregado)=false and (orden.n_orden) = " + Text1.Text

   MSFlexGrid1.TextMatrix(0, 0) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 1) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 3) = "Diferencia"

   MSFlexGrid1.ColWidth(0) = 4000
   MSFlexGrid1.ColWidth(1) = 1500
   MSFlexGrid1.ColWidth(2) = 1600
   MSFlexGrid1.ColWidth(3) = 1500

  End If
 End If
End If


End Sub

Private Sub Form_Activate()

MSFlexGrid1.Cols = 5

MSFlexGrid1.TextMatrix(0, 0) = "Descripción"
MSFlexGrid1.TextMatrix(0, 1) = "Precio"
MSFlexGrid1.TextMatrix(0, 2) = "Cant. Pedida"
MSFlexGrid1.TextMatrix(0, 3) = "Cant. Entregada"
MSFlexGrid1.TextMatrix(0, 4) = "Diferencia"

MSFlexGrid1.ColWidth(0) = 4000
MSFlexGrid1.ColWidth(1) = 1100
MSFlexGrid1.ColWidth(2) = 1500
MSFlexGrid1.ColWidth(3) = 1600
MSFlexGrid1.ColWidth(4) = 1500
Text1.SetFocus

MSFlexGrid1.ColAlignment(0) = 4
MSFlexGrid1.ColAlignment(1) = 4
MSFlexGrid1.ColAlignment(3) = 4
MSFlexGrid1.ColAlignment(4) = 4


End Sub
Private Sub GUARDAR_Click()

Text2.Text = sql
j = MsgBox("¿Desea Imprimir la Consulta?", vbYesNo, "Aviso")
If j = vbYes Then
 presentacionpreliminar
End If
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



Private Sub Option1_Click()
If Option1.Value = True Then
 If Text1.Text <> "" Then
  If Check1.Value = 1 Then
   MSFlexGrid1.Cols = 5
   Data1.RecordSource = "SELECT producto.modprod, orden.precio, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where(orden.n_orden) = " + Text1.Text
   Data1.Refresh
   sql = "SELECT producto.modprod, orden.precio, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where(orden.n_orden) = " + Text1.Text

   MSFlexGrid1.TextMatrix(0, 0) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 1) = "Precio"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 3) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 4) = "Diferencia"

   MSFlexGrid1.ColWidth(0) = 4000
   MSFlexGrid1.ColWidth(1) = 1100
   MSFlexGrid1.ColWidth(2) = 1500
   MSFlexGrid1.ColWidth(3) = 1600
   MSFlexGrid1.ColWidth(4) = 1500

  Else
   MSFlexGrid1.Cols = 4

   Data1.RecordSource = "SELECT producto.modprod,orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where(orden.n_orden) = " + Text1.Text
   Data1.Refresh
   sql = "SELECT producto.modprod, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where(orden.n_orden) = " + Text1.Text
   
   MSFlexGrid1.TextMatrix(0, 0) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 1) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 3) = "Diferencia"

MSFlexGrid1.ColWidth(0) = 4000
MSFlexGrid1.ColWidth(1) = 1500
MSFlexGrid1.ColWidth(2) = 1600
MSFlexGrid1.ColWidth(3) = 1500

   End If
 End If
End If
If Option2.Value = True Then
 If Text1.Text <> "" Then
  If Check1.Value = 1 Then
   Data1.RecordSource = "SELECT producto.modprod, orden.precio, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.entregado)=false and (orden.n_orden) = " + Text1.Text
   Data1.Refresh
   sql = "SELECT producto.modprod, orden.precio, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.entregado)=false and (orden.n_orden) = " + Text1.Text
  
   MSFlexGrid1.TextMatrix(0, 0) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 1) = "Precio"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 3) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 4) = "Diferencia"

   MSFlexGrid1.ColWidth(0) = 4000
   MSFlexGrid1.ColWidth(1) = 1100
   MSFlexGrid1.ColWidth(2) = 1500
   MSFlexGrid1.ColWidth(3) = 1600
   MSFlexGrid1.ColWidth(4) = 1500

  
  
  Else
  MSFlexGrid1.Cols = 4

   Data1.RecordSource = "SELECT producto.modprod, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.entregado)=false and (orden.n_orden) = " + Text1.Text
   Data1.Refresh
   sql = "SELECT producto.modprod, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.entregado)=false and (orden.n_orden) = " + Text1.Text

   MSFlexGrid1.TextMatrix(0, 0) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 1) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 3) = "Diferencia"

   MSFlexGrid1.ColWidth(0) = 4000
   MSFlexGrid1.ColWidth(1) = 1500
   MSFlexGrid1.ColWidth(2) = 1600
   MSFlexGrid1.ColWidth(3) = 1500

  End If
 End If
End If
End Sub

Private Sub Option2_Click()
If Option1.Value = True Then
 If Text1.Text <> "" Then
  If Check1.Value = 1 Then
   MSFlexGrid1.Cols = 5
   Data1.RecordSource = "SELECT producto.modprod, orden.precio, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where(orden.n_orden) = " + Text1.Text
   Data1.Refresh
   sql = "SELECT producto.modprod, orden.precio, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where(orden.n_orden) = " + Text1.Text

   MSFlexGrid1.TextMatrix(0, 0) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 1) = "Precio"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 3) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 4) = "Diferencia"

   MSFlexGrid1.ColWidth(0) = 4000
   MSFlexGrid1.ColWidth(1) = 1100
   MSFlexGrid1.ColWidth(2) = 1500
   MSFlexGrid1.ColWidth(3) = 1600
   MSFlexGrid1.ColWidth(4) = 1500

  Else
   MSFlexGrid1.Cols = 4

   Data1.RecordSource = "SELECT producto.modprod,orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where(orden.n_orden) = " + Text1.Text
   Data1.Refresh
   sql = "SELECT producto.modprod, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where(orden.n_orden) = " + Text1.Text
   
   MSFlexGrid1.TextMatrix(0, 0) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 1) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 3) = "Diferencia"

MSFlexGrid1.ColWidth(0) = 4000
MSFlexGrid1.ColWidth(1) = 1500
MSFlexGrid1.ColWidth(2) = 1600
MSFlexGrid1.ColWidth(3) = 1500

   End If
 End If
End If
If Option2.Value = True Then
 If Text1.Text <> "" Then
  If Check1.Value = 1 Then
   Data1.RecordSource = "SELECT producto.modprod, orden.precio, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.entregado)=false and (orden.n_orden) = " + Text1.Text
   Data1.Refresh
   sql = "SELECT producto.modprod, orden.precio, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.entregado)=false and (orden.n_orden) = " + Text1.Text
  
   MSFlexGrid1.TextMatrix(0, 0) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 1) = "Precio"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 3) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 4) = "Diferencia"

   MSFlexGrid1.ColWidth(0) = 4000
   MSFlexGrid1.ColWidth(1) = 1100
   MSFlexGrid1.ColWidth(2) = 1500
   MSFlexGrid1.ColWidth(3) = 1600
   MSFlexGrid1.ColWidth(4) = 1500

  
  
  Else
  MSFlexGrid1.Cols = 4

   Data1.RecordSource = "SELECT producto.modprod, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.entregado)=false and (orden.n_orden) = " + Text1.Text
   Data1.Refresh
   sql = "SELECT producto.modprod, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.entregado)=false and (orden.n_orden) = " + Text1.Text

   MSFlexGrid1.TextMatrix(0, 0) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 1) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 3) = "Diferencia"

   MSFlexGrid1.ColWidth(0) = 4000
   MSFlexGrid1.ColWidth(1) = 1500
   MSFlexGrid1.ColWidth(2) = 1600
   MSFlexGrid1.ColWidth(3) = 1500

  End If
 End If
End If
End Sub



Private Sub Text1_Change()
If Not IsNumeric(Text1.Text) Then
Text1.Text = ""
End If
If Option1.Value = True Then
 If Text1.Text <> "" Then
  If Check1.Value = 1 Then
   MSFlexGrid1.Cols = 5
   Data1.RecordSource = "SELECT producto.modprod, orden.precio, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where(orden.n_orden) = " + Text1.Text
   Data1.Refresh
   sql = "SELECT producto.modprod, orden.precio, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where(orden.n_orden) = " + Text1.Text

   MSFlexGrid1.TextMatrix(0, 0) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 1) = "Precio"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 3) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 4) = "Diferencia"

   MSFlexGrid1.ColWidth(0) = 4000
   MSFlexGrid1.ColWidth(1) = 1100
   MSFlexGrid1.ColWidth(2) = 1500
   MSFlexGrid1.ColWidth(3) = 1600
   MSFlexGrid1.ColWidth(4) = 1500

  Else
   MSFlexGrid1.Cols = 4

   Data1.RecordSource = "SELECT producto.modprod,orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where(orden.n_orden) = " + Text1.Text
   Data1.Refresh
   sql = "SELECT producto.modprod, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where(orden.n_orden) = " + Text1.Text
   
   MSFlexGrid1.TextMatrix(0, 0) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 1) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 3) = "Diferencia"

MSFlexGrid1.ColWidth(0) = 4000
MSFlexGrid1.ColWidth(1) = 1500
MSFlexGrid1.ColWidth(2) = 1600
MSFlexGrid1.ColWidth(3) = 1500

   End If
 End If
End If
If Option2.Value = True Then
 If Text1.Text <> "" Then
  If Check1.Value = 1 Then
   Data1.RecordSource = "SELECT producto.modprod, orden.precio, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.entregado)=false and (orden.n_orden) = " + Text1.Text
   Data1.Refresh
   sql = "SELECT producto.modprod, orden.precio, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.entregado)=false and (orden.n_orden) = " + Text1.Text
  
   MSFlexGrid1.TextMatrix(0, 0) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 1) = "Precio"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 3) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 4) = "Diferencia"

   MSFlexGrid1.ColWidth(0) = 4000
   MSFlexGrid1.ColWidth(1) = 1100
   MSFlexGrid1.ColWidth(2) = 1500
   MSFlexGrid1.ColWidth(3) = 1600
   MSFlexGrid1.ColWidth(4) = 1500

  
  
  Else
  MSFlexGrid1.Cols = 4

   Data1.RecordSource = "SELECT producto.modprod, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.entregado)=false and (orden.n_orden) = " + Text1.Text
   Data1.Refresh
   sql = "SELECT producto.modprod, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli, orden.n_orden, orden.fecha_orden FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.entregado)=false and (orden.n_orden) = " + Text1.Text

   MSFlexGrid1.TextMatrix(0, 0) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 1) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 3) = "Diferencia"

   MSFlexGrid1.ColWidth(0) = 4000
   MSFlexGrid1.ColWidth(1) = 1500
   MSFlexGrid1.ColWidth(2) = 1600
   MSFlexGrid1.ColWidth(3) = 1500

  End If
 End If
End If

End Sub



Private Sub Text1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me

End If
End Sub

