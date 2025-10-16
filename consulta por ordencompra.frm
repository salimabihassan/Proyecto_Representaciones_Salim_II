VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Form16 
   Caption         =   "Consulta de Ventas por Nº de Orden"
   ClientHeight    =   6510
   ClientLeft      =   2235
   ClientTop       =   2205
   ClientWidth     =   10470
   LinkTopic       =   "Form16"
   Picture         =   "consulta por ordencompra.frx":0000
   ScaleHeight     =   6510
   ScaleWidth      =   10470
   StartUpPosition =   1  'CenterOwner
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
      RecordSource    =   ""
      Top             =   0
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   2040
      TabIndex        =   1
      Top             =   480
      Width           =   1575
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
      Picture         =   "consulta por ordencompra.frx":1FA442
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Imprimir la Consulta Realizada"
      Top             =   5520
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Bindings        =   "consulta por ordencompra.frx":1FBAD4
      Height          =   4335
      Left            =   240
      TabIndex        =   2
      Top             =   1080
      Width           =   9975
      _ExtentX        =   17595
      _ExtentY        =   7646
      _Version        =   393216
      FixedCols       =   0
      BackColorBkg    =   -2147483629
      ScrollTrack     =   -1  'True
      SelectionMode   =   1
      AllowUserResizing=   1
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
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Nº de Orden"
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
      TabIndex        =   4
      Top             =   480
      Width           =   1125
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
      Left            =   3240
      TabIndex        =   3
      Top             =   5760
      Width           =   3690
   End
End
Attribute VB_Name = "Form16"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Report As New CrystalReport4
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
    
    Data1.RecordSource = "SELECT detallesventa.codventa, cliente.nomcli, detallesventa.orden, detallesventa.fecha_orden, venta.modprod, venta.cant, detallesventa.fecha, venta.precio FROM (producto INNER JOIN ((cliente INNER JOIN detallesventa ON cliente.rif = detallesventa.rif) INNER JOIN precio ON cliente.rif = precio.rif) ON producto.codprod = precio.codprod) INNER JOIN venta ON (producto.codprod = venta.codprod) AND (detallesventa.codventa = venta.codventa) AND (cliente.rif = venta.rif) WHERE (venta.precio) <> 0 and (detallesventa.orden)=" + Text1.Text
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

Private Sub Form_Activate()

MSFlexGrid1.Cols = 7

MSFlexGrid1.TextMatrix(0, 0) = "Nº Factura"
MSFlexGrid1.TextMatrix(0, 1) = "Razón Social"
MSFlexGrid1.TextMatrix(0, 2) = "Nº de Orden"
MSFlexGrid1.TextMatrix(0, 3) = "Fecha de Orden"
MSFlexGrid1.TextMatrix(0, 4) = "Descripción"
MSFlexGrid1.TextMatrix(0, 5) = "Cantidad"
MSFlexGrid1.TextMatrix(0, 6) = "Fecha de Fact."

MSFlexGrid1.ColWidth(1) = 4000
MSFlexGrid1.ColWidth(0) = 1100
MSFlexGrid1.ColWidth(2) = 1200
MSFlexGrid1.ColWidth(3) = 1500
MSFlexGrid1.ColWidth(4) = 3000
MSFlexGrid1.ColWidth(5) = 1500
MSFlexGrid1.ColWidth(6) = 1500
Text1.SetFocus



End Sub
Private Sub GUARDAR_Click()
If Text1.Text <> "" Then
j = MsgBox("¿Desea Imprimir la Consulta?", vbYesNo, "Aviso")
If j = vbYes Then
 presentacionpreliminar
End If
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

Private Sub Text1_Change()
If Not IsNumeric(Text1.Text) Then
Text1.Text = ""
End If

If Text1.Text <> "" Then
Data1.RecordSource = "SELECT detallesventa.codventa, cliente.nomcli, detallesventa.orden, detallesventa.fecha_orden, venta.modprod, venta.cant, detallesventa.fecha, venta.precio FROM (producto INNER JOIN ((cliente INNER JOIN detallesventa ON cliente.rif = detallesventa.rif) INNER JOIN precio ON cliente.rif = precio.rif) ON producto.codprod = precio.codprod) INNER JOIN venta ON (producto.codprod = venta.codprod) AND (detallesventa.codventa = venta.codventa) AND (cliente.rif = venta.rif) WHERE (detallesventa.anulada)=false and (venta.precio) <> 0 and (detallesventa.orden)=" + Text1.Text
Data1.Refresh


MSFlexGrid1.Cols = 7
MSFlexGrid1.TextMatrix(0, 0) = "Nº Factura"
MSFlexGrid1.TextMatrix(0, 1) = "Razón Social"
MSFlexGrid1.TextMatrix(0, 2) = "Nº de Orden"
MSFlexGrid1.TextMatrix(0, 3) = "Fecha de Orden"
MSFlexGrid1.TextMatrix(0, 4) = "Descripción"
MSFlexGrid1.TextMatrix(0, 5) = "Cantidad"
MSFlexGrid1.TextMatrix(0, 6) = "Fecha de Fact."

MSFlexGrid1.ColWidth(1) = 4000
MSFlexGrid1.ColWidth(0) = 1100
MSFlexGrid1.ColWidth(2) = 1200
MSFlexGrid1.ColWidth(3) = 1500
MSFlexGrid1.ColWidth(4) = 3000
MSFlexGrid1.ColWidth(5) = 1500
MSFlexGrid1.ColWidth(6) = 1500

MSFlexGrid1.ColAlignment(0) = 4
MSFlexGrid1.ColAlignment(1) = 4
MSFlexGrid1.ColAlignment(3) = 4
MSFlexGrid1.ColAlignment(5) = 4
MSFlexGrid1.ColAlignment(4) = 4
MSFlexGrid1.ColAlignment(6) = 4

End If
End Sub



Private Sub Text1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me

End If
End Sub
