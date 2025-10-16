VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Form13 
   Caption         =   "Consulta de Cliente por Nombre"
   ClientHeight    =   6240
   ClientLeft      =   2160
   ClientTop       =   2685
   ClientWidth     =   10395
   LinkTopic       =   "Form13"
   Picture         =   "Consulta de clientes por nombre.frx":0000
   ScaleHeight     =   6240
   ScaleWidth      =   10395
   StartUpPosition =   1  'CenterOwner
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
      Picture         =   "Consulta de clientes por nombre.frx":1FA442
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Imprimir la Consulta Realizada"
      Top             =   5280
      Width           =   975
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   2160
      TabIndex        =   0
      Top             =   240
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
      Left            =   840
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   0
      Visible         =   0   'False
      Width           =   1455
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Bindings        =   "Consulta de clientes por nombre.frx":1FBAD4
      Height          =   4335
      Left            =   240
      TabIndex        =   2
      Top             =   840
      Width           =   9975
      _ExtentX        =   17595
      _ExtentY        =   7646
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
      Left            =   3480
      TabIndex        =   4
      Top             =   5520
      Width           =   3690
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Razón Social"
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
      Top             =   360
      Width           =   1185
   End
End
Attribute VB_Name = "Form13"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rst As String
Dim Report As New CrystalReport2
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

sql = "SELECT cliente.rif, cliente.nomcli, cliente.dircli, cliente.tlfcli FROM cliente Where nomcli >= '" & Text1.Text & "'  order by nomcli asc"
Data1.Refresh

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

Private Sub Form_Activate()
A = 0
Text1.SetFocus
Data1.RecordSource = "SELECT cliente.rif, cliente.nomcli, cliente.dircli, cliente.tlfcli FROM cliente "
Data1.Refresh
MSFlexGrid1.Cols = 4
MSFlexGrid1.ColWidth(0) = 1500
MSFlexGrid1.ColWidth(1) = 3000
MSFlexGrid1.ColWidth(2) = 5000
MSFlexGrid1.ColWidth(3) = 2000
MSFlexGrid1.TextMatrix(0, 0) = "Rif"
MSFlexGrid1.TextMatrix(0, 1) = "Nombre o Razón Social"
MSFlexGrid1.TextMatrix(0, 2) = "Dirección"
MSFlexGrid1.TextMatrix(0, 3) = "Telefonos"
End Sub





Private Sub MSFlexGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me
End If

End Sub

Private Sub Text1_Change()
If Text1.Text <> "" Then
Data1.RecordSource = "SELECT cliente.rif, cliente.nomcli, cliente.dircli, cliente.tlfcli FROM cliente Where nomcli >= '" & Text1.Text & "'  "
Data1.Refresh
MSFlexGrid1.Cols = 4
MSFlexGrid1.ColWidth(0) = 1000
MSFlexGrid1.ColWidth(1) = 2500
MSFlexGrid1.ColWidth(2) = 3000
MSFlexGrid1.ColWidth(3) = 2000
MSFlexGrid1.TextMatrix(0, 0) = "Rif"
MSFlexGrid1.TextMatrix(0, 1) = "Nombre o Razón Social"
MSFlexGrid1.TextMatrix(0, 2) = "Dirección"
MSFlexGrid1.TextMatrix(0, 3) = "Telefonos"
End If

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me
End If
End Sub

