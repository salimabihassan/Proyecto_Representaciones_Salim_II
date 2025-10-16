VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Form60 
   Caption         =   "Consulta de Prestamos Activos"
   ClientHeight    =   6405
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12150
   LinkTopic       =   "Form60"
   Picture         =   "Consulta prestamo.frx":0000
   ScaleHeight     =   6405
   ScaleWidth      =   12150
   StartUpPosition =   3  'Windows Default
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\nominacov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   480
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   120
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CommandButton guardar 
      BackColor       =   &H8000000E&
      Caption         =   "Imprimir"
      Enabled         =   0   'False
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
      Picture         =   "Consulta prestamo.frx":3724AA
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Imprimir la Consulta Realizada"
      Top             =   5400
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Bindings        =   "Consulta prestamo.frx":373B3C
      Height          =   4335
      Left            =   240
      TabIndex        =   1
      Top             =   960
      Width           =   11655
      _ExtentX        =   20558
      _ExtentY        =   7646
      _Version        =   393216
      FixedCols       =   0
      BackColorBkg    =   -2147483645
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
      TabIndex        =   2
      Top             =   5640
      Width           =   3690
   End
End
Attribute VB_Name = "Form60"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rst As String
Dim Report As New CrystalReport13

Private Sub Form_Activate()
MSFlexGrid1.Cols = 8
MSFlexGrid1.ColWidth(0) = 900
MSFlexGrid1.ColWidth(1) = 1200
MSFlexGrid1.ColWidth(2) = 3000
MSFlexGrid1.ColWidth(3) = 1500
MSFlexGrid1.ColWidth(4) = 1500
MSFlexGrid1.ColWidth(5) = 1800

MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Cédula"
MSFlexGrid1.TextMatrix(0, 2) = "Nombre y Apellido"
MSFlexGrid1.TextMatrix(0, 3) = "Cant. Prestamo"
MSFlexGrid1.TextMatrix(0, 4) = "Bs.Cuota Sem."
MSFlexGrid1.TextMatrix(0, 5) = "Nº Cuotas Pagadas"
MSFlexGrid1.TextMatrix(0, 6) = "Fecha Prest."
MSFlexGrid1.TextMatrix(0, 7) = "Total Cuotas"
End Sub

Private Sub Form_Load()
Data1.RecordSource = "SELECT prestamo.codpres, prestamo.ced, trabajador.nom, prestamo.cant, prestamo.cuotabs, prestamo.nrocuota, prestamo.fecha, prestamo.totalcuota FROM prestamo INNER JOIN trabajador ON prestamo.ced = trabajador.ced where prestamo.cancelado=false"
Data1.Refresh
MSFlexGrid1.Cols = 8
MSFlexGrid1.ColWidth(0) = 900
MSFlexGrid1.ColWidth(1) = 1200
MSFlexGrid1.ColWidth(2) = 3000
MSFlexGrid1.ColWidth(3) = 1500
MSFlexGrid1.ColWidth(4) = 1500
MSFlexGrid1.ColWidth(5) = 1800

MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Cédula"
MSFlexGrid1.TextMatrix(0, 2) = "Nombre y Apellido"
MSFlexGrid1.TextMatrix(0, 3) = "Cant. Prestamo"
MSFlexGrid1.TextMatrix(0, 4) = "Bs.Cuota Sem."
MSFlexGrid1.TextMatrix(0, 5) = "Nº Cuotas Pagadas"
MSFlexGrid1.TextMatrix(0, 6) = "Fecha Prest."
MSFlexGrid1.TextMatrix(0, 7) = "Total Cuotas"

End Sub

Private Sub GUARDAR_Click()
Dim Conexion As ADODB.Connection
Dim rsusuario As ADODB.Recordset
Dim sql As String
Dim Conecta As String
Dim resi As String

'resi = "'" & DBCombo1.Text & "'"

Conecta = "Provider=Microsoft.Jet.Oledb.4.0;Persist Security Info=False;" _
            & " Data Source=" & App.Path & "\nominacov.mdb; Mode=Read"
Set Conexion = New ADODB.Connection
Set rsusuario = New ADODB.Recordset

Conexion.Open Conecta

sql = "SELECT trabajador.ced, trabajador.nom, trabajador.direc, trabajador.tlf, trabajador.Cargo, trabajador.salario, trabajador.fechanac, trabajador.fechaing FROM trabajador where trabajador.retirado=false"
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

Private Sub MSFlexGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me
End If

End Sub



