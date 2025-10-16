VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Form37 
   Caption         =   "Consulta de Retención"
   ClientHeight    =   7728
   ClientLeft      =   1632
   ClientTop       =   2832
   ClientWidth     =   14160
   LinkTopic       =   "Form37"
   Picture         =   "Consulta de retenciones.frx":0000
   ScaleHeight     =   7728
   ScaleWidth      =   14160
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Text4 
      Height          =   375
      Left            =   5280
      TabIndex        =   11
      Top             =   3120
      Width           =   2655
   End
   Begin VB.CommandButton imprimir 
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
      Left            =   6360
      Picture         =   "Consulta de retenciones.frx":3724AA
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Imprimir la Consulta Realizada"
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton salir 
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
      Left            =   7680
      Picture         =   "Consulta de retenciones.frx":373B3C
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Salir al Menú Principal"
      Top             =   6720
      Width           =   1095
   End
   Begin VB.CommandButton consultar 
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
      Left            =   5160
      Picture         =   "Consulta de retenciones.frx":37423E
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Ejecutar la Consulta (Solo Funciona Si las Casillas Superiores Desde y Hasta Tienen Fechas)"
      Top             =   6720
      Width           =   1215
   End
   Begin VB.Data Data3 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\retencioncov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   495
      Left            =   3720
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   120
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\retencioncov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   495
      Left            =   1920
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "retencion"
      Top             =   120
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\retencioncov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   495
      Left            =   120
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "proveedor"
      Top             =   120
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H80000003&
      Caption         =   "Datos Relevantes para la Consulta"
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
      Height          =   1935
      Left            =   3480
      TabIndex        =   1
      Top             =   960
      Width           =   6135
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
         Height          =   390
         Left            =   4320
         TabIndex        =   6
         Top             =   480
         Width           =   1095
      End
      Begin VB.TextBox Text1 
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
         Left            =   1080
         TabIndex        =   3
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
         Height          =   615
         Left            =   1080
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   2
         Top             =   1080
         Width           =   4335
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nro. Factura"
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
         Left            =   3000
         TabIndex        =   7
         Top             =   480
         Width           =   1140
      End
      Begin VB.Label Label2 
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
         ForeColor       =   &H80000006&
         Height          =   270
         Left            =   240
         TabIndex        =   5
         Top             =   480
         Width           =   270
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
         TabIndex        =   4
         Top             =   1200
         Width           =   765
      End
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Bindings        =   "Consulta de retenciones.frx":3745E1
      Height          =   2175
      Left            =   120
      TabIndex        =   0
      Top             =   3720
      Width           =   13695
      _ExtentX        =   24151
      _ExtentY        =   3831
      _Version        =   393216
      Rows            =   3
      Cols            =   13
      FixedCols       =   0
      RowHeightMin    =   100
      BackColor       =   -2147483628
      BackColorBkg    =   -2147483645
      GridColor       =   0
      WordWrap        =   -1  'True
      GridLinesFixed  =   1
      AllowUserResizing=   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
End
Attribute VB_Name = "Form37"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rif As String
Dim nfact As String

Dim Report As New CrystalReport10
Private Sub presentacionpreliminar()
Dim Conexion As ADODB.Connection
    Dim rsFactura As ADODB.Recordset
    
    
    Dim sql As String
    Dim Conecta As String
    Dim NumFac As Integer
    
    
    Conecta = "Provider=Microsoft.Jet.Oledb.4.0;Persist Security Info=False;" _
            & "Data Source=" & App.Path & "\retencioncov.mdb; Mode=Read"
    
    Set Conexion = New ADODB.Connection
    Set rsFactura = New ADODB.Recordset
    
    Conexion.Open Conecta
    
    Data3.RecordSource = "SELECT agente.*, proveedor.*, retencion.* FROM proveedor INNER JOIN (agente INNER JOIN retencion ON agente.rif_agente = retencion.rif_agente) ON proveedor.rifprov = retencion.rifprov Where(retencion.codret) = '" & Text4.Text & "' "
    Data3.Refresh
   
    
        
    
    Set Report = Nothing
    Report.PrinterSetup Me.hWnd

            Screen.MousePointer = vbHourglass
                Report.Database.SetDataSource Data3.Recordset
                Report.DiscardSavedData
                Report.PrintOut False, 1
              
                
            
                'CrystalReport1.ReportSource = Report
                'CrystalReport1.ViewReport
                'CrystalReport1.Zoom 1
            Screen.MousePointer = vbDefault
End Sub

Private Sub imprimir_Click()
If MSFlexGrid1.TextMatrix(1, 13) <> "" Then
 j = MsgBox("¿Desea Imprimir la Retención?", vbYesNo, "Aviso")
 If j = vbYes Then
  j = MsgBox("¿Desea imprimir dos copias?, Presione Si para imprimir 2 copias de la retención, Presione No para imprimir una Copia ó Presione Cancelar para no imprimir", vbYesNoCancel)
  presentacionpreliminar
    
  MSFlexGrid1.Cols = 14
MSFlexGrid1.ColWidth(0) = 700
MSFlexGrid1.ColWidth(1) = 1000
MSFlexGrid1.ColWidth(2) = 1500
MSFlexGrid1.ColWidth(3) = 1000
MSFlexGrid1.ColWidth(4) = 1000
MSFlexGrid1.ColWidth(5) = 1000
MSFlexGrid1.ColWidth(6) = 1000
MSFlexGrid1.ColWidth(7) = 1000
MSFlexGrid1.ColWidth(8) = 1000
MSFlexGrid1.ColWidth(9) = 1000
MSFlexGrid1.ColWidth(10) = 800
MSFlexGrid1.ColWidth(11) = 1000
MSFlexGrid1.ColWidth(12) = 1000
MSFlexGrid1.ColWidth(13) = 1000
MSFlexGrid1.ColAlignment(1) = 4
MSFlexGrid1.ColAlignment(2) = 4
MSFlexGrid1.ColAlignment(3) = 4
MSFlexGrid1.ColAlignment(4) = 4
MSFlexGrid1.ColAlignment(5) = 4
MSFlexGrid1.ColAlignment(6) = 4
MSFlexGrid1.ColAlignment(7) = 4
MSFlexGrid1.ColAlignment(8) = 4
MSFlexGrid1.ColAlignment(9) = 4
MSFlexGrid1.ColAlignment(10) = 4
MSFlexGrid1.ColAlignment(11) = 4
MSFlexGrid1.ColAlignment(12) = 4
MSFlexGrid1.ColAlignment(13) = 4

MSFlexGrid1.Cols = 14
MSFlexGrid1.RowHeight(0) = 1000


MSFlexGrid1.TextMatrix(0, 0) = "# oper."
MSFlexGrid1.TextMatrix(0, 1) = "Fecha emisión de fact."
MSFlexGrid1.TextMatrix(0, 2) = "Nro Control"
MSFlexGrid1.TextMatrix(0, 3) = "Nro. Factura"
MSFlexGrid1.TextMatrix(0, 4) = "Nro. Nota de Debito"
MSFlexGrid1.TextMatrix(0, 5) = "Nro. Nota de Credito"
MSFlexGrid1.TextMatrix(0, 6) = "Nro. Fact. Afectada"
MSFlexGrid1.TextMatrix(0, 7) = "Total Compras Incluye Iva"
MSFlexGrid1.TextMatrix(0, 8) = "Compra sin derecho a Credito"
MSFlexGrid1.TextMatrix(0, 9) = "Base imponible"
MSFlexGrid1.TextMatrix(0, 10) = "% Alic."
MSFlexGrid1.TextMatrix(0, 11) = "Impuesto I.V.A."
MSFlexGrid1.TextMatrix(0, 12) = "I.V.A. Retenido"
MSFlexGrid1.TextMatrix(0, 13) = "% Retenc."

 
 
 End If
Else
 j = MsgBox("Debe primero ubicar el registro a imprimir", vbExclamation)
 Text1.SetFocus
End If
End Sub

Private Sub SALIR_Click()
j = MsgBox("             ¿Desea Salir?", vbOKCancel, "Aviso")
If j = vbOK Then
Unload Me
End If
End Sub
Private Sub consultar_Click()
rif = (" & Text1.Text & ")
nfact = (" & Text3.Text & ")


If Text1.Text <> "" Then
 If Text3.Text <> "" Then
 
 Y = 20000
   Data2.Recordset.MoveFirst
   For I = 1 To Y
    
    
    X = "(rifprov='" + Text1.Text + "')"
    Data2.Recordset.FindFirst X
    If Not (Data2.Recordset.NoMatch) Then
     Z = "(nfactura='" + Text3.Text + "')"
     Data2.Recordset.FindFirst Z
     If Not (Data2.Recordset.NoMatch) Then
      Text4.Text = Data2.Recordset("codret")
      I = 20000
     Else
      If Not (Data2.Recordset.EOF) Then
       Data2.Recordset.MoveNext
      End If
     End If
    Else
     If Not (Data2.Recordset.EOF) Then
      Data2.Recordset.MoveNext
     End If
    End If
   Next I

 
  Data3.RecordSource = "SELECT retencion.nrooperacion, retencion.fechaemifac, retencion.ncontrol, retencion.nfactura, retencion.nnotadebito, retencion.nnotacredito, retencion.nfactafect, retencion.tot_comp_inc_liva, retencion.compra_sin_credito, retencion.base, retencion.alic, retencion.imp_iva, retencion.ivaret, retencion.porc_ret, retencion.codret FROM proveedor INNER JOIN retencion ON proveedor.rifprov = retencion.rifprov Where(retencion.codret) = '" & Text4.Text & "' "
    Data3.Refresh
   
  MSFlexGrid1.Cols = 14
MSFlexGrid1.ColWidth(0) = 700
MSFlexGrid1.ColWidth(1) = 1000
MSFlexGrid1.ColWidth(2) = 1500
MSFlexGrid1.ColWidth(3) = 1000
MSFlexGrid1.ColWidth(4) = 1000
MSFlexGrid1.ColWidth(5) = 1000
MSFlexGrid1.ColWidth(6) = 1000
MSFlexGrid1.ColWidth(7) = 1000
MSFlexGrid1.ColWidth(8) = 1000
MSFlexGrid1.ColWidth(9) = 1000
MSFlexGrid1.ColWidth(10) = 800
MSFlexGrid1.ColWidth(11) = 1000
MSFlexGrid1.ColWidth(12) = 1000
MSFlexGrid1.ColWidth(13) = 1000
MSFlexGrid1.ColAlignment(1) = 4
MSFlexGrid1.ColAlignment(2) = 4
MSFlexGrid1.ColAlignment(3) = 4
MSFlexGrid1.ColAlignment(4) = 4
MSFlexGrid1.ColAlignment(5) = 4
MSFlexGrid1.ColAlignment(6) = 4
MSFlexGrid1.ColAlignment(7) = 4
MSFlexGrid1.ColAlignment(8) = 4
MSFlexGrid1.ColAlignment(9) = 4
MSFlexGrid1.ColAlignment(10) = 4
MSFlexGrid1.ColAlignment(11) = 4
MSFlexGrid1.ColAlignment(12) = 4
MSFlexGrid1.ColAlignment(13) = 4

MSFlexGrid1.Cols = 14
MSFlexGrid1.RowHeight(0) = 1000


MSFlexGrid1.TextMatrix(0, 0) = "# oper."
MSFlexGrid1.TextMatrix(0, 1) = "Fecha emisión de fact."
MSFlexGrid1.TextMatrix(0, 2) = "Nro Control"
MSFlexGrid1.TextMatrix(0, 3) = "Nro. Factura"
MSFlexGrid1.TextMatrix(0, 4) = "Nro. Nota de Debito"
MSFlexGrid1.TextMatrix(0, 5) = "Nro. Nota de Credito"
MSFlexGrid1.TextMatrix(0, 6) = "Nro. Fact. Afectada"
MSFlexGrid1.TextMatrix(0, 7) = "Total Compras Incluye Iva"
MSFlexGrid1.TextMatrix(0, 8) = "Compra sin derecho a Credito"
MSFlexGrid1.TextMatrix(0, 9) = "Base imponible"
MSFlexGrid1.TextMatrix(0, 10) = "% Alic."
MSFlexGrid1.TextMatrix(0, 11) = "Impuesto I.V.A."
MSFlexGrid1.TextMatrix(0, 12) = "I.V.A. Retenido"
MSFlexGrid1.TextMatrix(0, 13) = "% Retenc."

 
 
 
 
 
 
 Else
  j = MsgBox("Debe introducir el nro de factura para localizar la retención a consultar", vbExclamation)
  Text3.SetFocus
 End If
Else
 j = MsgBox("Primero debe colocar el rif de la empresa para poderlocalizar la retención a consultar", vbExclamation)
 Text1.SetFocus
End If
End Sub

Private Sub Form_Activate()
Text1.SetFocus
MSFlexGrid1.Cols = 14
MSFlexGrid1.ColWidth(0) = 700
MSFlexGrid1.ColWidth(1) = 1000
MSFlexGrid1.ColWidth(2) = 1500
MSFlexGrid1.ColWidth(3) = 1000
MSFlexGrid1.ColWidth(4) = 1000
MSFlexGrid1.ColWidth(5) = 1000
MSFlexGrid1.ColWidth(6) = 1000
MSFlexGrid1.ColWidth(7) = 1000
MSFlexGrid1.ColWidth(8) = 1000
MSFlexGrid1.ColWidth(9) = 1000
MSFlexGrid1.ColWidth(10) = 800
MSFlexGrid1.ColWidth(11) = 1000
MSFlexGrid1.ColWidth(12) = 1000
MSFlexGrid1.ColWidth(13) = 1000
MSFlexGrid1.ColAlignment(1) = 4
MSFlexGrid1.ColAlignment(2) = 4
MSFlexGrid1.ColAlignment(3) = 4
MSFlexGrid1.ColAlignment(4) = 4
MSFlexGrid1.ColAlignment(5) = 4
MSFlexGrid1.ColAlignment(6) = 4
MSFlexGrid1.ColAlignment(7) = 4
MSFlexGrid1.ColAlignment(8) = 4
MSFlexGrid1.ColAlignment(9) = 4
MSFlexGrid1.ColAlignment(10) = 4
MSFlexGrid1.ColAlignment(11) = 4
MSFlexGrid1.ColAlignment(12) = 4
MSFlexGrid1.ColAlignment(13) = 4

MSFlexGrid1.Cols = 14
MSFlexGrid1.RowHeight(0) = 1000


MSFlexGrid1.TextMatrix(0, 0) = "# oper."
MSFlexGrid1.TextMatrix(0, 1) = "Fecha emisión de fact."
MSFlexGrid1.TextMatrix(0, 2) = "Nro Control"
MSFlexGrid1.TextMatrix(0, 3) = "Nro. Factura"
MSFlexGrid1.TextMatrix(0, 4) = "Nro. Nota de Debito"
MSFlexGrid1.TextMatrix(0, 5) = "Nro. Nota de Credito"
MSFlexGrid1.TextMatrix(0, 6) = "Nro. Fact. Afectada"
MSFlexGrid1.TextMatrix(0, 7) = "Total Compras Incluye Iva"
MSFlexGrid1.TextMatrix(0, 8) = "Compra sin derecho a Credito"
MSFlexGrid1.TextMatrix(0, 9) = "Base imponible"
MSFlexGrid1.TextMatrix(0, 10) = "% Alic."
MSFlexGrid1.TextMatrix(0, 11) = "Impuesto I.V.A."
MSFlexGrid1.TextMatrix(0, 12) = "I.V.A. Retenido"
MSFlexGrid1.TextMatrix(0, 13) = "% Retenc."

End Sub

Private Sub Text1_Change()
If Mid(Text1.Text, 2, 1) <> "-" And Mid(Text1.Text, 2, 1) <> "" Then
 j = MsgBox("Debe escribir la letra J,V,etc y Luego El Guión, J-99999999-9")
 End If
 If Mid(Text1.Text, 11, 1) <> "-" And Mid(Text1.Text, 11, 1) <> "" Then
 j = MsgBox("Falta el 2do guion")
 End If
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
 If Text1.Text <> "" Then
  Data1.Refresh
  Text1.Text = StrConv(Text1.Text, 1)
  X = "(rifprov='" + Text1.Text + "')"
  Data1.Recordset.FindFirst X
  If Not (Data1.Recordset.NoMatch) Then
   Text1.Text = Data1.Recordset("rifprov")
   Text2.Text = Data1.Recordset("nomprov")
   Text3.SetFocus
   
  Else
   j = MsgBox("ESTE NRO. DE RIF. NO ESTA REGISTRADO", vbExclamation, "AVISO")
  End If
 Else
  j = MsgBox("PRIMERO DEBE ESCRIBIR EL Nº DE RIF O C.I. DEL REGISTRO A BUSCAR")
 End If
End If

End Sub


Private Sub Text3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If Text1.Text <> "" Then
  If Text3.Text <> "" Then
   
   Y = 20000
   Data2.Recordset.MoveFirst
   For I = 1 To Y
    
    
    X = "(rifprov='" + Text1.Text + "')"
    Data2.Recordset.FindFirst X
    If Not (Data2.Recordset.NoMatch) Then
     Z = "(nfactura='" + Text3.Text + "')"
     Data2.Recordset.FindFirst Z
     If Not (Data2.Recordset.NoMatch) Then
      Text4.Text = Data2.Recordset("codret")
      I = 20000
     Else
      If Not (Data2.Recordset.EOF) Then
       Data2.Recordset.MoveNext
      End If
     End If
    Else
     If Not (Data2.Recordset.EOF) Then
      Data2.Recordset.MoveNext
     End If
    End If
   Next I
    consultar.SetFocus
  Else
   j = MsgBox("Debe introducir el nro de factura para localizar la retención a consultar", vbExclamation)
  End If
 Else
  j = MsgBox("Primero debe colocar el rif de la empresa para poderlocalizar la retención a consultar", vbExclamation)
  Text1.SetFocus
 End If
End If
End Sub
