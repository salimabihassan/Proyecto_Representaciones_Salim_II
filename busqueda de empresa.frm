VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Form15 
   Caption         =   "Busqueda de Empresa"
   ClientHeight    =   6210
   ClientLeft      =   735
   ClientTop       =   2145
   ClientWidth     =   13920
   LinkTopic       =   "Form15"
   Picture         =   "busqueda de empresa.frx":0000
   ScaleHeight     =   6210
   ScaleWidth      =   13920
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Text2 
      Height          =   375
      Left            =   2520
      TabIndex        =   3
      Top             =   240
      Width           =   3135
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   1680
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "cliente"
      Top             =   -120
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   1680
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   0
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   360
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   240
      Visible         =   0   'False
      Width           =   1335
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Bindings        =   "busqueda de empresa.frx":1FA442
      Height          =   4815
      Left            =   240
      TabIndex        =   1
      Top             =   720
      Width           =   13335
      _ExtentX        =   23521
      _ExtentY        =   8493
      _Version        =   393216
      FixedCols       =   0
      BackColorBkg    =   -2147483629
      WordWrap        =   -1  'True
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
      Caption         =   "Razón Social:"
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
      Left            =   1200
      TabIndex        =   4
      Top             =   240
      Width           =   1245
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Elija el Rif. con un Doble Clic ó Presione Esc para Cancelar y Salir de esta Pantalla"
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
      Left            =   840
      TabIndex        =   0
      Top             =   5640
      Width           =   11415
   End
End
Attribute VB_Name = "Form15"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Private Sub Form_Activate()

Data1.RecordSource = "SELECT cliente.rif, cliente.nomcli, cliente.dircli, cliente.tlfcli FROM cliente"
Data1.Refresh

MSFlexGrid1.TextMatrix(0, 0) = "Rif"
MSFlexGrid1.TextMatrix(0, 1) = "Razon Social"
MSFlexGrid1.TextMatrix(0, 2) = "Dirección"
MSFlexGrid1.TextMatrix(0, 3) = "Telefono"

MSFlexGrid1.ColWidth(1) = 7000
MSFlexGrid1.ColWidth(0) = 1500
MSFlexGrid1.ColWidth(2) = 4500
MSFlexGrid1.ColWidth(3) = 2500

End Sub
Private Sub MSFlexGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Text2.SetFocus
End If

If KeyAscii = 13 Then
If MSFlexGrid1.Text <> "" Then
MSFlexGrid1.TextMatrix(0, 0) = "Rif"
MSFlexGrid1.TextMatrix(0, 1) = "Razon Social"
MSFlexGrid1.TextMatrix(0, 2) = "Dirección"
MSFlexGrid1.TextMatrix(0, 3) = "Telefono"

MSFlexGrid1.ColWidth(1) = 7000
MSFlexGrid1.ColWidth(0) = 1500
MSFlexGrid1.ColWidth(2) = 4500
MSFlexGrid1.ColWidth(3) = 2500

If Val(Text1.Text) = 4 Then
Form31.Text1.Text = MSFlexGrid1.Text
If Form31.Text1.Text <> "" Then
Unload Me
Form31.Text1.SetFocus

End If
End If



If Val(Text1.Text) = 1 Then
Form7.Text8.Text = MSFlexGrid1.Text
If Form7.Text8.Text <> "" Then
Unload Me
Form7.Text8.SetFocus
End If
End If

If Val(Text1.Text) = 2 Then
Form11.Text1.Text = MSFlexGrid1.Text
If Form11.Text1.Text <> "" Then
Unload Me
Form11.Text1.SetFocus

End If
End If

If Val(Text1.Text) = 3 Then
 Form24.Text2.Text = MSFlexGrid1.Text
 X = "(rif='" + Form24.Text2.Text + "')"
 Data2.Recordset.FindFirst X
 If Not (Data2.Recordset.NoMatch) Then
  Form24.Text1.Text = Data2.Recordset("nomcli")
  Unload Me
  Form24.MSFlexGrid1.Visible = True
 
 End If
End If
End If

End If







End Sub


Private Sub MSFlexGrid1_DblClick()

If MSFlexGrid1.Text <> "" Then
MSFlexGrid1.TextMatrix(0, 0) = "Rif"
MSFlexGrid1.TextMatrix(0, 1) = "Razon Social"
MSFlexGrid1.TextMatrix(0, 2) = "Dirección"
MSFlexGrid1.TextMatrix(0, 3) = "Telefono"

MSFlexGrid1.ColWidth(1) = 7000
MSFlexGrid1.ColWidth(0) = 1500
MSFlexGrid1.ColWidth(2) = 4500
MSFlexGrid1.ColWidth(3) = 2500

If Val(Text1.Text) = 4 Then
Form31.Text1.Text = MSFlexGrid1.Text
If Form31.Text1.Text <> "" Then
Unload Me
Form31.Text1.SetFocus

End If
End If

If Val(Text1.Text) = 1 Then
Form7.Text8.Text = MSFlexGrid1.Text
If Form7.Text8.Text <> "" Then
Unload Me
Form7.Text8.SetFocus

End If
End If

If Val(Text1.Text) = 2 Then
Form11.Text1.Text = MSFlexGrid1.Text
If Form11.Text1.Text <> "" Then
Unload Me
Form11.Text1.SetFocus

End If
End If

If Val(Text1.Text) = 3 Then
 Form24.Text2.Text = MSFlexGrid1.Text
 X = "(rif='" + Form24.Text2.Text + "')"
 Data2.Recordset.FindFirst X
 If Not (Data2.Recordset.NoMatch) Then
  Form24.Text1.Text = Data2.Recordset("nomcli")
  Unload Me
  Form24.MSFlexGrid1.Visible = True
 End If
End If

If Val(Text1.Text) = 5 Then
 Form54.Text9.Text = MSFlexGrid1.Text
 X = "(rif='" + Form54.Text9.Text + "')"
 Form54.Data2.Recordset.FindFirst X
 If Not (Form54.Data2.Recordset.NoMatch) Then
  Form54.Text3.Text = Form54.Data2.Recordset("nomcli")
  Unload Me
 End If
End If













End If
End Sub

Private Sub Text2_Change()

If Text2.Text <> "" Then
Data1.RecordSource = "SELECT cliente.rif, cliente.nomcli, cliente.dircli, cliente.tlfcli FROM cliente Where nomcli >= '" & Text2.Text & "'"
Data1.Refresh

MSFlexGrid1.TextMatrix(0, 0) = "Rif"
MSFlexGrid1.TextMatrix(0, 1) = "Razon Social"
MSFlexGrid1.TextMatrix(0, 2) = "Dirección"
MSFlexGrid1.TextMatrix(0, 3) = "Telefono"

MSFlexGrid1.ColWidth(1) = 7000
MSFlexGrid1.ColWidth(0) = 1500
MSFlexGrid1.ColWidth(2) = 4500
MSFlexGrid1.ColWidth(3) = 2500
Else
 Data1.RecordSource = "SELECT cliente.rif, cliente.nomcli, cliente.dircli, cliente.tlfcli FROM cliente"
Data1.Refresh

MSFlexGrid1.TextMatrix(0, 0) = "Rif"
MSFlexGrid1.TextMatrix(0, 1) = "Razon Social"
MSFlexGrid1.TextMatrix(0, 2) = "Dirección"
MSFlexGrid1.TextMatrix(0, 3) = "Telefono"

MSFlexGrid1.ColWidth(1) = 7000
MSFlexGrid1.ColWidth(0) = 1500
MSFlexGrid1.ColWidth(2) = 4500
MSFlexGrid1.ColWidth(3) = 2500

End If
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me
End If

If KeyAscii = 13 Then
MSFlexGrid1.SetFocus
End If
End Sub
