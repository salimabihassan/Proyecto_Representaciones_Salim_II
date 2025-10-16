VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Form55 
   Caption         =   "Busqueda de Empresa Proveedor"
   ClientHeight    =   6480
   ClientLeft      =   60
   ClientTop       =   456
   ClientWidth     =   13836
   LinkTopic       =   "Form55"
   Picture         =   "busqueda de empresa prov.frx":0000
   ScaleHeight     =   6480
   ScaleWidth      =   13836
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Text2 
      Height          =   495
      Left            =   4440
      TabIndex        =   3
      Text            =   "0"
      Top             =   0
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\ordenconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   360
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   480
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   0
      Visible         =   0   'False
      Width           =   1455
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
      Top             =   120
      Visible         =   0   'False
      Width           =   2415
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Bindings        =   "busqueda de empresa prov.frx":1FA442
      Height          =   4815
      Left            =   240
      TabIndex        =   1
      Top             =   960
      Width           =   13335
      _ExtentX        =   23516
      _ExtentY        =   8488
      _Version        =   393216
      FixedCols       =   0
      BackColorBkg    =   -2147483645
      WordWrap        =   -1  'True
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
      Caption         =   "Elija el Rif. con un Doble Clic ó Presione Esc para Cancelar y Salir de esta Pantalla"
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
      Left            =   840
      TabIndex        =   2
      Top             =   5880
      Width           =   11415
   End
End
Attribute VB_Name = "Form55"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Private Sub Form_Activate()

Data1.RecordSource = "SELECT proveedor.rif_prov, proveedor.nomprov, proveedor.dirprov, proveedor.tlfprov FROM proveedor"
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
Unload Me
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
  If Text2.Text = 1 Then
   Form54.Text9.Text = MSFlexGrid1.Text
   X = "(rif_prov='" + Form54.Text9.Text + "')"
   Form54.Data2.Recordset.FindFirst X
   If Not (Form54.Data2.Recordset.NoMatch) Then
    Form54.Text3.Text = Form54.Data2.Recordset("nomprov")
    Form54.GUARDAR.SetFocus
    Unload Me
   End If
  End If
  If Text2.Text = 2 Then
   Form52.Text8.Text = MSFlexGrid1.Text
   Form52.Text8.SetFocus
    Unload Me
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
 If Text2.Text = 1 Then
  Form54.Text9.Text = MSFlexGrid1.Text
  X = "(rif_prov='" + Form54.Text9.Text + "')"
  Form54.Data2.Recordset.FindFirst X
  If Not (Form54.Data2.Recordset.NoMatch) Then
   Form54.Text3.Text = Form54.Data2.Recordset("nomprov")
   Form54.GUARDAR.SetFocus
   Unload Me
  End If
 End If
 If Text2.Text = 2 Then
  Form52.Text8.Text = MSFlexGrid1.Text
  Form52.Text8.SetFocus
  Unload Me
 End If
End If
End Sub

