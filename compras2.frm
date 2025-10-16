VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Form53 
   Caption         =   "Form53"
   ClientHeight    =   4956
   ClientLeft      =   4860
   ClientTop       =   3720
   ClientWidth     =   8532
   LinkTopic       =   "Form53"
   Picture         =   "compras2.frx":0000
   ScaleHeight     =   4956
   ScaleWidth      =   8532
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton borrar 
      BackColor       =   &H8000000E&
      Caption         =   "Eliminar"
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
      Left            =   7080
      MaskColor       =   &H00FFFFFF&
      Picture         =   "compras2.frx":1FA442
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Eliminar Productos de la Orden"
      Top             =   3960
      Width           =   975
   End
   Begin VB.TextBox Text5 
      Height          =   375
      Left            =   0
      TabIndex        =   8
      Top             =   120
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox Text4 
      Height          =   495
      Left            =   120
      TabIndex        =   7
      Text            =   "Text4"
      Top             =   120
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox Text2 
      Height          =   615
      Left            =   120
      TabIndex        =   6
      Text            =   "Text2"
      Top             =   120
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   360
      TabIndex        =   5
      Text            =   "Text1"
      Top             =   240
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox Text3 
      Height          =   375
      Left            =   720
      TabIndex        =   4
      Top             =   0
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox Text9 
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   5280
      TabIndex        =   3
      Top             =   600
      Width           =   1095
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\ordenconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   -360
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   120
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.TextBox Text6 
      Height          =   495
      Left            =   -120
      TabIndex        =   2
      Top             =   0
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.TextBox Text8 
      Height          =   375
      Left            =   720
      TabIndex        =   1
      Text            =   "Text8"
      Top             =   0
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
      Left            =   600
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "iva"
      Top             =   240
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox Text10 
      Height          =   285
      Left            =   360
      TabIndex        =   0
      Text            =   "Text10"
      Top             =   0
      Visible         =   0   'False
      Width           =   2295
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Bindings        =   "compras2.frx":1FBEC8
      Height          =   2775
      Left            =   360
      TabIndex        =   10
      Top             =   1080
      Width           =   7815
      _ExtentX        =   13780
      _ExtentY        =   4890
      _Version        =   393216
      FixedCols       =   0
      BackColorBkg    =   -2147483645
      WordWrap        =   -1  'True
      SelectionMode   =   1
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
      Caption         =   "Cantidad"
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
      Left            =   4320
      TabIndex        =   11
      Top             =   720
      Width           =   825
   End
End
Attribute VB_Name = "Form53"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim subtotal As Integer
Dim subt As Integer
Dim tot As Integer
Dim iva As Integer
Dim A As Integer
Dim b As Integer
Dim c As Integer
Dim bf As Integer
Dim F As Integer


Private Sub borrar_Click()
If Val(Form52.Text7.Text) = 0 Then
Else
F = Val(Form52.Text7.Text)
j = MsgBox("Desea borrar el ultimo pedido", vbOKCancel, "AVISO")
If j = vbOK Then
Text3.Text = Val(Form52.MSFlexGrid1.TextMatrix(A, 4)) - Val(Form52.MSFlexGrid1.TextMatrix(F, 4))
Form52.MSFlexGrid1.TextMatrix(A, 4) = Val(Form52.MSFlexGrid1.TextMatrix(A, 4)) - Val(Form52.MSFlexGrid1.TextMatrix(F, 4))
Form52.MSFlexGrid1.TextMatrix(F, 0) = ""
Form52.MSFlexGrid1.TextMatrix(F, 1) = ""
Form52.MSFlexGrid1.TextMatrix(F, 2) = ""
Form52.MSFlexGrid1.TextMatrix(F, 3) = ""
Form52.MSFlexGrid1.TextMatrix(F, 4) = ""
Form52.Text7.Text = Val(Form52.Text7.Text) - 1
Form52.MSFlexGrid1.TextMatrix(b, 4) = ((Val(Form52.MSFlexGrid1.TextMatrix(A, 4)) * iva) / 100)
Form52.MSFlexGrid1.TextMatrix(c, 4) = Val(Form52.MSFlexGrid1.TextMatrix(b, 4)) + Val(Form52.MSFlexGrid1.TextMatrix(A, 4))
End If
End If
End Sub


Private Sub Form_Activate()
MSFlexGrid1.SetFocus
Text8.Text = ""
Text8.Text = Form52.Text1.Text
Data1.RecordSource = "SELECT producto.codprod, producto.descprod, producto.precio FROM producto where producto.ANULADO=FALSE And producto.rif_prov= '" & Text8.Text & "'  "
Data1.Refresh
MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Descripción"
MSFlexGrid1.TextMatrix(0, 2) = "Precio Unit."
MSFlexGrid1.ColWidth(1) = 5000
End Sub



Private Sub MSFlexGrid1_DblClick()
MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Descripción"
MSFlexGrid1.TextMatrix(0, 2) = "Precio Unit."

MSFlexGrid1.ColWidth(1) = 5000
If MSFlexGrid1.Text <> "" Then
Text6.Text = ""
Text6.Text = Val(MSFlexGrid1.Text)
If Text6.Text = "" Then
j = MsgBox("Debe Hacer Dobleclic sobre la Celda del Codigo del Producto")
End If

Text9.SetFocus

End If
End Sub

Private Sub MSFlexGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me
Form52.Show
Form52.AGREGAR.SetFocus
End If
If KeyAscii = 13 Then
MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Descripción"
MSFlexGrid1.TextMatrix(0, 2) = "Precio Unit."

MSFlexGrid1.ColWidth(1) = 5000
If MSFlexGrid1.Text <> "" Then
Text6.Text = ""
Text6.Text = Val(MSFlexGrid1.Text)
If Text6.Text = "" Then
j = MsgBox("Debe Hacer Dobleclic sobre la Celda del Codigo del Producto")
End If

Text9.SetFocus

End If
End If
End Sub

Private Sub Text9_KeyPress(KeyAscii As Integer)
If IsNumeric(Text9.Text) Then
If KeyAscii = 13 Then
If Text9.Text <> "" Then
X = "codprod=" + Text6.Text + ""
Form52.Data1.Recordset.FindFirst X
If Not (Form52.Data1.Recordset.NoMatch) Then
Form52.Text7.Text = Val(Form52.Text7.Text) + 1
F = Val(Form52.Text7.Text)
Form52.MSFlexGrid1.Rows = F + 6
A = Val(Form52.Text7.Text) + 2
b = Val(Form52.Text7.Text) + 3
c = Val(Form52.Text7.Text) + 4
d = A - 1
Form52.MSFlexGrid1.TextMatrix(d, 3) = ""
Form52.MSFlexGrid1.TextMatrix(d, 4) = ""
Form52.MSFlexGrid1.TextMatrix(A, 3) = "SubTotal"
Form52.MSFlexGrid1.TextMatrix(b, 3) = "IVA"
Form52.MSFlexGrid1.TextMatrix(c, 3) = "Total Bs."


Form52.MSFlexGrid1.TextMatrix(F, 0) = Form52.Data1.Recordset("codprod")
Form52.MSFlexGrid1.TextMatrix(F, 1) = Form52.Data1.Recordset("descprod")
Form52.MSFlexGrid1.TextMatrix(F, 2) = Form52.Data1.Recordset("precio")
Form52.MSFlexGrid1.TextMatrix(F, 3) = Text9.Text

If Text3.Text = "" Then
Text3.Text = 0
End If
Text1.Text = CSng(Form52.Data1.Recordset("precio"))
Text2.Text = CSng(Text9.Text) * CSng(Form52.Data1.Recordset("precio"))
Text3.Text = CSng(Text2.Text) + CSng(Text3.Text)
Form52.Text11.Text = CSng(Text3.Text)

iva = Val(Data2.Recordset("iva"))
Text10.Text = CSng(Form52.MSFlexGrid1.TextMatrix(F, 3)) * CSng(Form52.MSFlexGrid1.TextMatrix(F, 2))

Form52.MSFlexGrid1.TextMatrix(F, 4) = CSng(Text10.Text)
Form52.MSFlexGrid1.TextMatrix(A, 4) = CSng(Text3.Text)
Form52.MSFlexGrid1.TextMatrix(b, 4) = ((CSng(Form52.MSFlexGrid1.TextMatrix(A, 4)) * iva) / 100)
Form52.MSFlexGrid1.TextMatrix(c, 4) = CSng(Form52.MSFlexGrid1.TextMatrix(b, 4)) + CSng(Form52.MSFlexGrid1.TextMatrix(A, 4))
Form52.Text17.Text = CSng(Form52.MSFlexGrid1.TextMatrix(b, 4)) + CSng(Form52.MSFlexGrid1.TextMatrix(A, 4))
Form52.AGREGAR.Visible = True
Form52.AGREGAR.Enabled = True
Form52.Refresh

Text6.Text = ""
Text9.Text = ""
MSFlexGrid1.SetFocus
End If
Else
Text9.Text = 1
End If
End If
Else
Text9.Text = ""
End If
End Sub

Private Sub Form_Load()
A = Val(Form52.Text7.Text) + 2
b = Val(Form52.Text7.Text) + 3
c = Val(Form52.Text7.Text) + 4
d = A - 1
End Sub


