VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Form25 
   Caption         =   "Lista de Productos"
   ClientHeight    =   5715
   ClientLeft      =   4260
   ClientTop       =   4830
   ClientWidth     =   9135
   ControlBox      =   0   'False
   LinkTopic       =   "Form25"
   Picture         =   "orden2.frx":0000
   ScaleHeight     =   5715
   ScaleWidth      =   9135
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Text8 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   4560
      TabIndex        =   13
      Top             =   840
      Width           =   1095
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   495
      Left            =   0
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "iva"
      Top             =   0
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.CommandButton borrar 
      BackColor       =   &H80000004&
      Caption         =   "Eliminar Ultimo Producto"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   7320
      Picture         =   "orden2.frx":1FA442
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Eliminar Productos de la Factura"
      Top             =   3960
      Width           =   1575
   End
   Begin VB.TextBox Text5 
      Height          =   375
      Left            =   120
      TabIndex        =   7
      Text            =   "Text5"
      Top             =   120
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox Text4 
      Height          =   735
      Left            =   -240
      TabIndex        =   6
      Text            =   "Text4"
      Top             =   0
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox Text2 
      Height          =   615
      Left            =   -960
      TabIndex        =   5
      Text            =   "Text2"
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   -1200
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   240
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox Text3 
      Height          =   375
      Left            =   -840
      TabIndex        =   3
      Text            =   "Text3"
      Top             =   120
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox Text9 
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   6960
      TabIndex        =   2
      Top             =   840
      Width           =   1095
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   -1680
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   0
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.TextBox Text6 
      Height          =   495
      Left            =   -720
      TabIndex        =   1
      Top             =   120
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.TextBox Text7 
      Height          =   375
      Left            =   360
      TabIndex        =   0
      Top             =   120
      Visible         =   0   'False
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Bindings        =   "orden2.frx":1FBEC8
      Height          =   2295
      Left            =   240
      TabIndex        =   9
      Top             =   1440
      Width           =   8655
      _ExtentX        =   15266
      _ExtentY        =   4048
      _Version        =   393216
      FixedCols       =   0
      BackColorBkg    =   -2147483645
      WordWrap        =   -1  'True
      SelectionMode   =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Precio Nuevo"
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
      Left            =   3240
      TabIndex        =   14
      Top             =   960
      Width           =   1230
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cantidad"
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
      Left            =   6000
      TabIndex        =   12
      Top             =   960
      Width           =   825
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Escoja los producto haciendo Doble Clic  ó pulsando Enter sobre el producto"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   405
      TabIndex        =   11
      Top             =   240
      Width           =   8025
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Cuando Culminado de Escoger los Productos a Facturar Presione Esc. Para Volver a la Pantalla Anterior"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   660
      TabIndex        =   10
      Top             =   4920
      Width           =   7965
   End
End
Attribute VB_Name = "Form25"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim subtotal As Single
Dim subt As Single
Dim tot As Single
Dim A As Integer
Dim b As Integer
Dim c As Integer
Dim F As Integer
Dim cantot As Single

Dim cambio As Integer

Dim iva As Integer
Private Sub borrar_Click()

If Not Val(Form24.Text7.Text) = 0 Then

j = MsgBox("¿Desea borrar el ultimo producto?", vbYesNo, "AVISO")
If j = vbYes Then
cantot = cantot - Val(Form24.MSFlexGrid1.TextMatrix(F, 3))

Form24.Text7.Text = Val(Form24.Text7.Text) - 1
d = A - 2

subtotal = subtotal - Val(Form24.MSFlexGrid1.TextMatrix(d, 4))

Form24.MSFlexGrid1.TextMatrix(F, 0) = ""
Form24.MSFlexGrid1.TextMatrix(F, 1) = ""
Form24.MSFlexGrid1.TextMatrix(F, 2) = ""
Form24.MSFlexGrid1.TextMatrix(F, 3) = ""
Form24.MSFlexGrid1.TextMatrix(F, 4) = ""
Form24.MSFlexGrid1.TextMatrix(d, 2) = ""
Form24.MSFlexGrid1.TextMatrix(d, 3) = ""
Form24.MSFlexGrid1.TextMatrix(A, 3) = ""
Form24.MSFlexGrid1.TextMatrix(A, 2) = ""
Form24.MSFlexGrid1.TextMatrix(A, 4) = ""
Form24.MSFlexGrid1.TextMatrix(c, 3) = ""
Form24.MSFlexGrid1.TextMatrix(c, 2) = ""
Form24.MSFlexGrid1.TextMatrix(c, 4) = ""

F = Val(Form24.Text7.Text)
Form24.MSFlexGrid1.Rows = F + 6
A = Val(Form24.Text7.Text) + 2
c = Val(Form24.Text7.Text) + 3
d = A - 1

Form24.MSFlexGrid1.TextMatrix(A, 2) = "Total Cant."
Form24.MSFlexGrid1.TextMatrix(c, 3) = "Monto Total Bs."
Form24.MSFlexGrid1.TextMatrix(A, 3) = cantot
Form24.MSFlexGrid1.TextMatrix(c, 4) = subtotal
End If
End If

End Sub


Private Sub Command1_Click()
j = MsgBox("¿Desea cambiar el precio del producto a introducir?", vbYesNo)

If j = vbYes Then
 cambio = 2
 j = MsgBox("Escoja el produto, cambie el precio y luego la cantidad", vbOKOnly, "INFORMACIÓN")
End If
If j = vbNo Then
 cambio = 0
End If
MSFlexGrid1.SetFocus
End Sub

Private Sub Form_Activate()
cambio = 0
Data1.RecordSource = "SELECT producto.codprod, producto.modprod, precio.precio FROM producto INNER JOIN (cliente INNER JOIN precio ON cliente.rif = precio.rif) ON producto.codprod = precio.codprod WHERE (precio.codprod) <> 0 and (precio.rif)='" & Form24.Text2.Text & "'"
Data1.Refresh


MSFlexGrid1.Cols = 3
MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Modelo"
MSFlexGrid1.TextMatrix(0, 2) = "Precio Unit."
MSFlexGrid1.ColWidth(1) = 5800
MSFlexGrid1.ColWidth(0) = 900
End Sub



Private Sub MSFlexGrid1_DblClick()

If MSFlexGrid1.Text <> "" Then
  Text6.Text = Val(MSFlexGrid1.Text)
  If Text6.Text <> "" Then
   MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
   MSFlexGrid1.TextMatrix(0, 1) = "Modelo"
   MSFlexGrid1.TextMatrix(0, 2) = "Precio Unit."
   MSFlexGrid1.ColWidth(1) = 5800
   MSFlexGrid1.ColWidth(0) = 900
   Text6.Text = Val(MSFlexGrid1.Text)
   
   t = 1000
   For I = 1 To t
   
    If Form24.Data6.Recordset("codprod") = Text6.Text Then
     If Form24.Data6.Recordset("rif") = Form24.Text2.Text Then
      Text8.Text = Form24.Data6.Recordset("precio")
      I = t
     Else
      Form24.Data6.Recordset.MoveNext
     End If
    Else
     Form24.Data6.Recordset.MoveNext
    End If
   Next I
   cambio = 2
   Text8.Enabled = True
   Text8.SetFocus
  
  End If
 Else
  j = MsgBox("Debe Hacer Dobleclic sobre la Celda del Producto")
 End If
End Sub


Private Sub MSFlexGrid1_KeyPress(KeyAscii As Integer)

If KeyAscii = 27 Then
 Unload Me
 Form24.Text3.Text = 3
 Form24.Text21.SetFocus
End If
If KeyAscii = 13 Then
 If MSFlexGrid1.Text <> "" Then
  Text6.Text = Val(MSFlexGrid1.Text)
  If Text6.Text <> "" Then
   MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
   MSFlexGrid1.TextMatrix(0, 1) = "Modelo"
   MSFlexGrid1.TextMatrix(0, 2) = "Precio Unit."
   MSFlexGrid1.ColWidth(1) = 5800
   MSFlexGrid1.ColWidth(0) = 900
   Text6.Text = Val(MSFlexGrid1.Text)
   
   Form24.Data6.Recordset.MoveFirst
   t = 1000
   For I = 1 To t
   
    If Form24.Data6.Recordset("codprod") = Text6.Text Then
     If Form24.Data6.Recordset("rif") = Form24.Text2.Text Then
      Text8.Text = Form24.Data6.Recordset("precio")
      I = t
     Else
      Form24.Data6.Recordset.MoveNext
     End If
    Else
     Form24.Data6.Recordset.MoveNext
    End If
   Next I
   cambio = 2
   Text8.Enabled = True
   Text8.SetFocus
  
  End If
 Else
  j = MsgBox("Debe Hacer Dobleclic sobre la Celda del Producto")
 End If

End If

End Sub

Private Sub precio_Click()
j = MsgBox("¿Desea cambiar el precio de todos los productos a introducir?", vbYesNo)

If j = vbYes Then
 cambio = 2
End If
If j = vbNo Then
 cambio = 0
End If
MSFlexGrid1.SetFocus
End Sub


Private Sub Text8_Change()
If Not IsNumeric(Text8.Text) Then
Text8.Text = ""
End If
End Sub

Private Sub Text8_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me
Form24.Text3.Text = 3
Form24.Text21.SetFocus
End If

If KeyAscii = 13 Then
Text9.SetFocus
End If
End Sub

Private Sub Text9_Change()
If Not IsNumeric(Text9.Text) Then
Text9.Text = ""
End If

End Sub

Private Sub Text9_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me
Form24.Text3.Text = 3
Form24.Text21.SetFocus
End If

If KeyAscii = 13 Then
If F = 0 Then
subt = 0
subtotal = 0
tot = 0
cantot = 0
End If
If (Text9.Text <> "") And (Text6.Text <> "") Then
X = "codprod=" + Text6.Text + ""
Form24.Data1.Recordset.FindFirst X
If Not (Form24.Data1.Recordset.NoMatch) Then
Form24.Text7.Text = Val(Form24.Text7.Text) + 1
F = Val(Form24.Text7.Text)
Form24.MSFlexGrid1.Rows = F + 6
A = Val(Form24.Text7.Text) + 2
c = Val(Form24.Text7.Text) + 3
d = A - 1
If F = 1 Then
subt = 0
subtotal = 0
tot = 0
cantot = 0
End If
Form24.MSFlexGrid1.TextMatrix(d, 2) = ""
Form24.MSFlexGrid1.TextMatrix(d, 3) = ""
Form24.MSFlexGrid1.TextMatrix(A, 4) = ""

Form24.MSFlexGrid1.TextMatrix(A, 2) = "Total Cant."
Form24.MSFlexGrid1.TextMatrix(c, 3) = "Monto Total Bs."


If Form24.Text23.Text = 1 Then
subt = 0
subtotal = 0
tot = 0
cantot = 0
End If
'Text3.Text = (Form7.Text5.Text)
Form24.MSFlexGrid1.TextMatrix(F, 0) = Form24.Data1.Recordset("codprod")
Form24.MSFlexGrid1.TextMatrix(F, 1) = Form24.Data1.Recordset("modprod")


If cambio = 0 Then
t = 1000
Form24.Data6.Recordset.MoveFirst

For I = 1 To t

If Form24.Data6.Recordset("codprod") = Text6.Text Then
If Form24.Data6.Recordset("rif") = Form24.Text2.Text Then

Form24.MSFlexGrid1.TextMatrix(F, 2) = Form24.Data6.Recordset("precio")
Form24.MSFlexGrid1.TextMatrix(F, 3) = Text9.Text


Text1.Text = CSng(Form24.Data6.Recordset("precio"))
subt = Val(Text9.Text) * CSng(Form24.Data6.Recordset("precio"))
subtotal = ((subt) + (subtotal))
cantot = cantot + Text9.Text


Form24.Text11.Text = subtotal


Form24.MSFlexGrid1.TextMatrix(F, 4) = subt
Form24.MSFlexGrid1.TextMatrix(A, 3) = (cantot)



Form24.MSFlexGrid1.TextMatrix(c, 4) = subtotal

Form24.Text23.Text = 0

Form24.AGREGAR.Visible = True
Form24.AGREGAR.Enabled = True
Form24.Refresh
Form24.Text18.Text = Val(A)
Text6.Text = ""
Text9.Text = ""
MSFlexGrid1.SetFocus
I = t
Else

Form24.Data6.Recordset.MoveNext
End If
Else

Form24.Data6.Recordset.MoveNext
End If
Next I
Else

Form24.MSFlexGrid1.TextMatrix(F, 2) = CSng(Text8.Text)
Form24.MSFlexGrid1.TextMatrix(F, 3) = Text9.Text


Text1.Text = CSng(Text8.Text)
subt = Val(Text9.Text) * CSng(Text8.Text)
subtotal = ((subt) + (subtotal))
cantot = CSng(cantot) + CSng(Text9.Text)
 

Form24.Text11.Text = subtotal


Form24.MSFlexGrid1.TextMatrix(F, 4) = subt
Form24.MSFlexGrid1.TextMatrix(A, 3) = (cantot)



Form24.MSFlexGrid1.TextMatrix(c, 4) = subtotal

Form24.Text23.Text = 0

Form24.AGREGAR.Visible = True
Form24.AGREGAR.Enabled = True
Form24.Refresh
Form24.Text18.Text = Val(A)
Text6.Text = ""
Text9.Text = ""
MSFlexGrid1.SetFocus




End If


End If
End If
End If
End Sub

Private Sub Form_Load()

A = Val(Form7.Text7.Text) + 2
b = Val(Form7.Text7.Text) + 3
c = Val(Form7.Text7.Text) + 4
d = A - 1







End Sub


