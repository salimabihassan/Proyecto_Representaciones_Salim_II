VERSION 5.00
Begin VB.Form Form4 
   Caption         =   "Precios"
   ClientHeight    =   1836
   ClientLeft      =   60
   ClientTop       =   456
   ClientWidth     =   4476
   LinkTopic       =   "Form4"
   Picture         =   "precio2.frx":0000
   ScaleHeight     =   1836
   ScaleWidth      =   4476
   StartUpPosition =   1  'CenterOwner
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   -720
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "precio"
      Top             =   -120
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   -600
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "producto"
      Top             =   -120
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox Text2 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3480
      TabIndex        =   1
      Top             =   720
      Width           =   735
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   0
      Top             =   720
      Width           =   3135
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Presione Esc. para volver a la Pantalla anterior"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   270
      Left            =   180
      TabIndex        =   4
      Top             =   1440
      Width           =   4065
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Precio"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.4
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   390
      Left            =   3465
      TabIndex        =   3
      Top             =   360
      Width           =   855
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Modelo"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.4
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   390
      Left            =   1170
      TabIndex        =   2
      Top             =   360
      Width           =   1065
   End
End
Attribute VB_Name = "Form4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Private Sub Form_Activate()
If Form3.Text6.Text <> "" Then
 X = "codprod=" + Form3.Text6.Text + ""
Data1.Recordset.FindFirst X
If Not (Data1.Recordset.NoMatch) Then
Text1.Text = Data1.Recordset("modprod")
Text2.SetFocus
End If
End If
End Sub




Private Sub Text2_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me
End If
t = 1000000

If KeyAscii = 13 Then

If Text2.Text <> "" Then

Data2.Recordset.MoveFirst
For F = 1 To t
If Data2.Recordset("codprod") = Val(Form3.Text6.Text) Then
If Data2.Recordset("rif") = Form1.Text1.Text Then

j = MsgBox("Este ya Existe, Desea Actualizar el Precio de este Producto", vbYesNo)
If j = vbYes Then
Data2.Recordset.Edit
Data2.Recordset("precio") = Text2.Text
Data2.Recordset.Update
Data2.Refresh
Form3.Data2.Refresh
Unload Me

Form3.MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
Form3.MSFlexGrid1.TextMatrix(0, 1) = "Modelo"
Form3.MSFlexGrid1.ColWidth(1) = 3700
Form3.MSFlexGrid1.ColWidth(0) = 900
Form3.MSFlexGrid2.ColWidth(0) = 3700
Form3.MSFlexGrid2.ColWidth(1) = 1000

Form3.MSFlexGrid2.TextMatrix(0, 1) = "Precio"
Form3.MSFlexGrid2.TextMatrix(0, 0) = "Modelo"

Else
Unload Me
Form3.MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
Form3.MSFlexGrid1.TextMatrix(0, 1) = "Modelo"
Form3.MSFlexGrid1.ColWidth(1) = 3700
Form3.MSFlexGrid1.ColWidth(0) = 900
Form3.MSFlexGrid2.ColWidth(0) = 3700
Form3.MSFlexGrid2.ColWidth(1) = 1000

Form3.MSFlexGrid2.TextMatrix(0, 1) = "Precio"
Form3.MSFlexGrid2.TextMatrix(0, 0) = "Modelo"

End If
F = t
Else
F = F + 1
Data2.Recordset.MoveNext
If (Data2.Recordset.EOF) Then
Data2.Recordset.AddNew
Data2.Recordset("rif") = Form1.Text1.Text
Data2.Recordset("codprod") = Form3.Text6.Text
Data2.Recordset("precio") = Text2.Text
Data2.Recordset.Update
Data2.Refresh
Form3.Data2.Refresh
F = t
Unload Me
Form3.MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
Form3.MSFlexGrid1.TextMatrix(0, 1) = "Modelo"
Form3.MSFlexGrid1.ColWidth(1) = 3700
Form3.MSFlexGrid1.ColWidth(0) = 900
Form3.MSFlexGrid2.ColWidth(0) = 3700
Form3.MSFlexGrid2.ColWidth(1) = 1000

Form3.MSFlexGrid2.TextMatrix(0, 1) = "Precio"
Form3.MSFlexGrid2.TextMatrix(0, 0) = "Modelo"
End If
End If
Else
F = F + 1
Data2.Recordset.MoveNext
If (Data2.Recordset.EOF) Then
Data2.Recordset.AddNew
Data2.Recordset("rif") = Form1.Text1.Text
Data2.Recordset("codprod") = Form3.Text6.Text
Data2.Recordset("precio") = Text2.Text
Data2.Recordset.Update
Data2.Refresh
Form3.Data2.Refresh
F = t
Unload Me
Form3.MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
Form3.MSFlexGrid1.TextMatrix(0, 1) = "Modelo"
Form3.MSFlexGrid1.ColWidth(1) = 3700
Form3.MSFlexGrid1.ColWidth(0) = 900
Form3.MSFlexGrid2.ColWidth(0) = 3700
Form3.MSFlexGrid2.ColWidth(1) = 1000

Form3.MSFlexGrid2.TextMatrix(0, 1) = "Precio"
Form3.MSFlexGrid2.TextMatrix(0, 0) = "Modelo"

End If
End If
Next F
 
 
 
End If
End If

End Sub
