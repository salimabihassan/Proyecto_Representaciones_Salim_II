VERSION 5.00
Begin VB.Form Form2 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Producto"
   ClientHeight    =   4284
   ClientLeft      =   3660
   ClientTop       =   3168
   ClientWidth     =   7296
   LinkTopic       =   "Form2"
   Picture         =   "Producto.frx":0000
   ScaleHeight     =   4284
   ScaleWidth      =   7296
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Text3 
      Height          =   375
      Left            =   0
      TabIndex        =   16
      Text            =   "Text3"
      Top             =   360
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   1440
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "producto"
      Top             =   120
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Timer Timer1 
      Interval        =   100
      Left            =   5160
      Top             =   120
   End
   Begin VB.TextBox Text5 
      Height          =   375
      Left            =   0
      TabIndex        =   13
      Text            =   "text5"
      Top             =   0
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton AGREGAR 
      BackColor       =   &H8000000E&
      Caption         =   "Agregar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.4
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   600
      Picture         =   "Producto.frx":3724AA
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Agregar Nuevo Registro"
      Top             =   3360
      Width           =   975
   End
   Begin VB.CommandButton GUARDAR 
      BackColor       =   &H8000000E&
      Caption         =   "Guardar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.4
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   3480
      Picture         =   "Producto.frx":372F7E
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Guardar el Regstro"
      Top             =   3360
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CommandButton SIGUIENTE 
      BackColor       =   &H8000000E&
      Caption         =   "Siguiente"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.4
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   4440
      Picture         =   "Producto.frx":373A52
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Mostrar Siguiente Registro"
      Top             =   3360
      Width           =   975
   End
   Begin VB.CommandButton ANTERIOR 
      BackColor       =   &H8000000E&
      Caption         =   "Anterior"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.4
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   3480
      Picture         =   "Producto.frx":373E84
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Mostrar el Registro Anterior"
      Top             =   3360
      Width           =   975
   End
   Begin VB.CommandButton SALIR 
      BackColor       =   &H8000000E&
      Caption         =   "Salir"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.4
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   5400
      Picture         =   "Producto.frx":3742B6
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Salir y Volver a la Menú Principal"
      Top             =   3360
      Width           =   975
   End
   Begin VB.CommandButton cancelar 
      BackColor       =   &H8000000E&
      Caption         =   "Cancelar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.4
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   4440
      Picture         =   "Producto.frx":3749B8
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Cancelar la Operación en Proceso"
      Top             =   3360
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CommandButton eliminar 
      BackColor       =   &H8000000E&
      Caption         =   "Eliminar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.4
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   2520
      Picture         =   "Producto.frx":37521C
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Eliminar Registro"
      Top             =   3360
      Width           =   975
   End
   Begin VB.CommandButton modificar 
      BackColor       =   &H8000000E&
      Caption         =   "Modificar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.4
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   1560
      Picture         =   "Producto.frx":376CA2
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Modificar Datos del Registro"
      Top             =   3360
      Width           =   975
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H80000003&
      Caption         =   "Datos Relevantes"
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
      Left            =   1440
      TabIndex        =   0
      Top             =   960
      Width           =   4935
      Begin VB.TextBox Text2 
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
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   1200
         Width           =   3495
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
         Left            =   1200
         TabIndex        =   1
         Top             =   480
         Width           =   1095
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Modelo"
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
         Width           =   720
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Codigo"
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
         TabIndex        =   3
         Top             =   480
         Width           =   675
      End
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.8
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   6120
      TabIndex        =   15
      Top             =   360
      Width           =   585
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label6"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.8
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   6120
      TabIndex        =   14
      Top             =   120
      Width           =   585
   End
End
Attribute VB_Name = "Form2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub agregar_Click()

Text1.Locked = True
Text2.Locked = False

AGREGAR.Visible = False
SIGUIENTE.Visible = False
ANTERIOR.Visible = False
GUARDAR.Visible = True
GUARDAR.Enabled = True
cancelar.Visible = True
modificar.Visible = False
eliminar.Visible = False
SALIR.Visible = False
Text1.SetFocus

Data1.Recordset.MoveLast
Text3.Text = Data1.Recordset("codprod")
Text1.Text = Val(Text3.Text) + 1
Text2.Text = ""
Text2.SetFocus
Text5.Text = 1

End Sub

Private Sub ANTERIOR_Click()



Data1.Recordset.MovePrevious
If Not (Data1.Recordset.BOF) Then
Text1.Locked = True
Text2.Locked = True
SIGUIENTE.Enabled = True
ANTERIOR.Enabled = True
Text1.Text = Data1.Recordset("codprod")
Text2.Text = Data1.Recordset("modprod")
Else
Data1.Recordset.MoveNext
SIGUIENTE.Enabled = True
ANTERIOR.Enabled = False
End If

End Sub

Private Sub cancelar_Click()
j = MsgBox("Si Cancela Se Perderan los Datos, ¿Desea Cancelar?", vbYesNo, "Aviso")
If j = vbYes Then
GUARDAR.Visible = False
AGREGAR.Visible = True
SIGUIENTE.Visible = True
ANTERIOR.Visible = True
cancelar.Visible = False
modificar.Visible = True
eliminar.Visible = True
SALIR.Visible = True

Text1.Locked = True
Text2.Locked = True
End If
End Sub


Private Sub eliminar_Click()
'If Text1.Text <> "" Then
'j = MsgBox("¿Desea Eliminar este Registro?", vbOKCancel, "aviso")
'If j = vbOK Then
'Data1.Recordset.Edit
'Data1.Recordset("anulado") = True
'Data1.Recordset.Update
'Data1.Refresh
'Data2.Refresh


'Data2.Recordset.AddNew
'Data2.Recordset("FECHA") = Label1.Caption
'Data2.Recordset("hora") = Label6.Caption
''Data2.Recordset("cedemp") = Form4.Text1.Text
'Data2.Recordset("operacion") = "Eliminó Cliente"
'Data2.Recordset("registro") = Text1.Text
'Data2.Recordset.Update
'Data2.Refresh
Text1.Text = ""
Text2.Text = ""
j = MsgBox("cliente borrado")
'End If
'Else
'j = MsgBox("Primero Tiene que ubicar el registro a Eliminar")
'End If
End Sub


Private Sub Form_Activate()
Label1.Caption = Date
SIGUIENTE.SetFocus
End Sub

Private Sub GUARDAR_Click()
If Text5.Text = 1 Then
If Text1.Text <> "" Then
 X = "codprod=" + Text1.Text + ""
Data1.Recordset.FindFirst X
If (Data1.Recordset.NoMatch) Then
Data1.Recordset.AddNew

Data1.Recordset("codprod") = Text1.Text
Data1.Recordset("modprod") = Text2.Text
Data1.Recordset.Update
Data1.Refresh


Text5.Text = 0

GUARDAR.Visible = False
AGREGAR.Visible = True
SIGUIENTE.Visible = True
ANTERIOR.Visible = True
cancelar.Visible = False
modificar.Visible = True
eliminar.Visible = True
SALIR.Visible = True

Text1.Locked = True
Text2.Locked = True

'Data2.Recordset.AddNew
'Data2.Recordset("FECHA") = Label1.Caption
'Data2.Recordset("hora") = Label6.Caption
'Data2.Recordset("cedemp") = Form4.Text1.Text
'Data2.Recordset("operacion") = "Agregó Nuevo Cliente"
'Data2.Recordset("registro") = Text1.Text
'Data2.Recordset.Update
'Data2.Refresh

Else
j = MsgBox("YA EXISTE ESTE RIF", vbOKCancel, "MENSAJE")
End If
Else
j = MsgBox("DATOS INCOMPLETOS", vbOKCancel, "MENSAJE")
End If
Else

Data1.Recordset.Edit
Data1.Recordset("modprod") = Text2.Text
Data1.Recordset.Update
Data1.Refresh
Text1.Locked = True
Text2.Locked = True


GUARDAR.Visible = False
AGREGAR.Visible = True
SIGUIENTE.Visible = True
SALIR.Visible = True
ANTERIOR.Visible = True
cancelar.Visible = False
modificar.Visible = True
eliminar.Visible = True

'Data2.Recordset.AddNew
'Data2.Recordset("FECHA") = Label1.Caption
'Data2.Recordset("hora") = Label6.Caption
'Data2.Recordset("cedemp") = Form4.Text1.Text
'Data2.Recordset("operacion") = "Modificó Cliente"
'Data2.Recordset("registro") = Text1.Text
'Data2.Recordset.Update
'Data2.Refresh
End If
End Sub

Private Sub modificar_Click()
If Text1.Text <> "" Then
Text5.Text = 0
Text2.Locked = False
Text2.SetFocus

AGREGAR.Visible = False
SIGUIENTE.Visible = False
ANTERIOR.Visible = False
GUARDAR.Visible = True
GUARDAR.Enabled = True
cancelar.Visible = True
modificar.Visible = False
eliminar.Visible = False
SALIR.Visible = False

Else
j = MsgBox("Tiene que ubicar el registro a modificar")
End If
End Sub

Private Sub SALIR_Click()
j = MsgBox("             ¿Desea Salir?", vbOKCancel, "Aviso")
If j = vbOK Then
Unload Me
End If
End Sub

Private Sub SIGUIENTE_Click()

Data1.Recordset.MoveNext
If Not (Data1.Recordset.EOF) Then
Text1.Locked = True
Text2.Locked = True
Text1.Text = Data1.Recordset("codprod")
Text2.Text = Data1.Recordset("modprod")
ANTERIOR.Enabled = True
Else
Data1.Recordset.MovePrevious
SIGUIENTE.Enabled = False
ANTERIOR.Enabled = True
End If

End Sub



Private Sub Text1_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
If Text1.Text <> "" Then
Text2.SetFocus
End If
End If

End Sub
Private Sub Text2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text1.Text <> "" Then
GUARDAR.SetFocus
End If
End If
End Sub

Private Sub Timer1_Timer()
Label6.Caption = Time
End Sub



