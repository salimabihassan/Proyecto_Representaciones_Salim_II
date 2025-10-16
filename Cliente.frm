VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Cliente"
   ClientHeight    =   5730
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9195
   LinkTopic       =   "Form1"
   Picture         =   "Cliente.frx":0000
   ScaleHeight     =   5730
   ScaleWidth      =   9195
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton precio 
      BackColor       =   &H8000000E&
      Caption         =   "ESTABLECER PRECIOS"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   5880
      Picture         =   "Cliente.frx":1FA442
      Style           =   1  'Graphical
      TabIndex        =   23
      ToolTipText     =   "Cancelar la Operación en Proceso"
      Top             =   4680
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.PictureBox Picture1 
      Height          =   1215
      Left            =   7800
      Picture         =   "Cliente.frx":1FA861
      ScaleHeight     =   1155
      ScaleWidth      =   1275
      TabIndex        =   22
      Top             =   0
      Width           =   1335
   End
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   2400
      Top             =   720
   End
   Begin VB.CommandButton buscar 
      BackColor       =   &H8000000E&
      Caption         =   "Buscar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   720
      Left            =   7200
      Picture         =   "Cliente.frx":1FADCA
      Style           =   1  'Graphical
      TabIndex        =   19
      ToolTipText     =   "Busqueda Rápida Registro"
      Top             =   3600
      Width           =   975
   End
   Begin VB.CommandButton modificar 
      BackColor       =   &H8000000E&
      Caption         =   "Modificar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   2040
      Picture         =   "Cliente.frx":1FB89E
      Style           =   1  'Graphical
      TabIndex        =   18
      ToolTipText     =   "Modificar Datos del Registro"
      Top             =   4680
      Width           =   975
   End
   Begin VB.CommandButton eliminar 
      BackColor       =   &H8000000E&
      Caption         =   "Eliminar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   3000
      Picture         =   "Cliente.frx":1FC372
      Style           =   1  'Graphical
      TabIndex        =   17
      ToolTipText     =   "Eliminar Registro"
      Top             =   4680
      Width           =   975
   End
   Begin VB.CommandButton cancelar 
      BackColor       =   &H8000000E&
      Caption         =   "Cancelar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   4920
      Picture         =   "Cliente.frx":1FDDF8
      Style           =   1  'Graphical
      TabIndex        =   16
      ToolTipText     =   "Cancelar la Operación en Proceso"
      Top             =   4680
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CommandButton SALIR 
      BackColor       =   &H8000000E&
      Caption         =   "Salir"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   7200
      Picture         =   "Cliente.frx":1FE65C
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Salir y Volver a la Menú Principal"
      Top             =   4680
      Width           =   975
   End
   Begin VB.TextBox Text5 
      Height          =   288
      Left            =   1320
      TabIndex        =   14
      Text            =   "Text5"
      Top             =   0
      Visible         =   0   'False
      Width           =   492
   End
   Begin VB.CommandButton ANTERIOR 
      BackColor       =   &H8000000E&
      Caption         =   "Anterior"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   3960
      Picture         =   "Cliente.frx":1FED5E
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Mostrar el Registro Anterior"
      Top             =   4680
      Width           =   975
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   372
      Left            =   1080
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "cliente"
      Top             =   0
      Visible         =   0   'False
      Width           =   912
   End
   Begin VB.CommandButton SIGUIENTE 
      BackColor       =   &H8000000E&
      Caption         =   "Siguiente"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   4920
      Picture         =   "Cliente.frx":1FF190
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Mostrar Siguiente Registro"
      Top             =   4680
      Width           =   975
   End
   Begin VB.CommandButton GUARDAR 
      BackColor       =   &H8000000E&
      Caption         =   "Guardar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   3960
      Picture         =   "Cliente.frx":1FF5C2
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Guardar el Regstro"
      Top             =   4680
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CommandButton AGREGAR 
      BackColor       =   &H8000000E&
      Caption         =   "Agregar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   1080
      Picture         =   "Cliente.frx":200096
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Agregar Nuevo Registro"
      Top             =   4680
      Width           =   975
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H80000013&
      Caption         =   "Datos Relevantes"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   2175
      Left            =   480
      TabIndex        =   1
      Top             =   1320
      Width           =   8175
      Begin VB.TextBox Text1 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   390
         Left            =   960
         Locked          =   -1  'True
         TabIndex        =   5
         Top             =   480
         Width           =   2055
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
         TabIndex        =   4
         Top             =   1320
         Width           =   3975
      End
      Begin VB.TextBox Text3 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   735
         Left            =   4440
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   3
         Top             =   480
         Width           =   3495
      End
      Begin VB.TextBox Text4 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   630
         Left            =   6120
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   2
         Top             =   1320
         Width           =   1935
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rif"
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
         Left            =   240
         TabIndex        =   9
         Top             =   480
         Width           =   270
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nombre"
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
         Left            =   240
         TabIndex        =   8
         Top             =   1440
         Width           =   765
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dirección"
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
         Left            =   3480
         TabIndex        =   7
         Top             =   480
         Width           =   885
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Teléfono"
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
         Left            =   5280
         TabIndex        =   6
         Top             =   1440
         Width           =   840
      End
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   1920
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "precio"
      Top             =   0
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.TextBox Text6 
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000006&
      Height          =   390
      Left            =   5880
      TabIndex        =   0
      Top             =   3720
      Width           =   1215
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   6480
      TabIndex        =   20
      Top             =   120
      Width           =   1035
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   5040
      TabIndex        =   21
      Top             =   120
      Width           =   585
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub agregar_Click()

Text1.Locked = False
Text2.Locked = False
Text3.Locked = False
Text4.Locked = False
precio.Visible = False

Text6.Visible = False
buscar.Visible = False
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

Text1.Text = ""
Text2.Text = ""
Text3.Text = ""
Text4.Text = ""
Text5.Text = 1

End Sub

Private Sub ANTERIOR_Click()
If Not (Data1.Recordset.BOF) Then
Text1.Locked = True
Text2.Locked = True
Text3.Locked = True
Text4.Locked = True

Data1.Recordset.MovePrevious
If Not (Data1.Recordset.BOF) Then
SIGUIENTE.Enabled = True
ANTERIOR.Enabled = True
If Data1.Recordset("ANULADO") = False Then
Text1.Text = Data1.Recordset("rif")
Text2.Text = Data1.Recordset("nomcli")
Text3.Text = Data1.Recordset("dircli")
Text4.Text = Data1.Recordset("tlfcli")
precio.Visible = True
Else
Data1.Recordset.MovePrevious
If Not (Data1.Recordset.BOF) Then
SIGUIENTE.Enabled = True
ANTERIOR.Enabled = True
If Data1.Recordset("ANULADO") = False Then
Text1.Text = Data1.Recordset("rif")
Text2.Text = Data1.Recordset("nomcli")
Text3.Text = Data1.Recordset("dircli")
Text4.Text = Data1.Recordset("tlfcli")
precio.Visible = True
End If
Else
Data1.Recordset.MoveNext
SIGUIENTE.Enabled = True
ANTERIOR.Enabled = False
End If
End If
Else
Data1.Recordset.MoveNext
SIGUIENTE.Enabled = True
ANTERIOR.Enabled = False
End If
End If
End Sub

Private Sub buscar_Click()
If Text6.Text <> "" Then
 X = "(rif='" + Text6.Text + "')"
Data1.Recordset.FindFirst X
If Not (Data1.Recordset.NoMatch) Then
If Data1.Recordset("ANULADO") = False Then
Text1.Text = Data1.Recordset("rif")
Text2.Text = Data1.Recordset("nomcli")
Text3.Text = Data1.Recordset("dircli")
Text4.Text = Data1.Recordset("tlfcli")
precio.Visible = True
Text1.Locked = True
Text2.Locked = True
Text3.Locked = True
Text4.Locked = True

Else
j = MsgBox("ESTE REGISTRO FUE BORRADO, PARA RECUPERARLO DIRIJASE A LA PAPELERA DE RECICLAJE")
End If
Else
j = MsgBox("ESTE REGISTRO NO EXISTE")
End If
Else
j = MsgBox("Primero debe que ubicar el registro a buscar")
End If
Text6.Text = ""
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
buscar.Visible = True

Text1.Locked = True
Text2.Locked = True
Text3.Locked = True
Text4.Locked = True
Text6.Visible = True
Text6.SetFocus
End If
End Sub


Private Sub precio_Click()
Form3.Show
End Sub

Private Sub eliminar_Click()
If Text1.Text <> "" Then
j = MsgBox("¿Desea Eliminar este Registro?", vbOKCancel, "aviso")
If j = vbOK Then
Data1.Recordset.Edit
Data1.Recordset("anulado") = True
Data1.Recordset.Update
Data1.Refresh
precio.Visible = False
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
Text3.Text = ""
Text4.Text = ""
j = MsgBox("cliente borrado")
End If
Else
j = MsgBox("Primero Tiene que ubicar el registro a Eliminar")
End If
End Sub


Private Sub Form_Activate()
If Text6.Enabled = True Then
If Text6.Visible = True Then
Text6.SetFocus
End If
End If
Label1.Caption = Date
End Sub

Private Sub GUARDAR_Click()
Text1.Text = StrConv(Text1.Text, 1)
Text2.Text = StrConv(Text2.Text, 1)
Text3.Text = StrConv(Text3.Text, 1)
Text4.Text = StrConv(Text4.Text, 1)
If Text5.Text = 1 Then
If Text1.Text <> "" Then
 X = "(rif='" + Text1.Text + "')"
Data1.Recordset.FindFirst X
If (Data1.Recordset.NoMatch) Then
Data1.Recordset.AddNew

Data1.Recordset("rif") = Text1.Text
Data1.Recordset("nomcli") = Text2.Text
Data1.Recordset("dircli") = Text3.Text
Data1.Recordset("tlfcli") = Text4.Text
Data1.Recordset.Update
Data1.Refresh

Data2.Recordset.AddNew
Data2.Recordset("rif") = Text1.Text
Data2.Recordset("codprod") = 0
Data2.Recordset("precio") = 0
Data2.Recordset.Update
Data2.Refresh

precio.Visible = True

Text5.Text = 0

GUARDAR.Visible = False
AGREGAR.Visible = True
SIGUIENTE.Visible = True
ANTERIOR.Visible = True
cancelar.Visible = False
modificar.Visible = True
eliminar.Visible = True
SALIR.Visible = True
buscar.Visible = True
Text6.Visible = True
Text6.SetFocus

Text1.Locked = True
Text2.Locked = True
Text3.Locked = True
Text4.Locked = True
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
Data1.Recordset("nomcli") = Text2.Text
Data1.Recordset("dircli") = Text3.Text
Data1.Recordset("tlfcli") = Text4.Text
Data1.Recordset.Update
Data1.Refresh
Text1.Locked = True
Text2.Locked = True
Text3.Locked = True
Text4.Locked = True
precio.Visible = True

GUARDAR.Visible = False
AGREGAR.Visible = True
SIGUIENTE.Visible = True
SALIR.Visible = True
ANTERIOR.Visible = True
cancelar.Visible = False
modificar.Visible = True
eliminar.Visible = True
Text6.Visible = True
Text6.SetFocus
buscar.Visible = True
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
Text3.Locked = False
Text4.Locked = False
Text2.SetFocus
Text6.Visible = False

AGREGAR.Visible = False
SIGUIENTE.Visible = False
ANTERIOR.Visible = False
buscar.Visible = False
GUARDAR.Visible = True
GUARDAR.Enabled = True
cancelar.Visible = True
modificar.Visible = False
eliminar.Visible = False
SALIR.Visible = False
precio.Visible = False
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
If Not (Data1.Recordset.EOF) Then
Text1.Locked = True
Text2.Locked = True
Text3.Locked = True
Text4.Locked = True

Data1.Recordset.MoveNext
If Not (Data1.Recordset.EOF) Then
SIGUIENTE.Enabled = True
ANTERIOR.Enabled = True
If Data1.Recordset("ANULADO") = False Then
Text1.Text = Data1.Recordset("rif")
Text2.Text = Data1.Recordset("nomcli")
Text3.Text = Data1.Recordset("dircli")
Text4.Text = Data1.Recordset("tlfcli")
precio.Visible = True
Else
Data1.Recordset.MoveNext
If Not (Data1.Recordset.EOF) Then
SIGUIENTE.Enabled = True
ANTERIOR.Enabled = True
Text1.Text = Data1.Recordset("rif")
Text2.Text = Data1.Recordset("nomcli")
Text3.Text = Data1.Recordset("dircli")
Text4.Text = Data1.Recordset("tlfcli")
precio.Visible = True
Else
Data1.Recordset.MovePrevious
SIGUIENTE.Enabled = False
ANTERIOR.Enabled = True
End If
End If
Else
Data1.Recordset.MovePrevious
SIGUIENTE.Enabled = False
ANTERIOR.Enabled = True
End If
End If
End Sub



Private Sub Text1_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
If Text1.Text <> "" Then
Text1.Text = StrConv(Text1.Text, 1)
Text2.SetFocus
End If
End If

End Sub
Private Sub Text2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text1.Text <> "" Then
Text2.Text = StrConv(Text2.Text, 1)
Text3.SetFocus
End If
End If
End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text3.Text <> "" Then
Text3.Text = StrConv(Text3.Text, 1)
Text4.SetFocus
End If
End If
End Sub
Private Sub Text4_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text4.Text <> "" Then
Text4.Text = StrConv(Text4.Text, 1)
GUARDAR.SetFocus
End If
End If

End Sub



Private Sub Text6_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
If Text6.Text <> "" Then
Text6.Text = StrConv(Text6.Text, 1)
 X = "(rif='" + Text6.Text + "')"
Data1.Recordset.FindFirst X
If Not (Data1.Recordset.NoMatch) Then
If Data1.Recordset("ANULADO") = False Then
Text1.Text = Data1.Recordset("rif")
Text2.Text = Data1.Recordset("nomcli")
Text3.Text = Data1.Recordset("dircli")
Text4.Text = Data1.Recordset("tlfcli")
precio.Visible = True
Text1.Locked = True
Text2.Locked = True
Text3.Locked = True
Text4.Locked = True

Else
j = MsgBox("ESTE REGISTRO FUE BORRADO, PARA RECUPERARLO DIRIJASE A LA PAPELERA DE RECICLAJE")
End If
Else
j = MsgBox("ESTE REGISTRO NO EXISTE")
End If
Else
j = MsgBox("PRIMERO DEBE ESCRIBIR EL Nº DE RIF O C.I. DEL REGISTRO A BUSCAR")
End If
Text6.Text = ""
End If

End Sub



Private Sub Timer1_Timer()
Label6.Caption = Time
End Sub


