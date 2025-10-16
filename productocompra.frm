VERSION 5.00
Begin VB.Form Form54 
   Caption         =   "Producto Compra"
   ClientHeight    =   6744
   ClientLeft      =   4980
   ClientTop       =   2592
   ClientWidth     =   7716
   LinkTopic       =   "Form54"
   Picture         =   "productocompra.frx":0000
   ScaleHeight     =   6744
   ScaleWidth      =   7716
   StartUpPosition =   1  'CenterOwner
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   6480
      Top             =   120
   End
   Begin VB.TextBox Text5 
      Height          =   288
      Left            =   6600
      TabIndex        =   16
      Text            =   "Text5"
      Top             =   120
      Visible         =   0   'False
      Width           =   612
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\ordenconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   3480
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "producto"
      Top             =   120
      Visible         =   0   'False
      Width           =   1032
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H80000003&
      Caption         =   "Producto"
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
      Height          =   1575
      Left            =   360
      TabIndex        =   11
      Top             =   720
      Width           =   6975
      Begin VB.TextBox Text4 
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
         Left            =   3720
         Locked          =   -1  'True
         TabIndex        =   21
         Top             =   960
         Width           =   1695
      End
      Begin VB.TextBox Text10 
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
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   19
         Top             =   960
         Width           =   1215
      End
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
         Left            =   3720
         Locked          =   -1  'True
         TabIndex        =   13
         Top             =   360
         Width           =   3135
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
         Locked          =   -1  'True
         TabIndex        =   12
         Top             =   360
         Width           =   1215
      End
      Begin VB.Label Label4 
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
         Left            =   2760
         TabIndex        =   22
         Top             =   1080
         Width           =   825
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Precio"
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
         Left            =   360
         TabIndex        =   20
         Top             =   1080
         Width           =   570
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   " Descripción"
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
         Left            =   2520
         TabIndex        =   15
         Top             =   360
         Width           =   1140
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   " Código"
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
         TabIndex        =   14
         Top             =   360
         Width           =   720
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H80000003&
      Caption         =   "Proveedor"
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
      Height          =   2055
      Left            =   1440
      TabIndex        =   10
      Top             =   2400
      Width           =   4815
      Begin VB.CommandButton Command1 
         BackColor       =   &H8000000E&
         Caption         =   "Buscar Empresa"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   2880
         Picture         =   "productocompra.frx":1FA442
         Style           =   1  'Graphical
         TabIndex        =   27
         ToolTipText     =   "Seguir Agregando Productos a la Factura"
         Top             =   240
         Width           =   1575
      End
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
         Height          =   630
         Left            =   1680
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   25
         Top             =   1200
         Width           =   3015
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
         Left            =   600
         Locked          =   -1  'True
         TabIndex        =   23
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ranzón Social"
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
         Left            =   240
         TabIndex        =   26
         Top             =   1320
         Width           =   1305
      End
      Begin VB.Label Label1 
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
         Height          =   270
         Left            =   240
         TabIndex        =   24
         Top             =   360
         Width           =   270
      End
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\ordenconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   360
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "proveedor"
      Top             =   0
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text6 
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
      Left            =   5040
      TabIndex        =   9
      Top             =   4800
      Width           =   1215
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
      Left            =   720
      Picture         =   "productocompra.frx":1FA7E5
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Agregar Nuevo Registro"
      Top             =   5640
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
      Left            =   3600
      Picture         =   "productocompra.frx":1FB2B9
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Guardar el Regstro"
      Top             =   5640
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
      Left            =   4560
      Picture         =   "productocompra.frx":1FBD8D
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Mostrar Siguiente Registro"
      Top             =   5640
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
      Left            =   3600
      Picture         =   "productocompra.frx":1FC1BF
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Mostrar el Registro Anterior"
      Top             =   5640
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
      Left            =   5520
      Picture         =   "productocompra.frx":1FC5F1
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Salir y Volver a la Menú Principal"
      Top             =   5640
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
      Left            =   4560
      Picture         =   "productocompra.frx":1FCCF3
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Cancelar la Operación en Proceso"
      Top             =   5640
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
      Left            =   2640
      Picture         =   "productocompra.frx":1FD557
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Eliminar Registro"
      Top             =   5640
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
      Left            =   1680
      Picture         =   "productocompra.frx":1FEFDD
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Modificar Datos del Registro"
      Top             =   5640
      Width           =   975
   End
   Begin VB.CommandButton buscar 
      BackColor       =   &H8000000E&
      Caption         =   "Buscar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   8.4
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   720
      Left            =   6360
      Picture         =   "productocompra.frx":1FFAB1
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Busqueda Rápida Registro"
      Top             =   4680
      Width           =   975
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label5"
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
      Left            =   2640
      TabIndex        =   18
      Top             =   120
      Width           =   585
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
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
      Left            =   3960
      TabIndex        =   17
      Top             =   120
      Width           =   75
   End
End
Attribute VB_Name = "Form54"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Z As Integer

Private Sub buscar_Click()
If Text6.Text <> "" Then
X = "codprod=" + Text6.Text + ""
Data1.Recordset.FindFirst X
If Not (Data1.Recordset.NoMatch) Then
If Data1.Recordset("ANULADO") = False Then
 Text1.Text = Data1.Recordset("codprod")
 Text2.Text = Data1.Recordset("descprod")
 Text4.Text = Data1.Recordset("cant")
 Text9.Text = Data1.Recordset("rif_prov")
 Text10.Text = Data1.Recordset("precio")
 
 X = "(rif_prov='" + Text9.Text + "')"
 Data2.Recordset.FindFirst X
 If Not (Data2.Recordset.NoMatch) Then
  Text3.Text = Data2.Recordset("nomprov")
 End If
Text1.Locked = True
Text2.Locked = True
Text3.Locked = True
Text4.Locked = True
Text10.Locked = True
Text9.Locked = True


Else
j = MsgBox("ESTE REGISTRO FUE BORRADO, PARA RECUPERARLO DIRIJASE A LA PAPELERA DE RECICLAJE")
End If
Else
j = MsgBox("Este Registro no Existe")
End If

Else
j = MsgBox("Primero debe que ubicar el registro a buscar")
End If
End Sub

Private Sub Command1_Click()
Form55.Text2.Text = 1
Form55.Show
Form55.MSFlexGrid1.SetFocus
End Sub
Private Sub agregar_Click()

Text1.Locked = True
Text2.Locked = False
Text4.Locked = False
Text10.Locked = False
Text9.Locked = False


AGREGAR.Visible = False
SIGUIENTE.Visible = False
ANTERIOR.Visible = False
GUARDAR.Visible = True
Command1.Enabled = True
GUARDAR.Enabled = True
cancelar.Visible = True
modificar.Visible = False
eliminar.Visible = False
SALIR.Visible = False
buscar.Visible = False
Text6.Visible = False

Text1.Text = ""
Text2.Text = ""
Text3.Text = ""
Text4.Text = ""
Text10.Text = ""
Text9.Text = ""

Text5.Text = 1
Text2.SetFocus
Data1.Recordset.MoveLast
Text1.Text = Val((Data1.Recordset("codprod")) + 1)


End Sub

Private Sub ANTERIOR_Click()

If Z = 0 Then
 Data1.Recordset.MoveFirst
End If
Command1.Enabled = False

Text1.Locked = True
Text2.Locked = True
Text3.Locked = True
Text4.Locked = True
Text10.Locked = True
Text9.Locked = True

 
 If Z <> 0 Then
  Data1.Recordset.MovePrevious
 End If
 If Not (Data1.Recordset.BOF) Then
  Z = Z + 1
  p = 200000
  I = 0
  For I = 0 To p
   If Data1.Recordset("anulado") = False Then
    I = p
   Else
    If Not (Data1.Recordset.BOF) Then
    Data1.Recordset.MovePrevious
   Else
    I = p
    Data1.Recordset.MoveNext
    SIGUIENTE.Enabled = True
    ANTERIOR.Enabled = False
   End If
  End If
 Next I
 
 SIGUIENTE.Enabled = True
 ANTERIOR.Enabled = True
 Text1.Text = Data1.Recordset("codprod")
 Text2.Text = Data1.Recordset("descprod")
 Text4.Text = Data1.Recordset("cant")
 Text9.Text = Data1.Recordset("rif_prov")
 Text10.Text = Data1.Recordset("precio")
 
 X = "(rif_prov='" + Text9.Text + "')"
 Data2.Recordset.FindFirst X
 If Not (Data2.Recordset.NoMatch) Then
  Text3.Text = Data2.Recordset("nomprov")
 End If
Else
 Data1.Recordset.MoveNext
 SIGUIENTE.Enabled = True
 ANTERIOR.Enabled = False
End If
End Sub

Private Sub cancelar_Click()
GUARDAR.Visible = False
AGREGAR.Visible = True
SIGUIENTE.Visible = True
ANTERIOR.Visible = True
cancelar.Visible = False
modificar.Visible = True
eliminar.Visible = True
SALIR.Visible = True
Command1.Enabled = False

Text1.Locked = True
Text2.Locked = True
Text3.Locked = True
Text4.Locked = True
Text10.Locked = True
Text9.Locked = True


End Sub


Private Sub eliminar_Click()
If Text1.Text <> "" Then
j = MsgBox("¿Desea Eliminar este Registro?", vbOKCancel, "aviso")
If j = vbOK Then
Data1.Recordset.Edit
Data1.Recordset("anulado") = True
Data1.Recordset.Update
Data1.Refresh
Data2.Refresh


Command1.Enabled = False

Text1.Text = ""
Text2.Text = ""
Text3.Text = ""
Text4.Text = ""
Text10.Text = ""
Text9.Text = ""
Text7.Text = ""

j = MsgBox("Cliente Borrado")
End If
Else
j = MsgBox("Primero Tiene que ubicar el registro a Eliminar")
End If
End Sub

Private Sub Form_Activate()
Label5.Caption = Date
If Text6.Visible = True Then
Text6.SetFocus
End If
End Sub



Private Sub GUARDAR_Click()
Text1.Text = StrConv(Text1.Text, 1)
Text2.Text = StrConv(Text2.Text, 1)
Text4.Text = StrConv(Text4.Text, 1)
Text10.Text = StrConv(Text10.Text, 1)
Text9.Text = StrConv(Text9.Text, 1)

If Text5.Text = 1 Then
 If Text1.Text <> "" And Text9.Text <> "" Then
  X = "codprod=" + Text1.Text + ""
   Data1.Recordset.FindFirst X
  If (Data1.Recordset.NoMatch) Then
    Data1.Recordset.AddNew
    Data1.Recordset("codprod") = Text1.Text
    Data1.Recordset("descprod") = Text2.Text
    Data1.Recordset("cant") = Text4.Text
    Data1.Recordset("precio") = Text10.Text
    Data1.Recordset("rif_prov") = Text9.Text
    Data1.Recordset.Update
    Data1.Refresh
    
    Text5.Text = 0

    GUARDAR.Visible = False
    Command1.Enabled = False
    AGREGAR.Visible = True
    SIGUIENTE.Visible = True
    ANTERIOR.Visible = True
    cancelar.Visible = False
    modificar.Visible = True
    eliminar.Visible = True
    SALIR.Visible = True

Text1.Locked = True
Text2.Locked = True
Text4.Locked = True
Text10.Locked = True
Text9.Locked = True
buscar.Visible = True
Text6.Visible = True

Text6.SetFocus

  Else
    j = MsgBox("YA EXISTE ESA CÉDULA", vbOKCancel, "MENSAJE")
   End If
  Else
   j = MsgBox("DATOS INCOMPLETOS", vbOKCancel, "MENSAJE")
  End If
 Else
  Data1.Recordset.Edit
    Data1.Recordset("codprod") = Text1.Text
    Data1.Recordset("descprod") = Text2.Text
    Data1.Recordset("cant") = Text4.Text
    Data1.Recordset("precio") = Text10.Text
    Data1.Recordset("rif_prov") = Text9.Text
    Data1.Recordset.Update
    Data1.Refresh
    
Text1.Locked = True
Text2.Locked = True
Text4.Locked = True
Text10.Locked = True
Text9.Locked = True
Text6.SetFocus
  
  GUARDAR.Visible = False
  Command1.Enabled = False
  AGREGAR.Visible = True
  SIGUIENTE.Visible = True
  SALIR.Visible = True
  ANTERIOR.Visible = True
  cancelar.Visible = False
  modificar.Visible = True
  eliminar.Visible = True
 End If
End Sub






Private Sub modificar_Click()
If Text1.Text <> "" Then
Text5.Text = 0
Text1.Locked = True
Text2.Locked = False
'Text3.Locked = False
Text4.Locked = False
Text10.Locked = False
Text9.Locked = False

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
Command1.Enabled = True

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
If Z = 0 Then
 Data1.Recordset.MoveFirst
End If

Text1.Locked = True
Text2.Locked = True
Text3.Locked = True
Text4.Locked = True
Text10.Locked = True
Text9.Locked = True
Command1.Enabled = False

 If Z <> 0 Then
  Data1.Recordset.MoveNext
 End If
 If Not (Data1.Recordset.EOF) Then
  Z = Z + 1
  p = 200000
  I = 0
  For I = 0 To p
   If Data1.Recordset("anulado") = False Then
    I = p
   Else
    If Not (Data1.Recordset.EOF) Then
    Data1.Recordset.MoveNext
   Else
    I = p
    Data1.Recordset.MovePrevious
    SIGUIENTE.Enabled = True
    ANTERIOR.Enabled = False
   End If
  End If
 Next I
 
 SIGUIENTE.Enabled = True
 ANTERIOR.Enabled = True
 Text1.Text = Data1.Recordset("codprod")
 Text2.Text = Data1.Recordset("descprod")
 Text4.Text = Data1.Recordset("cant")
 Text9.Text = Data1.Recordset("rif_prov")
 Text10.Text = Data1.Recordset("precio")
 X = "(rif_prov='" + Text9.Text + "')"
 Data2.Recordset.FindFirst X
 If Not (Data2.Recordset.NoMatch) Then
  Text3.Text = Data2.Recordset("nomprov")
 End If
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
Text10.SetFocus
End If
End If
End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text3.Text <> "" Then
Text10.SetFocus
End If
End If
End Sub
Private Sub Text10_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text10.Text <> "" Then
Text4.SetFocus
End If
End If
End Sub
Private Sub Text12_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text12.Text <> "" Then
Text11.SetFocus
Else
Text12.Text = Label5.Caption
End If
End If
End Sub
Private Sub Text11_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text11.Text <> "" Then
Text9.SetFocus
Else
Text11.Text = Label5.Caption
End If
End If
End Sub

Private Sub Text4_Change()
If Not IsNumeric(Text4.Text) Then
Text4.Text = ""

End If
End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If Text4.Text <> "" Then
  Command1.SetFocus
 End If
End If

End Sub

Private Sub Text6_Change()
If Not IsNumeric(Text6.Text) Then
Text6.Text = ""
End If
End Sub

Private Sub Text6_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text6.Text <> "" Then
X = "codprod=" + Text6.Text + ""
Data1.Recordset.FindFirst X
If Not (Data1.Recordset.NoMatch) Then
If Data1.Recordset("ANULADO") = False Then
 Text1.Text = Data1.Recordset("codprod")
 Text2.Text = Data1.Recordset("descprod")
 Text4.Text = Data1.Recordset("cant")
 Text9.Text = Data1.Recordset("rif_prov")
 Text10.Text = Data1.Recordset("precio")
 X = "(rif_prov='" + Text9.Text + "')"
 Data2.Recordset.FindFirst X
 If Not (Data2.Recordset.NoMatch) Then
  Text3.Text = Data2.Recordset("nomprov")
 End If
Text1.Locked = True
Text2.Locked = True
Text3.Locked = True
Text4.Locked = True
Text10.Locked = True
Text9.Locked = True
Text7.Locked = True
Command1.Enabled = False


Else
j = MsgBox("ESTE REGISTRO FUE BORRADO, PARA RECUPERARLO DIRIJASE A LA PAPELERA DE RECICLAJE")
End If
Else
j = MsgBox("Este Registro no Existe")
End If

Else
j = MsgBox("Primero debe que ubicar el registro a buscar")
End If
Text6.Text = ""
End If

End Sub



Private Sub Text9_KeyPress(KeyAscii As Integer)
If Text9.Text <> "" Then
If KeyAscii = 13 Then
   X = "(rif_prov='" + Text9.Text + "')"
   Data2.Recordset.FindFirst X
  If Not (Data2.Recordset.NoMatch) Then
  GUARDAR.Visible = True
  Text4.SetFocus
  Else
  j = MsgBox("Este Rif de Proveedor no Existe")
  GUARDAR.Visible = False
  End If
  End If
  End If
End Sub

Private Sub Timer1_Timer()
Label9.Caption = Time
End Sub


