VERSION 5.00
Begin VB.Form Form35 
   Caption         =   "Proveedor"
   ClientHeight    =   6030
   ClientLeft      =   3975
   ClientTop       =   2595
   ClientWidth     =   9630
   LinkTopic       =   "Form35"
   Picture         =   "Proveedor.frx":0000
   ScaleHeight     =   6030
   ScaleWidth      =   9630
   StartUpPosition =   1  'CenterOwner
   Begin VB.Data Data2 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\ordenconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   372
      Left            =   240
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "proveedor"
      Top             =   360
      Visible         =   0   'False
      Width           =   1710
   End
   Begin VB.TextBox Text4 
      Height          =   405
      Left            =   3720
      TabIndex        =   19
      Top             =   0
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\retencioncov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   372
      Left            =   840
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "proveedor"
      Top             =   0
      Visible         =   0   'False
      Width           =   1710
   End
   Begin VB.TextBox Text5 
      Height          =   288
      Left            =   2880
      TabIndex        =   16
      Text            =   "Text5"
      Top             =   0
      Visible         =   0   'False
      Width           =   492
   End
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   240
      Top             =   0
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
      Left            =   6360
      TabIndex        =   15
      Top             =   4200
      Width           =   1575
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
      Left            =   8040
      Picture         =   "Proveedor.frx":1FA442
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Busqueda Rápida Registro"
      Top             =   4080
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
      Left            =   2760
      Picture         =   "Proveedor.frx":1FAF16
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Agregar Nuevo Registro"
      Top             =   4920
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
      Left            =   4680
      Picture         =   "Proveedor.frx":1FB9EA
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Guardar el Regstro"
      Top             =   4920
      Visible         =   0   'False
      Width           =   975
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
      Left            =   5640
      Picture         =   "Proveedor.frx":1FC4BE
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Mostrar Siguiente Registro"
      Top             =   4920
      Width           =   975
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
      Left            =   4680
      Picture         =   "Proveedor.frx":1FC8F0
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Mostrar el Registro Anterior"
      Top             =   4920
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
      Left            =   6600
      Picture         =   "Proveedor.frx":1FCD22
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Salir y Volver a la Menú Principal"
      Top             =   4920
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
      Left            =   5640
      Picture         =   "Proveedor.frx":1FD424
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Cancelar la Operación en Proceso"
      Top             =   4920
      Visible         =   0   'False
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
      Left            =   3720
      Picture         =   "Proveedor.frx":1FDC88
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Modificar Datos del Registro"
      Top             =   4920
      Width           =   975
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H80000003&
      Caption         =   "Datos Relevantes del Proveedor"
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
      Height          =   3135
      Left            =   360
      TabIndex        =   0
      Top             =   840
      Width           =   9015
      Begin VB.TextBox Text11 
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
         Left            =   4080
         Locked          =   -1  'True
         TabIndex        =   27
         Top             =   2400
         Width           =   1695
      End
      Begin VB.TextBox Text10 
         Height          =   735
         Left            =   1200
         MultiLine       =   -1  'True
         TabIndex        =   26
         Top             =   1080
         Visible         =   0   'False
         Width           =   7575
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
         ForeColor       =   &H80000006&
         Height          =   390
         Left            =   4080
         Locked          =   -1  'True
         TabIndex        =   24
         Top             =   1920
         Width           =   2055
      End
      Begin VB.TextBox Text8 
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
         Left            =   6840
         Locked          =   -1  'True
         TabIndex        =   22
         Top             =   1920
         Width           =   1935
      End
      Begin VB.TextBox Text7 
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
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   20
         Top             =   1920
         Width           =   2055
      End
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
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   3
         Top             =   480
         Width           =   1935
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
         Left            =   4080
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   360
         Width           =   4695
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
         Left            =   1200
         Locked          =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         Top             =   1080
         Width           =   7695
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Condición de Pago"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   630
         Left            =   3000
         TabIndex        =   28
         Top             =   2400
         Width           =   1125
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Email"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000007&
         Height          =   270
         Left            =   3360
         TabIndex        =   25
         Top             =   1920
         Width           =   525
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fax"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000007&
         Height          =   270
         Left            =   6360
         TabIndex        =   23
         Top             =   1920
         Width           =   315
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tlfs"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000007&
         Height          =   270
         Left            =   360
         TabIndex        =   21
         Top             =   1920
         Width           =   360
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
         ForeColor       =   &H80000007&
         Height          =   270
         Left            =   240
         TabIndex        =   6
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
         ForeColor       =   &H80000007&
         Height          =   270
         Left            =   3240
         TabIndex        =   5
         Top             =   480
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
         ForeColor       =   &H80000007&
         Height          =   270
         Left            =   120
         TabIndex        =   4
         Top             =   1200
         Width           =   885
      End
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
      Left            =   6600
      TabIndex        =   18
      Top             =   120
      Width           =   585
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
      Left            =   8040
      TabIndex        =   17
      Top             =   120
      Width           =   1035
   End
End
Attribute VB_Name = "Form35"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim ini As Integer
Dim Z As Integer
Private Sub agregar_Click()

Text1.Locked = False
Text11.Locked = False
Text2.Locked = False
Text3.Locked = False
Text3.Visible = True
Text7.Locked = False
Text8.Locked = False
Text9.Locked = False
Text10.Visible = False

Text6.Visible = False
buscar.Visible = False
AGREGAR.Visible = False
SIGUIENTE.Visible = False
ANTERIOR.Visible = False
guardar.Visible = True
guardar.Enabled = True
cancelar.Visible = True
modificar.Visible = False
'eliminar.Visible = False
SALIR.Visible = False
Text1.SetFocus

Text1.Text = ""
Text2.Text = ""
Text3.Text = ""
Text7.Text = ""
Text8.Text = ""
Text9.Text = ""
Text11.Text = ""

Text5.Text = 1

End Sub

Private Sub ANTERIOR_Click()

If Z = 0 Then
Data2.Recordset.MoveFirst
End If


 Text1.Locked = True
 Text11.Locked = True
 Text2.Locked = True
 Text3.Visible = False
 Text10.Visible = True
 Text7.Locked = True
 Text8.Locked = True
 Text9.Locked = True
 Text1.Locked = True
  
 If Z <> 0 Then
  Data2.Recordset.MovePrevious
 End If
 If Not (Data2.Recordset.BOF) Then
 Z = Z + 1
 p = 200000
 I = 0
 For I = 0 To p
  If Data2.Recordset("anulado") = False Then
   I = p
  Else
   If Not (Data2.Recordset.BOF) Then
    Data2.Recordset.MovePrevious
   Else
    I = p
    Data2.Recordset.MoveNext
    SIGUIENTE.Enabled = True
    ANTERIOR.Enabled = False
   End If
  End If
 Next I
 
 SIGUIENTE.Enabled = True
 ANTERIOR.Enabled = True
 Text1.Text = Data2.Recordset("rif_prov")
Text2.Text = Data2.Recordset("nomprov")
Text10.Text = Data2.Recordset("dirprov")
Text7.Text = Data2.Recordset("tlfprov")
Text8.Text = Data2.Recordset("fax")
Text9.Text = Data2.Recordset("email")
Text11.Text = Data2.Recordset("condicion_pago")
Else
Data2.Recordset.MoveNext
    SIGUIENTE.Enabled = True
    ANTERIOR.Enabled = False
End If



End Sub

Private Sub buscar_Click()
If Text6.Text <> "" Then
 X = "(rif_prov='" + Text6.Text + "')"
Data2.Recordset.FindFirst X
If Not (Data2.Recordset.NoMatch) Then
Text1.Text = Data2.Recordset("rif_prov")
Text2.Text = Data2.Recordset("nomprov")
Text10.Text = Data2.Recordset("dirprov")
Text7.Text = Data2.Recordset("tlfprov")
Text8.Text = Data2.Recordset("fax")
Text9.Text = Data2.Recordset("email")
Text11.Text = Data2.Recordset("condicion_pago")

Text1.Locked = True
Text11.Locked = True
 
 Text2.Locked = True
 Text3.Visible = False
 Text10.Visible = True
 Text10.Locked = True
 Text7.Locked = True
 Text8.Locked = True
 Text9.Locked = True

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
guardar.Visible = False
AGREGAR.Visible = True
SIGUIENTE.Visible = True
ANTERIOR.Visible = True
cancelar.Visible = False
modificar.Visible = True
'eliminar.Visible = True
SALIR.Visible = True
buscar.Visible = True
Text3.Visible = False
Text10.Visible = True
Text10.Text = ""
 Text1.Locked = True
 Text6.Visible = True
 Text2.Locked = True
 Text3.Visible = False
 Text10.Visible = True
 
 Text11.Locked = True
 Text10.Locked = True
 Text7.Locked = True
 Text8.Locked = True
 Text9.Locked = True
Text6.SetFocus
End If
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
Label1.Caption = Date
ini = 0
If Text4 = "" Then
Text6.SetFocus
End If
End Sub

Private Sub Guardarprov()
If Text5.Text = 1 Then
 If Text1.Text <> "" Then
  X = "(rif_prov='" + Text1.Text + "')"
  Data2.Recordset.FindFirst X
  If (Data2.Recordset.NoMatch) Then
   Data2.Recordset.AddNew
   Text7.Text = StrConv(Text7.Text, 1)
   Text8.Text = StrConv(Text8.Text, 1)
   Text9.Text = StrConv(Text9.Text, 1)
Data2.Recordset("rif_prov") = Text1.Text
Data2.Recordset("nomprov") = Text2.Text
Data2.Recordset("dirprov") = Text3.Text
Data2.Recordset("tlfprov") = Text7.Text
Data2.Recordset("fax") = Text8.Text
Data2.Recordset("email") = Text9.Text
Data2.Recordset("condicion_pago") = Text11.Text

Data2.Recordset.Update
Data2.Refresh


'Text5.Text = 1

Else
j = MsgBox("YA EXISTE ESTE RIF", vbOKCancel, "MENSAJE")
End If
Else
j = MsgBox("DATOS INCOMPLETOS", vbOKCancel, "MENSAJE")
End If
Else
If Text1.Text <> "" Then
  X = "(rif_prov='" + Text1.Text + "')"
  Data2.Recordset.FindFirst X
  If Not (Data2.Recordset.NoMatch) Then
Data2.Recordset.Edit
Text7.Text = StrConv(Text7.Text, 1)
   Text8.Text = StrConv(Text8.Text, 1)
   
Data2.Recordset("rif_prov") = Text1.Text
Data2.Recordset("nomprov") = Text2.Text
Data2.Recordset("dirprov") = Text3.Text
Data2.Recordset("tlfprov") = Text7.Text
Data2.Recordset("fax") = Text8.Text
Data2.Recordset("email") = Text9.Text
Data2.Recordset("condicion_pago") = Text11.Text

Data2.Recordset.Update
Data2.Refresh
End If
End If
 

End If

End Sub



Private Sub GUARDAR_Click()
Guardarprov
If Text5.Text = 1 Then
If Text1.Text <> "" Then
 X = "(rifprov='" + Text1.Text + "')"
Data1.Recordset.FindFirst X
If (Data1.Recordset.NoMatch) Then
Data1.Recordset.AddNew
Text1.Text = StrConv(Text1.Text, 1)
Text2.Text = StrConv(Text2.Text, 1)
Text3.Text = StrConv(Text3.Text, 1)
Data1.Recordset("rifprov") = Text1.Text
Data1.Recordset("nomprov") = Text2.Text
Data1.Recordset("direcprov") = Text3.Text
Data1.Recordset.Update
Data1.Refresh


Text5.Text = 0

guardar.Visible = False
AGREGAR.Visible = True
SIGUIENTE.Visible = True
ANTERIOR.Visible = True
cancelar.Visible = False
modificar.Visible = True
'eliminar.Visible = True
SALIR.Visible = True
buscar.Visible = True
Text6.Visible = True
Text6.SetFocus

 
Text1.Locked = True
Text2.Locked = True
Text3.Locked = True
Text7.Locked = True
Text8.Locked = True
Text9.Locked = True
Text11.Locked = True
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


Text1.Text = StrConv(Text1.Text, 1)
Text2.Text = StrConv(Text2.Text, 1)
Text3.Text = StrConv(Text3.Text, 1)
If Text1.Text <> "" Then
 X = "(rifprov='" + Text1.Text + "')"
 Data1.Recordset.FindFirst X
 If Not (Data1.Recordset.NoMatch) Then
 Data1.Recordset.Edit
  Data1.Recordset("nomprov") = Text2.Text
  Data1.Recordset("direcprov") = Text3.Text
  Data1.Recordset.Update
  Data1.Refresh
  Text1.Locked = True
Text2.Locked = True
Text3.Locked = True
Text7.Locked = True
Text8.Locked = True
Text9.Locked = True
Text11.Locked = True
 End If
End If
guardar.Visible = False
AGREGAR.Visible = True
SIGUIENTE.Visible = True
SALIR.Visible = True
ANTERIOR.Visible = True
cancelar.Visible = False
modificar.Visible = True
'eliminar.Visible = True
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
Text3.Visible = True
 Text10.Visible = False
 Text3.Text = Text10.Text
Text7.Locked = False
Text8.Locked = False
Text9.Locked = False
 Text11.Locked = False
 

Text2.SetFocus
Text6.Visible = False

AGREGAR.Visible = False
SIGUIENTE.Visible = False
ANTERIOR.Visible = False
buscar.Visible = False
guardar.Visible = True
guardar.Enabled = True
cancelar.Visible = True
modificar.Visible = False
'eliminar.Visible = False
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

If Z = 0 Then
Data2.Recordset.MoveFirst
End If


 Text1.Locked = True
 Text2.Locked = True
 Text3.Visible = False
 Text10.Visible = True
 Text10.Locked = True
 Text7.Locked = True
 Text11.Locked = True
 
 Text8.Locked = True
 Text9.Locked = True
  
 If Z <> 0 Then
  Data2.Recordset.MoveNext
 End If
 If Not (Data2.Recordset.EOF) Then
 Z = Z + 1
 p = 200000
 I = 0
 For I = 0 To p
  If Data2.Recordset("anulado") = False Then
   I = p
  Else
   If Not (Data2.Recordset.EOF) Then
    Data2.Recordset.MoveNext
   Else
    I = p
    Data2.Recordset.MovePrevious
    SIGUIENTE.Enabled = False
    ANTERIOR.Enabled = True
   End If
  End If
 Next I
 
 SIGUIENTE.Enabled = True
 ANTERIOR.Enabled = True
 Text1.Text = Data2.Recordset("rif_prov")
Text2.Text = Data2.Recordset("nomprov")
Text10.Text = Data2.Recordset("dirprov")
Text7.Text = Data2.Recordset("tlfprov")
Text8.Text = Data2.Recordset("fax")
Text9.Text = Data2.Recordset("email")
Text11.Text = Data2.Recordset("condicion_pago")

Else
Data2.Recordset.MovePrevious
    SIGUIENTE.Enabled = False
    ANTERIOR.Enabled = True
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



Private Sub Text11_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text11.Text <> "" Then
Text11.Text = StrConv(Text11.Text, 1)
guardar.SetFocus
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
Text7.SetFocus
End If
End If
End Sub

Private Sub Text6_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
If Text6.Text <> "" Then
 X = "(rif_prov='" + Text6.Text + "')"
Data2.Recordset.FindFirst X
If Not (Data2.Recordset.NoMatch) Then
Text1.Text = Data2.Recordset("rif_prov")
Text2.Text = Data2.Recordset("nomprov")
Text10.Text = Data2.Recordset("dirprov")
Text7.Text = Data2.Recordset("tlfprov")
Text8.Text = Data2.Recordset("fax")
Text9.Text = Data2.Recordset("email")
Text11.Text = Data2.Recordset("condicion_pago")

Text1.Locked = True
 Text2.Locked = True
 Text3.Visible = False
 Text11.Locked = True
 
 Text10.Visible = True
 Text10.Locked = True
 Text7.Locked = True
 Text8.Locked = True
 Text9.Locked = True

Else
j = MsgBox("ESTE REGISTRO NO EXISTE")
End If
Else
j = MsgBox("Primero debe que ubicar el registro a buscar")
End If
Text6.Text = ""
End If
End Sub



Private Sub Text7_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text7.Text <> "" Then
Text9.SetFocus
End If
End If

End Sub
Private Sub Text8_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text8.Text <> "" Then
Text11.SetFocus
End If
End If

End Sub
Private Sub Text9_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text9.Text <> "" Then
Text8.SetFocus
End If
End If

End Sub


Private Sub Timer1_Timer()
Label6.Caption = Time
End Sub



