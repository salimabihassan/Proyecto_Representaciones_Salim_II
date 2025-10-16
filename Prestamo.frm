VERSION 5.00
Begin VB.Form Form50 
   Caption         =   "Introducir Prestamos al Trabajador"
   ClientHeight    =   8244
   ClientLeft      =   5172
   ClientTop       =   2772
   ClientWidth     =   6636
   LinkTopic       =   "Form50"
   Picture         =   "Prestamo.frx":0000
   ScaleHeight     =   8244
   ScaleWidth      =   6636
   StartUpPosition =   1  'CenterOwner
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\nominacov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   0
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "prestamo"
      Top             =   0
      Width           =   1140
   End
   Begin VB.TextBox Text5 
      Height          =   288
      Left            =   -240
      TabIndex        =   22
      Text            =   "Text5"
      Top             =   120
      Visible         =   0   'False
      Width           =   492
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\nominacov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   372
      Left            =   -1080
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "trabajador"
      Top             =   0
      Visible         =   0   'False
      Width           =   1710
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
      Left            =   4800
      Picture         =   "Prestamo.frx":1FA442
      Style           =   1  'Graphical
      TabIndex        =   18
      ToolTipText     =   "Busqueda Rápida Registro"
      Top             =   6120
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
      Left            =   3240
      Picture         =   "Prestamo.frx":1FAF16
      Style           =   1  'Graphical
      TabIndex        =   17
      ToolTipText     =   "Cancelar la Operación en Proceso"
      Top             =   7200
      Visible         =   0   'False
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
      Left            =   4200
      Picture         =   "Prestamo.frx":1FB77A
      Style           =   1  'Graphical
      TabIndex        =   16
      ToolTipText     =   "Salir y Volver a la Menú Principal"
      Top             =   7200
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
      Left            =   2280
      Picture         =   "Prestamo.frx":1FBE7C
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Mostrar el Registro Anterior"
      Top             =   7200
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
      Left            =   3240
      Picture         =   "Prestamo.frx":1FC2AE
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Mostrar Siguiente Registro"
      Top             =   7200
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
      Left            =   2280
      Picture         =   "Prestamo.frx":1FC6E0
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Guardar el Regstro"
      Top             =   7200
      Visible         =   0   'False
      Width           =   975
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
      Left            =   1320
      Picture         =   "Prestamo.frx":1FD1B4
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Agregar Nuevo Registro"
      Top             =   7200
      Width           =   975
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H80000003&
      Caption         =   "Datos Relevantes Identificación"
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
      Height          =   2295
      Left            =   960
      TabIndex        =   8
      Top             =   720
      Width           =   4335
      Begin VB.TextBox Text10 
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "#.##0,00;(#.##0,00)"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   8202
            SubFormatType   =   0
         EndProperty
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
         Height          =   375
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   20
         Top             =   1680
         Width           =   1335
      End
      Begin VB.TextBox Text11 
         Height          =   375
         Left            =   1200
         TabIndex        =   19
         Top             =   480
         Width           =   1335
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
         Height          =   375
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   1080
         Width           =   2535
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sueldo"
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
         TabIndex        =   21
         Top             =   1680
         Width           =   645
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cédula"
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
         TabIndex        =   11
         Top             =   480
         Width           =   645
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
         TabIndex        =   10
         Top             =   1080
         Width           =   765
      End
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
      Left            =   3480
      TabIndex        =   7
      Top             =   6240
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H80000003&
      Caption         =   "Datos Relevantes Sueldo"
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
      Height          =   2775
      Left            =   1440
      TabIndex        =   0
      Top             =   3240
      Width           =   3375
      Begin VB.TextBox Text8 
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
         Left            =   1320
         Locked          =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   3
         Top             =   2040
         Width           =   1335
      End
      Begin VB.TextBox Text9 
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
         Height          =   375
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   1320
         Width           =   1335
      End
      Begin VB.TextBox Text14 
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
         Height          =   375
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Total Nº de Cuotas"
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
         Height          =   630
         Left            =   360
         TabIndex        =   6
         Top             =   1920
         Width           =   930
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Cuota Sem Bs."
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
         Height          =   510
         Left            =   240
         TabIndex        =   5
         Top             =   1200
         Width           =   960
      End
      Begin VB.Label Label17 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Cant. del Prestamo Bs."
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
         Height          =   510
         Left            =   120
         TabIndex        =   4
         Top             =   480
         Width           =   1215
      End
   End
   Begin VB.Label Label5 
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
      Left            =   3480
      TabIndex        =   25
      Top             =   240
      Width           =   75
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Nº de Prestamo:"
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
      Left            =   1920
      TabIndex        =   24
      Top             =   240
      Width           =   1395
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
      Left            =   5400
      TabIndex        =   23
      Top             =   120
      Width           =   585
   End
End
Attribute VB_Name = "Form50"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim F As Integer
Dim ini As Integer
Dim MAYOR As String
Private Sub agregar_Click()
If Text11.Text <> "" Then
 Y = 20000
 F = 0
 Data2.Recordset.MoveFirst
 For I = 0 To Y
 If Not Data2.Recordset.EOF Then
  If Data2.Recordset("ced") = Text11.Text Then
   If Data2.Recordset("cancelado") = False Then
    F = 1
    I = Y
    Else
     Data2.Recordset.MoveNext
    End If
   Else
    Data2.Recordset.MoveNext
   End If
   Else
   I = Y
   End If
  Next I
 If F = 0 Then
  Text9.Locked = False
  Text14.Locked = False
  
  Text6.Visible = False
  buscar.Visible = False
  AGREGAR.Visible = False
  SIGUIENTE.Visible = False
  ANTERIOR.Visible = False
  GUARDAR.Visible = True
  GUARDAR.Enabled = True
  cancelar.Visible = True
  
  SALIR.Visible = False
  
  
  Text9.Text = ""
  Text14.Text = ""
  Text8.Text = ""
  Text14.SetFocus
 Else
  j = MsgBox("Este Trabajador ya tiene un prestamo por pagar, ¿Desea Hacerle Otro Prestamo?", vbYesNo)
  If j = vbYes Then
   Text9.Locked = False
   Text14.Locked = False
   
   Text6.Visible = False
   buscar.Visible = False
   AGREGAR.Visible = False
   SIGUIENTE.Visible = False
   ANTERIOR.Visible = False
   GUARDAR.Visible = True
   GUARDAR.Enabled = True
   cancelar.Visible = True
   
   SALIR.Visible = False
  
  
   Text9.Text = ""
   Text14.Text = ""
   Text8.Text = ""
   Text14.SetFocus
  End If
 End If
Else
j = MsgBox("Primero debe ubicar al trabajador que solicita el prestamo con los botones Siguiente y Anterior", vbExclamation)
End If
End Sub

Private Sub ANTERIOR_Click()

If Not (Data1.Recordset.BOF) Then
 Text11.Locked = True
 Text2.Locked = True
 Text10.Locked = True
 Text8.Locked = True
 Text9.Text = ""
  Text14.Text = ""
  Text8.Text = ""
 Data1.Recordset.MovePrevious
 If Not (Data1.Recordset.BOF) Then
  SIGUIENTE.Enabled = True
  ANTERIOR.Enabled = True
  Text11.Text = Data1.Recordset("ced")
  Text2.Text = Data1.Recordset("nom")
  Text10.Text = Data1.Recordset("salario")
 Else
  Data1.Recordset.MoveNext
  SIGUIENTE.Enabled = True
  ANTERIOR.Enabled = False
 End If
Else
Data1.Recordset.MoveNext
SIGUIENTE.Enabled = True
ANTERIOR.Enabled = False
End If
End Sub

Private Sub buscar_Click()

 If Text6.Text <> "" Then
  Text6.Text = StrConv(Text6.Text, 1)
  X = "(ced='" + Text6.Text + "')"
  Data1.Recordset.FindFirst X
  If Not (Data1.Recordset.NoMatch) Then
  Text11.Text = Data1.Recordset("ced")
  Text2.Text = Data1.Recordset("nom")
  Text10.Text = Data1.Recordset("salario")
  Text11.Locked = True
 Text2.Locked = True
 Text10.Locked = True
 Text8.Locked = True
 Text9.Text = ""
  Text14.Text = ""
  Text8.Text = ""
 Else
  j = MsgBox("ESTE REGISTRO NO EXISTE")
 End If
Else
j = MsgBox("PRIMERO DEBE ESCRIBIR EL Nº C.I. DEL REGISTRO A BUSCAR,Ej.:V-99999999")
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

SALIR.Visible = True
buscar.Visible = True
 Text6.Visible = True
Text6.SetFocus
End If
End Sub
Private Sub Form_Activate()
Label1.Caption = Date
año = Mid(Label1.Caption, 7, 4)
mes = Mid(Label1.Caption, 4, 2) 'Mid extrae una catidad de caracteres de una expresión
If Text6.Enabled = True Then
 If Text6.Visible = True Then
  Text6.SetFocus
 End If
End If

Data2.Recordset.MoveLast
Label5.Caption = Data2.Recordset("codpres") + 1

End Sub

Private Sub GUARDAR_Click()


 If (Text11.Text <> "") And (Text14.Text <> "") And (Text8.Text <> "") Then
  X = "(ced='" + Text11.Text + "')"
  Data1.Recordset.FindFirst X
  If Not (Data1.Recordset.NoMatch) Then
   Data2.Recordset.AddNew
   Data2.Recordset("ced") = Text11.Text
   Data2.Recordset("codpres") = Label5.Caption
   Data2.Recordset("cant") = Text14.Text
   Data2.Recordset("cuotabs") = Text9.Text
   Data2.Recordset("nrocuota") = 0
   Data2.Recordset("fecha") = Label1.Caption
   Data2.Recordset("totalcuota") = Text8.Text
   Data2.Recordset.Update
   Data2.Refresh
   GUARDAR.Visible = False
   AGREGAR.Visible = True
   SIGUIENTE.Visible = True
   ANTERIOR.Visible = True
   cancelar.Visible = False
   Label5.Caption = Label5.Caption + 1

   SALIR.Visible = True
   buscar.Visible = True
   Text6.Visible = True
   Text6.SetFocus
  Else
   j = MsgBox("Este Nro de Cédula no existe", vbOKCancel, "MENSAJE")
  End If
 Else
  j = MsgBox("DATOS INCOMPLETOS", vbOKCancel, "MENSAJE")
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
 Text11.Locked = True
 Text2.Locked = True
 Text10.Locked = True
 Text8.Locked = True
 Text9.Text = ""
  Text14.Text = ""
  Text8.Text = ""
 Data1.Recordset.MoveNext
 If Not (Data1.Recordset.EOF) Then
  SIGUIENTE.Enabled = True
  ANTERIOR.Enabled = True
  Text11.Text = Data1.Recordset("ced")
  Text2.Text = Data1.Recordset("nom")
  Text10.Text = Data1.Recordset("salario")
 Else
  Data1.Recordset.MovePrevious
  SIGUIENTE.Enabled = False
  ANTERIOR.Enabled = True
 End If
Else
Data1.Recordset.MovePrevious
SIGUIENTE.Enabled = False
ANTERIOR.Enabled = True
End If
End Sub
Private Sub Text14_Change()
If Not IsNumeric(Text14.Text) Then
 If Text14.Text <> "" Then
  j = MsgBox("En este campo solo se no puede introducir letras ni caracteres especiales (*,/,-,+,',?), solo numeros", vbCritical, "Información")
  Text14.Text = ""
 End If
End If
End Sub

Private Sub Text14_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If Text14.Text <> "" Then
  Text9.SetFocus
 End If
End If

End Sub





Private Sub Text6_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
 If Text6.Text <> "" Then
  Text6.Text = StrConv(Text6.Text, 1)
  X = "(ced='" + Text6.Text + "')"
  Data1.Recordset.FindFirst X
  If Not (Data1.Recordset.NoMatch) Then
  Text11.Text = Data1.Recordset("ced")
  Text2.Text = Data1.Recordset("nom")
  Text10.Text = Data1.Recordset("salario")
  Text11.Locked = True
 Text2.Locked = True
 Text10.Locked = True
 Text8.Locked = True
 Else
  j = MsgBox("ESTE REGISTRO NO EXISTE")
 End If
Else
j = MsgBox("PRIMERO DEBE ESCRIBIR EL Nº C.I. DEL REGISTRO A BUSCAR,Ej.:V-99999999")
End If
Text6.Text = ""
End If

End Sub


Private Sub Text9_Change()
If Not IsNumeric(Text9.Text) Then
 If Text9.Text <> "" Then
  j = MsgBox("En este campo solo se no puede introducir letras ni caracteres especiales (*,/,-,+,',?), solo numeros", vbCritical, "Información")
  Text9.Text = ""
  Else
  Text8.Text = ""
 
 End If
Else
 If Text9.Text <> "" Then
  Text8.Text = CSng((Text14.Text) / (Text9.Text))
 End If
End If
End Sub
Private Sub Text9_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If Text9.Text <> "" Then
  Text8.Text = CSng((Text14.Text) / (Text9.Text))
  GUARDAR.SetFocus
 End If
End If

End Sub

