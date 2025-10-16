VERSION 5.00
Begin VB.Form Form58 
   Caption         =   "Horas Laborables al Dia"
   ClientHeight    =   4128
   ClientLeft      =   108
   ClientTop       =   432
   ClientWidth     =   4476
   LinkTopic       =   "Form58"
   Picture         =   "Horas Trabajo.frx":0000
   ScaleHeight     =   4128
   ScaleWidth      =   4476
   StartUpPosition =   1  'CenterOwner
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
      Left            =   2400
      Picture         =   "Horas Trabajo.frx":3724AA
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Salir y Volver a la Menú Principal"
      Top             =   3000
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
      Left            =   1440
      Picture         =   "Horas Trabajo.frx":372BAC
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Guardar el Regstro"
      Top             =   3000
      Visible         =   0   'False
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
      Left            =   2400
      Picture         =   "Horas Trabajo.frx":373680
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Cancelar la Operación en Proceso"
      Top             =   3000
      Visible         =   0   'False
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
      Left            =   1440
      Picture         =   "Horas Trabajo.frx":373EE4
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Modificar Datos del Registro"
      Top             =   3000
      Width           =   975
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\nominacov.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   -480
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "horastrabdia"
      Top             =   0
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H80000003&
      Caption         =   "Horas de Trabajo Al Dia"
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
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   3735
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
         Left            =   2160
         Locked          =   -1  'True
         TabIndex        =   3
         Top             =   1080
         Width           =   735
      End
      Begin VB.TextBox Text11 
         Height          =   375
         Left            =   2160
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   480
         Width           =   735
      End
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
         Left            =   2160
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   1680
         Width           =   735
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Horas en la Tarde"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   270
         Left            =   240
         TabIndex        =   6
         Top             =   1080
         Width           =   1620
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Horas en la Mañana"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   270
         Left            =   240
         TabIndex        =   5
         Top             =   480
         Width           =   1830
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Horas Al Dias"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   270
         Left            =   240
         TabIndex        =   4
         Top             =   1680
         Width           =   1800
      End
   End
End
Attribute VB_Name = "Form58"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cancelar_Click()
Text10.Text = Data1.Recordset("horastrabdia")
Text11.Text = Data1.Recordset("horasman")
Text2.Text = Data1.Recordset("horastar")
Text11.Locked = True
Text2.Locked = True

modificar.Visible = True
GUARDAR.Visible = False
cancelar.Visible = False
SALIR.Visible = True
modificar.SetFocus
End Sub

Private Sub Form_Activate()
Text10.Text = Data1.Recordset("horastrabdia")
Text11.Text = Data1.Recordset("horasman")
Text2.Text = Data1.Recordset("horastar")
End Sub

Private Sub GUARDAR_Click()
Text10.Text = CSng(CSng(Text11.Text) + CSng(Text2.Text))
Data1.Recordset.Edit
Data1.Recordset("horastrabdia") = CSng(Text10.Text)
Data1.Recordset("horasman") = CSng(Text11.Text)
Data1.Recordset("horastar") = CSng(Text2.Text)
Data1.Recordset.Update
Data1.Refresh
Text11.Locked = True
Text2.Locked = True

modificar.Visible = True
GUARDAR.Visible = False
cancelar.Visible = False
SALIR.Visible = True
modificar.SetFocus
j = MsgBox("Los Datos se Guardaron con Éxito")
End Sub

Private Sub modificar_Click()
Text11.Locked = False
Text2.Locked = False
Text11.SetFocus
modificar.Visible = False
GUARDAR.Visible = True
cancelar.Visible = True
SALIR.Visible = False

End Sub

Private Sub SALIR_Click()
Unload Me
End Sub

Private Sub Text11_Change()
If Not IsNumeric(Text11.Text) Then
 If Text11.Text <> "" Then
  j = MsgBox("En este campo solo se no puede introducir letras ni caracteres especiales (*,/,-,+,',?), solo numeros", vbCritical, "Información")
  Text11.Text = 0
 End If
Else
 If Text2 = "" Then
 Text2 = 0
 End If
 If Text11 = "" Then
 Text11 = 0
 End If
 Text10.Text = CSng(CSng(Text11.Text) + CSng(Text2.Text))
End If

End Sub

Private Sub Text11_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If Text11.Text <> "" Then
  Text2.SetFocus
 Else
  Text11.Text = 0
 End If
End If
End Sub
Private Sub Text2_Change()
If Not IsNumeric(Text2.Text) Then
 j = MsgBox("En este campo solo se no puede introducir letras ni caracteres especiales (*,/,-,+,',?), solo numeros", vbCritical, "Información")
 Text2.Text = 0
Else
 Text10.Text = CSng(CSng(Text11.Text) + CSng(Text2.Text))
End If

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If Text11.Text <> 0 Then
  GUARDAR.SetFocus
 End If
End If
End Sub



