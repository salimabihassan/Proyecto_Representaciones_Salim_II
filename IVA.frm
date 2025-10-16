VERSION 5.00
Begin VB.Form Form32 
   BackColor       =   &H80000013&
   Caption         =   "Cambio del Valor del IVA"
   ClientHeight    =   3792
   ClientLeft      =   60
   ClientTop       =   456
   ClientWidth     =   4452
   LinkTopic       =   "Form32"
   Picture         =   "IVA.frx":0000
   ScaleHeight     =   3792
   ScaleWidth      =   4452
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command1 
      BackColor       =   &H8000000E&
      Caption         =   "Salir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.8
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   2280
      Picture         =   "IVA.frx":3724AA
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Salir al Menú Principal"
      Top             =   3000
      Width           =   1050
   End
   Begin VB.CommandButton GUARDAR 
      BackColor       =   &H8000000E&
      Caption         =   "Guardar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.8
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   1320
      Picture         =   "IVA.frx":372BAC
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Guardar los Cambio Realizados"
      Top             =   3000
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   1800
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   1440
      Width           =   855
   End
   Begin VB.CommandButton CAMBIAR 
      BackColor       =   &H8000000E&
      Caption         =   "Modificar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.8
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   960
      Picture         =   "IVA.frx":373680
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Cambiar el Valor del IVA"
      Top             =   3000
      Width           =   1335
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   -360
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "iva"
      Top             =   -120
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H80000013&
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   4095
      TabIndex        =   1
      Top             =   840
      Width           =   240
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "EL IVA ACTUAL TIENE UN % DE"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   120
      TabIndex        =   0
      Top             =   840
      Width           =   3825
   End
End
Attribute VB_Name = "Form32"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CAMBIAR_Click()
Text1.Locked = False
Text1.SetFocus
CAMBIAR.Visible = False
GUARDAR.Visible = True
End Sub

Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Form_Activate()
Label2.Caption = Data1.Recordset("IVA")
End Sub

Private Sub GUARDAR_Click()
If Text1.Text <> "" Then
Data1.Recordset.Edit
Data1.Recordset("IVA") = Text1.Text
Data1.Recordset.Update
Data1.Refresh
Label2.Caption = Data1.Recordset("IVA")
CAMBIAR.Visible = True
Text1.Text = ""
GUARDAR.Visible = False
End If
End Sub

Private Sub Text1_Change()
If Not IsNumeric(Text1.Text) Then
Text1.Text = ""
End If

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
If IsNumeric(Text1.Text) Then
If Text1.Text <> "" Then
If KeyAscii = 13 Then
GUARDAR.SetFocus
End If
End If
Else
Text1.Text = ""
End If
End Sub
