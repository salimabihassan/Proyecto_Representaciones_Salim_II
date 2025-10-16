VERSION 5.00
Begin VB.Form Form14 
   Caption         =   "Respaldar Base de Datos"
   ClientHeight    =   3084
   ClientLeft      =   5352
   ClientTop       =   3168
   ClientWidth     =   4116
   LinkTopic       =   "Form14"
   Picture         =   "Respaldo.frx":0000
   ScaleHeight     =   3084
   ScaleWidth      =   4116
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSalir 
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
      Left            =   2760
      Picture         =   "Respaldo.frx":3724AA
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Salir y Volver al Menú Principal"
      Top             =   2040
      Width           =   975
   End
   Begin VB.CommandButton CmdGuardar 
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
      Left            =   240
      Picture         =   "Respaldo.frx":372BAC
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Guardar la Base de Datos en la Unidad Escogida"
      Top             =   2040
      Width           =   975
   End
   Begin VB.OptionButton optdiscoE 
      BackColor       =   &H8000000E&
      Caption         =   "Disco Extraíble"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   2640
      Picture         =   "Respaldo.frx":373680
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Para guardar en Pen-Drive"
      Top             =   240
      Width           =   1215
   End
   Begin VB.OptionButton optdiscoC 
      BackColor       =   &H8000000E&
      Caption         =   "Disco D"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   1440
      Picture         =   "Respaldo.frx":376C32
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Para Guardar en el Disco Duro"
      Top             =   240
      Width           =   1215
   End
   Begin VB.OptionButton optdiskett 
      BackColor       =   &H8000000E&
      Caption         =   "Disco 3 1/2"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   240
      Picture         =   "Respaldo.frx":37A1E4
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Para Guardar en Disco 3 1/2"
      Top             =   240
      Width           =   1215
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Primero Oprima el Botón de la Unidad Donde se Va a Guardar El Respaldo"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   240
      TabIndex        =   5
      Top             =   1320
      Width           =   3615
   End
End
Attribute VB_Name = "Form14"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdGuardar_Click()
On Error GoTo manejar
    If optdiskett.Value = True Then
        FileCopy "C:\proyecto representaciones salim ii\facturacionconv.mdb", "A:\RESPALDO\facturacionconv.mdb"
        FileCopy "C:\proyecto representaciones salim ii\retencioncov.mdb", "A:\RESPALDO\retencioncov.mdb"
        FileCopy "C:\proyecto representaciones salim ii\nominacov.mdb", "d:\RESPALDO\nominacov.mdb"
        MsgBox "Respaldo exitoso", vbExclamation, "SISTEMA"
    End If
    If optdiscoE.Value = True Then
        FileCopy "C:\proyecto representaciones salim ii\facturacionconv.mdb", "j:\RESPALDO\facturacionconv.mdb"
        FileCopy "C:\proyecto representaciones salim ii\retencioncov.mdb", "j:\RESPALDO\retencioncov.mdb"
        FileCopy "C:\proyecto representaciones salim ii\nominacov.mdb", "d:\RESPALDO\nominacov.mdb"
        MsgBox "Respaldo exitoso", vbInformation, "SISTEMA"
   End If
    If optdiscoC.Value = True Then
        FileCopy "C:\proyecto representaciones salim ii\facturacionconv.mdb", "d:\RESPALDO\facturacionconv.mdb"
        FileCopy "C:\proyecto representaciones salim ii\retencioncov.mdb", "d:\RESPALDO\retencioncov.mdb"
        FileCopy "C:\proyecto representaciones salim ii\nominacov.mdb", "d:\RESPALDO\nominacov.mdb"
        MsgBox "Respaldo exitoso", vbInformation, "SISTEMA"
    End If
Exit Sub
manejar:
    Select Case Err.Number
        Case Is = 76
        MsgBox "No se encuentra la ruta ¡Asegurese de haber creado la carpeta RESPALDO!", vbExclamation, "SISTEMA"
        Case Is = 71
        MsgBox "No hay dispositivo en la unidad", vbExclamation, "SISTEMA"
        Case Else
        MsgBox Err.Description
    End Select
End Sub

Private Sub cmdSalir_Click()
Unload Me
End Sub

