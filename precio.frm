VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Form3 
   Caption         =   "Precios"
   ClientHeight    =   5295
   ClientLeft      =   3720
   ClientTop       =   4650
   ClientWidth     =   10485
   LinkTopic       =   "Form3"
   Picture         =   "precio.frx":0000
   ScaleHeight     =   5295
   ScaleWidth      =   10485
   StartUpPosition =   1  'CenterOwner
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   -1320
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   -480
      Width           =   1140
   End
   Begin VB.TextBox Text6 
      Height          =   375
      Left            =   -960
      TabIndex        =   1
      Text            =   "Text6"
      Top             =   -240
      Visible         =   0   'False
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
      Left            =   -1320
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   -360
      Visible         =   0   'False
      Width           =   1140
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Bindings        =   "precio.frx":3724AA
      Height          =   2895
      Left            =   120
      TabIndex        =   0
      Top             =   1800
      Width           =   5055
      _ExtentX        =   8916
      _ExtentY        =   5106
      _Version        =   393216
      FixedCols       =   0
      BackColorBkg    =   -2147483645
      SelectionMode   =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid2 
      Bindings        =   "precio.frx":3724BE
      Height          =   2895
      Left            =   5280
      TabIndex        =   2
      Top             =   1800
      Width           =   5055
      _ExtentX        =   8916
      _ExtentY        =   5106
      _Version        =   393216
      Cols            =   3
      FixedCols       =   0
      BackColorBkg    =   -2147483645
      SelectionMode   =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Presione Esc. para volver a la Pantalla anterior"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   375
      Left            =   2250
      TabIndex        =   6
      Top             =   4800
      Width           =   6105
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   " Productos que se le ha Vendido"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   855
      Left            =   6000
      TabIndex        =   5
      Top             =   1080
      Width           =   3075
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Modelos Existentes"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   390
      Left            =   1125
      TabIndex        =   4
      Top             =   1440
      Width           =   2595
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Agregar y Actualizar Precios"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   525
      Left            =   3045
      TabIndex        =   3
      Top             =   240
      Width           =   5325
   End
End
Attribute VB_Name = "Form3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Activate()
Data1.RecordSource = "SELECT producto.codprod, producto.modprod FROM producto where codprod<>0"
Data1.Refresh
MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Modelo"
MSFlexGrid1.ColWidth(1) = 3700
MSFlexGrid1.ColWidth(0) = 900
MSFlexGrid2.ColWidth(0) = 3700
MSFlexGrid2.ColWidth(1) = 1000

MSFlexGrid2.TextMatrix(0, 1) = "Precio"
MSFlexGrid2.TextMatrix(0, 0) = "Modelo"

Data2.RecordSource = "SELECT producto.modprod, precio.precio FROM producto INNER JOIN (cliente INNER JOIN precio ON cliente.rif = precio.rif) ON producto.codprod = precio.codprod WHERE precio.codprod<>0 and (precio.rif)='" & Form1.Text1.Text & "'"
Data2.Refresh

MSFlexGrid2.TextMatrix(0, 1) = "Precio"
MSFlexGrid2.TextMatrix(0, 0) = "Modelo"



End Sub



Private Sub Form_Load()
Data1.RecordSource = "SELECT producto.codprod, producto.modprod FROM producto where codprod<>0"
Data1.Refresh
MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Modelo"
MSFlexGrid1.ColWidth(1) = 3700
MSFlexGrid1.ColWidth(0) = 900
MSFlexGrid2.ColWidth(0) = 3700
MSFlexGrid2.ColWidth(1) = 1000

MSFlexGrid2.TextMatrix(0, 1) = "Precio"
MSFlexGrid2.TextMatrix(0, 0) = "Modelo"

Data2.RecordSource = "SELECT producto.modprod, precio.precio FROM producto INNER JOIN (cliente INNER JOIN precio ON cliente.rif = precio.rif) ON producto.codprod = precio.codprod WHERE precio.codprod<>0 and (precio.rif)='" & Form1.Text1.Text & "'"
Data2.Refresh

MSFlexGrid2.TextMatrix(0, 1) = "Precio"
MSFlexGrid2.TextMatrix(0, 0) = "Modelo"


End Sub

Private Sub MSFlexGrid1_DblClick()
MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Modelo"
MSFlexGrid1.ColWidth(1) = 3700
MSFlexGrid1.ColWidth(0) = 900
MSFlexGrid2.ColWidth(0) = 3700
MSFlexGrid2.ColWidth(1) = 1000

MSFlexGrid2.TextMatrix(0, 1) = "Precio"
MSFlexGrid2.TextMatrix(0, 0) = "Modelo"

If MSFlexGrid1.Text <> "" Then
Text6.Text = ""
Text6.Text = Val(MSFlexGrid1.Text)
If Text6.Text = "" Then
j = MsgBox("Debe Hacer Dobleclic sobre la Celda del Codigo del Producto")
Else
Form4.Show

MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Modelo"
MSFlexGrid1.ColWidth(1) = 3700
MSFlexGrid1.ColWidth(0) = 900
MSFlexGrid2.ColWidth(0) = 3700
MSFlexGrid2.ColWidth(1) = 1000

MSFlexGrid2.TextMatrix(0, 1) = "Precio"
MSFlexGrid2.TextMatrix(0, 0) = "Modelo"

End If



End If
End Sub


Private Sub MSFlexGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me
End If

If KeyAscii = 13 Then
MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Modelo"
MSFlexGrid1.ColWidth(1) = 3700
MSFlexGrid1.ColWidth(0) = 900
MSFlexGrid2.ColWidth(0) = 3700
MSFlexGrid2.ColWidth(1) = 1000

MSFlexGrid2.TextMatrix(0, 1) = "Precio"
MSFlexGrid2.TextMatrix(0, 0) = "Modelo"

If MSFlexGrid1.Text <> "" Then
  Text6.Text = ""
  Text6.Text = Val(MSFlexGrid1.Text)
   If Text6.Text = "" Then
    j = MsgBox("Debe Hacer Dobleclic sobre la Celda del Codigo del Producto")
   Else
    Form4.Show
    MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Modelo"
MSFlexGrid1.ColWidth(1) = 3700
MSFlexGrid1.ColWidth(0) = 900
MSFlexGrid2.ColWidth(0) = 3700
MSFlexGrid2.ColWidth(1) = 1000

MSFlexGrid2.TextMatrix(0, 1) = "Precio"
MSFlexGrid2.TextMatrix(0, 0) = "Modelo"

   End If
 End If
 End If
End Sub



Private Sub MSFlexGrid2_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me
End If
End Sub
