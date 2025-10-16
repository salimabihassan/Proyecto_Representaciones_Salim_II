VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Form24 
   Caption         =   "Introducir Nueva Orden de Compras"
   ClientHeight    =   7740
   ClientLeft      =   3255
   ClientTop       =   3915
   ClientWidth     =   11205
   LinkTopic       =   "Form24"
   Picture         =   "Orden de compras.frx":0000
   ScaleHeight     =   7740
   ScaleWidth      =   11205
   StartUpPosition =   1  'CenterOwner
   Begin VB.Data Data4 
      Caption         =   "Data4"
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
      RecordSource    =   "orden1"
      Top             =   120
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Data Data6 
      Caption         =   "Data6"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   1560
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "precio"
      Top             =   120
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox Text3 
      Height          =   495
      Left            =   720
      TabIndex        =   30
      Text            =   "1"
      Top             =   0
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Data Data3 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   3000
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "orden"
      Top             =   360
      Visible         =   0   'False
      Width           =   1815
   End
   Begin MSMask.MaskEdBox MaskEdBox1 
      Height          =   375
      Left            =   3000
      TabIndex        =   29
      Top             =   1200
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   661
      _Version        =   393216
      MaxLength       =   10
      Mask            =   "99/99/9999"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton buscar 
      BackColor       =   &H8000000E&
      Caption         =   "Cambiar Razón Social"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   8520
      Style           =   1  'Graphical
      TabIndex        =   28
      ToolTipText     =   "Seguir Agregando Productos a la Factura"
      Top             =   2160
      Visible         =   0   'False
      Width           =   2175
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H80000003&
      Caption         =   "Datos de la Empresa"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Left            =   4800
      TabIndex        =   23
      Top             =   720
      Width           =   6015
      Begin VB.TextBox Text2 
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
         Left            =   480
         Locked          =   -1  'True
         TabIndex        =   25
         Top             =   480
         Width           =   1455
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
         Height          =   735
         Left            =   3360
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   24
         Top             =   360
         Width           =   2415
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rif."
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000007&
         Height          =   270
         Left            =   120
         TabIndex        =   27
         Top             =   600
         Width           =   300
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Razón Social"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000007&
         Height          =   270
         Left            =   2160
         TabIndex        =   26
         Top             =   600
         Width           =   1140
      End
   End
   Begin VB.CommandButton agregar 
      BackColor       =   &H8000000E&
      Caption         =   "Insertar otros Productos"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   3840
      Picture         =   "Orden de compras.frx":1FA442
      Style           =   1  'Graphical
      TabIndex        =   19
      ToolTipText     =   "Seguir Agregando Productos a la Factura"
      Top             =   6720
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.CommandButton salir 
      BackColor       =   &H8000000E&
      Caption         =   "Salir"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   6240
      Picture         =   "Orden de compras.frx":1FAE08
      Style           =   1  'Graphical
      TabIndex        =   18
      ToolTipText     =   "Salir al Menú Principal"
      Top             =   6720
      Width           =   855
   End
   Begin VB.CommandButton guardar 
      BackColor       =   &H8000000E&
      Caption         =   "Guardar"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   2880
      Picture         =   "Orden de compras.frx":1FB50A
      Style           =   1  'Graphical
      TabIndex        =   17
      ToolTipText     =   "Imprimir la Consulta Realizada"
      Top             =   6720
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   3000
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "producto"
      Top             =   0
      Visible         =   0   'False
      Width           =   1740
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   4560
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "cliente"
      Top             =   0
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox Text7 
      Height          =   375
      Left            =   960
      TabIndex        =   16
      Text            =   "Text7"
      Top             =   120
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Timer Timer1 
      Interval        =   100
      Left            =   2280
      Top             =   240
   End
   Begin VB.TextBox Text12 
      Height          =   375
      Left            =   1200
      TabIndex        =   15
      Text            =   "Text12"
      Top             =   120
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox Text11 
      Height          =   375
      Left            =   600
      TabIndex        =   14
      Text            =   "Text11"
      Top             =   120
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox Text18 
      Height          =   375
      Left            =   600
      TabIndex        =   13
      Text            =   "Text18"
      Top             =   120
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox Text19 
      Height          =   375
      Left            =   720
      TabIndex        =   12
      Text            =   "Text19"
      Top             =   120
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox Text17 
      Height          =   375
      Left            =   720
      TabIndex        =   11
      Text            =   "Text17"
      Top             =   120
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox Text5 
      Height          =   285
      Left            =   840
      TabIndex        =   10
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox Text13 
      Height          =   285
      Left            =   720
      TabIndex        =   9
      Text            =   "Text13"
      Top             =   240
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox Text10 
      Height          =   285
      Left            =   840
      TabIndex        =   8
      Text            =   "Text10"
      Top             =   120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox Text15 
      Height          =   375
      Left            =   600
      TabIndex        =   7
      Text            =   "Text15"
      Top             =   120
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox Text16 
      Height          =   285
      Left            =   720
      TabIndex        =   6
      Text            =   "Text16"
      Top             =   120
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox Text14 
      Height          =   285
      Left            =   480
      TabIndex        =   5
      Text            =   "Text14"
      Top             =   120
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H80000003&
      Caption         =   "Orden de Compra"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   360
      TabIndex        =   1
      Top             =   720
      Width           =   4095
      Begin VB.TextBox Text21 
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
         Left            =   720
         TabIndex        =   2
         Top             =   480
         Width           =   1095
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000007&
         Height          =   270
         Left            =   2040
         TabIndex        =   4
         Top             =   600
         Width           =   510
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nro."
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000007&
         Height          =   270
         Left            =   120
         TabIndex        =   3
         Top             =   600
         Width           =   405
      End
   End
   Begin VB.TextBox Text23 
      Height          =   375
      Left            =   720
      TabIndex        =   0
      Text            =   "0"
      Top             =   120
      Visible         =   0   'False
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Height          =   3855
      Left            =   240
      TabIndex        =   20
      Top             =   2640
      Visible         =   0   'False
      Width           =   10695
      _ExtentX        =   18865
      _ExtentY        =   6800
      _Version        =   393216
      Cols            =   5
      FixedCols       =   0
      RowHeightMin    =   100
      BackColor       =   -2147483628
      BackColorBkg    =   -2147483645
      GridColor       =   0
      WordWrap        =   -1  'True
      GridLinesFixed  =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label7"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   9000
      TabIndex        =   22
      Top             =   240
      Width           =   615
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   7440
      TabIndex        =   21
      Top             =   240
      Width           =   615
   End
End
Attribute VB_Name = "Form24"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim b As Integer
Dim c As Integer

Private Sub agregar_Click()
Form25.Show
Form25.MSFlexGrid1.SetFocus
End Sub

Private Sub buscar_Click()
Form15.Show
Form15.Text1.Text = 3
End Sub



Private Sub Form_Activate()
If Text3.Text = 1 Then
 Text21.SetFocus
End If
If Text3.Text = 2 Then
 Form25.Show
 Form25.MSFlexGrid1.SetFocus
 guardar.Visible = True
 AGREGAR.Visible = True
End If
Label1.Caption = Date
End Sub




Private Sub Form_Load()

MSFlexGrid1.ColWidth(0) = 1200
MSFlexGrid1.ColWidth(1) = 3000
MSFlexGrid1.ColWidth(2) = 1500
MSFlexGrid1.ColWidth(3) = 1700


Form24.MSFlexGrid1.Rows = F + 6
A = Val(Form24.Text7.Text) + 1
b = Val(Form24.Text7.Text) + 2
c = Val(Form24.Text7.Text) + 3

MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Descripción"
MSFlexGrid1.TextMatrix(0, 2) = "Precio Unit."
MSFlexGrid1.TextMatrix(0, 3) = "Cantidad"
MSFlexGrid1.TextMatrix(0, 4) = "Costo Total"
MSFlexGrid1.TextMatrix(A, 2) = "Total Cant."
MSFlexGrid1.TextMatrix(c, 3) = "Monto Total Bs."

End Sub



Private Sub GUARDAR_Click()

j = MsgBox("¿Desea Guardar la Orden de Compra Introducida?", vbYesNo)
If j = vbYes Then
 If (Form24.MSFlexGrid1.TextMatrix(1, 0)) <> "" Then
  t = Val(Text7.Text)
  A = Val(Text18.Text) + 1
     
  For F = 1 To t
  If F <= t Then
   Data3.Recordset.AddNew
   Data3.Recordset("codprod") = Val(Form24.MSFlexGrid1.TextMatrix(F, 0))
   Data3.Recordset("rif") = (Text2.Text)
   Data3.Recordset("n_orden") = Text21.Text
  
   Data3.Recordset("cantped") = Val(MSFlexGrid1.TextMatrix(F, 3))
   Data3.Recordset("diferencia") = Val(MSFlexGrid1.TextMatrix(F, 3))
   Data3.Recordset("precio") = MSFlexGrid1.TextMatrix(F, 2)
   Data3.Recordset("fecha_orden") = MaskEdBox1.Text
   Data3.Recordset.Update
   Data3.Refresh
   Data4.Recordset.AddNew
   Data4.Recordset("n_orden") = Text21.Text
   Data4.Recordset.Update
   Data4.Refresh
   
   guardar.Enabled = False
  End If
  
  Data6.Recordset.MoveFirst
  Y = 20000
  For j = 1 To Y
  If Data6.Recordset("codprod") = Val(Form24.MSFlexGrid1.TextMatrix(F, 0)) Then
   If Data6.Recordset("rif") = Text2.Text Then
    Data6.Recordset.Edit
    Data6.Recordset("precio") = MSFlexGrid1.TextMatrix(F, 2)
    Data6.Recordset.Update
    Data6.Refresh
    j = Y
   Else
    j = j + 1
    Data6.Recordset.MoveNext
   End If
  Else
   j = j + 1
   Data6.Recordset.MoveNext
  End If
  Next j
  Next F
  AGREGAR.Enabled = False
  Text12.Text = 1
  subt = 0
  subtotal = 0
  tot = 0
  cantot = 0
 End If
End If
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If MaskEdBox1.Text <> "" Then
  buscar.Visible = True
  buscar.SetFocus
  If Text3.Text < 2 Then
  j = MsgBox("Ahora debe seleccionar la empresa emisora de la orden de compras a introducir, Presione Entre para continuar")
  
  Form15.Show
  Form15.Text1.Text = 3
  Text3.Text = 2
  End If
 End If
End If
End Sub

Private Sub SALIR_Click()
j = MsgBox("           ¿Desea Salir?", vbYesNo)
If j = vbYes Then
Unload Me
End If
End Sub

Private Sub Text21_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If Text21.Text <> "" Then
  If Not (Data3.Recordset.EOF) Then
   X = "n_orden=" + Text21.Text + ""
   Data3.Recordset.FindFirst X
   If Not (Data3.Recordset.NoMatch) Then
    j = MsgBox("Este Nº de Orden ya existe")
   Else
    MaskEdBox1.SetFocus
   End If
  Else
   MaskEdBox1.SetFocus
  End If
 Else
  j = MsgBox("Primero debe introducir el nº de Orden")
 End If
End If
End Sub


Private Sub Timer1_Timer()
Label7.Caption = Time
End Sub


