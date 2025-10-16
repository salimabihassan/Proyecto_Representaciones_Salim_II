VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Form47 
   Caption         =   "Anular Orden de Compras"
   ClientHeight    =   7110
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10500
   LinkTopic       =   "Form47"
   Picture         =   "Anular orden.frx":0000
   ScaleHeight     =   7110
   ScaleWidth      =   10500
   StartUpPosition =   1  'CenterOwner
   Begin VB.Data Data3 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   615
      Left            =   240
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "orden1"
      Top             =   120
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   495
      Left            =   -1080
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "orden"
      Top             =   -120
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   495
      Left            =   -960
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   0
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   2040
      TabIndex        =   2
      Top             =   960
      Width           =   1575
   End
   Begin VB.CommandButton guardar 
      BackColor       =   &H8000000E&
      Caption         =   "Anular"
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
      Left            =   360
      Picture         =   "Anular orden.frx":1FA442
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Imprimir la Consulta Realizada"
      Top             =   6000
      Width           =   1095
   End
   Begin VB.TextBox Text2 
      Height          =   495
      Left            =   1920
      TabIndex        =   0
      Text            =   "Text2"
      Top             =   0
      Visible         =   0   'False
      Width           =   1095
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Bindings        =   "Anular orden.frx":1FBEC8
      Height          =   4335
      Left            =   240
      TabIndex        =   3
      Top             =   1560
      Width           =   9975
      _ExtentX        =   17595
      _ExtentY        =   7646
      _Version        =   393216
      FixedCols       =   0
      BackColorBkg    =   -2147483645
      ScrollTrack     =   -1  'True
      SelectionMode   =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Nº de Orden"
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
      Left            =   840
      TabIndex        =   5
      Top             =   960
      Width           =   1125
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Presione Escape para Salir"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   420
      Left            =   3240
      TabIndex        =   4
      Top             =   6240
      Width           =   3690
   End
End
Attribute VB_Name = "Form47"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Form_Activate()

MSFlexGrid1.Cols = 5

MSFlexGrid1.TextMatrix(0, 0) = "Descripción"
MSFlexGrid1.TextMatrix(0, 1) = "Precio"
MSFlexGrid1.TextMatrix(0, 2) = "Cant. Pedida"
MSFlexGrid1.TextMatrix(0, 3) = "Cant. Entregada"
MSFlexGrid1.TextMatrix(0, 4) = "Diferencia"

MSFlexGrid1.ColWidth(0) = 4000
MSFlexGrid1.ColWidth(1) = 1100
MSFlexGrid1.ColWidth(2) = 1500
MSFlexGrid1.ColWidth(3) = 1600
MSFlexGrid1.ColWidth(4) = 1500
Text1.SetFocus

MSFlexGrid1.ColAlignment(0) = 4
MSFlexGrid1.ColAlignment(1) = 4
MSFlexGrid1.ColAlignment(3) = 4
MSFlexGrid1.ColAlignment(4) = 4


End Sub
Private Sub GUARDAR_Click()
X = "n_orden=" + Text1.Text + ""
  Data2.Recordset.FindFirst X
  If Not (Data2.Recordset.NoMatch) Then
  If Not Data2.Recordset("anulado") = True Then
  
j = MsgBox("¿Esta Seguro que desea Eliminar esta orden?", vbYesNo, "Aviso")
If j = vbYes Then
 If Text1.Text <> "" Then
  X = "n_orden=" + Text1.Text + ""
  Data2.Recordset.FindFirst X
  If Not (Data2.Recordset.NoMatch) Then
   Y = 20000
   Data2.Recordset.MoveFirst
   For I = 0 To Y
   If Not Data2.Recordset.EOF Then
    If Data2.Recordset("n_orden") = Text1.Text Then
     Data2.Recordset.Edit
     Data2.Recordset("anulado") = True
     Data2.Recordset.Update
     
     Data2.Recordset.MoveNext
    Else
     Data2.Recordset.MoveNext
    End If
   Else
    I = Y
    Data2.Refresh
   End If
   Next I
   
   X = "n_orden=" + Text1.Text + ""
   Data3.Recordset.FindFirst X
   If Not (Data3.Recordset.NoMatch) Then
    Data3.Recordset.Edit
    Data3.Recordset("nula") = True
    Data3.Recordset.Update
    Data3.Refresh
    End If
   j = MsgBox("La Orden fue Anulada con Éxito", vbExclamation)
  Else
   j = MsgBox("Este Nro de Orden no Existe", vbCritical)
  End If
  End If
End If
Else
j = MsgBox("Esta orden ya fue Anulada", vbExclamation)
End If
Else
j = MsgBox("Este nro de Orden No existe", vbCritical)
End If
End Sub




Private Sub guardar_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me

End If
End Sub

Private Sub MSFlexGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me

End If
End Sub
Private Sub Text1_Change()
If Not IsNumeric(Text1.Text) Then
Text1.Text = ""
End If

 If Text1.Text <> "" Then
 
   MSFlexGrid1.Cols = 5
   Data1.RecordSource = "SELECT producto.modprod, orden.precio, orden.cantped, orden.cantent, orden.diferencia, orden.rif, cliente.nomcli FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where(orden.n_orden) = " + Text1.Text
   Data1.Refresh
   
   MSFlexGrid1.TextMatrix(0, 0) = "Descripción"
   MSFlexGrid1.TextMatrix(0, 1) = "Precio"
   MSFlexGrid1.TextMatrix(0, 2) = "Cant. Pedida"
   MSFlexGrid1.TextMatrix(0, 3) = "Cant. Entregada"
   MSFlexGrid1.TextMatrix(0, 4) = "Diferencia"

   MSFlexGrid1.ColWidth(0) = 4000
   MSFlexGrid1.ColWidth(1) = 1100
   MSFlexGrid1.ColWidth(2) = 1500
   MSFlexGrid1.ColWidth(3) = 1600
   MSFlexGrid1.ColWidth(4) = 1500

 End If
End Sub



Private Sub Text1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me

End If
End Sub



