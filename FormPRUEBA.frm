VERSION 5.00
Begin VB.Form Form27 
   Caption         =   "Form27"
   ClientHeight    =   4665
   ClientLeft      =   6465
   ClientTop       =   5745
   ClientWidth     =   3195
   LinkTopic       =   "Form27"
   ScaleHeight     =   4665
   ScaleWidth      =   3195
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   1095
      Left            =   720
      TabIndex        =   2
      Top             =   1920
      Width           =   1815
   End
   Begin VB.Data venta 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   495
      Left            =   0
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "venta"
      Top             =   0
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.Data orden 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   495
      Left            =   240
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "orden"
      Top             =   0
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox Text1 
      Height          =   495
      Left            =   120
      TabIndex        =   1
      Text            =   "0"
      Top             =   0
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.Data detalles 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   495
      Left            =   360
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "detallesventa"
      Top             =   0
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox Text2 
      Height          =   615
      Left            =   840
      TabIndex        =   0
      Top             =   840
      Width           =   1575
   End
End
Attribute VB_Name = "Form27"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()

t = 20000
x = 20000
Y = 20000
orden.Recordset.MoveFirst
venta.Recordset.MoveFirst
detalles.Recordset.MoveFirst

For f = 1 To t
 If Not orden.Recordset.EOF Then
  If orden.Recordset("n_orden") = Val(Text2.Text) Then
   orden.Recordset.Edit
   orden.Recordset("diferencia") = orden.Recordset("cantped")
   orden.Recordset.Update
   detalles.Recordset.MoveFirst
   Text1.Text = 0
   dif = 0
   i = 1
   For i = 1 To x
    If Not detalles.Recordset.EOF Then
    
     If detalles.Recordset("orden") = Val(Text2.Text) And detalles.Recordset("ANULADA") = False Then
      venta.Recordset.MoveFirst
      j = 1
      For j = 1 To Y
       If Not venta.Recordset.EOF Then
        If venta.Recordset("codventa") = detalles.Recordset("codventa") Then
         If venta.Recordset("codprod") = orden.Recordset("codprod") Then
          Text1.Text = orden.Recordset("cantent") + venta.Recordset("cant")
          dif = orden.Recordset("cantped") - Val(Text1.Text)
          orden.Recordset.Edit
          orden.Recordset("cantent") = Val(Text1.Text)
          orden.Recordset("diferencia") = Val(dif)
          If orden.Recordset("cantped") <= Val(Text1.Text) Then
           orden.Recordset("entregado") = True
          End If
          orden.Recordset.Update
          'orden.Refresh
          venta.Recordset.MoveNext
         Else
          venta.Recordset.MoveNext
         End If
        Else
         venta.Recordset.MoveNext
        End If
       Else
        j = 20000
        detalles.Recordset.MoveNext
       End If
      Next j
     Else
      detalles.Recordset.MoveNext
     End If
    Else
     i = 20000
     orden.Recordset.MoveNext
    End If
   Next i
  Else
   orden.Recordset.MoveNext
  End If
 Else
  f = 20000
  
 End If
Next f
orden.Refresh
End Sub





Private Sub Form_Load()
j = MsgBox("Sí no es el administrador de sistema, no utilice este formulario", vbOKOnly)

End Sub
