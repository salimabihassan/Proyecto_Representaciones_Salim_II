VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Form19 
   Caption         =   "Anular Factura"
   ClientHeight    =   6768
   ClientLeft      =   3096
   ClientTop       =   2532
   ClientWidth     =   10464
   LinkTopic       =   "Form19"
   Picture         =   "anular factura.frx":0000
   ScaleHeight     =   6768
   ScaleWidth      =   10464
   StartUpPosition =   1  'CenterOwner
   Begin VB.Data Data4 
      Caption         =   "Data4"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   2160
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "orden"
      Top             =   240
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox Text4 
      Height          =   375
      Left            =   7320
      TabIndex        =   7
      Text            =   "Text4"
      Top             =   720
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox Text3 
      Height          =   375
      Left            =   7320
      TabIndex        =   6
      Text            =   "Text3"
      Top             =   240
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Left            =   5640
      TabIndex        =   5
      Text            =   "Text2"
      Top             =   120
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Data Data3 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   3240
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "venta"
      Top             =   120
      Visible         =   0   'False
      Width           =   2175
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   960
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "detallesventa"
      Top             =   0
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.CommandButton anular 
      BackColor       =   &H8000000E&
      Caption         =   "Anular Factura"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.8
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   480
      Picture         =   "anular factura.frx":1FA442
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Anular la Factura"
      Top             =   5760
      Width           =   1095
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   2160
      TabIndex        =   0
      Top             =   720
      Width           =   1575
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   600
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   120
      Visible         =   0   'False
      Width           =   1455
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Bindings        =   "anular factura.frx":1FACA6
      Height          =   4335
      Left            =   240
      TabIndex        =   1
      Top             =   1320
      Width           =   9975
      _ExtentX        =   17590
      _ExtentY        =   7641
      _Version        =   393216
      FixedCols       =   0
      BackColorBkg    =   -2147483645
      ScrollTrack     =   -1  'True
      SelectionMode   =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Presione Escape para Salir"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.6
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
      Top             =   6120
      Width           =   3690
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Nº de Control de la Factura"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   720
      TabIndex        =   2
      Top             =   600
      Width           =   1335
   End
End
Attribute VB_Name = "Form19"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim cantped As Integer
Dim cantent As Integer
Dim Y As Integer
Dim I As Integer
Dim Z As Integer
Dim R As Integer
Dim orden As Integer
Private Sub anular_Click()
If Text1.Text <> "" Then
 X = "codventa=" + Text1.Text + ""
 Data2.Recordset.FindFirst X
 If Not (Data2.Recordset.NoMatch) Then
  If Data2.Recordset("anulada") = False Then
   j = MsgBox("¿Esta seguro que desea anular esta factura?, Nº de Control " + Text1.Text, vbYesNo, "Información")
   If j = vbYes Then
    orden1 = 0
    orden1 = Data2.Recordset("orden")
    Data2.Recordset.Edit
    Data2.Recordset("anulada") = True
    Data2.Recordset.Update
    Data2.Refresh
    
    
    If orden1 <> 0 Then
     Text2.Text = orden1
     Y = 20000
     Data3.Recordset.MoveFirst
     For I = 0 To Y
      If Data3.Recordset("codventa") = Text1.Text Then
       Text3.Text = Data3.Recordset("codprod")
       Text4.Text = Data3.Recordset("cant")
       
       Z = 20000
    
       Data4.Recordset.MoveFirst
       For R = 1 To Z
        If Data4.Recordset("n_orden") = Text2.Text Then
         If Data4.Recordset("codprod") = Text3.Text Then
          cantent = Data4.Recordset("cantent")
          cantped = Data4.Recordset("cantped")
          cantent = Val(cantent - Text4.Text)
          Data4.Recordset.Edit
          Data4.Recordset("cantent") = cantent
          Data4.Recordset("diferencia") = cantped - cantent
          Data4.Recordset("entregado") = False
          Data4.Recordset.Update
          Data4.Refresh
          R = Z
          Data3.Recordset.MoveNext
         Else
          R = R + 1
          Data4.Recordset.MoveNext
         End If
        Else
         R = R + 1
         Data4.Recordset.MoveNext
        End If
        If Data4.Recordset.EOF Then
         R = Z
        End If
       Next R
      Else
       I = I + 1
       Data3.Recordset.MoveNext
      End If
      If Data3.Recordset.EOF Then
       I = Y
      End If
     Next I
    End If
    
    anular.Enabled = False
    j = MsgBox("Factura Anulada con Exito", vbOKOnly, "Información")
    j = MsgBox("¿Desea Anular Otra Factura?", vbYesNo, "Información")
    If j = vbYes Then
     Text1.Text = ""
     Text1.SetFocus
    Else
     Unload Me
    End If
   Else
    Text1.SetFocus
   End If
  Else
   j = MsgBox("Este Nº de Factura ya se anuló")
   anular.Enabled = False
  End If
 End If
End If
End Sub

Private Sub anular_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me
End If
End Sub

Private Sub Form_Activate()



MSFlexGrid1.Cols = 6
MSFlexGrid1.TextMatrix(0, 0) = "Nº Factura"
MSFlexGrid1.TextMatrix(0, 1) = "Razón Social"
MSFlexGrid1.TextMatrix(0, 2) = "Descripción"
MSFlexGrid1.TextMatrix(0, 3) = "Cantidad"
MSFlexGrid1.TextMatrix(0, 4) = "Total"
MSFlexGrid1.TextMatrix(0, 5) = "Nº de Orden"

MSFlexGrid1.ColWidth(0) = 1100
MSFlexGrid1.ColWidth(1) = 3000
MSFlexGrid1.ColWidth(2) = 3500
MSFlexGrid1.ColWidth(3) = 950
MSFlexGrid1.ColWidth(4) = 1000
MSFlexGrid1.ColWidth(5) = 1300

MSFlexGrid1.ColAlignment(0) = 4
MSFlexGrid1.ColAlignment(1) = 4
MSFlexGrid1.ColAlignment(3) = 4
MSFlexGrid1.ColAlignment(5) = 4
MSFlexGrid1.ColAlignment(4) = 4



Text1.SetFocus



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
Data1.RecordSource = "SELECT detallesventa.codventa,cliente.nomcli, venta.modprod, venta.cant, detallesventa.total, detallesventa.orden FROM iva, producto INNER JOIN ((cliente INNER JOIN detallesventa ON cliente.rif=detallesventa.rif) INNER JOIN venta ON (cliente.rif=venta.rif) AND (detallesventa.codventa=venta.codventa)) ON producto.codprod=venta.codprod Where (venta.precio) <> 0 and venta.codventa = " + Text1.Text
Data1.Refresh

If Text1.Text <> "" Then
anular.Enabled = True
Else
anular.Enabled = False
End If

MSFlexGrid1.ColAlignment(0) = 4
MSFlexGrid1.ColAlignment(1) = 4
MSFlexGrid1.ColAlignment(3) = 4
MSFlexGrid1.ColAlignment(5) = 4
MSFlexGrid1.ColAlignment(4) = 4


MSFlexGrid1.Cols = 6
MSFlexGrid1.TextMatrix(0, 0) = "Nº Factura"
MSFlexGrid1.TextMatrix(0, 1) = "Razón Social"
MSFlexGrid1.TextMatrix(0, 2) = "Descripción"
MSFlexGrid1.TextMatrix(0, 3) = "Cantidad"
MSFlexGrid1.TextMatrix(0, 4) = "Total"
MSFlexGrid1.TextMatrix(0, 5) = "Nº de Orden"

MSFlexGrid1.ColWidth(0) = 1100
MSFlexGrid1.ColWidth(1) = 4000
MSFlexGrid1.ColWidth(2) = 3500
MSFlexGrid1.ColWidth(3) = 950
MSFlexGrid1.ColWidth(4) = 1000
MSFlexGrid1.ColWidth(5) = 1300
Else

End If
End Sub



Private Sub Text1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me

End If
If KeyAscii = 13 Then
anular.SetFocus

End If
End Sub


