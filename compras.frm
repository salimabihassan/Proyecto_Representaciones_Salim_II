VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Form11 
   BackColor       =   &H80000013&
   Caption         =   "Compras a Proveedores"
   ClientHeight    =   8190
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7815
   LinkTopic       =   "Form11"
   MaxButton       =   0   'False
   ScaleHeight     =   8190
   ScaleWidth      =   7815
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text20 
      Height          =   285
      Left            =   0
      TabIndex        =   29
      Text            =   "Text20"
      Top             =   240
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Data Data4 
      Caption         =   "Data4"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Movilcentro\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   0
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "iva"
      Top             =   0
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Data Data5 
      Caption         =   "Data5"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Movilcentro\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   0
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox Text19 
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
      Left            =   5280
      Locked          =   -1  'True
      TabIndex        =   26
      Top             =   1560
      Visible         =   0   'False
      Width           =   2175
   End
   Begin VB.TextBox Text18 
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
      Left            =   1080
      Locked          =   -1  'True
      TabIndex        =   25
      Top             =   1560
      Visible         =   0   'False
      Width           =   3495
   End
   Begin VB.TextBox Text13 
      Height          =   372
      Left            =   -240
      TabIndex        =   18
      Text            =   "Text13"
      Top             =   0
      Visible         =   0   'False
      Width           =   852
   End
   Begin VB.TextBox Text16 
      Height          =   492
      Left            =   -240
      TabIndex        =   17
      Top             =   0
      Visible         =   0   'False
      Width           =   1092
   End
   Begin VB.TextBox Text15 
      Height          =   372
      Left            =   -240
      TabIndex        =   16
      Top             =   120
      Visible         =   0   'False
      Width           =   1092
   End
   Begin VB.TextBox Text14 
      Height          =   372
      Left            =   -120
      TabIndex        =   15
      Top             =   0
      Visible         =   0   'False
      Width           =   1092
   End
   Begin VB.TextBox Text12 
      Height          =   288
      Left            =   -360
      TabIndex        =   14
      Text            =   "Text12"
      Top             =   120
      Visible         =   0   'False
      Width           =   972
   End
   Begin VB.TextBox Text11 
      Height          =   372
      Left            =   0
      TabIndex        =   13
      Text            =   "Text11"
      Top             =   120
      Visible         =   0   'False
      Width           =   612
   End
   Begin VB.TextBox Text10 
      Height          =   288
      Left            =   0
      TabIndex        =   12
      Text            =   "Text10"
      Top             =   120
      Visible         =   0   'False
      Width           =   852
   End
   Begin VB.TextBox Text9 
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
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
      Left            =   6720
      Locked          =   -1  'True
      TabIndex        =   11
      Text            =   " "
      Top             =   120
      Width           =   735
   End
   Begin VB.Data Data3 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Movilcentro\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   -360
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "compra"
      Top             =   0
      Visible         =   0   'False
      Width           =   1092
   End
   Begin VB.CommandButton guardar 
      BackColor       =   &H8000000E&
      Caption         =   "Imprimir"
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
      Left            =   1440
      Picture         =   "compras.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Imprimir la Consulta Realizada"
      Top             =   7200
      Width           =   975
   End
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   0
      Top             =   -120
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
      Left            =   4800
      Picture         =   "compras.frx":1692
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Salir al Menú Principal"
      Top             =   7200
      Width           =   855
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
      Left            =   2400
      Picture         =   "compras.frx":1D94
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Seguir Agregando Productos a la Orden"
      Top             =   7200
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.CommandButton atras 
      BackColor       =   &H8000000E&
      Caption         =   "Atrás"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   240
      Picture         =   "compras.frx":275A
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Volver a Empresar el Proceso, Es Decir, Hacer Orden a Otro Proveedor"
      Top             =   2280
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Movilcentro\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   -240
      OLEDropMode     =   1  'Manual
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "proveedor"
      Top             =   0
      Visible         =   0   'False
      Width           =   912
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
      Height          =   390
      Left            =   1080
      TabIndex        =   6
      Top             =   600
      Width           =   1335
   End
   Begin VB.TextBox Text7 
      Height          =   288
      Left            =   0
      TabIndex        =   5
      Text            =   "Text7"
      Top             =   0
      Visible         =   0   'False
      Width           =   852
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Movilcentro\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   -120
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "producto"
      Top             =   0
      Visible         =   0   'False
      Width           =   912
   End
   Begin VB.TextBox Text4 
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
      Left            =   5760
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   1080
      Visible         =   0   'False
      Width           =   1695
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
      Height          =   390
      Left            =   1080
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   1080
      Visible         =   0   'False
      Width           =   3375
   End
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
      Left            =   3720
      Locked          =   -1  'True
      TabIndex        =   2
      Top             =   600
      Visible         =   0   'False
      Width           =   3735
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
      Height          =   390
      Left            =   1080
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   600
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox Text17 
      Height          =   375
      Left            =   -240
      TabIndex        =   0
      Text            =   "Text17"
      Top             =   0
      Visible         =   0   'False
      Width           =   1335
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Height          =   3975
      Left            =   120
      TabIndex        =   19
      Top             =   3120
      Visible         =   0   'False
      Width           =   7575
      _ExtentX        =   13361
      _ExtentY        =   7011
      _Version        =   393216
      Rows            =   6
      Cols            =   5
      FixedCols       =   0
      RowHeightMin    =   100
      BackColorBkg    =   -2147483629
      GridColor       =   0
      WordWrap        =   -1  'True
      GridLinesFixed  =   1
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
   Begin VB.Label Label7 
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
      Left            =   2520
      TabIndex        =   31
      Top             =   120
      Width           =   75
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
      Left            =   1080
      TabIndex        =   30
      Top             =   120
      Width           =   585
   End
   Begin VB.Label Label8 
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
      ForeColor       =   &H80000006&
      Height          =   270
      Left            =   4800
      TabIndex        =   28
      Top             =   1680
      Visible         =   0   'False
      Width           =   315
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "E-Mail"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000006&
      Height          =   270
      Left            =   240
      TabIndex        =   27
      Top             =   1680
      Visible         =   0   'False
      Width           =   600
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Nro. de Orden"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000006&
      Height          =   270
      Left            =   5280
      TabIndex        =   24
      Top             =   120
      Width           =   1320
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Teléfono"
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
      Left            =   4800
      TabIndex        =   23
      Top             =   1200
      Visible         =   0   'False
      Width           =   840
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
      TabIndex        =   22
      Top             =   1200
      Visible         =   0   'False
      Width           =   885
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
      Left            =   2760
      TabIndex        =   21
      Top             =   600
      Visible         =   0   'False
      Width           =   765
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
      Left            =   720
      TabIndex        =   20
      Top             =   720
      Width           =   270
   End
   Begin VB.Image Image1 
      Height          =   8535
      Left            =   0
      Picture         =   "compras.frx":2B8C
      Stretch         =   -1  'True
      Top             =   0
      Width           =   7815
   End
End
Attribute VB_Name = "Form11"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Report As New CrystalReport2
Dim A As Integer
Dim iva As Integer
Private Sub presentacionpreliminar()
Dim Conexion As ADODB.Connection
    Dim rsFactura As ADODB.Recordset
    
    Dim Sql As String
    Dim Conecta As String
    Dim NumFac As Integer
    
    
    Conecta = "Provider=Microsoft.Jet.Oledb.4.0;Persist Security Info=False;" _
            & "Data Source=" & App.Path & "\facturacionconv.mdb; Mode=Read"
    
    Set Conexion = New ADODB.Connection
    Set rsFactura = New ADODB.Recordset
    
    Conexion.Open Conecta
    
    Data5.RecordSource = "SELECT compra.n_orden, compra.rif_prov, proveedor.nomprov, proveedor.dirprov, proveedor.tlfprov, compra.codprod, compra.cant, compra.prec_u, producto.descprod, compra.fecha_comp, compra.subtotal, compra.total, compra.total2 FROM (producto INNER JOIN compra ON producto.codprod = compra.codprod) INNER JOIN proveedor ON compra.rif_prov = proveedor.rif_prov Where compra.n_orden = " + Form11.Text9.Text
    Data5.Refresh
   
    
    Set Report = Nothing
        
            Screen.MousePointer = vbHourglass
                Report.Database.SetDataSource Data5.Recordset
                Report.DiscardSavedData
                Report.PrintOut False, 1
                'CrystalReport1.ReportSource = Report
                'CrystalReport1.ViewReport
                'CrystalReport1.Zoom 1
            Screen.MousePointer = vbDefault
End Sub
Private Sub agregar_Click()
If Form7.Text7.Text = 10 Then
j = MsgBox("Se agotó los campos de la factura, si desea seguir facturando culmine esta factura e inicie otra", vbOKOnly, "AVISO")
Form12.Hide
Form11.Show
Else
Form12.Show
End If
End Sub

Private Sub atras_Click()
T = Val(Text7.Text) + 4
If Val(Text12.Text) = 1 Then
If Text7.Text > 2 Then
Text7.Text = 0
For f = 1 To T
MSFlexGrid1.TextMatrix(f, 0) = ""
MSFlexGrid1.TextMatrix(f, 1) = ""
MSFlexGrid1.TextMatrix(f, 2) = ""
MSFlexGrid1.TextMatrix(f, 3) = ""
MSFlexGrid1.TextMatrix(f, 4) = ""
Next f

Data3.Recordset.MoveLast
Text10.Text = Data3.Recordset("n_orden")
Text9.Text = Val(Text10.Text) + 1

Form7.MSFlexGrid1.Rows = 2
'MSFlexGrid1.TextMatrix(a, 4) = ""
'MSFlexGrid1.TextMatrix(b, 4) = ""
'MSFlexGrid1.TextMatrix(c, 4) = ""
Text8.Visible = True
Text1.Enabled = False
Text2.Enabled = False
Text3.Enabled = False
Text4.Enabled = False

Text1.Visible = False
Text2.Visible = False
Text3.Visible = False
Text4.Visible = False
Text19.Visible = False
Text18.Visible = False

Label8.Visible = False
Label9.Visible = False
Label5.Visible = False
Label2.Visible = True
Label3.Visible = False
Label4.Visible = False


atras.Visible = False
MSFlexGrid1.Visible = False

agregar.Visible = False
Text8.SetFocus
guardar.Visible = False
End If
Else
j = MsgBox("¡Se perderan los datos!,¿Desea volver?", vbOKCancel, "AVISO")
If j = vbOK Then
If Text7.Text > 2 Then
Text7.Text = 0
For f = 1 To T
MSFlexGrid1.TextMatrix(f, 0) = ""
MSFlexGrid1.TextMatrix(f, 1) = ""
MSFlexGrid1.TextMatrix(f, 2) = ""
MSFlexGrid1.TextMatrix(f, 3) = ""
MSFlexGrid1.TextMatrix(f, 4) = ""
Next f

Data3.Recordset.MoveLast
Text10.Text = Data3.Recordset("n_orden")
Text9.Text = Val(Text10.Text) + 1

Form7.MSFlexGrid1.Rows = 2
'MSFlexGrid1.TextMatrix(a, 4) = ""
'MSFlexGrid1.TextMatrix(b, 4) = ""
'MSFlexGrid1.TextMatrix(c, 4) = ""
End If
Text8.Visible = True
Text1.Enabled = False
Text2.Enabled = False
Text3.Enabled = False
Text4.Enabled = False

Text1.Visible = False
Text2.Visible = False
Text3.Visible = False
Text4.Visible = False
Text19.Visible = False
Text18.Visible = False

Label8.Visible = False
Label9.Visible = False
Label5.Visible = False
Label2.Visible = True
Label3.Visible = False
Label4.Visible = False


atras.Visible = False
MSFlexGrid1.Visible = False

agregar.Visible = False
Text8.SetFocus
guardar.Visible = False
End If
End If
End Sub



Private Sub Form_Activate()
If Text1.Text = "" Then
Text8.SetFocus
If (Data3.Recordset.EOF) Then
Text9.Text = 1
Else
Data3.Recordset.MoveLast
Text10.Text = Data3.Recordset("n_orden")
Text9.Text = Val(Text10.Text) + 1
End If
End If
End Sub
Private Sub Form_Load()

Text7.Text = 0
Label1.Caption = Date

MSFlexGrid1.ColWidth(0) = 900
MSFlexGrid1.ColWidth(1) = 3000
MSFlexGrid1.ColWidth(2) = 1000
MSFlexGrid1.ColWidth(3) = 1200
Form7.MSFlexGrid1.Rows = f + 6
A = Val(Form7.Text7.Text) + 1
b = Val(Form7.Text7.Text) + 2
c = Val(Form7.Text7.Text) + 3
bf = c + 1
MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Descripción"
MSFlexGrid1.TextMatrix(0, 2) = "Precio Unit."
MSFlexGrid1.TextMatrix(0, 3) = "Cantidad"
MSFlexGrid1.TextMatrix(0, 4) = "Total"
MSFlexGrid1.TextMatrix(A, 3) = "SubTotal"
MSFlexGrid1.TextMatrix(b, 3) = "IVA"
MSFlexGrid1.TextMatrix(c, 3) = "Total Bs."
MSFlexGrid1.TextMatrix(bf, 3) = "Total BsF."
End Sub

Private Sub GUARDAR_Click()
 If (Form7.MSFlexGrid1.TextMatrix(c, 4)) <> "" Then
  T = Val(Text7.Text)
   For f = 1 To T
   Data3.Recordset.AddNew
   Data3.Recordset("rif_prov") = Text1.Text
   Data3.Recordset("fecha_comp") = Label1.Caption
   Data3.Recordset("codprod") = Val(Form11.MSFlexGrid1.TextMatrix(f, 0))
   Data3.Recordset("n_orden") = Text9.Text
   Data3.Recordset("prec_u") = (Form11.MSFlexGrid1.TextMatrix(f, 2))
   Data3.Recordset("cant") = Val(Form11.MSFlexGrid1.TextMatrix(f, 3))
   Data3.Recordset("subtotal") = Val(MSFlexGrid1.TextMatrix(f, 4))
   Data3.Recordset("total") = Val(Text17.Text)
   Data3.Recordset("total2") = Text20.Text
   Data3.Recordset("F") = Val(Text7.Text)
   Data3.Recordset.Update
   Data3.Refresh
   guardar.Enabled = False
   Text13.Text = (Form11.MSFlexGrid1.TextMatrix(f, 0))
   Next f
   agregar.Enabled = False
   Text12.Text = 1
   j = MsgBox("¿Desea Imprimir la Orden?", vbYesNo, "Aviso")
   If j = vbYes Then
   presentacionpreliminar
   End If
   End If
End Sub

Private Sub Salir_Click()
j = MsgBox("           ¿Desea Salir?", vbOKCancel, "Aviso")
If j = vbOK Then
Unload Me
End If
End Sub



Private Sub Text8_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text8.Text <> "" Then
x = "(rif_prov='" + Text8.Text + "')"
Data2.Recordset.FindFirst x
If (Data2.Recordset.NoMatch) Then
j = MsgBox("Este Codido no Existe")
Else
Text1.Text = Data2.Recordset("rif_prov")
Text2.Text = Data2.Recordset("nomprov")
Text3.Text = Data2.Recordset("dirprov")
Text4.Text = Data2.Recordset("tlfprov")
Text19.Text = Data2.Recordset("fax")
Text18.Text = Data2.Recordset("email")
Text8.Visible = False

Text1.Visible = True
Text2.Visible = True
Text3.Visible = True
Text4.Visible = True
Text19.Visible = True
Text18.Visible = True
Label5.Visible = True
Label2.Visible = True
Label3.Visible = True
Label4.Visible = True
Label8.Visible = True
Label9.Visible = True
atras.Visible = True
MSFlexGrid1.Visible = True
Form12.Show
agregar.Visible = True
guardar.Visible = True
guardar.Enabled = True
agregar.Enabled = True
End If
Else
j = MsgBox("Primero debe que ubicar el registro a buscar")
End If
Text8.Text = ""
End If
End Sub

Private Sub Timer1_Timer()
Label7.Caption = Time
End Sub


