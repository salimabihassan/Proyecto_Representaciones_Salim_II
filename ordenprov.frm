VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Form52 
   Caption         =   "Orden de Compras a Proveedores"
   ClientHeight    =   8640
   ClientLeft      =   4860
   ClientTop       =   1968
   ClientWidth     =   8076
   LinkTopic       =   "Form52"
   Picture         =   "ordenprov.frx":0000
   ScaleHeight     =   8640
   ScaleWidth      =   8076
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command1 
      BackColor       =   &H8000000E&
      Caption         =   "Buscar Empresa"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   2760
      Picture         =   "ordenprov.frx":1FA442
      Style           =   1  'Graphical
      TabIndex        =   36
      ToolTipText     =   "Seguir Agregando Productos a la Factura"
      Top             =   600
      Width           =   1575
   End
   Begin VB.TextBox Text5 
      Height          =   375
      Left            =   5520
      TabIndex        =   35
      Top             =   2280
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox Text17 
      Height          =   375
      Left            =   840
      TabIndex        =   21
      Text            =   "Text17"
      Top             =   120
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   1200
      Locked          =   -1  'True
      TabIndex        =   20
      Top             =   720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox Text2 
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   3840
      Locked          =   -1  'True
      TabIndex        =   19
      Top             =   720
      Visible         =   0   'False
      Width           =   3735
   End
   Begin VB.TextBox Text3 
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   1200
      Locked          =   -1  'True
      TabIndex        =   18
      Top             =   1200
      Visible         =   0   'False
      Width           =   3375
   End
   Begin VB.TextBox Text4 
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   5880
      Locked          =   -1  'True
      TabIndex        =   17
      Top             =   1200
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\ordenconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   960
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "producto"
      Top             =   120
      Visible         =   0   'False
      Width           =   912
   End
   Begin VB.TextBox Text7 
      Height          =   288
      Left            =   960
      TabIndex        =   16
      Text            =   "Text7"
      Top             =   240
      Visible         =   0   'False
      Width           =   852
   End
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
      Height          =   390
      Left            =   1200
      TabIndex        =   15
      Top             =   720
      Width           =   1335
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\ordenconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   840
      OLEDropMode     =   1  'Manual
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "proveedor"
      Top             =   120
      Visible         =   0   'False
      Width           =   912
   End
   Begin VB.CommandButton atras 
      BackColor       =   &H8000000E&
      Caption         =   "Atrás"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   360
      Picture         =   "ordenprov.frx":1FA7E5
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Volver a Empresar el Proceso, Es Decir, Hacer Orden a Otro Proveedor"
      Top             =   2400
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CommandButton agregar 
      BackColor       =   &H8000000E&
      Caption         =   "Insertar otros Productos"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   2520
      Picture         =   "ordenprov.frx":1FAC17
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Seguir Agregando Productos a la Orden"
      Top             =   7320
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.CommandButton salir 
      BackColor       =   &H8000000E&
      Caption         =   "Salir"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   4920
      Picture         =   "ordenprov.frx":1FB5DD
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Salir al Menú Principal"
      Top             =   7320
      Width           =   855
   End
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   1080
      Top             =   0
   End
   Begin VB.CommandButton guardar 
      BackColor       =   &H8000000E&
      Caption         =   "Imprimir"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   1560
      Picture         =   "ordenprov.frx":1FBCDF
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Imprimir la Consulta Realizada"
      Top             =   7320
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Data Data3 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\ordenconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   360
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "compra"
      Top             =   120
      Visible         =   0   'False
      Width           =   1092
   End
   Begin VB.TextBox Text9 
      Alignment       =   2  'Center
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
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
      Left            =   6840
      Locked          =   -1  'True
      TabIndex        =   10
      Text            =   " "
      Top             =   240
      Width           =   735
   End
   Begin VB.TextBox Text10 
      Height          =   288
      Left            =   1200
      TabIndex        =   9
      Text            =   "Text10"
      Top             =   240
      Visible         =   0   'False
      Width           =   852
   End
   Begin VB.TextBox Text11 
      Height          =   372
      Left            =   840
      TabIndex        =   8
      Text            =   "Text11"
      Top             =   120
      Visible         =   0   'False
      Width           =   612
   End
   Begin VB.TextBox Text12 
      Height          =   288
      Left            =   480
      TabIndex        =   7
      Text            =   "Text12"
      Top             =   240
      Visible         =   0   'False
      Width           =   972
   End
   Begin VB.TextBox Text14 
      Height          =   372
      Left            =   360
      TabIndex        =   6
      Top             =   120
      Visible         =   0   'False
      Width           =   1092
   End
   Begin VB.TextBox Text15 
      Height          =   372
      Left            =   1440
      TabIndex        =   5
      Top             =   240
      Visible         =   0   'False
      Width           =   1092
   End
   Begin VB.TextBox Text16 
      Height          =   492
      Left            =   480
      TabIndex        =   4
      Top             =   120
      Visible         =   0   'False
      Width           =   1092
   End
   Begin VB.TextBox Text13 
      Height          =   372
      Left            =   720
      TabIndex        =   3
      Text            =   "Text13"
      Top             =   240
      Visible         =   0   'False
      Width           =   852
   End
   Begin VB.TextBox Text18 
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
      Left            =   1200
      Locked          =   -1  'True
      TabIndex        =   2
      Top             =   1680
      Visible         =   0   'False
      Width           =   3495
   End
   Begin VB.TextBox Text19 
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
      Left            =   5400
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   1680
      Visible         =   0   'False
      Width           =   2175
   End
   Begin VB.Data Data5 
      Caption         =   "Data5"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\ordenconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   2040
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   120
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Data Data4 
      Caption         =   "Data4"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   1800
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "iva"
      Top             =   120
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox Text20 
      Height          =   285
      Left            =   840
      TabIndex        =   0
      Text            =   "Text20"
      Top             =   360
      Visible         =   0   'False
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Height          =   3975
      Left            =   240
      TabIndex        =   22
      Top             =   3240
      Visible         =   0   'False
      Width           =   7575
      _ExtentX        =   13356
      _ExtentY        =   7006
      _Version        =   393216
      Rows            =   6
      Cols            =   5
      FixedCols       =   0
      RowHeightMin    =   100
      BackColorBkg    =   -2147483645
      GridColor       =   0
      WordWrap        =   -1  'True
      GridLinesFixed  =   1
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
   Begin MSMask.MaskEdBox MaskEdBox1 
      Height          =   375
      Left            =   2880
      TabIndex        =   32
      Top             =   2280
      Visible         =   0   'False
      Width           =   1095
      _ExtentX        =   1926
      _ExtentY        =   656
      _Version        =   393216
      MaxLength       =   10
      Mask            =   "99/99/9999"
      PromptChar      =   "_"
   End
   Begin VB.Label Label11 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Condiciones de Pago"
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
      Left            =   4320
      TabIndex        =   34
      Top             =   2160
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha de Entrega"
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
      Left            =   1920
      TabIndex        =   33
      Top             =   2160
      Visible         =   0   'False
      Width           =   840
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Rif"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000007&
      Height          =   270
      Left            =   840
      TabIndex        =   31
      Top             =   840
      Width           =   270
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
      ForeColor       =   &H80000007&
      Height          =   270
      Left            =   2880
      TabIndex        =   30
      Top             =   720
      Visible         =   0   'False
      Width           =   765
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Dirección"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000007&
      Height          =   270
      Left            =   240
      TabIndex        =   29
      Top             =   1320
      Visible         =   0   'False
      Width           =   885
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Teléfono"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000007&
      Height          =   270
      Left            =   4920
      TabIndex        =   28
      Top             =   1320
      Visible         =   0   'False
      Width           =   840
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Nro. de Orden"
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
      Left            =   5400
      TabIndex        =   27
      Top             =   240
      Width           =   1320
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "E-Mail"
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
      Left            =   360
      TabIndex        =   26
      Top             =   1800
      Visible         =   0   'False
      Width           =   600
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Fax"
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
      Left            =   4920
      TabIndex        =   25
      Top             =   1800
      Visible         =   0   'False
      Width           =   315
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
      Left            =   1200
      TabIndex        =   24
      Top             =   240
      Width           =   585
   End
   Begin VB.Label Label7 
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
      Left            =   2640
      TabIndex        =   23
      Top             =   240
      Width           =   75
   End
End
Attribute VB_Name = "Form52"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Report As New CrystalReport15
Dim A As Integer
Dim iva As Integer
Private Sub presentacionpreliminar()
Dim Conexion As ADODB.Connection
    Dim rsFactura As ADODB.Recordset
    
    Dim sql As String
    Dim Conecta As String
    Dim NumFac As Integer
    
    
    Conecta = "Provider=Microsoft.Jet.Oledb.4.0;Persist Security Info=False;" _
            & "Data Source=" & App.Path & "\facturacionconv.mdb; Mode=Read"
    
    Set Conexion = New ADODB.Connection
    Set rsFactura = New ADODB.Recordset
    
    Conexion.Open Conecta
    
    Data5.RecordSource = "SELECT compra.n_orden, compra.codprod, producto.descprod, compra.cantped, compra.precio, compra.rif_prov, proveedor.nomprov, proveedor.dirprov, proveedor.tlfprov, proveedor.email, compra.subtotal, compra.fecha_Emi, compra.fecha_ent, compra.Codicion_pago FROM proveedor INNER JOIN (compra INNER JOIN producto ON compra.codprod=producto.codprod) ON (proveedor.rif_prov=compra.rif_prov) AND (proveedor.rif_prov=producto.rif_prov) Where compra.n_orden = " + Form52.Text9.Text
    Data5.Refresh
   
    
    Set Report = Nothing
        Report.PrinterSetup Me.hWnd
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
Form53.Hide
Form52.Show
Else
Form53.Show
End If
End Sub

Private Sub atras_Click()
t = Val(Text7.Text) + 4
If Val(Text12.Text) = 1 Then
If Text7.Text > 2 Then
Text7.Text = 0
For F = 1 To t
MSFlexGrid1.TextMatrix(F, 0) = ""
MSFlexGrid1.TextMatrix(F, 1) = ""
MSFlexGrid1.TextMatrix(F, 2) = ""
MSFlexGrid1.TextMatrix(F, 3) = ""
MSFlexGrid1.TextMatrix(F, 4) = ""
Next F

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

AGREGAR.Visible = False
Text8.SetFocus
GUARDAR.Visible = False
End If
Else
j = MsgBox("¡Se perderan los datos!,¿Desea volver?", vbOKCancel, "AVISO")
If j = vbOK Then
If Text7.Text > 2 Then
Text7.Text = 0
For F = 1 To t
MSFlexGrid1.TextMatrix(F, 0) = ""
MSFlexGrid1.TextMatrix(F, 1) = ""
MSFlexGrid1.TextMatrix(F, 2) = ""
MSFlexGrid1.TextMatrix(F, 3) = ""
MSFlexGrid1.TextMatrix(F, 4) = ""
Next F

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

AGREGAR.Visible = False
Text8.SetFocus
GUARDAR.Visible = False
End If
End If
End Sub

Private Sub Command1_Click()
Form55.Text2.Text = 2
Form55.Show
Form55.MSFlexGrid1.SetFocus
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
Form7.MSFlexGrid1.Rows = F + 5
A = Val(Form7.Text7.Text) + 1
b = Val(Form7.Text7.Text) + 2
c = Val(Form7.Text7.Text) + 3

MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Descripción"
MSFlexGrid1.TextMatrix(0, 2) = "Precio Unit."
MSFlexGrid1.TextMatrix(0, 3) = "Cantidad"
MSFlexGrid1.TextMatrix(0, 4) = "Total"
MSFlexGrid1.TextMatrix(A, 3) = "SubTotal"
MSFlexGrid1.TextMatrix(b, 3) = "IVA"
MSFlexGrid1.TextMatrix(c, 3) = "Total Bs."

End Sub

Private Sub GUARDAR_Click()
 If (Form7.MSFlexGrid1.TextMatrix(c, 4)) <> "" Then
  t = Val(Text7.Text)
   For F = 1 To t
   Data3.Recordset.AddNew
   Data3.Recordset("rif_prov") = Text1.Text
   Data3.Recordset("fecha_emi") = Label1.Caption
   Data3.Recordset("fecha_ent") = MaskEdBox1.Text
   Data3.Recordset("codicion_pago") = Text5.Text
   Data3.Recordset("codprod") = Val(Form52.MSFlexGrid1.TextMatrix(F, 0))
   Data3.Recordset("n_orden") = Text9.Text
   Data3.Recordset("precio") = (Form52.MSFlexGrid1.TextMatrix(F, 2))
   Data3.Recordset("cantped") = Val(Form52.MSFlexGrid1.TextMatrix(F, 3))
   Data3.Recordset("subtotal") = Val(MSFlexGrid1.TextMatrix(F, 4))
   Data3.Recordset("F") = Val(Text7.Text)
   Data3.Recordset.Update
   Data3.Refresh
   GUARDAR.Enabled = False
   'Text13.Text = (Form11.MSFlexGrid1.TextMatrix(F, 0))
   Next F
   AGREGAR.Enabled = False
   Text12.Text = 1
   j = MsgBox("¿Desea Imprimir la Orden?", vbYesNo, "Aviso")
   If j = vbYes Then
   presentacionpreliminar
   End If
   End If
End Sub



Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If MaskEdBox1.Text = "__/__/____" Then
MaskEdBox1.Text = Label1.Caption
Text5.SetFocus
Else
Text5.SetFocus
End If
End If
End Sub

Private Sub SALIR_Click()
j = MsgBox("           ¿Desea Salir?", vbOKCancel, "Aviso")
If j = vbOK Then
Unload Me
End If
End Sub


Private Sub Text5_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If Text5.Text <> "" Then
  Form53.Show
 Else
  X = "(rif_prov='" + Text1.Text + "')"
  Data2.Recordset.FindFirst X
  If Not (Data2.Recordset.NoMatch) Then
   Text5.Text = Data2.Recordset("condicion_pago")
    Form53.Show
  End If
 End If
End If
End Sub

Private Sub Text8_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
If Text8.Text <> "" Then
X = "(rif_prov='" + Text8.Text + "')"
Data2.Recordset.FindFirst X
If (Data2.Recordset.NoMatch) Then
j = MsgBox("Este Codido no Existe")
Else
Text1.Text = Data2.Recordset("rif_prov")
Text2.Text = Data2.Recordset("nomprov")
Text3.Text = Data2.Recordset("dirprov")
Text4.Text = Data2.Recordset("tlfprov")
Text19.Text = Data2.Recordset("fax")
Text18.Text = Data2.Recordset("email")
Text5.Text = Data2.Recordset("condicion_pago")

Text8.Visible = False
Command1.Visible = False
Text1.Visible = True
Text2.Visible = True
Text3.Visible = True
Text4.Visible = True
Text5.Visible = True
MaskEdBox1.Visible = True
Text19.Visible = True
Text18.Visible = True
Label5.Visible = True
Label2.Visible = True
Label3.Visible = True
Label4.Visible = True
Label8.Visible = True
Label9.Visible = True
Label10.Visible = True
Label11.Visible = True

atras.Visible = True
MSFlexGrid1.Visible = True
MaskEdBox1.Text = "__/__/____"
MaskEdBox1.SetFocus
AGREGAR.Visible = True
GUARDAR.Visible = True
GUARDAR.Enabled = True
AGREGAR.Enabled = True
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




