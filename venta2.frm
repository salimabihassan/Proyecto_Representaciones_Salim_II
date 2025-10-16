VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Form8 
   Caption         =   "Ventas"
   ClientHeight    =   5655
   ClientLeft      =   3720
   ClientTop       =   4185
   ClientWidth     =   9810
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "venta2.frx":0000
   ScaleHeight     =   5655
   ScaleWidth      =   9810
   StartUpPosition =   1  'CenterOwner
   Begin VB.Data Data3 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   "C:\Proyecto Representaciones Salim II\facturacionconv.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   615
      Left            =   120
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "orden"
      Top             =   0
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox Text7 
      Height          =   375
      Left            =   720
      TabIndex        =   12
      Top             =   120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox Text6 
      Height          =   495
      Left            =   -360
      TabIndex        =   7
      Top             =   120
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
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
      Top             =   0
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.TextBox Text9 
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
      Left            =   7320
      TabIndex        =   6
      Top             =   840
      Width           =   1095
   End
   Begin VB.TextBox Text3 
      Height          =   375
      Left            =   -480
      TabIndex        =   5
      Text            =   "Text3"
      Top             =   120
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   -840
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   240
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox Text2 
      Height          =   615
      Left            =   -600
      TabIndex        =   3
      Text            =   "Text2"
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox Text4 
      Height          =   735
      Left            =   120
      TabIndex        =   2
      Text            =   "Text4"
      Top             =   0
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox Text5 
      Height          =   375
      Left            =   480
      TabIndex        =   1
      Text            =   "Text5"
      Top             =   120
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CommandButton borrar 
      BackColor       =   &H80000004&
      Caption         =   "Eliminar Ultimo Producto"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   7680
      Picture         =   "venta2.frx":1FA442
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Eliminar Productos de la Factura"
      Top             =   3960
      Width           =   1575
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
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
      RecordSource    =   "iva"
      Top             =   0
      Visible         =   0   'False
      Width           =   1140
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Bindings        =   "venta2.frx":1FBEC8
      Height          =   2295
      Left            =   120
      TabIndex        =   8
      Top             =   1440
      Width           =   9495
      _ExtentX        =   16748
      _ExtentY        =   4048
      _Version        =   393216
      FixedCols       =   0
      BackColorBkg    =   -2147483645
      WordWrap        =   -1  'True
      SelectionMode   =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Cuando Culminado de Escoger los Productos a Facturar Presione Esc. Para Volver a la Pantalla Anterior"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   1020
      TabIndex        =   11
      Top             =   4920
      Width           =   7965
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Escoja los Producto a Facturar Haciendo Doble Clic sobre el Producto ó pulsando Enter"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   195
      TabIndex        =   10
      Top             =   240
      Width           =   9165
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cantidad"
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
      Left            =   6360
      TabIndex        =   9
      Top             =   960
      Width           =   825
   End
End
Attribute VB_Name = "Form8"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim subtotal As Single
Dim subt As Single
Dim tot As Single
Dim A As Integer
Dim b As Integer
Dim c As Integer
Dim F As Integer
Dim d As Integer
Dim j As String
Dim t As Integer
Dim I As Integer
Dim X As String
Dim iva As Integer
Dim VALORCONV As String
Option Explicit
Dim Unidades$(9), Decenas$(9), Oncenas$(9)
Dim Veintes$(9), Centenas$(9)

Function Numlet$(NUM#)
    Dim DEC$, MILM$, MILL$, MILE$, UNID$
    ReDim SALI$(11)
    Dim var$, I%, AUX$
    'NUM# = Round(NUM#, 2)
    var$ = Trim$(Str$(NUM#))
        If InStr(var$, ".") = 0 Then
            var$ = var$ + ".00"
        End If

        If InStr(var$, ".") = Len(var$) - 1 Then
            var$ = var$ + "0"
        End If
    var$ = String$(15 - Len(LTrim$(var$)), "0") + LTrim$(var$)
    DEC$ = Mid$(var$, 14, 2)
    MILM$ = Mid$(var$, 1, 3)
    MILL$ = Mid$(var$, 4, 3)
    MILE$ = Mid$(var$, 7, 3)
    UNID$ = Mid$(var$, 10, 3)
    For I% = 1 To 11: SALI$(I%) = " ": Next I%
    I% = 0
    Unidades$(1) = "UNO "
    Unidades$(2) = "DOS "
    Unidades$(3) = "TRES "
    Unidades$(4) = "CUATRO "
    Unidades$(5) = "CINCO "
    Unidades$(6) = "SEIS "
    Unidades$(7) = "SIETE "
    Unidades$(8) = "OCHO "
    Unidades$(9) = "NUEVE "

    Decenas$(1) = "DIEZ "
    Decenas$(2) = "VEINTE "
    Decenas$(3) = "TREINTA "
    Decenas$(4) = "CUARENTA "
    Decenas$(5) = "CINCUENTA "
    Decenas$(6) = "SESENTA "
    Decenas$(7) = "SETENTA "
    Decenas$(8) = "OCHENTA "
    Decenas$(9) = "NOVENTA "

    Oncenas$(1) = "ONCE "
    Oncenas$(2) = "DOCE "
    Oncenas$(3) = "TRECE "
    Oncenas$(4) = "CATORCE "
    Oncenas$(5) = "QUINCE "
    Oncenas$(6) = "DIECISEIS "
    Oncenas$(7) = "DIECISIETE "
    Oncenas$(8) = "DIECIOCHO "
    Oncenas$(9) = "DIECINUEVE "

    Veintes$(1) = "VEINTIUNA "
    Veintes$(2) = "VEINTIDOS "
    Veintes$(3) = "VEINTITRES "
    Veintes$(4) = "VEINTICUATRO "
    Veintes$(5) = "VEINTICINCO "
    Veintes$(6) = "VEINTISEIS "
    Veintes$(7) = "VEINTISIETE "
    Veintes$(8) = "VEINTIOCHO "
    Veintes$(9) = "VEINTINUEVE "

    Centenas$(1) = " CIENTO "
    Centenas$(2) = " DOSCIENTOS "
    Centenas$(3) = " TRESCIENTOS "
    Centenas$(4) = "CUATROCIENTOS "
    Centenas$(5) = " QUINIENTOS "
    Centenas$(6) = " SEISCIENTOS "
    Centenas$(7) = " SETECIENTOS "
    Centenas$(8) = " OCHOCIENTOS "
    Centenas$(9) = " NOVECIENTOS "

    If NUM# > 999999999999.99 Then Numlet$ = " ": Exit Function
        If Val(MILM$) >= 1 Then
            SALI$(2) = " MIL ": '** MILES DE MILLONES
            SALI$(4) = " MILLONES "
                If Val(MILM$) <> 1 Then
                    Unidades$(1) = "UN "
                    Veintes$(1) = "VEINTIUN "
                    SALI$(1) = Descifrar$(Val(MILM$))
                End If
        End If
        If Val(MILL$) >= 1 Then
            If Val(MILL$) < 2 Then
                SALI$(3) = "UN ": '*** UN MILLON
                    If Trim$(SALI$(4)) <> "MILLONES" Then
                        SALI$(4) = " MILLON "
                    End If
                Else
                    SALI$(4) = " MILLONES ": '*** VARIOS MILLONES
                    Unidades$(1) = "UN "
                    Veintes$(1) = "VEINTIUN "
                    SALI$(3) = Descifrar$(Val(MILL$))
                End If
        End If

    
        If Val(MILE$) > 0 Then
            SALI$(6) = " MIL ": '*** MILES
                If Val(MILE$) <> 1 Then
                    SALI$(5) = Descifrar$(Val(MILE$))
                End If
      End If
        Unidades$(1) = "UNA "
        Veintes$(1) = "VEINTIUNA"
            If Val(UNID$) >= 1 Then
                SALI$(7) = Descifrar$(Val(UNID$)): '*** CIENTOS
                    If Val(DEC$) >= 10 Then
                        SALI$(8) = " CON ": '*** DECIMALES
                        SALI$(10) = Descifrar$(Val(DEC$)) + " " + "CENTIMOS"
                    'Else
                    ' SALI$(8) = " CON ": '*** DECIMALES
                    '    SALI$(10) = Descifrar$(Val(DEC$)) + " " + "CENTIMOS"
                    End If
            End If
            If Val(MILM$) = 0 And Val(MILL$) = 0 And Val(MILE$) = 0 And Val(UNID$) = 0 Then SALI$(7) = " CERO "
            AUX$ = ""
                For I% = 1 To 11
                    AUX$ = AUX$ + SALI$(I%)
                Next I%
       Numlet$ = Trim$(AUX$) + "."
  End Function

Function Descifrar$(numero%)
Static SAL$(4)
Dim I%, CT As Double, DC As Double, DU As Double, UD As Double
Dim VARIABLE$

    For I% = 1 To 4: SAL$(I%) = " ": Next I%
        VARIABLE$ = String$(3 - Len(Trim$(Str$(numero%))), "0") + Trim$(Str$(numero%))
        CT = Val(Mid$(VARIABLE$, 1, 1)): '*** CENTENA
        DC = Val(Mid$(VARIABLE$, 2, 1)): '*** DECENA
        DU = Val(Mid$(VARIABLE$, 2, 2)): '*** DECENA + UNIDAD
        UD = Val(Mid$(VARIABLE$, 3, 1)): '*** UNIDAD
        If numero% = 100 Then
         SAL$(1) = "CIEN "
        Else
         If CT <> 0 Then
          SAL$(1) = Centenas$(CT)
          If DC <> 0 Then
           If DU <> 10 And DU <> 20 Then
            If DC = 1 Then
             SAL$(2) = Oncenas$(UD)
             Descifrar$ = Trim$(SAL$(1) + " " + SAL$(2))
            Else
             If DC = 2 Then
              SAL$(2) = Veintes$(UD)
              Descifrar$ = Trim$(SAL$(1) + " " + SAL$(2))
             Else
              SAL$(2) = " " + Decenas$(DC)
              If UD <> 0 Then
               SAL$(3) = "Y "
               SAL$(4) = Unidades$(UD)
              End If
             End If
            End If
           Else
           If DC = 1 Then
             SAL$(2) = Decenas$(DC)
             Descifrar$ = Trim$(SAL$(1) + " " + SAL$(2))
            Else
             If DC = 2 Then
              SAL$(2) = Decenas$(DC)
              Descifrar$ = Trim$(SAL$(1) + " " + SAL$(2))
              End If
              End If
           End If
           Else
           If UD <> 0 Then
               Unidades$(1) = "UNO "
               SAL$(4) = Unidades$(UD)
               End If
          End If
         Else
          If DC <> 0 Then
           If DU <> 10 And DU <> 20 Then
            If DC = 1 Then
             SAL$(2) = Oncenas$(UD)
             Descifrar$ = Trim$(SAL$(1) + " " + SAL$(2))
            Else
             If DC = 2 Then
              SAL$(2) = Veintes$(UD)
              Descifrar$ = Trim$(SAL$(1) + " " + SAL$(2))
             Else
              SAL$(2) = " " + Decenas$(DC)
              If UD <> 0 Then
               SAL$(3) = "Y "
               SAL$(4) = Unidades$(UD)
              End If
             End If
            End If
           Else
           If DC = 1 Then
             SAL$(2) = Decenas$(DC)
             Descifrar$ = Trim$(SAL$(1) + " " + SAL$(2))
            Else
             If DC = 2 Then
              SAL$(2) = Decenas$(DC)
              Descifrar$ = Trim$(SAL$(1) + " " + SAL$(2))
              End If
              End If
           End If
           Else
           If UD <> 0 Then
               Unidades$(1) = "UN "
               SAL$(4) = Unidades$(UD)
               End If
          End If
          
         End If
        End If
         
               Descifrar = Trim$(SAL$(1) + SAL$(2) + SAL$(3) + SAL$(4))
            End Function

Private Sub borrar_Click()
If Text7.Text = 1 Then
If Val(Form7.Text7.Text) = 0 Then
Else
F = Val(Form7.Text7.Text)
j = MsgBox("Desea borrar el ultimo pedido", vbOKCancel, "AVISO")
If j = vbOK Then
Form7.MSFlexGrid1.TextMatrix(A, 4) = Val(Form7.MSFlexGrid1.TextMatrix(A, 4)) - Val(Form7.MSFlexGrid1.TextMatrix(F, 4))
Form7.MSFlexGrid1.TextMatrix(F, 0) = ""
Form7.MSFlexGrid1.TextMatrix(F, 1) = ""
Form7.MSFlexGrid1.TextMatrix(F, 2) = ""
Form7.MSFlexGrid1.TextMatrix(F, 3) = ""
Form7.MSFlexGrid1.TextMatrix(F, 4) = ""

Form7.Text7.Text = Val(Form7.Text7.Text) - 1
Form7.MSFlexGrid1.TextMatrix(b, 4) = (((Form7.MSFlexGrid1.TextMatrix(A, 4)) * iva) / 100)
Form7.MSFlexGrid1.TextMatrix(c, 4) = (Form7.MSFlexGrid1.TextMatrix(b, 4)) + Val(Form7.MSFlexGrid1.TextMatrix(A, 4))
End If
End If
End If
End Sub


Private Sub borrar_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me
Form7.Text22.SetFocus
End If

End Sub

Private Sub Form_Activate()

If Text7.Text = 1 Then
If Form7.Text21.Text = "" Then
Data1.RecordSource = "SELECT producto.codprod, producto.modprod, precio.precio FROM producto INNER JOIN (cliente INNER JOIN precio ON cliente.rif = precio.rif) ON producto.codprod = precio.codprod WHERE (precio.codprod) <> 0 and (precio.rif)='" & Form7.Text1.Text & "'"
Data1.Refresh
 
iva = Data2.Recordset("iva")
MSFlexGrid1.Cols = 3
MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Modelo"
MSFlexGrid1.TextMatrix(0, 2) = "Precio Unit."
MSFlexGrid1.ColWidth(1) = 5200
MSFlexGrid1.ColWidth(0) = 900
Else
 Data1.RecordSource = "SELECT orden.codprod,producto.modprod, orden.precio, orden.diferencia FROM cliente INNER JOIN (producto INNER JOIN orden ON producto.codprod = orden.codprod) ON cliente.rif = orden.rif Where (orden.entregado)=false and (orden.n_orden) = " + Form7.Text21.Text
 Data1.Refresh
 iva = Data2.Recordset("iva")
MSFlexGrid1.Cols = 4
MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Modelo"
MSFlexGrid1.TextMatrix(0, 2) = "Precio Unit."
MSFlexGrid1.TextMatrix(0, 3) = "Diferencia"

MSFlexGrid1.ColWidth(1) = 5200
MSFlexGrid1.ColWidth(0) = 900
End If
End If
End Sub





Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
Unload Me
Form7.Text22.SetFocus
End If

End Sub

Private Sub MSFlexGrid1_DblClick()
If Text7.Text = 1 Then
If MSFlexGrid1.Text <> "" Then
MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Modelo"
MSFlexGrid1.TextMatrix(0, 2) = "Precio Unit."
MSFlexGrid1.ColWidth(1) = 5200
MSFlexGrid1.ColWidth(0) = 900
Text6.Text = Val(MSFlexGrid1.Text)
If Text6.Text = "" Then
j = MsgBox("Debe Hacer Dobleclic sobre la Celda del Producto")
End If

Text9.SetFocus

End If
End If
End Sub


Private Sub MSFlexGrid1_KeyPress(KeyAscii As Integer)
If Text7.Text = 1 Then
If KeyAscii = 27 Then
Unload Me
Form7.Text22.SetFocus
End If
If KeyAscii = 13 Then
If MSFlexGrid1.Text <> "" Then
MSFlexGrid1.TextMatrix(0, 0) = "Codigo"
MSFlexGrid1.TextMatrix(0, 1) = "Modelo"
MSFlexGrid1.TextMatrix(0, 2) = "Precio Unit."
MSFlexGrid1.ColWidth(1) = 5200
MSFlexGrid1.ColWidth(0) = 900
Text6.Text = Val(MSFlexGrid1.Text)
If Text6.Text = "" Then
j = MsgBox("Debe Hacer Dobleclic ó Enter sobre la Celda del Producto")
Else
Text9.SetFocus
End If
End If
End If
End If
End Sub

Private Sub Text9_Change()
If Not IsNumeric(Text9.Text) Then
Text9.Text = ""
End If

End Sub

Private Sub Text9_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
 Unload Me
 Form7.Text22.SetFocus
End If


If KeyAscii = 13 Then
 If Form7.Text21.Text = "" Then
  If (Text9.Text <> "") And (Text6.Text <> "") Then
   X = "codprod=" + Text6.Text + ""
   Form7.Data1.Recordset.FindFirst X
   If Not (Form7.Data1.Recordset.NoMatch) Then
    Form7.Text7.Text = Val(Form7.Text7.Text) + 1
    F = Val(Form7.Text7.Text)
    Form7.MSFlexGrid1.Rows = F + 6
    A = Val(Form7.Text7.Text) + 2
    b = Val(Form7.Text7.Text) + 3
    c = Val(Form7.Text7.Text) + 4
    d = A - 1

    Form7.MSFlexGrid1.TextMatrix(d, 3) = ""
    Form7.MSFlexGrid1.TextMatrix(d, 4) = ""
    Form7.MSFlexGrid1.TextMatrix(A, 3) = "SubTotal"
    Form7.MSFlexGrid1.TextMatrix(b, 3) = "IVA"
    Form7.MSFlexGrid1.TextMatrix(c, 3) = "Total Bs."

    If Form7.Text23.Text = 1 Then
     subt = 0
     subtotal = 0
     tot = 0
    End If
    'Text3.Text = (Form7.Text5.Text)
    Form7.MSFlexGrid1.TextMatrix(F, 0) = Form7.Data1.Recordset("codprod")
    Form7.MSFlexGrid1.TextMatrix(F, 1) = Form7.Data1.Recordset("modprod")

    t = 1000
    Form7.Data6.Recordset.MoveFirst

    For I = 1 To t

     If Form7.Data6.Recordset("codprod") = Text6.Text Then
      If Form7.Data6.Recordset("rif") = Form7.Text1.Text Then
       Form7.MSFlexGrid1.TextMatrix(F, 2) = Form7.Data6.Recordset("precio")
       Form7.MSFlexGrid1.TextMatrix(F, 3) = Text9.Text
       Text1.Text = CSng(Form7.Data6.Recordset("precio"))
       subt = CSng(Text9.Text) * CSng(Form7.Data6.Recordset("precio"))
       subtotal = CSng((subt) + (subtotal))
       'Form7.Text5.Text = CDbl(Text3.Text)

       Form7.Text11.Text = CSng(subtotal)


       Form7.MSFlexGrid1.TextMatrix(F, 4) = (CSng(Form7.MSFlexGrid1.TextMatrix(F, 3)) * CSng(Form7.MSFlexGrid1.TextMatrix(F, 2)))
       Form7.MSFlexGrid1.TextMatrix(A, 4) = CSng(subtotal)
       Form7.MSFlexGrid1.TextMatrix(b, 4) = (CSng(CSng(Form7.MSFlexGrid1.TextMatrix(A, 4)) * iva) / 100)

       tot = CSng(subtotal + CSng(Form7.MSFlexGrid1.TextMatrix(b, 4)))

       Form7.MSFlexGrid1.TextMatrix(c, 4) = CSng(tot)
       Form7.Text17.Text = CSng(CSng(Form7.MSFlexGrid1.TextMatrix(b, 4)) + CSng(Form7.MSFlexGrid1.TextMatrix(A, 4)))
       Form7.Text23.Text = 0

       Form7.agregar.Visible = True
       Form7.agregar.Enabled = True
       Form7.Refresh
       Form7.Text18.Text = Val(A)
       Text6.Text = ""
       Text9.Text = ""
       MSFlexGrid1.SetFocus
       I = t
      Else
       I = I + 1
       Form7.Data6.Recordset.MoveNext
      End If
     Else
      I = I + 1
      Form7.Data6.Recordset.MoveNext
     End If
    Next I
   End If
  End If
 Else
  If (Text9.Text <> "") And (Text6.Text <> "") Then
   X = "codprod=" + Text6.Text + ""
   Form7.Data1.Recordset.FindFirst X
   If Not (Form7.Data1.Recordset.NoMatch) Then
    Form7.Text7.Text = Val(Form7.Text7.Text) + 1
    F = Val(Form7.Text7.Text)
    Form7.MSFlexGrid1.Rows = F + 6
    A = Val(Form7.Text7.Text) + 2
    b = Val(Form7.Text7.Text) + 3
    c = Val(Form7.Text7.Text) + 4
    d = A - 1

    Form7.MSFlexGrid1.TextMatrix(d, 3) = ""
    Form7.MSFlexGrid1.TextMatrix(d, 4) = ""
    Form7.MSFlexGrid1.TextMatrix(A, 3) = "SubTotal"
    Form7.MSFlexGrid1.TextMatrix(b, 3) = "IVA"
    Form7.MSFlexGrid1.TextMatrix(c, 3) = "Total Bs."

    If Form7.Text23.Text = 1 Then
     subt = 0
     subtotal = 0
     tot = 0
    End If
    'Text3.Text = (Form7.Text5.Text)
    Form7.MSFlexGrid1.TextMatrix(F, 0) = Form7.Data1.Recordset("codprod")
    Form7.MSFlexGrid1.TextMatrix(F, 1) = Form7.Data1.Recordset("modprod")

    t = 1000
    Data3.Recordset.MoveFirst

    For I = 1 To t
     If Data3.Recordset("N_ORDEN") = Form7.Text21.Text Then
     If Data3.Recordset("codprod") = Text6.Text Then
      If Data3.Recordset("rif") = Form7.Text1.Text Then
       Form7.MSFlexGrid1.TextMatrix(F, 2) = Data3.Recordset("precio")
       Form7.MSFlexGrid1.TextMatrix(F, 3) = Text9.Text
       Text1.Text = CSng(Data3.Recordset("precio"))
       subt = CSng(Text9.Text) * CSng(Data3.Recordset("precio"))
       subtotal = CSng((subt) + (subtotal))
       'Form7.Text5.Text = CDbl(Text3.Text)

       Form7.Text11.Text = CSng(subtotal)


       Form7.MSFlexGrid1.TextMatrix(F, 4) = (CSng(Form7.MSFlexGrid1.TextMatrix(F, 3)) * CSng(Form7.MSFlexGrid1.TextMatrix(F, 2)))
       Form7.MSFlexGrid1.TextMatrix(A, 4) = CSng(subtotal)
       Form7.MSFlexGrid1.TextMatrix(b, 4) = (CSng(CSng(Form7.MSFlexGrid1.TextMatrix(A, 4)) * iva) / 100)

       tot = CSng(CSng(subtotal) + CSng(Form7.MSFlexGrid1.TextMatrix(b, 4)))

       Form7.MSFlexGrid1.TextMatrix(c, 4) = CSng(tot)
       Form7.Text17.Text = CSng(Form7.MSFlexGrid1.TextMatrix(b, 4)) + CSng(Form7.MSFlexGrid1.TextMatrix(A, 4))
       Form7.Text23.Text = 0

       Form7.agregar.Visible = True
       Form7.agregar.Enabled = True
       Form7.Refresh
       Form7.Text18.Text = Val(A)
       Text6.Text = ""
       Text9.Text = ""
       MSFlexGrid1.SetFocus
       I = t
      Else
       I = I + 1
       Data3.Recordset.MoveNext
      End If
     Else
      I = I + 1
      Data3.Recordset.MoveNext
     End If
     Else
      I = I + 1
      Data3.Recordset.MoveNext
     End If
    Next I
   End If
  End If

 End If
 VALORCONV = CVar(tot)
 Form7.Text22.Text = Numlet(CCur(VALORCONV))
 
End If
 
End Sub

Private Sub Form_Load()

A = Val(Form7.Text7.Text) + 2
b = Val(Form7.Text7.Text) + 3
c = Val(Form7.Text7.Text) + 4
d = A - 1
End Sub


