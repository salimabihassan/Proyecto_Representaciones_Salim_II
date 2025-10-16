VERSION 5.00
Begin VB.Form Form6 
   Caption         =   "Menú Principal"
   ClientHeight    =   8325
   ClientLeft      =   2475
   ClientTop       =   2670
   ClientWidth     =   11955
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Palatino Linotype"
      Size            =   9.75
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form6"
   MaxButton       =   0   'False
   Picture         =   "Salir.frx":0000
   ScaleHeight     =   8325
   ScaleWidth      =   11955
   StartUpPosition =   2  'CenterScreen
   Begin VB.Menu ar 
      Caption         =   "Archivo"
      Begin VB.Menu arcli 
         Caption         =   "Cliente"
      End
      Begin VB.Menu arprov 
         Caption         =   "Proveedor"
      End
      Begin VB.Menu artra 
         Caption         =   "Trabajador"
         Begin VB.Menu artraing 
            Caption         =   "Ingreso y Cambio de Salario"
         End
         Begin VB.Menu artrabegre 
            Caption         =   "Egreso"
         End
         Begin VB.Menu artrabpres 
            Caption         =   "Prestamo"
         End
      End
      Begin VB.Menu arpro 
         Caption         =   "Producto"
         Begin VB.Menu arprod 
            Caption         =   "Producto Venta"
         End
         Begin VB.Menu arprodcomp 
            Caption         =   "Producto Compra"
         End
      End
      Begin VB.Menu arorde 
         Caption         =   "Orden de Compras Cliente"
         Begin VB.Menu arorden 
            Caption         =   "Introducir Nueva Orden de Compra"
         End
         Begin VB.Menu proanulorden 
            Caption         =   "Anular Orden de Compras"
         End
      End
      Begin VB.Menu orcompprov 
         Caption         =   "Orden de Compra a Proveedores"
         Begin VB.Menu orden 
            Caption         =   "Nueva Orden de Compra."
         End
      End
   End
   Begin VB.Menu pro 
      Caption         =   "Proceso"
      Begin VB.Menu proven 
         Caption         =   "Facturar Venta"
      End
      Begin VB.Menu anufact 
         Caption         =   "Anular Factura"
      End
      Begin VB.Menu proret 
         Caption         =   "Retención"
      End
      Begin VB.Menu pronomi 
         Caption         =   "Nómina"
         Begin VB.Menu proasiste 
            Caption         =   "Asistencia Diaria"
         End
         Begin VB.Menu propago 
            Caption         =   "Pago de Sueldo"
         End
         Begin VB.Menu probonoalimen 
            Caption         =   "Pago de Bono Alimenticio"
         End
      End
   End
   Begin VB.Menu cons 
      Caption         =   "Consultas"
      Begin VB.Menu conscli 
         Caption         =   "Cliente"
         Begin VB.Menu consclirif 
            Caption         =   "Por Rif"
         End
         Begin VB.Menu consclinom 
            Caption         =   "Por Nombre"
         End
      End
      Begin VB.Menu conno 
         Caption         =   "Nómina"
         Begin VB.Menu connotrabact 
            Caption         =   "Trabajadores Activos"
         End
         Begin VB.Menu conprestact 
            Caption         =   "Prestamos Activos"
         End
      End
      Begin VB.Menu fact 
         Caption         =   "Facturas"
         Begin VB.Menu Consclifac 
            Caption         =   "Facturas Por Cliente"
         End
         Begin VB.Menu Conventaxfecha 
            Caption         =   "Ventas por Fecha"
         End
         Begin VB.Menu convenxfechacli 
            Caption         =   "Ventas por Fecha y Cliente"
         End
         Begin VB.Menu factanuladaxfecha 
            Caption         =   "Facturas Anuladas por Fecha"
         End
         Begin VB.Menu concantfecha 
            Caption         =   "Cantidades Entregadas por Fecha"
         End
      End
      Begin VB.Menu ord 
         Caption         =   "Orden"
         Begin VB.Menu conorcom 
            Caption         =   "Consulta de Orden de Compra"
         End
         Begin VB.Menu conorden 
            Caption         =   "Consulta de Cantidades entregadas por Nº de Orden"
         End
         Begin VB.Menu confalor 
            Caption         =   "Consulta de Cantidades Faltantes por cada Orden"
         End
         Begin VB.Menu orcan 
            Caption         =   "Cantidades Faltantes de todas las Ordenes"
         End
      End
      Begin VB.Menu conret 
         Caption         =   "Retención"
         Begin VB.Menu conretimp 
            Caption         =   "Consulta de Retención(Volver a Imprimir una Retención)"
         End
      End
   End
   Begin VB.Menu man 
      Caption         =   "Mantenimiento"
      Begin VB.Menu maniva 
         Caption         =   "Cambio del Porcentaje de Iva"
      End
      Begin VB.Menu manresp 
         Caption         =   "Respaldar la Base de Datos"
      End
      Begin VB.Menu manhoras 
         Caption         =   "Horas Laborables al Dia"
      End
   End
   Begin VB.Menu Sa 
      Caption         =   "Salir"
   End
End
Attribute VB_Name = "Form6"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub anufact_Click()
Form19.Show
End Sub

Private Sub arcli_Click()
Form1.Show
End Sub

Private Sub arorden_Click()
Form24.Show
End Sub

Private Sub arprod_Click()
Form2.Show
End Sub

Private Sub arprodcomp_Click()
Form54.Show
End Sub

Private Sub arprov_Click()
Form35.Show
End Sub

Private Sub caror_Click()
Form27.Show
End Sub



Private Sub artrabegre_Click()
Form46.Show
End Sub

Private Sub artrabpres_Click()
Form50.Show
End Sub

Private Sub artraing_Click()
Form40.Show
End Sub

Private Sub concantfecha_Click()
Form38.Show
End Sub

Private Sub confalor_Click()
Form26.Show
End Sub

Private Sub connotrabact_Click()
Form44.Show
End Sub

Private Sub conorcom_Click()
Form29.Show
End Sub

Private Sub conorden_Click()
Form16.Show
End Sub

Private Sub conprestact_Click()
Form60.Show
End Sub

Private Sub conretimp_Click()
Form37.Show
End Sub

Private Sub Consclifac_Click()
Form11.Show
End Sub

Private Sub consclinom_Click()
Form13.Show
End Sub

Private Sub consclirif_Click()
Form9.Show
End Sub

Private Sub Conventaxfecha_Click()
Form22.Show
End Sub

Private Sub convenxfechacli_Click()
Form59.Show
End Sub

Private Sub factanuladaxfecha_Click()
form20.Show
End Sub


Private Sub manhoras_Click()
Form58.Show
End Sub

Private Sub maniva_Click()
Form32.Show
End Sub

Private Sub manresp_Click()
Form14.Show
End Sub

Private Sub orcan_Click()
Form31.Show
End Sub

Private Sub orden_Click()
Form52.Show
End Sub

Private Sub proanulorden_Click()
Form47.Show
End Sub

Private Sub proasiste_Click()
Form41.Show
End Sub

Private Sub probonoalimen_Click()
Form48.Show
End Sub

Private Sub propago_Click()
Form42.Show
End Sub

Private Sub proret_Click()
Form34.Show
End Sub

Private Sub proven_Click()
Form7.Show
End Sub

Private Sub Sa_Click()
End
 FileCopy "C:\proyecto representaciones salim ii\facturacionconv.mdb", "d:\RESPALDO\facturacionconv.mdb"
 FileCopy "C:\proyecto representaciones salim ii\retencioncov.mdb", "d:\RESPALDO\retencioncov.mdb"
 FileCopy "C:\proyecto representaciones salim ii\nominacov.mdb", "d:\RESPALDO\nominacov.mdb"

End Sub
