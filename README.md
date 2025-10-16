# 🏢 Sistema de Facturación - Representaciones Salim II C.A.

## 📋 Descripción General

Sistema integral de gestión empresarial desarrollado en **Visual Basic 6.0** para la empresa "Representaciones Salim II C.A.". Es una solución ERP completa que maneja facturación, inventarios, recursos humanos, contabilidad y proveedores.

**Versión:** 1.0  
**Empresa:** Representaciones Salim II C.A.  
**Tecnología:** Visual Basic 6.0 + Microsoft Access  
**Tamaño del proyecto:** ~251 MB (236 archivos) - *Optimizado para repositorio*  
**Formularios:** 67 pantallas principales  

---

## ⚡ Características Principales

### 🛒 **Módulo de Ventas y Facturación**
- ✅ Facturación completa con IVA
- ✅ Anulación de facturas
- ✅ Consultas de ventas por fecha y cliente
- ✅ Reportes detallados de facturación
- ✅ Control de facturas anuladas

### 👥 **Gestión de Clientes**
- ✅ Registro completo de clientes (RIF, nombre, dirección, teléfono)
- ✅ Búsqueda por RIF y nombre
- ✅ Precios diferenciados por cliente
- ✅ Historial de compras por cliente

### 📦 **Gestión de Productos e Inventario**
- ✅ Catálogo completo de productos
- ✅ Control de precios y modelos
- ✅ Cambio masivo de precios por cliente
- ✅ Lista de precios personalizada

### 📋 **Órdenes de Compra**
- ✅ Creación y gestión de órdenes
- ✅ Control de cantidades pedidas vs entregadas
- ✅ Seguimiento de cantidades faltantes
- ✅ Anulación de órdenes
- ✅ Reportes de órdenes pendientes

### 🏭 **Gestión de Proveedores**
- ✅ Registro de proveedores
- ✅ Órdenes de compra a proveedores
- ✅ Búsqueda de empresas proveedoras
- ✅ Control de compras

### 👨‍💼 **Módulo de Recursos Humanos**
- ✅ Gestión completa de trabajadores
- ✅ Control de asistencia con calendario
- ✅ Cálculo automático de salarios
- ✅ Control de horas trabajadas
- ✅ Gestión de préstamos a empleados
- ✅ Pagos de bonos alimenticios
- ✅ Reportes de nómina
- ✅ Egresos de trabajadores

### 💼 **Módulo Contable-Fiscal**
- ✅ Cálculo automático de IVA
- ✅ Gestión de retenciones fiscales
- ✅ Reportes fiscales y contables
- ✅ Consulta de retenciones

### 🛠️ **Utilidades del Sistema**
- ✅ Sistema de respaldos automáticos
- ✅ Reportes con Crystal Reports 9
- ✅ Múltiples bases de datos integradas
- ✅ Interfaz gráfica intuitiva

---

## 🗄️ Estructura de Bases de Datos

El sistema utiliza múltiples bases de datos Microsoft Access (.mdb):

| Base de Datos | Propósito | Tamaño Aprox. |
|---------------|-----------|---------------|
| `facturacionconv.mdb` | Datos principales de facturación, clientes, productos | ~3.2 MB |
| `retencioncov.mdb` | Información de retenciones fiscales | ~293 KB |
| `nominacov.mdb` | Datos de nómina y recursos humanos | ~936 KB |
| `orden.mdb` | Gestión de órdenes de compra | ~528 KB |
| `facturacion.mdb` | Base de datos secundaria de facturación | ~1.3 MB |
| `retencion.mdb` | Retenciones (versión alternativa) | ~471 KB |
| `nomina.mdb` | Nómina (versión alternativa) | ~528 KB |
| `ordenconv.mdb` | Órdenes convertidas | ~143 KB |

---

## 🔧 Requerimientos del Sistema

### ⚠️ **Importante: Compatibilidad**
Este sistema fue desarrollado para Windows XP/7 con Visual Basic 6.0. **NO funciona directamente en Windows 10/11** sin configuraciones especiales.

### 📋 **Requerimientos Mínimos (Sistema Original)**
- **Sistema Operativo:** Windows XP SP3 / Windows 7
- **Procesador:** Pentium III 500 MHz o superior
- **Memoria RAM:** 512 MB mínimo, 1 GB recomendado
- **Espacio en disco:** 2 GB libres
- **Resolución:** 1024x768 mínimo

### 📚 **Dependencias y Librerías Requeridas**

#### **Visual Basic 6.0 Runtime**
```
- Visual Basic 6.0 Runtime Library
- MSVBVM60.DLL
- OLEAUT32.DLL
- OLEPRO32.DLL
```

#### **Controles ActiveX**
```
- DBLIST32.OCX (Database List Control)
- MSFLXGRD.OCX (Microsoft FlexGrid Control)
- MSDATGRD.OCX (Microsoft DataGrid Control)
- MSDATLST.OCX (Microsoft DataList Control)
- DBGRID32.OCX (Microsoft Data Bound Grid)
- MSMASK32.OCX (Microsoft Masked Edit Control)
- MSCAL.OCX (Microsoft Calendar Control)
```

#### **Librerías de Acceso a Datos**
```
- DAO350.DLL (Microsoft DAO 3.51 Object Library)
- MSADO25.TLB (Microsoft ActiveX Data Objects 2.5)
- MSDERUN.DLL (Microsoft Data Environment)
- MSDBRPTR.DLL (Microsoft Data Report Designer)
- MSSTDFMT.DLL (Microsoft Data Formatting Object Library)
```

#### **Crystal Reports 9**
```
- craxdrt9.dll (Crystal Reports 9 ActiveX Designer Runtime)
- craxddrt9.dll (Crystal Reports 9 ActiveX Designer Design Runtime)
- crviewer9.dll (Crystal Reports Viewer 9)
```

---

## 🚀 Instalación y Configuración

### 📋 **Opción 1: Máquina Virtual (Recomendado)**

1. **Crear VM con Windows XP SP3 o Windows 7**
2. **Instalar Visual Basic 6.0 Runtime**
3. **Registrar controles ActiveX:**
   ```cmd
   regsvr32 DBLIST32.OCX
   regsvr32 MSFLXGRD.OCX
   regsvr32 MSDATGRD.OCX
   regsvr32 MSDATLST.OCX
   regsvr32 DBGRID32.OCX
   regsvr32 MSMASK32.OCX
   regsvr32 MSCAL.OCX
   ```
4. **Instalar Crystal Reports 9**
5. **Copiar carpeta del proyecto completa**
6. **Ejecutar `facturacion.exe`**

### 📋 **Opción 2: Windows 10/11 (Experimental)**

⚠️ **Advertencia:** Método complejo, no garantizado

1. **Instalar Visual Basic 6.0 Runtime**
2. **Descargar e instalar controles ActiveX legacy**
3. **Configurar modo de compatibilidad:**
   - Clic derecho en `facturacion.exe`
   - Propiedades → Compatibilidad
   - Modo Windows XP Service Pack 3
   - Ejecutar como administrador
4. **Instalar Microsoft Access Database Engine**
5. **Registrar librerías manualmente**

### 📋 **Opción 3: Modernización (Recomendado a Largo Plazo)**
- Migrar a tecnología moderna (.NET, C#, etc.)
- Conservar la lógica de negocio
- Actualizar base de datos a SQL Server/MySQL
- Crear interfaz web moderna

---

## 📁 Estructura del Proyecto

```
Proyecto Representaciones Salim II/
├── 📄 facturacion.exe          # Ejecutable principal
├── 📄 Facturación.vbp          # Archivo proyecto VB6
├── 📄 Facturación.vbw          # Workspace VB6
├── 🗄️ Bases de Datos/
│   ├── facturacionconv.mdb     # BD principal
│   ├── retencioncov.mdb        # Retenciones
│   ├── nominacov.mdb           # Nómina
│   └── orden.mdb               # Órdenes
├── 📋 Formularios (.frm)/
│   ├── venta.frm               # Módulo ventas
│   ├── Cliente.frm             # Gestión clientes
│   ├── Producto.frm            # Catálogo productos
│   ├── Trabajador.frm          # RRHH
│   └── ... (67 formularios)
├── 📊 Reportes (.rpt)/
│   ├── report factura.rpt
│   ├── Report nomina.rpt
│   └── ... (múltiples reportes)
├── 🖼️ Recursos/
│   ├── imagenes/               # Imágenes del sistema
│   ├── *.bmp, *.jpg            # Recursos visuales
│   └── *.frx                   # Recursos de formularios
└── 📝 Crystal Reports/
    ├── *.DCA, *.Dsr, *.dsx     # Reportes Crystal
    └── CrystalReport*.Dsr      # Diseños de reportes
```

---

## 🎯 Funcionalidades Detalladas

### 💰 **Sistema de Facturación**
- Facturación con cálculo automático de IVA
- Soporte para múltiples tipos de pago (contado/crédito)
- Impresión de facturas con formato profesional
- Control de numeración automática
- Anulación controlada de facturas

### 📊 **Reportes Disponibles**
- Reporte de clientes
- Facturas por cliente y fecha
- Ventas por período
- Cantidades faltantes en órdenes
- Cantidades entregadas por fecha
- Reportes de nómina
- Estados de cuenta
- Reportes fiscales (retenciones)

### 🔍 **Sistema de Consultas**
- Búsqueda avanzada de clientes
- Consulta de facturas por múltiples criterios
- Seguimiento de órdenes de compra
- Consulta de inventarios
- Reportes de asistencia laboral

---

## 🛡️ Seguridad y Respaldos

El sistema incluye:
- ✅ Sistema de respaldos automáticos a múltiples ubicaciones
- ✅ Respaldo en disquetes (A:), disco duro (D:, J:)
- ✅ Control de integridad de datos
- ✅ Logs de operaciones críticas

---

## 📞 Soporte y Mantenimiento



### 🐛 **Problemas Conocidos**
- Incompatibilidad con Windows 10/11 sin configuración especial
- Dependencia de Crystal Reports 9 (descontinuado)
- Controles ActiveX legacy pueden requerir registro manual
- Archivos temporales VB*.tmp se generan durante ejecución

### 🔧 **Solución de Problemas Comunes**

**Error "Componente no registrado":**
```cmd
regsvr32 /s nombrecontrol.ocx
```

**Error de base de datos:**
- Verificar permisos de escritura en carpeta del proyecto
- Comprobar que bases de datos no estén bloqueadas

**Error Crystal Reports:**
- Instalar Crystal Reports Runtime 9
- Verificar rutas de librerías en system32

---

## 🧹 Optimización del Proyecto

Este repositorio ha sido optimizado para reducir su tamaño eliminando archivos innecesarios:

### ✅ **Archivos Eliminados (Reducción: 83%)**
- **Archivos .OBJ** (~1,248 MB) - Archivos de compilación temporal de Visual Basic
- **Archivos VB*.tmp** (~1 MB) - Archivos temporales del IDE
- **Archivos .log** (~2 KB) - Logs de depuración
- **facturacion.suo** - Configuración personal de Visual Studio
- **retencioncov.ldb** - Archivo de bloqueo de base de datos

### 📁 **Archivos Conservados (Esenciales)**
- ✅ Código fuente (.frm, .vbp, .vbw)
- ✅ Bases de datos (.mdb)
- ✅ Reportes Crystal Reports
- ✅ Recursos visuales (.frx, imágenes)
- ✅ Ejecutable principal (facturacion.exe)

**Resultado:** Proyecto reducido de **1,500 MB** a **251 MB** sin perder funcionalidad.

---

## 📈 Estadísticas del Proyecto

- **Líneas de código:** ~50,000+ líneas estimadas
- **Formularios:** 67 pantallas
- **Reportes:** 15+ reportes Crystal
- **Bases de datos:** 8 archivos .mdb
- **Tablas estimadas:** 50+ tablas
- **Años de desarrollo:** Aproximadamente 2-3 años
- **Tamaño total:** 251 MB *(optimizado para repositorio)*
- **Reducción de tamaño:** 83% *(eliminados archivos de compilación y temporales)*

---

## 🔮 Futuro del Proyecto

### 💡 **Opciones de Modernización**
1. **Migración a .NET:** Convertir a C# con Windows Forms o WPF
2. **Aplicación Web:** Desarrollo en ASP.NET Core + SQL Server
3. **Aplicación Móvil:** Xamarin o React Native para funciones básicas
4. **Cloud:** Migración a Azure o AWS con base de datos en la nube

### 🎯 **Beneficios de Modernizar**
- ✅ Compatibilidad con sistemas operativos actuales
- ✅ Acceso desde múltiples dispositivos
- ✅ Mejor seguridad y respaldos
- ✅ Integración con APIs modernas
- ✅ Interfaz más amigable y responsive

---

## 📜 Licencia

Este proyecto fue desarrollado para uso interno de **Representaciones Salim II C.A.**

---

## 🤝 Contribuciones

Para mantener o modernizar este sistema:

1. **Fork** el repositorio
2. **Analizar** la lógica de negocio existente
3. **Documentar** procesos antes de modificar
4. **Respaldar** bases de datos antes de cambios
5. **Probar** exhaustivamente cualquier modificación

---

## 📞 Contacto

Para consultas sobre el sistema o proceso de modernización, contactar al administrador del repositorio.

---

**⭐ Si este proyecto te resulta útil para aprender sobre sistemas legacy o como referencia para modernización, no olvides darle una estrella!**
