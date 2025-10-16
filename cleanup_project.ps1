# Script de Limpieza - Sistema Facturación Salim II
# Este script elimina archivos innecesarios para reducir el peso del proyecto

Write-Host "🧹 Iniciando limpieza del proyecto..." -ForegroundColor Green
Write-Host ""

$projectPath = "c:\Proyecto Representaciones Salim II"
$totalSaved = 0

# Función para calcular tamaño y eliminar archivos
function Remove-FilesAndCalculateSize {
    param(
        [string]$Pattern,
        [string]$Description
    )
    
    $files = Get-ChildItem $projectPath -Filter $Pattern -ErrorAction SilentlyContinue
    if ($files) {
        $size = ($files | Measure-Object -Property Length -Sum).Sum
        $sizeMB = [math]::Round($size / 1MB, 2)
        $count = $files.Count
        
        Write-Host "🗑️  Eliminando $Description..." -ForegroundColor Yellow
        Write-Host "   Archivos: $count | Tamaño: $sizeMB MB" -ForegroundColor Cyan
        
        $files | Remove-Item -Force
        return $size
    }
    return 0
}

try {
    # 1. Eliminar archivos .OBJ (compilación)
    Write-Host "1️⃣ Archivos de compilación (.OBJ):"
    $saved = Remove-FilesAndCalculateSize "*.OBJ" "archivos de compilación .OBJ"
    $totalSaved += $saved

    # 2. Eliminar archivos temporales VB
    Write-Host "`n2️⃣ Archivos temporales de Visual Basic:"
    $saved = Remove-FilesAndCalculateSize "VB*.tmp" "archivos temporales VB*.tmp"
    $totalSaved += $saved

    # 3. Eliminar archivos de log
    Write-Host "`n3️⃣ Archivos de log:"
    $saved = Remove-FilesAndCalculateSize "*.log" "archivos de log"
    $totalSaved += $saved

    # 4. Eliminar archivos de configuración de usuario
    Write-Host "`n4️⃣ Archivos de configuración de usuario:"
    $saved = Remove-FilesAndCalculateSize "*.suo" "archivos de configuración Visual Studio"
    $totalSaved += $saved
    $saved = Remove-FilesAndCalculateSize "*.ldb" "archivos de bloqueo de base de datos"
    $totalSaved += $saved

    # Resumen final
    $totalSavedMB = [math]::Round($totalSaved / 1MB, 2)
    Write-Host "`n✅ LIMPIEZA COMPLETADA" -ForegroundColor Green
    Write-Host "📊 Espacio liberado: $totalSavedMB MB" -ForegroundColor Green
    
    # Calcular nuevo tamaño del proyecto
    $newSize = (Get-ChildItem $projectPath -Recurse | Measure-Object -Property Length -Sum).Sum
    $newSizeMB = [math]::Round($newSize / 1MB, 2)
    Write-Host "📁 Nuevo tamaño del proyecto: $newSizeMB MB" -ForegroundColor Green
    
    $reduction = [math]::Round(($totalSaved / ($newSize + $totalSaved)) * 100, 1)
    Write-Host "📉 Reducción del tamaño: $reduction%" -ForegroundColor Green

} catch {
    Write-Host "❌ Error durante la limpieza: $($_.Exception.Message)" -ForegroundColor Red
}

Write-Host "`n🎉 Proceso completado. El proyecto esta listo para el repositorio." -ForegroundColor Green