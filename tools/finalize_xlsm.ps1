$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $PSScriptRoot
$xlsx = Join-Path $root "Tienda_Ropa_Propuesta.xlsx"
$xlsm = Join-Path $root "Tienda_Ropa_Propuesta.xlsm"
$bas  = Join-Path $PSScriptRoot "modPOS.bas"

if (-not (Test-Path -LiteralPath $xlsx)) { throw "No existe $xlsx" }
if (-not (Test-Path -LiteralPath $bas))  { throw "No existe $bas" }
if (Test-Path -LiteralPath $xlsm) { Remove-Item -LiteralPath $xlsm -Force }

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$excel.AutomationSecurity = 1

try {
    $wb = $excel.Workbooks.Open($xlsx)
    $wsModel = $wb.Worksheets.Item("12_Modelo")

    $wb.VBProject.VBComponents.Import($bas) | Out-Null
    Write-Output "VBA: modulo modPOS importado"

    $src = $wb.Worksheets.Item("08_Ventas").ListObjects.Item("Ventas").Range
    $pc = $wb.PivotCaches().Create(1, $src)

    function Set-DataField($pt, $field, $fmt) {
        $df = $pt.PivotFields($field)
        $df.Orientation = 4
        $df.Function = -4157
        $df.NumberFormat = $fmt
    }

    $ptMes = $pc.CreatePivotTable($wsModel.Range("A34"), "ptMes")
    $ptMes.PivotFields("Mes").Orientation = 1
    Set-DataField $ptMes "Importe" '$#,##0.00'
    Set-DataField $ptMes "Cantidad" '#,##0'
    Write-Output "Pivote: ptMes en A34"

    $ptCat = $pc.CreatePivotTable($wsModel.Range("A50"), "ptCategoria")
    $ptCat.PivotFields("Categoria").Orientation = 1
    Set-DataField $ptCat "Importe" '$#,##0.00'
    Set-DataField $ptCat "Cantidad" '#,##0'
    Write-Output "Pivote: ptCategoria en A50"

    $ptVen = $pc.CreatePivotTable($wsModel.Range("A66"), "ptVendedor")
    $ptVen.PivotFields("NombreVendedor").Orientation = 1
    Set-DataField $ptVen "Importe" '$#,##0.00'
    Set-DataField $ptVen "Cantidad" '#,##0'
    Write-Output "Pivote: ptVendedor en A66"

    $ptProd = $pc.CreatePivotTable($wsModel.Range("A82"), "ptProductos")
    $ptProd.PivotFields("NombreProducto").Orientation = 1
    Set-DataField $ptProd "Importe" '$#,##0.00'
    Set-DataField $ptProd "Cantidad" '#,##0'
    Write-Output "Pivote: ptProductos en A82"

    try {
        $sc = $wb.SlicerCaches.Add2($ptMes, "Categoria")
        $sc.Slicers.Add($wsModel, [System.Reflection.Missing]::Value, "Categoria", "Categoría", 34, 200, 160, 120) | Out-Null
        Write-Output "Segmentacion: Categoria en H34"
    } catch {
        Write-Output ("Aviso: no se pudo crear la segmentacion: " + $_.Exception.Message)
    }

    $wsCaja = $wb.Worksheets.Item("10_Caja")
    $buttons = $wsCaja.Buttons()
    for ($i = 1; $i -le $buttons.Count; $i++) {
        $b = $buttons.Item($i)
        Write-Output ("Boton {0}: {1}" -f $b.Caption, $b.OnAction)
    }

    $wb.SaveAs($xlsm, 52)
    Write-Output "Guardado: $xlsm"
    $wb.Close($false)
} finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
