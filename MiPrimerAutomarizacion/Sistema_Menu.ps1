#Requires -Modules ImportExcel, PSSQLite

# ============================================================================
# SISTEMA PREMIUM DE CONTROL DE VENTAS
# Base de datos: Base_Ventas.db
# ============================================================================

$dbPath = Join-Path $PSScriptRoot "Base_Ventas.db"

# --- Inicializacion de la base de datos ---
function Initialize-Database {
    # Tabla de catalogo de productos
    Invoke-SqliteQuery -DataSource $dbPath -Query @"
CREATE TABLE IF NOT EXISTS catalogo_productos (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    producto TEXT NOT NULL UNIQUE,
    precio REAL NOT NULL
)
"@

    # Insertar productos por defecto si el catalogo esta vacio
    $existe = Invoke-SqliteQuery -DataSource $dbPath -Query "SELECT COUNT(*) AS cnt FROM catalogo_productos"
    if ($existe.cnt -eq 0) {
        $productos = @(
            @{producto="Pan dulce"; precio=15},
            @{producto="Concha"; precio=12},
            @{producto="Oreja"; precio=10},
            @{producto="Cuerno"; precio=18},
            @{producto="Gordita"; precio=8}
        )
        foreach ($p in $productos) {
            $esc = $p.producto -replace "'", "''"
            Invoke-SqliteQuery -DataSource $dbPath -Query "INSERT INTO catalogo_productos (producto, precio) VALUES ('$esc', $($p.precio))"
        }
    }

    # Tabla de registro de ventas
    Invoke-SqliteQuery -DataSource $dbPath -Query @"
CREATE TABLE IF NOT EXISTS registro_ventas (
    ID INTEGER PRIMARY KEY AUTOINCREMENT,
    Producto TEXT NOT NULL,
    Cantidad REAL NOT NULL,
    Precio REAL NOT NULL,
    Total REAL NOT NULL,
    Fecha DATE DEFAULT CURRENT_DATE
)
"@
}

# --- Menu principal ---
function Show-Menu {
    Clear-Host
    Write-Host ""
    Write-Host "   ============================================" -ForegroundColor Cyan
    Write-Host "   === SISTEMA PREMIUM DE CONTROL DE VENTAS ===" -ForegroundColor Cyan
    Write-Host "   ============================================" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "   1. Registrar Venta" -ForegroundColor White
    Write-Host "      (Captura cantidad y calcula total con precios de SQL)"
    Write-Host ""
    Write-Host "   2. Gestionar Catalogo" -ForegroundColor White
    Write-Host "      (Agregar productos o modificar precios en SQL)"
    Write-Host ""
    Write-Host "   3. Visualizar historial de ventas (SQL)" -ForegroundColor White
    Write-Host "      (Consulta todos los registros y suma total acumulada)"
    Write-Host ""
    Write-Host "   4. Consolidar Historial" -ForegroundColor White
    Write-Host "      (Fusionar hojas de Excel en un Reporte Maestro)"
    Write-Host ""
    Write-Host "   5. Salir del Sistema" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "   ============================================" -ForegroundColor Cyan
    Write-Host ""
}

# --- Opcion 1: Registrar venta ---
function Register-SQLVenta {
    $productos = Invoke-SqliteQuery -DataSource $dbPath -Query "SELECT id, producto, precio FROM catalogo_productos ORDER BY id"

    if ($productos.Count -eq 0) {
        Write-Host "   ERROR: El catalogo de productos esta vacio." -ForegroundColor Red
        return
    }

    Write-Host ""
    Write-Host "   --- Seleccione el producto ---" -ForegroundColor Cyan
    foreach ($p in $productos) {
        Write-Host "   $($p.id). $($p.producto) - `$ $($p.precio)" -ForegroundColor White
    }
    Write-Host ""

    $opcion = Read-Host "   Numero del producto"
    $seleccionado = $productos | Where-Object { $_.id -eq [int]$opcion }

    if (-not $seleccionado) {
        Write-Host "   Opcion no valida. Operacion cancelada." -ForegroundColor Red
        return
    }

    Write-Host ""
    Write-Host "   Producto: $($seleccionado.producto) | Precio: `$ $($seleccionado.precio)" -ForegroundColor Green
    Write-Host ""

    $cantidad = Read-Host "   Ingrese la cantidad"
    $cantidadNum = [double]$cantidad

    if ($cantidadNum -le 0) {
        Write-Host "   Cantidad invalida. Operacion cancelada." -ForegroundColor Red
        return
    }

    $total = $cantidadNum * $seleccionado.precio

    $productoEscaped = $seleccionado.producto -replace "'", "''"
    Invoke-SqliteQuery -DataSource $dbPath -Query "INSERT INTO registro_ventas (Producto, Cantidad, Precio, Total) VALUES ('$productoEscaped', $cantidadNum, $($seleccionado.precio), $total)"

    Write-Host ""
    Write-Host "   -------------------------------------------" -ForegroundColor DarkGray
    Write-Host "   Producto:  $($seleccionado.producto)" -ForegroundColor Yellow
    Write-Host "   Cantidad:  $cantidadNum" -ForegroundColor Yellow
    Write-Host "   Precio:    `$ $($seleccionado.precio)" -ForegroundColor Yellow
    Write-Host "   Total:     `$ $total" -ForegroundColor Yellow
    Write-Host "   -------------------------------------------" -ForegroundColor DarkGray
    Write-Host ""
    Write-Host "   Venta registrada con exito en SQL!" -ForegroundColor Green
}

# --- Opcion 2: Gestionar catalogo (submenu) ---
function Show-CatalogoMenu {
    Clear-Host
    Write-Host ""
    Write-Host "   --- GESTIONAR CATALOGO ---" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "   1. Agregar nuevo producto" -ForegroundColor White
    Write-Host "   2. Modificar precio de producto" -ForegroundColor White
    Write-Host "   3. Ver catalogo completo" -ForegroundColor White
    Write-Host "   4. Volver al menu principal" -ForegroundColor Yellow
    Write-Host ""
}

function Add-NewProduct {
    Write-Host ""
    $nuevoNombre = Read-Host "   Ingrese el nombre del nuevo producto"

    if ([string]::IsNullOrWhiteSpace($nuevoNombre)) {
        Write-Host "   Nombre invalido." -ForegroundColor Red
        return
    }

    $nuevoPrecio = Read-Host "   Ingrese el precio del producto"
    $nuevoPrecioNum = [double]$nuevoPrecio

    if ($nuevoPrecioNum -le 0) {
        Write-Host "   Precio invalido." -ForegroundColor Red
        return
    }

    $existe = Invoke-SqliteQuery -DataSource $dbPath -Query "SELECT COUNT(*) AS cnt FROM catalogo_productos WHERE producto = '$($nuevoNombre -replace "'", "''")'"
    if ($existe.cnt -gt 0) {
        Write-Host "   ERROR: Ya existe un producto con ese nombre." -ForegroundColor Red
        return
    }

    $esc = $nuevoNombre -replace "'", "''"
    Invoke-SqliteQuery -DataSource $dbPath -Query "INSERT INTO catalogo_productos (producto, precio) VALUES ('$esc', $nuevoPrecioNum)"

    Write-Host ""
    Write-Host "   Producto agregado: $nuevoNombre - `$ $nuevoPrecioNum" -ForegroundColor Green
}

function Modify-ProductPrice {
    $productos = Invoke-SqliteQuery -DataSource $dbPath -Query "SELECT id, producto, precio FROM catalogo_productos ORDER BY id"

    if ($productos.Count -eq 0) {
        Write-Host "   ERROR: El catalogo de productos esta vacio." -ForegroundColor Red
        return
    }

    Write-Host ""
    Write-Host "   --- Catalogo de productos ---" -ForegroundColor Cyan
    foreach ($p in $productos) {
        Write-Host "   $($p.id). $($p.producto) - `$ $($p.precio)" -ForegroundColor White
    }
    Write-Host ""

    $opcion = Read-Host "   Seleccione el producto a modificar"
    $seleccionado = $productos | Where-Object { $_.id -eq [int]$opcion }

    if (-not $seleccionado) {
        Write-Host "   Opcion no valida." -ForegroundColor Red
        return
    }

    Write-Host ""
    Write-Host "   Producto actual: $($seleccionado.producto) | Precio actual: `$ $($seleccionado.precio)" -ForegroundColor Yellow
    $nuevoPrecio = Read-Host "   Ingrese el nuevo precio"

    $nuevoPrecioNum = [double]$nuevoPrecio
    if ($nuevoPrecioNum -le 0) {
        Write-Host "   Precio invalido." -ForegroundColor Red
        return
    }

    Invoke-SqliteQuery -DataSource $dbPath -Query "UPDATE catalogo_productos SET precio = $nuevoPrecioNum WHERE id = $($seleccionado.id)"

    Write-Host ""
    Write-Host "   Precio actualizado: $($seleccionado.producto) -> `$ $nuevoPrecioNum" -ForegroundColor Green
}

function Show-Catalog {
    $productos = Invoke-SqliteQuery -DataSource $dbPath -Query "SELECT id, producto, precio FROM catalogo_productos ORDER BY id"

    Write-Host ""
    Write-Host "   --- CATALOGO COMPLETO ---" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "   ID   PRODUCTO          PRECIO" -ForegroundColor DarkGray
    Write-Host "   ---  ----------------  ------" -ForegroundColor DarkGray
    foreach ($p in $productos) {
        $id = $p.id.ToString().PadRight(5)
        $nom = $p.producto.PadRight(18)
        Write-Host "   $id`$$nom`$$($p.precio)" -ForegroundColor White
    }
    Write-Host ""
    Write-Host "   Total de productos: $($productos.Count)" -ForegroundColor Yellow
}

# --- Opcion 3: Visualizar historial de ventas ---
function Show-SalesHistory {
    $ventas = Invoke-SqliteQuery -DataSource $dbPath -Query "SELECT ID, Producto, Cantidad, Precio, Total, Fecha FROM registro_ventas ORDER BY ID"

    if ($ventas.Count -eq 0) {
        Write-Host ""
        Write-Host "   No hay ventas registradas en la base de datos." -ForegroundColor Yellow
        return
    }

    $sumaTotal = ($ventas | Measure-Object -Property Total -Sum).Sum

    Write-Host ""
    Write-Host "   --- HISTORIAL DE VENTAS REGISTRADAS ---" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "   ID    PRODUCTO          CANT   PRECIO    TOTAL     FECHA" -ForegroundColor DarkGray
    Write-Host "   ----  ----------------  -----  --------  --------  ----------" -ForegroundColor DarkGray

    foreach ($v in $ventas) {
        $id     = $v.ID.ToString().PadRight(6)
        $nom    = $v.Producto.PadRight(18)
        $cant   = $v.Cantidad.ToString().PadRight(6)
        $prec   = ("`$ {0:N2}" -f $v.Precio).PadRight(9)
        $tot    = ("`$ {0:N2}" -f $v.Total).PadRight(10)
        $fecha  = $v.Fecha
        Write-Host "   $id$nom$cant$prec$tot$fecha" -ForegroundColor White
    }

    Write-Host ""
    Write-Host "   ============================================" -ForegroundColor Cyan
    Write-Host "   Total de registros: $($ventas.Count)" -ForegroundColor Yellow
    Write-Host "   Suma total acumulada: `$ $("{0:N2}" -f $sumaTotal)" -ForegroundColor Green
    Write-Host "   ============================================" -ForegroundColor Cyan
}

# --- Opcion 4: Consolidar historial de Excel ---
function Consolidate-ExcelHistory {
    $ventasPath = Join-Path $PSScriptRoot "Ventas_sueltas"
    $outputPath = Join-Path $PSScriptRoot "Ventas_Consolidadas_2026.xlsx"

    if (-not (Test-Path $ventasPath)) {
        Write-Host "   ERROR: No se encontro la carpeta Ventas_sueltas" -ForegroundColor Red
        return
    }

    $xlsxFiles = Get-ChildItem -Path $ventasPath -Filter "*.xlsx" -ErrorAction SilentlyContinue | Sort-Object Name

    if ($xlsxFiles.Count -eq 0) {
        Write-Host "   ERROR: No se encontraron archivos .xlsx en Ventas_sueltas" -ForegroundColor Red
        return
    }

    $totalIngresos = 0
    $sheetNames = @()

    # Procesar primer archivo
    $firstFile = $xlsxFiles[0]
    $firstPeriodo = ([System.IO.Path]::GetFileNameWithoutExtension($firstFile.Name) -replace "Ventas_", "")
    $firstPeriodo = (Get-Culture).TextInfo.ToTitleCase($firstPeriodo)

    Write-Host ""
    Write-Host "   Leyendo: $($firstFile.Name) -> Hoja: $firstPeriodo" -ForegroundColor Yellow

    $firstData = Import-Excel -Path $firstFile.FullName
    foreach ($row in $firstData) {
        $rowTotal = [double]$row.Cantidad * [double]$row.Precio
        $totalIngresos += $rowTotal
        $row | Add-Member -NotePropertyName "Total" -NotePropertyValue $rowTotal -Force
    }
    $sheetNames += $firstPeriodo

    $firstData | Export-Excel -Path $outputPath -WorksheetName $firstPeriodo -AutoSize -TableName "Ventas_$firstPeriodo" -BoldTopRow

    $excel = Open-ExcelPackage -Path $outputPath

    # Procesar archivos restantes
    for ($i = 1; $i -lt $xlsxFiles.Count; $i++) {
        $file = $xlsxFiles[$i]
        $periodo = ([System.IO.Path]::GetFileNameWithoutExtension($file.Name) -replace "Ventas_", "")
        $periodo = (Get-Culture).TextInfo.ToTitleCase($periodo)

        Write-Host "   Leyendo: $($file.Name) -> Hoja: $periodo" -ForegroundColor Yellow

        $fileData = Import-Excel -Path $file.FullName
        foreach ($row in $fileData) {
            $rowTotal = [double]$row.Cantidad * [double]$row.Precio
            $totalIngresos += $rowTotal
            $row | Add-Member -NotePropertyName "Total" -NotePropertyValue $rowTotal -Force
        }
        $sheetNames += $periodo

        $fileData | Export-Excel -ExcelPackage $excel -WorksheetName $periodo -AutoSize -TableName "Ventas_$periodo" -BoldTopRow
    }

    try { Close-ExcelPackage $excel } catch { $excel.Dispose() }

    # Resumen
    $totalFormateado = "{0:N2}" -f $totalIngresos
    $hojasStr = $sheetNames -join ", "

    Write-Host ""
    Write-Host "   ============================================" -ForegroundColor Cyan
    Write-Host "        RESUMEN FINANCIERO CONSOLIDADO" -ForegroundColor Cyan
    Write-Host "   ============================================" -ForegroundColor Cyan
    Write-Host "   Total de ingresos combinados: `$ $totalFormateado" -ForegroundColor White
    Write-Host "   Archivos procesados: $($xlsxFiles.Count)" -ForegroundColor White
    Write-Host "   Hojas creadas: $hojasStr" -ForegroundColor White
    Write-Host "   ============================================" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "   Reporte maestro guardado en: $outputPath" -ForegroundColor Green
}

# --- Inicializar base de datos al arrancar ---
Initialize-Database

# --- Bucle principal del menu ---
do {
    Show-Menu
    $selection = Read-Host "   Seleccione una opcion (1-5)"

    switch ($selection) {
        "1" {
            Clear-Host
            Write-Host "   --- REGISTRAR VENTA ---" -ForegroundColor Cyan
            Register-SQLVenta
            Read-Host "`n   Presione Enter para continuar"
        }
        "2" {
            do {
                Show-CatalogoMenu
                $subSelection = Read-Host "   Seleccione una opcion (1-4)"

                switch ($subSelection) {
                    "1" {
                        Clear-Host
                        Write-Host "   --- AGREGAR NUEVO PRODUCTO ---" -ForegroundColor Cyan
                        Add-NewProduct
                        Read-Host "`n   Presione Enter para continuar"
                    }
                    "2" {
                        Clear-Host
                        Write-Host "   --- MODIFICAR PRECIO ---" -ForegroundColor Cyan
                        Modify-ProductPrice
                        Read-Host "`n   Presione Enter para continuar"
                    }
                    "3" {
                        Clear-Host
                        Show-Catalog
                        Read-Host "`n   Presione Enter para continuar"
                    }
                    "4" {
                        Write-Host "   Volviendo al menu principal..." -ForegroundColor Yellow
                        Start-Sleep -Seconds 1
                    }
                    default {
                        Write-Host "   Opcion no valida." -ForegroundColor Red
                        Start-Sleep -Seconds 1
                    }
                }
            } while ($subSelection -ne "4")
        }
        "3" {
            Clear-Host
            Write-Host "   --- VISUALIZAR HISTORIAL DE VENTAS ---" -ForegroundColor Cyan
            Show-SalesHistory
            Read-Host "`n   Presione Enter para continuar"
        }
        "4" {
            Clear-Host
            Write-Host "   --- CONSOLIDAR HISTORIAL DE EXCEL ---" -ForegroundColor Cyan
            Consolidate-ExcelHistory
            Read-Host "`n   Presione Enter para continuar"
        }
        "5" {
            Write-Host ""
            Write-Host "   Saliendo del sistema..." -ForegroundColor Yellow
            Write-Host "   Hasta luego!" -ForegroundColor Green
            Start-Sleep -Seconds 1
            exit
        }
        default {
            Write-Host "   Opcion no valida. Intente de nuevo." -ForegroundColor Red
            Start-Sleep -Seconds 2
        }
    }
} while ($true)
