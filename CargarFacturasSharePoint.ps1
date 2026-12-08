<#
  Crea la biblioteca de facturas de Tienda Aurora en SharePoint Online,
  agrega sus columnas de metadatos y sube los 30 PDF con sus valores.

  Requisitos
    PowerShell 7.4 o posterior
    Install-Module PnP.PowerShell -Scope CurrentUser
    Un registro de aplicación de Entra ID para PnP (ver la guía)

  Estructura esperada junto a este script
    MetadatosFacturas.csv
    Facturas\FacturaAUR0001.pdf ... FacturaAUR0030.pdf

  Ejemplo
    .\CargarFacturasSharePoint.ps1 -SitioUrl "https://contoso.sharepoint.com/sites/TallerFabric" -ClientId "00000000-0000-0000-0000-000000000000"
#>
param(
    [Parameter(Mandatory = $true)] [string] $SitioUrl,
    [Parameter(Mandatory = $true)] [string] $ClientId,
    [string] $TituloBiblioteca = "Facturas Tienda Aurora",
    [string] $UrlBiblioteca = "FacturasAurora",
    [string] $Csv = (Join-Path $PSScriptRoot "MetadatosFacturas.csv"),
    [string] $CarpetaPdf = (Join-Path $PSScriptRoot "Facturas")
)

$ErrorActionPreference = "Stop"
$inv = [Globalization.CultureInfo]::InvariantCulture

Connect-PnPOnline -Url $SitioUrl -Interactive -ClientId $ClientId

# 1. Biblioteca
$lista = Get-PnPList -Identity $UrlBiblioteca -ErrorAction SilentlyContinue
if (-not $lista) {
    Write-Host "Creando la biblioteca $TituloBiblioteca"
    $lista = New-PnPList -Title $TituloBiblioteca -Url $UrlBiblioteca -Template DocumentLibrary
}

# 2. Columnas (nombre interno, nombre visible, tipo, opciones)
$campos = @(
    @{ N = "Folio";            T = "Folio";                  Tipo = "Text" }
    @{ N = "FechaEmision";     T = "Fecha de emisión";       Tipo = "Date" }
    @{ N = "Estatus";          T = "Estatus";                Tipo = "Choice"; C = @("Pagada", "Pendiente", "Cancelada") }
    @{ N = "ClienteNombre";    T = "Cliente";                Tipo = "Text" }
    @{ N = "ClienteTipo";      T = "Tipo de cliente";        Tipo = "Choice"; C = @("Persona física", "Persona moral") }
    @{ N = "ClienteRFC";       T = "RFC del cliente";        Tipo = "Text" }
    @{ N = "ClienteCorreo";    T = "Correo del cliente";     Tipo = "Text" }
    @{ N = "ClienteTelefono";  T = "Teléfono del cliente";   Tipo = "Text" }
    @{ N = "ClienteCiudad";    T = "Ciudad";                 Tipo = "Text" }
    @{ N = "ClienteEstado";    T = "Estado";                 Tipo = "Choice"; C = @("Baja California", "Ciudad de México", "Guanajuato", "Jalisco", "Nuevo León", "Puebla", "Querétaro", "Quintana Roo", "Yucatán") }
    @{ N = "CanalVenta";       T = "Canal de venta";         Tipo = "Choice"; C = @("Tienda física", "Sitio web", "App móvil") }
    @{ N = "Sucursal";         T = "Sucursal";               Tipo = "Choice"; C = @("Polanco CDMX", "Andares Guadalajara", "Valle Monterrey", "En línea") }
    @{ N = "IdProducto";       T = "Id del producto";        Tipo = "Integer" }
    @{ N = "SKU";              T = "SKU";                    Tipo = "Text" }
    @{ N = "Producto";         T = "Producto";               Tipo = "Text" }
    @{ N = "Categoria";        T = "Categoría";              Tipo = "Choice"; C = @("Muebles", "Decoración", "Cocina") }
    @{ N = "Cantidad";         T = "Cantidad";               Tipo = "Integer" }
    @{ N = "PrecioUnitario";   T = "Precio unitario";        Tipo = "Currency" }
    @{ N = "DescuentoPct";     T = "Descuento %";            Tipo = "Integer" }
    @{ N = "ImporteDescuento"; T = "Importe del descuento";  Tipo = "Currency" }
    @{ N = "Subtotal";         T = "Subtotal";               Tipo = "Currency" }
    @{ N = "IVA";              T = "IVA";                    Tipo = "Currency" }
    @{ N = "Total";            T = "Total";                  Tipo = "Currency" }
    @{ N = "Moneda";           T = "Moneda";                 Tipo = "Choice"; C = @("USD") }
    @{ N = "MetodoPago";       T = "Método de pago";         Tipo = "Choice"; C = @("Tarjeta de crédito", "Tarjeta de débito", "Transferencia", "Efectivo") }
)

function Get-FieldXml($c) {
    $base = "Name=`"$($c.N)`" StaticName=`"$($c.N)`" DisplayName=`"$($c.N)`" Required=`"FALSE`""
    switch ($c.Tipo) {
        "Text"     { "<Field Type=`"Text`" $base MaxLength=`"255`" />" }
        "Date"     { "<Field Type=`"DateTime`" $base Format=`"DateOnly`" />" }
        "Integer"  { "<Field Type=`"Number`" $base Decimals=`"0`" />" }
        "Currency" { "<Field Type=`"Currency`" $base LCID=`"1033`" Decimals=`"2`" />" }
        "Choice"   {
            $ops = ($c.C | ForEach-Object { "<CHOICE>$([Security.SecurityElement]::Escape($_))</CHOICE>" }) -join ""
            "<Field Type=`"Choice`" $base Format=`"Dropdown`"><CHOICES>$ops</CHOICES></Field>"
        }
    }
}

foreach ($c in $campos) {
    if (-not (Get-PnPField -List $lista -Identity $c.N -ErrorAction SilentlyContinue)) {
        Write-Host "Agregando columna $($c.T)"
        Add-PnPFieldFromXml -List $lista -FieldXml (Get-FieldXml $c) | Out-Null
        # Se crea con el nombre interno y luego se pone el nombre visible
        Set-PnPField -List $lista -Identity $c.N -Values @{ Title = $c.T } | Out-Null
    }
}

# 3. Mostrar las columnas en la vista predeterminada
$vista = Get-PnPView -List $lista | Where-Object { $_.DefaultView }
$columnasVista = @("DocIcon", "LinkFilename") + ($campos | ForEach-Object { $_.N })
Set-PnPView -List $lista -Identity $vista.Id -Fields $columnasVista | Out-Null

# 4. Subir cada PDF con sus metadatos
$filas = Import-Csv -Path $Csv -Encoding UTF8
$enteros = "IdProducto", "Cantidad", "DescuentoPct"
$monedas = "PrecioUnitario", "ImporteDescuento", "Subtotal", "IVA", "Total"
$i = 0
foreach ($r in $filas) {
    $i++
    $valores = @{}
    foreach ($c in $campos) {
        $v = $r.($c.N)
        if ($enteros -contains $c.N)     { $v = [int]::Parse($v, $inv) }
        elseif ($monedas -contains $c.N) { $v = [double]::Parse($v, $inv) }
        $valores[$c.N] = $v
    }
    $pdf = Join-Path $CarpetaPdf $r.Archivo
    Write-Host "[$i/$($filas.Count)] Subiendo $($r.Archivo)"
    Add-PnPFile -Path $pdf -Folder $UrlBiblioteca -Values $valores | Out-Null
}

Write-Host "Listo. Biblioteca disponible en $SitioUrl/$UrlBiblioteca"
