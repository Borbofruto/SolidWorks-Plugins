#Requires -Version 5.1
<#
.SYNOPSIS
    Compila o Add-in nativo SwGvlSheetSync.dll (x64 / .NET Framework 4.8) para SOLIDWORKS
    e gera os icones PNG multi-DPI para o Task Pane e CommandManager.

.PARAMETER SolidWorksDir
    Opcional. Caminho da pasta raiz de instalacao do SOLIDWORKS.
    Se omitido, o script localiza automaticamente via Registro do Windows ou caminhos padrao.

.EXAMPLE
    .\scripts\build.ps1
    .\scripts\build.ps1 -SolidWorksDir "D:\SOLIDWORKS Corp\SOLIDWORKS"
#>

param(
    [string]$SolidWorksDir = ""
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.Drawing

function Find-SolidWorksRedistDir {
    param([string]$ExplicitDir)

    if (-not [string]::IsNullOrWhiteSpace($ExplicitDir)) {
        $cand = Join-Path $ExplicitDir "api\redist"
        if (Test-Path -LiteralPath $cand) { return $cand }
        if (Test-Path -LiteralPath (Join-Path $ExplicitDir "SolidWorks.Interop.sldworks.dll")) { return $ExplicitDir }
        throw "DLLs Interop do SOLIDWORKS nao encontradas em: $ExplicitDir"
    }

    # 1. Tenta caminhos padrao mais comuns
    $defaultCandidates = @(
        "C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\api\redist",
        "C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS"
    )
    foreach ($p in $defaultCandidates) {
        if (Test-Path -LiteralPath (Join-Path $p "SolidWorks.Interop.sldworks.dll")) {
            return $p
        }
    }

    # 2. Tenta detectar pelo Registro do Windows (qualquer versao instalada do SOLIDWORKS)
    $regRoots = @(
        "HKLM:\SOFTWARE\SolidWorks\Applications\PDMWorks Enterprise",
        "HKLM:\SOFTWARE\SolidWorks\SOLIDWORKS 2025\Setup",
        "HKLM:\SOFTWARE\SolidWorks\SOLIDWORKS 2024\Setup",
        "HKLM:\SOFTWARE\SolidWorks\SOLIDWORKS 2023\Setup",
        "HKLM:\SOFTWARE\SolidWorks\SOLIDWORKS 2026\Setup"
    )
    foreach ($rk in $regRoots) {
        if (Test-Path $rk) {
            $props = Get-ItemProperty -Path $rk -ErrorAction SilentlyContinue
            foreach ($propName in @("SolidWorks Folder", "InstallDir", "Location")) {
                $val = $props.$propName
                if (-not [string]::IsNullOrWhiteSpace($val)) {
                    $redist = Join-Path $val "api\redist"
                    if (Test-Path -LiteralPath (Join-Path $redist "SolidWorks.Interop.sldworks.dll")) { return $redist }
                    if (Test-Path -LiteralPath (Join-Path $val "SolidWorks.Interop.sldworks.dll")) { return $val }
                }
            }
        }
    }

    throw "Nao foi possivel localizar a instalacao do SOLIDWORKS. Informe manualmente via: .\scripts\build.ps1 -SolidWorksDir 'C:\Caminho\Do\SOLIDWORKS'"
}

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$rootDir   = Split-Path -Parent $scriptDir
$srcDir    = Join-Path $rootDir "src"
$binDir    = Join-Path $rootDir "bin"
$iconDir   = Join-Path $binDir "icons"

$netDir      = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319"
$cscPath     = Join-Path $netDir "csc.exe"
$swRedistDir = Find-SolidWorksRedistDir -ExplicitDir $SolidWorksDir

if (-not (Test-Path -LiteralPath $cscPath)) {
    throw "Compilador C# (.NET Framework 4.x 64-bit) nao encontrado em: $cscPath"
}

[void](New-Item -ItemType Directory -Path $binDir -Force)
[void](New-Item -ItemType Directory -Path $iconDir -Force)

# --- Geracao programatica dos icones PNG multi-DPI (20, 32, 40, 64, 96, 128 px) ---
function Draw-SheetIcon {
    param([System.Drawing.Graphics]$g, [float]$x, [float]$y, [float]$s, [System.Drawing.Color]$accent)

    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $pad = $s * 0.12
    $w = $s - ($pad * 2)
    $h = $s - ($pad * 2)

    $bgBrush   = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(255, 250, 252, 255))
    $hdrBrush  = New-Object System.Drawing.SolidBrush($accent)
    $borderPen = New-Object System.Drawing.Pen($accent, [Math]::Max(1.2, $s * 0.06))
    $gridPen   = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(180, 148, 163, 184), [Math]::Max(1.0, $s * 0.04))

    $g.FillRectangle($bgBrush, $x + $pad, $y + $pad, $w, $h)
    $g.FillRectangle($hdrBrush, $x + $pad, $y + $pad, $w, $h * 0.30)

    $g.DrawLine($gridPen, $x + $pad, $y + $pad + $h * 0.54, $x + $pad + $w, $y + $pad + $h * 0.54)
    $g.DrawLine($gridPen, $x + $pad, $y + $pad + $h * 0.77, $x + $pad + $w, $y + $pad + $h * 0.77)
    $g.DrawLine($gridPen, $x + $pad + $w * 0.38, $y + $pad + $h * 0.30, $x + $pad + $w * 0.38, $y + $pad + $h)
    $g.DrawRectangle($borderPen, $x + $pad, $y + $pad, $w, $h)

    $bgBrush.Dispose(); $hdrBrush.Dispose(); $borderPen.Dispose(); $gridPen.Dispose()
}

function Draw-SyncBadge {
    param([System.Drawing.Graphics]$g, [float]$x, [float]$y, [float]$s)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $r = $s * 0.36
    $cx = $x + $s * 0.64
    $cy = $y + $s * 0.64

    $circleBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(255, 22, 119, 255))
    $g.FillEllipse($circleBrush, $cx - $r, $cy - $r, $r * 2, $r * 2)

    $arcPen = New-Object System.Drawing.Pen([System.Drawing.Color]::White, [Math]::Max(1.4, $s * 0.075))
    $arcPen.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
    $arcPen.EndCap = [System.Drawing.Drawing2D.LineCap]::Round
    $ar = $r * 0.56
    $g.DrawArc($arcPen, $cx - $ar, $cy - $ar, $ar * 2, $ar * 2, 20, 260)

    $circleBrush.Dispose(); $arcPen.Dispose()
}

function Draw-OpenArrowBadge {
    param([System.Drawing.Graphics]$g, [float]$x, [float]$y, [float]$s)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $r = $s * 0.34
    $cx = $x + $s * 0.66
    $cy = $y + $s * 0.66

    $circleBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(255, 16, 137, 62))
    $g.FillEllipse($circleBrush, $cx - $r, $cy - $r, $r * 2, $r * 2)

    $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::White, [Math]::Max(1.4, $s * 0.075))
    $pen.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
    $pen.EndCap = [System.Drawing.Drawing2D.LineCap]::Round
    $d = $r * 0.48
    $g.DrawLine($pen, $cx - $d, $cy + $d, $cx + $d, $cy - $d)
    $g.DrawLine($pen, $cx, $cy - $d, $cx + $d, $cy - $d)
    $g.DrawLine($pen, $cx + $d, $cy - $d, $cx + $d, $cy)

    $circleBrush.Dispose(); $pen.Dispose()
}

function Draw-GearBadge {
    param([System.Drawing.Graphics]$g, [float]$x, [float]$y, [float]$s)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $r = $s * 0.34
    $cx = $x + $s * 0.66
    $cy = $y + $s * 0.66

    $circleBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(255, 71, 85, 105))
    $g.FillEllipse($circleBrush, $cx - $r, $cy - $r, $r * 2, $r * 2)

    $ringPen = New-Object System.Drawing.Pen([System.Drawing.Color]::White, [Math]::Max(1.4, $s * 0.08))
    $ir = $r * 0.42
    $g.DrawEllipse($ringPen, $cx - $ir, $cy - $ir, $ir * 2, $ir * 2)

    $circleBrush.Dispose(); $ringPen.Dispose()
}

$sizes = @(20, 32, 40, 64, 96, 128)
foreach ($sz in $sizes) {
    # Icone quadrado do Task Pane
    $bmpTp = New-Object System.Drawing.Bitmap($sz, $sz, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $gTp = [System.Drawing.Graphics]::FromImage($bmpTp)
    $gTp.Clear([System.Drawing.Color]::Transparent)
    Draw-SheetIcon -g $gTp -x 0 -y 0 -s $sz -accent ([System.Drawing.Color]::FromArgb(255, 16, 137, 62))
    Draw-SyncBadge -g $gTp -x 0 -y 0 -s $sz
    $gTp.Dispose()
    $bmpTp.Save((Join-Path $iconDir "taskpane_$sz.png"), [System.Drawing.Imaging.ImageFormat]::Png)
    $bmpTp.Dispose()

    # Faixa horizontal de 3 icones para o CommandManager:
    # [0] Atualizar GVL  |  [1] Configurar GVL  |  [2] Abrir Planilha
    $bmpTb = New-Object System.Drawing.Bitmap(($sz * 3), $sz, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $gTb = [System.Drawing.Graphics]::FromImage($bmpTb)
    $gTb.Clear([System.Drawing.Color]::Transparent)

    # [0] Atualizar GVL (Azul + sync)
    Draw-SheetIcon -g $gTb -x 0 -y 0 -s $sz -accent ([System.Drawing.Color]::FromArgb(255, 22, 119, 255))
    Draw-SyncBadge -g $gTb -x 0 -y 0 -s $sz

    # [1] Configurar GVL (Slate + engrenagem)
    Draw-SheetIcon -g $gTb -x $sz -y 0 -s $sz -accent ([System.Drawing.Color]::FromArgb(255, 71, 85, 105))
    Draw-GearBadge -g $gTb -x $sz -y 0 -s $sz

    # [2] Abrir Planilha (Verde + seta externa)
    Draw-SheetIcon -g $gTb -x ($sz * 2) -y 0 -s $sz -accent ([System.Drawing.Color]::FromArgb(255, 16, 137, 62))
    Draw-OpenArrowBadge -g $gTb -x ($sz * 2) -y 0 -s $sz

    $gTb.Dispose()
    $bmpTb.Save((Join-Path $iconDir "toolbar_$sz.png"), [System.Drawing.Imaging.ImageFormat]::Png)
    $bmpTb.Dispose()
}

# Copia as 3 DLLs Interop oficiais da instalacao local para bin\ (necessario para o RegAsm resolver tipos na hora do registro)
$swInterops = @(
    "SolidWorks.Interop.sldworks.dll",
    "SolidWorks.Interop.swconst.dll",
    "SolidWorks.Interop.swpublished.dll"
)
foreach ($dll in $swInterops) {
    Copy-Item -LiteralPath (Join-Path $swRedistDir $dll) -Destination (Join-Path $binDir $dll) -Force
}

$outDll  = Join-Path $binDir "SwGvlSheetSync.dll"
$csFiles = @(Get-ChildItem -LiteralPath $srcDir -Filter "*.cs" | ForEach-Object { $_.FullName })

$cscArgs = @(
    "/nologo",
    "/target:library",
    "/platform:x64",
    "/optimize+",
    "/out:$outDll",
    "/r:$netDir\System.dll",
    "/r:$netDir\System.Core.dll",
    "/r:$netDir\System.Drawing.dll",
    "/r:$netDir\System.Windows.Forms.dll",
    "/r:$netDir\System.Xml.dll",
    "/r:$netDir\System.IO.Compression.dll",
    "/r:$netDir\System.Net.Http.dll",
    "/r:$netDir\System.Web.Extensions.dll",
    "/r:$(Join-Path $binDir 'SolidWorks.Interop.sldworks.dll')",
    "/r:$(Join-Path $binDir 'SolidWorks.Interop.swconst.dll')",
    "/r:$(Join-Path $binDir 'SolidWorks.Interop.swpublished.dll')"
) + $csFiles

Write-Host "Interops SOLIDWORKS : $swRedistDir" -ForegroundColor DarkGray
Write-Host "Compilando SwGvlSheetSync.dll (x64 / .NET Framework 4.8)..." -ForegroundColor Cyan
& $cscPath @cscArgs
if ($LASTEXITCODE -ne 0) {
    throw "Falha na compilacao (codigo $LASTEXITCODE). Se o SOLIDWORKS estiver aberto, feche-o antes de recompilar."
}

Write-Host "Build concluido com sucesso: $outDll" -ForegroundColor Green
