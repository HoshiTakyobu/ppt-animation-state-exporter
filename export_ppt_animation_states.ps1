[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$PresentationPath,

    [string]$OutputDirectory,

    [int]$StartupDelayMs = 2000,

    [int]$SlideDelayMs = 700,

    [int]$ClickDelayMs = 1800,

    [switch]$DeleteImagesAfterPdf
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type @'
using System;
using System.Runtime.InteropServices;

public static class NativeCapture {
    [DllImport("user32.dll")]
    public static extern bool SetProcessDPIAware();

    [DllImport("user32.dll")]
    public static extern IntPtr GetForegroundWindow();
}
'@

[NativeCapture]::SetProcessDPIAware() | Out-Null

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

function Resolve-OutputDirectory {
    param(
        [string]$PresentationFullPath,
        [string]$RequestedOutputDirectory
    )

    if ($RequestedOutputDirectory) {
        return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($RequestedOutputDirectory)
    }

    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($PresentationFullPath)
    $parentDir = [System.IO.Path]::GetDirectoryName($PresentationFullPath)
    $timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    return (Join-Path $parentDir "${baseName}_animation_steps_${timestamp}")
}

function Save-ScreenCapture {
    param(
        [System.Drawing.Rectangle]$Bounds,
        [string]$Path
    )

    $bitmap = New-Object System.Drawing.Bitmap $Bounds.Width, $Bounds.Height
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)

    try {
        $graphics.CopyFromScreen($Bounds.Location, [System.Drawing.Point]::Empty, $Bounds.Size)
        $bitmap.Save($Path, [System.Drawing.Imaging.ImageFormat]::Png)
    }
    finally {
        $graphics.Dispose()
        $bitmap.Dispose()
    }
}

function Get-FullScreenBounds {
    $foregroundHandle = [NativeCapture]::GetForegroundWindow()

    if ($foregroundHandle -ne [IntPtr]::Zero) {
        $screen = [System.Windows.Forms.Screen]::FromHandle($foregroundHandle)
    }

    if (-not $screen) {
        $screen = [System.Windows.Forms.Screen]::PrimaryScreen
    }

    return $screen.Bounds
}

$presentationFullPath = (Resolve-Path -LiteralPath $PresentationPath).Path
$outputRoot = Resolve-OutputDirectory -PresentationFullPath $presentationFullPath -RequestedOutputDirectory $OutputDirectory
$imagesDirectory = Join-Path $outputRoot 'images'
$baseName = [System.IO.Path]::GetFileNameWithoutExtension($presentationFullPath)
$pdfPath = Join-Path $outputRoot "${baseName}_animation_steps.pdf"
$manifestPath = Join-Path $outputRoot 'manifest.csv'

New-Item -ItemType Directory -Path $imagesDirectory -Force | Out-Null

$ppt = $null
$presentation = $null
$slideShowWindow = $null
$pythonScriptPath = $null
$imagePaths = New-Object 'System.Collections.Generic.List[string]'
$manifestRows = New-Object 'System.Collections.Generic.List[object]'

try {
    $ppt = New-Object -ComObject PowerPoint.Application
    $ppt.Visible = -1

    $presentation = $ppt.Presentations.Open($presentationFullPath, $false, $false, $false)
    $presentation.SlideShowSettings.ShowType = 1
    $null = $presentation.SlideShowSettings.Run()

    Start-Sleep -Milliseconds $StartupDelayMs

    if ($ppt.SlideShowWindows.Count -lt 1) {
        throw 'Slide show window did not open.'
    }

    $slideShowWindow = $ppt.SlideShowWindows.Item(1)
    $captureBounds = Get-FullScreenBounds

    if ($captureBounds.Width -le 0 -or $captureBounds.Height -le 0) {
        throw "Invalid capture bounds: $captureBounds"
    }

    $pageNumber = 0

    for ($slideIndex = 1; $slideIndex -le $presentation.Slides.Count; $slideIndex++) {
        $slideShowWindow.View.GotoSlide($slideIndex, $true)
        Start-Sleep -Milliseconds $SlideDelayMs

        $clickCount = [int]$slideShowWindow.View.GetClickCount()

        if ($clickCount -le 0) {
            $pageNumber++
            $fileName = ('{0:D3}_slide{1:D2}_static.png' -f $pageNumber, $slideIndex)
            $filePath = Join-Path $imagesDirectory $fileName

            Save-ScreenCapture -Bounds $captureBounds -Path $filePath

            $imagePaths.Add($filePath)
            $manifestRows.Add([pscustomobject]@{
                Page  = $pageNumber
                Slide = $slideIndex
                State = 'static'
                Click = 0
                File  = $fileName
            })
        }
        else {
            for ($clickIndex = 1; $clickIndex -le $clickCount; $clickIndex++) {
                $slideShowWindow.View.GotoSlide($slideIndex, $true)
                Start-Sleep -Milliseconds $SlideDelayMs

                $slideShowWindow.View.GotoClick($clickIndex)
                Start-Sleep -Milliseconds $ClickDelayMs

                $pageNumber++
                $fileName = ('{0:D3}_slide{1:D2}_click{2:D2}.png' -f $pageNumber, $slideIndex, $clickIndex)
                $filePath = Join-Path $imagesDirectory $fileName

                Save-ScreenCapture -Bounds $captureBounds -Path $filePath

                $imagePaths.Add($filePath)
                $manifestRows.Add([pscustomobject]@{
                    Page  = $pageNumber
                    Slide = $slideIndex
                    State = 'click'
                    Click = $clickIndex
                    File  = $fileName
                })
            }
        }
    }

    if ($imagePaths.Count -lt 1) {
        throw 'No images were captured.'
    }

    $manifestRows | Export-Csv -LiteralPath $manifestPath -NoTypeInformation -Encoding UTF8

    $pythonCode = @'
from PIL import Image
import sys

image_paths = sys.argv[1:-1]
pdf_path = sys.argv[-1]

if not image_paths:
    raise SystemExit("No image paths were provided.")

opened = []
converted = []

try:
    for image_path in image_paths:
        img = Image.open(image_path)
        opened.append(img)

        if "A" in img.getbands():
            rgb = Image.new("RGB", img.size, "white")
            rgb.paste(img, mask=img.getchannel("A"))
            converted.append(rgb)
        else:
            converted.append(img.convert("RGB"))

    head, tail = converted[0], converted[1:]
    head.save(pdf_path, save_all=True, append_images=tail, resolution=150.0)
finally:
    for img in opened:
        img.close()
    for img in converted:
        img.close()
'@

    $pythonScriptPath = Join-Path $outputRoot 'images_to_pdf.py'
    Set-Content -LiteralPath $pythonScriptPath -Value $pythonCode -Encoding UTF8

    & python $pythonScriptPath @($imagePaths.ToArray() + $pdfPath)

    if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $pdfPath)) {
        throw 'Failed to generate PDF from captured images.'
    }

    if ($DeleteImagesAfterPdf) {
        Remove-Item -LiteralPath $imagesDirectory -Recurse -Force
    }

    [pscustomobject]@{
        OutputDirectory = $outputRoot
        ImagesDirectory = if ($DeleteImagesAfterPdf) { $null } else { $imagesDirectory }
        PdfPath         = $pdfPath
        ManifestPath    = $manifestPath
        ImageCount      = $imagePaths.Count
        SlideCount      = $presentation.Slides.Count
    } | ConvertTo-Json -Depth 3
}
finally {
    if ($slideShowWindow) {
        try {
            $slideShowWindow.View.Exit()
        }
        catch {
        }
    }

    if ($presentation) {
        try {
            $presentation.Close()
        }
        catch {
        }
    }

    if ($ppt) {
        try {
            $ppt.Quit()
        }
        catch {
        }
    }

    if ($pythonScriptPath -and (Test-Path -LiteralPath $pythonScriptPath)) {
        try {
            Remove-Item -LiteralPath $pythonScriptPath -Force
        }
        catch {
        }
    }

    foreach ($comObject in @($slideShowWindow, $presentation, $ppt)) {
        if ($comObject -and [System.Runtime.InteropServices.Marshal]::IsComObject($comObject)) {
            try {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($comObject)
            }
            catch {
            }
        }
    }

    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
