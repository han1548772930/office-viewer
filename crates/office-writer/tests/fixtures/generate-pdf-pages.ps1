# Generates a complete JPEG sample with the Windows image encoder.
# This creates test data; it does not run the Office parser, writer or renderer.
Add-Type -AssemblyName System.Drawing
$pdfFixturePath = Join-Path $PSScriptRoot 'pdf-page.jpg'
$pdfFixtureBitmap = New-Object System.Drawing.Bitmap(16, 24)
$pdfFixtureGraphics = [System.Drawing.Graphics]::FromImage($pdfFixtureBitmap)
try {
    $pdfFixtureGraphics.Clear([System.Drawing.Color]::White)
    $pdfFixtureGraphics.FillRectangle([System.Drawing.Brushes]::Red, 0, 0, 8, 12)
    $pdfFixtureGraphics.FillRectangle([System.Drawing.Brushes]::Blue, 8, 12, 8, 12)
    $pdfFixtureBitmap.Save($pdfFixturePath, [System.Drawing.Imaging.ImageFormat]::Jpeg)
} finally {
    $pdfFixtureGraphics.Dispose()
    $pdfFixtureBitmap.Dispose()
}
