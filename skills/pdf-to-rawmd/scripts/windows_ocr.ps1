param(
    [string]$InputImagePath,
    [string]$OutJson,
    [string]$Language = 'ko',
    [int]$Page = 1,
    [switch]$InfoOnly
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$result = @{ engine = 'Windows.Media.Ocr'; status = 'engine_unavailable'; lines = @() }
$exitCode = 3
try {
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $null = [Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime]
    $null = [Windows.Storage.Streams.IRandomAccessStream, Windows.Storage.Streams, ContentType=WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Foundation, ContentType=WindowsRuntime]
    $null = [Windows.Graphics.Imaging.SoftwareBitmap, Windows.Foundation, ContentType=WindowsRuntime]
    $null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime]
    $null = [Windows.Media.Ocr.OcrResult, Windows.Foundation, ContentType=WindowsRuntime]
    $available = @([Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages | ForEach-Object { $_.LanguageTag })
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage([Windows.Globalization.Language]::new($Language))
    if ($null -eq $engine) { throw 'Requested Windows OCR language is unavailable' }
    $result = @{ engine = 'Windows.Media.Ocr'; status = 'available'; available_languages = $available;
                 recognizer_language = $engine.RecognizerLanguage.LanguageTag;
                 max_image_dimension = [Windows.Media.Ocr.OcrEngine]::MaxImageDimension }
    $exitCode = 0
    if (-not $InfoOnly) {
        if (-not $InputImagePath -or -not $OutJson) { throw 'Input image and output JSON are required' }
        $result.status = 'engine_error'
        $script:awaitTaskMethod = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
            $_.Name -eq 'AsTask' -and $_.IsGenericMethodDefinition -and $_.GetParameters().Count -eq 1 -and
            $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
        } | Select-Object -First 1
        function Wait-WinRtOperation([object]$Operation, [type]$ResultType) {
            $method = $script:awaitTaskMethod.MakeGenericMethod($ResultType)
            $task = $method.Invoke($null, @($Operation))
            $task.GetAwaiter().GetResult()
        }
        $file = Wait-WinRtOperation ([Windows.Storage.StorageFile]::GetFileFromPathAsync([System.IO.Path]::GetFullPath($InputImagePath))) ([Windows.Storage.StorageFile])
        $stream = Wait-WinRtOperation ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
        $decoder = Wait-WinRtOperation ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
        $bitmap = Wait-WinRtOperation ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
        $softwareBitmap = [Windows.Graphics.Imaging.SoftwareBitmap]::Convert($bitmap, [Windows.Graphics.Imaging.BitmapPixelFormat]::Bgra8, [Windows.Graphics.Imaging.BitmapAlphaMode]::Premultiplied)
        if ([Math]::Max($softwareBitmap.PixelWidth, $softwareBitmap.PixelHeight) -gt $result.max_image_dimension) {
            throw 'Input image exceeds the Windows OCR dimension limit'
        }
        $ocr = Wait-WinRtOperation ($engine.RecognizeAsync($softwareBitmap)) ([Windows.Media.Ocr.OcrResult])
        $lines = @()
        foreach ($line in $ocr.Lines) {
            $words = @()
            foreach ($word in $line.Words) {
                $box = $word.BoundingRect
                $words += @{ text = $word.Text; bbox_px = @([double]$box.X, [double]$box.Y,
                             [double]($box.X + $box.Width), [double]($box.Y + $box.Height)) }
            }
            $lines += @{ text = $line.Text; words = $words }
        }
        $result.status = 'recognized'
        $result.source_page_1based = $Page
        $result.width_px = $softwareBitmap.PixelWidth
        $result.height_px = $softwareBitmap.PixelHeight
        $result.text = $ocr.Text
        $result.text_angle = $ocr.TextAngle
        $result.lines = $lines
    }
} catch {
    $result.reason = $_.Exception.Message
    $exitCode = 3
} finally {
    if ($softwareBitmap) { $softwareBitmap.Dispose() }
    if ($bitmap) { $bitmap.Dispose() }
    if ($stream) { $stream.Dispose() }
}
if ($OutJson) {
    [System.IO.File]::WriteAllText([System.IO.Path]::GetFullPath($OutJson),
        ($result | ConvertTo-Json -Depth 12), [System.Text.UTF8Encoding]::new($false))
}
if ($InfoOnly) {
    $result | ConvertTo-Json -Depth 4 -Compress
} else {
    @{ status = $result.status; page = $Page; line_count = @($result.lines).Count; output = $OutJson } | ConvertTo-Json -Compress
}
exit $exitCode
