Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Storage.StorageFile,Windows.Storage,ContentType=WindowsRuntime]
$null = [Windows.Data.Pdf.PdfDocument,Windows.Data.Pdf,ContentType=WindowsRuntime]
$null = [Windows.Storage.Streams.InMemoryRandomAccessStream,Windows.Storage.Streams,ContentType=WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder,Windows.Graphics.Imaging,ContentType=WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine,Windows.Foundation,ContentType=WindowsRuntime]
$methods = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 }
$asOperation = $methods | Where-Object { $_.IsGenericMethod -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' }
$asAction = $methods | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' }
function Wait-WindowsOperation($Operation, [type]$ResultType) {
    if ($ResultType) {
        $task = $asOperation.MakeGenericMethod($ResultType).Invoke($null, @($Operation))
        $task.GetAwaiter().GetResult()
    } else {
        $task = $asAction.Invoke($null, @($Operation))
        $task.GetAwaiter().GetResult()
    }
}
function Read-PdfPages([string]$Path, [int]$Limit = 0) {
    $language = [Windows.Globalization.Language,Windows.Globalization,ContentType=WindowsRuntime]::new('en-GB')
    $ocr = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($language)
    if (!$ocr) { throw 'Install English (United Kingdom) OCR in Windows Language settings.' }
    $file = Wait-WindowsOperation ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Path)) ([Windows.Storage.StorageFile])
    $pdf = Wait-WindowsOperation ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
    $count = $pdf.PageCount
    if ($Limit) { $count = [Math]::Min($count,$Limit) }
    for ($i = 0; $i -lt $count; $i++) {
        $page = $pdf.GetPage($i)
        $stream = [Windows.Storage.Streams.InMemoryRandomAccessStream]::new()
        try {
            $options = [Windows.Data.Pdf.PdfPageRenderOptions,Windows.Data.Pdf,ContentType=WindowsRuntime]::new()
            $options.DestinationWidth = 2200
            [void](Wait-WindowsOperation ($page.RenderToStreamAsync($stream,$options)))
            $stream.Seek(0)
            $decoder = Wait-WindowsOperation ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
            $bitmap = Wait-WindowsOperation ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
            try {
                $result = Wait-WindowsOperation ($ocr.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
                [pscustomobject]@{ Number = $i + 1; Lines = @($result.Lines) }
            } finally { $bitmap.Dispose() }
        } finally { $stream.Dispose(); $page.Dispose() }
    }
}
