param([string]$Pdf, [string]$OutDir, [int]$Width = 800)
# PDF -> PNG через Windows.Data.Pdf
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$all = [System.WindowsRuntimeSystemExtensions].GetMethods()
$asOp = $all | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1
$asAct = $all | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' } | Select-Object -First 1
function Await($op, [Type]$t) { $task = $asOp.MakeGenericMethod($t).Invoke($null, @($op)); [void]$task.Wait(60000); $task.Result }
[void][Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
[void][Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
[void][Windows.Storage.Streams.IRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
$file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Pdf)) ([Windows.Storage.StorageFile])
$pdoc = Await ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
'PAGECOUNT=' + $pdoc.PageCount
for ($i = 0; $i -lt $pdoc.PageCount; $i++) {
  $page = $pdoc.GetPage($i)
  $outPath = Join-Path $OutDir ('page-{0:D2}.png' -f ($i + 1))
  $fs = [System.IO.File]::Create($outPath)
  $ras = [System.IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($fs)
  $opt = New-Object Windows.Data.Pdf.PdfPageRenderOptions
  $opt.DestinationWidth = $Width
  [void]$asAct.Invoke($null, @($page.RenderToStreamAsync($ras, $opt))).Wait(60000)
  $ras.Dispose(); $fs.Close()
}
'DONE'
