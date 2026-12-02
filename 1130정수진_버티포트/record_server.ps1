$port = 8999
$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add("http://localhost:$port/")
$listener.Start()
Write-Host "HTTP Listener started on port $port"

$savePath = "c:\Users\user\Desktop\AI활용연수3주차\1130정수진_버티포트\chungcheong_uam_10s_simulation.webm"

# Run browser to trigger record and POST back
$edgePath = "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
if (-not (Test-Path $edgePath)) {
    $edgePath = "C:\Program Files\Google\Chrome\Application\chrome.exe"
}

$proc = Start-Process -FilePath $edgePath -ArgumentList "--headless=new", "--disable-gpu", "c:\Users\user\Desktop\AI활용연수3주차\1130정수진_버티포트\sejong_hub_simulation_autorecord.html" -PassThru

# Wait for POST request
$context = $listener.GetContext()
$request = $context.Request

if ($request.HttpMethod -eq "POST") {
    $stream = $request.InputStream
    $fileStream = [System.IO.File]::Create($savePath)
    $stream.CopyTo($fileStream)
    $fileStream.Close()
    $stream.Close()

    $response = $context.Response
    $buffer = [System.Text.Encoding]::UTF8.GetBytes("OK")
    $response.ContentLength64 = $buffer.Length
    $response.OutputStream.Write($buffer, 0, $buffer.Length)
    $response.OutputStream.Close()
    Write-Host "Video saved successfully to $savePath"
}

$listener.Stop()
Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
