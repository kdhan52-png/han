# PowerShell script to record 10s video using Edge/Chrome headless
$htmlPath = "file:///c:/Users/user/Desktop/AI활용연수3주차/1130정수진_버티포트/sejong_hub_simulation.html"
$edgePath = "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
if (-not (Test-Path $edgePath)) {
    $edgePath = "C:\Program Files\Google\Chrome\Application\chrome.exe"
}

# Auto record version HTML with automated download
$autoHtml = Get-Content "c:\Users\user\Desktop\AI활용연수3주차\1130정수진_버티포트\sejong_hub_simulation.html" -Raw -Encoding UTF8
$autoScript = @"
<script>
window.addEventListener('load', () => {
    setTimeout(() => {
        exportVideo();
    }, 500);
});
</script>
"@

$autoHtml = $autoHtml.Replace("</body>", "$autoScript</body>")
$autoHtmlPath = "c:\Users\user\Desktop\AI활용연수3주차\1130정수진_버티포트\sejong_hub_simulation_autorecord.html"
Set-Content -Path $autoHtmlPath -Value $autoHtml -Encoding UTF8

Write-Host "Auto-record HTML ready at $autoHtmlPath"
