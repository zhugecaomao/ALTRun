# MakeDemos.ps1 - turns each folder of animation frames that TakeScreenshots.ahk saved (%TEMP%\ALTRunDemoFrames\<scene>) into
# docs\images\screenshots\<scene>.png with MakeDemo.py, then removes the folder (screenshots.yml runs it after the 150% and the 100% shots).
# The feature animations also go into the README's highlights, all pictures one size (MakeHighlights.py); the Quick Switch one there is
# made from frames of its own at 150% (highlight-quickswitch), not from the 100% ones of demo-quickswitch
#
#   pwsh Tests/Screenshots/MakeDemos.ps1
$root = Join-Path $env:TEMP "ALTRunDemoFrames"
if (-not (Test-Path $root)) { Write-Host "No animation frames"; exit 0 }
foreach ($folder in Get-ChildItem $root -Directory) {
  if (-not (Test-Path (Join-Path $folder.FullName "frames.txt"))) { Write-Host "No frames.txt in $($folder.Name)"; continue }
  if ($folder.Name -notlike "highlight-*") {
    python Tests/Screenshots/MakeDemo.py $folder.FullName "docs/images/screenshots/$($folder.Name).png"
    if ($LASTEXITCODE -ne 0) { throw "MakeDemo.py failed for $($folder.Name)" }
  }
  if ($folder.Name -notin "demo", "demo-dark", "demo-quickswitch") {
    python Tests/Screenshots/MakeHighlights.py $folder.FullName
    if ($LASTEXITCODE -ne 0) { throw "MakeHighlights.py failed for $($folder.Name)" }
  }
  Remove-Item $folder.FullName -Recurse -Force
}
