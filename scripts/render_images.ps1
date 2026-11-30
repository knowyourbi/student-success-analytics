# Renders the HTML wireframes and the data-model diagram to PNG using headless Microsoft Edge.
# Run from the project folder:  powershell -ExecutionPolicy Bypass -File scripts\render_images.ps1
$root = Split-Path -Parent $PSScriptRoot
$edge = "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
$img = Join-Path $root "images"
New-Item -ItemType Directory -Force $img | Out-Null
$jobs = @(
  @("wireframes\index.html", "wf_p1_home.png", "1300,790"),
  @("wireframes\p2_overview.html", "wf_p2_overview.png", "1300,790"),
  @("wireframes\p3_department_course.html", "wf_p3_department_course.png", "1300,790"),
  @("wireframes\p4_attendance_engagement.html", "wf_p4_attendance.png", "1300,790"),
  @("wireframes\p5_at_risk.html", "wf_p5_at_risk.png", "1300,790"),
  @("wireframes\p6_demographics.html", "wf_p6_demographics.png", "1300,790"),
  @("wireframes\p7_student360.html", "wf_p7_student360.png", "1300,790"),
  @("images\data_model.html", "data_model.png", "1600,960")
)
foreach ($j in $jobs) {
  $src = Join-Path $root $j[0]
  if (-not (Test-Path $src)) { continue }
  $out = Join-Path $img $j[1]
  $url = "file:///" + ($src -replace '\\', '/')
  & $edge --headless=new --disable-gpu --hide-scrollbars --force-device-scale-factor=1.5 --virtual-time-budget=3000 `
    "--window-size=$($j[2])" "--screenshot=$out" $url 2>$null | Out-Null
  Write-Output "rendered $($j[1])"
}
