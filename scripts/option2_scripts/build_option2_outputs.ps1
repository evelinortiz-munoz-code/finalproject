# Builds analysis/option2/option2_charts.html, option2_report.html and Option2_Analysis_Summary.pdf from the CSVs written by option2_analysis.ps1.
# Run option2_analysis.ps1 first. The PDF step needs Microsoft Edge.
$root = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent; $out = Join-Path $root 'analysis\option2'
function N($v){ if($v -match '^-?[\d\.]+$'){[double]$v}else{$v} }
function Load($f){ Import-Csv "$out\$f" | % { $o=[ordered]@{}; $_.PSObject.Properties | % { $o[$_.Name]=N $_.Value }; [pscustomobject]$o } }
$sc=ConvertTo-Json @(Load 'option2_reenrollment_scenarios.csv') -Compress; $pool=ConvertTo-Json @(Load 'option2_addressable_pool.csv') -Compress
$co=ConvertTo-Json @(Load 'option2_county_eligibility.csv') -Compress; $ec=ConvertTo-Json @(Load 'option2_error_rate_costshare.csv') -Compress
function Fill($t){ $t.Replace('/*SC*/',$sc).Replace('/*POOL*/',$pool).Replace('/*CO*/',$co).Replace('/*EC*/',$ec) }
$charts = Get-Content "$PSScriptRoot\option2_charts_template.html" -Raw -Encoding UTF8
$enc = New-Object Text.UTF8Encoding $false
[IO.File]::WriteAllText("$out\option2_charts.html",(Fill $charts),$enc)
$js = [regex]::Match($charts,'(?s)const NS=.*?(?=</script>)').Value
$rep = (Get-Content "$PSScriptRoot\option2_report_template.html" -Raw -Encoding UTF8).Replace('/*CHARTJS*/',$js)
$html = "$out\option2_report.html"; [IO.File]::WriteAllText($html,(Fill $rep),$enc)
& 'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe' --headless --disable-gpu --no-pdf-header-footer --print-to-pdf="$out\Option2_Analysis_Summary.pdf" "file:///$($html.Replace('\','/'))" | Out-Null
"built: " + ((Get-ChildItem $out | % Name) -join ', ')
