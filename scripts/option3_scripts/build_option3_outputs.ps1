# Builds analysis/option3/option3_charts.html, option3_report.html and Option3_Analysis_Summary.pdf from the CSVs written by option3_analysis.ps1.
# Run option3_analysis.ps1 first. The PDF step needs Microsoft Edge.
$root = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent; $out = Join-Path $root 'analysis\option3'
function N($v){ if($v -match '^-?[\d\.]+$'){[double]$v}else{$v} }
function Load($f){ Import-Csv "$out\$f" | % { $o=[ordered]@{}; $_.PSObject.Properties | % { $o[$_.Name]=N $_.Value }; [pscustomobject]$o } }
$tr=ConvertTo-Json @(Load 'option3_state_trend.csv') -Compress; $ab=ConvertTo-Json @(Load 'option3_absorption_scenarios.csv') -Compress; $al=ConvertTo-Json @(Load 'option3_county_allocation.csv') -Compress
function Fill($t){ $t.Replace('/*TR*/',$tr).Replace('/*AB*/',$ab).Replace('/*AL*/',$al) }
$charts = Get-Content "$PSScriptRoot\option3_charts_template.html" -Raw -Encoding UTF8
$enc = New-Object Text.UTF8Encoding $false
[IO.File]::WriteAllText("$out\option3_charts.html",(Fill $charts),$enc)
$js = [regex]::Match($charts,'(?s)const NS=.*?(?=</script>)').Value
$rep = (Get-Content "$PSScriptRoot\option3_report_template.html" -Raw -Encoding UTF8).Replace('/*CHARTJS*/',$js)
$html = "$out\option3_report.html"; [IO.File]::WriteAllText($html,(Fill $rep),$enc)
& 'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe' --headless --disable-gpu --no-pdf-header-footer --print-to-pdf="$out\Option3_Analysis_Summary.pdf" "file:///$($html.Replace('\','/'))" | Out-Null
"built: " + ((Get-ChildItem $out | % Name) -join ', ')
