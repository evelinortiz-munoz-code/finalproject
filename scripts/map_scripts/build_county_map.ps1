# Builds analysis/map/county_food_insecurity_map.html from Feeding America Map the Meal Gap (2024 data) + Census county boundaries.
# Usage: powershell -File scripts/map_scripts/build_county_map.ps1 -CountiesGeoJson <path to US counties GeoJSON>
param([string]$CountiesGeoJson)
$root = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent; $out = Join-Path $root "analysis\map"; New-Item -ItemType Directory -Force $out | Out-Null
$tmp = Join-Path $env:TEMP ("mmg_" + [guid]::NewGuid().ToString('N')); New-Item -ItemType Directory $tmp | Out-Null
# 1. Extract the 2024 county sheet rows for Rhode Island (FIPS 44xxx)
Add-Type -A System.IO.Compression.FileSystem
$z=[IO.Compression.ZipFile]::OpenRead("$root\data\MMG2026_Data_To_Share.zip")
[IO.Compression.ZipFileExtensions]::ExtractToFile($z.GetEntry('MMG2026_2024_Data_To_Share.xlsx'),"$tmp\mmg2024.xlsx",$true); $z.Dispose()
function Num($s){ $t=($s -replace '[^\d\.\-]',''); if($t -match '\d'){[double]$t}else{$null} }
$xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false
$wb=$xl.Workbooks.Open("$tmp\mmg2024.xlsx",0,$true);$ws=$wb.Worksheets.Item('County');$rows=@()
for($r=2;$r -le $ws.UsedRange.Rows.Count;$r++){ if($ws.Cells($r,1).Text -like '44*'){
  $t={param($c)$ws.Cells($r,$c).Text}
  $rows += [pscustomobject]@{FIPS=&$t 1;County=((&$t 3) -replace ' County, Rhode Island','');Year=[int](&$t 4)
   FoodInsecurityRate=Num(&$t 5);FoodInsecurePersons=Num(&$t 6);BlackRate=Num(&$t 7);HispanicRate=Num(&$t 8);WhiteNonHispRate=Num(&$t 9)
   SnapThresholdPctFPL=Num(&$t 10);PctFI_AtOrBelowSnapThreshold=Num(&$t 11);PctFI_AboveSnapThreshold=Num(&$t 12)
   ChildFoodInsecurityRate=Num(&$t 13);FoodInsecureChildren=Num(&$t 14);CostPerMeal=Num(&$t 18);WeeklyDollarsNeeded=Num(&$t 19);AnnualFoodBudgetShortfall=Num(&$t 20)} } }
$wb.Close($false);$xl.Quit(); Remove-Item $tmp -Recurse -Force
$rows | Export-Csv "$out\ri_county_food_insecurity_2024.csv" -NoTypeInformation
# 2. Rhode Island county boundaries
$g = Get-Content $CountiesGeoJson -Raw | ConvertFrom-Json
$feat = @($g.features | ? { $_.properties.STATE -eq '44' } | % { [pscustomobject]@{type='Feature';properties=[pscustomobject]@{FIPS='44'+$_.properties.COUNTY;NAME=$_.properties.NAME};geometry=$_.geometry} })
$geo = [pscustomobject]@{type='FeatureCollection';features=$feat} | ConvertTo-Json -Depth 20 -Compress
[IO.File]::WriteAllText("$out\ri_counties.geojson",$geo,(New-Object Text.UTF8Encoding $false))
# 3. HTML
$h = Get-Content "$PSScriptRoot\county_map_template.html" -Raw -Encoding UTF8
$h = $h.Replace('/*DATA*/',(ConvertTo-Json @($rows) -Compress)).Replace('/*GEO*/',$geo)
[IO.File]::WriteAllText("$out\county_food_insecurity_map.html",$h,(New-Object Text.UTF8Encoding $false))
"counties: $($rows.Count); features: $($feat.Count)"
