# Extracts Rhode Island county rows for 2019-2024 from the Feeding America Map the Meal Gap workbooks in data/MMG2026_Data_To_Share.zip.
# Needs Windows + Excel. The result (analysis/option3/ri_county_food_insecurity_2019_2024.csv) is committed so option3_analysis.ps1 can run without Excel.
$root = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent; $out = Join-Path $root 'analysis\option3'; New-Item -ItemType Directory -Force $out | Out-Null
$tmp = Join-Path $env:TEMP ("mmg_" + [guid]::NewGuid().ToString('N')); New-Item -ItemType Directory $tmp | Out-Null
Add-Type -A System.IO.Compression.FileSystem
$z=[IO.Compression.ZipFile]::OpenRead("$root\data\MMG2026_Data_To_Share.zip")
$files='MMG2025_2019-2023_Data_To_Share_v2.xlsx','MMG2026_2024_Data_To_Share.xlsx'
foreach($n in $files){ [IO.Compression.ZipFileExtensions]::ExtractToFile($z.GetEntry($n),"$tmp\$n",$true) }; $z.Dispose()
function Num($s){ $t=($s -replace '[^\d\.\-]',''); if($t -match '\d'){[double]$t}else{$null} }
$xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false; $rows=@()
foreach($n in $files){
  $wb=$xl.Workbooks.Open("$tmp\$n",0,$true);$ws=$wb.Worksheets.Item('County'); $cols=@{}; $snap=@()
  for($c=1;$c -le 25;$c++){ $h=$ws.Cells(1,$c).Text; $cols[$h]=$c; if($h -like '% FI *SNAP Threshold'){ $snap+=$c } }
  for($r=2;$r -le $ws.UsedRange.Rows.Count;$r++){ if($ws.Cells($r,1).Text -like '44*'){
    $g={param($h)Num $ws.Cells($r,$cols[$h]).Text}
    $rows += [pscustomobject]@{FIPS=$ws.Cells($r,1).Text;County=($ws.Cells($r,3).Text -replace ' County, Rhode Island','');Year=[int]$ws.Cells($r,4).Text
      FoodInsecurityRate=&$g 'Overall Food Insecurity Rate';FoodInsecurePersons=&$g '# of Food Insecure Persons Overall'
      PctFI_AtOrBelowSnapThreshold=Num $ws.Cells($r,$snap[0]).Text;PctFI_AboveSnapThreshold=Num $ws.Cells($r,$snap[1]).Text
      ChildFoodInsecurityRate=&$g 'Child Food Insecurity Rate';FoodInsecureChildren=&$g '# of Food Insecure Children'
      CostPerMeal=&$g 'Cost Per Meal';AnnualFoodBudgetShortfall=&$g 'Weighted Annual Food Budget Shortfall'} } }
  $wb.Close($false) }
$xl.Quit(); Remove-Item $tmp -Recurse -Force
$rows | Sort Year,FIPS | Export-Csv "$out\ri_county_food_insecurity_2019_2024.csv" -NoTypeInformation
"rows: $($rows.Count)"
