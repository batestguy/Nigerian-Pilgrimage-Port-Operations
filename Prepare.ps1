$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$file='apapa-20261219T074931Z.html'
$html=Get-Content "Public/Archive/$file" -Raw -Encoding utf8
foreach($mode in 'Public','Sample'){
 foreach($folder in 'Archive','Reports','Incoming/Apapa'){New-Item -ItemType Directory -Force "$mode/$folder" | Out-Null}
}
foreach($spec in @('Apapa Expected 11','ApapaA Awaiting 4','Apapa2 Berthed 64','Apapa3 Departed 82')){
 $id,$list,$n=$spec.Split(' ')
 $tables=[regex]::Matches($html,'(?s)<table id="'+$id+'".*?</table>')
 if($tables.Count -ne 1){throw $id}
 $rows=[regex]::Matches($tables[0].Value,'(?s)<tr>.*?</tr>')
 if($rows.Count -ne 1+[int]$n){throw $list}
 $csv=foreach($row in $rows){
  $fields=foreach($cell in [regex]::Matches($row.Value,'(?s)<t[hd][^>]*>(.*?)</t[hd]>')){
   $v=[Net.WebUtility]::HtmlDecode(($cell.Groups[1].Value -replace '<[^>]*>','')).Trim()
   if($row.Index -eq $rows[0].Index){$v=$v.ToUpperInvariant() -replace '\s+',''}
   '"'+$v.Replace('"','""')+'"'
  }
  $fields -join ','
 }
 foreach($mode in 'Sample','Public'){
  $dir="$mode/Incoming/Apapa/$list"
  New-Item -ItemType Directory -Force $dir | Out-Null
  if(Test-Path "$dir/input.csv"){throw "Existing input $dir"}
  $data=if($mode -eq 'Public'){$csv}else{
   $csv[0]
   if($list -eq 'Expected'){
    $line='"TEST SHIP","0012345","Test","Sat, December 19, 2026 09:00 AM","90","Test","Test","12MT"'
    $line
    $line
    $line.Replace('09:00 AM','15:00 PM')
   }
  }
  $data | Set-Content "$dir/input.csv" -Encoding utf8
 }
 $csv[0]
}
