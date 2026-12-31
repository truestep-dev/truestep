$pairs = Get-Content -Raw -Encoding utf8 pairs.json | ConvertFrom-Json
$out = foreach($p in $pairs){ [System.IO.Enumeration.FileSystemName]::MatchesWin32Expression($p[0], $p[1], $true) }
$out -join "," | Set-Content net.txt
