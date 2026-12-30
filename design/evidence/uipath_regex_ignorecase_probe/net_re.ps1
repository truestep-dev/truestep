param([string]$opt)
$sb = [Text.StringBuilder]::new()
for ($i = 0; $i -lt 0x10000; $i++) { if ($i -lt 0xD800 -or $i -gt 0xDFFF) { [void]$sb.Append([char]$i) } }
$all = $sb.ToString()
$o = [Text.RegularExpressions.RegexOptions]::IgnoreCase
if ($opt -eq 'inv') { $o = $o -bor [Text.RegularExpressions.RegexOptions]::CultureInvariant }
$out = [Collections.Generic.List[string]]::new()
foreach ($ch in $all.ToCharArray()) {
  $r = [regex]::new([regex]::Escape([string]$ch), $o)
  $ms = $r.Matches($all)
  if ($ms.Count -gt 1) { $out.Add(('{0:X4}' -f [int]$ch) + ' ' + (($ms | ForEach-Object { '{0:X4}' -f [int][char]$_.Value }) -join ',')) }
}
$out -join "`n"
