# .NET の Regex の \w・\s・\d と、\b の語の文字("a" の後ろに境界が無い文字)を BMP の全文字(サロゲートを除く)で測り、範囲の一覧で書く
param([string]$Out = 'net11.txt')
$tests = [ordered]@{ w = { param($c) [regex]::IsMatch($c, '^\w$') }; s = { param($c) [regex]::IsMatch($c, '^\s$') };
  d = { param($c) [regex]::IsMatch($c, '^\d$') }; b = { param($c) -not [regex]::IsMatch('a' + $c, 'a\b') } }
$lines = New-Object System.Collections.Generic.List[string]
$lines.Add("# .NET $([Environment]::Version)")
foreach ($k in $tests.Keys) {
  $ranges = New-Object System.Collections.Generic.List[string]; $start = -1
  for ($i = 0; $i -le 0x10000; $i++) {
    $hit = $i -le 0xFFFF -and -not ($i -ge 0xD800 -and $i -le 0xDFFF) -and (& $tests[$k] ([string][char]$i))
    if ($hit -and $start -lt 0) { $start = $i } elseif (-not $hit -and $start -ge 0) { $ranges.Add(('{0:X4}-{1:X4}' -f $start, ($i - 1))); $start = -1 } }
  $lines.Add("$k " + ($ranges -join ' '))
}
Set-Content -Path $Out -Value $lines
