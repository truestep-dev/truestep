# ForEachFileX の Filter の照合（知見519）

- gen.py：パターンと名前の組（47,100）を pairs.json に作る（seed 127）
- net.ps1：pwsh（.NET 11.0.1）の `FileSystemName.MatchesWin32Expression(パターン, 名前, ignoreCase: $true)` の結果を net.txt に
- cmp.py：codegen と同じ正規表現（`*` → `.*`、ほかは re.escape、`re.ASCII | re.IGNORECASE | re.DOTALL` の fullmatch）と比べる

結果：codegen が受け付ける形（ASCII だけ、`s`・`S`・`?`・`<>"` なし、`.*`・末尾の `.` なし）の 29,516 組はすべて一致。
食い違ったのは受け付けない形の 34 組だけ（`*é*` と `É`：.NET の ToUpperInvariant は ASCII でない文字も大文字にする）。

BMP の ASCII でない文字で ToUpperInvariant が ASCII になるのは U+017F（ſ → S）だけ。OrdinalIgnoreCase で ASCII の英字と等しい ASCII でない文字は無い。

```
python3 gen.py && pwsh -NoProfile -File net.ps1 && python3 cmp.py
```
