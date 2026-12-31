import json, re
pairs = json.load(open("pairs.json", encoding="utf-8"))
net = open("net.txt").read().strip().split(",")
def rx(p): return "".join(".*" if c == "*" else re.escape(c) for c in p)
bad = {}
ok = 0
for (p, n), r in zip(pairs, net):
    py = re.fullmatch(rx(p), n, re.ASCII | re.IGNORECASE | re.DOTALL) is not None
    acc = p.isascii() and not set(p) & set("sS<>\"")
    if py != (r == "True"):
        bad.setdefault(acc, []).append((p, n, r))
    elif acc: ok += 1
print("accepted ok", ok, "accepted bad", len(bad.get(True, [])), "rejected bad", len(bad.get(False, [])))
print(bad.get(True, [])[:10]); print(bad.get(False, [])[:10])
