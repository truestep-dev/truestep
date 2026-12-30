import runpy, sys
vb = runpy.run_path(sys.argv[1]); E = vb["UnresolvedVbExpression"]
def stops(c):
    try: vb["_vb_re_ignorecase"](chr(c)); return False
    except E: return True
def load(p):
    d={}
    for l in open(p):
        l=l.strip()
        if l: k,v=l.split(' '); d[int(k,16)]=frozenset(int(x,16) for x in v.split(','))
    return d
n=load(sys.argv[2]); p=load(sys.argv[3])
bad=[(c,d) for c in set(n)|set(p) for d in n.get(c,frozenset([c]))^p.get(c,frozenset([c])) if not stops(c) and not stops(d)]
nstop=sum(stops(c) for c in range(0x80,0x10000) if not 0xD800<=c<=0xDFFF)
print(sys.version.split()[0], "uncovered", [(hex(a),hex(b)) for a,b in bad], "stopped BMP", nstop)
