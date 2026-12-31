import random, json
random.seed(127)
alpha = ["a","B","l","R","E","e","p","d","f",".","*","*"," ","x","é","ı","K","\u212a","ß","1","_","[","]","-"]
names_alpha = [c for c in alpha if c != "*"] + ["ſ","ﬁ","İ","\u00e9".upper(),"P","D","F","l","r"]
pats = ["*.pdf","*LRE*.pdf","*","**","a*","*a","*.PDF","lre*","*.","*x*y*","[a].pdf","a-b*","*é*","*K*","*k*"]
pats += ["".join(random.choice(alpha) for _ in range(random.randint(1,6))) for _ in range(150)]
names = ["a.pdf","A.PDF","x.pdfx","LRE_1.pdf","lre.pdf","l r e.pdf",".pdf","pdf","a.pdf.bak","é.pdf","K.pdf","\u212a.pdf","[a].pdf","a"]
names += ["".join(random.choice(names_alpha) for _ in range(random.randint(1,7))) for _ in range(300)]
pairs = [(p,n) for p in pats for n in names if not p.endswith(".") and ".*" not in p and "?" not in p]
json.dump(pairs, open("pairs.json","w",encoding="utf-8"), ensure_ascii=False)
print(len(pairs))
