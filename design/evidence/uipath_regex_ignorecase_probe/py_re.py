import re
all_ = "".join(chr(i) for i in range(0x10000) if not 0xD800 <= i <= 0xDFFF)
for c in all_:
    ms = [m.group() for m in re.finditer(re.escape(c), all_, re.I)]
    if len(ms) > 1:
        print(f"{ord(c):04X} " + ",".join(f"{ord(m):04X}" for m in ms))
