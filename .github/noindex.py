# Tilføjer <meta name="robots" content="noindex"> til alle HTML-sider i repoet,
# så Google og andre søgemaskiner ikke viser dem i søgeresultater.
# Siderne virker stadig for alle, der har linket.
import pathlib, re, sys

TAG = b'<meta name="robots" content="noindex, nofollow">'
HEAD = re.compile(rb'<head\b[^>]*>', re.IGNORECASE)
HAS = re.compile(rb'<meta[^>]+name=["\']?(robots|googlebot)["\']?', re.IGNORECASE)

root = pathlib.Path(sys.argv[1] if len(sys.argv) > 1 else '.')
changed = 0
for p in root.rglob('*.htm*'):
    if any(part.startswith('.') or part == 'node_modules' for part in p.relative_to(root).parts):
        continue
    data = p.read_bytes()
    if HAS.search(data):
        continue
    m = HEAD.search(data)
    if not m:
        continue
    data = data[:m.end()] + b'\n' + TAG + data[m.end():]
    p.write_bytes(data)
    changed += 1
    print('noindex:', p.relative_to(root))
print(f'{changed} fil(er) opdateret')
