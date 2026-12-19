#!/usr/bin/env python3
# Recalcula a Content-Security-Policy do index.html.
# Correr SEMPRE depois de mexer em qualquer <script> em linha:  python3 csp.py index.html
import re, sys, hashlib, base64

CONNECT = "'self' https://aucnnpvdbvqwijamjokm.supabase.co"
path = sys.argv[1] if len(sys.argv)>1 else "index.html"
s = open(path, encoding="utf-8").read()

blocos = re.findall(r"<script(?![^>]*\bsrc=)[^>]*>(.*?)</script>", s, re.S)
hashes = " ".join("'sha256-%s'" % base64.b64encode(hashlib.sha256(b.encode("utf-8")).digest()).decode()
                  for b in blocos)
csp = ("default-src 'none'; "
       "script-src 'self' " + hashes + "; "
       "style-src 'self' 'unsafe-inline'; "
       "img-src 'self' data: blob:; "
       "font-src 'self' data:; "
       "connect-src " + CONNECT + "; "
       "worker-src 'self' blob:; child-src 'self' blob:; "
       "manifest-src 'self'; object-src 'none'; base-uri 'none'; form-action 'none'")
meta = '<meta http-equiv="Content-Security-Policy" content="' + csp + '">'

if re.search(r'<meta http-equiv="Content-Security-Policy"[^>]*>', s):
    s = re.sub(r'<meta http-equiv="Content-Security-Policy"[^>]*>', meta.replace("\\","\\\\"), s, count=1)
else:
    s = s.replace("<head>", "<head>\n" + meta, 1)
open(path, "w", encoding="utf-8").write(s)
print("CSP atualizada com", len(blocos), "hash(es) de script em linha.")
