head=open('head.html',encoding='utf8').read()
shim=open('shim.js',encoding='utf8').read()
libs='<script src="https://cdn.jsdelivr.net/npm/jsqr@1.4.0/dist/jsQR.js"></script>\n<script src="https://cdnjs.cloudflare.com/ajax/libs/qrcode-generator/1.4.4/qrcode.min.js"></script>'
body=open('body.html',encoding='utf8').read().replace('<script>/*LIBS*/</script>',libs).replace('/*DATA*/','{"items":[],"hist":[],"tx":[],"people":[]}')
open('../apps-script/Index.generated.html','w',encoding='utf8').write('<!doctype html>\n<html lang="ar" dir="rtl">\n<head>\n<meta charset="utf-8">\n<style>body{margin:0}[hidden]{display:none!important}</style>\n'+head+'\n'+shim+'\n<script>if(window.BB_FORCE_LOGIN===undefined)window.BB_FORCE_LOGIN=true</script></head>\n<body>\n'+body+'</body>\n</html>\n')
