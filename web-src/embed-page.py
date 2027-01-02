# يولّد apps-script/Code_single.gs = رأس doGet + جسم Code.gs + الواجهة web-src/app-page.html (مشفّرة base64)
# التشغيل من مجلد web-src:  python3 embed-page.py
import base64,re,os
here=os.path.dirname(os.path.abspath(__file__))
code=open(os.path.join(here,'../apps-script/Code.gs'),encoding='utf8').read()
code=re.sub(r"function doGet\(.*?\n\}\n",'',code,count=1,flags=re.S)
code='\n'.join(l for l in code.split('\n') if '@split-only' not in l)
b=base64.b64encode(open(os.path.join(here,'app-page.html'),'rb').read()).decode()
chunks=[b[i:i+76] for i in range(0,len(b),76)]
head='''// مخازن بنبان: الربط بين البرنامج والشيت
// ملف واحد جاهز: لا تستخدميه مع Code.gs (استخدمي واحد بس)
var BB_SINGLE_ = true;
function doGet() {
  guardBundle_();
  var html = Utilities.newBlob(Utilities.base64Decode(PAGE_B64_.join(''))).getDataAsString('UTF-8');
  var endpoint = ScriptApp.getService().getUrl() || '';
  var configure = '<script>window.WP_API_ENDPOINT=' + JSON.stringify(endpoint) + ';try{localStorage.setItem(\\'wp-webapp-url\\',' + JSON.stringify(endpoint) + ')}catch(e){}</script>';
  html = html.replace('</head>', configure + '</head>');
  return HtmlService.createHtmlOutput(html)
    .setTitle('Warehouse Pro')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
'''
out=head+code+"\n// ===== الواجهة (Index.html) مدمجة هنا – لا تعدّلي هذا الجزء =====\nvar PAGE_B64_ = [\n"+",\n".join("'"+c+"'" for c in chunks)+"\n];\n"
open(os.path.join(here,'../apps-script/Code_single.gs'),'w',encoding='utf8',newline='').write(out)
