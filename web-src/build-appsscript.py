# يولّد Code_single.gs من Code.gs + Index.html (يشغَّل بعد gsbuild.py)
import base64,re
code=open('../apps-script/Code.gs',encoding='utf8').read()
code=re.sub(r"function doGet\(.*?\n\}\n",'',code,count=1,flags=re.S)
code='\n'.join(l for l in code.split('\n') if '@split-only' not in l)
b=base64.b64encode(open('../apps-script/Index.generated.html','rb').read()).decode()
chunks=[b[i:i+120] for i in range(0,len(b),120)]
head='''// مخازن بنبان: الربط بين البرنامج والشيت
// ملف واحد جاهز: لا تستخدميه مع Code.gs (استخدمي واحد بس)
var BB_SINGLE_ = true;
function doGet() {
  guardBundle_();
  var html = Utilities.newBlob(Utilities.base64Decode(PAGE_B64_.join(''))).getDataAsString('UTF-8');
  var endpoint = ScriptApp.getService().getUrl() || '';
  var configure = '<script>if(window.WPApi)window.WPApi.configure(' + JSON.stringify(endpoint) + ')</script>';
  html = html.replace('</head>', configure + '</head>');
  return HtmlService.createHtmlOutput(html)
    .setTitle('Warehouse Pro')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
'''
out=head+code+"\n// ===== الواجهة (Index.html) مدمجة هنا – لا تعدّلي هذا الجزء =====\nvar PAGE_B64_ = [\n"+",\n".join("'"+c+"'" for c in chunks)+"\n];\n"
open('../apps-script/Code_single.gs','w',encoding='utf8').write(out)
