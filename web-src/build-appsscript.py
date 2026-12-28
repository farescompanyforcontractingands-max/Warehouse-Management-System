# يولّد Code_single.gs من Code.gs + Index.html (يشغَّل بعد gsbuild.py)
import base64,re
code=open('../apps-script/Code.gs',encoding='utf8').read()
code=re.sub(r"function doGet\(.*?\n\}\n",'',code,count=1,flags=re.S)
b=base64.b64encode(open('../apps-script/Index.generated.html','rb').read()).decode()
chunks=[b[i:i+120] for i in range(0,len(b),120)]
head='''// مخازن بنبان: الربط بين البرنامج والشيت
function doGet() {
  var html = Utilities.newBlob(Utilities.base64Decode(PAGE_B64_.join(''))).getDataAsString('UTF-8');
  return HtmlService.createHtmlOutput(html)
    .setTitle('مخازن بنبان')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
'''
out=head+code+"\n// ===== الواجهة (Index.html) مدمجة هنا – لا تعدّلي هذا الجزء =====\nvar PAGE_B64_ = [\n"+",\n".join("'"+c+"'" for c in chunks)+"\n];\n"
open('../apps-script/Code_single.gs','w',encoding='utf8').write(out)
