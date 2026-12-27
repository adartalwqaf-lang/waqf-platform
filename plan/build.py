# يضع نص القواعد داخل صفحة النسخ. يُشغَّل بعد أي تعديل على firestore.rules
import html,re,os
os.chdir(os.path.dirname(os.path.abspath(__file__)))
r=open('../firestore.rules',encoding='utf-8').read();p=open('rules.html',encoding='utf-8').read()
st=re.search(r'<style>.*?</style>',p,re.S).group(0)
if '#t{' not in st:st=st.replace('</style>','#t{width:100%;height:220px;margin-top:14px;padding:10px;border:1px solid #cfdcda;border-radius:10px;font:12px/1.5 monospace;direction:ltr;text-align:left;box-sizing:border-box;resize:vertical}</style>')
open('rules.html','w',encoding='utf-8').write(f'''<!DOCTYPE html>
<html lang="ar" dir="rtl"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><meta name="robots" content="noindex"><title>تحديث قواعد الحماية</title>
{st}</head>
<body><main><h1>تحديث قواعد الحماية</h1><p>خطوة واحدة لمدير النظام، تفتح قاعدة البيانات لمنصة الخطة وتُبقي منصة الأوقاف كما هي.</p>
<button id="c">1. نسخ القواعد</button><p id="m" role="status"></p><a class="b" href="https://console.firebase.google.com/project/waqf-laith/firestore/rules" target="_blank" rel="noopener">2. فتح صفحة القواعد</a>
<textarea id="t" readonly spellcheck="false" aria-label="نص القواعد">
{html.escape(r)}</textarea></main>
<script>const t=document.getElementById('t'),m=document.getElementById('m'),ok=()=>m.textContent='تم النسخ. انتقل إلى الزر الثاني.';
document.getElementById('c').onclick=()=>{{const alt=()=>{{t.focus();t.select();t.setSelectionRange(0,t.value.length);let d=false;try{{d=document.execCommand('copy')}}catch(e){{}}d?ok():m.textContent='النص محدد الآن في المربع بالأسفل. اضغط Ctrl و C معًا لنسخه، أو في الجوال اختر «نسخ».'}};
if(navigator.clipboard)navigator.clipboard.writeText(t.value).then(ok,alt);else alt()}}</script></body></html>
''')
