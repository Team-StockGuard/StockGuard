"""Build the offline distribution using only known project files."""
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from subprocess import check_output
from html import escape

root = Path(__file__).resolve().parent
files = ['StockGuard.html','stockguard.py','requirements.txt','docs/USER_GUIDE.md',
         'docs/DEVELOPER_GUIDE.md','examples/Notebook_draft.docx','examples/Risk_report.xlsx',
         'tests/test_stockguard.py','tests/test_ui.cjs']
files += [prefix + name + '.xlsx' for prefix in ('samples/','samples/icon_test/icon_test_')
          for name in ('stock','sales','suppliers','orders')]

def build():
    dest=root/'downloads'/'StockGuard.zip'
    dest.parent.mkdir(exist_ok=True)
    with ZipFile(dest,'w',ZIP_DEFLATED) as z:
        for name in files:
            z.write(root/name,name)
        readme=(root/'README.md').read_text()
        z.writestr('README.md','# StockGuard · Local edition\n\nOpen StockGuard.html to try the demo. To import Excel files, follow the instructions below.\n\n## Import your own Excel files'+readme.split('## Import your own Excel files',1)[1].split('See the [release checklist]')[0].rstrip()+'\n')
    print(dest)

def guides():
    """Optional, requires Pandoc only when rebuilding the web editions."""
    for role in ('user','developer'):
        body=check_output(['pandoc','-f','gfm','-t','html5',str(root/'docs'/(role.upper()+'_GUIDE.md'))],text=True)
        (root/'docs'/(role+'.html')).write_text('''<!doctype html><html lang="en"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>StockGuard | '''+escape(role.title())+''' guide</title>
<style>body{max-width:880px;margin:40px auto;padding:0 6%;font:17px/1.65 system-ui;color:#203c34}h1,h2,h3{letter-spacing:-.035em;line-height:1.2;margin-top:36px}a{color:#155841;font-weight:650}table{border-collapse:collapse;font-size:15px;width:100%;table-layout:fixed}td,th{padding:10px;border:1px solid #cedfd5;text-align:left;overflow-wrap:anywhere}th,pre{background:#eff6ee}pre{padding:14px;white-space:pre-wrap}code{overflow-wrap:anywhere}li{margin:8px 0}nav{position:sticky;top:0;background:white;padding:16px 0;border-bottom:1px solid #cedfd5} @media(max-width:600px){td,th{padding:5px;font-size:13px}}</style><nav><a href="../index.html">← StockGuard</a>　<a href="../StockGuard.html">Try the demo</a>　<a href="../downloads/StockGuard.zip" download>ZIP ↓</a></nav>'''+body+'</html>')

if __name__=='__main__':
    import sys
    if '--guides' in sys.argv:
        guides()
    build()
