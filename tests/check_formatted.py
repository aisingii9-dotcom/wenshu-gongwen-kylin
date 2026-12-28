# 校验一键排版后的 docx：用法 check_formatted.py <文件> <检查项...>
# 检查项: subtitle sign pagenum leadblank
import sys, zipfile, re
path, checks = sys.argv[1], sys.argv[2:]
z=zipfile.ZipFile(path)
doc=z.read('word/document.xml').decode('utf-8')
settings=z.read('word/settings.xml').decode('utf-8') if 'word/settings.xml' in z.namelist() else ''
paras=re.findall(r'<w:p[ >].*?</w:p>',doc,re.S)
texts=[''.join(re.findall(r'<w:t[^>]*>([^<]*)</w:t>',p)) for p in paras]
ok=True
def report(name,cond,detail=''):
    global ok; ok = ok and cond
    print(('PASS' if cond else 'FAIL'),name,detail)
if 'subtitle' in checks:
    report('subtitle-own-para', any(t.startswith('——') for t in texts))
if 'leadblank' in checks:
    report('no-leading-blank', not any(t[:1] in (' ','　','\t') for t in texts if t.strip()))
if 'pagenum' in checks:
    report('even-odd-headers','evenAndOddHeaders' in settings)
    foots=[n for n in z.namelist() if re.match(r'word/footer\d+\.xml',n)]
    has_page=sum(1 for n in foots if "PAGE" in z.read(n).decode("utf-8"))>=2 or all('PAGE' in z.read(n).decode('utf-8') for n in foots)
    report('footers-have-page-field', len(foots)>=2 and has_page, str(foots))
if 'sign' in checks:
    report('sign-present', any('2026年12月28日' in t for t in texts))
sys.exit(0 if ok else 1)
