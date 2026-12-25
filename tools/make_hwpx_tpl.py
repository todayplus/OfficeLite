"""한글 문서(.hwpx) 저장용 기본 패키지 템플릿을 web/js/hwpx-tpl.js 로 만든다.
원본: 한컴 스켈레톤 기반 기본 템플릿(header.xml, section0.xml, content.hpf 등)."""
import base64, json, re, sys, pathlib

src = pathlib.Path(sys.argv[1])
out = pathlib.Path(sys.argv[2])

def mini(s):
    s = re.sub(r'>\s+<', '><', s.strip())
    return s

rd = lambda p: (src / p).read_text(encoding='utf-8')
header = mini(rd('Contents/header.xml'))
section = mini(rd('Contents/section0.xml'))
m = re.search(r'(<hs:sec [^>]*>)', section)
sec_open = m.group(1)
sp = re.search(r'(<hp:secPr .*?</hp:secPr>)', section).group(1)
# 자리표시자: 용지·여백·첫 쪽 감추기
sp = re.sub(r'<hp:pagePr [^>]*>', '<hp:pagePr landscape="{LANDSCAPE}" width="{W}" height="{H}" gutterType="LEFT_ONLY">', sp)
sp = re.sub(r'<hp:margin [^>]*/>', '<hp:margin header="{MH}" footer="{MF}" gutter="0" left="{ML}" right="{MR}" top="{MT}" bottom="{MB}"/>', sp)
sp = sp.replace('hideFirstHeader="0"', 'hideFirstHeader="{HFH}"').replace('hideFirstFooter="0"', 'hideFirstFooter="{HFF}"').replace('hideFirstPageNum="0"', 'hideFirstPageNum="{HFP}"')
for k in ['{LANDSCAPE}', '{W}', '{MH}', '{ML}', '{HFH}', '{HFF}', '{HFP}']:
    assert k in sp, k
hpf = mini(rd('Contents/content.hpf'))
tpl = {
    'header': header,
    'secOpen': sec_open,
    'secPr': sp,
    'hpf': hpf,
    'containerXml': mini(rd('META-INF/container.xml')),
    'containerRdf': rd('META-INF/container.rdf').strip(),
    'manifestXml': mini(rd('META-INF/manifest.xml')),
    'versionXml': mini(rd('version.xml')),
    'settingsXml': mini(rd('settings.xml')),
    'prvImage': base64.b64encode((src / 'Preview/PrvImage.png').read_bytes()).decode(),
}
js = ('/* 오피스 라이트 — 한글 문서(.hwpx) 저장용 기본 패키지 (tools/make_hwpx_tpl.py 로 생성) */\n'
      'window.OL = window.OL || {};\nwindow.OL.HWPX_TPL = ' + json.dumps(tpl, ensure_ascii=False, indent=0) + ';\n')
out.write_text(js, encoding='utf-8')
print(out, len(js))
