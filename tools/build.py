"""index.html을 apps-script/Code.gs 안에 넣어, Code.gs 하나만 붙여 넣으면 화면까지 열리게 만듭니다.
사용: python3 tools/build.py  (index.html이나 Code.gs를 고친 뒤 실행)"""
import json, pathlib, re
root = pathlib.Path(__file__).resolve().parent.parent
page = (root / 'index.html').read_text(encoding='utf-8')
page = page.replace('<script src="config.js"></script>\n', '')
code_path = root / 'apps-script' / 'Code.gs'
code = code_path.read_text(encoding='utf-8')
marker = '/* ---------- 화면 (tools/build.py가 index.html로 자동 생성, 직접 고치지 마세요) ---------- */'
code = code.split(marker)[0].rstrip() + '\n\n' + marker + '\nconst PAGE_HTML = ' + json.dumps(page, ensure_ascii=False).replace('</', '<\\/') + ';\n'
code_path.write_text(code, encoding='utf-8')
print('ok', len(code))
