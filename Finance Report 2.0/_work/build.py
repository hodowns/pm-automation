import pathlib
w = pathlib.Path(__file__).parent
data = (w / 'data.json').read_text(encoding='utf-8')
tpl = (w / 'template.html').read_text(encoding='utf-8')
out = w.parent / 'finance_report_preview.html'
out.write_text(tpl.replace('__DATA__', data), encoding='utf-8')
print(out, out.stat().st_size)
