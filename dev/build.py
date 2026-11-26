# index.src.html + core.js -> ../index.html
import pathlib
d = pathlib.Path(__file__).parent
src = (d / 'index.src.html').read_text(encoding='utf-8')
core = (d / 'core.js').read_text(encoding='utf-8').split('if (typeof module')[0]
(d.parent / 'index.html').write_text(src.replace('/*CORE*/', core), encoding='utf-8')
print('built index.html')
