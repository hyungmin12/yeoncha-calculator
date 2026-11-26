# dev/index.src.html + core.js + firebase-config.js -> ../index.html
import pathlib
d = pathlib.Path(__file__).parent
src = (d / 'index.src.html').read_text(encoding='utf-8')
core = (d / 'core.js').read_text(encoding='utf-8').split('if (typeof module')[0]
cfg = (d / 'firebase-config.js').read_text(encoding='utf-8')
(d.parent / 'index.html').write_text(src.replace('/*CONFIG*/', cfg).replace('/*CORE*/', core), encoding='utf-8')
print('built index.html')
