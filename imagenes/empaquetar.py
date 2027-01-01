# Reduce los PNG a paleta y los escribe en Imagenes.gs. Uso: python3 imagenes/empaquetar.py (requiere Pillow)
import base64, io, os
from PIL import Image
d = os.path.dirname(os.path.abspath(__file__))
out = '// Banners del formulario. Los generan imagenes/generar.js y imagenes/empaquetar.py.\nconst BANNERS = {\n'
for n in ('inicio', 'granel', 'bigbag', 'stock', 'reproceso', 'personal', 'orden'):
    f = io.BytesIO()
    Image.open(f'{d}/{n}.png').convert('RGB').quantize(128 if n == 'inicio' else 48, dither=Image.Dither.NONE).save(f, 'PNG', optimize=True)
    open(f'{d}/{n}.png', 'wb').write(f.getvalue())
    out += f"  {n}: '{base64.b64encode(f.getvalue()).decode()}',\n"
open(d + '/../Imagenes.gs', 'w').write(out + '};\n')
