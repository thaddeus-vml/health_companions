"""Build: python src/build.py 1.0.0  -> studio.js and themes/*/*/theme.js (assets inlined)."""
import base64,io,json,os,re,sys
from PIL import Image
ROOT=os.path.dirname(os.path.dirname(os.path.abspath(__file__))); V=sys.argv[1] if len(sys.argv)>1 else '1.0.0'
s=open(os.path.join(ROOT,'src','studio.src.js')).read().replace('__VERSION__',V)
open(os.path.join(ROOT,'studio.js'),'w').write(s); print('studio.js',len(s))
def uri(path):
    if path.endswith('.png'):
        im=Image.open(path).convert('RGBA'); q=im.quantize(colors=96,method=Image.Quantize.FASTOCTREE); b=io.BytesIO(); q.save(b,'PNG',optimize=True)
        return 'data:image/png;base64,'+base64.b64encode(b.getvalue()).decode()
    return 'data:image/jpeg;base64,'+base64.b64encode(open(path,'rb').read()).decode()
for c in sorted(os.listdir(os.path.join(ROOT,'themes'))):
    for br in sorted(os.listdir(os.path.join(ROOT,'themes',c))):
        d=os.path.join(ROOT,'themes',c,br); j=json.load(open(os.path.join(d,'theme.json')))
        j['img']={k:(uri(os.path.join(d,v)) if v else None) for k,v in j['img'].items()}
        # Fonts travel inside theme.js: artifact iframes can block font-src and fetch, never the script itself.
        j['fontData']={f:base64.b64encode(open(os.path.join(ROOT,'fonts',f),'rb').read()).decode() for f in sorted(set(j['files'].values()))}
        out='/* %s/%s theme, Health Companions studio %s. Built from theme.json; do not edit by hand. */\nHC.theme(%s,%s);\n'%(c,br,V,json.dumps(c+'/'+br),json.dumps(j,separators=(',',':')))
        open(os.path.join(d,'theme.js'),'w').write(out); print(c+'/'+br,len(out))
