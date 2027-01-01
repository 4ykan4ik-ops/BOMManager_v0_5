"""Soft section colors; shared by the native UI and XLSX exporter."""
import colorsys,json,os,re,tempfile
from pathlib import Path

SUGGESTED={
    "Документация":"#F3F0EA",
    "Комплексы":"#ECE6EE",
    "Сборочные единицы":"#EADFD0",
    "Детали":"#FBF6EC",
    "Стандартные изделия":"#E9EEDC",
    "Прочие изделия":"#F2E2DA",
    "Материалы":"#F1E8CD",
    "Комплекты":"#E8E6DC",
    "Другие разделы":"#F1F1EF",
}
DEFAULTS={section:None for section in SUGGESTED}
# A new version starts uncolored, without changing any saved 0.4 palette.
CONFIG=Path(os.getenv("APPDATA",str(Path.home())))/"KOMPAS BOM Manager"/"palette_v05.json"
def soft_color(value):
    if not isinstance(value,str) or not re.fullmatch(r"#[0-9a-fA-F]{6}",value):
        raise ValueError("Некорректный цвет")
    rgb=tuple(int(value[i:i+2],16)/255 for i in (1,3,5))
    h,l,s=colorsys.rgb_to_hls(*rgb)
    if l<0.85 or s>0.55 and l<0.94:
        l=max(l,0.88);s=min(s,0.38)
        rgb=colorsys.hls_to_rgb(h,l,s)
    return "#"+"".join(f"{round(x*255):02X}" for x in rgb)
def normalize(palette=None):
    p=DEFAULTS.copy()
    for name,value in (palette or {}).items():
        if name in p and value is not None and value!='':
            try:p[name]=soft_color(value)
            except ValueError:pass
    return p
def load_palette(path=None):
    path=Path(path or CONFIG)
    try:
        data=json.loads(path.read_text(encoding="utf-8"))
        return normalize(data if isinstance(data,dict) else {})
    except (OSError,ValueError):return normalize()
def save_palette(palette,path=None):
    path=Path(path or CONFIG);path.parent.mkdir(parents=True,exist_ok=True)
    fd,tmp=tempfile.mkstemp(prefix="palette_",suffix=".json",dir=path.parent)
    try:
        with os.fdopen(fd,"w",encoding="utf-8") as f:json.dump(normalize(palette),f,ensure_ascii=False,indent=2)
        os.replace(tmp,path)
    finally:
        if os.path.exists(tmp):os.unlink(tmp)
def color_key(section):return section if section in DEFAULTS else "Другие разделы"
def tag(section):return "section:"+color_key(section)
