from pathlib import Path
from base64 import b64encode
from io import BytesIO
from PIL import Image
import cairosvg

ROOT=Path('/home/user/OIBAS_KORSALOGIC_T1')
LOGO_DIR=ROOT/'01_Организация'/'ЛОГО'
ICON_SOURCE=Path('/home/user/korsa_logo_processed.png')
INK='#1E1040'; ACCENT='#8B5CF6'; LIGHT='#A78BFA'; DARK='#160C36'; PALE='#F1EBFF'; GREY='#62606C'; WHITE='#FFFFFF'; BLACK='#111111'


def png_bytes(im):
    b=BytesIO(); im.save(b,format='PNG',optimize=True); return b.getvalue()

def recolor_icon(source,mode):
    im=source.convert('RGBA').copy(); px=im.load()
    for y in range(im.height):
        for x in range(im.width):
            r,g,b,a=px[x,y]
            if a==0: continue
            if mode=='black': px[x,y]=(17,17,17,a)
            elif mode=='white': px[x,y]=(255,255,255,a)
            elif mode=='light':
                lum=(r+g+b)/3
                # Retain the route/shield contrast, but lift the deep ink for dark backgrounds.
                px[x,y]=(255,255,255,a) if lum<95 else (167,139,250,a)
    return im

def data_uri(im):
    return 'data:image/png;base64,'+b64encode(png_bytes(im)).decode('ascii')

def svg_root(viewbox,w_mm,h_mm,content):
    return f'''<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="{w_mm}mm" height="{h_mm}mm" viewBox="0 0 {viewbox[0]} {viewbox[1]}">{content}</svg>'''

def horizontal_svg(icon_data,text_color=INK,tag_color=ACCENT,bg=None,mono=False):
    content=''
    if bg: content+=f'<rect width="1400" height="400" fill="{bg}"/>'
    content+=f'<image x="25" y="20" width="360" height="360" preserveAspectRatio="xMidYMid meet" xlink:href="{icon_data}"/>'
    content+=f'<text x="425" y="185" font-family="Times New Roman,serif" font-size="100" font-weight="700" fill="{text_color}">КорсаЛогик</text>'
    tagline_color=text_color if mono else tag_color
    content+=f'<text x="432" y="257" font-family="Times New Roman,serif" font-size="28" letter-spacing="3.1" fill="{tagline_color}">ЛОГИСТИКА · СКЛАД · ДОСТАВКА</text>'
    return svg_root((1400,400),180,51.43,content)

def sign_svg(icon_data,bg=None):
    content=''
    if bg: content+=f'<rect width="900" height="900" fill="{bg}"/>'
    content+=f'<image x="25" y="25" width="850" height="850" preserveAspectRatio="xMidYMid meet" xlink:href="{icon_data}"/>'
    return svg_root((900,900),45,45,content)

def vertical_svg(icon_data):
    content=f'<image x="105" y="25" width="490" height="490" preserveAspectRatio="xMidYMid meet" xlink:href="{icon_data}"/>'
    content+=f'<text x="350" y="635" text-anchor="middle" font-family="Times New Roman,serif" font-size="74" font-weight="700" fill="{INK}">КорсаЛогик</text>'
    content+=f'<text x="350" y="700" text-anchor="middle" font-family="Times New Roman,serif" font-size="25" letter-spacing="2.5" fill="{ACCENT}">ЛОГИСТИКА · СКЛАД · ДОСТАВКА</text>'
    return svg_root((700,760),92,100,content)

def app_svg(icon_data):
    content=f'<rect x="0" y="0" width="1024" height="1024" rx="190" fill="{DARK}"/>'
    content+=f'<image x="105" y="105" width="814" height="814" preserveAspectRatio="xMidYMid meet" xlink:href="{icon_data}"/>'
    return svg_root((1024,1024),60,60,content)

def save_pair(base_name,svg,px_width=2400):
    svg_path=LOGO_DIR/(base_name+'.svg')
    svg_path.write_text(svg,encoding='utf-8')
    cairosvg.svg2png(bytestring=svg.encode(),write_to=str(LOGO_DIR/(base_name+'.png')),output_width=px_width)
    cairosvg.svg2pdf(bytestring=svg.encode(),write_to=str(LOGO_DIR/(base_name+'.pdf')))

def overview_svg(color_uri,light_uri,mono_uri,app_uri,sign_uri):
    # A print-ready specimen sheet mirroring the reference's asset overview, with only KorsaLogik branding.
    c=[]
    c.append('<rect width="1600" height="1131" fill="#F4F2F8"/>')
    c.append('<rect x="44" y="44" width="1512" height="1043" rx="24" fill="#FFFFFF" stroke="#E5E1EE" stroke-width="2"/>')
    c.append(f'<text x="95" y="115" font-family="Times New Roman,serif" font-size="42" font-weight="700" fill="{INK}">ООО «КорсаЛогик» — комплект логотипа</text>')
    c.append(f'<text x="96" y="158" font-family="Times New Roman,serif" font-size="22" fill="{GREY}">Логистика · склад · доставка · защищённое обращение с данными</text>')
    c.append(f'<line x1="95" y1="188" x2="1505" y2="188" stroke="{ACCENT}" stroke-width="3"/>')
    # Primary horizontal version.
    c.append(f'<text x="95" y="232" font-family="Times New Roman,serif" font-size="22" font-weight="700" fill="{INK}">ОСНОВНАЯ ГОРИЗОНТАЛЬНАЯ ВЕРСИЯ</text>')
    c.append('<rect x="95" y="250" width="1410" height="195" rx="18" fill="#FFFFFF" stroke="#E5E1EE" stroke-width="2"/>')
    c.append(f'<image x="185" y="260" width="650" height="185" preserveAspectRatio="xMidYMid meet" xlink:href="{color_uri}"/>')
    # Dark background use.
    c.append(f'<text x="95" y="492" font-family="Times New Roman,serif" font-size="22" font-weight="700" fill="{INK}">ДЛЯ ТЁМНОГО ФОНА</text>')
    c.append(f'<rect x="95" y="510" width="690" height="190" rx="18" fill="{DARK}"/>')
    c.append(f'<image x="150" y="528" width="580" height="150" preserveAspectRatio="xMidYMid meet" xlink:href="{light_uri}"/>')
    # Monochrome print use.
    c.append(f'<text x="825" y="492" font-family="Times New Roman,serif" font-size="22" font-weight="700" fill="{INK}">МОНОХРОМНАЯ ПЕЧАТЬ</text>')
    c.append('<rect x="825" y="510" width="680" height="190" rx="18" fill="#FFFFFF" stroke="#E5E1EE" stroke-width="2"/>')
    c.append(f'<image x="900" y="528" width="540" height="150" preserveAspectRatio="xMidYMid meet" xlink:href="{mono_uri}"/>')
    # Sign, app icon and color system.
    c.append(f'<text x="95" y="752" font-family="Times New Roman,serif" font-size="21" font-weight="700" fill="{INK}">ЗНАК</text>')
    c.append(f'<image x="85" y="770" width="170" height="170" preserveAspectRatio="xMidYMid meet" xlink:href="{sign_uri}"/>')
    c.append(f'<text x="295" y="752" font-family="Times New Roman,serif" font-size="21" font-weight="700" fill="{INK}">ИКОНКА</text>')
    c.append(f'<image x="280" y="770" width="170" height="170" preserveAspectRatio="xMidYMid meet" xlink:href="{app_uri}"/>')
    c.append(f'<text x="515" y="752" font-family="Times New Roman,serif" font-size="21" font-weight="700" fill="{INK}">ЦВЕТОВАЯ ПАЛИТРА</text>')
    swatches=[(515,790,INK,'Основной',INK),(755,790,ACCENT,'Акцент',ACCENT),(995,790,LIGHT,'Лаванда',LIGHT),(1235,790,DARK,'Фон',DARK)]
    for x,y,col,title,hexv in swatches:
        c.append(f'<rect x="{x}" y="{y}" width="205" height="58" rx="10" fill="{col}"/>')
        c.append(f'<text x="{x}" y="{y+83}" font-family="Times New Roman,serif" font-size="16" font-weight="700" fill="{INK}">{title}</text>')
        c.append(f'<text x="{x}" y="{y+108}" font-family="Times New Roman,serif" font-size="16" fill="{GREY}">{hexv}</text>')
    c.append(f'<line x1="95" y1="1000" x2="1505" y2="1000" stroke="#E5E1EE" stroke-width="2"/>')
    c.append(f'<text x="95" y="1044" font-family="Times New Roman,serif" font-size="17" fill="{GREY}">PNG — для документов и экранов · PDF — для печати · SVG — масштабируемый мастер-файл</text>')
    return svg_root((1600,1131),297,210,''.join(c))


def main():
    LOGO_DIR.mkdir(parents=True,exist_ok=True)
    source=Image.open(ICON_SOURCE).convert('RGBA')
    color_uri=data_uri(source)
    black_icon=recolor_icon(source,'black'); black_uri=data_uri(black_icon)
    white_icon=recolor_icon(source,'white'); white_uri=data_uri(white_icon)
    light_icon=recolor_icon(source,'light'); light_uri=data_uri(light_icon)

    # Primary horizontal lockup and the common background / print variants.
    primary=horizontal_svg(color_uri)
    save_pair('korsalogic_horizontal_color',primary,2400)
    white_bg=horizontal_svg(color_uri,bg=WHITE)
    save_pair('korsalogic_horizontal_color_on-white',white_bg,2400)
    dark_bg=horizontal_svg(light_uri,text_color=WHITE,tag_color=LIGHT,bg=DARK)
    save_pair('korsalogic_horizontal_color_on-dark',dark_bg,2400)
    mono_black=horizontal_svg(black_uri,text_color=BLACK,tag_color=BLACK,mono=True)
    save_pair('korsalogic_horizontal_mono-black',mono_black,2400)
    mono_white=horizontal_svg(white_uri,text_color=WHITE,tag_color=WHITE,bg=DARK,mono=True)
    save_pair('korsalogic_horizontal_mono-white_on-dark',mono_white,2400)

    # Vertical lockup, standalone marks, and app/favicon assets.
    vertical=vertical_svg(color_uri)
    save_pair('korsalogic_vertical_color',vertical,1800)
    sign=sign_svg(color_uri)
    cairosvg.svg2png(bytestring=sign.encode(),write_to=str(LOGO_DIR/'Логотип_КорсаЛогик.png'),output_width=1200)
    cairosvg.svg2pdf(bytestring=sign.encode(),write_to=str(LOGO_DIR/'korsalogic_sign_color.pdf'))
    black_sign=sign_svg(black_uri)
    save_pair('korsalogic_sign_mono-black',black_sign,1200)
    app=app_svg(light_uri)
    save_pair('korsalogic_app-icon',app,1024)
    cairosvg.svg2png(bytestring=app.encode(),write_to=str(LOGO_DIR/'korsalogic_favicon-64.png'),output_width=64,output_height=64)

    # Retain a simple SVG wordmark with the exact company name.
    (LOGO_DIR/'Логотип_КорсаЛогик.svg').write_text(primary,encoding='utf-8')

    # One-page visual reference for use of the selected variants.
    overview=overview_svg(data_uri(Image.open(LOGO_DIR/'korsalogic_horizontal_color.png').convert('RGBA')),
                          data_uri(Image.open(LOGO_DIR/'korsalogic_horizontal_color_on-dark.png').convert('RGBA')),
                          data_uri(Image.open(LOGO_DIR/'korsalogic_horizontal_mono-black.png').convert('RGBA')),
                          data_uri(Image.open(LOGO_DIR/'korsalogic_app-icon.png').convert('RGBA')),
                          data_uri(Image.open(LOGO_DIR/'Логотип_КорсаЛогик.png').convert('RGBA')))
    cairosvg.svg2png(bytestring=overview.encode(),write_to=str(LOGO_DIR/'00_ОБЗОР_ЛОГОТИПА_КорсаЛогик.png'),output_width=2000,output_height=1414)
    cairosvg.svg2pdf(bytestring=overview.encode(),write_to=str(LOGO_DIR/'00_ОБЗОР_ЛОГОТИПА_КорсаЛогик.pdf'))

    guide='''# Логотип ООО «КорсаЛогик»\n\nПапка содержит основной знак и подготовленные варианты для документов, печати, тёмного фона и цифровых иконок.\n\n## Основные файлы\n\n- `Логотип_КорсаЛогик.png` — отдельный цветной знак, прозрачный фон; используется в колонтитулах и небольших местах.\n- `Логотип_КорсаЛогик.svg` — основной горизонтальный логотип с названием.\n- `korsalogic_horizontal_color.png/.pdf` — цветная горизонтальная версия.\n- `korsalogic_horizontal_color_on-white.png/.pdf` — цветная версия на белом фоне.\n- `korsalogic_horizontal_color_on-dark.png/.pdf` — версия для тёмного фона.\n- `korsalogic_horizontal_mono-black.png/.pdf` и `korsalogic_horizontal_mono-white_on-dark.png/.pdf` — монохромные версии.\n- `korsalogic_vertical_color.png/.pdf` — вертикальная компоновка.\n- `korsalogic_sign_mono-black.png/.pdf` — монохромный отдельный знак.\n- `korsalogic_app-icon.png/.pdf`, `korsalogic_favicon-64.png` — квадратная иконка и фавикон.\n- `00_ОБЗОР_ЛОГОТИПА_КорсаЛогик.png/.pdf` — лист с основными вариантами и палитрой.\n\n## Палитра\n\n- Глубокий фиолетовый — `#1E1040`\n- Фиолетовый акцент — `#8B5CF6`\n- Светлая лаванда — `#A78BFA`\n- Тёмный фон — `#160C36`\n\nВарианты сделаны из выбранного знака «посылка — маршрут — защищённая доставка». Основной PNG-знак растровый; SVG/PDF-компоновки сохраняют векторный текст и используют знак высокого разрешения. Для печати предпочтителен PDF; для Word и презентаций — PNG.\n'''
    (LOGO_DIR/'README_логотип.md').write_text(guide,encoding='utf-8')

if __name__=='__main__':
    main()
