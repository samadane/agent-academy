"""Extract theme info from AIWorkshopTheme.thmx"""
import zipfile
from lxml import etree

thmx_path = r'c:\repos\agent-academy\AIWorkshopTheme.thmx'
with zipfile.ZipFile(thmx_path, 'r') as z:
    theme1 = z.read('theme/theme/theme1.xml')
    root = etree.fromstring(theme1)
    
    ns = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}
    
    name = root.get('name', 'Unknown')
    print(f'Theme name: {name}')
    print()
    
    clrScheme = root.find('.//a:clrScheme', ns)
    if clrScheme is not None:
        sname = clrScheme.get('name', '')
        print(f'Color scheme: {sname}')
        for child in clrScheme:
            tag = child.tag.split('}')[-1]
            for color_elem in child:
                color_tag = color_elem.tag.split('}')[-1]
                val = color_elem.get('val', color_elem.get('lastClr', 'N/A'))
                print(f'  {tag}: {color_tag} = {val}')
    
    print()
    
    fontScheme = root.find('.//a:fontScheme', ns)
    if fontScheme is not None:
        sname = fontScheme.get('name', '')
        print(f'Font scheme: {sname}')
        major = fontScheme.find('.//a:majorFont/a:latin', ns)
        minor = fontScheme.find('.//a:minorFont/a:latin', ns)
        if major is not None:
            print(f'  Major (heading) font: {major.get("typeface", "")}')
        if minor is not None:
            print(f'  Minor (body) font: {minor.get("typeface", "")}')
    
    print()
    
    # Check slide master 1 background
    pns = {
        'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
        'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
    }
    sm1 = z.read('theme/slideMasters/slideMaster1.xml')
    sm1_root = etree.fromstring(sm1)
    bg = sm1_root.find('.//p:cSld/p:bg', pns)
    if bg is not None:
        print('Slide Master 1 background:')
        print(etree.tostring(bg, pretty_print=True).decode()[:2000])
    
    # Check slide master 1 rels for images
    try:
        sm1_rels = z.read('theme/slideMasters/_rels/slideMaster1.xml.rels').decode('utf-8')
        print('\nSM1 rels:')
        print(sm1_rels[:2000])
    except KeyError:
        print('No SM1 rels found')
    
    # List all images
    images = [n for n in z.namelist() if '/media/' in n or '/images/' in n or n.endswith(('.png', '.jpg', '.jpeg', '.svg'))]
    print(f'\nImages ({len(images)}):')
    for img in images[:20]:
        print(f'  {img}')
