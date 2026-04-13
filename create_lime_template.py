#!/usr/bin/env python3
"""Create template-lime.pptx by copying template.pptx and changing background to limegreen."""

import io
import os
import zipfile
from lxml import etree

TEMPLATE_PATH = 'template.pptx'
OUTPUT_PATH = 'template-lime.pptx'

# Limegreen color
LIME_BG_COLOR = '32CD32'

def create_lime_template():
    """Copy template.pptx and change slide background to limegreen."""
    with open(TEMPLATE_PATH, 'rb') as f:
        tmpl = f.read()

    with zipfile.ZipFile(io.BytesIO(tmpl), 'r') as src:
        all_names = src.namelist()
        slide_files = sorted(
            [n for n in all_names if n.startswith('ppt/slides/slide') and n.endswith('.xml')],
            key=lambda x: int(''.join(filter(str.isdigit, os.path.basename(x))))
        )
        # Prefer slide2 as the source for content
        source_slide = 'ppt/slides/slide2.xml' if 'ppt/slides/slide2.xml' in all_names else (slide_files[1] if len(slide_files) > 1 else slide_files[0])

        buf = io.BytesIO()
        with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as dst:
            for name in all_names:
                data = src.read(name)
                if name == source_slide:
                    # Modify the slide XML to add limegreen background
                    data = add_lime_background(data)
                elif name.startswith('ppt/slides/slide') and name.endswith('.xml'):
                    # For other slides, also add limegreen background (keep consistent)
                    data = add_lime_background(data)
                dst.writestr(name, data)

    buf.seek(0)
    with open(OUTPUT_PATH, 'wb') as f:
        f.write(buf.read())
    print(f"Created {OUTPUT_PATH} with limegreen background")


def add_lime_background(xml_data):
    """Add limegreen background to slide XML."""
    root = etree.fromstring(xml_data)

    # Define namespaces
    ns_p = 'http://schemas.openxmlformats.org/presentationml/2006/main'
    ns_a = 'http://schemas.openxmlformats.org/drawingml/2006/main'

    # Find or create cSld element
    cSld = root.find(f'.//{{{ns_p}}}cSld')
    if cSld is None:
        return xml_data

    # Find or create spTree
    spTree = cSld.find(f'{{{ns_p}}}spTree')
    if spTree is None:
        return xml_data

    # Check if there's already a bg element
    bg = cSld.find(f'{{{ns_p}}}bg')
    if bg is not None:
        cSld.remove(bg)

    # Create new background with solid fill
    new_bg = etree.SubElement(cSld, f'{{{ns_p}}}bg')
    bg_pr = etree.SubElement(new_bg, f'{{{ns_p}}}bgPr')
    solid_fill = etree.SubElement(bg_pr, f'{{{ns_a}}}solidFill')
    srgb_clr = etree.SubElement(solid_fill, f'{{{ns_a}}}srgbClr')
    srgb_clr.set('val', LIME_BG_COLOR)

    # Move bg before spTree
    cSld.insert(0, new_bg)

    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)


if __name__ == '__main__':
    create_lime_template()
