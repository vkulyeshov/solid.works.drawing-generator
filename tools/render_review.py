"""Render PDF drawings and make a labelled contact sheet for visual review."""
from pathlib import Path
import argparse
import sys

sys.dont_write_bytecode = True
import pypdfium2 as pdfium
from PIL import Image, ImageDraw, ImageFont


def render(source, output):
    output.mkdir(parents=True, exist_ok=True)
    thumbnails = []
    font = ImageFont.truetype('C:/Windows/Fonts/arial.ttf', 15)
    for pdf in sorted(source.glob('*.pdf')):
        with pdfium.PdfDocument(pdf) as document:
            for index, page in enumerate(document):
                picture = page.render(scale=1.5).to_pil().convert('RGB')
                path = output / (pdf.stem + '-' + str(index + 1) + '.png')
                picture.save(path)
                thumb = picture.copy()
                thumb.thumbnail((370, 480))
                tile = Image.new('RGB', (400, 530), '#e6e6e6')
                tile.paste(thumb, ((400 - thumb.width) // 2, 35))
                ImageDraw.Draw(tile).text((8, 8), pdf.stem[:38], font=font, fill='black')
                thumbnails.append(tile)
    for first in range(0, len(thumbnails), 9):
        batch = thumbnails[first:first + 9]
        sheet = Image.new('RGB', (1200, 530 * ((len(batch) + 2) // 3)), 'white')
        for index, tile in enumerate(batch):
            sheet.paste(tile, ((index % 3) * 400, (index // 3) * 530))
        sheet.save(output / ('contact-' + str(first // 9 + 1) + '.png'))
    print('Rendered', len(thumbnails), 'pages into', output)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('pdf_directory', type=Path)
    parser.add_argument('output_directory', type=Path)
    args = parser.parse_args()
    render(args.pdf_directory.resolve(), args.output_directory.resolve())
