import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.drawing.spreadsheet_drawing import TwoCellAnchor
from PIL import Image as PILImage
import io
from pathlib import Path
from openpyxl.drawing.image import Image


src_wb = openpyxl.load_workbook('Prices  2017 - 2019.xlsx')
src_ws = src_wb.active

dst_wb = openpyxl.Workbook()
dst_ws = dst_wb.active
new_width = 60
cnt = 0;
row_checked = set()
cnt = 0
bad = 0
for i in src_ws._images:
    if i.height > 10:
        if i.anchor._from.col == 3:
            new_im = i
            p = 'unzip' / Path(i.path.lstrip('/'))
            p = str(p).replace('jpeg','jpg')
            try:
                d =(i._data())
                cnt += 1

            except Exception as e:
                bad += 1
                continue
                #print(new_im.path)
                #print('unzip' / Path(i.path.lstrip('/')))

            im = PILImage.open(io.BytesIO(d))
            old_height = im.height
            old_width = im.width
            print(f'{cnt} {bad} {old_height} {old_width}')
            row = i.anchor._from.row
            col = i.anchor._from.col
            cell = dst_ws.cell(row = row, column = col,value='')
            new_height = int(float(old_height) * new_width / old_width)
            dst_ws.row_dimensions[row].height = old_height;
            anchor_tag = f"{get_column_letter(i.anchor._from.col)}{i.anchor._from.row}"
            fname = f'img{cnt}.jpg'

            im.save(fname)


            row_checked.add(row)
            #print(new_im.anchor)
            _from = openpyxl.drawing.spreadsheet_drawing.AnchorMarker()
            to = openpyxl.drawing.spreadsheet_drawing.AnchorMarker()
            _from.row = i.anchor._from.row
            _from.col = i.anchor._from.col
            _from.colOff=0
            _from.rowOff=0
            to.colOff=00
            to.rowOff=00
            to.row = i.anchor._from.row+1
            to.col = i.anchor._from.col+1

            anchor = TwoCellAnchor(_from=_from, to=to)
            new_im = Image(fname)
            new_im.anchor = anchor

            # anchor_marker = openpyxl.drawing.spreadsheet_drawing.AnchorMarker(row=row, col=col)
            #new_anchor = OneCellAnchor(_from=anchor_marker)
            #new_im.anchor = new_anchor
            if row==221:
                break
            if False:
                print(f'{row} {old_height} {old_width} {new_height}')
            
            dst_ws.add_image(new_im)
            #new_im.width = new_width
            #new_im.height = new_height

dst_ws.column_dimensions['D'].width = new_width
dst_wb.save('t7.xlsx')
            

    

