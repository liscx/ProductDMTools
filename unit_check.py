"""价格匹配后在当前工作表追加单价和核验结果。"""
import math
import re
from collections import defaultdict
from copy import copy
from openpyxl.styles import PatternFill


MIN_OTHER = 5
LIMIT = 2

def quantity(value):
    match = re.match(r'^\s*(\d+(?:\.\d+)?)', str(value))
    if match:
        q = float(match[1])
        if math.isfinite(q) and q > 0:
            return q

def reference(values, position):
    """已排序序列，剔除当前记录后取中位数。"""
    n = len(values) - 1
    if n < MIN_OTHER:
        return None
    def at(j):
        return values[j + (j >= position)][0]
    return (at((n - 1)//2) + at(n//2)) / 2

def audit(ws, header, price_col):
    columns = {re.sub(r'\s+', '', str(c.value)): c.column for c in ws[header]}
    pack = next((columns[k] for k in ('内包装规格','内包装规格（如有）','内包装规格(如有)') if k in columns), None)
    if not pack:
        return
    titles = ['单价','核验结果','是否需要人工核验']
    # 可选列暂不输出：包装数量、基础单位、小类中位价、规格中位价、偏差倍数、提示。
    for offset, title in enumerate(titles, 1):
        cell = ws.cell(header, price_col + offset, title)
        cell._style = copy(ws.cell(header,price_col)._style)
        ws.column_dimensions[cell.column_letter].width = 23 if offset == 3 else 18
    groups = defaultdict(list)
    specs = defaultdict(list)
    keys = []
    for aliases in [('胶带宽度(mm)','宽度(mm)','带宽(mm)'), ('胶带长度(m)','每卷长度(m)','长度(m)','卷长(m)','长度'),
                    ('厚度(mm)','胶带厚度(mm)','铝箔厚度(mm)','厚度(μm)'), ('外部尺寸(mm)',),('样式',),
                    ('内页数量','册页数量','背宽'), ('幅面',)]:
        idx = next((columns[h] for h in aliases if h in columns),None)
        if idx:
            keys.append(idx)
    def text(row, col):
        return str(ws.cell(row,col).value or '').strip() if col else ''
    for row in range(header+1, ws.max_row+1):
        raw = text(row,pack)
        q = quantity(raw)
        if not q:
            continue
        try:
            value = float(ws.cell(row,price_col).value) / q
        except (ValueError,TypeError,OverflowError):
            continue
        if not math.isfinite(value) or value <= 0:
            continue
        cell = ws.cell(row,price_col+1,value)
        cell._style = copy(ws.cell(row,price_col)._style)
        cell.number_format = '0.00####'
        cat = text(row, columns.get('新末级名称')) or ws.title
        unit = re.match(r'\s*\d+(?:\.\d+)?\s*([一-龥a-zA-Z]+)',raw)
        base = unit[1].removesuffix('装') if unit else ''
        if base=='只':
            base='个'
        if cat in ('资料册','胶装本','螺旋本') and base=='个':
            base='本'
        groups[cat,base].append((value,row))
        attrs = tuple(text(row,j) for j in keys)
        if attrs and all(a not in ('','-','未知') and 'AI' not in a for a in attrs):
            specs[cat,base,attrs].append((value,row))
    refs = {}
    for pool in (groups,specs):
        for values in pool.values():
            values.sort()
            for pos,(_,row) in enumerate(values):
                mid = reference(values,pos)
                if mid:
                    refs[row] = mid
    for values in groups.values():
        for value,row in values:
            mid = refs.get(row)
            label = '样本不足' if not mid else '单价偏高' if value>mid*LIMIT else '单价偏低' if value<mid/LIMIT else '正常'
            cell = ws.cell(row,price_col+2,label)
            cell._style = copy(ws.cell(row,price_col)._style)
            if label.startswith('单价'):
                cell.fill = PatternFill('solid',fgColor='FFDDAD')
            review = ws.cell(row, price_col+3, '否' if label == '正常' else '是')
            review._style = copy(cell._style)
            # ws.cell(row,price_col+4,mid)
            # if mid: ws.cell(row,price_col+5,value/mid)

