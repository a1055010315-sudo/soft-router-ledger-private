"""Repair native status formatting after artifact export; preserve data and media.

The renderer accepts containsText rules without formulas and background-only fills,
but Excel/WPS need explicit formulas and solid foreground fills. Keep ordinary
cell fills as well, so task settlement cannot erase permanent status colors.
"""
import copy
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as E
from pathlib import Path

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
Q = lambda name: '{' + NS + '}' + name
E.register_namespace('', NS)
TASK_COLORS = {'DDEBF7', 'FFF2CC', 'FFC7CE', 'FDE2E2'}
STATUS = {
    '使用中': ('DCFCE7', '15803D'), '备用': ('F1F5F9', '64748B'),
    '待核实': ('FEF3C7', 'B45309'), '待核验': ('FEF3C7', 'B45309'),
    '故障': ('FEE2E2', 'B91C1C'), '停用': ('FEE2E2', 'B91C1C'),
}
ROUTE_STATUS = {**STATUS, '空闲': ('F1F5F9', '64748B'),
                '关闭': ('FEE2E2', 'B91C1C'), '未设置': ('F1F5F9', '64748B')}
REGION = {
    '南京及江苏': ('2563EB', 'FFFFFF'), '上海': ('E0E7FF', '4338CA'),
    '杭州及浙江': ('DCFCE7', '15803D'), '武汉及湖北': ('FFF1DA', 'D97706'),
    '佛山及广东': ('FEE2E2', 'BE123C'), '待核实': ('FEF3C7', 'B45309'),
    '待核验': ('FEF3C7', 'B45309'),
}


def packed(node):
    return E.tostring(node, encoding='utf-8', xml_declaration=True)


class Styles:
    def __init__(self, raw):
        self.tree = E.fromstring(raw)
        self.fonts = self.tree.find(Q('fonts'))
        self.fills = self.tree.find(Q('fills'))
        self.xfs = self.tree.find(Q('cellXfs'))
        self.dxfs = self.tree.find(Q('dxfs'))
        if self.dxfs is None:
            self.dxfs = E.Element(Q('dxfs'), {'count': '0'})
            after = self.tree.find(Q('cellStyles'))
            if after is None: after = self.xfs
            self.tree.insert(list(self.tree).index(after) + 1, self.dxfs)
        self.maps = {}

    def intern(self, group, element):
        cache = self.maps.setdefault(id(group), {E.tostring(v): i for i, v in enumerate(group)})
        key = E.tostring(element)
        if key in cache:
            return cache[key]
        index = len(group)
        group.append(element)
        group.set('count', str(len(group)))
        cache[key] = index
        return index

    def fill(self, color):
        fill = E.Element(Q('fill'))
        pattern = E.SubElement(fill, Q('patternFill'), {'patternType': 'solid'})
        E.SubElement(pattern, Q('fgColor'), {'rgb': 'FF' + color})
        E.SubElement(pattern, Q('bgColor'), {'indexed': '64'})
        return fill

    def color(self, cell):
        xf = self.xfs[int(cell.get('s', '0'))]
        fill = self.fills[int(xf.get('fillId', '0'))].find(Q('patternFill'))
        if fill is None or fill.get('patternType') != 'solid':
            return ''
        fg = fill.find(Q('fgColor'))
        return fg.get('rgb', '')[-6:].upper() if fg is not None else ''

    def paint(self, cell, bg, fg):
        xf = copy.deepcopy(self.xfs[int(cell.get('s', '0'))])
        font = copy.deepcopy(self.fonts[int(xf.get('fontId', '0'))])
        color = font.find(Q('color'))
        if color is None:
            color = E.SubElement(font, Q('color'))
        color.attrib.clear()
        color.set('rgb', 'FF' + fg)
        xf.set('fontId', str(self.intern(self.fonts, font)))
        xf.set('fillId', str(self.intern(self.fills, self.fill(bg))))
        xf.set('applyFill', '1')
        xf.set('applyFont', '1')
        cell.set('s', str(self.intern(self.xfs, xf)))

    def dxf(self, bg, fg):
        dxf = E.Element(Q('dxf'))
        font = E.SubElement(dxf, Q('font'))
        E.SubElement(font, Q('color'), {'rgb': 'FF' + fg})
        dxf.append(self.fill(bg))
        return self.intern(self.dxfs, dxf)

    def typography(self, cell, size):
        xf = copy.deepcopy(self.xfs[int(cell.get('s', '0'))])
        font = copy.deepcopy(self.fonts[int(xf.get('fontId', '0'))])
        for tag in ('name', 'sz', 'scheme'):
            for old in list(font.findall(Q(tag))): font.remove(old)
        E.SubElement(font, Q('sz'), {'val': str(size)})
        E.SubElement(font, Q('name'), {'val': 'Microsoft YaHei'})
        xf.set('fontId', str(self.intern(self.fonts, font)))
        xf.set('applyFont', '1')
        cell.set('s', str(self.intern(self.xfs, xf)))


def add_cf(tree, ranges, rules, styles, priority=10):
    if not ranges:
        return
    cf = E.Element(Q('conditionalFormatting'), {'sqref': ' '.join(ranges)})
    for formula, colors in rules:
        rule = E.SubElement(cf, Q('cfRule'), {'type': 'expression', 'priority': str(priority),
                            'dxfId': str(styles.dxf(*colors)), 'stopIfTrue': '1'})
        E.SubElement(rule, Q('formula')).text = formula
        priority += 1
    # Keep the OOXML worksheet element sequence valid.
    after = {'sheetPr','dimension','sheetViews','sheetFormatPr','cols','sheetData','sheetCalcPr',
             'sheetProtection','protectedRanges','scenarios','autoFilter','sortState','dataConsolidate',
             'customSheetViews','mergeCells','phoneticPr','conditionalFormatting'}
    at = max((i + 1 for i, n in enumerate(tree) if n.tag.split('}')[-1] in after), default=0)
    tree.insert(at, cf)


def contiguous(numbers, col):
    if not numbers:
        return []
    groups = []
    start = end = numbers[0]
    for n in numbers[1:]:
        if n == end + 1:
            end = n
        else:
            groups.append(f'{col}{start}:{col}{end}')
            start = end = n
    groups.append(f'{col}{start}:{col}{end}')
    return groups


def repair(path, kind):
    path = Path(path)
    with zipfile.ZipFile(path) as z:
        infos = z.infolist()
        data = {i.filename: z.read(i.filename) for i in infos}
    styles = Styles(data['xl/styles.xml'])
    shared = []
    if 'xl/sharedStrings.xml' in data:
        shared = [''.join(t.text or '' for t in n.iter(Q('t'))) for n in E.fromstring(data['xl/sharedStrings.xml'])]

    def value(cell):
        if cell is None:
            return ''
        if cell.get('t') == 'inlineStr':
            return ''.join(t.text or '' for t in cell.iter(Q('t')))
        v = cell.find(Q('v'))
        text = v.text or '' if v is not None else ''
        return shared[int(text)] if cell.get('t') == 's' and text else text

    def cell(row, col):
        n = row.get('r')
        found = next((c for c in row if c.get('r') == col + n), None)
        if found is None:
            found = E.SubElement(row, Q('c'), {'r': col + n})
        return found

    monitor_seed = {}
    if kind == 'monitor':
        for name in data:
            if re.fullmatch(r'xl/worksheets/sheet\d+\.xml', name):
                seed_tree = E.fromstring(data[name])
                seed = next((r for r in seed_tree.find(Q('sheetData')) if r.get('r') == '6'), None)
                if seed is not None:
                    monitor_seed = {col: cell(seed,col).get('s','0') for col in 'ABCDEF'}
                    break

    for name in list(data):
        if not re.fullmatch(r'xl/worksheets/sheet\d+\.xml', name):
            continue
        tree = E.fromstring(data[name])
        rows = list(tree.find(Q('sheetData')))
        if kind in ('inventory', 'routes', 'phones'):
            header_label = {'inventory':'IP/域名','routes':'Name配置位','phones':'手机编号'}[kind]
            headers = [int(r.get('r')) for r in rows if value(cell(r,'A')) == header_label]
            if not headers: raise ValueError('缺少三表标准表头：' + kind)
            for row in rows:
                n = int(row.get('r'))
                for target in row:
                    xf = styles.xfs[int(target.get('s','0'))]
                    font = styles.fonts[int(xf.get('fontId','0'))]
                    old_size = font.find(Q('sz'))
                    size = 10 if n >= min(headers) else float(old_size.get('val','10')) if old_size is not None else 10
                    if n == 2: size = 9
                    styles.typography(target,size)
            props = tree.find(Q('sheetPr'))
            if props is None:
                props = E.Element(Q('sheetPr'));tree.insert(0,props)
            accent = None
            if kind == 'phones':
                title = next((value(cell(r,'A')) for r in rows if r.get('r')=='1'),'')
                accent = next((color for label,color in [('家居','2563EB'),('调查','0F766E'),('夜场','7C3AED')] if label in title),None)
            elif kind == 'routes':
                title = next((value(cell(r,'A')) for r in rows if r.get('r')=='1'),'')
                accent = next((color for label,color in [('软路由1','0F766E'),('软路由2','2563EB'),('软路由3','7C3AED')] if label in title),None)
            else: accent = '0F766E'
            if accent:
                tab = props.find(Q('tabColor'))
                if tab is None: tab = E.Element(Q('tabColor'));props.insert(0,tab)
                tab.attrib.clear();tab.set('rgb','FF'+accent)
                if kind in ('phones','routes'):
                    header = next(r for r in rows if int(r.get('r'))==headers[0])
                    for target in header: styles.paint(target,accent,'FFFFFF')
        if kind == 'inventory':
            headers = [int(r.get('r')) for r in rows if value(cell(r, 'A')) == 'IP/域名']
            if len(headers) != 2:
                raise ValueError('IP库存必须有两个平台表头')
            # These columns belong to the permanent inventory palette, not tasks.
            for cf in list(tree.findall(Q('conditionalFormatting'))):
                refs = cf.get('sqref', '').split()
                if refs and all(re.fullmatch(r'[FH]\d+(?::[FH]\d+)?', ref) for ref in refs):
                    tree.remove(cf)
                elif any((f.text or '').startswith('AND($A') and '故障' in (f.text or '') for f in cf.iter(Q('formula'))):
                    tree.remove(cf)
            for lo, hi in [(headers[0]+1, headers[1]-2), (headers[1]+1, max(int(r.get('r')) for r in rows))]:
                records = [r for r in rows if lo <= int(r.get('r')) <= hi and value(cell(r, 'A'))]
                normal = {'F': [], 'H': []}
                allrows = []
                for row in records:
                    n = int(row.get('r')); allrows.append(n)
                    status = value(cell(row, 'H')).strip()
                    full_task = any(sum(styles.color(cell(row, c)) == color for c in 'ABCDEFGHI') >= 7 for color in TASK_COLORS)
                    if status == '故障':
                        for col in 'ABCDEFGHI':
                            styles.paint(cell(row, col), 'FFC7CE', '9C0006')
                        continue
                    for col, palette in [('F', REGION), ('H', STATUS)]:
                        target = cell(row, col)
                        if full_task or styles.color(target) in TASK_COLORS:
                            continue
                        normal[col].append(n)
                        colors = palette.get(value(target).strip())
                        if colors:
                            styles.paint(target, *colors)
                for col, palette in [('F', REGION), ('H', STATUS)]:
                    ranges = contiguous(normal[col], col)
                    if ranges:
                        first = normal[col][0]
                        add_cf(tree, ranges, [(f'${col}{first}="{label}"', colors) for label, colors in palette.items()], styles, 10 if col == 'H' else 30)
                if allrows:
                    # Fault overrides every column, including ordinary region/status colors.
                    ranges = [f'A{r}:I{r}' for r in allrows]
                    add_cf(tree, ranges, [(f'AND($A{allrows[0]}<>"",$H{allrows[0]}="故障")', ('FFC7CE','9C0006'))], styles, 1)
        elif kind == 'routes':
            for cf in list(tree.findall(Q('conditionalFormatting'))):
                if all(re.fullmatch(r'G\d+(?::G\d+)?',ref) for ref in cf.get('sqref','').split()): tree.remove(cf)
            normal = []
            records = [r for r in rows if re.fullmatch(r'Name(?:[1-9]|[1-5]\d|60)',value(cell(r,'A')))]
            if len(records)!=60: raise ValueError('软路由必须保留Name1～60')
            for row in records:
                full_task = any(sum(styles.color(cell(row,c)) == color for c in 'ABCDEFGH')>=6 for color in TASK_COLORS)
                target = cell(row,'G')
                if full_task or styles.color(target) in TASK_COLORS: continue
                normal.append(int(row.get('r')))
                colors = ROUTE_STATUS.get(value(target).strip())
                if colors: styles.paint(target,*colors)
            if normal:
                first=normal[0]
                add_cf(tree,contiguous(normal,'G'),[(f'$G{first}="{status}"',colors) for status,colors in ROUTE_STATUS.items()],styles)
        elif kind == 'phones':
            pass  # Rows are compacted before packTasks so metadata keeps correct row keys.
        elif kind == 'monitor':
            if not any(value(cell(r,'A')).startswith('手机编号') for r in rows):
                raise ValueError('监看表缺少六列表头')
            merges = tree.find(Q('mergeCells'))
            if merges is not None:
                for merge in list(merges):
                    nums = list(map(int, re.findall(r'\d+', merge.get('ref',''))))
                    if nums and max(nums) >= 6:
                        merges.remove(merge)
                merges.set('count', str(len(merges)))
                if not len(merges):
                    tree.remove(merges)
            for cf in list(tree.findall(Q('conditionalFormatting'))):
                if all(re.fullmatch(r'[CF]\d+(?::[CF]\d+)?', r) for r in cf.get('sqref','').split()):
                    tree.remove(cf)
            last = max([6] + [int(r.get('r')) for r in rows if int(r.get('r')) >= 6 and value(cell(r,'A')) not in ('','暂无账号')])
            for row in rows:
                n = int(row.get('r'))
                if n < 6 or n > last: continue
                identity = value(cell(row,'A'))
                if identity in ('','暂无账号'):
                    for col in 'ABCDEF': cell(row,col).set('s',monitor_seed.get(col,'0'))
                    if identity == '暂无账号':
                        target = cell(row,'A')
                        target.attrib.pop('t',None)
                        for child in list(target): target.remove(child)
                for col,formula in [
                    ('F', f'IF(OR(A{n}="",E{n}=""),"",TODAY()-INT(E{n}))'),
                    ('C', f'IF(A{n}="","",IF(E{n}="","日期待补",IF(F{n}<0,"日期异常",IF(F{n}>=7,"优先更新",IF(F{n}>=3,"建议更新","暂不需更新")))))'),
                ]:
                    target = cell(row,col)
                    prior = target.find(Q('f'))
                    if prior is None or prior.text != formula:
                        target.attrib.pop('t',None)
                        for child in list(target): target.remove(child)
                        E.SubElement(target,Q('f')).text = formula
            for col in ('C','F'):
                rules = [
                    (f'AND($A6<>"",ISNUMBER($E6),$F6>=0,$F6<3)', ('E8F5EC','166534')),
                    (f'AND($A6<>"",ISNUMBER($E6),$F6>=3,$F6<7)', ('FFF2CC','9C6500')),
                    (f'AND($A6<>"",ISNUMBER($E6),$F6>=7)', ('FCE8E8','C00000')),
                    (f'AND($A6<>"",ISNUMBER($E6),$F6<0)', ('FCE8E8','C00000')),
                ]
                add_cf(tree, [f'{col}6:{col}{last}'], rules, styles, 10 if col == 'C' else 20)
        else:
            raise ValueError('Unknown format kind: ' + kind)
        owned = list(tree.findall(Q('conditionalFormatting')))
        rules = [r for cf in owned for r in cf.findall(Q('cfRule'))]
        for priority, rule in enumerate(sorted(rules,key=lambda r:int(r.get('priority','999'))),1):
            rule.set('priority',str(priority))
        # New cells, when needed, remain in Excel's required column order.
        for row in rows:
            cells = list(row)
            cells.sort(key=lambda c: (len(re.sub(r'\d','',c.get('r',''))), re.sub(r'\d','',c.get('r',''))))
            for c in list(row): row.remove(c)
            row.extend(cells)
        data[name] = packed(tree)
    data['xl/styles.xml'] = packed(styles.tree)
    if kind == 'monitor':
        book = E.fromstring(data['xl/workbook.xml'])
        calc = book.find(Q('calcPr'))
        if calc is None: calc = E.SubElement(book, Q('calcPr'))
        calc.set('calcMode', 'auto'); calc.set('fullCalcOnLoad', '1')
        data['xl/workbook.xml'] = packed(book)
    replacement = path.with_name('.' + path.name + '.format-tmp')
    try:
        with zipfile.ZipFile(replacement, 'w') as z:
            for info in infos: z.writestr(info, data[info.filename])
        os.replace(replacement, path)
    finally:
        if replacement.exists(): replacement.unlink()


if __name__ == '__main__':
    repair(sys.argv[1], sys.argv[2])
