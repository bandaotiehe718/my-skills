"""生成可视化验收报告。python3 report.py --schema 查看输入结构。"""
import json
import os
import sys
import unicodedata
import warnings
from tempfile import TemporaryDirectory
from collections import Counter
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.utils import get_column_letter

try:
    from PIL import Image
except ImportError:
    Image = None

image_formats = {'.png': 'PNG', '.jpg': 'JPEG', '.jpeg': 'JPEG', '.webp': 'WEBP'}

base = '编号 模块 依据 检查点 条件及步骤 '
end = '期望 实际 结论 证据 原因及补测'
fields = {
    '缺陷清单': '缺陷编号 关联检查编号 所属模块 缺陷标题 优先级 影响 前置条件 复现步骤 期望 实际 复测结果 初步归属 判断依据 证据',
    '接口与页面数据核对表': base+'接口及方法 参数及批次 字段路径及业务键 原值 组件位置 换算规则 '+end,
    '功能测试记录': base+end,
    'UI视觉检查记录': base+'视口 '+end,
}
bug, *checks = fields
schema = {'环境及范围':'', **{k:[dict.fromkeys(v.split(),'')] for k,v in fields.items()}}
schema[bug][0]['关联检查编号'] = ['']
states = ['通过','失败','未验证']

def require(ok, msg):
    if not ok:
        raise ValueError(msg)

def check_image(target, expected, key):
    if Image is None:
        warnings.warn('缺少 Pillow，仅检查截图路径和大小。交付前请逐张打开核对。')
        return
    try:
        with Image.open(target) as image:
            actual = image.format
            image.verify()
        # verify 检查文件结构，重新打开并解码才能发现部分像素数据截断。
        with Image.open(target) as image:
            image.load()
    except (OSError, SyntaxError, ValueError, Image.DecompressionBombError) as exc:
        raise ValueError(f'{key} 截图无法完整读取：{target.name}') from exc
    require(actual == expected, f'{key} 截图格式 {actual} 与扩展名不符：{target.name}')


def evidence_files(value, directory, key, checked=None):
    """旧版文字证据照常写入。数组中的截图须能随报告目录一起移动。"""
    if isinstance(value, str):
        return []
    require(isinstance(value, list), f'{key} 证据应为文字或截图路径数组')
    if checked is None:
        checked = set()
    files = []
    for name in value:
        require(isinstance(name, str) and name.strip(), f'{key} 截图路径为空')
        path = Path(name)
        require(not path.is_absolute() and '..' not in path.parts
                and not any(ch in name for ch in ':?#\\'), f'{key} 需要相对路径：{name}')
        expected = image_formats.get(path.suffix.lower())
        require(expected, f'{key} 不支持的截图格式：{name}')
        target = (directory / path).resolve()
        require(directory in target.parents and target.is_file() and target.stat().st_size,
                f'{key} 截图缺失、为空或超出报告目录：{name}')
        if (target, expected) not in checked:
            check_image(target, expected, key)
            checked.add((target, expected))
        files.append(path.as_posix())
    return files


def line_count(value, width):
    # Excel 的列宽按字符计，中文通常占两个单位。给换行和内边距预留空间。
    count = 0
    for line in str(value).split('\n'):
        units = sum(2 if unicodedata.east_asian_width(ch) in 'WF' else 1 for ch in line)
        count += max(1, (units + width - 1) // width)
    return count


def jump(cell, sheet, address):
    cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{sheet}'!{address}")
    cell.font = Font(name='微软雅黑', size=11, color='135DAA', underline='single')


def save_checked(wb, out):
    # 先完整写入并回读，再独占发布。失败和并发重试不会留下半份报告。
    with TemporaryDirectory(dir=out.parent) as folder:
        temp = Path(folder) / 'report.xlsx'
        wb.save(temp)
        check = load_workbook(temp)
        try:
            require(wb.sheetnames == check.sheetnames, '工作表回读失败')
            for sheet in wb:
                saved = check[sheet.title]
                require(saved.dimensions == sheet.dimensions, sheet.title + ' 行列数回读失败')
                for row in sheet.iter_rows():
                    for cell in row:
                        if cell.hyperlink:
                            link = saved[cell.coordinate].hyperlink
                            require(link and link.target == cell.hyperlink.target
                                    and link.location == cell.hyperlink.location,
                                    sheet.title + cell.coordinate + ' 链接回读失败')
        finally:
            check.close()
        os.link(temp, out)


def build(data, out):
    out = Path(out)
    directory = out.parent.resolve()
    evidence = []
    sources = []
    checked = set()
    require(set(data)==set(schema) and isinstance(data['环境及范围'],str) and data['环境及范围'].strip(),'请按 --schema 填写环境及所有表')
    ids, failures, linked, risks, counts = set(), set(), set(), [], Counter()
    for name in checks+[bug]:
        require(isinstance(data[name],list),name)
        for row_num, r in enumerate(data[name], 2):
            require(set(r)==set(fields[name].split()), f'{name} 字段不符')
            key = r.get('编号',r.get('缺陷编号'))
            require(isinstance(key, str) and key and key == key.strip() and key not in ids,
                    f'{name} 第 {row_num} 行编号为空、首尾有空白或重复')
            ids.add(key)
            value = r['证据']
            if r.get('结论') == '未验证' and value is None:
                value = ''
            files = evidence_files(value, directory, key, checked)
            if isinstance(value, list) and r.get('结论') != '未验证':
                require(files, f'{key} 截图列表为空')
            if files:
                sources.append((name, row_num, len(evidence) + 2, len(files)))
                for number, path in enumerate(files, 1):
                    evidence.append([key, name, r.get('检查点', r.get('缺陷标题')), number, path])
            if name==bug:
                refs=r['关联检查编号']
                require(isinstance(refs, list) and refs
                        and all(isinstance(ref, str) and ref in failures for ref in refs),
                        key+' 只能关联失败项')
                linked.update(refs)
                require(r['优先级'] in ('P0','P1','P2'),key+' 优先级有误')
                required=fields[name].split()
            else:
                state=r['结论']
                require(state in states,key+' 结论无效')
                counts[state]+=1
                required=fields[name].split()[:-1]
                if state=='失败':
                    failures.add(key)
                if state=='未验证':
                    required=['模块','检查点','原因及补测']
                    risks.append([key,r['模块'],r['检查点'],r['原因及补测']])
            for col in required:
                if col=='关联检查编号':
                    continue
                val=str(r[col]).strip()
                require(r[col] is not None and val and val not in ('待填','TODO','待补','-'),key+' 缺少'+col)
    require(counts and failures==linked,'没有检查记录或存在未关联缺陷的失败项')
    wb=Workbook()
    wb.remove(wb.active)
    def sheet(title, headers, rows):
        ws=wb.create_sheet(title)
        ws.freeze_panes='B2'
        for i,row in enumerate([headers]+rows,1):
            lines = 1
            for j,v in enumerate(row,1):
                if isinstance(v, list):
                    if headers[j-1] == '证据':
                        v = f'查看 {len(v)} 张截图' if v else ''
                    else:
                        v = '、'.join(v)
                column = get_column_letter(j)
                if i == 1:
                    width = 18 if v in ('编号','结论','优先级','模块','序号') else 36
                    ws.column_dimensions[column].width = 54 if v in ('结果','截图文件') else width
                else:
                    lines = max(lines, line_count(v, int(ws.column_dimensions[column].width) - 4))
                if isinstance(v,str):
                    require(len(v)<=32767,'请将长证据另存后引用路径')
                c=ws.cell(i,j,v)
                if isinstance(v,str):
                    c.data_type='s'
                color='174566' if i==1 else {'失败':'FFD6D6','未验证':'FFEDBD','通过':'D3F4E5'}.get(v,'EEF5FA' if i%2==0 else 'FFFFFF')
                c.fill=PatternFill('solid',fgColor=color)
                c.font=Font(name='微软雅黑',size=11,bold=i==1,color='FFFFFF' if i==1 else '16354A')
                c.alignment=Alignment(vertical='center',wrap_text=True)
            ws.row_dimensions[i].height = 30 if i == 1 else min(409, max(42, 18 * lines + 12))
        ws.auto_filter.ref=ws.dimensions
    priorities=Counter(r['优先级'] for r in data[bug])
    sheet('测试结果汇总',['项目','结果'],[['环境及范围',data['环境及范围']],['检查点总数',sum(counts.values())]]+[[s,counts[s]] for s in states]+[['缺陷数',len(data[bug])]]+[[p,priorities[p]] for p in ('P0','P1','P2')])
    for name,cols in fields.items():
        sheet(name,cols.split(),[[r[k] for k in cols.split()] for r in data[name]])
    sheet('未验证及风险项',['编号','模块','检查点','原因及补测'],risks)
    if evidence:
        sheet('证据索引', ['编号', '来源表', '检查点或缺陷', '序号', '截图文件'], evidence)
        index = wb['证据索引']
        for name, row_num, start, count in sources:
            column = fields[name].split().index('证据') + 1
            jump(wb[name].cell(row_num, column), index.title, f'A{start}')
            for pos in range(start, start + count):
                jump(index.cell(pos, 1), name, f'A{row_num}')
                file_cell = index.cell(pos, 5)
                file_cell.hyperlink = file_cell.value
                file_cell.font = Font(name='微软雅黑', size=11, color='135DAA', underline='single')
    save_checked(wb, out)


if __name__=='__main__':
    if sys.argv[1:]==['--schema']:
        print(json.dumps(schema,ensure_ascii=False,indent=2))
    elif len(sys.argv)==3:
        build(json.loads(Path(sys.argv[1]).read_text(encoding='utf8')),sys.argv[2])
    else:
        sys.exit('report.py --schema 或 report.py 记录.json 报告.xlsx')
