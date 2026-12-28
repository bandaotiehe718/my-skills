"""生成可视化验收报告。python3 report.py --schema 查看输入结构。"""
import json, sys
from collections import Counter
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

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

def build(data, out):
    require(set(data)==set(schema) and isinstance(data['环境及范围'],str) and data['环境及范围'].strip(),'请按 --schema 填写环境及所有表')
    ids, failures, linked, risks, counts = set(), set(), set(), [], Counter()
    for name in checks+[bug]:
        require(isinstance(data[name],list),name)
        for r in data[name]:
            require(set(r)==set(fields[name].split()), f'{name} 字段不符')
            key = r.get('编号',r.get('缺陷编号'))
            require(isinstance(key,str) and key.strip() and key not in ids,'编号为空或重复')
            ids.add(key)
            if name==bug:
                refs=r['关联检查编号']
                require(isinstance(refs,list) and refs and set(refs)<=failures,key+' 只能关联失败项')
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
            ws.row_dimensions[i].height=30 if i==1 else 70
            for j,v in enumerate(row,1):
                if isinstance(v,list):
                    v='、'.join(v)
                if isinstance(v,str):
                    require(len(v)<=32767,'请将长证据另存后引用路径')
                c=ws.cell(i,j,v)
                if isinstance(v,str):
                    c.data_type='s'
                color='174566' if i==1 else {'失败':'FFD6D6','未验证':'FFEDBD','通过':'D3F4E5'}.get(v,'EEF5FA' if i%2==0 else 'FFFFFF')
                c.fill=PatternFill('solid',fgColor=color)
                c.font=Font(name='微软雅黑',size=11,bold=i==1,color='FFFFFF' if i==1 else '16354A')
                c.alignment=Alignment(vertical='center',wrap_text=True)
                if i==1:
                    ws.column_dimensions[get_column_letter(j)].width=18 if v in ('编号','结论','优先级','模块') else 36
        ws.auto_filter.ref=ws.dimensions
    priorities=Counter(r['优先级'] for r in data[bug])
    sheet('测试结果汇总',['项目','结果'],[['环境及范围',data['环境及范围']],['检查点总数',sum(counts.values())]]+[[s,counts[s]] for s in states]+[['缺陷数',len(data[bug])]]+[[p,priorities[p]] for p in ('P0','P1','P2')])
    for name,cols in fields.items():
        sheet(name,cols.split(),[[r[k] for k in cols.split()] for r in data[name]])
    sheet('未验证及风险项',['编号','模块','检查点','原因及补测'],risks)
    with Path(out).open('xb') as f:
        wb.save(f)
    check=load_workbook(out,read_only=True)
    require(check.sheetnames==wb.sheetnames and check.worksheets[-1].max_row==len(risks)+1,'回读校验失败')
    check.close()

if __name__=='__main__':
    if sys.argv[1:]==['--schema']:
        print(json.dumps(schema,ensure_ascii=False,indent=2))
    elif len(sys.argv)==3:
        build(json.loads(Path(sys.argv[1]).read_text(encoding='utf8')),sys.argv[2])
    else:
        sys.exit('report.py --schema 或 report.py 记录.json 报告.xlsx')
