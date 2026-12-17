"""Read-only coverage audit. Run with workbook, pre-run snapshot and evidence JSON."""
import sys,json
from collections import Counter
from decimal import Decimal
from pathlib import Path
from openpyxl import load_workbook
from check import check,day

def metrics(values):
    if len(values)!=4:
        raise ValueError('需要四项商品指标')
    numbers=tuple(Decimal(str(v).replace('￥','').replace('¥','').replace(',','').strip()) for v in values)
    if not all(v.is_finite() for v in numbers):
        raise ValueError('非有效数值')
    return numbers

def audit(path,before,record):
    report=check(path,before)
    errors=report['错误']
    warnings=report['需核实']
    author,start,end,channel,source=record['scope']
    scope=(author,day(start),day(end),channel,source)
    if not all(scope) or scope[1]>scope[2]:
        raise ValueError('筛选条件无效')
    pages=record['pages']
    if not pages or not record.get('last_page_confirmed'):
        errors.append('未证明已到末页')
    raw={}
    count=0
    for n,page in enumerate(pages,1):
        rows=page['rows']
        if page['page']!=n or page['count']!=len(rows) or not rows:
            errors.append(f'第{n}页缺行、空页或页码错误')
        if rows and (rows[0][0]!=page['first'] or rows[-1][0]!=page['last']):
            errors.append(f'第{n}页首尾不符')
        for key,*values in rows:
            count+=1
            if not isinstance(key,str) or not key.strip():
                raise ValueError('原始 ID 必须是非空文本')
            value=metrics(values)
            if key in raw and raw[key]!=value:
                errors.append(f'跨页同一 ID 数值冲突 {key}')
            raw[key]=value
    if record.get('total') is not None and record['total']!=len(raw):
        errors.append('平台商品总数与唯一 ID 数不一致，请检查分页漂移')
    if count>len(raw) and not record.get('stable_recheck'):
        errors.append('跨页重复，需独立复核全量 ID')
    if record.get('stable_recheck') and set(record['stable_recheck'])!=set(raw):
        errors.append('第二次清单与原始清单不符')
    def index(rows,name):
        result={}
        for k,*values in rows:
            if not isinstance(k,str) or not k.strip():raise ValueError(name+' ID 必须是文本')
            if k in result:errors.append(name+' 重复 '+k)
            result[k]=metrics(values)
        return result
    listing=index(record['list'],'列表')
    detail=index(record['detail'],'详情')
    excel={}
    sheet=load_workbook(path)['电商端']
    for r in sheet.iter_rows(min_row=2,min_col=29,max_col=44,values_only=True):
        if r[0]!=author or (r[0],day(r[1]),day(r[2]),r[3],r[4])!=scope:continue
        if any(v is None for v in r[8:]):
            errors.append(f'{r[6]} 指标缺失')
            continue
        excel[r[6]]=(metrics(r[8:12]),metrics(r[12:16]))
    for name,m in [('列表',listing),('详情',detail),('正式表',excel)]:
        for label,diff in [('缺少',raw.keys()-m.keys()),('额外',m.keys()-raw.keys())]:
            if diff:errors.append(name+label+' '+','.join(sorted(map(str,diff))))
    for k in raw.keys()&listing.keys()&detail.keys()&excel.keys():
        if raw[k]!=listing[k] or excel[k]!=(listing[k],detail[k]):
            errors.append('来源与写入值不符 '+k)
        if detail[k]!=listing[k]:warnings.append('列表与独立详情有差异 '+k)
    report['本期商品']={'页数':len(pages),'原始出现次数':count,'唯一':len(raw),'列表':len(listing),'详情':len(detail),'正式表':len(excel)}
    return report

if __name__=='__main__':
    try:
        p,b,f=sys.argv[1:]
        result=audit(p,b,json.loads(Path(f).read_text(encoding='utf-8')))
    except Exception as exc:
        print('未通过，检查输入文件或证据格式',exc)
        sys.exit(2)
    print(json.dumps(result,ensure_ascii=False))
    sys.exit(2 if result['错误'] else 1 if result['需核实'] else 0)
