"""只读检查工作簿。参数为正式 xlsx 和可选的写前备份。"""
import sys,json
from datetime import date, datetime

def day(v):
    if isinstance(v,datetime):return v.date()
    if isinstance(v,date):return v
    return datetime.strptime(str(v).strip().replace('/','-'),'%Y-%m-%d').date()

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter as col
HEADERS = {'个人端': ['作者名称', '视频标题', '发布时间', '完播率', '平均播放时长', '播放', '爱心赞', '拇指赞', '评论', '关注', '转发聊天和朋友圈', '设为铃声', '设为状态', '设为朋友圈封面', '商品曝光次数', '商品点击次数', '商品下单次数', '商品成交金额', '分享数', '推荐率', '喜欢率', '评论率', '分享率', '涨粉率', '互动率'], '电商端': ['作者名称', '视频标题', '发布时间', '成交金额', '成交订单数', '成交人数', '客单价', '退款订单数', '下单金额', '成交退款金额', '下单订单数', '下单人数', None, '作者名称', '统计开始日', '统计结束日', '渠道', '交易来源', '成交金额', '成交订单数', '成交人数', '客单价', '退款订单数', '下单金额', '成交退款金额', '下单订单数', '下单人数', None, '作者名称', '统计开始日', '统计结束日', '渠道', '交易来源', '商品名称', '商品ID', '商品价格', '列表成交金额', '列表成交订单数', '列表成交人数', '列表成交件数', '详情成交金额', '详情成交订单数', '详情成交人数', '详情成交件数']}

def formulas(i):
    f=f'F{i}'
    for x in 'HGISJ':
        yield f'=IF(COUNT({f})=0,"",IF({f}=0,"—",IF(COUNT({x}{i})=1,{x}{i}/{f},"")))'
    yield f'=IF(COUNT({f})=0,"",IF({f}=0,"—",IF(COUNT(G{i}:I{i},S{i})=4,(G{i}+H{i}+I{i}+S{i})/{f},"")))'

def check(path,before=None):
    w=load_workbook(path)
    errors,notes,counts=[],[],{}
    videos=set()
    periods=set()
    for name,headers in HEADERS.items():
        if name not in w:
            errors.append('缺表 '+name)
            continue
        s=w[name]
        for j,h in enumerate(headers,1):
            if s.cell(1,j).value!=h:
                errors.append(name+col(j)+'1 表头不符')
        areas=[('个人',1,25,[1,2,3])] if name=='个人端' else [
            ('单视频',1,12,[1,2,3]),('汇总',14,27,list(range(14,19))),
            ('商品',29,44,[29,30,31,32,33,35])]
        if name=='电商端':
            for row in s.iter_rows(min_row=2,max_col=28):
                for c in (row[12],row[27]):
                    if c.value is not None: errors.append(c.coordinate+' 分隔列占用')
        for label,a,b,ids in areas:
            seen=set()
            counts[label]=0
            for i in range(2,s.max_row+1):
                cells=[s.cell(i,j) for j in range(a,b+1)]
                if all(c.value is None for c in cells):continue
                counts[label]+=1
                loc=label+str(i)+' '
                k=tuple(s.cell(i,j).value for j in ids)
                if None in k or '' in k:errors.append(loc+'缺唯一键')
                if label in ('商品','汇总'):
                    try:
                        start,end=day(k[1]),day(k[2])
                        k=(k[0],start,end,*k[3:])
                        if start>end:errors.append(loc+'日期倒置')
                        if label=='汇总':
                            periods.add(k[:5])
                        elif k[:5] not in periods:
                            notes.append(loc+'无相同作者、日期、渠道和来源的汇总，分开核查')
                    except (ValueError,TypeError):
                        errors.append(loc+'日期无法核实')
                if k in seen:errors.append(loc+'重复键')
                seen.add(k)
                for c in cells:
                    if c.value is None:notes.append(label+c.coordinate+' 空白待解释')
                    if c.data_type=='e' or (c.data_type=='f' and not (label=='个人' and c.column>=20)):
                        errors.append(label+c.coordinate+' 非预期公式或错误')
                    numeric={'个人':[4,*range(6,20)],'汇总':range(19,28),'商品':range(37,45),'单视频':range(4,13)}
                    if c.column in numeric[label] and c.value is not None and c.data_type!='n':
                        if not(label=='个人' and 15<=c.column<=18 and c.value=='—'):
                            errors.append(label+c.coordinate+' 指标非数值')
                if label=='个人':
                    videos.add(k)
                    for j,expected in enumerate(formulas(i),20):
                        c=s.cell(i,j)
                        if c.value!=expected or c.number_format!='0.00%':errors.append(c.coordinate+' 公式或格式不符')
                elif label=='单视频' and k not in videos:errors.append(loc+'无法匹配个人端')
                elif label=='商品':
                    if not isinstance(k[-1],str):errors.append(loc+'商品ID非文本')
                    for j in range(37,41):
                        if s.cell(i,j).value!=s.cell(i,j+4).value:notes.append(loc+col(j)+'与'+col(j+4)+'不同')
                if label in ('汇总','单视频'):
                    amount,orders,buyers,average=[s.cell(i,n).value for n in range(a+len(ids),a+len(ids)+4)]
                    if all(isinstance(v,(float,int)) for v in [amount,orders,buyers,average]):
                        if buyers>orders:notes.append(loc+'成交人数超过订单数，复核口径')
                        if buyers>0 and abs(amount/buyers-average)>0.010001:
                            notes.append(loc+'客单价与成交金额/人数差异超过一分，保留平台值并核实定义')
            if not seen:notes.append(label+'区为空，核实范围与原因')
    if before:
        old=load_workbook(before)
        if old.sheetnames!=w.sheetnames:errors.append('工作表名称或顺序变更')
        for s in old:
            if s.title not in w:continue
            for row in s:
                for c in row:
                    if c.row==1 and c._style!=w[s.title][c.coordinate]._style:
                        errors.append(s.title+c.coordinate+' 表头样式变化')
                    if c.value is not None and c.value!=w[s.title][c.coordinate].value:
                        errors.append(s.title+c.coordinate+' 原值被改动')
    return {'全表行数':counts,'错误':errors,'需核实':notes}

if __name__=='__main__':
    report=check(*sys.argv[1:])
    print(json.dumps(report,ensure_ascii=False))
    sys.exit(2 if report['错误'] else 1 if report['需核实'] else 0)
