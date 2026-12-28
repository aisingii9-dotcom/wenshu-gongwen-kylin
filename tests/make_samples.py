# 生成回归样稿：一键排版前的人造公文，覆盖副标题/落款/附件/页码/段首空白/层级
from docx import Document
import os
out=os.path.join(os.path.dirname(__file__),'samples'); os.makedirs(out,exist_ok=True)
def save(name,paras):
    d=Document()
    for p in paras: d.add_paragraph(p)
    d.save(os.path.join(out,name)); print(name)
save('01-副标题.docx',['关于开展专项检查的通知','——以安全生产为重点的副标题测试行','各部门、单位：','　　为切实做好工作，现将有关事项通知如下。','一、总体要求','坚持问题导向，全面排查隐患。','二、工作安排','（一）自查阶段','各单位开展自查。','1. 时间要求','本月底前完成。','（1）报送方式','通过系统报送。'])
save('02-落款附件.docx',['工作报告','各部门：','现将工作情况报告如下。','附件：1. 统计表','2. 名单','东营市垦利区人民政府办公室','2026年12月28日'])
save('03-多页页码.docx',['页码测试通知']+[f'正文第{i}段，用于撑满多页测试奇偶页码显示情况。' for i in range(1,81)])
save('04-空白清理.docx',['测试标题','各部门：','　　全角空格段首。','  半角空格段首。','正文中有 空 格 与　全角空格。','','','空行后正文。'])
