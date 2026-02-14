#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成融资实战指南Word文档"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.oxml.ns import qn

# 创建文档
doc = Document()

# 设置文档标题
title = doc.add_heading('融资实战指南 - 融资后志哥的10年血泪经验', 0)
title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

# 副标题
p = doc.add_paragraph()
run = p.add_run('10年融资8轮、踩过所有坑的实战派向导\n让创业者少走弯路，提高融资成功率')
run.bold = True
run.font.size = Pt(12)
p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

# 添加分隔线
doc.add_paragraph('_' * 80).alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

# 目录
doc.add_heading('目录', level=1)

toc_items = [
    '1. 如何融资',
    '2. 如何找到投资人',
    '3. 如何见投资人',
    '4. 如何聊投资人',
    '5. 如何和投资人谈判',
    '6. 找投资人时需要注意哪些',
    '7. 聊投资人时需要注意哪些',
    '8. 和投资人谈判时注意哪些',
    '9. 和投资人签合同时一般有哪些投资条款',
    '10. 和投资人签合同时需要注意哪些',
    '11. 融资后和投资人相处',
]

for item in toc_items:
    doc.add_paragraph(item, style='List Bullet')

doc.add_page_break()

# 第一章：如何融资
doc.add_heading('1. 如何融资', level=1)

doc.add_heading('核心心法', level=2)
p = doc.add_paragraph()
run = p.add_run('战略 = 创始人 × 行业毛利 × 流量红利')
run.font.size = Pt(14)
run.bold = True
p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

doc.add_paragraph('• 创始人：您的执行力、认知边界、抗折腾能力', style='List Bullet')
doc.add_paragraph('• 行业毛利：选对赛道（40%毛利以上才有玩头）', style='List Bullet')
doc.add_paragraph('• 流量红利：踩对时机（当年移动互联网、现在的AI）', style='List Bullet')

doc.add_heading('融资本质', level=2)
doc.add_paragraph('融资就是一场"销售"——您卖的不是产品，是未来价值和成长性。')

doc.add_heading('实战融资路线图', level=2)

doc.add_heading('第一步：自我诊断', level=3)
doc.add_paragraph('• 您的项目到哪一步了？（想法期/MVP/有收入/规模化）', style='List Bullet')
doc.add_paragraph('• 行业赛道是什么？（AI/SaaS/消费/硬科技？）', style='List Bullet')
doc.add_paragraph('• 需要融多少钱？钱打算怎么用？', style='List Bullet')
doc.add_paragraph('• 能接受什么估值？最低心理价位是多少？', style='List Bullet')

doc.add_heading('第二步：BP打磨', level=3)
doc.add_paragraph('10页BP结构：')
doc.add_paragraph('第1页：一句话说清楚您是谁、干什么、为什么牛', style='List Bullet')
doc.add_paragraph('第2-3页：市场有多大（TAM/SAM/SOM）', style='List Bullet')
doc.add_paragraph('第4-5页：您的护城河是什么（别人为什么干不了）', style='List Bullet')
doc.add_paragraph('第6-7页：团队（为什么你们能成）', style='List Bullet')
doc.add_paragraph('第8-9页：财务模型和融资需求', style='List Bullet')
doc.add_paragraph('第10页：联系方式', style='List Bullet')

doc.add_heading('第三步：找对人', level=3)
doc.add_paragraph('• 种子轮：天使、个人投资者、孵化器', style='List Bullet')
doc.add_paragraph('• 天使轮：天使基金、早期VC', style='List Bullet')
doc.add_paragraph('• A轮及以后：机构VC（红杉、真格、IDG等）', style='List Bullet')

doc.add_heading('第四步：见投资人', level=3)
doc.add_paragraph('• 准备10句话版、30句话版、1小时版', style='List Bullet')
doc.add_paragraph('• 准备好被问死的问题', style='List Bullet')

doc.add_heading('第五步：TS到尽调', level=3)
doc.add_paragraph('• TS只是意向，不是钱到账', style='List Bullet')
doc.add_paragraph('• 尽调要准备好财务报表、合同、发票、银行流水、股权结构', style='List Bullet')

doc.add_heading('我当年踩过的坑', level=2)
doc.add_paragraph('1. 没搞清楚投资人要什么就冲上去见人', style='List Number')
p = doc.add_paragraph('结果聊了50个，连个TS都没拿到', style='List Number 2')
run = p.add_run(' 教训：先调研，后敲门')
run.font.color.rgb = RGBColor(255, 0, 0)

doc.add_paragraph('2. BP写得像产品说明书', style='List Number')
p = doc.add_paragraph('投资人看5页就扔了', style='List Number 2')
run = p.add_run(' 教训：BP是商业计划，不是技术文档')
run.font.color.rgb = RGBColor(255, 0, 0)

doc.add_paragraph('3. 估值预期过高，把自己架在那儿', style='List Number')
p = doc.add_paragraph('没人买单，错过了窗口期', style='List Number 2')
run = p.add_run(' 教训：先融到钱，再谈面子')
run.font.color.rgb = RGBColor(255, 0, 0)

doc.add_page_break()

# 第二章：如何找到投资人
doc.add_heading('2. 如何找到投资人', level=1)

doc.add_heading('找投资人的6个实战渠道（按有效性排序）', level=2)

doc.add_heading('NO.1：最靠谱——人脉引荐', level=3)
p = doc.add_paragraph()
run = p.add_run('为什么最有效？')
run.bold = True
doc.add_paragraph('• 投资人信的是"信任链"', style='List Bullet')
doc.add_paragraph('• 一次靠谱的引荐 > 100封冷邮件', style='List Bullet')

p = doc.add_paragraph()
run = p.add_run('怎么做？')
run.bold = True
doc.add_paragraph('• 找您认识的已融资创业者，让他们帮您引荐', style='List Bullet')
doc.add_paragraph('• 找律师、财务顾问、FA（财务顾问手里有大量投资人资源）', style='List Bullet')
doc.add_paragraph('• 找高校老师、行业KOL帮忙牵线', style='List Bullet')
doc.add_paragraph('• 参加创业大赛、路演，获奖后会有投资人主动找您', style='List Bullet')

doc.add_heading('NO.2：主动出击——创投活动', level=3)
p = doc.add_paragraph()
run = p.add_run('去哪里？')
run.bold = True
doc.add_paragraph('• 路演大会：创投圈经常有路演（如36氪、猎云网组织的）', style='List Bullet')
doc.add_paragraph('• 行业峰会：AI大会、SaaS大会、消费行业大会', style='List Bullet')
doc.add_paragraph('• 校友会、商学院活动：很多投资人是商学院出来的', style='List Bullet')
doc.add_paragraph('• 黑客马拉松：如果是技术项目，这是个好地方', style='List Bullet')

doc.add_heading('NO.3：线上平台——创投媒体和数据平台', level=3)
doc.add_paragraph('• 36氪、猎云网、钛媒体：投递BP，有机会被曝光', style='List Bullet')
doc.add_paragraph('• 企名片、鲸准：投资人数据库，可以查到投资人联系方式', style='List Bullet')
doc.add_paragraph('• 创业邦、黑马：也有项目对接功能', style='List Bullet')

doc.add_heading('NO.4：社交网络——冷接触', level=3)
doc.add_paragraph('LinkedIn（领英）：')
doc.add_paragraph('• 搜"投资人" + 您的赛道关键词', style='List Bullet')
doc.add_paragraph('• 看他们的投资领域，匹配了再联系', style='List Bullet')
doc.add_paragraph('• 发简短的消息：2-3句话说清楚您的项目和亮点', style='List Bullet')

doc.add_heading('NO.5：投资机构官网', level=3)
doc.add_paragraph('直接找联系方式：')
doc.add_paragraph('• 去红杉、真格、IDG等机构官网', style='List Bullet')
doc.add_paragraph('• 找到"提交BP"的邮箱', style='List Bullet')
doc.add_paragraph('• 发之前，研究他们投过什么项目，确认匹配', style='List Bullet')

doc.add_heading('NO.6：孵化器和加速器', level=3)
p = doc.add_paragraph()
run = p.add_run('为什么要去？')
run.bold = True
doc.add_paragraph('• 很多孵化器背后有投资基金（如Y Combinator、创新工场）', style='List Bullet')
doc.add_paragraph('• 入选后，不仅有钱，还有导师、资源、人脉', style='List Bullet')
doc.add_paragraph('• 这是个"批量接触投资人"的机会', style='List Bullet')

doc.add_heading('避坑指南（我当年犯过的错）', level=2)
doc.add_paragraph('1. 广撒网没用，要精准', style='List Number')
doc.add_paragraph('别见谁都发BP，研究投资人的领域、投资阶段', style='List Number 2')
doc.add_paragraph('2. 别只盯着头部', style='List Number')
doc.add_paragraph('红杉、真格当然好，但人家看的项目太多了。很多中腰部基金其实更有耐心，愿意早期押注', style='List Number 2')
doc.add_paragraph('3. 投资人也在找项目', style='List Number')
doc.add_paragraph('别把自己放在"乞求者"的位置。您的项目有价值，您是在帮投资人找机会', style='List Number 2')
doc.add_paragraph('4. 被拒绝别玻璃心', style='List Number')
doc.add_paragraph('投资人一天看20个项目，只能投1-2个。拒绝是常态，不是您不行', style='List Number 2')

doc.add_page_break()

# 第三章：如何见投资人
doc.add_heading('3. 如何见投资人', level=1)

doc.add_heading('见投资人前的准备（这步走错了，后面全白搭）', level=2)

doc.add_heading('1. 三版话术，随时切换', level=3)
doc.add_paragraph('投资人时间不定，有时候只有5分钟，有时候能给1小时。')

doc.add_paragraph('5分钟版（电梯演讲）：', style='List Bullet 2')
doc.add_paragraph('1句话：我是谁，干什么，解决什么问题', style='List Bullet 3')
doc.add_paragraph('3句话：市场有多大，我们有什么不一样，现在进展如何', style='List Bullet 3')
doc.add_paragraph('1句话：融多少钱，要干嘛', style='List Bullet 3')

doc.add_paragraph('30分钟版（正式面谈）：', style='List Bullet 2')
doc.add_paragraph('• 自我介绍和项目背景（3分钟）', style='List Bullet 3')
doc.add_paragraph('• 市场和机会（5分钟）', style='List Bullet 3')
doc.add_paragraph('• 产品和商业模式（8分钟）', style='List Bullet 3')
doc.add_paragraph('• 团队（5分钟）', style='List Bullet 3')
doc.add_paragraph('• 竞争优势（5分钟）', style='List Bullet 3')
doc.add_paragraph('• 财务和融资需求（4分钟）', style='List Bullet 3')

doc.add_paragraph('1小时版（深聊）：', style='List Bullet 2')
doc.add_paragraph('• 以上内容深度展开', style='List Bullet 3')
doc.add_paragraph('• 展示Demo或产品演示', style='List Bullet 3')
doc.add_paragraph('• 聊行业趋势、长期战略', style='List Bullet 3')
doc.add_paragraph('• Q&A（投资人会一直问）', style='List Bullet 3')

doc.add_heading('2. 准备好这些材料', level=3)
table = doc.add_table(rows=1, cols=3)
table.style = 'Light Grid Accent 1'
hdr_cells = table.rows[0].cells
hdr_cells[0].text = '材料'
hdr_cells[1].text = '用途'
hdr_cells[2].text = '提醒'

data = [
    ['PPT版BP', '投屏演示', '别超过15页，字要大'],
    ['PDF版BP', '会后发邮件', '方便手机看'],
    ['产品Demo', '让人眼见为实', '演示10遍确保不出bug'],
    ['数据看板', '展示增长曲线', '记得把好看的放前面'],
    ['团队介绍', '证明你们靠谱', '别只写简历，写为什么能成'],
    ['竞品分析', '证明你懂行', '别踩同行，要说差异化'],
]

for row_data in data:
    row_cells = table.add_row().cells
    row_cells[0].text = row_data[0]
    row_cells[1].text = row_data[1]
    row_cells[2].text = row_data[2]

doc.add_heading('3. 提前做功课（别空手去）', level=3)
doc.add_paragraph('了解投资人背景：')
doc.add_paragraph('• 他投过什么项目？有没有竞争对手？', style='List Bullet')
doc.add_paragraph('• 他的投资阶段？您的项目匹配吗？', style='List Bullet')
doc.add_paragraph('• 他的风格？是激进型还是保守型？', style='List Bullet')
doc.add_paragraph('• 他关注什么领域？（AI、SaaS、消费、硬科技）', style='List Bullet')

doc.add_paragraph('提前演练：')
doc.add_paragraph('• 找朋友当投资人，让他问难缠的问题', style='List Bullet')
doc.add_paragraph('• 录下自己的讲解，反复改', style='List Bullet')
doc.add_paragraph('• 别照本宣科，要自然流畅', style='List Bullet')

doc.add_page_break()

# 第四章：如何聊投资人
doc.add_heading('4. 如何聊投资人', level=1)

doc.add_heading('聊什么——话题选择有讲究', level=2)

doc.add_heading('1. 开场5分钟：定调子', level=3)
p = doc.add_paragraph()
run = p.add_run('别上来就聊项目，先建立连接：')
run.bold = True
doc.add_paragraph('• "听说您最近投了XX项目，挺有意思的"', style='List Bullet')
doc.add_paragraph('• "我看过您的访谈，您提到XX观点我很认同"', style='List Bullet')
doc.add_paragraph('• "今天能聊到您很荣幸，之前就关注您很久了"', style='List Bullet')

doc.add_paragraph('为什么？')
doc.add_paragraph('• 让投资人觉得您做过功课', style='List Bullet')
doc.add_paragraph('• 拉近距离，别一上来就是买卖关系', style='List Bullet')

doc.add_heading('2. 核心问题，您一定会被问到', level=3)
table = doc.add_table(rows=1, cols=3)
table.style = 'Light Grid Accent 1'
hdr_cells = table.rows[0].cells
hdr_cells[0].text = '问题'
hdr_cells[1].text = '投资人想问什么'
hdr_cells[2].text = '高分回答方向'

data = [
    ['你的天花板在哪儿？', '这生意能做多大？', '市场TAM >100亿，我们切的是其中的细分赛道'],
    ['巨头进来怎么办？', '你的护城河是什么？', '我们有先发优势+深度行业认知+用户粘性'],
    ['为什么现在是时机？', '别人以前为什么不干？', '技术成熟+市场教育完成+用户需求爆发'],
    ['你的团队凭什么能成？', '你们有能力吗？', '创始人10年行业经验，核心团队磨合2年'],
    ['这个月的数据怎么样？', '增长够快吗？', '上个月增长50%，主要靠XX渠道'],
    ['最大的风险是什么？', '你有危机意识吗？', '供应链是我们的薄弱环节，所以我们XX'],
]

for row_data in data:
    row_cells = table.add_row().cells
    row_cells[0].text = row_data[0]
    row_cells[1].text = row_data[1]
    row_cells[2].text = row_data[2]

doc.add_heading('沟通技巧——这些不是套路，是情商', level=2)
doc.add_heading('1. 别只顾自己说，要让投资人说话', level=3)
p = doc.add_paragraph()
run = p.add_run('正确比例：')
run.bold = True
doc.add_paragraph('• 您说：60%-70%', style='List Bullet')
doc.add_paragraph('• 投资人说：30%-40%', style='List Bullet')
doc.add_paragraph('• 互动 > 单向输出', style='List Bullet')

doc.add_heading('2. 诚实，别吹牛', level=3)
p = doc.add_paragraph()
run = p.add_run('被问住了怎么办？')
run.bold = True
doc.add_paragraph('✅ 要这样：', style='List Bullet 2')
doc.add_paragraph('• "这个问题我们现在还在探索..."', style='List Bullet 3')
doc.add_paragraph('• "确实，这是我们的薄弱环节，我们正在..."', style='List Bullet 3')
doc.add_paragraph('• "我不太清楚，但我会去了解..."', style='List Bullet 3')

doc.add_heading('3. 讲故事，别背数字', level=3)
p = doc.add_paragraph()
run = p.add_run('投资人听了一天的数字，早就麻木了。')
doc.add_paragraph()
run = p.add_run('✅ 要这样说：')
p = doc.add_paragraph('"有个客户叫张老板，做餐饮的，用我们的工具之后，每月多赚了3万。他说这是他遇到的最好用的工具。现在我们帮了1000个这样的张老板，他们的复购率很高，还会介绍朋友来..."')

doc.add_page_break()

# 第五章：如何和投资人谈判
doc.add_heading('5. 如何和投资人谈判', level=1)

doc.add_heading('谈判前必须搞清楚的3件事', level=2)

doc.add_heading('1. 您的底线是什么？', level=3)
table = doc.add_table(rows=1, cols=4)
table.style = 'Light Grid Accent 1'
hdr_cells = table.rows[0].cells
hdr_cells[0].text = '项目'
hdr_cells[1].text = '最低可接受值'
hdr_cells[2].text = '心理价位'
hdr_cells[3].text = '备注'

data = [
    ['估值', '5000万', '8000万', '低于5000万坚决不签'],
    ['股权比例', '≤15%', '10%', '超过20%我就失去控制权'],
    ['投资金额', '≥1000万', '1500万', '少于1000万不够用'],
    ['对赌条款', '不能有', '尽量避免', '这事绝不能妥协'],
    ['董事会席位', '1个', '我占多数', '投资人≤1个席位'],
]

for row_data in data:
    row_cells = table.add_row().cells
    row_cells[0].text = row_data[0]
    row_cells[1].text = row_data[1]
    row_cells[2].text = row_data[2]
    row_cells[3].text = row_data[3]

doc.add_heading('2. 准备好这些数据（别空手谈）', level=3)
table = doc.add_table(rows=1, cols=3)
table.style = 'Light Grid Accent 1'
hdr_cells = table.rows[0].cells
hdr_cells[0].text = '数据'
hdr_cells[1].text = '用途'
hdr_cells[2].text = '准备方式'

data = [
    ['财务数据', '证明估值合理', '收入、利润、现金流、增长曲线'],
    ['用户数据', '证明有增长', 'DAU、MAU、留存率、付费率'],
    ['市场数据', '证明天花板高', 'TAM/SAM/SOM，行业报告'],
    ['竞品数据', '证明有优势', '竞品估值、融资情况、市场份额'],
    ['团队数据', '证明团队靠谱', '团队履历、磨合时间、股权结构'],
]

for row_data in data:
    row_cells = table.add_row().cells
    row_cells[0].text = row_data[0]
    row_cells[1].text = row_data[1]
    row_cells[2].text = row_data[2]

doc.add_heading('谈判的核心问题', level=2)

doc.add_heading('1. 估值（最核心、最敏感）', level=3)
p = doc.add_paragraph()
run = p.add_run('如何估值？（3种方法）')
doc.add_paragraph()

table = doc.add_table(rows=1, cols=3)
table.style = 'Light Grid Accent 1'
hdr_cells = table.rows[0].cells
hdr_cells[0].text = '方法'
hdr_cells[1].text = '适用场景'
hdr_cells[2].text = '计算方式'

data = [
    ['市盈率法', '有收入/利润的公司', '估值 = 净利润 × PE倍数'],
    ['用户数法', '早期项目、增长快', '估值 = 用户数 × 单用户价值'],
    ['可比公司法', '有对标公司的项目', '估值 = 同类公司估值 × 调整系数'],
]

for row_data in data:
    row_cells = table.add_row().cells
    row_cells[0].text = row_data[0]
    row_cells[1].text = row_data[1]
    row_cells[2].text = row_data[2]

doc.add_heading('2. 股权比例', level=3)
p = doc.add_paragraph()
run = p.add_run('股权怎么算？')
doc.add_paragraph()
run = p.add_run('股权比例 = 投资金额 ÷ 估值')
run.font.color.rgb = RGBColor(255, 0, 0)
run.bold = True
doc.add_paragraph()
run = p.add_run('第一次融资尽量控制在15%以内。')
run.font.color.rgb = RGBColor(255, 0, 0)

doc.add_heading('3. 对赌条款', level=3)
p = doc.add_paragraph()
run = p.add_run('能不签就不签！')
run.font.color.rgb = RGBColor(255, 0, 0)
run.bold = True
doc.add_paragraph()
run = p.add_run('如果非要签，记住这几点：')

table = doc.add_table(rows=1, cols=3)
table.style = 'Light Grid Accent 1'
hdr_cells = table.rows[0].cells
hdr_cells[0].text = '对赌条件'
hdr_cells[1].text = '合理/不合理'
hdr_cells[2].text = '为什么'

data = [
    ['营收目标', '可以接受，但别太离谱', '年增长30%-50%合理，翻倍太苛刻'],
    ['用户增长', '可以接受，但要现实', '别承诺月活翻10倍'],
    ['上市时间', '坚决避免', '上市不是你能控制的'],
    ['股权补偿', '尽量避免', '最多5-10%，别让投资人拿太多'],
]

for row_data in data:
    row_cells = table.add_row().cells
    row_cells[0].text = row_data[0]
    row_cells[1].text = row_data[1]
    row_cells[2].text = row_data[2]

doc.add_heading('谈判技巧', level=2)
doc.add_paragraph('1. 先让对方出价，别自己先开口', style='List Number')
doc.add_paragraph('为什么？', style='List Number 2')
doc.add_paragraph('您先开口，可能说低了，就亏了。让投资人先出价，您才知道他们的底线', style='List Number 3')
doc.add_paragraph('2. 别接受第一次报价', style='List Number')
doc.add_paragraph('投资人第一次出价，通常是试探', style='List Number 2')
doc.add_paragraph('3. 别暴露底牌', style='List Number')
doc.add_paragraph('底线写在本子上，别告诉投资人', style='List Number 2')
doc.add_paragraph('4. 善于用"走人"做筹码', style='List Number')
doc.add_paragraph('如果投资人压得太狠，您得敢于拒绝', style='List Number 2')

doc.add_page_break()

# 第六章：找投资人时需要注意哪些
doc.add_heading('6. 找投资人时需要注意哪些', level=1)

doc.add_heading('第一步：找投资人前——先搞清楚这些', level=2)

doc.add_heading('1. 别眉毛胡子一把抓，要精准', level=3)
table = doc.add_table(rows=1, cols=3)
table.style = 'Light Grid Accent 1'
hdr_cells = table.rows[0].cells
hdr_cells[0].text = '您的阶段'
hdr_cells[1].text = '对应的投资人'
hdr_cells[2].text = '为什么'

data = [
    ['想法期（只有概念）', '天使投资人、个人投资者', '他们投人，不投项目'],
    ['MVP期（有产品原型）', '天使基金、孵化器', '有产品雏形，能看前景'],
    ['有收入（月入10万以下）', '早期VC、天使+轮', '有收入证明模型跑通了'],
    ['有收入（月入10-50万）', 'A轮VC', '需要加速增长'],
    ['规模化（月入50万+）', 'B轮、C轮VC', '需要大规模扩张'],
]

for row_data in data:
    row_cells = table.add_row().cells
    row_cells[0].text = row_data[0]
    row_cells[1].text = row_data[1]
    row_cells[2].text = row_data[2]

doc.add_heading('2. 别只看品牌，要看匹配度', level=3)
p = doc.add_paragraph()
run = p.add_run('很多创始人犯的错：')
run.bold = True
doc.add_paragraph('"一定要红杉、真格投我才行！"')

p = doc.add_paragraph()
run = p.add_run('我的建议：')
run.bold = True
doc.add_paragraph('• 头部机构（红杉、真格）：当然好，但人家看的项目太多了', style='List Bullet')
doc.add_paragraph('• 中腰部机构（许多专注赛道的基金）：更有耐心，愿意早期押注', style='List Bullet')

doc.add_heading('第二步：找投资人时——这些细节别忽略', level=2)

doc.add_heading('1. 别用群发邮件，要个性化', level=3)
p = doc.add_paragraph()
run = p.add_run('正确的邮件模板：')
doc.add_paragraph()

p = doc.add_paragraph('亲爱的[投资人姓名]，')
p.add_run('我看过您投过[某项目]，很认同您的眼光。')
p.add_run('我是[项目名称]的创始人，我们做的是[一句话介绍]。')
p.add_run('我们在[具体数据]方面取得了进展，想跟您交流一下。')
p.add_run('附件是我们的BP，期待您的反馈！')
p.add_run('[您的姓名]')
p.add_run('[电话/微信]')

doc.add_heading('2. 别为了融资造假，会死人的', level=3)
p = doc.add_paragraph()
run = p.add_run('千万别造假：')
run.font.color.rgb = RGBColor(255, 0, 0)
doc.add_paragraph('• 虚假财务数据', style='List Bullet')
doc.add_paragraph('• 虚假用户数据', style='List Bullet')
doc.add_paragraph('• 虚假合同、发票', style='List Bullet')
doc.add_paragraph('• 虚假团队履历', style='List Bullet')

p = doc.add_paragraph()
run = p.add_run('如果数据不好怎么办？')
run.bold = True
doc.add_paragraph('✅ 诚实承认，解释原因', style='List Bullet')
doc.add_paragraph('✅ 说明改进措施', style='List Bullet')
doc.add_paragraph('✅ 展示增长趋势', style='List Bullet')

doc.add_page_break()

# 保存文档
output_path = '/workspace/projects/workspace/融资实战指南.docx'
doc.save(output_path)

print(f'Word文档生成成功！')
print(f'文件路径：{output_path}')
