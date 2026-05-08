from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
import os

def set_run_font(run, font_name='宋体', font_size=12, bold=False, color=None):
    font = run.font
    font.name = font_name
    font.size = Pt(font_size)
    font.bold = bold
    if color:
        font.color.rgb = color
    run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)

def add_heading_custom(doc, text, level=1):
    if level == 1:
        p = doc.add_paragraph()
        run = p.add_run(text)
        set_run_font(run, font_name='黑体', font_size=18, bold=True, color=RGBColor(0x1F, 0x4E, 0x79))
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.space_after = Pt(12)
        p.space_before = Pt(18)
    elif level == 2:
        p = doc.add_paragraph()
        run = p.add_run(text)
        set_run_font(run, font_name='黑体', font_size=14, bold=True, color=RGBColor(0x2E, 0x75, 0xB5))
        p.space_after = Pt(8)
        p.space_before = Pt(12)
    else:
        p = doc.add_paragraph()
        run = p.add_run(text)
        set_run_font(run, font_name='黑体', font_size=12, bold=True)
        p.space_after = Pt(6)
        p.space_before = Pt(10)
    return p

def add_paragraph_custom(doc, text, indent=True, bold=False):
    p = doc.add_paragraph()
    if indent:
        p.paragraph_format.first_line_indent = Cm(0.74)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run(text)
    set_run_font(run, font_name='宋体', font_size=12, bold=bold)
    return p

def add_bullet_paragraph(doc, text, level=0):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.left_indent = Cm(0.74 + level * 0.5)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    run = p.add_run(text)
    set_run_font(run, font_name='宋体', font_size=12)
    return p

def add_image_with_caption(doc, img_path, caption, width=Inches(5.5)):
    if os.path.exists(img_path):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        run.add_picture(img_path, width=width)
        
        cap_p = doc.add_paragraph()
        cap_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap_p.space_after = Pt(12)
        cap_run = cap_p.add_run(caption)
        set_run_font(cap_run, font_name='楷体', font_size=10, color=RGBColor(0x80, 0x80, 0x80))
    else:
        print(f"图片不存在: {img_path}")

img_dir = r'd:\study\ppt_images'

# 创建文档
doc = Document()

# 设置默认字体
style = doc.styles['Normal']
style.font.name = '宋体'
style.font.size = Pt(12)
style._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

# ========== 封面 ==========
title_para = doc.add_paragraph()
title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
title_para.space_before = Pt(120)
title_run = title_para.add_run('麦肯锡战略制定流程')
set_run_font(title_run, font_name='黑体', font_size=28, bold=True, color=RGBColor(0x1F, 0x4E, 0x79))

subtitle_para = doc.add_paragraph()
subtitle_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
subtitle_para.space_before = Pt(30)
subtitle_run = subtitle_para.add_run('——基于麦肯锡经典方法论的系统化研究报告')
set_run_font(subtitle_run, font_name='楷体', font_size=16, color=RGBColor(0x5B, 0x5B, 0x5B))

info_para = doc.add_paragraph()
info_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
info_para.space_before = Pt(80)
info_run = info_para.add_run('整理日期：2026年5月\n来源：麦肯锡经典咨询资料整理')
set_run_font(info_run, font_name='宋体', font_size=12, color=RGBColor(0x80, 0x80, 0x80))

add_image_with_caption(doc, os.path.join(img_dir, 'slide_01.png'), '图1 麦肯锡战略制定流程总览', width=Inches(4.5))

doc.add_page_break()

# ========== 摘要 ==========
add_heading_custom(doc, '摘要', level=1)
add_paragraph_custom(doc, 
    "战略制定是企业发展的核心命题。麦肯锡作为全球顶尖的管理咨询公司，在长期实践中形成了一套系统化、结构化的战略制定方法论。"
    "本报告基于麦肯锡经典的战略制定流程资料，系统梳理了从目标确立到战略实施的完整八步流程，涵盖长期目标设定、形势分析、"
    "业务范围界定、优势来源确定、价值实现系统设计、业务组合分析、财务目标确立以及实施计划制定等关键环节。"
    "这套方法论强调以事实为基础、以数据为支撑，通过严谨的分析框架帮助企业洞察市场机会、明确竞争定位、构建可持续的竞争优势。")

add_paragraph_custom(doc,
    "本报告在保持麦肯锡方法论核心思想的基础上，结合现代战略管理理论进行整合与补充，力求为企业管理者和战略研究者"
    "提供一份逻辑清晰、内容完整、可操作性强的参考文档。报告中还保留了原始PPT中的核心配图，以便读者更直观地理解各分析框架。")

doc.add_page_break()

# ========== 目录 ==========
add_heading_custom(doc, '目录', level=1)
toc_items = [
    "一、麦肯锡战略制定流程概述",
    "二、确定长期目标的要素",
    "三、分析形势，了解不确定性",
    "四、界定业务范围并决定战略立场",
    "五、确定优势来源",
    "六、设计价值实现系统",
    "七、按增长阶段分析业务组合",
    "八、确定财务目标并达成共识",
    "九、实施测试与计划",
    "十、结语"
]
for item in toc_items:
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    run = p.add_run(item)
    set_run_font(run, font_name='宋体', font_size=12)

doc.add_page_break()

# ========== 第一章 概述 ==========
add_heading_custom(doc, '一、麦肯锡战略制定流程概述', level=1)
add_image_with_caption(doc, os.path.join(img_dir, 'slide_02.png'), '图2 麦肯锡战略制定流程综述')

add_paragraph_custom(doc,
    "在当今瞬息万变的商业环境中，企业面临着前所未有的竞争压力和市场不确定性。如何制定一套既能把握当前机遇、"
    "又能应对未来挑战的发展战略，成为每一位企业领导者必须深思的课题。麦肯锡公司作为全球管理咨询行业的标杆，"
    "其战略制定方法论历经数十年实践检验，被广泛应用于各行各业，帮助众多企业实现了战略转型与业绩突破。")

add_paragraph_custom(doc,
    "麦肯锡的战略制定流程并非简单的模板套用，而是一套以事实为基础、以分析为核心的系统化思维框架。"
    "其核心思想在于：通过对企业内外部环境的深入洞察，明确企业的长期发展方向，界定业务范围，识别核心竞争优势，"
    "并设计出一套完整的价值实现体系，最终将战略愿景转化为可量化、可执行的具体行动方案。")

add_paragraph_custom(doc,
    "从方法论结构上看，麦肯锡战略制定流程可归纳为八个关键步骤：")

steps = [
    "确定长期目标的要素——明确企业的使命、远景、范围和核心能力；",
    "分析形势，了解不确定性——系统评估行业结构、竞争态势和未来趋势；",
    "界定业务范围并决定战略立场——在多元化选择中确定最优业务组合；",
    "确定优势来源——识别结构性优势、一线执行优势和洞察力优势；",
    "设计价值实现系统——构建业务系统、协同效应矩阵和能力平台；",
    "按增长阶段分析业务组合——平衡核心业务与新业务的资源配置；",
    "确定财务目标并达成共识——将战略目标转化为量化的财务指标；",
    "为实施进行测试和计划——制定详细的行动计划和责任分工。"
]
for step in steps:
    add_bullet_paragraph(doc, step)

add_paragraph_custom(doc,
    "这八个步骤环环相扣、层层递进，构成了一个从战略思考到战略执行的闭环体系。"
    "下文将逐一展开阐述每个步骤的核心内容、分析工具和实践要点。")

# ========== 第二章 确定长期目标的要素 ==========
add_heading_custom(doc, '二、确定长期目标的要素', level=1)
add_image_with_caption(doc, os.path.join(img_dir, 'slide_03.png'), '图3 长期目标的四大要素')

add_paragraph_custom(doc,
    "战略制定的起点是回答一个根本性问题：我们希望将企业带向何方？"
    "麦肯锡认为，长期目标的确定需要围绕四个核心要素展开：使命（Mission）、远景（Vision）、范围（Scope）和核心能力（Core Capabilities）。"
    "这四个要素共同构成了企业战略制定的基石，为后续所有的分析和决策提供了方向指引。")

add_heading_custom(doc, '（一）使命：企业存在的根本理由', level=2)
add_paragraph_custom(doc,
    "使命回答的是\"企业为什么存在\"这一根本问题。一个清晰、有力的使命陈述不仅能够激发员工的内在驱动力，"
    "还能帮助企业在复杂多变的市场环境中保持战略定力。麦肯锡强调，使命应当具有以下特征：")
add_bullet_paragraph(doc, "振奋人心且具有挑战性，能够激发组织成员的使命感和归属感；")
add_bullet_paragraph(doc, "切合实际，建立在企业资源和能力可支撑的基础之上；")
add_bullet_paragraph(doc, "具有时间延展性，能够在较长时期内保持相对稳定；")
add_bullet_paragraph(doc, "能够体现企业的独特价值主张，区别于竞争对手。")

add_heading_custom(doc, '（二）远景：激动人心的未来蓝图', level=2)
add_image_with_caption(doc, os.path.join(img_dir, 'slide_04.png'), '图4 重新审视长期目标')

add_paragraph_custom(doc,
    "远景是使命的具体化表达，它描绘了企业在未来某一时间点上希望达到的状态。"
    "远景需要具体说明企业领导对公司组织结构的发展目标的想法，是一个\"激动人心的目标\"。"
    "一个好的远景应当能够回答以下问题：")
add_bullet_paragraph(doc, "我们是否正朝着中期目标前进？")
add_bullet_paragraph(doc, "要达到目标，我们必须采取哪些新的举措？")
add_bullet_paragraph(doc, "在实现长期目标的过程中有哪些新的障碍？")
add_bullet_paragraph(doc, "我们的业绩必须达到什么水平？")
add_bullet_paragraph(doc, "我们必须具备哪种新的能力？")
add_bullet_paragraph(doc, "我们如何理解变幻莫测的未来？")
add_bullet_paragraph(doc, "面对股东，我们应对业绩做何变革？")

add_paragraph_custom(doc,
    "远景的制定需要兼顾长期抱负与中期可行性。麦肯锡建议将远景分解为不同时间维度上的具体目标："
    "第二年、第三年、五年、十年乃至二十年的阶段性目标，形成一个递进的战略目标体系。")

add_heading_custom(doc, '（三）范围：业务的边界与重点', level=2)
add_paragraph_custom(doc,
    "范围定义了企业将从事哪些业务、不从事哪些业务，以及在哪些市场、哪些客户群体中展开竞争。"
    "范围决策直接决定了企业的资源分配方向和业务组合结构。麦肯锡指出，范围界定需要综合考虑以下因素：")
add_bullet_paragraph(doc, "公司现有的资源禀赋和能力基础；")
add_bullet_paragraph(doc, "竞争对手的业务布局和市场定位；")
add_bullet_paragraph(doc, "顾客需求的演变趋势和细分市场的吸引力；")
add_bullet_paragraph(doc, "行业法规政策的变化方向；")
add_bullet_paragraph(doc, "技术变革对业务边界的影响。")

add_heading_custom(doc, '（四）核心能力：竞争优势的根基', level=2)
add_image_with_caption(doc, os.path.join(img_dir, 'slide_07.png'), '图5 评估核心能力的方法')

add_paragraph_custom(doc,
    "核心能力是企业能够持续创造价值的独特技能和知识体系。麦肯锡特别强调，核心能力并非泛指企业所有的能力，"
    "而是那些能够驱动价值创造、优于竞争对手且在中期内具有可持续性的关键能力。识别核心能力需要经过以下四个步骤：")
add_bullet_paragraph(doc, "列出价值链，确定包含营运能力的步骤；")
add_bullet_paragraph(doc, "分解流程，确定创造价值最多的环节；")
add_bullet_paragraph(doc, "进一步分解为子流程；")
add_bullet_paragraph(doc, "确定驱动子流程的特定技能和知识。")

add_paragraph_custom(doc,
    "在此基础上，麦肯锡提出了一套核心能力筛选标准："
    "首先，该能力创造的驱动价值必须与公司的价值定位一致；"
    "其次，该能力必须具有优于竞争的基准参照；"
    "第三，该能力至少在中期内具有可持续性。"
    "通过这套标准，企业可以将初步的能力清单筛选为3-4个真正的核心竞争力。")

# ========== 第三章 分析形势，了解不确定性 ==========
add_heading_custom(doc, '三、分析形势，了解不确定性', level=1)
add_image_with_caption(doc, os.path.join(img_dir, 'slide_05.png'), '图6 分析形势的整体框架')

add_paragraph_custom(doc,
    "在明确了长期目标之后，战略制定的下一步是对企业所处的内外部环境进行系统性分析。"
    "麦肯锡将这一环节分为两个核心任务：设定基准线（了解现状）和建立未来观点（预测趋势）。"
    "这一环节的核心目的是识别和量化影响企业战略选择的不确定性因素。")

add_heading_custom(doc, '（一）设定基准线：全面了解现状', level=2)
add_image_with_caption(doc, os.path.join(img_dir, 'slide_06.png'), '图7 设定基准线：收集行业基本情况')

add_paragraph_custom(doc,
    "设定基准线要求对企业、顾客和竞争对手三个维度进行全面、深入的数据收集和分析。")

add_heading_custom(doc, '1. 公司维度', level=3)
add_paragraph_custom(doc,
    "对公司的分析主要聚焦于两个方面：经营业绩评估和核心能力评估。"
    "经营业绩评估需要系统审视企业在收入、利润、市场份额、资产回报率等关键指标上的表现；"
    "核心能力评估则需要对照前述的核心能力框架，识别企业在价值链各环节上的优势与短板。")

add_heading_custom(doc, '2. 顾客维度', level=3)
add_image_with_caption(doc, os.path.join(img_dir, 'slide_08.png'), '图8 市场细分方法')

add_paragraph_custom(doc,
    "顾客分析是麦肯锡战略方法论的精髓之一。麦肯锡提出了一套系统的市场细分方法，从八个维度对客户群进行划分：")
add_bullet_paragraph(doc, "需求：客户需要或渴求何种价值？")
add_bullet_paragraph(doc, "行为：客户在市场中的行为如何？")
add_bullet_paragraph(doc, "地域：客户的地理位置在哪里？")
add_bullet_paragraph(doc, "场合：何种场景下产生购买行为？")
add_bullet_paragraph(doc, "组织性：客户的组织结构有什么特点？")
add_bullet_paragraph(doc, "限制：影响客户行为的限制是什么？")
add_bullet_paragraph(doc, "认知：客户对市场的认识程度如何？")
add_bullet_paragraph(doc, "赢利性：从财务角度看，与客户的关系是否能带来利润？")

add_paragraph_custom(doc,
    "在完成市场细分后，还需要对各细分市场的吸引力进行评估。"
    "评估维度包括：细分市场的规模、获利能力、增长趋势、地理分布、决策特点、订单特征以及可开发的客户群规模等。")
add_image_with_caption(doc, os.path.join(img_dir, 'slide_09.png'), '图9 评估不同细分市场的吸引力')

add_heading_custom(doc, '3. 竞争对手维度', level=3)
add_paragraph_custom(doc,
    "竞争对手分析的核心任务是确定相对成本高低和相对价值定位。"
    "这需要系统收集竞争对手的产品、价格、渠道、服务、技术等方面的信息，"
    "并通过成本结构分析和价值曲线对比，明确企业在竞争格局中的相对位置。")

add_heading_custom(doc, '（二）建立未来观点：洞察不确定性', level=2)
add_image_with_caption(doc, os.path.join(img_dir, 'slide_10.png'), '图10 制定未来发展目标：行业模型与不确定性模型')

add_paragraph_custom(doc,
    "在了解现状的基础上，战略制定需要对未来的不确定性进行系统分析。"
    "麦肯锡认为，不同的不确定性需要采用不同的分析工具和应对策略。"
    "根据不确定程度的高低，可以将未来情景划分为四个层次：")

add_bullet_paragraph(doc, "有用的预测：可以对未来做出有用的、准确的单一预测。例如，预测手持移动设备的市场规模。")
add_bullet_paragraph(doc, "互不关联的前景预测：可以对未来做出几个互不关联的预测，但无法确定具体哪一个正确。例如，竞争对手对产能投资的反应。")
add_bullet_paragraph(doc, "持续的不确定性：仍旧存在不确定性的几个方面，但是通过分析并不能减少几个互不关联的预测之间的结构连贯性。")
add_bullet_paragraph(doc, "真正的不明确性：包含持续不确定性的多个方面，几乎无法做出有意义的预测。例如，苏联解体后在该国的早期投资。")

add_paragraph_custom(doc,
    "为了建立对未来趋势的系统理解，麦肯锡广泛运用波特五力模型（Porter Model）和行业微观经济学模型。"
    "波特五力模型从供应商能力、买方议价能力、新进入者威胁、替代品威胁和行业内部竞争五个维度，"
    "系统分析行业的利润潜力和竞争动态。行业微观经济学模型则进一步深入需求、监管、技术等微观经济变量，"
    "揭示行业结构/行为和竞争基础的深层逻辑。")
add_image_with_caption(doc, os.path.join(img_dir, 'slide_11.png'), '图11 波特五力模型详细分析框架')

add_image_with_caption(doc, os.path.join(img_dir, 'slide_12.png'), '图12 不确定程度的四个层次')

add_paragraph_custom(doc,
    "此外，麦肯锡还强调对行业竞争基础的深刻理解。"
    "根据行业特性不同，竞争优势可能来源于不同的基础：结构优势（如市场进入壁垒、全球性规模、技术壁垒）、"
    "洞察力/预见能力（如对监管变化的预判、对客户需求的深度理解）、一线执行能力（如渠道管理、客户关系维护）"
    "以及相互依赖的系统（如联盟、网络和互联网平台带来的网络效应）。")
add_image_with_caption(doc, os.path.join(img_dir, 'slide_13.png'), '图13 了解行业行为与竞争基础')

add_image_with_caption(doc, os.path.join(img_dir, 'slide_15.png'), '图14 评价特定技术：技术、业务与经济议题')

# ========== 第四章 界定业务范围并决定战略立场 ==========
add_heading_custom(doc, '四、界定业务范围并决定战略立场', level=1)
add_image_with_caption(doc, os.path.join(img_dir, 'slide_16.png'), '图15 事业部战略规划')

add_paragraph_custom(doc,
    "在完成了形势分析和不确定性评估之后，企业需要对自身的业务范围进行清晰界定，并据此确定战略立场。"
    "这一环节是战略制定从\"分析\"走向\"决策\"的关键转折点。")

add_heading_custom(doc, '（一）界定业务范围', level=2)
add_image_with_caption(doc, os.path.join(img_dir, 'slide_17.png'), '图16 界定业务范围：评估多元化业务组合')

add_paragraph_custom(doc,
    "麦肯锡强调，业务范围的界定不是一次性的决策，而是一个需要不断审视和调整的动态过程。"
    "在界定业务范围时，企业需要评估并安排有活力的多元化业务组合。"
    "麦肯锡提出了一套评估业务组合的系统性框架，要求企业从多个维度审视每一项业务：")

add_bullet_paragraph(doc, "产品相关性：核心业务与新产品之间的技术、市场协同程度；")
add_bullet_paragraph(doc, "地区覆盖：核心地区与新地区的市场成熟度和进入壁垒；")
add_bullet_paragraph(doc, "赢利能力：核心业务的回报水平与新业务的净现值预期；")
add_bullet_paragraph(doc, "增长潜力：核心业务的增长空间与新业务的增长速度。")

add_paragraph_custom(doc,
    "通过将客户的业务组合和竞争对手的业务组合投射到增长阶段矩阵上，"
    "企业可以清晰地识别自身业务组合的优势和短板，并据此调整资源配置和发展重点。")

add_heading_custom(doc, '（二）决定战略立场', level=2)
add_image_with_caption(doc, os.path.join(img_dir, 'slide_18.png'), '图17 决定战略立场：五种典型类型')

add_paragraph_custom(doc,
    "战略立场是企业在面对不确定性时选择的基本姿态。麦肯锡将战略立场归纳为五种典型类型：")

add_bullet_paragraph(doc, "改变未来：在确定行业如何运作的过程中起到领导作用，主动塑造行业规则和发展方向。")
add_bullet_paragraph(doc, "迅速适应：以捕捉机遇的速度性、机敏性和灵活性取胜，快速响应市场变化。")
add_bullet_paragraph(doc, "保留参与的权利：大手笔投资以赢得竞争，但避免过早投入，保持战略灵活性。")
add_bullet_paragraph(doc, "接受现实并回应：适应发展潮流，在既定规则下寻求最优竞争位置。")
add_bullet_paragraph(doc, "退出：决定不参与正在发展的业务，主动剥离或收缩非核心资产。")

add_paragraph_custom(doc,
    "选择何种战略立场，取决于企业所处的行业不确定性程度、自身的资源禀赋和风险偏好。"
    "在高不确定性环境下，\"保留参与的权利\"和\"迅速适应\"往往是更稳妥的选择；"
    "而在确定性较高的市场中，\"改变未来\"则可能带来超额回报。")

add_heading_custom(doc, '（三）战略选项的类型', level=2)
add_paragraph_custom(doc,
    "在确定战略立场的过程中，麦肯锡还提出了一套战略选项分类框架，帮助企业系统化地思考和评估不同的战略选择：")

add_bullet_paragraph(doc, "大笔赌注：对某一行动做出重大承诺，可能产生极高回报，但也可能产生严重后果。例如建设大型合资企业、大量投资网络新创公司。")
add_bullet_paragraph(doc, "无悔行为：无论行业最终如何变化都合理的行动。例如充分开发现有的硬件业务。")
add_bullet_paragraph(doc, "真实选择和财务选择：运营选择如工厂的灵活性，以及应急财务安排。例如拓展电脑业务时保留退出期权。")
add_bullet_paragraph(doc, "保险行为：专门设计出来防止一个大赌注失败的选择。例如建立研发合作伙伴关系，以防自身研发失败。")

# ========== 第五章 确定优势来源 ==========
add_heading_custom(doc, '五、确定优势来源', level=1)
add_image_with_caption(doc, os.path.join(img_dir, 'slide_19.png'), '图18 确定优势来源')

add_paragraph_custom(doc,
    "竞争优势是企业战略的核心。麦肯锡认为，企业的优势来源主要可以归纳为三大类："
    "结构性优势、一线执行优势和洞察力/预见能力优势。"
    "这三类优势并非相互排斥，优秀的企业往往能够在多个维度上同时构建竞争优势。")

add_heading_custom(doc, '（一）结构性优势', level=2)
add_paragraph_custom(doc,
    "结构性优势来源于企业在行业结构中所占据的有利位置。"
    "这种优势往往具有较强的稳定性和可持续性，因为竞争对手难以在短期内复制或超越。"
    "典型的结构性优势包括：")

add_bullet_paragraph(doc, "规模经济：通过大规模生产降低单位成本，形成成本领先优势；")
add_bullet_paragraph(doc, "范围经济：通过业务协同降低综合成本，提高资源利用效率；")
add_bullet_paragraph(doc, "网络效应：平台或生态系统的用户规模带来价值递增；")
add_bullet_paragraph(doc, "独家供应关系：通过与关键供应商建立排他性合作获取稀缺资源；")
add_bullet_paragraph(doc, "专利和知识产权：通过技术壁垒阻止竞争对手模仿。")

add_paragraph_custom(doc,
    "结构性优势的构建通常需要较大的前期投入和较长的时间积累，但一旦建立，往往能形成持久的竞争壁垒。")

add_heading_custom(doc, '（二）一线执行优势', level=2)
add_paragraph_custom(doc,
    "一线执行优势来源于企业在日常运营中持续优于竞争对手的表现。"
    "这种优势不像结构性优势那样显而易见，但却是许多成功企业的真正核心竞争力所在。"
    "一线执行优势的典型体现包括：")

add_bullet_paragraph(doc, "客户关系管理：与客户建立深度信任关系，提供卓越的服务体验；")
add_bullet_paragraph(doc, "产品开发与推出：快速将市场需求转化为高质量产品；")
add_bullet_paragraph(doc, "渠道管理：构建高效、覆盖广泛的销售和分销网络；")
add_bullet_paragraph(doc, "运营效率：在生产、物流、供应链等环节实现成本和质量的最优平衡。")

add_paragraph_custom(doc,
    "一线执行优势的构建需要企业在组织文化、人才发展和流程优化方面进行长期投入。"
    "它往往根植于企业的管理习惯和员工的行为模式中，难以被竞争对手简单模仿。")

add_heading_custom(doc, '（三）洞察力/预见能力优势', level=2)
add_paragraph_custom(doc,
    "洞察力/预见能力优势是企业通过建立或拥有他人不具备的知识而创造的价值。"
    "在信息不对称的市场中，这种优势尤为宝贵。典型的洞察力优势包括：")

add_bullet_paragraph(doc, "对客户需求的深度理解：准确把握客户需求的性质、地点和规模；")
add_bullet_paragraph(doc, "对监管变化的预判：提前布局以应对政策调整带来的机遇或挑战；")
add_bullet_paragraph(doc, "对技术趋势的洞察：识别颠覆性技术的潜在影响并提前布局；")
add_bullet_paragraph(doc, "对竞争动态的敏锐感知：及时捕捉竞争对手的战略动向并做出反应。")

add_paragraph_custom(doc,
    "洞察力优势的构建需要企业建立系统化的信息收集和分析机制，"
    "培养具有深度行业知识和分析能力的专业人才队伍，并将洞察能力嵌入组织的决策流程中。")

# ========== 第六章 设计价值实现系统 ==========
add_heading_custom(doc, '六、设计价值实现系统', level=1)
add_image_with_caption(doc, os.path.join(img_dir, 'slide_14.png'), '图19 重新审视业务体系发现新机会')

add_paragraph_custom(doc,
    "战略的价值不仅在于方向的选择，更在于价值的实现。"
    "麦肯锡强调，企业需要设计一套完整的价值实现系统，将战略目标转化为具体的业务活动和组织能力。"
    "这一系统包括业务系统设计、协同效应管理和能力平台建设三个核心组成部分。")

add_heading_custom(doc, '（一）业务系统设计', level=2)
add_paragraph_custom(doc,
    "业务系统是企业创造和传递价值的整体流程架构。麦肯锡提出，企业应当从传统的职能导向型组织，"
    "转变为以客户为中心的业务系统导向型组织。典型的业务系统涵盖以下关键环节：")

add_bullet_paragraph(doc, "研发：产品创新和技术开发；")
add_bullet_paragraph(doc, "采购：原材料和服务的获取；")
add_bullet_paragraph(doc, "制造：产品的生产和质量控制；")
add_bullet_paragraph(doc, "营销：品牌推广和市场沟通；")
add_bullet_paragraph(doc, "分销：产品的物流和渠道管理；")
add_bullet_paragraph(doc, "客户关系管理：客户服务和关系维护。")

add_paragraph_custom(doc,
    "麦肯锡特别强调，企业应当\"通过彻底重新审视业务体系发现新机会\"。"
    "这意味着企业不应满足于对现有业务流程的渐进式改进，而应敢于打破传统的职能边界，"
    "重新设计业务系统以实现更大的解决方案空间和更充分的创造力发挥。")

add_heading_custom(doc, '（二）协同效应管理', level=2)
add_image_with_caption(doc, os.path.join(img_dir, 'slide_20.png'), '图20 设计价值实现系统：协同效应与矛盾分析')

add_paragraph_custom(doc,
    "在多元化经营的企业中，如何实现各业务单元之间的协同效应是价值实现的关键。"
    "麦肯锡提出了一套系统化的协同效应分析框架，要求企业从两个维度审视业务组合：")

add_bullet_paragraph(doc, "可能的协同效应：不同业务之间在品牌、渠道、技术、客户、采购等方面可能产生的协同价值；")
add_bullet_paragraph(doc, "可能的矛盾：不同业务之间在资源竞争、品牌冲突、渠道矛盾、反垄断风险等方面可能产生的负面效应。")

add_paragraph_custom(doc,
    "通过构建模块矩阵（Building Block Matrix），企业可以系统地评估不同业务组合之间的协同效应和潜在冲突，"
    "从而做出更加理性的业务组合决策。")

add_heading_custom(doc, '（三）能力平台建设', level=2)
add_image_with_caption(doc, os.path.join(img_dir, 'slide_22.png'), '图21 用能力框架评估商业机会')
add_image_with_caption(doc, os.path.join(img_dir, 'slide_23.png'), '图22 对模块进行排序与优先级管理')
add_image_with_caption(doc, os.path.join(img_dir, 'slide_24.png'), '图23 将机会按三种区域进行划分')

add_paragraph_custom(doc,
    "能力平台是支撑业务系统运转的基础性能力集合。麦肯锡将能力分为三个层次：")

add_bullet_paragraph(doc, "能力平台：企业的基础性能力，如无线接口技术、计算机联网技能、标准设定能力等；")
add_bullet_paragraph(doc, "职能技能：各职能领域的专业能力，如低成本制造、分销渠道管理等；")
add_bullet_paragraph(doc, "特有资产和特殊关系：企业独有的资源禀赋和外部合作关系。")

add_paragraph_custom(doc,
    "能力平台建设的关键在于识别\"需要的能力\"与\"与世界一流水平的差距\"，"
    "并据此制定有针对性的能力提升计划。企业需要基于行业发展趋势、目标细分市场和自身战略定位，"
    "在各个商业领域集中资源构建关键能力模块。")

# ========== 第七章 按增长阶段分析业务组合 ==========
add_heading_custom(doc, '七、按增长阶段分析业务组合', level=1)
add_image_with_caption(doc, os.path.join(img_dir, 'slide_21.png'), '图24 按增长阶段分析业务组合')

add_paragraph_custom(doc,
    "企业的业务组合如同一个投资组合，需要在增长性、赢利性和风险性之间寻求平衡。"
    "麦肯锡提出了一套基于增长阶段的业务组合分析方法，帮助企业评估现有业务组合的健康程度，并识别需要采取的战略行动。")

add_heading_custom(doc, '（一）增长阶段定义', level=2)
add_paragraph_custom(doc,
    "麦肯锡将行业的增长周期划分为不同的阶段，每个阶段具有不同的市场特征和竞争规则。"
    "企业需要首先为客户所在的行业定义增长阶段，并按增长阶段定义行业特有的衡量标准。"
    "典型的增长阶段包括：导入期、成长期、成熟期和衰退期。")

add_heading_custom(doc, '（二）业务组合评估', level=2)
add_paragraph_custom(doc,
    "在定义了增长阶段之后，企业需要对自身和竞争对手的业务组合进行系统性评估。"
    "评估的核心步骤包括：")

add_bullet_paragraph(doc, "分析和评估客户现有的业务组合和研发管道；")
add_bullet_paragraph(doc, "分析和评估竞争对手的业务组合和研发管道；")
add_bullet_paragraph(doc, "将客户的业务组合投射到增长阶段矩阵上；")
add_bullet_paragraph(doc, "将竞争对手的业务组合投射到增长阶段矩阵上进行对比；")
add_bullet_paragraph(doc, "确定客户在增长阶段的业务组合所需的构建模块；")
add_bullet_paragraph(doc, "为客户调整业务组合提出可选方案；")
add_bullet_paragraph(doc, "平衡客户各增长阶段的业务组合。")

add_paragraph_custom(doc,
    "通过这一分析，企业可以清晰地识别业务组合的结构性弱点，"
    "例如过度依赖成熟业务而缺乏增长引擎，或者在新业务上投入过多而忽视核心业务的现金流贡献。")

add_heading_custom(doc, '（三）战略行动制定', level=2)
add_paragraph_custom(doc,
    "基于业务组合评估的结果，企业需要制定针对性的战略行动。"
    "这些行动可能包括：加大对高潜力成长业务的投入、通过并购填补能力短板、"
    "对衰退业务进行剥离或重组、以及通过研发管道建设培育未来的增长引擎等。")

# ========== 第八章 确定财务目标并达成共识 ==========
add_heading_custom(doc, '八、确定财务目标并达成共识', level=1)
add_image_with_caption(doc, os.path.join(img_dir, 'slide_25.png'), '图25 确定财务目标并达成共识')

add_paragraph_custom(doc,
    "战略必须最终落脚于可量化的财务目标。麦肯锡认为，战略制定过程必须包含财务目标的明确设定，"
    "并在管理层和股东之间就这些目标达成共识。")

add_heading_custom(doc, '（一）财务目标的维度', level=2)
add_paragraph_custom(doc,
    "财务目标应当涵盖收入、利润和增长等多个维度：")

add_bullet_paragraph(doc, "收入目标：明确未来各年度的销售收入目标，以及收入年增长率的提升路径；")
add_bullet_paragraph(doc, "利润目标：设定利润规模和利润年增长率的具体指标；")
add_bullet_paragraph(doc, "投资回报目标：确保各业务单元的投资资本回报率（ROIC）达到或超过资本成本；")
add_bullet_paragraph(doc, "现金流目标：平衡增长投资与现金回报，确保企业财务健康。")

add_heading_custom(doc, '（二）目标设定的原则', level=2)
add_paragraph_custom(doc,
    "麦肯锡强调，财务目标的设定应当遵循以下原则：")

add_bullet_paragraph(doc, "挑战性：目标应当具有一定难度，能够激发组织的潜能；")
add_bullet_paragraph(doc, "可实现性：目标必须建立在严谨的分析和现实的假设基础之上；")
add_bullet_paragraph(doc, "可分解性：总体目标应当能够分解到各业务单元、各职能部门和各时间周期；")
add_bullet_paragraph(doc, "可追踪性：必须建立完善的绩效追踪体系，确保目标执行过程可控。")

add_paragraph_custom(doc,
    "财务目标的设定不是简单的数字游戏，而是战略意图的量化表达。"
    "每一个财务指标背后都应当有清晰的战略逻辑支撑，说明\"为什么\"以及\"如何实现\"。")

add_heading_custom(doc, '（三）达成共识', level=2)
add_paragraph_custom(doc,
    "战略的成功实施离不开组织内部的高度共识。麦肯锡强调，财务目标和管理层承诺必须在董事会、"
    "高管团队和各级管理者之间进行充分沟通和讨论，确保每个人都理解战略方向、认同目标设定，"
    "并愿意为之承担责任。只有在组织内部形成真正的共识，战略才能从纸面走向现实。")

# ========== 第九章 实施测试与计划 ==========
add_heading_custom(doc, '九、实施测试与计划', level=1)
add_image_with_caption(doc, os.path.join(img_dir, 'slide_26.png'), '图26 为实施进行测试和计划')

add_paragraph_custom(doc,
    "战略制定的最终目的是实施。麦肯锡认为，战略计划必须包含详细的实施路径、"
    "明确的责任分工和严格的测试机制，以确保战略能够落地执行。")

add_heading_custom(doc, '（一）实施计划的要素', level=2)
add_paragraph_custom(doc,
    "一个完整的实施计划应当包含以下要素：")

add_bullet_paragraph(doc, "明确的行动清单：将战略目标分解为具体的行动项目；")
add_bullet_paragraph(doc, "清晰的时间表：为每一项行动设定开始时间和完成时间；")
add_bullet_paragraph(doc, "责任分工：明确每一项行动的负责人和参与人员；")
add_bullet_paragraph(doc, "资源配置：确定每一项行动所需的资金、人力和技术资源；")
add_bullet_paragraph(doc, "里程碑设定：在实施过程中设置关键检查点，用于评估进展和调整方向。")

add_heading_custom(doc, '（二）战略测试', level=2)
add_paragraph_custom(doc,
    "在实施之前，麦肯锡建议对战略方案进行严格的\"压力测试\"。"
    "测试的内容包括：")

add_bullet_paragraph(doc, "内部一致性测试：战略的各个组成部分是否相互协调、逻辑自洽；")
add_bullet_paragraph(doc, "资源可行性测试：企业是否拥有实施战略所需的资源和能力；")
add_bullet_paragraph(doc, "风险敏感性测试：在关键假设发生变化时，战略是否仍然稳健；")
add_bullet_paragraph(doc, "竞争反应测试：如果竞争对手采取反制措施，战略是否仍然有效。")

add_paragraph_custom(doc,
    "通过系统化的战略测试，企业可以在正式实施前识别潜在的风险和漏洞，"
    "避免将资源投入到有严重缺陷的战略方案中。")

add_heading_custom(doc, '（三）动态调整机制', level=2)
add_paragraph_custom(doc,
    "战略不是一成不变的蓝图，而是需要在执行过程中不断学习和调整的动态过程。"
    "麦肯锡强调，企业必须建立动态的战略管理机制，定期审视战略假设的有效性，"
    "根据市场环境的变化及时调整战略方向和实施计划。"
    "这种\"制定-执行-学习-调整\"的循环，是确保战略持续有效的根本保障。")

# ========== 第十章 结语 ==========
add_heading_custom(doc, '十、结语', level=1)
add_paragraph_custom(doc,
    "麦肯锡的战略制定流程是一套经过长期实践检验的系统化方法论。"
    "它强调以事实为基础、以分析为核心、以行动为导向，帮助企业在复杂多变的商业环境中找到清晰的发展方向。")

add_paragraph_custom(doc,
    "这八个步骤——确定长期目标、分析形势、界定业务范围、确定优势来源、"
    "设计价值实现系统、分析业务组合、确立财务目标、制定实施计划——"
    "构成了一个完整的战略管理闭环。每一个步骤都有其独特的分析工具和决策框架，"
    "但又相互关联、相互支撑，共同服务于企业的战略成功。")

add_paragraph_custom(doc,
    "需要指出的是，麦肯锡的方法论并非放之四海而皆准的万能公式。"
    "不同行业、不同规模、不同发展阶段的企业，在应用这套方法论时需要结合自身的实际情况进行灵活调整。"
    "方法论的精髓在于其系统化的思维方式和严谨的分析逻辑，而非具体的工具模板。"
    "只有真正理解和内化了这种思维方式，企业才能在实践中创造出属于自己的战略智慧。")

add_paragraph_custom(doc,
    "在当今数字化、全球化的时代背景下，商业环境的不确定性日益加剧，"
    "战略制定的难度也在不断提升。然而，无论环境如何变化，"
    "麦肯锡方法论所倡导的\"深入分析、系统思考、果断行动\"的基本原则依然具有强大的生命力。"
    "对于每一位致力于推动企业持续发展的管理者而言，深入理解和熟练运用这套方法论，"
    "无疑是提升战略领导力的重要途径。")

# 保存文档
output_path = r'd:\study\麦肯锡战略制定流程研究报告（含配图）.docx'
doc.save(output_path)
print(f"Word 报告已生成: {output_path}")
