#!/usr/bin/env python3
"""
Markdown 到 Word (特定格式) 转换工具 v2.17
使用 Pandoc 进行基础解析，然后使用 python-docx 进行精细化排版

v2.17 改进（2026-07-17 complaint 类型排版优化：原告/被告缩进加粗、案由标签加粗、数字子项缩进修复、落款日期识别放宽）：
- complaint 文档类型：原告/被告段落从顶格无缩进改为缩进两个中文字符，冒号前标签加粗。
- complaint 文档类型：案由段落保持缩进两个中文字符，"案由："标签加粗。
- complaint 文档类型：新增诉讼请求数字子项（如"1.""2."）清除编号列表默认缩进逻辑，避免与段落缩进叠加。
- complaint 文档类型：放宽落款日期识别正则，兼容"2026年  月  日"等带空格格式，确保右对齐。
- complaint 文档类型：新增"法定代表人："落款行右对齐支持，与"起诉人：""日期："保持一致。

v2.16 改进（2026-07-15 标题页信息识别扩展至"关于："）：
- 标题页信息关键词 TITLE_PAGE_KEYWORDS 新增 "关于："，使法律服务方案、法律意见书等文书中以"关于："开头的主题行被识别为标题页信息行，标签加粗、值不加粗、顶格（无缩进）。

v2.15 改进（2026-07-04 代理词/代理意见首部信息自动加粗与致文抬头顶格）：
- defense 文档类型后处理新增：在首部状态识别案件信息行（案号、案由、上诉人/被上诉人、委托诉讼代理人等），
  对冒号前的标签加粗、冒号后的内容不加粗，首行缩进两个中文字符。
- defense 文档类型后处理新增：识别"尊敬的审判长、审判员"等致文抬头，自动加粗、顶格（无缩进），
  与正文首行缩进区分开。
- 与 KAI Pro 06 模块协同：同步在 06 技能中明确首部标签加粗、致文抬头加粗顶格的格式要求。

v2.14 改进（2026-07-04 证据目录尾部说明自动清理）：
- evidence 文档类型后处理：一旦检测到尾部"说明""备注""附注"标题或连续编号列表，
  即从该段起删除至文档末尾，避免对外提交的证据目录混入内部解释性文字。
- 与 KAI Pro 05 模块协同：同步在 05 技能中明确禁止证据目录正文末尾附加"说明/备注"段落。

v2.13 改进（2026-07-04 新增 evidence 文档类型与 KAI Pro 05 协同优化）：
- 新增 evidence 文档类型：针对当事人名义证据目录执行专用后处理
  - 标题页"案件：""提交人：""提交日期："标签加粗、值不加粗，首行缩进两个中文字符。
  - 分组标题"一、""二、"首行缩进两个中文字符、加粗。
  - 证据名称"证据 N. ..."整行加粗，首行缩进两个中文字符。
  - "证据说明：""证明："标签加粗、值不加粗，首行缩进两个中文字符。
  - 页码留空行及补充说明段落统一格式。
  - 新增证据目录格式审计报告：输出标题页、分组标题、证据名称、证据说明、证明识别数量。
- 与 KAI Pro 05 模块协同：同步规范证据目录 Markdown 输出结构。

v2.12 改进（2026-07-04 答辩状排版与 KAI Pro 04 协同优化）：
- defense 文档类型优化：
  - 首部"答辩人：""法定代表人："首行缩进两个中文字符，与正文统一。
  - 抗辩标题长度识别阈值放宽至 150 字符，避免长标题漏加粗。
  - 新增 preprocess_defense_markdown()：自动删除行首手动全角空格和标题手动加粗标记。
  - 新增 split_cizhi_if_merged()：兼容"此致"与法院名称未空行情况，自动拆分。
  - 新增答辩状格式审计报告：输出关键格式元素识别数量。
- 与 KAI Pro 04 模块协同：同步规范 Markdown 输出结构。

v2.10 改进（2026-06-23 起诉状专用格式与 --no-reference-doc）：
- 新增 --no-reference-doc 参数：强制不使用任何 Pandoc 模板，避免当事人名义诉讼文件被错误套用律所抬头
- 新增 complaint 文档类型：针对当事人名义民事起诉状执行专用后处理
  - 删除"当事人信息"标题
  - 原告/被告段落缩进两个中文字符，冒号前标签加粗（v2.17 调整）
  - 案由段落缩进两个中文字符，"案由："标签加粗（v2.17 调整）
  - "诉讼请求"标题缩进两字，标题下方紧贴诉求项
  - 诉求项以"一、""二、"段落呈现，不加粗、无空行
  - 诉讼请求数字子项（如"1.""2."）清除列表默认缩进，统一首行缩进两字（v2.17 新增）
  - "事实与理由"标题及小标题下方不空行
  - "此致"、法院名称按起诉状习惯排版
  - "起诉人：""日期："右对齐（v2.17 放宽日期识别）

v2.9 改进（2026-06-23 落款签名支持律所+律师姓名+日期三行紧凑排版）：
- 重构：案件信息行（case_info）字号从小四(12pt)统一为四号(14pt)，与正文一致
- 重构：案件信息行新增首行缩进2字符(28pt)，与正文段落格式统一
- 重构：标题页信息行（title_page）字号从小四(12pt)统一为四号(14pt)
- 重构：标题页信息行格式从"整行加粗"改为"标签加粗+值不加粗"，与案件信息行风格一致
- 新增 is_title_page_line() 辅助函数：判断段落是否为首部标题页信息行，
  在优先级1（案件信息行）中前置排除，避免首部信息行被误判为案例信息行
- 新增 TITLE_PAGE_KEYWORDS：'案件：''案号：''提交方：''代理律师：'
- 新增 CASE_INFO_KEYWORDS：'提交方：''代理律师：'
- 修复优先级冲突：首部信息行（致、案件、案号、提交方、代理律师等）与案例信息行
  含相同关键词（如"案号："），通过 is_title_page_line() 在前15段内优先判定为标题页信息行，
  交由 process_title_page_info() 处理（顶格、标签加粗值不加粗），
  案例部分的信息行仍由 process_case_info_line() 处理（缩进2字、标签加粗值不加粗）

v2.7 改进（2026-06-15 签名检测排除费用语境）：
- 修复：签名检测将含"律师"的费用正文误判为落款并右对齐
  "上述报价均为含税价。本所在收到贵司支付的每笔律师服务费后..." 中的"律师"
  匹配 STRONG_SIG_KEYWORDS 中的"律师"，但因"服务费"语境应排除
- 新增 SIGNATURE_EXCLUDE_CONTEXT 关键词列表：当段落同时包含签名关键词和
  费用/发票等正文语境词（如"律师费""服务费""报价""差旅费""含税价""发票"等），
  不作为签名处理，避免含"律师"的费用段落被右对齐
- 新增 split_signature_if_merged()：自动检测并拆分被 Pandoc 合并的落款签名段落
  当 Markdown 中使用 <br> 或连续无空行的加粗段落表示"律所名称 + 日期"时，
  Pandoc 可能将其合并为一个段落；现自动拆分为两个右对齐段落，中间无空行
- 优化 split_signature_if_merged()：拆分签名时自动在落款前补一个空段落，
  使正文与落款之间保持仅空一行的间距，避免空行过多或过少
- 优化 process_signature()：在签名检测前排除带 numPr 或以数字序号开头的段落，
  避免"风险代理费：…5个工作日内…"等正文被误判为落款右对齐
- 修复签名关键词过宽导致的正文误判：单独出现"年/月/日"等弱关键词不再触发签名检测，
  必须含强关键词或匹配完整日期格式，避免"人民币…5个工作日内…"等正文被误判
- 修复独立日期行被重复添加空行：已由 split_signature_if_merged() 拆分出的独立日期行
  仅设置右对齐格式，不再其前添加空段落
- 修复主循环段落列表不同步问题：预处理添加新段落后动态更新 doc.paragraphs 和段落总数，
  避免后续处理出现 IndexError

v2.5 改进（2026-06-15 编号列表与标题缩进统一）：
- 修复：Pandoc 生成的编号列表段首缩进过大（由 numbering.xml 默认 left=840 导致）
  现在统一将一级编号列表左缩进设为 2 字符（28pt），与正文首行缩进保持一致
- 新增 normalize_numbering_indent()：在保存前统一调整 numbering.xml 的 lvl0 缩进
- 优化 clear_list_paragraph_indent()：对编号段落显式设置段落级 left=0、firstLine=0，
  避免与列表样式叠加
- 统一文本特征标题缩进：一级/二级标题（一、（一））及数字小标题均左对齐、首行缩进 2 字符
- 兼容 Normal 样式编号段落：Pandoc 输出中编号项常为 Normal 样式但带 numPr，
  现通过 has_numbering() 一并识别并应用列表格式化
- 编号列表默认左对齐，避免两端对齐造成字间距不均
- 修复落款签名误判：排除带 numPr 或以数字序号开头的段落，避免正文被误判为落款右对齐

v2.4 改进（2026-06-15 报价函格式适配）：
- 主标题关键词扩展：新增"报价函"
- 标题页信息行扩展：新增"发件人：""日期："
- 案件信息关键词精确化：移除单独的关键词"案件"，避免正文内容被误判

v2.3 改进（2026-06-13 主标题误判修复）：
- 修复：案件信息关键词（如"案件"）与主标题关键词（如"法律分析报告"）重叠时的误判
  主标题"案件法律分析报告"以"案件"开头，此前被优先级的案件信息行处理器误判为案件信息行，
  导致主标题未居中、未使用黑体16pt。现增加排除逻辑：前3段内、长度≤20字、匹配主标题关键词的段落，
  不进入案件信息行处理，交由主标题处理器正确格式化。

v2.2 改进（2026-06-11代理意见实践优化）：
- 模板查找路径扩展：自动从 skill 安装目录(~/.workbuddy/skills/markdown-to-word/)查找律所模板
- 强制黑色/清除斜体改为可选开关：--force-black 和 --no-italic 参数，默认关闭
- 中文引号修复格式恢复完整：保存并恢复 color/italic/spacing 等全部格式属性
- 案件信息行关键词库扩充：新增案件/案号/答辩人/反诉原告等常见首部字段
- 各级标题统一加粗：H3-H6 标题全部自动加粗，符合公文规范

v2.1 改进（P0-P2优化方案）：
- 模板保护机制：安全设置页面边距，不重建sectPr，保留header/footer
- numbering.xml统一管理：修复编号列表缩进，消除异常空白
- 标题保护机制：正文处理器不再覆盖Heading和List样式
- 报告类标题页处理器：支持"咨询报告""研究报告"等报告类文档
- 配置内置化：减少外部依赖，支持从脚本目录自动查找模板
- 调试模式：--debug参数输出详细处理日志
"""

import subprocess
import sys
import os
import re
import argparse
import copy
import zipfile
import shutil
import xml.etree.ElementTree as ET

# 注册命名空间，防止序列化时添加ns0前缀
ET.register_namespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
ET.register_namespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
ET.register_namespace('wp', 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing')
ET.register_namespace('mc', 'http://schemas.openxmlformats.org/markup-compatibility/2006')
ET.register_namespace('w14', 'http://schemas.microsoft.com/office/word/2010/wordml')
ET.register_namespace('w15', 'http://schemas.microsoft.com/office/word/2012/wordml')

# 内置默认配置
DEFAULT_CONFIG = {
    "default_reference_doc": None,
    "lawyer_document_types": [
        "代理词", "代理意见", "工作报告", "服务方案", "法律分析意见",
        "法律意见书", "律师函", "工作汇报", "案情分析报告", "策略分析报告",
        "诉讼方案", "备忘录", "尽职调查报告", "合规审查意见", "风险提示书",
        "法律建议书", "法律分析报告", "分析报告", "法律分析", "分析意见",
        "工作汇报", "咨询报告", "研究报告", "评估报告", "审查报告"
    ],
    "heading_detection": {
        "max_length_level2": 35,
        "max_length_level3": 35,
        "max_length_level4": 50,
        "exclude_if_endswith_period": True,
        "clause_markers": ["（一）", "（二）", "（三）", "（四）", "（五）", "（六）", "（七）", "（八）", "（九）", "（十）"]
    },
    "signature_detection": {
        "exclude_clause_markers": True,
        "preserve_bold": True,
        "lookback_paragraphs": 10,
        "max_text_length": 50
    },
    "alignment": {
        "chinese_clause_left": True,
        "signature_right": True,
        "body_justify": True
    },
    "spacing": {
        "jianyu_before": 18,
        "signature_before": 18,
        "heading2_before": 18,
        "body_line_spacing": 1.5,
        "body_first_line_indent_pt": 28,
        "list_left_indent_pt": 28
    },
    "debug": {
        "show_processor_chain": True,
        "show_summary": True
    }
}


def load_config():
    """加载 config.json 并与默认配置合并"""
    config = copy.deepcopy(DEFAULT_CONFIG)
    script_dir = os.path.dirname(os.path.abspath(__file__))
    config_path = os.path.join(script_dir, 'config.json')
    if os.path.exists(config_path):
        import json
        try:
            with open(config_path, 'r', encoding='utf-8') as f:
                user_config = json.load(f)
            # 简单合并顶层键
            for key, value in user_config.items():
                if isinstance(value, dict) and key in config and isinstance(config[key], dict):
                    config[key].update(value)
                else:
                    config[key] = value
        except Exception as e:
            print(f"读取 config.json 失败: {e}，使用默认配置")
    return config


CONFIG = load_config()

try:
    from docx import Document
    from docx.shared import Pt, Mm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("错误: 当前 Python 环境缺少 python-docx 库。")
    print("请使用已安装依赖的系统 Python 运行: /usr/bin/python3 md2word_converter.py ...")
    print("或手动安装: /usr/bin/python3 -m pip install --user python-docx")
    sys.exit(1)


# =============================================================================
# 常量定义
# =============================================================================
LEFT_QUOTE = '\u201c'   # "
RIGHT_QUOTE = '\u201d'  # "

CASE_INFO_KEYWORDS = [
    '案　　号：', '案　　由：',
    '案　号：', '案　由：',
    '案号：', '案由：', '案件：', '质证人：',
    '上诉人（原审原告）：', '上诉人(原审原告)：',
    '上诉人：',
    '被上诉人（原审被告）：', '被上诉人(原审被告)：',
    '被上诉人：',
    '原审原告：', '原审被告：',
    '原告：', '被告：',
    '申请人：', '被申请人：',
    '上诉人（原审第三人）：', '被上诉人（原审第三人）：',
    '再审申请人：', '再审被申请人：',
    '申请执行人：', '被执行人：',
    '原　告：', '被　告：',
    '上 诉 人：', '被上诉人：',
    '委托诉讼代理人：', '诉讼代理人：',
    '提交方：', '提交　方：', '代理律师：',
    '案　　件：', '案号',
    '原审第三人：', '第三人：',
    '起诉人：', '反诉原告：', '反诉被告：',
    '答辩人：', '上诉人（一审原告）：', '被上诉人（一审被告）：',
]

TITLE_PAGE_KEYWORDS = ['致：', '案件：', '案由：', '案号：', '提交方：', '出具方：', '出具日期：', '代理律师：', '委托方：', '受托方：',
                       '委托人：', '受托人：', '报告编号：', '报告日期：', '发件人：', '日期：', '关于：']

GREETINGS = ['尊敬的', '审判长', '审判员', '法官', '仲裁员', '书记员', '各位领导']

MAIN_TITLE_KEYWORDS = ['庭审情况报告', '代理词', '代理意见', '答辩状', '起诉状',
                       '上诉状', '质证意见', '证据目录', '工作报告', '法律意见书',
                       '律师函', '备忘录', '尽职调查报告', '法律分析报告', '分析报告',
                       '法律分析', '分析意见', '服务方案', '工作汇报',
                       '咨询报告', '研究报告', '评估报告', '审查报告', '合规报告',
                       '报价函', '法律检索报告', '检索报告']

INFO_KEYWORDS = ['案号', '案件名称', '审理法院', '庭审时间', '开庭日期',
                 '诉讼代理人', '申请人', '被申请人', '原告', '被告',
                 '上诉人', '被上诉人']

# 强签名关键词：用于识别落款主体（律所、代理人、公司等）
STRONG_SIG_KEYWORDS = ['事务所', '律师', '代理人', '公司', '部门', '签字',
                       '日期', '起诉人', '原告', '具状人', '上诉人',
                       '被上诉人', '申请人', '被申请人', '盖章', '签名',
                       '委托代理人']
# 弱签名关键词：单独的"年/月/日"容易误判正文，需配合强关键词或完整日期格式使用
WEAK_SIG_KEYWORDS = ['年', '月', '日']
# 签名排除上下文关键词：当段落同时包含这些词和签名关键词时，
# 说明段落是费用/发票等正文内容而非落款签名，不进行右对齐处理
# 典型误判场景："律师服务费"(含"律师")、"诉讼费"(含"原告"等)
SIGNATURE_EXCLUDE_CONTEXT = ['律师费', '服务费', '报价', '差旅费', '诉讼费',
                              '保全费', '鉴定费', '公证费', '公告费', '执行申请费',
                              '发票', '含税价', '计收', '计费', '基础费', '风险费',
                              '代理费', '固定费', '互不抵扣', '一口价']

EXCLUDE_RECIPIENT = ['案件', '案号', '案件名称', '审理法院', '庭审时间', '开庭日期', '提交人',
                     '诉讼代理人', '申请人', '被申请人', '原告', '被告',
                     '上诉人', '被上诉人', '再审', '原审']

# 调试模式全局标志
DEBUG = False


def debug_log(msg):
    """调试日志输出"""
    if DEBUG:
        print(f"  [DEBUG] {msg}")


# =============================================================================
# 工具函数
# =============================================================================
def set_run_font(run, font_name='宋体', font_size=14, bold=None, color=None):
    """统一设置 run 的字体属性"""
    run.font.size = Pt(font_size)
    run.font.name = font_name
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), font_name)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color


def remove_borders(paragraph):
    """移除段落的边框线"""
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = pPr.find(qn('w:pBdr'))
    if pBdr is not None:
        pPr.remove(pBdr)


def normalize_fonts(doc, font_name='宋体', font_size=14):
    """
    兜底统一文档中所有 run 的字体属性，保留原有加粗/颜色/斜体/字号等格式。
    解决 Pandoc 转换后部分 run 的 rFonts 属性不完整导致显示不一致的问题。
    """
    from docx.oxml import OxmlElement
    all_paras = list(doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                all_paras.extend(cell.paragraphs)
    for para in all_paras:
        for run in para.runs:
            # 仅当字号未设置时才应用默认字号，避免覆盖标题等已有字号
            if run.font.size is None:
                run.font.size = Pt(font_size)
            # 统一设置字体名称（标题等如已设置其他中文字体，保留其字号但字体统一为宋体，
            # 如需保留黑体标题，应在使用本函数前完成标题处理且不再调用此处重置）
            run.font.name = font_name
            rPr = run._element.get_or_add_rPr()
            rFonts = rPr.find(qn('w:rFonts'))
            if rFonts is None:
                rFonts = OxmlElement('w:rFonts')
                rPr.insert(0, rFonts)
            rFonts.set(qn('w:eastAsia'), font_name)
            rFonts.set(qn('w:ascii'), font_name)
            rFonts.set(qn('w:hAnsi'), font_name)


def normalize_line_spacing(doc, line_spacing=1.5):
    """
    兜底统一文档中非空段落的行距，避免部分段落依赖样式继承导致不一致。
    """
    from docx.enum.text import WD_LINE_SPACING
    all_paras = list(doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                all_paras.extend(cell.paragraphs)
    for para in all_paras:
        if para.text.strip():
            if para.paragraph_format.line_spacing is None:
                para.paragraph_format.line_spacing = line_spacing
                para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE


def reset_para_format(para, align=None, first_indent=None, left_indent=None,
                      line_spacing=1.5, space_before=0, space_after=0):
    """重置段落格式"""
    if align is not None:
        para.alignment = align
    if first_indent is not None:
        para.paragraph_format.first_line_indent = first_indent
    if left_indent is not None:
        para.paragraph_format.left_indent = left_indent
    para.paragraph_format.line_spacing = line_spacing
    para.paragraph_format.space_before = Pt(space_before)
    para.paragraph_format.space_after = Pt(space_after)


def apply_font_to_runs(para, font_name='宋体', font_size=14, bold=None, color=None):
    """对段落中所有 run 统一设置字体"""
    for run in para.runs:
        set_run_font(run, font_name, font_size, bold, color)


def create_run_in_para(para, text, font_name='宋体', font_size=14, bold=None):
    """在段落中创建一个新 run 并设置字体"""
    run = para.add_run(text)
    set_run_font(run, font_name, font_size, bold)
    return run


# =============================================================================
# 安全设置页面边距（模板保护机制）
# =============================================================================
def safe_set_section_margins(doc, top_mm=25.4, bottom_mm=25.4,
                              left_mm=28, right_mm=28,
                              page_width_mm=210, page_height_mm=297):
    """
    安全设置页面边距，不重建sectPr以保留header/footer引用。
    直接操作XML中的pgMar和pgSz元素。
    """
    debug_log("设置页面边距（安全模式，保留header/footer）...")
    for section in doc.sections:
        sectPr = section._sectPr
        
        # 修改页面大小 pgSz
        pgSz = sectPr.find(qn('w:pgSz'))
        if pgSz is None:
            pgSz = OxmlElement('w:pgSz')
            sectPr.insert(0, pgSz)
        pgSz.set(qn('w:w'), str(int(Mm(page_width_mm).twips)))
        pgSz.set(qn('w:h'), str(int(Mm(page_height_mm).twips)))
        
        # 修改边距 pgMar
        pgMar = sectPr.find(qn('w:pgMar'))
        if pgMar is None:
            pgMar = OxmlElement('w:pgMar')
            sectPr.append(pgMar)
        pgMar.set(qn('w:top'), str(int(Mm(top_mm).twips)))
        pgMar.set(qn('w:bottom'), str(int(Mm(bottom_mm).twips)))
        pgMar.set(qn('w:left'), str(int(Mm(left_mm).twips)))
        pgMar.set(qn('w:right'), str(int(Mm(right_mm).twips)))
        pgMar.set(qn('w:header'), '720')
        pgMar.set(qn('w:footer'), '720')
        pgMar.set(qn('w:gutter'), '0')
    
    debug_log("页面边距设置完成")


# =============================================================================
# numbering.xml 统一管理
# =============================================================================
def fix_numbering_xml(docx_path):
    """
    修复 docx 文件中的 numbering.xml，统一编号列表缩进。
    将 Level 0 的 left 设为 2 字符（28pt = 560 twips），hanging 设为 0，
    使编号与正文均从段首缩进 2 字符处开始，避免编号位置偏右。
    """
    from docx.shared import Pt
    debug_log("修复 numbering.xml...")

    list_left = CONFIG.get('spacing', {}).get('list_left_indent_pt', 28)
    left_twips = int(list_left * 20)

    temp_dir = docx_path + '.tmp_unzip'
    if os.path.exists(temp_dir):
        shutil.rmtree(temp_dir)
    os.makedirs(temp_dir)
    
    try:
        # 解压 docx
        with zipfile.ZipFile(docx_path, 'r') as z:
            z.extractall(temp_dir)
        
        numbering_path = os.path.join(temp_dir, 'word', 'numbering.xml')
        if not os.path.exists(numbering_path):
            debug_log("未找到 numbering.xml，跳过")
            return
        
        # 解析并修改 numbering.xml
        tree = ET.parse(numbering_path)
        root = tree.getroot()
        
        ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        modified = 0
        
        for lvl in root.iter(f'{{{ns}}}lvl'):
            ilvl = lvl.get(f'{{{ns}}}ilvl')
            if ilvl == '0':
                pPr = lvl.find(f'{{{ns}}}pPr')
                if pPr is None:
                    pPr = ET.SubElement(lvl, f'{{{ns}}}pPr')
                
                ind = pPr.find(f'{{{ns}}}ind')
                if ind is None:
                    ind = ET.SubElement(pPr, f'{{{ns}}}ind')
                
                old_left = ind.get(f'{{{ns}}}left', 'N/A')
                old_hanging = ind.get(f'{{{ns}}}hanging', 'N/A')

                ind.set(f'{{{ns}}}left', str(left_twips))
                # 清除 hanging/firstLine，避免编号位置偏移
                for attr in [f'{{{ns}}}hanging', f'{{{ns}}}firstLine']:
                    if attr in ind.attrib:
                        del ind.attrib[attr]
                modified += 1

                debug_log(f"  修改 lvl@ilvl=0: left={old_left}->{left_twips}, hanging={old_hanging}->0")
        
        if modified > 0:
            tree.write(numbering_path, xml_declaration=True, encoding='UTF-8')
            debug_log(f"已修改 {modified} 个 numbering level 定义")
        
        # 重新打包 docx
        new_docx = docx_path + '.fixed.docx'
        with zipfile.ZipFile(new_docx, 'w', zipfile.ZIP_DEFLATED) as z:
            for root_dir, dirs, files in os.walk(temp_dir):
                for file in files:
                    file_path = os.path.join(root_dir, file)
                    arcname = os.path.relpath(file_path, temp_dir)
                    z.write(file_path, arcname)
        
        # 替换原文件
        shutil.move(new_docx, docx_path)
        debug_log("numbering.xml 修复完成")
        
    finally:
        if os.path.exists(temp_dir):
            shutil.rmtree(temp_dir)


def clear_list_paragraph_indent(para):
    """
    规范化List段落缩进：段落级 left/firstLine 置 0，由 numbering.xml 统一控制编号位置，
    避免段首空白过多或与列表样式叠加。
    """
    from docx.shared import Pt
    pf = para.paragraph_format
    pf.left_indent = Pt(0)
    pf.first_line_indent = Pt(0)

    pPr = para._p.find(qn('w:pPr'))
    if pPr is not None:
        ind = pPr.find(qn('w:ind'))
        if ind is None:
            from docx.oxml import OxmlElement
            ind = OxmlElement('w:ind')
            pPr.append(ind)
        # 移除 hanging/firstLine 属性
        for attr in [qn('w:hanging'), qn('w:firstLine')]:
            if attr in ind.attrib:
                del ind.attrib[attr]
        # 段落级 left 置 0，编号位置由 numbering.xml 控制
        ind.set(qn('w:left'), '0')
        debug_log("  规范化List段落缩进: left=0, firstLine=0, 编号位置由numbering.xml控制")


def normalize_numbering_indent(doc):
    """
    统一编号列表（含数字编号和项目符号）的numbering.xml缩进：
    第一级列表整体左缩进2字符，取消hanging缩进，避免编号位置过右。
    """
    from docx.oxml import OxmlElement
    list_left = CONFIG.get('spacing', {}).get('list_left_indent_pt', 28)
    left_twips = int(list_left * 20)

    num_part = doc.part.numbering_part
    for an in num_part._element.findall(qn('w:abstractNum')):
        for lvl in an.findall(qn('w:lvl')):
            if lvl.get(qn('w:ilvl')) != '0':
                continue
            pPr = lvl.find(qn('w:pPr'))
            if pPr is None:
                pPr = OxmlElement('w:pPr')
                lvl.append(pPr)
            ind = pPr.find(qn('w:ind'))
            if ind is None:
                ind = OxmlElement('w:ind')
                pPr.append(ind)
            ind.set(qn('w:left'), str(left_twips))
            # 清除可能导致编号位置过右的hanging/firstLine
            for attr in [qn('w:hanging'), qn('w:firstLine')]:
                if attr in ind.attrib:
                    del ind.attrib[attr]
    debug_log(f"  统一编号列表缩进: left={list_left}pt")


# =============================================================================
# 中文引号修复
# =============================================================================
def fix_quotes_in_paragraph(para):
    """
    修复段落中的中文引号方向问题。
    若段落中只有右弯引号（"）而无左弯引号（"），
    则按出现顺序交替替换为左引号和右引号。
    """
    runs_data = []
    for run in para.runs:
        text = run.text
        if text:
            # 保存完整的格式属性，确保引号修复后格式不丢失
            rPr = run._element.find(qn('w:rPr'))
            color_val = None
            spacing_val = None
            if rPr is not None:
                color_elem = rPr.find(qn('w:color'))
                if color_elem is not None:
                    color_val = color_elem.get(qn('w:val'))
                spacing_elem = rPr.find(qn('w:spacing'))
                if spacing_elem is not None:
                    spacing_val = spacing_elem.get(qn('w:val'))
            runs_data.append({
                'text': text,
                'bold': run.font.bold,
                'size': run.font.size,
                'name': run.font.name,
                'italic': run.font.italic,
                'color': color_val,
                'spacing': spacing_val,
            })

    full_text = ''.join(r['text'] for r in runs_data)
    if RIGHT_QUOTE not in full_text:
        return 0

    has_left = LEFT_QUOTE in full_text
    if has_left:
        return 0

    new_text = ''
    quote_count = 0
    for ch in full_text:
        if ch == RIGHT_QUOTE:
            if quote_count % 2 == 0:
                new_text += LEFT_QUOTE
            else:
                new_text += RIGHT_QUOTE
            quote_count += 1
        else:
            new_text += ch

    if new_text == full_text:
        return 0

    para.clear()
    start = 0
    for rd in runs_data:
        old_len = len(rd['text'])
        new_chunk = new_text[start:start + old_len]
        if new_chunk:
            run = para.add_run(new_chunk)
            run.font.bold = rd['bold']
            run.font.size = rd['size']
            run.font.name = rd['name']
            run.font.italic = rd['italic']
            rPr = run._element.get_or_add_rPr()
            # 恢复颜色
            if rd['color']:
                color_elem = rPr.find(qn('w:color'))
                if color_elem is None:
                    color_elem = OxmlElement('w:color')
                    rPr.insert(0, color_elem)
                color_elem.set(qn('w:val'), rd['color'])
            # 恢复字间距
            if rd['spacing']:
                spacing_elem = rPr.find(qn('w:spacing'))
                if spacing_elem is None:
                    spacing_elem = OxmlElement('w:spacing')
                    rPr.append(spacing_elem)
                spacing_elem.set(qn('w:val'), rd['spacing'])
            rFonts = rPr.find(qn('w:rFonts'))
            if rFonts is None:
                rFonts = OxmlElement('w:rFonts')
                rPr.insert(0, rFonts)
            rFonts.set(qn('w:eastAsia'), '宋体')
        start += old_len

    if start < len(new_text):
        run = para.add_run(new_text[start:])
        if runs_data:
            run.font.bold = runs_data[-1]['bold']
            run.font.size = runs_data[-1]['size']
            run.font.name = runs_data[-1]['name']
            run.font.italic = runs_data[-1]['italic']
            rPr = run._element.get_or_add_rPr()
            # 恢复颜色
            if runs_data[-1]['color']:
                color_elem = rPr.find(qn('w:color'))
                if color_elem is None:
                    color_elem = OxmlElement('w:color')
                    rPr.insert(0, color_elem)
                color_elem.set(qn('w:val'), runs_data[-1]['color'])
            # 恢复字间距
            if runs_data[-1]['spacing']:
                spacing_elem = rPr.find(qn('w:spacing'))
                if spacing_elem is None:
                    spacing_elem = OxmlElement('w:spacing')
                    rPr.append(spacing_elem)
                spacing_elem.set(qn('w:val'), runs_data[-1]['spacing'])
            rFonts = rPr.find(qn('w:rFonts'))
            if rFonts is None:
                rFonts = OxmlElement('w:rFonts')
                rPr.insert(0, rFonts)
            rFonts.set(qn('w:eastAsia'), '宋体')

    return quote_count


def fix_quotes_in_document(doc):
    """修复文档中所有段落的中文引号方向"""
    total_fixed = 0
    for para in doc.paragraphs:
        total_fixed += fix_quotes_in_paragraph(para)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    total_fixed += fix_quotes_in_paragraph(para)
    if total_fixed > 0:
        print(f"  引号修复: 已修复 {total_fixed // 2} 对引号")
    return total_fixed


# =============================================================================
# 案件信息行智能解析
# =============================================================================
def is_title_page_line(text, para_idx):
    """
    判断段落是否为首部标题页信息行（应由 process_title_page_info 处理，而非 case_info）。
    首部前15段内、以标题页关键词开头的段落，优先判定为标题页信息行。
    避免首部信息行（如"案号：""案由："）被误判为案例信息行。
    """
    if para_idx >= 15:
        return False
    return any(text.startswith(kw) for kw in TITLE_PAGE_KEYWORDS)


def match_case_info_prefix(text):
    """
    检测文本是否以案件信息关键词开头。
    返回匹配到的前缀字符串，若无匹配返回 None。
    """
    # 排除答辩状引导句，避免“答辩人就……一案，答辩如下：”被误判为案件信息行
    if '答辩如下' in text and len(text) > 40:
        return None
    for kw in CASE_INFO_KEYWORDS:
        if text.startswith(kw):
            return kw
    return None


def process_case_info_line(para, text, prefix):
    """
    处理单个案件信息行：四号字号(14pt)，"："前加粗，"："后不加粗，首行缩进2字符。
    """
    para.clear()
    reset_para_format(para, align=WD_ALIGN_PARAGRAPH.LEFT,
                      first_indent=Pt(28), left_indent=None)

    create_run_in_para(para, prefix, font_name='宋体', font_size=14, bold=True)
    rest = text[len(prefix):]
    if rest:
        create_run_in_para(para, rest, font_name='宋体', font_size=14, bold=False)
    return True


def process_case_info_block(paragraphs, start_idx):
    """
    处理连续的案件信息行区块。
    从 start_idx 开始，连续检测并处理案件信息行。
    返回处理的总段落数。
    """
    count = 0
    i = start_idx
    while i < len(paragraphs):
        text = paragraphs[i].text.strip()
        if not text:
            i += 1
            continue
        prefix = match_case_info_prefix(text)
        if prefix:
            process_case_info_line(paragraphs[i], text, prefix)
            count += 1
            i += 1
        else:
            break
    return count


# =============================================================================
# 段落拆分（处理 Pandoc 生成的 line break）
# =============================================================================
def split_merged_paragraph(para, doc):
    """将含 line break 的段落拆分为独立段落"""
    breaks = para._p.findall('.//' + qn('w:br'))
    if not breaks:
        return []

    lines = []
    current_runs = []
    for child in list(para._p):
        if child.tag == qn('w:r'):
            br_in_run = child.findall(qn('w:br'))
            if br_in_run:
                t_elem = child.find(qn('w:t'))
                if t_elem is not None and t_elem.text:
                    new_r = copy.deepcopy(child)
                    for br in new_r.findall(qn('w:br')):
                        br.getparent().remove(br)
                    current_runs.append(new_r)
                if current_runs:
                    lines.append(current_runs)
                    current_runs = []
            else:
                current_runs.append(copy.deepcopy(child))
    if current_runs:
        lines.append(current_runs)

    if len(lines) <= 1:
        return []

    for child in list(para._p):
        if child.tag == qn('w:r'):
            para._p.remove(child)
    for r in lines[0]:
        para._p.append(r)

    new_paras = []
    insert_after = para._p
    for line_runs in lines[1:]:
        new_p = OxmlElement('w:p')
        pPr = para._p.find(qn('w:pPr'))
        if pPr is not None:
            new_p.append(copy.deepcopy(pPr))
        for r in line_runs:
            new_p.append(r)
        insert_after.addnext(new_p)
        insert_after = new_p
        new_paras.append(new_p)

    return new_paras


def split_all_line_breaks(doc):
    """遍历文档，拆分所有含 line break 的段落"""
    body = doc.element.body
    all_p_elements = list(body.findall(qn('w:p')))
    for p_elem in all_p_elements:
        text_parts = [t.text for t in p_elem.findall('.//' + qn('w:t')) if t.text]
        text = ''.join(text_parts).strip()
        has_info = any(kw in text for kw in INFO_KEYWORDS)
        has_br = p_elem.findall('.//' + qn('w:br'))
        if has_info and has_br:
            for dp in doc.paragraphs:
                if dp._p is p_elem:
                    split_merged_paragraph(dp, doc)
                    break


def split_signature_if_merged(doc):
    """
    拆分被 Pandoc 合并的落款签名段落。
    支持以下三种常见落款格式：
      1. 律所名称 + 日期
      2. 律所名称 + 律师姓名
      3. 律所名称 + 律师姓名 + 日期
    当 Markdown 中使用 <br> 或连续无空行的加粗段落表示上述内容时，
    Pandoc 可能将其合并为一个段落（用空格或换行连接）。本函数将其
    拆分为多个右对齐段落，并控制段间距使行间紧凑、视觉上不空行。

    注意：仅处理文档后部（最后 lookback 段内）的段落，避免误拆首部
    标题页信息行（如"代理律师：XX律师事务所 XXX律师"）。
    """
    from docx.shared import Pt
    from docx.text.paragraph import Paragraph
    date_pattern = re.compile(r'(\d{4}年\d{1,2}月\d{1,2}日)')

    total_paras = len(doc.paragraphs)
    lookback = CONFIG.get('signature_detection', {}).get('lookback_paragraphs', 15)

    def ensure_blank_before(para):
        """确保签名前有一个空段落（与正文间隔一行）"""
        prev = para._element.getprevious()
        has_blank_before = False
        if prev is not None:
            prev_para = Paragraph(prev, para._parent)
            if prev_para.text.strip() == '':
                has_blank_before = True
        if not has_blank_before:
            blank_p = OxmlElement('w:p')
            para._element.addprevious(blank_p)

    def create_signature_paragraph(parent, after_element, text, align=WD_ALIGN_PARAGRAPH.RIGHT,
                                   font_name='宋体', font_size=Pt(14), bold=True,
                                   space_before=Pt(0), space_after=Pt(0),
                                   inherit_space_before=None):
        """在 after_element 之后创建一个签名段落"""
        new_p = OxmlElement('w:p')
        after_element.addnext(new_p)
        new_para = Paragraph(new_p, parent)
        new_para.alignment = align
        r = new_para.add_run(text)
        r.font.name = font_name
        r.font.size = font_size
        r.font.bold = bold
        new_para.paragraph_format.space_before = space_before
        new_para.paragraph_format.space_after = space_after
        new_para.paragraph_format.first_line_indent = None
        new_para.paragraph_format.left_indent = None
        if inherit_space_before is not None:
            new_para.paragraph_format.space_before = inherit_space_before
        return new_para

    for para_idx, para in enumerate(doc.paragraphs):
        # 仅处理后部段落，避免误拆首部标题页信息行
        if para_idx < total_paras - lookback:
            continue
        text = para.text.strip()
        if not text or '律师事务所' not in text:
            continue

        # 识别落款主体部分
        date_match = date_pattern.search(text)
        date_part = date_match.group(1) if date_match else None
        date_start = date_match.start() if date_match else len(text)

        # 主体部分：律所名称 + 可能的律师姓名
        body_text = text[:date_start].strip().rstrip('，,、 ')
        if not body_text:
            continue

        # 判断是否存在律师姓名
        # 常见模式："...律师事务所 谢凯、郭俊钦律师" 或 "...律师事务所 律师：谢凯"
        lawyer_match = None
        lawyer_keywords = ['律师']
        # 从右向左查找 "律师" 出现的位置，作为拆分点
        for kw in lawyer_keywords:
            idx = body_text.rfind(kw)
            if idx != -1:
                # 找到 "律师" 后的完整姓名片段，如 "谢凯、郭俊钦律师"
                # 向前查找直到遇到律师事务所相关文字或空格
                lawyer_end = idx + len(kw)
                # 向前找到律师姓名的起始位置
                search_start = body_text.find('律师事务所') + len('律师事务所')
                # 律师姓名部分在 search_start 之后到 lawyer_end 之间
                if search_start < lawyer_end:
                    lawyer_part = body_text[search_start:lawyer_end].strip('，,、 ')
                    firm_part = body_text[:search_start].strip('，,、 ')
                    if lawyer_part and firm_part:
                        lawyer_match = (firm_part, lawyer_part)
                break

        # 如果未识别出律师姓名，则整体作为律所部分
        if not lawyer_match:
            firm_part = body_text
            lawyer_part = None
        else:
            firm_part, lawyer_part = lawyer_match

        # 若没有日期也无律师姓名，则无需拆分
        if not date_part and not lawyer_part:
            continue

        ensure_blank_before(para)
        original_space_before = para.paragraph_format.space_before

        # 原段落改为仅保留律所名称
        para.clear()
        r1 = para.add_run(firm_part)
        r1.font.name = '宋体'
        r1.font.size = Pt(14)
        r1.font.bold = True
        para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        para.paragraph_format.first_line_indent = None
        para.paragraph_format.left_indent = None
        para.paragraph_format.space_after = Pt(0)
        if original_space_before is not None:
            para.paragraph_format.space_before = original_space_before

        insert_anchor = para._element

        # 新增律师姓名段落（如有）
        if lawyer_part:
            new_para = create_signature_paragraph(
                para._parent, insert_anchor, lawyer_part,
                space_before=Pt(0), space_after=Pt(0)
            )
            insert_anchor = new_para._element

        # 新增日期段落（如有）
        if date_part:
            create_signature_paragraph(
                para._parent, insert_anchor, date_part,
                space_before=Pt(0), space_after=Pt(0)
            )


def smart_split_merged_case_info(doc):
    """
    智能拆分被 Pandoc 合并的案件信息段落。
    Pandoc 会将 Markdown 中连续的无空行文本行合并为一个段落（用空格连接）。
    此函数检测包含多个案件信息关键词的段落，并将其拆分为独立段落。
    """
    paras_to_split = []
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        matches = []
        for kw in CASE_INFO_KEYWORDS:
            idx = text.find(kw)
            if idx != -1:
                matches.append((idx, kw))
        if len(matches) >= 2:
            seen = set()
            unique_matches = []
            for idx, kw in sorted(matches, key=lambda x: x[0]):
                # 跳过被更长关键词覆盖的匹配（如“委托诉讼代理人：”中的“诉讼代理人：”）
                if any(start <= idx < start + len(k) for start, k in unique_matches):
                    continue
                if idx not in seen:
                    seen.add(idx)
                    unique_matches.append((idx, kw))
            if len(unique_matches) >= 2:
                paras_to_split.append((para, unique_matches))

    for para, matches in paras_to_split:
        text = para.text.strip()
        segments = []
        for i, (idx, kw) in enumerate(matches):
            start = idx
            if i + 1 < len(matches):
                end = matches[i + 1][0]
            else:
                end = len(text)
            segment_text = text[start:end].strip()
            segments.append((kw, segment_text))

        first_kw, first_text = segments[0]
        para.clear()
        reset_para_format(para, align=WD_ALIGN_PARAGRAPH.LEFT,
                          first_indent=None, left_indent=None)
        create_run_in_para(para, first_kw, font_name='宋体', font_size=12, bold=True)
        rest = first_text[len(first_kw):]
        if rest:
            create_run_in_para(para, rest, font_name='宋体', font_size=12, bold=False)

        insert_after = para._p
        for kw, seg_text in segments[1:]:
            new_p = OxmlElement('w:p')
            pPr = para._p.find(qn('w:pPr'))
            if pPr is not None:
                new_p.append(copy.deepcopy(pPr))

            r1 = OxmlElement('w:r')
            rPr1 = OxmlElement('w:rPr')
            sz = OxmlElement('w:sz')
            sz.set(qn('w:val'), '24')
            szCs = OxmlElement('w:szCs')
            szCs.set(qn('w:val'), '24')
            rFonts = OxmlElement('w:rFonts')
            rFonts.set(qn('w:eastAsia'), '宋体')
            b = OxmlElement('w:b')
            rPr1.append(sz)
            rPr1.append(szCs)
            rPr1.append(rFonts)
            rPr1.append(b)
            r1.append(rPr1)
            t1 = OxmlElement('w:t')
            t1.text = kw
            r1.append(t1)
            new_p.append(r1)

            rest_text = seg_text[len(kw):]
            if rest_text:
                r2 = OxmlElement('w:r')
                rPr2 = OxmlElement('w:rPr')
                sz2 = OxmlElement('w:sz')
                sz2.set(qn('w:val'), '24')
                szCs2 = OxmlElement('w:szCs')
                szCs2.set(qn('w:val'), '24')
                rFonts2 = OxmlElement('w:rFonts')
                rFonts2.set(qn('w:eastAsia'), '宋体')
                rPr2.append(sz2)
                rPr2.append(szCs2)
                rPr2.append(rFonts2)
                r2.append(rPr2)
                t2 = OxmlElement('w:t')
                t2.text = rest_text
                r2.append(t2)
                new_p.append(r2)

            insert_after.addnext(new_p)
            insert_after = new_p

        divider_p = OxmlElement('w:p')
        d_pPr = OxmlElement('w:pPr')
        d_jc = OxmlElement('w:jc')
        d_jc.set(qn('w:val'), 'center')
        d_pPr.append(d_jc)
        d_spacing = OxmlElement('w:spacing')
        d_spacing.set(qn('w:line'), '360')
        d_spacing.set(qn('w:lineRule'), 'auto')
        d_pPr.append(d_spacing)
        divider_p.append(d_pPr)

        d_r = OxmlElement('w:r')
        d_rPr = OxmlElement('w:rPr')
        d_sz = OxmlElement('w:sz')
        d_sz.set(qn('w:val'), '24')
        d_szCs = OxmlElement('w:szCs')
        d_szCs.set(qn('w:val'), '24')
        d_rFonts = OxmlElement('w:rFonts')
        d_rFonts.set(qn('w:eastAsia'), '宋体')
        d_rPr.append(d_sz)
        d_rPr.append(d_szCs)
        d_rPr.append(d_rFonts)
        d_r.append(d_rPr)
        d_t = OxmlElement('w:t')
        d_t.text = '———————————————————————————————'
        d_t.set(qn('xml:space'), 'preserve')
        d_r.append(d_t)
        divider_p.append(d_r)

        insert_after.addnext(divider_p)

    if paras_to_split:
        print(f"  智能拆分: 已拆分 {len(paras_to_split)} 个合并的案件信息段落")


# =============================================================================
# 各类段落处理器
# =============================================================================
def process_title_page_info(para, text, para_idx):
    """处理标题页信息行（致：、案由：等），标签加粗、值不加粗、顶格、14pt"""
    if para_idx >= 15 or len(text) >= 60:
        return False
    for kw in TITLE_PAGE_KEYWORDS:
        if text.startswith(kw):
            para.clear()
            reset_para_format(para, align=WD_ALIGN_PARAGRAPH.LEFT,
                              first_indent=None, left_indent=None)
            create_run_in_para(para, kw, font_name='宋体', font_size=14, bold=True)
            rest = text[len(kw):]
            if rest:
                create_run_in_para(para, rest, font_name='宋体', font_size=14, bold=False)
            return True
    return False


def process_greetings(para, text):
    """处理致文抬头（尊敬的、审判长等）"""
    if any(text.startswith(g) for g in GREETINGS):
        reset_para_format(para, align=WD_ALIGN_PARAGRAPH.LEFT,
                          first_indent=None, left_indent=None)
        apply_font_to_runs(para, font_name='宋体', font_size=14, bold=True)
        return True
    return False


def process_recipient(para, text, para_idx):
    """处理致送主体（XX公司：）"""
    if para_idx >= 15 or not text.endswith('：'):
        return False
    if not ('公司' in text or '委员会' in text or '局' in text or '处' in text):
        return False
    if any(text.startswith(kw) for kw in EXCLUDE_RECIPIENT):
        return False
    if text.startswith('致：'):
        return False
    reset_para_format(para, align=WD_ALIGN_PARAGRAPH.LEFT,
                      first_indent=None, left_indent=None)
    apply_font_to_runs(para, font_name='宋体', font_size=14, bold=True)
    return True


def detect_heading_by_text(text):
    """通过文本特征检测标题级别，返回 (is_heading, level)"""
    hd = CONFIG.get('heading_detection', {})
    # 如果段落以句号结尾，视为条款正文而非标题
    if hd.get('exclude_if_endswith_period', True) and text.endswith('。'):
        return False, 0
    max_l2 = hd.get('max_length_level2', 35)
    max_l3 = hd.get('max_length_level3', 35)
    max_l4 = hd.get('max_length_level4', 50)
    if re.match(r'^[一二三四五六七八九十]+、', text) and len(text) < max_l2:
        return True, 2
    if re.match(r'^（[一二三四五六七八九十]+）', text) and len(text) < max_l3:
        return True, 3
    if re.match(r'^\d+\.', text) and len(text) < max_l4:
        return True, 4
    return False, 0


def detect_main_title(text, para_idx, found_heading1):
    """检测文档主标题"""
    if para_idx > 2 or len(text) > 20 or found_heading1:
        return False
    return any(kw in text for kw in MAIN_TITLE_KEYWORDS)


def process_heading(para, text, style_name, is_main_title, found_heading1_flag):
    """处理各级标题"""
    level = int(style_name.split()[-1]) if style_name.split()[-1].isdigit() else 1
    heading2_before = CONFIG.get('spacing', {}).get('heading2_before', 18)

    if level == 1 or is_main_title:
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para.paragraph_format.first_line_indent = None
        para.paragraph_format.left_indent = None
        apply_font_to_runs(para, font_name='黑体', font_size=16, bold=True,
                          color=RGBColor(0, 0, 0))
        para.paragraph_format.line_spacing = 1.5
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(0)
        new_p = OxmlElement('w:p')
        para._p.addnext(new_p)
        return True, True, None

    if level == 2 and found_heading1_flag:
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para.paragraph_format.first_line_indent = None
        para.paragraph_format.left_indent = None
        apply_font_to_runs(para, font_name='宋体', font_size=14, bold=True,
                          color=RGBColor(0, 0, 0))
        para.paragraph_format.line_spacing = 1.5
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(0)
        return True, False, para

    # 其他 Heading 层级（H2-H6，如法律文书的"第一条""（一）"等）
    para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    para.paragraph_format.first_line_indent = Pt(28)
    para.paragraph_format.left_indent = None
    apply_font_to_runs(para, font_name='宋体', font_size=14, bold=True,
                      color=RGBColor(0, 0, 0))
    para.paragraph_format.line_spacing = 1.5
    para.paragraph_format.space_before = Pt(heading2_before)
    para.paragraph_format.space_after = Pt(0)
    return True, False, None


def process_evidence_header(para, text, para_idx):
    """处理证据目录首部信息"""
    if para_idx >= 15 or len(text) >= 80:
        return False
    header_keywords = ['案件：', '提交人：', '提交日期：']
    if any(text.startswith(kw) for kw in header_keywords):
        reset_para_format(para, align=WD_ALIGN_PARAGRAPH.LEFT,
                          first_indent=None, left_indent=None)
        apply_font_to_runs(para, font_name='宋体', font_size=12)
        return True
    return False


def is_divider_line(text):
    """检测是否为分割线段落（全为横线/破折号/等号等分隔符）"""
    if not text:
        return False
    stripped = text.replace(' ', '').replace('\u3000', '')
    if len(stripped) < 3:
        return False
    divider_chars = set('—-=─━┅┉﹍﹌﹋﹏‒–—\u2500\u2501\u254c\u254d\u2574\u2575\u2576\u2577\u2578\u2579\u257a\u257b')
    return all(ch in divider_chars for ch in stripped)


def process_divider_line(para, text):
    """处理分割线：居中、无缩进、宋体小四"""
    if not is_divider_line(text):
        return False
    reset_para_format(para, align=WD_ALIGN_PARAGRAPH.CENTER,
                      first_indent=None, left_indent=None)
    para.paragraph_format.line_spacing = 1.5
    para.paragraph_format.space_before = Pt(0)
    para.paragraph_format.space_after = Pt(0)
    apply_font_to_runs(para, font_name='宋体', font_size=12)
    return True


def process_proof(para, text):
    """处理证明对象/证明目的"""
    if text.startswith('证明对象：') or text.startswith('证明目的：'):
        reset_para_format(para, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                          first_indent=Pt(28))
        apply_font_to_runs(para, font_name='宋体', font_size=14)
        for run in para.runs:
            if run.text.strip() in ('证明对象：', '证明目的：'):
                run.font.bold = True
        return True
    return False


def process_info_line(para, text, para_idx):
    """处理案件信息行（兜底，非 case_info 专用格式时）"""
    if para_idx >= 15 or len(text) >= 60:
        return False
    if any(text.startswith(kw) for kw in INFO_KEYWORDS):
        reset_para_format(para, align=WD_ALIGN_PARAGRAPH.LEFT,
                          first_indent=None, left_indent=None)
        apply_font_to_runs(para, font_name='宋体', font_size=14)
        return True
    return False


def process_cizhi_and_recipient(para, text, found_cizhi):
    """处理此致及致送单位"""
    if "此致" in text:
        reset_para_format(para, align=WD_ALIGN_PARAGRAPH.LEFT,
                          first_indent=Pt(28), left_indent=None)
        apply_font_to_runs(para, font_name='宋体', font_size=14)
        return True, True

    if found_cizhi:
        reset_para_format(para, align=WD_ALIGN_PARAGRAPH.LEFT,
                          first_indent=None, left_indent=None)
        apply_font_to_runs(para, font_name='宋体', font_size=14, bold=True)
        return True, False

    return False, found_cizhi


def has_numbering(para):
    """判断段落是否带有编号列表属性（numPr）"""
    pPr = para._p.find(qn('w:pPr'))
    if pPr is not None:
        return pPr.find(qn('w:numPr')) is not None
    return False


def is_signature_paragraph(para):
    """判断一个段落是否已被识别/格式化为落款签名段落。"""
    if para is None:
        return False
    text = para.text.strip()
    if not text:
        return False
    if para.alignment != WD_ALIGN_PARAGRAPH.RIGHT:
        return False
    if len(text) >= 50:
        return False
    # 排除结论性表述，避免“综上所述”等被误判为落款
    if text.startswith(('综上所述', '综上，', '综上：', '因此，', '故此，', '鉴此，')):
        return False
    has_strong = any(kw in text for kw in STRONG_SIG_KEYWORDS)
    has_date_pattern = bool(re.search(r'\d{4}年\s*\d{1,2}月(?:\s*(?:\d{1,2}日|　日))?', text))
    has_lawyer_name = '律师' in text and not text.startswith(('代理律师', '承办律师', '委托代理人'))
    return has_strong or has_date_pattern or has_lawyer_name


def process_signature(para, text, para_idx, total_paras, signature_space_added):
    """处理落款签名"""
    from docx.text.paragraph import Paragraph
    sig_cfg = CONFIG.get('signature_detection', {})
    lookback = sig_cfg.get('lookback_paragraphs', 10)
    max_len = sig_cfg.get('max_text_length', 50)
    exclude_clause = sig_cfg.get('exclude_clause_markers', True)
    preserve_bold = sig_cfg.get('preserve_bold', True)

    if para_idx < total_paras - lookback:
        return False, signature_space_added
    if len(text) >= max_len:
        return False, signature_space_added
    # 排除结论性表述，避免“综上所述”等被误判为落款
    if text.startswith(('综上所述', '综上，', '综上：', '因此，', '故此，', '鉴此，')):
        return False, signature_space_added
    # 排除以中文序号或阿拉伯数字开头的条款正文及编号列表段落，避免被误判为落款
    if exclude_clause and re.match(r'^（[一二三四五六七八九十]+）|^[一二三四五六七八九十]+、|^\d+\.', text):
        return False, signature_space_added
    if has_numbering(para):
        return False, signature_space_added
    has_strong = any(kw in text for kw in STRONG_SIG_KEYWORDS)
    has_date_pattern = bool(re.search(r'\d{4}年\s*\d{1,2}月(?:\s*(?:\d{1,2}日|　日))?', text))
    # 签名排除上下文检查：即使匹配强关键词，若同时出现费用/发票等正文语境词，不作为签名处理
    if has_strong and any(kw in text for kw in SIGNATURE_EXCLUDE_CONTEXT):
        return False, signature_space_added
    has_weak_only = not has_strong and not has_date_pattern and any(kw in text for kw in WEAK_SIG_KEYWORDS)
    if has_weak_only:
        return False, signature_space_added
    if not (has_strong or has_date_pattern):
        return False, signature_space_added

    # 若已由 split_signature_if_merged 拆分为独立日期行，仅设置右对齐和格式，不添加空行
    # 兼容待填日期格式："2026年7月　日" / "2026年7月  日" / "2026年7月"
    if re.match(r'^\d{4}年\s*\d{1,2}月(?:\s*(?:\d{1,2}日|　日))?$', text):
        para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        para.paragraph_format.first_line_indent = None
        para.paragraph_format.left_indent = None
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(0)
        apply_font_to_runs(para, font_name='宋体', font_size=14, bold=None if preserve_bold else False)
        return True, signature_space_added

    # 检查前面是否已有空段落，避免与 split_signature_if_merged 重复添加
    prev = para._p.getprevious()
    has_blank_before = False
    prev_is_signature = False
    if prev is not None:
        prev_para = Paragraph(prev, para._parent)
        if prev_para.text.strip() == '':
            has_blank_before = True
        else:
            prev_is_signature = is_signature_paragraph(prev_para)

    # 若前一段已是签名段落（如律所名称后的律师姓名行），视为连续签名，
    # 不额外添加空行，并将段前间距设为 0，保证行间紧凑。
    if prev_is_signature:
        para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        para.paragraph_format.first_line_indent = None
        para.paragraph_format.left_indent = None
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(0)
        apply_font_to_runs(para, font_name='宋体', font_size=14, bold=None if preserve_bold else False)
        return True, signature_space_added

    if not signature_space_added and not has_blank_before:
        new_p = OxmlElement('w:p')
        para._p.addprevious(new_p)
        signature_space_added = True

    para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    para.paragraph_format.first_line_indent = None
    para.paragraph_format.left_indent = None
    sig_spacing = CONFIG.get('spacing', {}).get('signature_before', 18)
    para.paragraph_format.space_before = Pt(sig_spacing)
    para.paragraph_format.space_after = Pt(0)

    for kw in ['质证人：', '委托代理人：']:
        if text.startswith(kw):
            para.clear()
            create_run_in_para(para, kw, font_name='宋体', font_size=14, bold=True)
            rest = text[len(kw):]
            if rest:
                create_run_in_para(para, rest, font_name='宋体', font_size=14, bold=False)
            return True, signature_space_added

    apply_font_to_runs(para, font_name='宋体', font_size=14, bold=None if preserve_bold else False)
    return True, signature_space_added


def process_body_text(para, style_name):
    """
    处理默认正文。
    标题保护机制：不对Heading和List样式执行正文处理。
    """
    align_cfg = CONFIG.get('alignment', {})
    spacing_cfg = CONFIG.get('spacing', {})
    line_spacing = spacing_cfg.get('body_line_spacing', 1.5)
    first_indent = spacing_cfg.get('body_first_line_indent_pt', 28)
    jianyu_before = spacing_cfg.get('jianyu_before', 18)

    # 保护 Heading 样式
    if style_name.startswith('Heading'):
        debug_log(f"  保护Heading样式: '{style_name}'")
        return

    # 保护 List 样式（编号列表），同时兼容使用 Normal 样式但带 numPr 的列表段落
    if style_name.startswith('List') or has_numbering(para):
        debug_log(f"  保护List样式/编号段落: '{style_name}'")
        # 编号段落左对齐，避免两端对齐造成的字间距不均
        para.alignment = WD_ALIGN_PARAGRAPH.LEFT
        para.paragraph_format.line_spacing = line_spacing
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(0)
        apply_font_to_runs(para, font_name='宋体', font_size=14)
        # 清除段落级别的缩进，避免与numbering.xml叠加导致段首空白过多
        clear_list_paragraph_indent(para)
        return

    # 正常正文处理
    text = para.text.strip()
    # 对以中文序号（（一）、一、）开头的条款段落采用左对齐，避免两端对齐造成的字间距不均
    is_chinese_clause = bool(re.match(r'^（[一二三四五六七八九十]+）|^[一二三四五六七八九十]+、', text))
    if is_chinese_clause and align_cfg.get('chinese_clause_left', True):
        para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    elif align_cfg.get('body_justify', True):
        para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    else:
        para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    para.paragraph_format.line_spacing = line_spacing
    # "鉴于"标题前增加段前间距
    if text == '鉴于' or text.startswith('鉴于：'):
        para.paragraph_format.space_before = Pt(jianyu_before)
    else:
        para.paragraph_format.space_before = Pt(0)
    para.paragraph_format.space_after = Pt(0)
    # "条文原文："和"适用争点："开头的段落首行缩进2字符
    if text.startswith('条文原文：') or text.startswith('适用争点：'):
        para.paragraph_format.first_line_indent = Pt(first_indent)
    else:
        para.paragraph_format.first_line_indent = Pt(first_indent)
    apply_font_to_runs(para, font_name='宋体', font_size=14)


# =============================================================================
# 起诉状专用后处理
# =============================================================================
def format_as_complaint(doc):
    """
    针对当事人名义民事起诉状的专用排版。
    在主处理链之后执行，覆盖通用规则中不符合起诉状习惯的部分。
    采用状态机区分：当事人信息 → 案由 → 诉讼请求 → 事实与理由 → 此致/法院 → 落款。
    """
    # 先拆分被 Pandoc 合并的"此致"段落，确保此致和法院名称独立成段
    split_cizhi_if_merged(doc)

    paras_to_remove = []
    state = 'header'  # header | requests | facts | cizhi | signature
    normal_style = doc.styles['Normal']

    def remove_next_empty_if_any(idx):
        if idx + 1 < len(doc.paragraphs) and doc.paragraphs[idx + 1].text.strip() == '':
            paras_to_remove.append(doc.paragraphs[idx + 1])

    def reset_para_style(para):
        """清除 Heading/List 等样式带来的段前距，改用直接格式。"""
        para.style = normal_style
        # 清除样式继承的段前段后（直接设为 0，后续再按需覆盖）
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(0)

    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if not text:
            continue

        # 删除“当事人信息”标题
        if text in ('当事人信息', '## 当事人信息'):
            paras_to_remove.append(para)
            continue

        # 原告/被告段落：缩进两个中文字符，标签加粗
        if re.match(r'^(原告|被告|上诉人|被上诉人|申请人|被申请人)(\s*[:：])', text):
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            # 清空原runs，重新构造标签加粗、内容不加粗
            para.clear()
            parts = re.split(r'([：:])', text, 1)
            if len(parts) >= 2:
                create_run_in_para(para, parts[0] + '：', font_name='宋体', font_size=14, bold=True)
                if len(parts) > 2 and parts[2]:
                    create_run_in_para(para, parts[2], font_name='宋体', font_size=14, bold=False)
            else:
                apply_font_to_runs(para, font_name='宋体', font_size=14, bold=False)
            continue

        # 案由：缩进两个中文字符，标签加粗
        if text.startswith('案由：'):
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            # 清空原runs，重新构造标签加粗、内容不加粗
            para.clear()
            create_run_in_para(para, '案由：', font_name='宋体', font_size=14, bold=True)
            rest = text[len('案由：'):]
            if rest:
                create_run_in_para(para, rest, font_name='宋体', font_size=14, bold=False)
            state = 'header'
            continue

        # 诉讼请求标题
        if text == '诉讼请求':
            state = 'requests'
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            para.paragraph_format.space_before = Pt(14)
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=True)
            remove_next_empty_if_any(i)
            continue

        # 事实与理由标题
        if text == '事实与理由':
            state = 'facts'
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            para.paragraph_format.space_before = Pt(14)
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=True)
            remove_next_empty_if_any(i)
            continue

        # 此致
        if text == '此致':
            state = 'cizhi'
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            apply_font_to_runs(para, font_name='宋体', font_size=14)
            continue

        # 诉讼请求项：一、二、……，缩进两字、不加粗、无空行
        if state == 'requests' and re.match(r'^[一二三四五六七八九十]+、', text):
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=False)
            continue

        # 诉讼请求项下的数字子项（如“1.”“2.”）：清除列表缩进，统一首行缩进两字
        if state == 'requests' and re.match(r'^\d+[.、]\s*', text):
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            clear_list_paragraph_indent(para)
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=False)
            continue

        # 事实与理由下的小标题：一、…… 或 （一）……
        if state == 'facts' and re.match(r'^[一二三四五六七八九十]+、|^（[一二三四五六七八九十]+）', text) and len(text) < 60:
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            para.paragraph_format.space_before = Pt(12)
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=True)
            remove_next_empty_if_any(i)
            continue

        # 法院名称：紧跟“此致”之后、较短、以法院/仲裁委员会结尾（兼容上海金融法院等专门法院）
        if state == 'cizhi' and (text.endswith('法院') or text.endswith('仲裁委员会')) and len(text) < 30:
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = None
            para.paragraph_format.left_indent = None
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=True)
            state = 'signature'
            continue

        # 起诉人/具状人/上诉人/申请人/答辩人/法定代表人 落款：右对齐（仅在落款区生效）
        if state in ('cizhi', 'signature') and re.match(r'^(起诉人|具状人|上诉人|申请人|被上诉人|被申请人|原告|被告|答辩人|法定代表人)\s*[:：]', text):
            state = 'signature'
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            para.paragraph_format.first_line_indent = None
            para.paragraph_format.left_indent = None
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=False)
            # 若起诉人与日期之间有空段落，删除之，确保落款紧凑
            if i + 1 < len(doc.paragraphs) and doc.paragraphs[i + 1].text.strip() == '':
                # 再往后看一段，确认是日期再行删除，避免误删正文空行
                if i + 2 < len(doc.paragraphs):
                    n2_text = doc.paragraphs[i + 2].text.strip()
                    if re.match(r'^日期\s*[:：]', n2_text) or re.match(r'^\d{4}年\s*\d{0,2}\s*月\s*\d{0,2}\s*日', n2_text):
                        paras_to_remove.append(doc.paragraphs[i + 1])
            continue

        # 日期：右对齐（仅在落款区生效，避免正文以日期开头被误判）
        if state == 'signature' and (re.match(r'^日期\s*[:：]', text) or re.match(r'^\d{4}年\s*\d{0,2}\s*月\s*\d{0,2}\s*日', text)):
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            para.paragraph_format.first_line_indent = None
            para.paragraph_format.left_indent = None
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=False)
            continue

        # 事实与理由正文兜底：统一为两端对齐、首行缩进两字、不加粗
        # 这能修正主循环中因签名关键词误判导致的右对齐/加粗问题
        if state == 'facts':
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=False)
            continue

    # 删除标记的段落（去重）
    seen = set()
    for para in paras_to_remove:
        if id(para._element) not in seen:
            seen.add(id(para._element))
            p = para._element
            parent = p.getparent()
            if parent is not None:
                parent.remove(p)


# =============================================================================
# 答辩状专用后处理
# =============================================================================
def preprocess_defense_markdown(md_path):
    """
    答辩状 Markdown 预处理：
    1. 删除行首手动全角空格（避免与 Word 首行缩进叠加）；
    2. 去除 `##` 标题中的手动 `**` 加粗标记（由 Word 后处理自动加粗）。
    """
    with open(md_path, 'r', encoding='utf-8') as f:
        lines = f.readlines()
    new_lines = []
    for line in lines:
        # 删除行首全角空格
        line = line.lstrip('　')
        # 去除标题中的手动加粗标记，例如：## **一、...** -> ## 一、...
        if line.lstrip().startswith('## '):
            line = re.sub(r'^(\s*##\s*)\*\*\s*(.+?)\s*\*\*\s*$', r'\1\2', line)
            line = re.sub(r'^(\s*##\s*)\*\*\s*(.+?)\s*\*\*\s*$', r'\1\2', line)
        new_lines.append(line)
    tmp_path = md_path + '.defense_pre.md'
    with open(tmp_path, 'w', encoding='utf-8') as f:
        f.writelines(new_lines)
    return tmp_path


def split_cizhi_if_merged(doc):
    """
    兼容 Markdown 中“此致”与法院名称之间未空行或用 <br> 连接的情况：
    若段落以“此致”开头且同时包含法院/仲裁委员会名称，则拆分为两个独立段落。
    """
    # 从后往前遍历，避免插入新段落后索引错位
    for i in range(len(doc.paragraphs) - 1, -1, -1):
        para = doc.paragraphs[i]
        text = para.text.strip()
        if not text or not text.startswith('此致'):
            continue
        if '法院' not in text and '仲裁委员会' not in text:
            continue
        # 尝试按换行或 <br> 拆分
        parts = re.split(r'\n|\r|(?:<br\s*/?>)', para.text)
        if len(parts) < 2:
            # 无换行，但内容形如“此致上海金融法院”：按“此致”后第一个非空内容拆分
            rest = text[2:].lstrip()
            if not rest:
                continue
            parts = ['此致', rest]
        # 保留原段为“此致”
        para.clear()
        para.add_run(parts[0].strip())
        # 在原段之后插入法院段落
        new_p = doc.add_paragraph()
        new_p.add_run(parts[1].strip())
        para._p.addnext(new_p._p)


def format_as_defense(doc):
    """
    针对当事人名义民事答辩状的专用排版。
    在主处理链之后执行，状态机：首部 → 正文 → 结论 → 此致 → 落款。
    """
    # 先处理被合并的“此致”段落，避免 Pandoc 未空行导致法院名称无法顶格
    split_cizhi_if_merged(doc)

    paras_to_remove = []
    state = 'header'  # header | body | conclusion | cizhi | signature
    normal_style = doc.styles['Normal']

    # 格式审计统计
    audit = {
        'header_lines': 0,
        'defense_headings': 0,
        'cizhi': 0,
        'court': 0,
        'signature': 0,
    }

    def reset_para_style(para):
        """清除 Heading/List 等样式带来的段前距，改用直接格式。"""
        para.style = normal_style
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(0)

    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if not text:
            continue

        # 删除“当事人信息”标题（如存在）
        if text in ('当事人信息', '## 当事人信息'):
            paras_to_remove.append(para)
            continue

        # 主标题保护：遇到标题关键词时不改变 state，避免后续首部信息被误判为正文
        if i <= 2 and any(kw in text for kw in MAIN_TITLE_KEYWORDS) and len(text) <= 20:
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            para.paragraph_format.first_line_indent = None
            para.paragraph_format.left_indent = None
            para.paragraph_format.line_spacing = 1.5
            apply_font_to_runs(para, font_name='黑体', font_size=16, bold=True)
            continue

        # 首部信息：答辩人、法定代表人、委托诉讼代理人（仅在文档首部 state==header 时生效，避免落款被覆盖）
        if state == 'header' and re.match(r'^(答辩人|法定代表人|委托诉讼代理人|诉讼代理人)\s*[:：]', text):
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            para.paragraph_format.line_spacing = 1.5
            # 标签加粗，值不加粗
            para.clear()
            m = re.match(r'^(答辩人|法定代表人|委托诉讼代理人|诉讼代理人)\s*[:：]', text)
            prefix = m.group(0)
            rest = text[len(prefix):]
            create_run_in_para(para, prefix, font_name='宋体', font_size=14, bold=True)
            if rest:
                create_run_in_para(para, rest, font_name='宋体', font_size=14, bold=False)
            audit['header_lines'] += 1
            continue

        # 引导句：答辩人就……一案，答辩如下：
        if '答辩如下' in text and text.endswith('：'):
            state = 'body'
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            para.paragraph_format.line_spacing = 1.5
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=False)
            continue

        # 抗辩标题：一、二、……（正文部分）
        if state == 'body' and re.match(r'^[一二三四五六七八九十]+、', text) and len(text) < 150:
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            para.paragraph_format.space_before = Pt(12)
            para.paragraph_format.line_spacing = 1.5
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=True)
            audit['defense_headings'] += 1
            continue

        # 结论段：综上所述
        if text.startswith(('综上所述', '综上，', '综上：')):
            state = 'conclusion'
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            para.paragraph_format.line_spacing = 1.5
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=False)
            # 删除其上方紧邻的空段落
            prev = para._p.getprevious()
            if prev is not None:
                from docx.text.paragraph import Paragraph
                prev_para = Paragraph(prev, para._parent)
                if prev_para.text.strip() == '':
                    paras_to_remove.append(prev_para)
            continue

        # 此致
        if text == '此致':
            state = 'cizhi'
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            para.paragraph_format.line_spacing = 1.5
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=False)
            audit['cizhi'] += 1
            continue

        # 受诉法院名称（紧跟此致，兼容上海金融法院等专门法院）
        if state == 'cizhi' and (text.endswith('法院') or text.endswith('仲裁委员会')) and len(text) < 30:
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = None
            para.paragraph_format.left_indent = None
            para.paragraph_format.line_spacing = 1.5
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=True)
            state = 'signature'
            audit['court'] += 1
            continue

        # 落款：答辩人、法定代表人、日期
        if state in ('cizhi', 'signature') and re.match(r'^(答辩人|法定代表人|被告)\s*[:：]', text):
            state = 'signature'
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            para.paragraph_format.first_line_indent = None
            para.paragraph_format.left_indent = None
            para.paragraph_format.line_spacing = 1.5
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=False)
            audit['signature'] += 1
            continue

        if state == 'signature' and re.match(r'^日期\s*[:：]', text):
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            para.paragraph_format.first_line_indent = None
            para.paragraph_format.left_indent = None
            para.paragraph_format.space_before = Pt(18)
            para.paragraph_format.line_spacing = 1.5
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=False)
            audit['signature'] += 1
            continue

        # 首部信息（代理词/代理意见等）：案号、案由、上诉人/被上诉人/委托诉讼代理人等
        if state == 'header':
            prefix = match_case_info_prefix(text)
            if prefix and not re.match(r'^(答辩人|法定代表人|委托诉讼代理人|诉讼代理人)\s*[:：]', text):
                reset_para_style(para)
                para.alignment = WD_ALIGN_PARAGRAPH.LEFT
                para.paragraph_format.first_line_indent = Pt(28)
                para.paragraph_format.left_indent = None
                para.paragraph_format.line_spacing = 1.5
                para.clear()
                rest = text[len(prefix):]
                create_run_in_para(para, prefix, font_name='宋体', font_size=14, bold=True)
                if rest:
                    create_run_in_para(para, rest, font_name='宋体', font_size=14, bold=False)
                audit['header_lines'] += 1
                continue

        # 致文抬头：尊敬的审判长、审判员
        if state == 'header' and any(text.startswith(g) for g in GREETINGS):
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = None
            para.paragraph_format.left_indent = None
            para.paragraph_format.line_spacing = 1.5
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=True)
            audit['header_lines'] += 1
            continue

        # 正文兜底：两端对齐、首行缩进两字、不加粗
        if state in ('header', 'body'):
            state = 'body'
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            para.paragraph_format.line_spacing = 1.5
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=False)
            continue

    # 删除标记的段落（去重）
    seen = set()
    for para in paras_to_remove:
        if id(para._element) not in seen:
            seen.add(id(para._element))
            p = para._element
            parent = p.getparent()
            if parent is not None:
                parent.remove(p)

    # 答辩状格式审计报告
    print("\n答辩状格式审计报告:")
    print(f"  首部信息行: {audit['header_lines']}")
    print(f"  抗辩标题: {audit['defense_headings']}")
    print(f"  '此致' 段落: {audit['cizhi']}")
    print(f"  受诉法院名称: {audit['court']}")
    print(f"  落款签名: {audit['signature']}")


# =============================================================================
# 证据目录专用排版
# =============================================================================
def format_as_evidence(doc):
    """
    针对当事人名义证据目录的专用排版。
    状态机：标题页 → 分组标题 → 证据名称 → 证据说明/证明 → 补充说明。
    兼容 Pandoc 转换后的段落文本（已不含 Markdown 标记）。
    """
    paras_to_remove = []
    state = 'title_page'  # title_page | group | evidence_name | evidence_body | supplement
    normal_style = doc.styles['Normal']

    audit = {
        'title_page_lines': 0,
        'group_headings': 0,
        'evidence_names': 0,
        'evidence_descriptions': 0,
        'evidence_proofs': 0,
    }

    def reset_para_style(para):
        para.style = normal_style
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(0)

    def set_label_value(para, label, value, label_bold=True, value_bold=False):
        """将段落重新格式化为 标签（加粗）+ 值（不加粗）"""
        para.clear()
        create_run_in_para(para, label, font_name='宋体', font_size=14, bold=label_bold)
        if value:
            create_run_in_para(para, value, font_name='宋体', font_size=14, bold=value_bold)

    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if not text:
            continue

        # 主标题：证据目录
        if i <= 2 and '证据目录' in text:
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            para.paragraph_format.first_line_indent = None
            para.paragraph_format.left_indent = None
            para.paragraph_format.line_spacing = 1.5
            apply_font_to_runs(para, font_name='黑体', font_size=16, bold=True)
            state = 'title_page'
            continue

        # 标题页信息行：案件、提交人、提交日期、出具日期
        if re.match(r'^(案件|提交人|提交日期|出具日期)\s*[:：]', text):
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            para.paragraph_format.line_spacing = 1.5
            m = re.match(r'^(案件|提交人|提交日期|出具日期)\s*[:：]', text)
            prefix = m.group(0)
            rest = text[len(prefix):]
            set_label_value(para, prefix, rest, label_bold=True, value_bold=False)
            audit['title_page_lines'] += 1
            continue

        # 分组标题：一、二、……
        if re.match(r'^[一二三四五六七八九十]+、', text):
            state = 'group'
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            para.paragraph_format.space_before = Pt(12)
            para.paragraph_format.space_after = Pt(6)
            para.paragraph_format.line_spacing = 1.5
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=True)
            audit['group_headings'] += 1
            continue

        # 证据名称：证据 N. ...（整行加粗）
        if re.match(r'^证据\s*[0-9]+\.\s*', text):
            state = 'evidence_name'
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            para.paragraph_format.space_before = Pt(8)
            para.paragraph_format.space_after = Pt(0)
            para.paragraph_format.line_spacing = 1.5
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=True)
            audit['evidence_names'] += 1
            continue

        # 页码留空：页码：第  页至第  页
        if state == 'evidence_name' and re.match(r'^页码\s*[:：]', text):
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            para.paragraph_format.line_spacing = 1.5
            apply_font_to_runs(para, font_name='宋体', font_size=14, bold=False)
            continue

        # 证据说明 / 证明：标签加粗，值不加粗
        if re.match(r'^(证据说明|证明)\s*[:：]', text):
            state = 'evidence_body'
            reset_para_style(para)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.first_line_indent = Pt(28)
            para.paragraph_format.left_indent = None
            para.paragraph_format.line_spacing = 1.5
            m = re.match(r'^(证据说明|证明)\s*[:：]', text)
            prefix = m.group(0)
            rest = text[len(prefix):]
            set_label_value(para, prefix, rest, label_bold=True, value_bold=False)
            if prefix.startswith('证据说明'):
                audit['evidence_descriptions'] += 1
            else:
                audit['evidence_proofs'] += 1
            continue

        # 补充说明（最后的说明段落）—— 证据目录为对外提交文件，禁止尾部出现"说明/备注/附注"
        # 一旦检测到"说明"标题或连续编号列表，即从该段起删除至文档末尾
        if text.startswith('说明') or re.match(r'^[0-9]+[\.、]', text):
            if state != 'supplement':
                state = 'supplement'
            paras_to_remove.append(para)
            continue

        # 默认正文：首行缩进两字
        reset_para_style(para)
        para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        para.paragraph_format.first_line_indent = Pt(28)
        para.paragraph_format.left_indent = None
        para.paragraph_format.line_spacing = 1.5
        apply_font_to_runs(para, font_name='宋体', font_size=14, bold=False)

    # 删除标记的段落
    seen = set()
    for para in paras_to_remove:
        if id(para._element) not in seen:
            seen.add(id(para._element))
            p = para._element
            parent = p.getparent()
            if parent is not None:
                parent.remove(p)

    # 证据目录格式审计报告
    print("\n证据目录格式审计报告:")
    print(f"  标题页信息行: {audit['title_page_lines']}")
    print(f"  分组标题: {audit['group_headings']}")
    print(f"  证据名称: {audit['evidence_names']}")
    print(f"  证据说明: {audit['evidence_descriptions']}")
    print(f"  证明: {audit['evidence_proofs']}")


# =============================================================================
# 主转换函数
# =============================================================================
def convert_md_to_docx(md_path, output_path, reference_doc=None, use_default_reference=False,
                       force_black=False, no_italic=False, no_reference_doc=False):
    if not os.path.exists(md_path):
        print(f"错误: 找不到输入文件 {md_path}")
        return False

    # 读取默认模板配置
    if no_reference_doc:
        reference_doc = None
        print("已禁用 reference-doc 模板")
    elif use_default_reference and not reference_doc:
        # 首先尝试从脚本所在目录的config.json读取
        script_dir = os.path.dirname(os.path.abspath(__file__))
        config_path = os.path.join(script_dir, 'config.json')
        
        if os.path.exists(config_path):
            import json
            try:
                with open(config_path, 'r', encoding='utf-8') as f:
                    config = json.load(f)
                default_ref = config.get('default_reference_doc')
                if default_ref and os.path.exists(default_ref):
                    reference_doc = default_ref
                    print(f"使用默认模板: {reference_doc}")
            except Exception as e:
                print(f"读取默认模板配置失败: {e}")
        
        # 如果config.json未配置或文件不存在，尝试脚本目录下的默认模板
        if not reference_doc:
            default_candidates = [
                os.path.join(script_dir, '律所文件模板.docx'),
                os.path.join(script_dir, 'default_reference.docx'),
            ]
            for cand in default_candidates:
                if os.path.exists(cand):
                    reference_doc = cand
                    print(f"使用默认模板: {reference_doc}")
                    break

        # 如果脚本目录下仍未找到，尝试 skill 安装目录
        if not reference_doc:
            skill_dir = os.path.expanduser('~/.workbuddy/skills/markdown-to-word')
            skill_candidates = [
                os.path.join(skill_dir, '律所文件模板.docx'),
                os.path.join(skill_dir, 'default_reference.docx'),
            ]
            for cand in skill_candidates:
                if os.path.exists(cand):
                    reference_doc = cand
                    print(f"使用 skill 目录模板: {reference_doc}")
                    break

    temp_docx = output_path + ".tmp.docx"

    # 答辩状预处理：清理手动全角空格和标题手动加粗，避免与 Word 自动排版冲突
    source_md = md_path
    if CONFIG.get('doc_type') == 'defense':
        source_md = preprocess_defense_markdown(md_path)
        print("步骤 0: 已执行答辩状 Markdown 预处理")

    print("步骤 1: 使用 Pandoc 进行基础解析...")
    cmd = ['pandoc', '-f', 'markdown', '-t', 'docx', '-o', temp_docx, source_md]
    if reference_doc and os.path.exists(reference_doc):
        cmd.extend(['--reference-doc', reference_doc])

    try:
        result = subprocess.run(cmd, capture_output=True, text=True)
        if result.returncode != 0:
            print(f"Pandoc 转换失败: {result.stderr}")
            if os.path.exists(temp_docx):
                os.remove(temp_docx)
            return False
    except FileNotFoundError:
        print("错误: 未找到 Pandoc。请确认已安装: /Users/xiekai/bin/pandoc")
        return False
    finally:
        # 删除答辩状预处理临时文件
        if source_md != md_path and os.path.exists(source_md):
            try:
                os.remove(source_md)
            except Exception:
                pass

    print("步骤 2: 使用 python-docx 进行精细化排版...")
    try:
        doc = Document(temp_docx)

        # 页面设置（安全模式，保留header/footer）
        safe_set_section_margins(doc)

        # 先拆分被 Pandoc 合并的落款签名，避免 split_all_line_breaks 将 <br>
        # 拆成独立段落后产生多余空行；签名拆分后剩余的 <br> 再由
        # split_all_line_breaks 统一处理。
        split_signature_if_merged(doc)

        # 拆分含 line break 的段落
        split_all_line_breaks(doc)

        # 智能拆分被 Pandoc 合并的案件信息段落
        smart_split_merged_case_info(doc)

        # 段落级处理
        paragraphs = doc.paragraphs
        total_paras = len(paragraphs)
        paras_to_remove = []
        found_cizhi = False
        found_heading1 = False
        subtitle_para = None
        signature_space_added = False
        in_comprehensive_section = False
        heading2_before = CONFIG.get('spacing', {}).get('heading2_before', 18)

        # doc_type 感知：当指定了 complaint/defense/evidence 时，
        # 主循环跳过与 doc_type 专用处理器重复的处理器，避免双重处理
        doc_type = CONFIG.get('doc_type', 'auto')
        skip_processors_for_doc_type = doc_type in ('complaint', 'defense', 'evidence')

        # 调试统计
        stats = {
            'case_info': 0, 'title_page': 0, 'greetings': 0, 'recipient': 0,
            'text_heading': 0, 'heading_style': 0, 'evidence_header': 0,
            'proof': 0, 'info_line': 0, 'cizhi': 0, 'signature': 0,
            'divider': 0, 'body': 0, 'removed': 0
        }

        i = 0
        while i < total_paras:
            # 动态更新段落列表（后处理中可能添加新段落，如拆分签名、拆分换行等）
            current_total = len(doc.paragraphs)
            if current_total != total_paras:
                total_paras = current_total
                paragraphs = doc.paragraphs
            para = paragraphs[i]
            style_name = para.style.name if para.style else ''
            text = para.text.strip()

            debug_log(f"处理段落 {i}: style='{style_name}', text='{text[:40]}...'")

            # 移除分割线样式
            if style_name == 'Horizontal Line':
                paras_to_remove.append(para)
                i += 1
                continue
            if text in ('---', '***', '___', '* * *', '- - -'):
                paras_to_remove.append(para)
                i += 1
                continue
            remove_borders(para)

            if not text:
                i += 1
                continue

            # === 优先级 1：案件信息行智能解析 ===
            # doc_type 模式下跳过（由 format_as_* 处理）
            if not skip_processors_for_doc_type:
                prefix = match_case_info_prefix(text)
                if prefix:
                    # 排除：避免将主标题误判为案件信息行
                    # 例如"案件法律分析报告"以"案件"开头，应作为主标题处理
                    if i <= 2 and len(text) <= 20 and any(kw in text for kw in MAIN_TITLE_KEYWORDS):
                        pass  # 可能为主标题，跳过案件信息行处理，交由后续优先级处理
                    elif i >= total_paras - 5 and prefix in ('质证人：',):
                        pass
                    # 排除：首部标题页信息行交由 process_title_page_info 处理（顶格）
                    elif is_title_page_line(text, i):
                        pass
                    else:
                        process_case_info_line(para, text, prefix)
                        stats['case_info'] += 1
                        i += 1
                        continue

            # === 优先级 2：标题页信息行 ===
            # doc_type 模式下跳过（由 format_as_* 处理）
            if not skip_processors_for_doc_type:
                if process_title_page_info(para, text, i):
                    stats['title_page'] += 1
                    i += 1
                    continue

            # === 优先级 3：致文抬头 ===
            # doc_type 模式下跳过（由 format_as_* 处理）
            if not skip_processors_for_doc_type:
                if process_greetings(para, text):
                    stats['greetings'] += 1
                    i += 1
                    continue

            # === 优先级 4：致送主体 ===
            # doc_type 模式下跳过（由 format_as_* 处理）
            if not skip_processors_for_doc_type:
                if process_recipient(para, text, i):
                    stats['recipient'] += 1
                    i += 1
                    continue

            # === 优先级 5：主标题兜底 & 文本特征标题 ===
            is_main_title = detect_main_title(text, i, found_heading1)
            is_heading_by_text, heading_level = detect_heading_by_text(text)

            if is_heading_by_text and not style_name.startswith('Heading') and not is_main_title and not in_comprehensive_section:
                # 标题左对齐、首行缩进2字符
                reset_para_format(para, align=WD_ALIGN_PARAGRAPH.LEFT,
                                  first_indent=Pt(28), left_indent=None)
                if heading_level == 2:
                    para.paragraph_format.space_before = Pt(heading2_before)
                apply_font_to_runs(para, font_name='宋体', font_size=14, bold=True)
                stats['text_heading'] += 1
                found_heading1 = False
                i += 1
                continue

            # === 优先级 6：Heading 样式处理 ===
            if style_name.startswith('Heading') or is_main_title:
                handled, found_heading1, sub_para = process_heading(
                    para, text, style_name, is_main_title, found_heading1)
                if sub_para is not None:
                    subtitle_para = sub_para
                in_comprehensive_section = ('综合质证意见' in text)
                stats['heading_style'] += 1
                i += 1
                continue

            found_heading1 = False

            # === 优先级 7：证据目录首部 ===
            # doc_type 模式下跳过（由 format_as_* 处理）
            if not skip_processors_for_doc_type:
                if process_evidence_header(para, text, i):
                    stats['evidence_header'] += 1
                    i += 1
                    continue

            # === 优先级 8：证明对象/证明目的 ===
            # doc_type 模式下跳过（由 format_as_* 处理）
            if not skip_processors_for_doc_type:
                if process_proof(para, text):
                    stats['proof'] += 1
                    i += 1
                    continue

            # === 优先级 9：案件信息行（兜底）===
            # doc_type 模式下跳过（由 format_as_* 处理）
            if not skip_processors_for_doc_type:
                if process_info_line(para, text, i):
                    stats['info_line'] += 1
                    i += 1
                    continue

            # === 优先级 10：此致及致送单位 ===
            # doc_type 模式下跳过（由 format_as_* 处理）
            if not skip_processors_for_doc_type:
                handled, found_cizhi = process_cizhi_and_recipient(para, text, found_cizhi)
                if handled:
                    stats['cizhi'] += 1
                    if found_cizhi:
                        in_comprehensive_section = False
                    i += 1
                    continue

            # === 优先级 11：落款签名 ===
            # doc_type 模式下跳过（由 format_as_* 处理）
            if not skip_processors_for_doc_type:
                handled, signature_space_added = process_signature(
                    para, text, i, total_paras, signature_space_added)
                if handled:
                    stats['signature'] += 1
                    i += 1
                    continue

            # === 优先级 12：分割线（Pandoc 转换产生的横线/破折号段落直接删除）===
            if is_divider_line(text):
                paras_to_remove.append(para)
                stats['divider'] += 1
                i += 1
                continue

            # === 默认：正文 ===
            process_body_text(para, style_name)
            stats['body'] += 1
            i += 1

        # 副标题后插入空行
        if subtitle_para is not None:
            new_p = OxmlElement('w:p')
            subtitle_para._p.addnext(new_p)

        # 删除待移除段落
        stats['removed'] = len(paras_to_remove)
        for para in paras_to_remove:
            p = para._element
            parent = p.getparent()
            if parent is not None:
                parent.remove(p)

        # 表格居中
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        apply_font_to_runs(para, font_name='宋体', font_size=14)

        # 统一编号列表缩进
        normalize_numbering_indent(doc)

        print("步骤 3: 中文引号方向修复...")
        fix_quotes_in_document(doc)

        if force_black or no_italic:
            print("步骤 3.5: 强制统一字体格式...")
            from docx.shared import RGBColor
            all_paras = list(doc.paragraphs)
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        all_paras.extend(cell.paragraphs)
            for para in all_paras:
                for run in para.runs:
                    if no_italic:
                        run.italic = False
                        rPr = run._element.find(qn('w:rPr'))
                        if rPr is not None:
                            for elem_name in ['w:i', 'w:iCs']:
                                elem = rPr.find(qn(elem_name))
                                if elem is not None:
                                    rPr.remove(elem)
                    if force_black:
                        run.font.color.rgb = RGBColor(0, 0, 0)
                        rPr = run._element.find(qn('w:rPr'))
                        if rPr is not None:
                            color_elem = rPr.find(qn('w:color'))
                            if color_elem is not None:
                                rPr.remove(color_elem)

        # 起诉状/答辩状/证据目录专用后处理
        doc_type = CONFIG.get('doc_type', 'auto')
        if doc_type == 'complaint':
            print("步骤 2.5: 应用起诉状专用排版...")
            format_as_complaint(doc)
        elif doc_type == 'defense':
            print("步骤 2.5: 应用答辩状专用排版...")
            format_as_defense(doc)
        elif doc_type == 'evidence':
            print("步骤 2.5: 应用证据目录专用排版...")
            format_as_evidence(doc)

        # 兜底统一字体和行距
        print("步骤 2.6: 统一字体与行距...")
        normalize_fonts(doc)
        normalize_line_spacing(doc)

        doc.save(output_path)
        print(f"步骤 4: 修复 numbering.xml...")
        fix_numbering_xml(output_path)

        if CONFIG.get('debug', {}).get('show_summary', True):
            print("\n转换统计摘要:")
            print(f"  案件信息行: {stats['case_info']}")
            print(f"  标题页信息: {stats['title_page']}")
            print(f"  致文抬头: {stats['greetings']}")
            print(f"  致送主体: {stats['recipient']}")
            print(f"  文本特征标题: {stats['text_heading']}")
            print(f"  Heading样式标题: {stats['heading_style']}")
            print(f"  证据目录首部: {stats['evidence_header']}")
            print(f"  证明对象/目的: {stats['proof']}")
            print(f"  案件信息兜底: {stats['info_line']}")
            print(f"  此致及致送单位: {stats['cizhi']}")
            print(f"  落款签名: {stats['signature']}")
            print(f"  分割线: {stats['divider']}")
            print(f"  默认正文: {stats['body']}")
            print(f"  删除段落: {stats['removed']}")
            print(f"  段落总数: {total_paras}")

        print(f"转换成功！文件已保存至: {output_path}")

    except Exception as e:
        import traceback
        print(f"后处理失败: {str(e)}")
        traceback.print_exc()
        return False
    finally:
        if os.path.exists(temp_docx):
            os.remove(temp_docx)

    return True


# =============================================================================
# Markdown 预检模式
# =============================================================================
def validate_markdown(md_path, doc_type='auto'):
    """
    预检 Markdown 文件结构，输出潜在问题列表。
    返回问题描述列表，空列表表示无问题。
    """
    issues = []

    if not os.path.exists(md_path):
        return [f"文件不存在: {md_path}"]

    with open(md_path, 'r', encoding='utf-8') as f:
        lines = f.readlines()

    # 1. 结构检查
    has_title = False
    has_cizhi = False
    has_court = False
    has_signature = False
    has_date = False

    for i, line in enumerate(lines[:10]):  # 前10行检查标题
        text = line.strip()
        if any(kw in text for kw in MAIN_TITLE_KEYWORDS) and len(text) < 30:
            has_title = True
            break

    if not has_title:
        issues.append("文档前10行未检测到主标题（如'民事起诉状'、'代理词'等），可能导致标题格式不正确")

    # 检查此致和法院
    for i, line in enumerate(lines):
        text = line.strip()
        if text == '此致':
            has_cizhi = True
            # 检查下一行是否是法院
            if i + 1 < len(lines):
                next_line = lines[i + 1].strip()
                if next_line.endswith('法院') or next_line.endswith('仲裁委员会'):
                    has_court = True
            break

    if doc_type in ('complaint', 'defense') and not has_cizhi:
        issues.append("未检测到'此致'段落，可能导致致送法院部分格式缺失")

    if doc_type in ('complaint', 'defense') and has_cizhi and not has_court:
        issues.append("'此致'后未检测到法院名称（以'法院'或'仲裁委员会'结尾），可能导致法院名称格式不正确")

    # 检查落款和日期
    for line in lines[-15:]:  # 最后15行检查落款
        text = line.strip()
        if any(kw in text for kw in STRONG_SIG_KEYWORDS):
            has_signature = True
        if re.search(r'\d{4}年\d{1,2}月\d{1,2}日', text):
            has_date = True

    if not has_signature:
        issues.append("文档末尾未检测到落款签名（如律师事务所、起诉人、答辩人等），可能导致落款格式缺失")

    if not has_date:
        issues.append("文档末尾未检测到日期（如'2025年1月15日'），可能导致日期格式缺失")

    # 2. 内容检查
    for i, line in enumerate(lines, 1):
        text = line.strip()

        # 检查手动全角空格
        if line.startswith('　') or line.startswith('        '):
            issues.append(f"第{i}行：行首包含手动全角空格或大量空格，可能导致缩进叠加")

        # 检查连续非空行（可能被 Pandoc 合并）
        # 注意：此致+法院、原告+被告、案由+内容 等组合是正常结构，
        # 转换器已通过 smart_split_merged_case_info() 和 split_cizhi_if_merged() 处理，
        # 此处仅提示，不视为错误
        if text and i > 1:
            prev_line = lines[i - 2].strip() if i >= 2 else ''
            if prev_line and not text.startswith(('#', '-', '*', '>', '1.', '2.', '3.')):
                # 检查是否包含可能被合并的关键词
                merge_keywords = ['原告：', '被告：', '案由：', '案号：', '此致', '日期：']
                if any(kw in prev_line + text for kw in merge_keywords):
                    issues.append(f"第{i-1}行与第{i}行：连续非空行且包含案件信息关键词，Pandoc 可能将其合并为同一段落（转换器会自动拆分，此提示仅供确认）")

        # 检查 Markdown 语法残留
        if '**' in text or '##' in text or '``' in text:
            if doc_type in ('complaint', 'defense', 'evidence'):
                issues.append(f"第{i}行：检测到 Markdown 语法残留（**或##或``），该文档类型建议由 Word 后处理自动加粗，避免手动标记冲突")

    # 3. doc_type 特定检查
    if doc_type == 'complaint':
        required_sections = ['原告', '被告', '案由', '诉讼请求', '事实与理由']
        for section in required_sections:
            found = False
            for line in lines:
                if section in line:
                    found = True
                    break
            if not found:
                issues.append(f"complaint 类型文档未检测到'{section}'部分，可能导致结构不完整")

    elif doc_type == 'defense':
        required_sections = ['答辩人', '答辩如下']
        for section in required_sections:
            found = False
            for line in lines:
                if section in line:
                    found = True
                    break
            if not found:
                issues.append(f"defense 类型文档未检测到'{section}'部分，可能导致结构不完整")

    elif doc_type == 'evidence':
        required_sections = ['证据目录', '案件', '提交人']
        for section in required_sections:
            found = False
            for line in lines:
                if section in line:
                    found = True
                    break
            if not found:
                issues.append(f"evidence 类型文档未检测到'{section}'部分，可能导致结构不完整")

    # 去重
    unique_issues = []
    for issue in issues:
        if issue not in unique_issues:
            unique_issues.append(issue)

    return unique_issues


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Markdown 转 Word 格式化工具 v2.18")
    parser.add_argument("input", help="输入的 Markdown 文件路径")
    parser.add_argument("-o", "--output", required=False, help="输出的 Word (.docx) 文件路径（--validate 模式下可选）")
    parser.add_argument("-r", "--reference", help="可选的 Pandoc reference.docx 模板文件路径")
    parser.add_argument("-d", "--use-default-reference", action="store_true",
                        help="使用 config.json 或脚本目录下的默认模板")
    parser.add_argument("--doc-type", default="auto",
                        choices=['auto', 'agreement', 'memo', 'opinion', 'report', 'complaint', 'defense', 'evidence'],
                        help="文档类型：auto/agreement/memo/opinion/report/complaint/defense/evidence (默认 auto)")
    parser.add_argument("--debug", action="store_true",
                        help="启用调试模式，输出详细处理日志")
    parser.add_argument("--force-black", action="store_true",
                        help="强制将所有文字颜色设为黑色")
    parser.add_argument("--no-italic", action="store_true",
                        help="强制清除所有斜体格式")
    parser.add_argument("--no-reference-doc", action="store_true",
                        help="不使用任何 Pandoc reference-doc 模板（包括 config.json 和默认模板）")
    parser.add_argument("--validate", action="store_true",
                        help="预检模式：检查 Markdown 结构并输出潜在问题，不执行转换")

    args = parser.parse_args()

    if args.debug:
        DEBUG = True
        print("调试模式已启用")

    CONFIG['doc_type'] = args.doc_type

    if args.validate:
        # 预检模式：只检查不转换
        issues = validate_markdown(args.input, args.doc_type)
        if issues:
            print(f"\n发现 {len(issues)} 个潜在问题：")
            for i, issue in enumerate(issues, 1):
                print(f"  {i}. {issue}")
            print("\n建议修复后重新运行转换。")
            sys.exit(1)
        else:
            print("预检通过，未发现明显问题。")
            sys.exit(0)

    if not args.output:
        parser.error("转换模式必须指定 -o/--output 参数")

    convert_md_to_docx(args.input, args.output, args.reference, args.use_default_reference,
                       force_black=args.force_black, no_italic=args.no_italic,
                       no_reference_doc=args.no_reference_doc)
