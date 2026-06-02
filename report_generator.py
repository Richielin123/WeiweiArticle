"""
报告生成器 - 将流水线结果生成专业的Word/PDF报告
"""
import os
import json
import subprocess
import tempfile
from pathlib import Path

# ============================================================
# JavaScript 报告生成（docx格式，通过 docx 库）
# ============================================================

def generate_docx_report(analysis: dict, output_path: str) -> bool:
    """生成Word格式报告"""
    js_code = _build_docx_js(analysis)
    
    # 写临时JS文件
    js_path = output_path.replace('.docx', '_gen.js')
    with open(js_path, 'w', encoding='utf-8') as f:
        f.write(js_code)
    
    try:
        result = subprocess.run(
            ['node', js_path],
            capture_output=True, text=True, timeout=60
        )
        if result.returncode == 0:
            return True
        else:
            print(f"JS Error: {result.stderr[:500]}")
            return False
    finally:
        if os.path.exists(js_path):
            os.remove(js_path)


def generate_pdf_from_docx(docx_path: str, pdf_path: str) -> bool:
    """将Word转换为PDF"""
    try:
        # 使用LibreOffice转换
        result = subprocess.run(
            ['python3', '/scripts/office/soffice.py', '--headless',
             '--convert-to', 'pdf', '--outdir',
             str(Path(pdf_path).parent), docx_path],
            capture_output=True, text=True, timeout=120
        )
        # 重命名输出文件
        docx_name = Path(docx_path).stem
        expected_pdf = Path(pdf_path).parent / f"{docx_name}.pdf"
        if expected_pdf.exists() and str(expected_pdf) != pdf_path:
            expected_pdf.rename(pdf_path)
        return os.path.exists(pdf_path)
    except Exception as e:
        print(f"PDF转换失败: {e}")
        # 备用：直接用reportlab生成PDF
        return generate_pdf_directly(analysis_data=None, output_path=pdf_path, docx_path=docx_path)


def _safe(text):
    """处理特殊字符"""
    if not text:
        return ""
    return str(text).replace('\\', '\\\\').replace('`', '\\`').replace('${', '\\${')


def _build_docx_js(analysis: dict) -> str:
    """构建生成DOCX的JavaScript代码"""
    
    s1 = analysis.get("step1_scoring", {})
    score = s1.get("score", {})
    abilities = s1.get("abilities", {})
    diag = s1.get("core_diagnosis", {})
    
    s2 = analysis.get("step2_strengths", {})
    s3 = analysis.get("step3_theme_analysis", {})
    s4 = analysis.get("step4_paragraph", {})
    s5 = analysis.get("step5_structure", {})
    s6 = analysis.get("step6_relevance", {})
    s7 = analysis.get("step7_material", {})
    s8 = analysis.get("step8_language", {})
    s9 = analysis.get("step9_emotion", {})
    s10 = analysis.get("step10_theme_upgrade", {})
    s11 = analysis.get("step11_model_essay", {})
    
    title = _safe(analysis.get("title", ""))
    essay = _safe(analysis.get("essay", ""))
    
    output_path = _safe(analysis.get("_output_path", "/tmp/report.docx"))

    # 构建段落列表JS
    paragraphs_js = "[]"
    paras = s4.get("paragraphs", [])
    if paras:
        para_items = []
        for p in paras:
            para_items.append(f"""{{
                num: {p.get('paragraph_num', 0)},
                preview: `{_safe(p.get('content_preview', ''))}`,
                func: `{_safe(p.get('function', ''))}`,
                detail: `{_safe(p.get('detail_level', ''))}`,
                emotion: `{_safe(p.get('emotion_core', ''))}`,
                suggestion: `{_safe(p.get('suggestion', ''))}`
            }}""")
        paragraphs_js = "[" + ",\n".join(para_items) + "]"

    # 构建调整列表JS
    adjustments_js = "[]"
    adjustments = s5.get("adjustments", [])
    if adjustments:
        adj_items = []
        for a in adjustments:
            adj_items.append(f"""{{
                ref: `{_safe(a.get('paragraph_ref', ''))}`,
                issue: `{_safe(a.get('issue', ''))}`,
                action: `{_safe(a.get('action', ''))}`,
                wordChange: `{_safe(a.get('word_change', ''))}`,
                direction: `{_safe(a.get('writing_direction', ''))}`,
                reason: `{_safe(a.get('deep_reason', ''))}`
            }}""")
        adjustments_js = "[" + ",\n".join(adj_items) + "]"

    # 切题维度
    dimensions_js = "[]"
    dims = s6.get("dimensions", [])
    if dims:
        dim_items = []
        for dim in dims:
            dim_items.append(f"""{{
                name: `{_safe(dim.get('dimension', ''))}`,
                rating: `{_safe(dim.get('rating', ''))}`,
                problem: `{_safe(dim.get('problem', ''))}`,
                suggestion: `{_safe(dim.get('suggestion', ''))}`,
                before: `{_safe(dim.get('before_example', ''))}`,
                after: `{_safe(dim.get('after_example', ''))}`
            }}""")
        dimensions_js = "[" + ",\n".join(dim_items) + "]"

    # 立意升格路径
    upgrade_paths_js = "[]"
    paths = s10.get("upgrade_paths", [])
    if paths:
        path_items = []
        for p in paths:
            path_items.append(f"""{{
                dimension: `{_safe(p.get('dimension', ''))}`,
                sentence: `{_safe(p.get('core_sentence', ''))}`,
                focus: `{_safe(p.get('writing_focus', ''))}`,
                shift: `{_safe(p.get('mindset_shift', ''))}`,
                operation: `{_safe(p.get('based_on_original', ''))}`
            }}""")
        upgrade_paths_js = "[" + ",\n".join(path_items) + "]"

    # 范文比较
    comparison_js = "[]"
    comparisons = s11.get("comparison", [])
    if comparisons:
        cmp_items = []
        for c in comparisons:
            cmp_items.append(f"""{{
                section: `{_safe(c.get('section', ''))}`,
                original: `{_safe(c.get('original', ''))}`,
                model: `{_safe(c.get('model', ''))}`,
                theme: `{_safe(c.get('improvement_theme', ''))}`,
                structure: `{_safe(c.get('improvement_structure', ''))}`,
                language: `{_safe(c.get('improvement_language', ''))}`
            }}""")
        comparison_js = "[" + ",\n".join(cmp_items) + "]"

    js = f"""
const {{
    Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
    AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType,
    VerticalAlign, PageNumber, LevelFormat
}} = require('docx');
const fs = require('fs');

// ── 颜色定义 ──
const COLORS = {{
    primary: "1A5276",      // 深蓝
    secondary: "2E86C1",    // 中蓝
    accent: "E74C3C",       // 红
    success: "1E8449",      // 绿
    warning: "D4AC0D",      // 黄
    bg_light: "EBF5FB",     // 浅蓝背景
    bg_gray: "F2F3F4",      // 灰背景
    text_dark: "212121",    // 深色文字
    text_gray: "666666",    // 灰色文字
    border: "AED6F1",       // 边框蓝
    white: "FFFFFF"
}};

const border = (color) => ({{ style: BorderStyle.SINGLE, size: 2, color: color || COLORS.border }});
const cellBorders = (color) => ({{ top: border(color), bottom: border(color), left: border(color), right: border(color) }});

// ── 通用段落工具 ──
const p = (text, opts={{}})) => new Paragraph({{
    children: [new TextRun({{ text: String(text || ''), ...opts }})],
    ...(opts.align ? {{ alignment: opts.align }} : {{}})
}});

const heading1 = (text) => new Paragraph({{
    heading: HeadingLevel.HEADING_1,
    children: [new TextRun({{ text, bold: true, size: 32, color: COLORS.primary, font: "Arial Unicode MS" }})],
    spacing: {{ before: 360, after: 180 }}
}});

const heading2 = (text, emoji='') => new Paragraph({{
    children: [new TextRun({{ text: emoji + ' ' + text, bold: true, size: 26, color: COLORS.secondary, font: "Arial Unicode MS" }})],
    spacing: {{ before: 240, after: 120 }},
    border: {{ bottom: {{ style: BorderStyle.SINGLE, size: 4, color: COLORS.secondary }} }}
}});

const bodyText = (text, color=null) => new Paragraph({{
    children: [new TextRun({{ text: String(text || ''), size: 22, color: color || COLORS.text_dark, font: "Arial Unicode MS" }})],
    spacing: {{ before: 80, after: 80 }}
}});

const emptyLine = () => new Paragraph({{ children: [], spacing: {{ before: 80, after: 80 }} }});

const infoBox = (title, content, bgColor) => new Table({{
    width: {{ size: 9026, type: WidthType.DXA }},
    columnWidths: [9026],
    rows: [new TableRow({{ children: [
        new TableCell({{
            borders: cellBorders(COLORS.border),
            shading: {{ fill: bgColor || COLORS.bg_light, type: ShadingType.CLEAR }},
            margins: {{ top: 120, bottom: 120, left: 200, right: 200 }},
            width: {{ size: 9026, type: WidthType.DXA }},
            children: [
                new Paragraph({{ children: [new TextRun({{ text: title, bold: true, size: 22, color: COLORS.primary, font: "Arial Unicode MS" }})], spacing: {{ after: 60 }} }}),
                new Paragraph({{ children: [new TextRun({{ text: String(content || ''), size: 22, color: COLORS.text_dark, font: "Arial Unicode MS" }})], spacing: {{ after: 0 }} }})
            ]
        }})
    ] }})]
}});

const twoColRow = (label, value, labelColor, bgColor) => new TableRow({{
    children: [
        new TableCell({{
            width: {{ size: 2400, type: WidthType.DXA }},
            borders: cellBorders(COLORS.border),
            shading: {{ fill: bgColor || COLORS.bg_light, type: ShadingType.CLEAR }},
            margins: {{ top: 80, bottom: 80, left: 160, right: 160 }},
            children: [new Paragraph({{ children: [new TextRun({{ text: label, bold: true, size: 21, color: labelColor || COLORS.primary, font: "Arial Unicode MS" }})] }})]
        }}),
        new TableCell({{
            width: {{ size: 6626, type: WidthType.DXA }},
            borders: cellBorders(COLORS.border),
            shading: {{ fill: COLORS.white, type: ShadingType.CLEAR }},
            margins: {{ top: 80, bottom: 80, left: 160, right: 160 }},
            children: [new Paragraph({{ children: [new TextRun({{ text: String(value || ''), size: 21, color: COLORS.text_dark, font: "Arial Unicode MS" }})] }})]
        }})
    ]
}});

// ── 数据 ──
const score = {{ total: {score.get('total', 0)}, center: {score.get('center_material', 0)}, lang: {score.get('language', 0)}, structure: {score.get('structure', 0)}, grade: `{_safe(score.get('grade', ''))}` }};
const abilities = {{ comprehension: {abilities.get('comprehension', 0)}, conception: {abilities.get('conception', 0)}, writing: {abilities.get('writing', 0)}, expression: {abilities.get('expression', 0)} }};
const diag = {{
    strength: `{_safe(diag.get('biggest_strength', ''))}`,
    weakness: `{_safe(diag.get('biggest_weakness', ''))}`,
    theme: `{_safe(diag.get('theme_alignment', ''))}`,
    emotion: `{_safe(diag.get('emotion_authenticity', ''))}`,
    language: `{_safe(diag.get('language_level', ''))}`,
    structure: `{_safe(diag.get('structure_quality', ''))}`
}};
const overallComment = `{_safe(s1.get('overall_comment', ''))}`;
const teacherMsg = `{_safe(s1.get('teacher_message', ''))}`;
const strengths = {{
    center: {{ headline: `{_safe(s2.get('center_material_strength', {{}}).get('headline', ''))}`, quote: `{_safe(s2.get('center_material_strength', {{}}).get('quote', ''))}`, analysis: `{_safe(s2.get('center_material_strength', {{}}).get('analysis', ''))}` }},
    lang: {{ headline: `{_safe(s2.get('language_strength', {{}}).get('headline', ''))}`, quote: `{_safe(s2.get('language_strength', {{}}).get('quote', ''))}`, analysis: `{_safe(s2.get('language_strength', {{}}).get('analysis', ''))}` }},
    struct: {{ headline: `{_safe(s2.get('structure_strength', {{}}).get('headline', ''))}`, quote: `{_safe(s2.get('structure_strength', {{}}).get('quote', ''))}`, analysis: `{_safe(s2.get('structure_strength', {{}}).get('analysis', ''))}` }}
}};
const themeAnalysis = {{
    keywords: `{_safe(s3.get('keyword_analysis', ''))}`,
    studentAssessment: `{_safe(s3.get('student_essay_assessment', ''))}`,
    keyPoints: {json.dumps(s3.get('key_points', []), ensure_ascii=False)}
}};
const structureDiag = `{_safe(s4.get('overall_structure_diagnosis', ''))}`;
const keyAdjustment = `{_safe(s4.get('key_adjustment', ''))}`;
const paragraphs = {paragraphs_js};
const narrativeLogic = `{_safe(s5.get('narrative_logic', ''))}`;
const adjustments = {adjustments_js};
const dimensions = {dimensions_js};
const materialAssessment = {{
    appropriate: {str(s7.get('material_assessment', {{}}).get('is_appropriate', True)).lower()},
    reason: `{_safe(s7.get('material_assessment', {{}}).get('reason', ''))}`,
    upgrade: `{_safe(s7.get('material_assessment', {{}}).get('upgrade_suggestion', ''))}`
}};
const coreSceneRewrite = `{_safe(s7.get('core_scene_rewrite', ''))}`;
const languageHighlights = {json.dumps(s8.get('language_highlights', []), ensure_ascii=False)};
const examValue = `{_safe(s8.get('exam_value', ''))}`;
const emotionArc = `{_safe(s9.get('emotion_arc', ''))}`;
const currentTheme = `{_safe(s10.get('current_theme_level', ''))}`;
const recommendedPath = `{_safe(s10.get('recommended_path', ''))}`;
const upgradePaths = {upgrade_paths_js};
const modelEssay = `{_safe(s11.get('model_essay', ''))}`;
const comparisons = {comparison_js};
const essayTitle = `{title}`;
const essayText = `{essay}`;

// ── 分数颜色 ──
function scoreColor(score, max) {{
    const pct = score / max;
    if (pct >= 0.9) return COLORS.success;
    if (pct >= 0.75) return COLORS.secondary;
    if (pct >= 0.6) return COLORS.warning;
    return COLORS.accent;
}}

function scoreBar(score, max) {{
    const pct = Math.round(score / max * 100);
    return pct + '%';
}}

// ── 组装文档 ──
const children = [];

// ── 封面区域 ──
children.push(new Paragraph({{ alignment: AlignmentType.CENTER, spacing: {{ before: 480, after: 120 }}, children: [new TextRun({{ text: '中考作文批改报告', bold: true, size: 52, color: COLORS.primary, font: "Arial Unicode MS" }})] }}));
children.push(new Paragraph({{ alignment: AlignmentType.CENTER, spacing: {{ before: 60, after: 60 }}, children: [new TextRun({{ text: '《' + essayTitle + '》', bold: true, size: 36, color: COLORS.secondary, font: "Arial Unicode MS" }})] }}));
children.push(new Paragraph({{ alignment: AlignmentType.CENTER, spacing: {{ before: 60, after: 480 }}, children: [new TextRun({{ text: '上海中考语文作文专业批改', size: 22, color: COLORS.text_gray, font: "Arial Unicode MS" }})] }}));

// ── 一、总体评分 ──
children.push(heading1('一、总体评分'));

// 总分展示
children.push(new Table({{
    width: {{ size: 9026, type: WidthType.DXA }},
    columnWidths: [2200, 2200, 2200, 2426],
    rows: [
        new TableRow({{ children: [
            new TableCell({{ width: {{ size: 2200, type: WidthType.DXA }}, borders: cellBorders(COLORS.primary), shading: {{ fill: COLORS.primary, type: ShadingType.CLEAR }}, margins: {{ top: 120, bottom: 120, left: 120, right: 120 }}, verticalAlign: VerticalAlign.CENTER, children: [new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: '综合得分', bold: true, size: 24, color: COLORS.white, font: "Arial Unicode MS" }})] }})] }}),
            new TableCell({{ width: {{ size: 2200, type: WidthType.DXA }}, borders: cellBorders(COLORS.primary), shading: {{ fill: COLORS.primary, type: ShadingType.CLEAR }}, margins: {{ top: 120, bottom: 120, left: 120, right: 120 }}, verticalAlign: VerticalAlign.CENTER, children: [new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: '中心与材料', bold: true, size: 24, color: COLORS.white, font: "Arial Unicode MS" }})] }})] }}),
            new TableCell({{ width: {{ size: 2200, type: WidthType.DXA }}, borders: cellBorders(COLORS.primary), shading: {{ fill: COLORS.primary, type: ShadingType.CLEAR }}, margins: {{ top: 120, bottom: 120, left: 120, right: 120 }}, verticalAlign: VerticalAlign.CENTER, children: [new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: '语言', bold: true, size: 24, color: COLORS.white, font: "Arial Unicode MS" }})] }})] }}),
            new TableCell({{ width: {{ size: 2426, type: WidthType.DXA }}, borders: cellBorders(COLORS.primary), shading: {{ fill: COLORS.primary, type: ShadingType.CLEAR }}, margins: {{ top: 120, bottom: 120, left: 120, right: 120 }}, verticalAlign: VerticalAlign.CENTER, children: [new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: '思路与结构', bold: true, size: 24, color: COLORS.white, font: "Arial Unicode MS" }})] }})] }})
        ]}})
        ,
        new TableRow({{ children: [
            new TableCell({{ width: {{ size: 2200, type: WidthType.DXA }}, borders: cellBorders(COLORS.secondary), shading: {{ fill: COLORS.bg_light, type: ShadingType.CLEAR }}, margins: {{ top: 160, bottom: 160, left: 120, right: 120 }}, verticalAlign: VerticalAlign.CENTER, children: [new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: score.total + ' / 60', bold: true, size: 40, color: scoreColor(score.total, 60), font: "Arial Unicode MS" }})] }}), new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: score.grade, bold: true, size: 24, color: COLORS.secondary, font: "Arial Unicode MS" }})] }})] }}),
            new TableCell({{ width: {{ size: 2200, type: WidthType.DXA }}, borders: cellBorders(COLORS.secondary), shading: {{ fill: COLORS.bg_light, type: ShadingType.CLEAR }}, margins: {{ top: 160, bottom: 160, left: 120, right: 120 }}, verticalAlign: VerticalAlign.CENTER, children: [new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: score.center + ' / 25', bold: true, size: 36, color: scoreColor(score.center, 25), font: "Arial Unicode MS" }})] }})] }}),
            new TableCell({{ width: {{ size: 2200, type: WidthType.DXA }}, borders: cellBorders(COLORS.secondary), shading: {{ fill: COLORS.bg_light, type: ShadingType.CLEAR }}, margins: {{ top: 160, bottom: 160, left: 120, right: 120 }}, verticalAlign: VerticalAlign.CENTER, children: [new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: score.lang + ' / 25', bold: true, size: 36, color: scoreColor(score.lang, 25), font: "Arial Unicode MS" }})] }})] }}),
            new TableCell({{ width: {{ size: 2426, type: WidthType.DXA }}, borders: cellBorders(COLORS.secondary), shading: {{ fill: COLORS.bg_light, type: ShadingType.CLEAR }}, margins: {{ top: 160, bottom: 160, left: 120, right: 120 }}, verticalAlign: VerticalAlign.CENTER, children: [new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: score.structure + ' / 10', bold: true, size: 36, color: scoreColor(score.structure, 10), font: "Arial Unicode MS" }})] }})] }})
        ]}})
    ]
}}));
children.push(emptyLine());

// 能力分析
children.push(heading2('能力分析'));
children.push(new Table({{
    width: {{ size: 9026, type: WidthType.DXA }},
    columnWidths: [2200, 2200, 2200, 2426],
    rows: [
        new TableRow({{ children: [
            new TableCell({{ width: {{ size: 2200, type: WidthType.DXA }}, borders: cellBorders(COLORS.border), shading: {{ fill: COLORS.bg_gray, type: ShadingType.CLEAR }}, margins: {{ top: 80, bottom: 80, left: 120, right: 120 }}, children: [new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: '理解力', bold: true, size: 22, color: COLORS.primary, font: "Arial Unicode MS" }})] }}), new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: abilities.comprehension + '/100', bold: true, size: 28, color: scoreColor(abilities.comprehension, 100), font: "Arial Unicode MS" }})] }})] }}),
            new TableCell({{ width: {{ size: 2200, type: WidthType.DXA }}, borders: cellBorders(COLORS.border), shading: {{ fill: COLORS.bg_gray, type: ShadingType.CLEAR }}, margins: {{ top: 80, bottom: 80, left: 120, right: 120 }}, children: [new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: '构思力', bold: true, size: 22, color: COLORS.primary, font: "Arial Unicode MS" }})] }}), new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: abilities.conception + '/100', bold: true, size: 28, color: scoreColor(abilities.conception, 100), font: "Arial Unicode MS" }})] }})] }}),
            new TableCell({{ width: {{ size: 2200, type: WidthType.DXA }}, borders: cellBorders(COLORS.border), shading: {{ fill: COLORS.bg_gray, type: ShadingType.CLEAR }}, margins: {{ top: 80, bottom: 80, left: 120, right: 120 }}, children: [new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: '书写力', bold: true, size: 22, color: COLORS.primary, font: "Arial Unicode MS" }})] }}), new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: abilities.writing + '/100', bold: true, size: 28, color: scoreColor(abilities.writing, 100), font: "Arial Unicode MS" }})] }})] }}),
            new TableCell({{ width: {{ size: 2426, type: WidthType.DXA }}, borders: cellBorders(COLORS.border), shading: {{ fill: COLORS.bg_gray, type: ShadingType.CLEAR }}, margins: {{ top: 80, bottom: 80, left: 120, right: 120 }}, children: [new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: '表达力', bold: true, size: 22, color: COLORS.primary, font: "Arial Unicode MS" }})] }}), new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: abilities.expression + '/100', bold: true, size: 28, color: scoreColor(abilities.expression, 100), font: "Arial Unicode MS" }})] }})] }})
        ]}})
    ]
}}));
children.push(emptyLine());

// 总体评价 & 核心诊断
children.push(heading2('总体评价'));
children.push(infoBox('综合点评', overallComment, COLORS.bg_light));
children.push(emptyLine());

children.push(new Table({{
    width: {{ size: 9026, type: WidthType.DXA }},
    columnWidths: [2400, 6626],
    rows: [
        twoColRow('最大亮点', diag.strength, COLORS.success),
        twoColRow('主要问题', diag.weakness, COLORS.accent, 'FFF9F9'),
        twoColRow('切题程度', diag.theme, COLORS.primary),
        twoColRow('情感真挚度', diag.emotion, COLORS.primary),
        twoColRow('语言水平', diag.language, COLORS.primary),
        twoColRow('结构质量', diag.structure, COLORS.primary)
    ]
}}));
children.push(emptyLine());
children.push(infoBox('老师寄语', teacherMsg, 'FFF8DC'));

// ── 二、作文亮点 ──
children.push(heading1('二、作文亮点'));
[
    {{ label: '中心与材料', data: strengths.center }},
    {{ label: '语言表达', data: strengths.lang }},
    {{ label: '思路与结构', data: strengths.struct }}
].forEach(item => {{
    children.push(heading2(item.label));
    children.push(bodyText('【点评】' + item.data.headline));
    children.push(new Table({{
        width: {{ size: 9026, type: WidthType.DXA }},
        columnWidths: [9026],
        rows: [new TableRow({{ children: [new TableCell({{
            borders: cellBorders(COLORS.success),
            shading: {{ fill: 'F0FFF4', type: ShadingType.CLEAR }},
            margins: {{ top: 100, bottom: 100, left: 200, right: 200 }},
            width: {{ size: 9026, type: WidthType.DXA }},
            children: [
                new Paragraph({{ children: [new TextRun({{ text: '"' + item.data.quote + '"', italics: true, size: 22, color: COLORS.success, font: "Arial Unicode MS" }})] }}),
                new Paragraph({{ children: [new TextRun({{ text: item.data.analysis, size: 21, color: COLORS.text_gray, font: "Arial Unicode MS" }})], spacing: {{ before: 60 }} }})
            ]
        }})] }})]
    }}));
    children.push(emptyLine());
}});

// ── 三、审题分析 ──
children.push(heading1('三、审题分析'));
children.push(infoBox('关键词解析', themeAnalysis.keywords, COLORS.bg_light));
children.push(emptyLine());
children.push(bodyText('【学生作文审题评估】', COLORS.secondary));
children.push(bodyText(themeAnalysis.studentAssessment));
children.push(emptyLine());
if (themeAnalysis.keyPoints.length > 0) {{
    children.push(heading2('审题要点'));
    themeAnalysis.keyPoints.forEach((pt, i) => {{
        children.push(bodyText('✓ ' + pt));
    }});
}}
children.push(emptyLine());

// ── 四、段落剖析 ──
children.push(heading1('四、段落剖析'));
children.push(bodyText('整体结构诊断：' + structureDiag));
children.push(bodyText('关键调整建议：' + keyAdjustment));
children.push(emptyLine());

if (paragraphs.length > 0) {{
    children.push(new Table({{
        width: {{ size: 9026, type: WidthType.DXA }},
        columnWidths: [800, 1800, 1600, 1400, 1400, 2026],
        rows: [
            new TableRow({{ children: [
                new TableCell({{ width: {{ size: 800, type: WidthType.DXA }}, borders: cellBorders(COLORS.primary), shading: {{ fill: COLORS.primary, type: ShadingType.CLEAR }}, margins: {{ top: 80, bottom: 80, left: 80, right: 80 }}, children: [new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: '段落', bold: true, size: 20, color: COLORS.white, font: "Arial Unicode MS" }})] }})] }}),
                new TableCell({{ width: {{ size: 1800, type: WidthType.DXA }}, borders: cellBorders(COLORS.primary), shading: {{ fill: COLORS.primary, type: ShadingType.CLEAR }}, margins: {{ top: 80, bottom: 80, left: 80, right: 80 }}, children: [new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: '内容预览', bold: true, size: 20, color: COLORS.white, font: "Arial Unicode MS" }})] }})] }}),
                new TableCell({{ width: {{ size: 1600, type: WidthType.DXA }}, borders: cellBorders(COLORS.primary), shading: {{ fill: COLORS.primary, type: ShadingType.CLEAR }}, margins: {{ top: 80, bottom: 80, left: 80, right: 80 }}, children: [new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: '段落功能', bold: true, size: 20, color: COLORS.white, font: "Arial Unicode MS" }})] }})] }}),
                new TableCell({{ width: {{ size: 1400, type: WidthType.DXA }}, borders: cellBorders(COLORS.primary), shading: {{ fill: COLORS.primary, type: ShadingType.CLEAR }}, margins: {{ top: 80, bottom: 80, left: 80, right: 80 }}, children: [new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: '详略', bold: true, size: 20, color: COLORS.white, font: "Arial Unicode MS" }})] }})] }}),
                new TableCell({{ width: {{ size: 1400, type: WidthType.DXA }}, borders: cellBorders(COLORS.primary), shading: {{ fill: COLORS.primary, type: ShadingType.CLEAR }}, margins: {{ top: 80, bottom: 80, left: 80, right: 80 }}, children: [new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: '情感核心', bold: true, size: 20, color: COLORS.white, font: "Arial Unicode MS" }})] }})] }}),
                new TableCell({{ width: {{ size: 2026, type: WidthType.DXA }}, borders: cellBorders(COLORS.primary), shading: {{ fill: COLORS.primary, type: ShadingType.CLEAR }}, margins: {{ top: 80, bottom: 80, left: 80, right: 80 }}, children: [new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: '优化建议', bold: true, size: 20, color: COLORS.white, font: "Arial Unicode MS" }})] }})] }})
            ]}})
        ].concat(paragraphs.map((para, idx) => new TableRow({{ children: [
            new TableCell({{ width: {{ size: 800, type: WidthType.DXA }}, borders: cellBorders(COLORS.border), shading: {{ fill: idx % 2 === 0 ? COLORS.bg_light : COLORS.white, type: ShadingType.CLEAR }}, margins: {{ top: 80, bottom: 80, left: 80, right: 80 }}, children: [new Paragraph({{ alignment: AlignmentType.CENTER, children: [new TextRun({{ text: '第' + para.num + '段', size: 20, color: COLORS.text_dark, font: "Arial Unicode MS" }})] }})] }}),
            new TableCell({{ width: {{ size: 1800, type: WidthType.DXA }}, borders: cellBorders(COLORS.border), shading: {{ fill: idx % 2 === 0 ? COLORS.bg_light : COLORS.white, type: ShadingType.CLEAR }}, margins: {{ top: 80, bottom: 80, left: 80, right: 80 }}, children: [new Paragraph({{ children: [new TextRun({{ text: para.preview, size: 19, color: COLORS.text_dark, font: "Arial Unicode MS" }})] }})] }}),
            new TableCell({{ width: {{ size: 1600, type: WidthType.DXA }}, borders: cellBorders(COLORS.border), shading: {{ fill: idx % 2 === 0 ? COLORS.bg_light : COLORS.white, type: ShadingType.CLEAR }}, margins: {{ top: 80, bottom: 80, left: 80, right: 80 }}, children: [new Paragraph({{ children: [new TextRun({{ text: para.func, size: 19, color: COLORS.secondary, font: "Arial Unicode MS" }})] }})] }}),
            new TableCell({{ width: {{ size: 1400, type: WidthType.DXA }}, borders: cellBorders(COLORS.border), shading: {{ fill: idx % 2 === 0 ? COLORS.bg_light : COLORS.white, type: ShadingType.CLEAR }}, margins: {{ top: 80, bottom: 80, left: 80, right: 80 }}, children: [new Paragraph({{ children: [new TextRun({{ text: para.detail, size: 19, color: COLORS.text_dark, font: "Arial Unicode MS" }})] }})] }}),
            new TableCell({{ width: {{ size: 1400, type: WidthType.DXA }}, borders: cellBorders(COLORS.border), shading: {{ fill: idx % 2 === 0 ? COLORS.bg_light : COLORS.white, type: ShadingType.CLEAR }}, margins: {{ top: 80, bottom: 80, left: 80, right: 80 }}, children: [new Paragraph({{ children: [new TextRun({{ text: para.emotion, size: 19, color: COLORS.text_dark, font: "Arial Unicode MS" }})] }})] }}),
            new TableCell({{ width: {{ size: 2026, type: WidthType.DXA }}, borders: cellBorders(COLORS.border), shading: {{ fill: idx % 2 === 0 ? COLORS.bg_light : COLORS.white, type: ShadingType.CLEAR }}, margins: {{ top: 80, bottom: 80, left: 80, right: 80 }}, children: [new Paragraph({{ children: [new TextRun({{ text: para.suggestion, size: 19, color: COLORS.text_dark, font: "Arial Unicode MS" }})] }})] }})
        ] }})))
    }}));
}}
children.push(emptyLine());

// ── 五、思路与结构调整 ──
children.push(heading1('五、思路与结构调整'));
children.push(bodyText('叙事逻辑评估：' + narrativeLogic));
children.push(emptyLine());
adjustments.forEach((adj, i) => {{
    children.push(new Table({{
        width: {{ size: 9026, type: WidthType.DXA }},
        columnWidths: [9026],
        rows: [
            new TableRow({{ children: [new TableCell({{
                borders: cellBorders(COLORS.secondary),
                shading: {{ fill: COLORS.secondary, type: ShadingType.CLEAR }},
                margins: {{ top: 80, bottom: 80, left: 160, right: 160 }},
                width: {{ size: 9026, type: WidthType.DXA }},
                children: [new Paragraph({{ children: [new TextRun({{ text: adj.ref + '  【' + adj.action + '】 ' + adj.wordChange, bold: true, size: 22, color: COLORS.white, font: "Arial Unicode MS" }})] }})]
            }})] }}),
            new TableRow({{ children: [new TableCell({{
                borders: cellBorders(COLORS.border),
                shading: {{ fill: COLORS.white, type: ShadingType.CLEAR }},
                margins: {{ top: 100, bottom: 100, left: 200, right: 200 }},
                width: {{ size: 9026, type: WidthType.DXA }},
                children: [
                    new Paragraph({{ children: [new TextRun({{ text: '问题：', bold: true, size: 21, color: COLORS.accent, font: "Arial Unicode MS" }}, new TextRun({{ text: adj.issue, size: 21, color: COLORS.text_dark, font: "Arial Unicode MS" }}))] }}),
                    new Paragraph({{ children: [new TextRun({{ text: '写作方向：', bold: true, size: 21, color: COLORS.success, font: "Arial Unicode MS" }}, new TextRun({{ text: adj.direction, size: 21, color: COLORS.text_dark, font: "Arial Unicode MS" }}))] }}),
                    new Paragraph({{ children: [new TextRun({{ text: '深层原因：', bold: true, size: 21, color: COLORS.secondary, font: "Arial Unicode MS" }}, new TextRun({{ text: adj.reason, size: 21, color: COLORS.text_dark, font: "Arial Unicode MS" }}))] }})
                ]
            }})] }})
        ]
    }}));
    children.push(emptyLine());
}});

// ── 六、切题诊断 ──
children.push(heading1('六、切题诊断'));
dimensions.forEach(dim => {{
    const ratingColor = dim.rating === '优秀' ? COLORS.success : dim.rating === '良好' ? COLORS.secondary : dim.rating === '一般' ? COLORS.warning : COLORS.accent;
    children.push(heading2(dim.name));
    children.push(new Table({{
        width: {{ size: 9026, type: WidthType.DXA }},
        columnWidths: [2400, 6626],
        rows: [
            twoColRow('评级', dim.rating, ratingColor),
            twoColRow('问题', dim.problem, COLORS.accent),
            twoColRow('修改建议', dim.suggestion, COLORS.success),
        ]
    }}));
    children.push(new Table({{
        width: {{ size: 9026, type: WidthType.DXA }},
        columnWidths: [4513, 4513],
        rows: [new TableRow({{ children: [
            new TableCell({{ width: {{ size: 4513, type: WidthType.DXA }}, borders: cellBorders(COLORS.accent), shading: {{ fill: 'FFF3F3', type: ShadingType.CLEAR }}, margins: {{ top: 100, bottom: 100, left: 160, right: 160 }}, children: [new Paragraph({{ children: [new TextRun({{ text: '修改前', bold: true, size: 20, color: COLORS.accent, font: "Arial Unicode MS" }})] }}), new Paragraph({{ children: [new TextRun({{ text: dim.before, size: 20, color: COLORS.text_dark, font: "Arial Unicode MS" }})] }})] }}),
            new TableCell({{ width: {{ size: 4513, type: WidthType.DXA }}, borders: cellBorders(COLORS.success), shading: {{ fill: 'F0FFF4', type: ShadingType.CLEAR }}, margins: {{ top: 100, bottom: 100, left: 160, right: 160 }}, children: [new Paragraph({{ children: [new TextRun({{ text: '修改后', bold: true, size: 20, color: COLORS.success, font: "Arial Unicode MS" }})] }}), new Paragraph({{ children: [new TextRun({{ text: dim.after, size: 20, color: COLORS.text_dark, font: "Arial Unicode MS" }})] }})] }})
        ] }})]
    }}));
    children.push(emptyLine());
}});

// ── 七、选材与细节 ──
children.push(heading1('七、选材与细节'));
children.push(infoBox('选材评估', (materialAssessment.appropriate ? '✓ 选材恰当  ' : '⚠ 选材有待改进  ') + materialAssessment.reason, materialAssessment.appropriate ? 'F0FFF4' : 'FFF9F9'));
if (materialAssessment.upgrade) children.push(infoBox('升级建议', materialAssessment.upgrade, COLORS.bg_light));
if (coreSceneRewrite) children.push(infoBox('核心场景改写示例', coreSceneRewrite, 'FEFEFE'));
children.push(emptyLine());

// ── 八、语言表达 ──
children.push(heading1('八、语言表达'));
if (languageHighlights.length > 0) {{
    children.push(heading2('语言亮点'));
    languageHighlights.forEach(h => children.push(new Table({{
        width: {{ size: 9026, type: WidthType.DXA }},
        columnWidths: [9026],
        rows: [new TableRow({{ children: [new TableCell({{ borders: cellBorders(COLORS.success), shading: {{ fill: 'F0FFF4', type: ShadingType.CLEAR }}, margins: {{ top: 80, bottom: 80, left: 200, right: 200 }}, width: {{ size: 9026, type: WidthType.DXA }}, children: [new Paragraph({{ children: [new TextRun({{ text: '"' + h + '"', italics: true, size: 22, color: COLORS.success, font: "Arial Unicode MS" }})] }})] }})] }})]
    }})));
}}
if (examValue) children.push(infoBox('考场实战价值', examValue, COLORS.bg_light));
children.push(emptyLine());

// ── 九、情感真挚度 ──
children.push(heading1('九、情感真挚度'));
children.push(bodyText('情感发展脉络：' + emotionArc));
children.push(emptyLine());

// ── 十、立意升格 ──
children.push(heading1('十、立意升格'));
children.push(bodyText('当前立意层次：' + currentTheme));
children.push(emptyLine());
upgradePaths.forEach((path, i) => {{
    children.push(new Table({{
        width: {{ size: 9026, type: WidthType.DXA }},
        columnWidths: [9026],
        rows: [
            new TableRow({{ children: [new TableCell({{ borders: cellBorders(COLORS.primary), shading: {{ fill: COLORS.primary, type: ShadingType.CLEAR }}, margins: {{ top: 80, bottom: 80, left: 160, right: 160 }}, width: {{ size: 9026, type: WidthType.DXA }}, children: [new Paragraph({{ children: [new TextRun({{ text: '方向' + (i+1) + '：' + path.dimension, bold: true, size: 24, color: COLORS.white, font: "Arial Unicode MS" }})] }})] }})] }}),
            new TableRow({{ children: [new TableCell({{ borders: cellBorders(COLORS.border), shading: {{ fill: COLORS.bg_light, type: ShadingType.CLEAR }}, margins: {{ top: 100, bottom: 100, left: 200, right: 200 }}, width: {{ size: 9026, type: WidthType.DXA }}, children: [
                new Paragraph({{ children: [new TextRun({{ text: '核心立意：', bold: true, size: 22, color: COLORS.primary, font: "Arial Unicode MS" }}, new TextRun({{ text: path.sentence, size: 22, color: COLORS.text_dark, font: "Arial Unicode MS" }}))] }}),
                new Paragraph({{ children: [new TextRun({{ text: '认知转变：', bold: true, size: 22, color: COLORS.secondary, font: "Arial Unicode MS" }}, new TextRun({{ text: path.shift, size: 22, color: COLORS.text_dark, font: "Arial Unicode MS" }}))] }}),
                new Paragraph({{ children: [new TextRun({{ text: '具体操作：', bold: true, size: 22, color: COLORS.success, font: "Arial Unicode MS" }}, new TextRun({{ text: path.operation, size: 22, color: COLORS.text_dark, font: "Arial Unicode MS" }}))] }})
            ] }})] }})
        ]
    }}));
    children.push(emptyLine());
}});
children.push(infoBox('最推荐升格方向', recommendedPath, 'FFF8DC'));
children.push(emptyLine());

// ── 十一、优化范文 ──
children.push(heading1('十一、优化范文'));
modelEssay.split('\\n').filter(line => line.trim()).forEach(line => {{
    children.push(new Paragraph({{
        children: [new TextRun({{ text: line, size: 22, color: COLORS.text_dark, font: "Arial Unicode MS" }})],
        spacing: {{ before: 80, after: 80 }},
        indent: {{ firstLine: 440 }}
    }});
}});
children.push(emptyLine());

children.push(heading2('分段对比讲解'));
comparisons.forEach(cmp => {{
    children.push(new Table({{
        width: {{ size: 9026, type: WidthType.DXA }},
        columnWidths: [9026],
        rows: [
            new TableRow({{ children: [new TableCell({{ borders: cellBorders(COLORS.secondary), shading: {{ fill: COLORS.secondary, type: ShadingType.CLEAR }}, margins: {{ top: 60, bottom: 60, left: 160, right: 160 }}, width: {{ size: 9026, type: WidthType.DXA }}, children: [new Paragraph({{ children: [new TextRun({{ text: cmp.section, bold: true, size: 22, color: COLORS.white, font: "Arial Unicode MS" }})] }})] }})] }}),
            new TableRow({{ children: [new TableCell({{ borders: cellBorders(COLORS.border), shading: {{ fill: COLORS.white, type: ShadingType.CLEAR }}, margins: {{ top: 100, bottom: 100, left: 200, right: 200 }}, width: {{ size: 9026, type: WidthType.DXA }}, children: [
                new Paragraph({{ children: [new TextRun({{ text: '立意提升：', bold: true, size: 21, color: COLORS.primary, font: "Arial Unicode MS" }}, new TextRun({{ text: cmp.theme, size: 21, color: COLORS.text_dark, font: "Arial Unicode MS" }}))] }}),
                new Paragraph({{ children: [new TextRun({{ text: '结构优化：', bold: true, size: 21, color: COLORS.secondary, font: "Arial Unicode MS" }}, new TextRun({{ text: cmp.structure, size: 21, color: COLORS.text_dark, font: "Arial Unicode MS" }}))] }}),
                new Paragraph({{ children: [new TextRun({{ text: '语言改进：', bold: true, size: 21, color: COLORS.success, font: "Arial Unicode MS" }}, new TextRun({{ text: cmp.language, size: 21, color: COLORS.text_dark, font: "Arial Unicode MS" }}))] }})
            ] }})] }})
        ]
    }}));
    children.push(emptyLine());
}});

// ── 组装文档 ──
const doc = new Document({{
    styles: {{
        default: {{ document: {{ run: {{ font: "Arial Unicode MS", size: 22, color: COLORS.text_dark }} }} }},
        paragraphStyles: [
            {{ id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
               run: {{ size: 36, bold: true, font: "Arial Unicode MS", color: COLORS.primary }},
               paragraph: {{ spacing: {{ before: 400, after: 200 }}, outlineLevel: 0,
                            border: {{ bottom: {{ style: BorderStyle.SINGLE, size: 6, color: COLORS.primary }} }} }} }},
            {{ id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
               run: {{ size: 26, bold: true, font: "Arial Unicode MS", color: COLORS.secondary }},
               paragraph: {{ spacing: {{ before: 240, after: 120 }}, outlineLevel: 1 }} }}
        ]
    }},
    sections: [{{
        properties: {{
            page: {{
                size: {{ width: 11906, height: 16838 }},
                margin: {{ top: 1440, right: 1440, bottom: 1440, left: 1440 }}
            }}
        }},
        children: children
    }}]
}});

Packer.toBuffer(doc).then(buf => {{
    fs.writeFileSync(`{output_path}`, buf);
    console.log('成功生成报告：{output_path}');
}}).catch(err => {{
    console.error('文档生成失败:', err);
    process.exit(1);
}});
"""
    return js


# ============================================================
# 纯Python PDF生成（备用方案，使用reportlab）
# ============================================================
def generate_pdf_directly(analysis_data, output_path, docx_path=None):
    """使用reportlab直接生成PDF（备用方案）"""
    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.units import cm
        from reportlab.lib import colors
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont

        # 尝试注册中文字体
        font_name = "Helvetica"
        for font_path in [
            "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
            "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
        ]:
            if os.path.exists(font_path):
                try:
                    pdfmetrics.registerFont(TTFont("ChineseFont", font_path))
                    font_name = "ChineseFont"
                    break
                except:
                    pass

        doc = SimpleDocTemplate(output_path, pagesize=A4,
                                leftMargin=2*cm, rightMargin=2*cm,
                                topMargin=2*cm, bottomMargin=2*cm)
        styles = getSampleStyleSheet()
        story = []

        title_style = ParagraphStyle('MyTitle', fontName=font_name, fontSize=20,
                                     textColor=colors.HexColor('#1A5276'), spaceAfter=12, alignment=1)
        h1_style = ParagraphStyle('MyH1', fontName=font_name, fontSize=14,
                                  textColor=colors.HexColor('#1A5276'), spaceBefore=18, spaceAfter=6)
        normal_style = ParagraphStyle('MyNormal', fontName=font_name, fontSize=10,
                                      textColor=colors.HexColor('#212121'), spaceAfter=6)

        story.append(Paragraph("中考作文批改报告", title_style))
        story.append(Spacer(1, 0.5*cm))
        story.append(Paragraph("（PDF版 - 详细内容请查看Word版报告）", normal_style))
        story.append(Spacer(1, 0.3*cm))

        if analysis_data:
            s1 = analysis_data.get("step1_scoring", {})
            score = s1.get("score", {})
            story.append(Paragraph(f"作文题目：《{analysis_data.get('title', '')}》", h1_style))
            story.append(Paragraph(f"总分：{score.get('total', 0)}/60分  档位：{score.get('grade', '')}", normal_style))
            story.append(Paragraph(f"总体评价：{s1.get('overall_comment', '')}", normal_style))
            story.append(Spacer(1, 0.3*cm))
            story.append(Paragraph("请查看Word版报告获取完整的批改内容。", normal_style))

        doc.build(story)
        return os.path.exists(output_path)
    except Exception as e:
        print(f"PDF生成失败: {e}")
        return False
