#!/usr/bin/env python3
"""
中考作文批改系统 - 命令行入口
用法：
  python3 run.py --provider claude --key YOUR_KEY --title "作文题目" --file essay.docx
  python3 run.py --json analysis.json  # 从已有JSON生成报告
"""
import argparse
import getpass
import json
import os
import sys
import subprocess
from pathlib import Path

def extract_text_from_docx(path: str) -> str:
    """从docx提取文本"""
    result = subprocess.run(
        ['pandoc', '--to', 'plain', path],
        capture_output=True, text=True
    )
    if result.returncode == 0:
        return result.stdout.strip()
    # 备用：python-docx
    try:
        from docx import Document
        doc = Document(path)
        return '\n'.join([p.text for p in doc.paragraphs if p.text.strip()])
    except Exception as e:
        raise RuntimeError(f"无法读取docx文件: {e}")

def generate_reports(analysis: dict, output_dir: str = '.') -> dict:
    """从分析结果生成Word和PDF报告"""
    from report_generator import generate_docx_report, generate_pdf_from_docx, generate_pdf_directly
    
    title = analysis.get('title', 'essay').replace('/', '_').replace('\\', '_')
    docx_path = os.path.join(output_dir, f"批改报告_{title}.docx")
    pdf_path = os.path.join(output_dir, f"批改报告_{title}.pdf")
    
    analysis['_output_path'] = docx_path
    
    print(f"\n📄 正在生成 Word 报告...")
    word_ok = generate_docx_report(analysis, docx_path)
    if word_ok:
        print(f"✅ Word 报告：{docx_path}")
    else:
        print(f"❌ Word 报告生成失败")
    
    print(f"\n📑 正在生成 PDF 报告...")
    if word_ok and os.path.exists(docx_path):
        pdf_ok = generate_pdf_from_docx(docx_path, pdf_path)
    else:
        pdf_ok = generate_pdf_directly(analysis, pdf_path)
    
    if pdf_ok:
        print(f"✅ PDF 报告：{pdf_path}")
    else:
        print(f"❌ PDF 报告生成失败")
    
    return {'word': docx_path if word_ok else None, 'pdf': pdf_path if pdf_ok else None}

def main():
    parser = argparse.ArgumentParser(description='中考作文批改系统')
    parser.add_argument('--provider', choices=['claude', 'gemini', 'deepseek', 'zhipu'], default='claude')
    parser.add_argument('--key', help='API Key（不推荐，可能进入 shell 历史；优先使用环境变量）')
    parser.add_argument('--title', help='作文题目')
    parser.add_argument('--file', help='作文文件（.docx 或 .txt）')
    parser.add_argument('--text', help='直接输入作文内容')
    parser.add_argument('--json', help='从已有JSON分析文件生成报告（跳过AI分析）')
    parser.add_argument('--output', default='.', help='输出目录（默认当前目录）')
    args = parser.parse_args()

    # 从JSON生成报告
    if args.json:
        with open(args.json, 'r', encoding='utf-8') as f:
            analysis = json.load(f)
        print(f"📂 加载分析文件：{args.json}")
        generate_reports(analysis, args.output)
        return

    # 读取作文内容
    essay = ''
    if args.file:
        ext = Path(args.file).suffix.lower()
        if ext == '.docx':
            essay = extract_text_from_docx(args.file)
        elif ext in ['.txt', '.md']:
            with open(args.file, 'r', encoding='utf-8') as f:
                essay = f.read()
        print(f"📖 已读取作文：{len(essay)} 字")
    elif args.text:
        essay = args.text

    if not essay:
        print("❌ 请提供作文内容（--file 或 --text）")
        sys.exit(1)
    if not args.title:
        print("❌ 请提供作文题目（--title）")
        sys.exit(1)
    api_key = args.key or os.getenv(f"{args.provider.upper()}_API_KEY") or os.getenv("API_KEY")
    if not api_key:
        api_key = getpass.getpass(f"请输入 {args.provider} API Key（输入内容不会显示）：").strip()
    if not api_key:
        print("❌ 请提供 API Key（可通过环境变量或交互式输入）")
        sys.exit(1)

    # 运行分析流水线
    sys.path.insert(0, os.path.dirname(__file__))
    from pipeline import LLMClient, EssayGraderPipeline

    client = LLMClient(args.provider, api_key)
    pipeline = EssayGraderPipeline(client)
    
    print(f"\n🚀 开始分析作文《{args.title}》（使用 {args.provider}）...")
    analysis = pipeline.run(args.title, essay)
    
    # 保存JSON
    json_path = os.path.join(args.output, f"analysis_{args.title}.json")
    with open(json_path, 'w', encoding='utf-8') as f:
        json.dump(analysis, f, ensure_ascii=False, indent=2)
    print(f"\n💾 分析数据已保存：{json_path}")
    
    # 生成报告
    generate_reports(analysis, args.output)
    
    # 打印评分摘要
    s1 = analysis.get('step1_scoring', {})
    score = s1.get('score', {})
    print(f"\n{'='*50}")
    print(f"📊 评分结果：{score.get('total', '--')}/60 · {score.get('grade', '')}")
    print(f"   中心与材料：{score.get('center_material', '--')}/25")
    print(f"   语言：{score.get('language', '--')}/25")  
    print(f"   思路与结构：{score.get('structure', '--')}/10")
    print(f"{'='*50}")
    print(f"\n💡 总体评价：{s1.get('overall_comment', '')[:100]}...")

if __name__ == '__main__':
    main()
