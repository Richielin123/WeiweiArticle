"""
中考作文批改系统 - 主流水线
架构：串行流水线，每步将关键结论传递给下一步，确保建议前后一致
"""
import json
import re
import time
import requests
from typing import Optional
from prompts import (
    SYSTEM_BASE, STEP1_SCORING, STEP2_STRENGTHS, STEP3_THEME_ANALYSIS,
    STEP4_PARAGRAPH, STEP5_STRUCTURE, STEP6_RELEVANCE, STEP7_MATERIAL,
    STEP8_LANGUAGE, STEP9_EMOTION, STEP10_THEME_UPGRADE, STEP11_MODEL_ESSAY
)


# ============================================================
# API 客户端（支持 Claude / Gemini / DeepSeek / 智谱）
# ============================================================
class LLMClient:
    def __init__(self, provider: str, api_key: str):
        self.provider = provider.lower()
        self.api_key = api_key

    def call(self, system: str, user: str, max_tokens: int = 3000) -> str:
        """统一调用接口，返回文本内容"""
        if self.provider == "claude":
            return self._call_claude(system, user, max_tokens)
        elif self.provider == "gemini":
            return self._call_gemini(system, user, max_tokens)
        elif self.provider == "deepseek":
            return self._call_deepseek(system, user, max_tokens)
        elif self.provider == "zhipu":
            return self._call_zhipu(system, user, max_tokens)
        else:
            raise ValueError(f"不支持的API提供商: {self.provider}")

    def _call_claude(self, system: str, user: str, max_tokens: int) -> str:
        url = "https://api.anthropic.com/v1/messages"
        headers = {
            "x-api-key": self.api_key,
            "anthropic-version": "2023-06-01",
            "content-type": "application/json"
        }
        payload = {
            "model": "claude-opus-4-5",
            "max_tokens": max_tokens,
            "system": system,
            "messages": [{"role": "user", "content": user}]
        }
        resp = requests.post(url, headers=headers, json=payload, timeout=120)
        resp.raise_for_status()
        return resp.json()["content"][0]["text"]

    def _call_gemini(self, system: str, user: str, max_tokens: int) -> str:
        model = "gemini-2.0-flash"
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={self.api_key}"
        payload = {
            "system_instruction": {"parts": [{"text": system}]},
            "contents": [{"parts": [{"text": user}]}],
            "generationConfig": {"maxOutputTokens": max_tokens, "temperature": 0.7}
        }
        resp = requests.post(url, json=payload, timeout=120)
        resp.raise_for_status()
        return resp.json()["candidates"][0]["content"]["parts"][0]["text"]

    def _call_deepseek(self, system: str, user: str, max_tokens: int) -> str:
        url = "https://api.deepseek.com/chat/completions"
        headers = {
            "Authorization": f"Bearer {self.api_key}",
            "Content-Type": "application/json"
        }
        payload = {
            "model": "deepseek-chat",
            "max_tokens": max_tokens,
            "messages": [
                {"role": "system", "content": system},
                {"role": "user", "content": user}
            ]
        }
        resp = requests.post(url, headers=headers, json=payload, timeout=120)
        resp.raise_for_status()
        return resp.json()["choices"][0]["message"]["content"]

    def _call_zhipu(self, system: str, user: str, max_tokens: int) -> str:
        url = "https://open.bigmodel.cn/api/paas/v4/chat/completions"
        headers = {
            "Authorization": f"Bearer {self.api_key}",
            "Content-Type": "application/json"
        }
        payload = {
            "model": "glm-4-plus",
            "max_tokens": max_tokens,
            "messages": [
                {"role": "system", "content": system},
                {"role": "user", "content": user}
            ]
        }
        resp = requests.post(url, headers=headers, json=payload, timeout=120)
        resp.raise_for_status()
        return resp.json()["choices"][0]["message"]["content"]


# ============================================================
# JSON 解析工具
# ============================================================
def parse_json_response(text: str) -> dict:
    """从LLM响应中提取JSON，处理markdown代码块"""
    # 清除markdown代码块
    text = re.sub(r'```json\s*', '', text)
    text = re.sub(r'```\s*', '', text)
    text = text.strip()
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        # 尝试找到第一个{到最后一个}
        start = text.find('{')
        end = text.rfind('}')
        if start != -1 and end != -1:
            try:
                return json.loads(text[start:end+1])
            except:
                pass
        print(f"⚠️  JSON解析失败，返回原始文本")
        return {"raw_text": text, "parse_error": True}


# ============================================================
# 核心流水线
# ============================================================
class EssayGraderPipeline:
    def __init__(self, client: LLMClient, progress_callback=None):
        self.client = client
        self.progress_callback = progress_callback  # 用于进度回调
        self.results = {}  # 存储所有步骤结果

    def _update_progress(self, step: int, total: int, message: str):
        if self.progress_callback:
            self.progress_callback(step, total, message)
        else:
            print(f"[{step}/{total}] {message}")

    def _call_step(self, step_name: str, prompt: str) -> dict:
        """执行单个步骤，带重试"""
        for attempt in range(2):
            try:
                raw = self.client.call(SYSTEM_BASE, prompt)
                result = parse_json_response(raw)
                self.results[step_name] = result
                return result
            except Exception as e:
                if attempt == 0:
                    print(f"  重试 {step_name}...")
                    time.sleep(2)
                else:
                    print(f"  ❌ {step_name} 失败: {e}")
                    return {"error": str(e)}

    def run(self, title: str, essay: str) -> dict:
        """
        执行完整流水线。
        关键设计：每一步都从前面步骤提取关键结论作为上下文输入。
        """
        TOTAL = 11

        # ── 步骤1：评分诊断（所有后续步骤的"锚点"） ──
        self._update_progress(1, TOTAL, "正在进行总体评分...")
        step1 = self._call_step("scoring", STEP1_SCORING.format(
            title=title, essay=essay
        ))
        d = step1.get("core_diagnosis", {})
        s = step1.get("score", {})

        # ── 步骤2：亮点发现 ──
        self._update_progress(2, TOTAL, "正在发现作文亮点...")
        diagnosis_summary = (
            f"最大优点：{d.get('biggest_strength', '')}；"
            f"最主要问题：{d.get('biggest_weakness', '')}；"
            f"切题程度：{d.get('theme_alignment', '')}；"
            f"情感真挚度：{d.get('emotion_authenticity', '')}；"
            f"语言水平：{d.get('language_level', '')}；"
            f"结构质量：{d.get('structure_quality', '')}"
        )
        step2 = self._call_step("strengths", STEP2_STRENGTHS.format(
            diagnosis_summary=diagnosis_summary,
            title=title, essay=essay
        ))

        # ── 步骤3：审题分析 ──
        self._update_progress(3, TOTAL, "正在分析审题情况...")
        step3 = self._call_step("theme_analysis", STEP3_THEME_ANALYSIS.format(
            theme_alignment=d.get("theme_alignment", ""),
            biggest_weakness=d.get("biggest_weakness", ""),
            title=title, essay=essay
        ))

        # ── 步骤4：段落剖析 ──
        self._update_progress(4, TOTAL, "正在逐段剖析结构...")
        step4 = self._call_step("paragraph", STEP4_PARAGRAPH.format(
            structure_quality=d.get("structure_quality", ""),
            biggest_weakness=d.get("biggest_weakness", ""),
            title=title, essay=essay
        ))

        # ── 步骤5：思路结构调整（引用步骤4的段落诊断） ──
        self._update_progress(5, TOTAL, "正在生成结构调整方案...")
        paras = step4.get("paragraphs", [])
        paragraph_diagnosis = "; ".join([
            f"第{p.get('paragraph_num', i+1)}段（{p.get('function', '')}）：{p.get('suggestion', '')}"
            for i, p in enumerate(paras[:6])  # 取前6段避免太长
        ])
        step5 = self._call_step("structure", STEP5_STRUCTURE.format(
            paragraph_diagnosis=paragraph_diagnosis,
            structure_diagnosis=step4.get("overall_structure_diagnosis", ""),
            title=title, essay=essay
        ))

        # ── 步骤6：切题深度诊断（引用步骤3的审题分析） ──
        self._update_progress(6, TOTAL, "正在诊断切题情况...")
        step6 = self._call_step("relevance", STEP6_RELEVANCE.format(
            theme_alignment=d.get("theme_alignment", ""),
            theme_diagnosis=step3.get("student_essay_assessment", ""),
            biggest_weakness=d.get("biggest_weakness", ""),
            title=title, essay=essay
        ))

        # ── 步骤7：选材与细节 ──
        self._update_progress(7, TOTAL, "正在分析选材与细节...")
        step7 = self._call_step("material", STEP7_MATERIAL.format(
            emotion_authenticity=d.get("emotion_authenticity", ""),
            biggest_strength=d.get("biggest_strength", ""),
            biggest_weakness=d.get("biggest_weakness", ""),
            title=title, essay=essay
        ))

        # ── 步骤8：语言精炼 ──
        self._update_progress(8, TOTAL, "正在分析语言表达...")
        step8 = self._call_step("language", STEP8_LANGUAGE.format(
            language_level=d.get("language_level", ""),
            language_score=s.get("language", 0),
            title=title, essay=essay
        ))

        # ── 步骤9：情感真挚（引用步骤7的选材判断） ──
        self._update_progress(9, TOTAL, "正在分析情感表达...")
        ma = step7.get("material_assessment", {})
        step9 = self._call_step("emotion", STEP9_EMOTION.format(
            emotion_authenticity=d.get("emotion_authenticity", ""),
            material_appropriate=f"{'恰当' if ma.get('is_appropriate') else '有待改进'}（{ma.get('reason', '')}）",
            biggest_strength=d.get("biggest_strength", ""),
            title=title, essay=essay
        ))

        # ── 步骤10：立意升格（综合所有分析） ──
        self._update_progress(10, TOTAL, "正在提供立意升格方向...")
        current_level = f"{s.get('grade', '')}，总分{s.get('total', 0)}分"
        step10 = self._call_step("theme_upgrade", STEP10_THEME_UPGRADE.format(
            current_level=current_level,
            biggest_strength=d.get("biggest_strength", ""),
            biggest_weakness=d.get("biggest_weakness", ""),
            emotion_authenticity=d.get("emotion_authenticity", ""),
            title=title, essay=essay
        ))

        # ── 步骤11：范文（整合所有步骤关键建议） ──
        self._update_progress(11, TOTAL, "正在撰写优化范文...")
        adjustments = step5.get("adjustments", [{}])
        conciseness = step8.get("conciseness_issues", [{}])
        emotion_gaps = step9.get("emotion_gaps", [{}])
        upgrade_paths = step10.get("upgrade_paths", [{}])

        structure_key = step5.get("priority_suggestion", "")
        language_key = conciseness[0].get("improvement", "") if conciseness else ""
        emotion_key = step9.get("emotion_arc", "")
        theme_upgrade_key = step10.get("recommended_path", "")

        step11 = self._call_step("model_essay", STEP11_MODEL_ESSAY.format(
            structure_key=structure_key,
            language_key=language_key,
            emotion_key=emotion_key,
            theme_upgrade_key=theme_upgrade_key,
            title=title, essay=essay
        ))

        self._update_progress(11, TOTAL, "✅ 分析完成！")

        return {
            "title": title,
            "essay": essay,
            "step1_scoring": step1,
            "step2_strengths": step2,
            "step3_theme_analysis": step3,
            "step4_paragraph": step4,
            "step5_structure": step5,
            "step6_relevance": step6,
            "step7_material": step7,
            "step8_language": step8,
            "step9_emotion": step9,
            "step10_theme_upgrade": step10,
            "step11_model_essay": step11,
        }
