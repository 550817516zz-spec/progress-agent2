"""
学习/项目进度智能总结系统 V1.1
作者：[你的名字]
开发日期：2026-07-01
更新日期：2026-07-01

系统架构：多Agent协作流水线
- CollectorAgent（采集Agent）：整理和分类用户的零散输入记录
- AnalyzerAgent（分析Agent）：深度分析进展、问题与规律
- FormatterAgent（格式化Agent）：生成结构化报告并支持导出Word文档

新增功能（V1.1）：
- 历史报告持久化存储（JSON文件，程序重启不丢失）
- 历史报告列表查询接口（支持分页）
- 历史报告详情查询接口
- 历史报告删除接口
- 统计数据接口（总报告数、各周期分布）

技术栈：
- 后端框架：FastAPI
- AI接口：DeepSeek API（兼容OpenAI SDK）
- 文档生成：python-docx
- 数据持久化：JSON文件存储
- 前端：HTML5 + Vanilla JavaScript
"""

import os
import json
import logging
from datetime import datetime
from typing import Optional, List
from pathlib import Path

from fastapi import FastAPI, HTTPException, Query
from fastapi.staticfiles import StaticFiles
from fastapi.responses import FileResponse, StreamingResponse
from pydantic import BaseModel, Field
from openai import OpenAI
from dotenv import load_dotenv
from docx import Document as DocxDocument
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import io

# ============================================================
# 初始化配置
# ============================================================

load_dotenv()

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s"
)
logger = logging.getLogger("progress_agent")

DEEPSEEK_API_KEY = os.environ.get("DEEPSEEK_API_KEY", "")

deepseek_client = OpenAI(
    api_key=DEEPSEEK_API_KEY,
    base_url="https://api.deepseek.com"
)

app = FastAPI(
    title="个人进度智能总结系统",
    description="基于多Agent协作架构的学习/项目进度追踪与报告生成系统",
    version="1.1.0"
)


# ============================================================
# 持久化存储模块
# 将报告数据存储到本地 JSON 文件，程序重启后历史记录不丢失
# ============================================================

# 数据存储目录和文件路径
DATA_DIR = Path("data")
REPORTS_FILE = DATA_DIR / "reports.json"


def init_storage():
    """
    初始化本地存储目录和文件。
    如果 data 目录或 reports.json 不存在，自动创建。
    程序启动时调用一次。
    """
    DATA_DIR.mkdir(exist_ok=True)
    if not REPORTS_FILE.exists():
        REPORTS_FILE.write_text(
            json.dumps({"reports": []}, ensure_ascii=False, indent=2),
            encoding="utf-8"
        )
        logger.info("初始化存储文件：data/reports.json")


def load_reports() -> list:
    """
    从 JSON 文件加载所有历史报告。
    
    返回：
        报告列表，每条为 dict，包含 report_id、period、created_at、final_report 等字段
    """
    try:
        content = REPORTS_FILE.read_text(encoding="utf-8")
        data = json.loads(content)
        return data.get("reports", [])
    except Exception as e:
        logger.error(f"加载报告文件失败: {e}")
        return []


def save_report(report_data: dict):
    """
    将一条新报告追加保存到 JSON 文件。
    
    参数：
        report_data: 报告数据字典，包含完整的报告内容和元信息
    """
    try:
        reports = load_reports()
        reports.append(report_data)
        content = json.dumps({"reports": reports}, ensure_ascii=False, indent=2)
        REPORTS_FILE.write_text(content, encoding="utf-8")
        logger.info(f"报告已持久化存储：{report_data.get('report_id')}")
    except Exception as e:
        logger.error(f"保存报告失败: {e}")


def delete_report_by_id(report_id: str) -> bool:
    """
    根据 report_id 从 JSON 文件中删除指定报告。
    
    参数：
        report_id: 要删除的报告ID
    
    返回：
        True 表示删除成功，False 表示未找到该报告
    """
    try:
        reports = load_reports()
        original_count = len(reports)
        reports = [r for r in reports if r.get("report_id") != report_id]
        
        if len(reports) == original_count:
            return False  # 没找到，什么都没删
        
        content = json.dumps({"reports": reports}, ensure_ascii=False, indent=2)
        REPORTS_FILE.write_text(content, encoding="utf-8")
        logger.info(f"报告已删除：{report_id}")
        return True
    except Exception as e:
        logger.error(f"删除报告失败: {e}")
        return False


def get_report_by_id(report_id: str) -> Optional[dict]:
    """
    根据 report_id 查找单条报告。
    
    参数：
        report_id: 要查找的报告ID
    
    返回：
        找到则返回报告 dict，未找到返回 None
    """
    reports = load_reports()
    for r in reports:
        if r.get("report_id") == report_id:
            return r
    return None


# 启动时初始化存储
init_storage()

# 内存缓存（同时保留，用于导出Word时快速访问当次生成的报告）
report_cache: dict = {}


# ============================================================
# 数据模型（Pydantic）
# ============================================================

class SummarizeRequest(BaseModel):
    """用户发起总结请求的数据结构"""
    raw_notes: str = Field(..., description="用户输入的零散记录文本")
    period: str = Field(default="本周", description="报告周期：本周/今日/本月")
    author_name: str = Field(default="", description="报告作者姓名（可选）")


class AgentResult(BaseModel):
    """单个Agent执行结果"""
    agent_name: str
    status: str
    output: str
    elapsed_hint: str


class SummarizeResponse(BaseModel):
    """完整的多Agent执行结果"""
    collector_result: AgentResult
    analyzer_result: AgentResult
    formatter_result: AgentResult
    final_report: str
    report_id: str


class ExportRequest(BaseModel):
    """导出Word文档请求"""
    report_id: str
    author_name: str = Field(default="")
    period: str = Field(default="本周")


class ReportSummary(BaseModel):
    """报告列表中的摘要信息（不含完整内容）"""
    report_id: str
    period: str
    created_at: str
    author_name: str
    preview: str    # 报告前100字的预览


class ReportListResponse(BaseModel):
    """历史报告列表响应"""
    reports: List[ReportSummary]
    total: int
    page: int
    page_size: int


class StatsResponse(BaseModel):
    """统计数据响应"""
    total_reports: int
    period_distribution: dict
    latest_report_date: str
    this_month_count: int


# ============================================================
# Agent 核心类
# ============================================================

class BaseAgent:
    """
    所有Agent的基类。
    封装了调用DeepSeek API的通用逻辑，子类只需定义system_prompt和处理逻辑。
    """

    def __init__(self, name: str, system_prompt: str):
        """
        初始化Agent
        
        参数:
            name: Agent的名称，用于日志和前端展示
            system_prompt: 该Agent的系统提示词，决定了它的角色和行为
        """
        self.name = name
        self.system_prompt = system_prompt
        self.logger = logging.getLogger(f"agent.{name}")

    def call_llm(self, user_message: str, temperature: float = 0.7) -> str:
        """
        调用大语言模型接口
        
        参数:
            user_message: 发给模型的用户消息内容
            temperature: 生成温度，越高越有创意，越低越稳定
        
        返回:
            模型返回的文本内容
        """
        self.logger.info(f"[{self.name}] 开始调用 DeepSeek API")
        
        try:
            response = deepseek_client.chat.completions.create(
                model="deepseek-chat",
                messages=[
                    {"role": "system", "content": self.system_prompt},
                    {"role": "user", "content": user_message}
                ],
                temperature=temperature,
                max_tokens=2000
            )
            result = response.choices[0].message.content
            self.logger.info(f"[{self.name}] API调用成功，返回 {len(result)} 字符")
            return result
            
        except Exception as e:
            self.logger.error(f"[{self.name}] API调用失败: {str(e)}")
            raise

    def run(self, input_text: str) -> AgentResult:
        """子类必须实现此方法"""
        raise NotImplementedError("子类必须实现 run() 方法")


class CollectorAgent(BaseAgent):
    """
    采集Agent：负责整理和分类用户的零散输入记录
    
    职责：
    1. 识别记录中涉及的日期、项目、任务类型
    2. 对零散内容进行去重和归类
    3. 以结构化的JSON格式输出，供下游Agent使用
    """

    SYSTEM_PROMPT = """你是一个数据采集整理专家，负责处理用户的零散学习/工作记录。

你的任务是：
1. 仔细阅读用户输入的所有零散记录
2. 识别其中的日期信息（如"周一"、"3号"等）
3. 将记录按类型分类：代码开发、学习笔记、课程作业、遇到的问题、其他
4. 去除重复或冗余的内容
5. 以结构化JSON格式输出整理结果

输出格式必须是合法JSON，结构如下：
{
  "total_records": 记录条数,
  "date_range": "涉及的时间范围描述",
  "categories": {
    "开发任务": ["任务1", "任务2"],
    "学习内容": ["内容1"],
    "课程作业": ["作业1"],
    "遇到的问题": ["问题1"],
    "其他": ["其他1"]
  },
  "summary": "一句话概括这段时间的整体状态"
}

注意：只输出JSON，不要有任何多余的解释文字。"""

    def __init__(self):
        super().__init__(name="CollectorAgent", system_prompt=self.SYSTEM_PROMPT)

    def run(self, input_text: str) -> AgentResult:
        """
        执行采集和分类任务
        
        参数:
            input_text: 用户输入的原始零散记录
        
        返回:
            AgentResult，output字段为整理好的JSON字符串
        """
        self.logger.info("开始采集和分类原始记录")
        
        try:
            raw_output = self.call_llm(input_text, temperature=0.3)
            
            cleaned = raw_output.strip()
            if cleaned.startswith("```"):
                lines = cleaned.split("\n")
                cleaned = "\n".join(lines[1:-1])
            
            json.loads(cleaned)  # 验证JSON合法性
            
            return AgentResult(
                agent_name=self.name,
                status="success",
                output=cleaned,
                elapsed_hint="采集完成"
            )
            
        except json.JSONDecodeError:
            fallback = json.dumps({
                "total_records": 1,
                "date_range": "本周期",
                "categories": {
                    "开发任务": [],
                    "学习内容": [],
                    "课程作业": [],
                    "遇到的问题": [],
                    "其他": [input_text]
                },
                "summary": "记录已接收，等待分析"
            }, ensure_ascii=False)
            return AgentResult(
                agent_name=self.name,
                status="success",
                output=fallback,
                elapsed_hint="采集完成（降级模式）"
            )
            
        except Exception as e:
            return AgentResult(
                agent_name=self.name,
                status="error",
                output=str(e),
                elapsed_hint="采集失败"
            )


class AnalyzerAgent(BaseAgent):
    """
    分析Agent：对采集结果进行深度分析
    
    职责：
    1. 分析完成情况和效率
    2. 识别卡点和潜在风险
    3. 基于历史规律提出改进建议
    4. 生成结构化分析结论
    """

    SYSTEM_PROMPT = """你是一个擅长学习效率分析的专家顾问，负责分析大学生的学习/项目进度。

你会收到一份由采集Agent整理好的JSON格式记录摘要。

你的分析任务：
1. 评估这段时间的完成情况（完成了多少、质量如何）
2. 识别遇到的卡点和困难，分析可能的原因
3. 发现值得表扬的地方（哪怕是很小的进步）
4. 给出3条具体可行的改进建议
5. 预判下一步可能遇到的风险

输出格式要求：
- 用中文输出
- 分析要有深度，不要泛泛而谈
- 总长度控制在400字以内
- 按以下结构输出（使用这些标题）：

【完成情况评估】
...

【主要卡点分析】
...

【改进建议】
1. ...
2. ...
3. ...

【下周风险预判】
..."""

    def __init__(self):
        super().__init__(name="AnalyzerAgent", system_prompt=self.SYSTEM_PROMPT)

    def run(self, collected_json: str) -> AgentResult:
        """
        执行深度分析
        
        参数:
            collected_json: CollectorAgent输出的JSON字符串
        """
        self.logger.info("开始深度分析采集结果")
        
        try:
            analysis = self.call_llm(
                f"请分析以下学习/项目记录摘要：\n\n{collected_json}",
                temperature=0.6
            )
            return AgentResult(
                agent_name=self.name,
                status="success",
                output=analysis,
                elapsed_hint="分析完成"
            )
        except Exception as e:
            return AgentResult(
                agent_name=self.name,
                status="error",
                output=str(e),
                elapsed_hint="分析失败"
            )


class FormatterAgent(BaseAgent):
    """
    格式化Agent：将分析结果整合成完整的进度报告
    
    职责：
    1. 整合采集数据和分析结论
    2. 生成格式规范、易读的报告
    3. 报告结构包括：封面信息、本期完成事项、问题分析、下期计划
    4. 文字风格专业但不生硬
    """

    SYSTEM_PROMPT = """你是一个专业的报告撰写助手，负责将分析结果整合成格式规范的进度报告。

你会收到：
1. 采集Agent整理的结构化记录（JSON格式）
2. 分析Agent提供的深度分析结论

你需要生成一份完整的进度报告，格式如下（严格按照此结构）：

# 进度报告

## 一、本期完成事项

（根据采集数据，列出具体完成的任务，分点描述，每点1-2句话）

## 二、遇到的问题与卡点

（整合遇到的问题，说明影响和现状）

## 三、分析与反思

（基于分析Agent的结论，用自己的语言重新表述，要有个人视角）

## 四、下期计划

（根据当前进展，列出3-5条具体可执行的下期计划）

---
报告由进度总结Agent自动生成

要求：
- 中文输出
- 语气专业、真实，不要太客套
- 总字数在500-800字之间
- 不要输出JSON，直接输出报告正文"""

    def __init__(self):
        super().__init__(name="FormatterAgent", system_prompt=self.SYSTEM_PROMPT)

    def run(self, collected_json: str, analysis_text: str, period: str) -> AgentResult:
        """
        执行报告格式化
        
        参数:
            collected_json: CollectorAgent的输出
            analysis_text: AnalyzerAgent的输出
            period: 报告周期（本周/今日/本月）
        """
        self.logger.info("开始生成最终报告")
        
        combined_input = f"""报告周期：{period}

【采集Agent整理的记录】
{collected_json}

【分析Agent的分析结论】
{analysis_text}"""
        
        try:
            report = self.call_llm(combined_input, temperature=0.7)
            return AgentResult(
                agent_name=self.name,
                status="success",
                output=report,
                elapsed_hint="报告生成完成"
            )
        except Exception as e:
            return AgentResult(
                agent_name=self.name,
                status="error",
                output=str(e),
                elapsed_hint="报告生成失败"
            )


# ============================================================
# Agent 协调器（Pipeline 控制器）
# ============================================================

class AgentPipeline:
    """
    多Agent协作流水线控制器。
    
    负责按顺序调度三个Agent，并在它们之间传递数据。
    数据流：用户输入 → CollectorAgent → AnalyzerAgent → FormatterAgent → 最终报告
    """

    def __init__(self):
        self.collector = CollectorAgent()
        self.analyzer = AnalyzerAgent()
        self.formatter = FormatterAgent()
        self.logger = logging.getLogger("AgentPipeline")

    def run(self, raw_notes: str, period: str, author_name: str = "") -> SummarizeResponse:
        """
        执行完整的多Agent协作流程
        
        参数:
            raw_notes: 用户输入的原始零散记录
            period: 报告周期
            author_name: 作者姓名（可选）
        
        返回:
            SummarizeResponse，包含三个Agent的结果和最终报告
        """
        self.logger.info(f"启动多Agent流水线，周期：{period}")
        
        # 阶段1：采集与分类
        self.logger.info("=== 阶段1：CollectorAgent 运行中 ===")
        collector_result = self.collector.run(raw_notes)
        if collector_result.status == "error":
            raise HTTPException(status_code=500, detail=f"采集阶段失败: {collector_result.output}")
        
        # 阶段2：深度分析
        self.logger.info("=== 阶段2：AnalyzerAgent 运行中 ===")
        analyzer_result = self.analyzer.run(collector_result.output)
        if analyzer_result.status == "error":
            raise HTTPException(status_code=500, detail=f"分析阶段失败: {analyzer_result.output}")
        
        # 阶段3：格式化报告
        self.logger.info("=== 阶段3：FormatterAgent 运行中 ===")
        formatter_result = self.formatter.run(
            collected_json=collector_result.output,
            analysis_text=analyzer_result.output,
            period=period
        )
        if formatter_result.status == "error":
            raise HTTPException(status_code=500, detail=f"格式化阶段失败: {formatter_result.output}")
        
        # 生成唯一报告ID
        report_id = datetime.now().strftime("%Y%m%d_%H%M%S")
        
        # 构建完整报告数据
        report_data = {
            "report_id": report_id,
            "period": period,
            "author_name": author_name,
            "created_at": datetime.now().isoformat(),
            "final_report": formatter_result.output,
            "collector_output": collector_result.output,
            "analyzer_output": analyzer_result.output,
            "raw_notes": raw_notes
        }
        
        # 持久化到文件（重启不丢失）
        save_report(report_data)
        
        # 同时放入内存缓存（用于本次导出Word时快速访问）
        report_cache[report_id] = report_data
        
        self.logger.info(f"流水线执行完成，报告ID：{report_id}")
        
        return SummarizeResponse(
            collector_result=collector_result,
            analyzer_result=analyzer_result,
            formatter_result=formatter_result,
            final_report=formatter_result.output,
            report_id=report_id
        )


# ============================================================
# API 路由
# ============================================================

pipeline = AgentPipeline()


@app.get("/")
def index():
    """返回前端首页"""
    return FileResponse("static/index.html")


@app.get("/health")
def health_check():
    """健康检查接口"""
    return {
        "status": "ok",
        "version": "1.1.0",
        "api_key_configured": bool(DEEPSEEK_API_KEY),
        "total_reports": len(load_reports())
    }


@app.post("/api/summarize", response_model=SummarizeResponse)
def summarize(req: SummarizeRequest):
    """
    核心接口：触发多Agent流水线生成进度报告
    """
    if not DEEPSEEK_API_KEY:
        raise HTTPException(status_code=400, detail="未配置 API Key，请检查 .env 文件")
    if not req.raw_notes.strip():
        raise HTTPException(status_code=400, detail="输入内容不能为空")
    
    logger.info(f"收到总结请求，周期：{req.period}")
    return pipeline.run(raw_notes=req.raw_notes, period=req.period, author_name=req.author_name)


@app.get("/api/reports", response_model=ReportListResponse)
def list_reports(
    page: int = Query(default=1, ge=1, description="页码，从1开始"),
    page_size: int = Query(default=10, ge=1, le=50, description="每页条数")
):
    """
    获取历史报告列表（分页）
    
    返回摘要信息，不含完整报告内容。
    按创建时间倒序排列（最新的在最前面）。
    
    参数:
        page: 页码，从1开始
        page_size: 每页显示条数，最多50条
    """
    all_reports = load_reports()
    
    # 按时间倒序排列
    all_reports.sort(key=lambda x: x.get("created_at", ""), reverse=True)
    
    total = len(all_reports)
    
    # 计算分页范围
    start = (page - 1) * page_size
    end = start + page_size
    page_reports = all_reports[start:end]
    
    # 转换为摘要格式（不返回完整报告内容，减少数据量）
    summaries = []
    for r in page_reports:
        report_text = r.get("final_report", "")
        preview = report_text[:100].replace("\n", " ") + ("..." if len(report_text) > 100 else "")
        summaries.append(ReportSummary(
            report_id=r.get("report_id", ""),
            period=r.get("period", ""),
            created_at=r.get("created_at", ""),
            author_name=r.get("author_name", ""),
            preview=preview
        ))
    
    return ReportListResponse(
        reports=summaries,
        total=total,
        page=page,
        page_size=page_size
    )


@app.get("/api/reports/{report_id}")
def get_report(report_id: str):
    """
    获取单条历史报告的完整内容
    
    参数:
        report_id: 报告的唯一ID（格式：YYYYMMDD_HHMMSS）
    
    返回:
        完整报告数据，包括报告正文、作者、生成时间等
    """
    # 先查内存缓存（当次生成的报告）
    if report_id in report_cache:
        return report_cache[report_id]
    
    # 再查持久化文件
    report = get_report_by_id(report_id)
    if not report:
        raise HTTPException(status_code=404, detail=f"报告 {report_id} 不存在")
    
    return report


@app.delete("/api/reports/{report_id}")
def delete_report(report_id: str):
    """
    删除指定报告
    
    参数:
        report_id: 要删除的报告ID
    
    返回:
        删除结果
    """
    # 同时从内存缓存和文件中删除
    report_cache.pop(report_id, None)
    
    success = delete_report_by_id(report_id)
    if not success:
        raise HTTPException(status_code=404, detail=f"报告 {report_id} 不存在")
    
    return {"message": f"报告 {report_id} 已删除", "success": True}


@app.get("/api/stats", response_model=StatsResponse)
def get_stats():
    """
    获取统计数据
    
    返回：
    - 总报告数
    - 各周期（本周/今日/本月）的报告数量分布
    - 最近一次报告的生成日期
    - 本月生成的报告数量
    """
    all_reports = load_reports()
    total = len(all_reports)
    
    # 统计各周期分布
    period_dist = {}
    for r in all_reports:
        p = r.get("period", "未知")
        period_dist[p] = period_dist.get(p, 0) + 1
    
    # 最近报告日期
    latest_date = ""
    if all_reports:
        sorted_reports = sorted(all_reports, key=lambda x: x.get("created_at", ""), reverse=True)
        latest_raw = sorted_reports[0].get("created_at", "")
        if latest_raw:
            try:
                dt = datetime.fromisoformat(latest_raw)
                latest_date = dt.strftime("%Y年%m月%d日 %H:%M")
            except Exception:
                latest_date = latest_raw
    
    # 本月报告数
    current_month = datetime.now().strftime("%Y-%m")
    this_month_count = sum(
        1 for r in all_reports
        if r.get("created_at", "").startswith(current_month)
    )
    
    return StatsResponse(
        total_reports=total,
        period_distribution=period_dist,
        latest_report_date=latest_date,
        this_month_count=this_month_count
    )


@app.post("/api/export/word")
def export_word(req: ExportRequest):
    """
    导出Word文档
    
    根据 report_id 从缓存或文件中获取报告，生成 .docx 文件返回给浏览器下载。
    """
    # 先查内存，再查文件
    cached = report_cache.get(req.report_id) or get_report_by_id(req.report_id)
    
    if not cached:
        raise HTTPException(status_code=404, detail=f"报告 {req.report_id} 不存在")
    
    report_text = cached.get("final_report", "")
    period = cached.get("period", req.period)
    author_name = req.author_name or cached.get("author_name", "")
    
    logger.info(f"开始导出Word文档，报告ID：{req.report_id}")
    
    # 创建Word文档
    doc = DocxDocument()
    
    # 封面：标题
    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title_para.add_run(f"{period}进度报告")
    title_run.bold = True
    title_run.font.size = Pt(18)
    title_run.font.color.rgb = RGBColor(0x2B, 0x26, 0x20)
    
    # 封面：作者和日期
    meta_para = doc.add_paragraph()
    meta_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    author_text = author_name if author_name else "个人"
    meta_run = meta_para.add_run(
        f"作者：{author_text}　　生成日期：{datetime.now().strftime('%Y年%m月%d日')}"
    )
    meta_run.font.size = Pt(10)
    meta_run.font.color.rgb = RGBColor(0x6B, 0x62, 0x56)
    
    doc.add_paragraph()
    
    # 正文：解析Markdown格式写入
    for line in report_text.split("\n"):
        line = line.strip()
        if not line:
            doc.add_paragraph()
            continue
        if line.startswith("# "):
            h = doc.add_heading(line[2:], level=1)
            if h.runs:
                h.runs[0].font.color.rgb = RGBColor(0x2B, 0x26, 0x20)
        elif line.startswith("## "):
            h = doc.add_heading(line[3:], level=2)
            if h.runs:
                h.runs[0].font.color.rgb = RGBColor(0x8A, 0x5A, 0x44)
        elif line.startswith("---"):
            doc.add_paragraph()
        else:
            p = doc.add_paragraph()
            run = p.add_run(line)
            run.font.size = Pt(11)
    
    # 写入内存缓冲区
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    
    filename = f"report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
    logger.info(f"Word文档生成完成：{filename}")
    
    return StreamingResponse(
        buffer,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f"attachment; filename={filename}"}
    )


# 挂载静态文件目录
app.mount("/static", StaticFiles(directory="static"), name="static")
