from typing import Literal

from pydantic import BaseModel, Field, model_validator


归因状态 = Literal["已归因", "仅关联", "暂不可归因"]
支持程度 = Literal["数据支持", "部分支持", "暂未验证"]


class CapabilityAudit(BaseModel):
    capability: str
    status: Literal["可分析", "部分可分析", "不可分析"]
    missing_fields: list[str] = Field(default_factory=list)
    impact: str


class MetricCard(BaseModel):
    id: str
    name: str
    value: float
    display_value: str
    benchmark_label: str
    benchmark_value: float | None = None
    display_benchmark: str
    change_value: float | None = None
    change_rate: float | None = None
    display_change: str
    direction: Literal["上升", "下降", "持平", "无可比基准"]
    business_meaning: str
    attribution: 归因状态


class Diagnosis(BaseModel):
    direction: str
    explanation: str
    support: 支持程度
    validation_need: str


class Conclusion(BaseModel):
    id: str
    subtitle: str
    finding: str
    importance: str
    metric_ids: list[str]
    diagnoses: list[Diagnosis]
    confidence: Literal["高", "中", "低"]
    limitations: list[str] = Field(default_factory=list)


class InsightItem(BaseModel):
    id: str
    title: str
    observation: str
    evidence: list[str]
    analysis: str
    business_impact: str
    recommendation: str
    action_condition: str
    priority: Literal["高", "中", "低"]
    attribution: 归因状态
    review_status: Literal["等待人工审核"] = "等待人工审核"
    limitations: list[str] = Field(default_factory=list)


class InsightsOutput(BaseModel):
    insights: list[InsightItem] = Field(min_length=3, max_length=6)


class Annotation(BaseModel):
    index: int
    label: str


class ChartSpec(BaseModel):
    id: str
    chart_type: Literal["bar", "dual_axis", "trend_line", "scatter", "funnel", "stacked_bar", "heatmap"]
    title: str
    subtitle: str
    unit: str
    labels: list[str]
    series: dict[str, list[float]]
    annotations: list[Annotation] = Field(default_factory=list)
    takeaway: str
    source_note: str
    table_columns: list[str]
    table_rows: list[list[str | float]]

    @model_validator(mode="after")
    def validate_chart_data(self):
        if not self.labels or not self.series:
            raise ValueError("图表必须包含标签和数据系列。")
        expected = len(self.labels)
        if any(len(values) != expected for values in self.series.values()):
            raise ValueError("每个数据系列的长度必须与 labels 一致。")
        if self.chart_type == "scatter" and len(self.series) != 2:
            raise ValueError("散点图必须且只能包含 X、Y 两个数据系列。")
        if self.chart_type == "dual_axis" and len(self.series) != 2:
            raise ValueError("双轴图必须且只能包含两个数据系列。")
        if self.chart_type == "stacked_bar" and len(self.series) < 2:
            raise ValueError("堆叠柱状图至少需要两个构成系列。")
        if any(a.index < 0 or a.index >= expected for a in self.annotations):
            raise ValueError("图表标注索引超出 labels 范围。")
        if any(len(row) != len(self.table_columns) for row in self.table_rows):
            raise ValueError("表格每行字段数必须与 table_columns 一致。")
        if len(self.table_rows) == expected and [str(row[0]) for row in self.table_rows] != [str(label) for label in self.labels]:
            raise ValueError("图表 labels 必须与右侧表格首列保持相同顺序。")
        return self


class ChartsOutput(BaseModel):
    charts: list[ChartSpec] = Field(min_length=4, max_length=6)


class ReportSection(BaseModel):
    id: str
    sequence: int = Field(ge=1, le=6)
    theme: str
    business_question: str
    conclusion_id: str
    key_data: list[str] = Field(min_length=2, max_length=5)
    chart_ids: list[str] = Field(min_length=1, max_length=2)
    chart_explanation: str
    layers_or_cases: list[str] = Field(min_length=1, max_length=4)
    boundaries: list[str] = Field(min_length=1, max_length=4)


class ReviewPackage(BaseModel):
    status: Literal["draft"] = "draft"
    period: str
    capabilities: list[CapabilityAudit]
    metric_cards: list[MetricCard]
    conclusions: list[Conclusion]
    charts: list[ChartSpec] = Field(min_length=4, max_length=6)
    sections: list[ReportSection] = Field(min_length=3, max_length=6)
    open_questions: list[dict[str, str | list[str]]]
    notes: list[str]

    @model_validator(mode="after")
    def validate_references(self):
        card_ids = [card.id for card in self.metric_cards]
        conclusion_ids = [conclusion.id for conclusion in self.conclusions]
        chart_ids = [chart.id for chart in self.charts]
        for label, values in [("指标卡", card_ids), ("结论", conclusion_ids), ("图表", chart_ids)]:
            if len(values) != len(set(values)):
                raise ValueError(f"{label} ID 不得重复。")
        unknown = {metric_id for conclusion in self.conclusions for metric_id in conclusion.metric_ids} - set(card_ids)
        if unknown:
            raise ValueError(f"结论引用了不存在的指标卡：{', '.join(sorted(unknown))}")
        referenced = {metric_id for conclusion in self.conclusions for metric_id in conclusion.metric_ids}
        orphaned = set(card_ids) - referenced
        if orphaned:
            raise ValueError(f"指标卡未被任何结论引用：{', '.join(sorted(orphaned))}")
        section_ids = [section.id for section in self.sections]
        sequences = [section.sequence for section in self.sections]
        if len(section_ids) != len(set(section_ids)) or len(sequences) != len(set(sequences)):
            raise ValueError("报告章节 ID 和顺序不得重复。")
        if sequences != sorted(sequences):
            raise ValueError("报告章节必须按 sequence 升序排列。")
        unknown_conclusions = {section.conclusion_id for section in self.sections} - set(conclusion_ids)
        unknown_charts = {chart_id for section in self.sections for chart_id in section.chart_ids} - set(chart_ids)
        if unknown_conclusions:
            raise ValueError(f"章节引用了不存在的结论：{', '.join(sorted(unknown_conclusions))}")
        if unknown_charts:
            raise ValueError(f"章节引用了不存在的图表：{', '.join(sorted(unknown_charts))}")
        if {section.conclusion_id for section in self.sections} != set(conclusion_ids):
            raise ValueError("每条候选结论必须且只能对应一个详细分析章节。")
        return self


class Approval(BaseModel):
    status: Literal["approved"]
    approved_conclusion_ids: list[str]
    resolved_questions: dict[str, str]
    edits: dict[str, dict[str, str]] = Field(default_factory=dict)
