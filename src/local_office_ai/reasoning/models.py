"""Reasoning output with explicit fact / inference separation."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Iterable

from local_office_ai.quality.evidence import (
    CLAIM_TYPE_FA,
    FACT_CALCULATED,
    FACT_OBSERVED,
    HYPOTHESIS,
    INTERPRETATION,
    RECOMMENDATION,
    UNKNOWN,
    EvidenceClaim,
)

OUTPUT_TYPES = (FACT_OBSERVED, FACT_CALCULATED, INTERPRETATION, HYPOTHESIS, RECOMMENDATION, UNKNOWN)

OUTPUT_TYPE_FA = dict(CLAIM_TYPE_FA)

QWEN_ROLES = (
    ("understand_request", "فهم هدف درخواست"),
    ("semantic_interpretation", "تفسیر معنایی اطلاعات"),
    ("column_matching", "تطبیق ستون‌های متفاوت"),
    ("source_relationship", "شناسایی ارتباط بین منابع"),
    ("pattern_analysis", "تحلیل الگوهای داده"),
    ("trend_review", "بررسی روندهای زمانی"),
    ("conflict_detection", "تشخیص تناقض‌ها"),
    ("anomaly_identification", "شناسایی نقاط غیرعادی"),
    ("hypothesis_drafting", "تدوین فرضیه‌های قابل بررسی"),
    ("statistical_interpretation", "تفسیر شاخص‌های آماری"),
    ("indicator_relationship", "تحلیل ارتباط بین شاخص‌ها"),
    ("limitation_assessment", "ارزیابی محدودیت نتیجه‌گیری"),
    ("management_action", "پیشنهاد اقدام مدیریتی"),
    ("professional_summary", "تدوین جمع‌بندی تخصصی"),
)


@dataclass
class ReasoningStatement:
    statement_id: str
    text: str
    statement_type: str
    claim_ids: list[str] = field(default_factory=list)
    qwen_request_id: str = ""
    validation: str = "PASS"
    confidence: float = 1.0
    limitations: list[str] = field(default_factory=list)

    @property
    def type_label(self) -> str:
        return OUTPUT_TYPE_FA.get(self.statement_type, self.statement_type)

    def to_dict(self) -> dict[str, Any]:
        return {
            "statement_id": self.statement_id,
            "text": self.text,
            "statement_type": self.statement_type,
            "type_label": self.type_label,
            "claim_ids": list(self.claim_ids),
            "qwen_request_id": self.qwen_request_id,
            "validation": self.validation,
            "confidence": round(self.confidence, 3),
            "limitations": list(self.limitations),
        }


@dataclass
class ManagementRecommendation:
    recommendation_id: str
    problem: str
    evidence: str
    analysis: str
    action: str
    responsible_unit: str = "واحد مسئول مشخص نشده است"
    success_metric: str = ""
    claim_ids: list[str] = field(default_factory=list)
    evidence_status: str = "needs_data"
    confidence: float = 0.5
    limitations: list[str] = field(default_factory=list)

    @property
    def backed_by_data(self) -> bool:
        return bool(self.claim_ids) and self.evidence_status == "backed"

    def to_dict(self) -> dict[str, Any]:
        return {
            "recommendation_id": self.recommendation_id,
            "problem": self.problem,
            "evidence": self.evidence,
            "analysis": self.analysis,
            "action": self.action,
            "responsible_unit": self.responsible_unit,
            "success_metric": self.success_metric,
            "claim_ids": list(self.claim_ids),
            "evidence_status": self.evidence_status,
            "backed_by_data": self.backed_by_data,
            "confidence": round(self.confidence, 3),
            "limitations": list(self.limitations),
        }


@dataclass
class QwenRoleUsage:
    role: str
    label: str
    requested: bool = False
    used: bool = False
    request_ids: list[str] = field(default_factory=list)
    contribution: str = ""
    status: str = "not_requested"

    def to_dict(self) -> dict[str, Any]:
        return {
            "role": self.role,
            "label": self.label,
            "requested": self.requested,
            "used": self.used,
            "request_ids": list(self.request_ids),
            "contribution": self.contribution,
            "status": self.status,
        }


@dataclass
class ReasoningOutput:
    observed_facts: list[ReasoningStatement] = field(default_factory=list)
    calculated_facts: list[ReasoningStatement] = field(default_factory=list)
    supported_interpretations: list[ReasoningStatement] = field(default_factory=list)
    hypotheses: list[ReasoningStatement] = field(default_factory=list)
    recommendations: list[ManagementRecommendation] = field(default_factory=list)
    unknowns: list[ReasoningStatement] = field(default_factory=list)
    limitations: list[str] = field(default_factory=list)
    causal_request: bool = False
    causal_answer: str = ""
    qwen_roles: list[QwenRoleUsage] = field(default_factory=list)
    model_calls: list[dict[str, Any]] = field(default_factory=list)
    evidence_status: str = "PASS"
    warnings: list[str] = field(default_factory=list)

    @property
    def statements(self) -> list[ReasoningStatement]:
        return [
            *self.observed_facts,
            *self.calculated_facts,
            *self.supported_interpretations,
            *self.hypotheses,
            *self.unknowns,
        ]

    def by_type(self) -> dict[str, list[ReasoningStatement]]:
        return {
            FACT_OBSERVED: self.observed_facts,
            FACT_CALCULATED: self.calculated_facts,
            INTERPRETATION: self.supported_interpretations,
            HYPOTHESIS: self.hypotheses,
            UNKNOWN: self.unknowns,
        }

    def to_dict(self) -> dict[str, Any]:
        return {
            "evidence_status": self.evidence_status,
            "counts": {
                "observed_facts": len(self.observed_facts),
                "calculated_facts": len(self.calculated_facts),
                "supported_interpretations": len(self.supported_interpretations),
                "hypotheses": len(self.hypotheses),
                "recommendations": len(self.recommendations),
                "unknowns": len(self.unknowns),
            },
            "observed_facts": [item.to_dict() for item in self.observed_facts],
            "calculated_facts": [item.to_dict() for item in self.calculated_facts],
            "supported_interpretations": [item.to_dict() for item in self.supported_interpretations],
            "hypotheses": [item.to_dict() for item in self.hypotheses],
            "recommendations": [item.to_dict() for item in self.recommendations],
            "unknowns": [item.to_dict() for item in self.unknowns],
            "limitations": list(self.limitations),
            "causal_request": self.causal_request,
            "causal_answer": self.causal_answer,
            "qwen_roles": [item.to_dict() for item in self.qwen_roles],
            "model_calls": list(self.model_calls),
            "warnings": list(self.warnings),
        }
