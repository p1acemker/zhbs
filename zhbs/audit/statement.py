"""Evidence lookup helpers for statement audit."""

from __future__ import annotations

from typing import Any, Dict, List, Tuple

from zhbs.audit.models import AuditFinding
from zhbs.audit.template import AuditTemplate, PricingRule, RequiredClauseRule, RiskStatementRule, StandardStatementRule
from zhbs.document.models import Block, DocumentIR


class EvidenceFinder:
    """Find simple text evidence in document blocks."""

    def __init__(self, document: DocumentIR) -> None:
        self.document = document

    def find_by_keywords(self, keywords: List[str], limit: int = 3) -> List[Dict[str, Any]]:
        if limit <= 0:
            return []
        return self._find_matches(keywords, limit=limit)

    def find_by_section_hint(self, section_hint: str, limit: int = 3) -> List[Dict[str, Any]]:
        if limit <= 0 or not section_hint:
            return []
        matches: List[Dict[str, Any]] = []
        for block in self.document.blocks:
            heading = str(block.metadata.get("title", ""))
            if section_hint in heading or section_hint in block.text:
                matches.append(self._evidence(block, section_hint))
                if len(matches) >= limit:
                    break
        return matches

    def find_by_patterns(self, patterns: List[str], limit: int = 3) -> List[Dict[str, Any]]:
        if limit <= 0:
            return []
        return self._find_matches(patterns, limit=limit)

    def _find_matches(self, needles: List[str], *, limit: int) -> List[Dict[str, Any]]:
        matches: List[Dict[str, Any]] = []
        for block in self.document.blocks:
            for needle in needles:
                if needle and needle in block.text:
                    matches.append(self._evidence(block, needle))
                    break
            if len(matches) >= limit:
                break
        return matches

    def _evidence(self, block: Block, matched: str) -> Dict[str, Any]:
        return {
            "source": self.document.source_path,
            "block_id": block.block_id,
            "page_or_section": block.page_or_section,
            "heading": str(block.metadata.get("title", "")),
            "text": _clip_text(block.text, matched),
            "matched": matched,
            "kind": block.kind,
        }


def _clip_text(text: str, matched: str = "") -> str:
    compacted = " ".join(str(text or "").split())
    if len(compacted) <= 500:
        return compacted

    if matched and matched in compacted:
        match_start = compacted.find(matched)
        match_end = match_start + len(matched)
        prefix_needed = match_start > 0
        suffix_needed = match_end < len(compacted)
        marker_length = (3 if prefix_needed else 0) + (3 if suffix_needed else 0)
        body_length = 500 - marker_length
        before_match = max(0, (body_length - len(matched)) // 2)
        start = max(0, match_start - before_match)
        end = start + body_length
        if end < match_end:
            end = match_end
            start = max(0, end - body_length)
        if end > len(compacted):
            end = len(compacted)
            start = max(0, end - body_length)
        prefix = "..." if start > 0 else ""
        suffix = "..." if end < len(compacted) else ""
        return f"{prefix}{compacted[start:end]}{suffix}"

    return f"{compacted[:497]}..."


def audit_statements(
    document: DocumentIR,
    template: AuditTemplate,
    *,
    enable_llm: bool = True,
    llm_judge: Any = None,
) -> Tuple[List[AuditFinding], Dict[str, int], List[str]]:
    """Run deterministic statement and pricing checks from an audit template."""
    finder = EvidenceFinder(document)
    findings: List[AuditFinding] = []
    notes: List[str] = []
    statement_passed = 0
    pricing_issues = 0

    for rule in template.required_rules:
        if _semantic_requested(rule.check_mode, enable_llm, template):
            evidence = finder.find_by_keywords(rule.keywords, limit=template.max_evidence_per_rule)
            if not evidence:
                findings.append(_required_clause_finding(rule))
                continue
            if llm_judge is None:
                findings.append(_semantic_unavailable_finding(rule, evidence, rule.category or "content", notes))
                continue
            finding = _judge_semantic_rule(rule, evidence, llm_judge, rule.category or "content", notes)
            if finding is None:
                statement_passed += 1
            else:
                findings.append(finding)
            continue

        if finder.find_by_keywords(rule.keywords, limit=1):
            statement_passed += 1
            continue
        findings.append(_required_clause_finding(rule))

    for rule in template.risk_rules:
        matches = finder.find_by_patterns(rule.forbidden_patterns, limit=1)
        if not matches:
            statement_passed += 1
            continue
        findings.append(_risk_statement_finding(rule, matches[0]))

    for rule in template.standard_rules:
        if _semantic_requested(rule.check_mode, enable_llm, template):
            evidence = []
            if rule.section_hint:
                evidence = finder.find_by_section_hint(rule.section_hint, limit=template.max_evidence_per_rule)
            if not evidence:
                phrases = [rule.standard_text, *rule.acceptable_variants]
                evidence = finder.find_by_keywords(phrases, limit=template.max_evidence_per_rule)
            if not evidence:
                findings.append(_standard_statement_finding(rule))
                continue
            if llm_judge is None:
                findings.append(_semantic_unavailable_finding(rule, evidence, "statement", notes))
                continue
            finding = _judge_semantic_rule(rule, evidence, llm_judge, "statement", notes)
            if finding is None:
                statement_passed += 1
            else:
                findings.append(finding)
            continue

        if _standard_statement_found(finder, rule):
            statement_passed += 1
            continue
        findings.append(_standard_statement_finding(rule))

    for rule in template.pricing_rules:
        if finder.find_by_keywords(rule.field_names, limit=1):
            continue
        pricing_issues += 1
        findings.append(_pricing_finding(rule))

    statement_rules = len(template.required_rules) + len(template.risk_rules) + len(template.standard_rules)
    summary = {
        "statement_rules": statement_rules,
        "statement_passed": statement_passed,
        "content_issues": len(findings) - pricing_issues,
        "pricing_rules": len(template.pricing_rules),
        "pricing_issues": pricing_issues,
    }
    return findings, summary, notes


def _semantic_requested(check_mode: str, enable_llm: bool, template: AuditTemplate) -> bool:
    return "semantic" in check_mode and enable_llm and template.llm_enabled


def _semantic_unavailable_finding(
    rule: RequiredClauseRule | StandardStatementRule,
    evidence: List[Dict[str, Any]],
    category: str,
    notes: List[str],
) -> AuditFinding:
    expected = getattr(rule, "expected_response", "") or getattr(rule, "requirement", "") or getattr(rule, "standard_text", "")
    location = dict(evidence[0]) if evidence else {}
    location["rule_id"] = rule.rule_id
    location["rule_title"] = getattr(rule, "title", "")
    notes.append(f"语义审核不可用：{rule.rule_id} {getattr(rule, 'title', '')}")
    return AuditFinding(
        check_id="STATEMENT_LLM_UNAVAILABLE",
        category=category,
        severity=getattr(rule, "severity", "WARN"),
        location=location,
        expected=expected,
        actual="未执行语义审核",
        suggestion=getattr(rule, "suggestion", ""),
        confidence=0.0,
        message=f"语义审核不可用，无法确认规则是否通过：{getattr(rule, 'title', '') or rule.rule_id}",
    )


def _judge_semantic_rule(
    rule: RequiredClauseRule | StandardStatementRule,
    evidence: List[Dict[str, Any]],
    llm_judge: Any,
    category: str,
    notes: List[str],
) -> AuditFinding | None:
    expected = getattr(rule, "expected_response", "") or getattr(rule, "requirement", "") or getattr(rule, "standard_text", "")
    location = dict(evidence[0]) if evidence else {}
    location["rule_id"] = rule.rule_id
    location["rule_title"] = getattr(rule, "title", "")
    suggestion = getattr(rule, "suggestion", "")

    try:
        decision = llm_judge.judge(rule, evidence)
        if not isinstance(decision, dict):
            raise ValueError(f"语义判断返回格式无效：{type(decision).__name__}")

        if decision.get("passed") is True:
            return None

        evidence_text = str(decision.get("evidence_text") or location.get("text", ""))
        try:
            confidence = float(decision.get("confidence", 0.7))
        except (TypeError, ValueError):
            confidence = 0.7

        return AuditFinding(
            check_id=rule.rule_id,
            category=category,
            severity=str(decision.get("severity") or getattr(rule, "severity", "WARN")),
            location=location,
            expected=expected,
            actual=evidence_text,
            suggestion=str(decision.get("suggestion") or suggestion),
            confidence=confidence,
            message=str(decision.get("reason") or f"语义审核未通过：{getattr(rule, 'title', '') or rule.rule_id}"),
        )
    except Exception as exc:
        notes.append(f"语义审核失败：{rule.rule_id} {getattr(rule, 'title', '')} {exc}")
        return AuditFinding(
            check_id="STATEMENT_LLM_FAILED",
            category=category,
            severity=getattr(rule, "severity", "WARN"),
            location=location,
            expected=expected,
            actual="大模型语义判断失败",
            suggestion=suggestion,
            confidence=0.0,
            message=f"语义审核失败：{rule.rule_id} {getattr(rule, 'title', '')} {exc}",
        )


def _required_clause_finding(rule: RequiredClauseRule) -> AuditFinding:
    expected = rule.expected_response or rule.requirement
    return AuditFinding(
        check_id=rule.rule_id,
        category=rule.category or "content",
        severity=rule.severity,
        location={},
        expected=expected,
        actual="未找到匹配语句",
        suggestion=rule.suggestion,
        confidence=1.0,
        message=f"未找到{rule.title or rule.rule_id}：{expected}",
    )


def _risk_statement_finding(rule: RiskStatementRule, location: Dict[str, Any]) -> AuditFinding:
    matched = str(location.get("matched", ""))
    return AuditFinding(
        check_id=rule.rule_id,
        category="statement",
        severity=rule.severity,
        location=location,
        expected="避免使用风险或弱承诺表述",
        actual=matched,
        suggestion=rule.suggestion,
        confidence=1.0,
        message=rule.risk_reason or f"发现风险表述：{matched}",
    )


def _standard_statement_found(finder: EvidenceFinder, rule: StandardStatementRule) -> bool:
    phrases = [rule.standard_text, *rule.acceptable_variants]
    phrases = [phrase for phrase in phrases if phrase]
    if not phrases:
        return True

    if rule.section_hint:
        for candidate in finder.find_by_section_hint(rule.section_hint, limit=3):
            text = str(candidate.get("text", ""))
            if any(phrase in text for phrase in phrases):
                return True

    return bool(finder.find_by_keywords(phrases, limit=1))


def _standard_statement_finding(rule: StandardStatementRule) -> AuditFinding:
    return AuditFinding(
        check_id=rule.rule_id,
        category="statement",
        severity=rule.severity,
        location={},
        expected=rule.standard_text,
        actual="未找到匹配语句",
        suggestion=rule.suggestion,
        confidence=1.0,
        message=f"未找到标准语句：{rule.title or rule.rule_id}",
    )


def _pricing_finding(rule: PricingRule) -> AuditFinding:
    return AuditFinding(
        check_id=rule.rule_id,
        category="pricing",
        severity=rule.severity,
        location={},
        expected="、".join(rule.field_names),
        actual="未找到匹配字段",
        suggestion=rule.suggestion,
        confidence=1.0,
        message=f"未找到报价字段：{rule.title or rule.rule_id}",
    )
