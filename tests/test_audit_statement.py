from __future__ import annotations

from zhbs.audit.statement import EvidenceFinder, audit_statements
from zhbs.audit.template import AuditTemplate, PricingRule, RequiredClauseRule, RiskStatementRule, StandardStatementRule
from zhbs.document.models import Block, DocumentIR


def _document() -> DocumentIR:
    return DocumentIR(
        source_path="bid.docx",
        file_type="DOCX",
        blocks=[
            Block(block_id="section-1", kind="section", text="一、商务响应\n我方承诺按招标文件要求提交投标保证金。", page_or_section="1", metadata={"title": "商务响应"}),
            Block(block_id="section-2", kind="section", text="二、质量保证\n我方会尽量满足供货要求。", page_or_section="2", metadata={"title": "质量保证"}),
            Block(block_id="table-1", kind="table", text="投标总价 | 100万元", page_or_section="报价表", rows=[["投标总价", "100万元"]]),
        ],
    )


def test_evidence_finder_finds_keyword_matches_with_limit() -> None:
    finder = EvidenceFinder(_document())

    matches = finder.find_by_keywords(["投标保证金", "保证金"], limit=1)

    assert len(matches) == 1
    assert matches[0]["block_id"] == "section-1"
    assert matches[0]["page_or_section"] == "1"
    assert "投标保证金" in matches[0]["text"]


def test_evidence_finder_accepts_positional_limit_for_public_methods() -> None:
    finder = EvidenceFinder(_document())

    keyword_matches = finder.find_by_keywords(["投标保证金"], 1)
    section_matches = finder.find_by_section_hint("质量保证", 1)
    pattern_matches = finder.find_by_patterns(["尽量"], 1)

    assert len(keyword_matches) == 1
    assert keyword_matches[0]["block_id"] == "section-1"
    assert len(section_matches) == 1
    assert section_matches[0]["block_id"] == "section-2"
    assert len(pattern_matches) == 1
    assert pattern_matches[0]["block_id"] == "section-2"


def test_evidence_finder_finds_section_hint_before_keywords() -> None:
    finder = EvidenceFinder(_document())

    matches = finder.find_by_section_hint("质量保证", limit=2)

    assert [match["block_id"] for match in matches] == ["section-2"]


def test_evidence_finder_finds_patterns_in_text() -> None:
    finder = EvidenceFinder(_document())

    matches = finder.find_by_patterns(["尽量", "视情况"], limit=3)

    assert len(matches) == 1
    assert matches[0]["block_id"] == "section-2"
    assert matches[0]["matched"] == "尽量"


def test_evidence_finder_clips_long_text_around_match() -> None:
    document = DocumentIR(
        source_path="bid.docx",
        file_type="DOCX",
        blocks=[
            Block(
                block_id="long-section",
                kind="section",
                text=f"{'前' * 520}投标保证金{'后' * 80}",
                page_or_section="3",
                metadata={"title": "长文本"},
            )
        ],
    )
    finder = EvidenceFinder(document)

    matches = finder.find_by_keywords(["投标保证金"], limit=1)

    assert len(matches) == 1
    assert "投标保证金" in matches[0]["text"]
    assert len(matches[0]["text"]) <= 500
    assert matches[0]["text"].startswith("...")


def test_evidence_finder_compacts_whitespace_in_returned_text() -> None:
    document = DocumentIR(
        source_path="bid.docx",
        file_type="DOCX",
        blocks=[
            Block(
                block_id="spaced-section",
                kind="section",
                text="投标\n\n保证金\t  承诺",
                page_or_section="4",
                metadata={"title": "空白"},
            )
        ],
    )
    finder = EvidenceFinder(document)

    matches = finder.find_by_keywords(["保证金"], limit=1)

    assert matches[0]["text"] == "投标 保证金 承诺"


def test_evidence_finder_returns_empty_for_zero_limit() -> None:
    finder = EvidenceFinder(_document())

    assert finder.find_by_keywords(["投标保证金"], limit=0) == []
    assert finder.find_by_section_hint("质量保证", limit=0) == []
    assert finder.find_by_patterns(["尽量"], limit=0) == []


def test_audit_statements_reports_missing_required_clause() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        required_rules=[
            RequiredClauseRule(
                rule_id="REQ_DELIVERY",
                title="交货期响应",
                category="responsiveness",
                severity="ERROR",
                requirement="必须响应交货期",
                keywords=["交货期", "供货期"],
                expected_response="明确响应交货期",
                check_mode="keyword",
                suggestion="补充交货期响应。",
            )
        ],
    )

    findings, summary, notes = audit_statements(_document(), template, enable_llm=False)

    assert notes == []
    assert summary["statement_rules"] == 1
    assert summary["statement_passed"] == 0
    assert len(findings) == 1
    issue = findings[0].to_issue()
    assert issue["code"] == "REQ_DELIVERY"
    assert issue["category"] == "responsiveness"
    assert issue["severity"] == "ERROR"
    assert "未找到" in issue["message"]


def test_audit_statements_reports_risk_statement_match() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        risk_rules=[
            RiskStatementRule(
                rule_id="RISK_WEAK",
                title="弱承诺",
                severity="WARN",
                forbidden_patterns=["尽量", "视情况"],
                risk_reason="承诺不明确",
                suggestion="改为明确承诺。",
            )
        ],
    )

    findings, summary, notes = audit_statements(_document(), template, enable_llm=False)

    assert notes == []
    assert summary["statement_rules"] == 1
    assert summary["statement_passed"] == 0
    assert findings[0].check_id == "RISK_WEAK"
    assert findings[0].location["matched"] == "尽量"


def test_audit_statements_treats_standard_variant_as_passed() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        standard_rules=[
            StandardStatementRule(
                rule_id="STD_BOND",
                title="保证金承诺",
                section_hint="商务响应",
                standard_text="我方承诺按招标文件要求提交投标保证金。",
                acceptable_variants=["按招标文件要求提交投标保证金"],
                check_mode="exact",
                severity="ERROR",
                suggestion="补充保证金承诺。",
            )
        ],
    )

    findings, summary, notes = audit_statements(_document(), template, enable_llm=False)

    assert findings == []
    assert notes == []
    assert summary["statement_rules"] == 1
    assert summary["statement_passed"] == 1


def test_audit_statements_reports_missing_pricing_field() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        pricing_rules=[
            PricingRule(
                rule_id="PRICE_TAX",
                title="税率字段",
                field_names=["税率"],
                check_mode="presence",
                severity="WARN",
                suggestion="补充税率字段。",
            )
        ],
    )

    findings, summary, notes = audit_statements(_document(), template, enable_llm=False)

    assert notes == []
    assert summary["pricing_rules"] == 1
    assert findings[0].check_id == "PRICE_TAX"
    assert findings[0].category == "pricing"


class FakeJudge:
    def judge(self, rule, evidence):
        return {
            "passed": False,
            "severity": "ERROR",
            "reason": "交货期承诺弱化，没有明确承诺满足招标文件要求。",
            "evidence_text": evidence[0]["text"] if evidence else "",
            "suggestion": "改为明确承诺满足招标文件交货期要求。",
            "confidence": 0.82,
        }


class FailingJudge:
    def judge(self, rule, evidence):
        raise RuntimeError("llm unavailable")


class PassingJudge:
    def __init__(self):
        self.calls = []

    def judge(self, rule, evidence):
        self.calls.append((rule.rule_id, evidence))
        return {"passed": True}


class MalformedJudge:
    def __init__(self, decision):
        self.decision = decision

    def judge(self, rule, evidence):
        return self.decision


class DecisionJudge:
    def __init__(self, decision):
        self.decision = decision
        self.calls = []

    def judge(self, rule, evidence):
        self.calls.append((rule.rule_id, evidence))
        return dict(self.decision)


def test_audit_statements_uses_llm_for_semantic_required_rule() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        llm_enabled=True,
        required_rules=[
            RequiredClauseRule(
                rule_id="REQ_BOND",
                title="投标保证金响应",
                category="responsiveness",
                severity="ERROR",
                requirement="必须明确响应投标保证金",
                keywords=["投标保证金"],
                expected_response="明确承诺提交投标保证金",
                check_mode="keyword_then_semantic",
                suggestion="补充明确承诺。",
            )
        ],
    )

    findings, summary, notes = audit_statements(_document(), template, enable_llm=True, llm_judge=FakeJudge())

    assert notes == []
    assert summary["statement_rules"] == 1
    assert summary["statement_passed"] == 0
    assert findings[0].check_id == "REQ_BOND"
    assert findings[0].confidence == 0.82
    assert "弱化" in findings[0].message


def test_audit_statements_preserves_rule_severity_on_llm_failure() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        llm_enabled=True,
        required_rules=[
            RequiredClauseRule(
                rule_id="REQ_BOND",
                title="投标保证金响应",
                category="responsiveness",
                severity="ERROR",
                requirement="必须明确响应投标保证金",
                keywords=["投标保证金"],
                expected_response="明确承诺提交投标保证金",
                check_mode="keyword_then_semantic",
                suggestion="补充明确承诺。",
            )
        ],
    )

    findings, summary, notes = audit_statements(_document(), template, enable_llm=True, llm_judge=FailingJudge())

    assert summary["statement_rules"] == 1
    assert findings[0].check_id == "STATEMENT_LLM_FAILED"
    assert findings[0].severity == "ERROR"
    assert "llm unavailable" in notes[0]


def test_audit_statements_required_semantic_rule_reports_missing_keywords_before_llm() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        llm_enabled=True,
        required_rules=[
            RequiredClauseRule(
                rule_id="REQ_DELIVERY",
                title="交货期响应",
                category="responsiveness",
                severity="ERROR",
                requirement="必须明确响应交货期",
                keywords=["交货期"],
                expected_response="明确承诺满足招标文件交货期要求",
                check_mode="keyword_then_semantic",
                suggestion="补充明确承诺。",
            )
        ],
    )
    judge = PassingJudge()

    findings, summary, notes = audit_statements(_document(), template, enable_llm=True, llm_judge=judge)

    assert notes == []
    assert judge.calls == []
    assert summary["statement_passed"] == 0
    assert findings[0].check_id == "REQ_DELIVERY"
    assert findings[0].severity == "ERROR"
    assert "未找到" in findings[0].message


def test_audit_statements_preserves_rule_severity_on_malformed_llm_response() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        llm_enabled=True,
        required_rules=[
            RequiredClauseRule(
                rule_id="REQ_BOND",
                title="投标保证金响应",
                category="responsiveness",
                severity="ERROR",
                requirement="必须明确响应投标保证金",
                keywords=["投标保证金"],
                expected_response="明确承诺提交投标保证金",
                check_mode="keyword_then_semantic",
                suggestion="补充明确承诺。",
            )
        ],
    )

    for decision in (None, "not a decision"):
        findings, summary, notes = audit_statements(_document(), template, enable_llm=True, llm_judge=MalformedJudge(decision))

        assert summary["statement_passed"] == 0
        assert findings[0].check_id == "STATEMENT_LLM_FAILED"
        assert findings[0].severity == "ERROR"
        assert "REQ_BOND" in findings[0].message
        assert "语义审核失败" in notes[0]


def test_audit_statements_semantic_passed_decision_counts_as_passed() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        llm_enabled=True,
        required_rules=[
            RequiredClauseRule(
                rule_id="REQ_BOND",
                title="投标保证金响应",
                category="responsiveness",
                severity="ERROR",
                requirement="必须明确响应投标保证金",
                keywords=["投标保证金"],
                expected_response="明确承诺提交投标保证金",
                check_mode="keyword_then_semantic",
                suggestion="补充明确承诺。",
            )
        ],
    )

    findings, summary, notes = audit_statements(_document(), template, enable_llm=True, llm_judge=PassingJudge())

    assert findings == []
    assert notes == []
    assert summary["statement_rules"] == 1
    assert summary["statement_passed"] == 1


def test_audit_statements_reports_semantic_rule_unavailable_without_judge() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        llm_enabled=True,
        required_rules=[
            RequiredClauseRule(
                rule_id="REQ_BOND",
                title="投标保证金响应",
                category="responsiveness",
                severity="ERROR",
                requirement="必须明确响应投标保证金",
                keywords=["投标保证金"],
                expected_response="明确承诺提交投标保证金",
                check_mode="keyword_then_semantic",
                suggestion="补充明确承诺。",
            )
        ],
    )

    findings, summary, notes = audit_statements(_document(), template, enable_llm=True, llm_judge=None)

    assert summary["statement_rules"] == 1
    assert summary["statement_passed"] == 0
    assert findings[0].check_id == "STATEMENT_LLM_UNAVAILABLE"
    assert findings[0].category == "responsiveness"
    assert findings[0].severity == "ERROR"
    assert "REQ_BOND" in notes[0]


def test_audit_statements_does_not_call_llm_for_risk_or_pricing_rules() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        llm_enabled=True,
        required_rules=[
            RequiredClauseRule(
                rule_id="REQ_BOND",
                title="投标保证金响应",
                category="responsiveness",
                severity="ERROR",
                requirement="必须明确响应投标保证金",
                keywords=["投标保证金"],
                expected_response="明确承诺提交投标保证金",
                check_mode="keyword_then_semantic",
                suggestion="补充明确承诺。",
            )
        ],
        risk_rules=[
            RiskStatementRule(
                rule_id="RISK_WEAK",
                title="弱承诺",
                severity="WARN",
                forbidden_patterns=["尽量"],
                risk_reason="承诺不明确",
                suggestion="改为明确承诺。",
            )
        ],
        pricing_rules=[
            PricingRule(
                rule_id="PRICE_TAX",
                title="税率字段",
                field_names=["税率"],
                check_mode="presence",
                severity="WARN",
                suggestion="补充税率字段。",
            )
        ],
    )
    judge = PassingJudge()

    findings, summary, notes = audit_statements(_document(), template, enable_llm=True, llm_judge=judge)

    assert notes == []
    assert [rule_id for rule_id, _ in judge.calls] == ["REQ_BOND"]
    assert [finding.check_id for finding in findings] == ["RISK_WEAK", "PRICE_TAX"]
    assert summary["statement_rules"] == 2
    assert summary["statement_passed"] == 1
    assert summary["pricing_issues"] == 1


def test_audit_statements_required_semantic_rule_with_empty_keywords_requires_evidence() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        llm_enabled=True,
        required_rules=[
            RequiredClauseRule(
                rule_id="REQ_NO_ANCHOR",
                title="无锚点必查条款",
                category="responsiveness",
                severity="ERROR",
                requirement="必须有可定位的响应内容",
                keywords=[],
                expected_response="明确响应",
                check_mode="keyword_then_semantic",
                suggestion="补充可定位响应。",
            )
        ],
    )
    judge = PassingJudge()

    findings, summary, notes = audit_statements(_document(), template, enable_llm=True, llm_judge=judge)

    assert notes == []
    assert judge.calls == []
    assert summary["statement_passed"] == 0
    assert findings[0].check_id == "REQ_NO_ANCHOR"
    assert findings[0].severity == "ERROR"
    assert "未找到" in findings[0].message


def test_audit_statements_standard_semantic_rule_requires_evidence_anchor() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        llm_enabled=True,
        standard_rules=[
            StandardStatementRule(
                rule_id="STD_DELIVERY",
                title="交货期标准语句",
                section_hint="交货期响应",
                standard_text="我方承诺满足招标文件交货期要求。",
                acceptable_variants=["满足交货期要求"],
                check_mode="semantic",
                severity="ERROR",
                suggestion="补充交货期标准响应。",
            )
        ],
    )
    judge = PassingJudge()

    findings, summary, notes = audit_statements(_document(), template, enable_llm=True, llm_judge=judge)

    assert notes == []
    assert judge.calls == []
    assert summary["statement_passed"] == 0
    assert findings[0].check_id == "STD_DELIVERY"
    assert findings[0].severity == "ERROR"
    assert "未找到标准语句" in findings[0].message


def test_audit_statements_required_semantic_finding_expected_falls_back_to_requirement() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        llm_enabled=True,
        required_rules=[
            RequiredClauseRule(
                rule_id="REQ_BOND",
                title="投标保证金响应",
                category="responsiveness",
                severity="ERROR",
                requirement="必须明确响应投标保证金",
                keywords=["投标保证金"],
                expected_response="",
                check_mode="keyword_then_semantic",
                suggestion="补充明确承诺。",
            )
        ],
    )
    judge = DecisionJudge({"passed": False, "reason": "响应不够明确"})

    findings, summary, notes = audit_statements(_document(), template, enable_llm=True, llm_judge=judge)

    assert notes == []
    assert summary["statement_passed"] == 0
    assert findings[0].check_id == "REQ_BOND"
    assert findings[0].expected == "必须明确响应投标保证金"


def test_audit_statements_uses_semantic_judge_for_standard_rules_with_evidence() -> None:
    for decision, expected_passed, expected_findings in (
        ({"passed": False, "reason": "标准语句不等价"}, 0, ["STD_BOND"]),
        ({"passed": True}, 1, []),
    ):
        template = AuditTemplate(
            source_path="template.yaml",
            llm_enabled=True,
            standard_rules=[
                StandardStatementRule(
                    rule_id="STD_BOND",
                    title="保证金标准语句",
                    section_hint="商务响应",
                    standard_text="我方承诺按招标文件要求提交投标保证金。",
                    acceptable_variants=[],
                    check_mode="semantic",
                    severity="ERROR",
                    suggestion="补充保证金标准响应。",
                )
            ],
        )
        judge = DecisionJudge(decision)

        findings, summary, notes = audit_statements(_document(), template, enable_llm=True, llm_judge=judge)

        assert notes == []
        assert [rule_id for rule_id, _ in judge.calls] == ["STD_BOND"]
        assert [finding.check_id for finding in findings] == expected_findings
        assert summary["statement_rules"] == 1
        assert summary["statement_passed"] == expected_passed
