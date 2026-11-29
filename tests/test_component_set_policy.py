"""Regression tests for the single validated component set (audit D-02/D-02b).

The audit fixture has one parent row (120) and three independent children
(40 each).  A correct total is 120 and a correct mean is 40.  A parent row
without structural proof must not produce 240 or 60; the result is marked
non-additive instead.
"""

from __future__ import annotations

from decimal import Decimal

import openpyxl

from local_office_ai.app.folder_workflow import FolderWorkflow
from local_office_ai.app.workflow import ExcelIntelligenceWorkflow
from local_office_ai.excel.component_set import ComponentStatus


def _analysis(settings, path):
    return ExcelIntelligenceWorkflow(settings).analyze_only(path)


def _confirmed_workbook(make_workbook):
    return make_workbook(
        "confirmed.xlsx",
        {
            "گروه‌ها": [
                ["گزارش تیر 1403"],
                [],
                ["گروه", "تعداد"],
                ["اداری", 120],
                ["الف", 40],
                ["ب", 40],
                ["ج", 40],
                ["جمع", 120],
            ]
        },
    )


def _ambiguous_workbook(make_workbook):
    return make_workbook(
        "ambiguous.xlsx",
        {
            "گروه‌ها": [
                ["گزارش تیر 1403"],
                [],
                ["گروه", "تعداد"],
                ["اداری", 120],
                ["الف", 40],
                ["ب", 40],
                ["ج", 40],
            ]
        },
    )


def test_confirmed_parent_is_excluded_from_total_and_mean(settings, make_workbook):
    analysis = _analysis(settings, _confirmed_workbook(make_workbook))
    column = next(item for item in analysis.generic.columns if item.header == "تعداد")

    assert column.total == Decimal("120")
    assert column.mean == Decimal("40")
    assert column.count == 3
    assert column.component_status == "additive"
    assert column.excluded_component_rows == [4]
    assert analysis.component_set is not None
    block = analysis.component_set.blocks[0]
    decision = block.decision_for(header="تعداد")
    assert decision is not None
    assert decision.status is ComponentStatus.ADDITIVE
    assert [item.label for item in decision.excluded_rows] == ["اداری"]


def test_ambiguous_parent_is_non_additive_and_keeps_every_row(
    settings, make_workbook
):
    analysis = _analysis(settings, _ambiguous_workbook(make_workbook))
    column = next(item for item in analysis.generic.columns if item.header == "تعداد")

    assert column.total is None
    assert column.mean is None
    assert column.additive is False
    assert column.component_status == "non_additive"
    assert column.ambiguous_component_rows == [4]
    assert column.count == 4  # raw rows preserved, nothing deleted
    assert analysis.generic.row_count == 4
    assert any("حل‌نشده" in warning for warning in analysis.warnings)

    block = analysis.component_set.blocks[0]
    decision = block.decision_for(header="تعداد")
    assert decision is not None
    assert decision.status is ComponentStatus.NON_ADDITIVE
    assert decision.authoritative is False
    assert [item.label for item in decision.ambiguous_rows] == ["اداری"]
    assert decision.included_rows == [4, 5, 6, 7]


def test_group_comparison_and_share_use_the_same_validated_denominator(
    settings, make_workbook
):
    analysis = _analysis(settings, _confirmed_workbook(make_workbook))
    comparison = next(
        item
        for item in analysis.generic.groups
        if item.measure_header == "تعداد"
    )
    values = {item.label: item.total for item in comparison.groups}

    assert "اداری" not in values
    assert values == {"الف": Decimal("40"), "ب": Decimal("40"), "ج": Decimal("40")}
    assert sum(values.values(), Decimal("0")) == Decimal("120")

    frequency = next(
        item for item in analysis.generic.frequencies if item.header == "گروه"
    )
    shares = {row.value: row.count for row in frequency.rows}
    assert "اداری" not in shares
    assert frequency.total == 3
    assert sum(shares.values()) == 3


def test_reconciliation_anomalies_and_statistics_agree(settings, make_workbook):
    analysis = _analysis(settings, _confirmed_workbook(make_workbook))
    column = next(item for item in analysis.generic.columns if item.header == "تعداد")
    reconciliation = next(
        item
        for item in analysis.statistical_reconciliation.reconciliations
        if item.measure == "تعداد"
    )

    assert column.total == Decimal("120")
    assert reconciliation.calculated == Decimal("120")
    assert reconciliation.status.value == "PASS"
    assert "والد" in reconciliation.explanation
    excluded = {
        item.row
        for decision in analysis.component_set.decisions
        for item in decision.excluded_rows
    }
    assert excluded == {4}
    # Anomalies never read the parent row that statistics excluded.
    assert all(outlier.row != 4 for outlier in analysis.generic.outliers)


def test_anomaly_detection_skips_the_excluded_parent(settings, make_workbook):
    values = [10, 10, 10, 20, 20, 20, 30, 30, 30, 100]
    children = [[f"جزء {index}", value] for index, value in enumerate(values, 1)]
    total = sum(values)
    rows = [
        ["گزارش"],
        [],
        ["گروه", "تعداد"],
        ["اداری", total],
        *children,
        ["جمع", total],
    ]
    analysis = _analysis(
        settings, make_workbook("anomaly_parent.xlsx", {"داده": rows})
    )
    column = next(item for item in analysis.generic.columns if item.header == "تعداد")

    assert column.total == Decimal("280")
    assert column.mean == Decimal("28")
    assert column.excluded_component_rows == [4]
    assert analysis.generic.outliers
    assert all(outlier.row != 4 for outlier in analysis.generic.outliers)


def test_duplicate_control_uses_the_same_relation_decision(settings, make_workbook):
    analysis = _analysis(settings, _confirmed_workbook(make_workbook))
    component = analysis.component_set.relations
    duplicate = analysis.duplicate_control.category_relations

    assert component
    component_parents = {
        (item.sheet, item.parent_label, tuple(item.child_labels), item.confirmed)
        for item in component
    }
    duplicate_parents = {
        (item.sheet, item.parent_label, tuple(item.child_labels), item.confirmed)
        for item in duplicate
        if item.parent_label
    }
    assert component_parents <= duplicate_parents


def test_component_set_is_serialized_with_provenance(settings, make_workbook):
    analysis = _analysis(settings, _ambiguous_workbook(make_workbook))
    payload = analysis.to_dict()["component_set"]

    assert payload["counts"]["non_additive"] == 1
    decision = payload["blocks"][0]["decisions"][0]
    assert decision["status"] == "non_additive"
    assert decision["ambiguous_rows"][0]["row"] == 4
    assert decision["ambiguous_rows"][0]["label"] == "اداری"
    assert decision["ambiguous_rows"][0]["address"] == "B4"
    assert decision["ambiguous_rows"][0]["value"] == "120"
    assert decision["ambiguous_rows"][0]["reason"]


def test_quality_gate_reports_the_unresolved_component_set(
    settings, make_workbook
):
    analysis = _analysis(settings, _ambiguous_workbook(make_workbook))
    stage = next(
        item
        for item in analysis.quality_gate.stages
        if item.stage.value == "statistical_validity"
    )
    assert stage.status.value == "WARNING"
    assert any(
        finding.code == "component_set_unresolved" for finding in stage.checks
    )


def test_folder_workflow_applies_the_same_policy(settings, tmp_path, make_workbook):
    confirmed = _confirmed_workbook(make_workbook)
    ambiguous = _ambiguous_workbook(make_workbook)
    folder = tmp_path / "folder"
    folder.mkdir()
    for source in (confirmed, ambiguous):
        target = folder / source.name
        target.write_bytes(source.read_bytes())

    result = FolderWorkflow(settings).run(folder, use_ai=False)

    assert result.component_set is not None
    statuses = {decision.status for decision in result.component_set.decisions}
    assert ComponentStatus.ADDITIVE in statuses
    assert ComponentStatus.NON_ADDITIVE in statuses
    workbook = openpyxl.load_workbook(result.output_path)
    try:
        assert "مجموعه اجزای معتبر" in workbook.sheetnames
        sheet = workbook["مجموعه اجزای معتبر"]
        text = " ".join(
            str(cell.value)
            for row in sheet.iter_rows()
            for cell in row
            if cell.value is not None
        )
        assert "غیرجمع‌پذیر" in text
        assert "اداری" in text
    finally:
        workbook.close()


def test_indicator_periods_exclude_the_confirmed_parent(settings, make_workbook):
    path = make_workbook(
        "indicator_parent.xlsx",
        {
            "تصادفات": [
                ["گزارش تصادفات"],
                ["منطقه", "تعداد 1403", "تعداد 1404"],
                ["اداری", 120, 140],
                ["الف", 40, 50],
                ["ب", 40, 40],
                ["ج", 40, 50],
                ["جمع", 120, 140],
            ]
        },
    )
    analysis = _analysis(settings, path)

    for decision in analysis.component_set.decisions:
        assert decision.status is ComponentStatus.ADDITIVE
        assert [item.label for item in decision.excluded_rows] == ["اداری"]
    indicators = {item.indicator for item in analysis.indicator_periods.observations}
    assert not any(item.startswith("اداری") for item in indicators)
    assert any(item.startswith("الف") for item in indicators)


def test_accident_declared_total_uses_the_validated_components(
    settings, make_workbook
):
    path = make_workbook(
        "accident_parent.xlsx",
        {
            "تصادفات": [
                ["گزارش تصادفات"],
                ["منطقه", "تعداد تصادفات 1403", "تعداد تصادفات 1404"],
                ["اداری", 120, 140],
                ["الف", 40, 50],
                ["ب", 40, 40],
                ["ج", 40, 50],
                ["جمع", 120, 140],
            ]
        },
    )
    analysis = _analysis(settings, path)

    decisions = analysis.component_set.decisions
    assert all(
        [item.label for item in decision.excluded_rows] == ["اداری"]
        for decision in decisions
    )
    findings = {item.code: item for item in analysis.accident_semantics.findings}
    assert "declared_total_mismatch" not in findings
    assert findings["declared_total_matches_components"].status == "PASS"


def test_declared_total_audit_and_calculations_use_child_rows(
    settings, make_workbook
):
    analysis = _analysis(settings, _confirmed_workbook(make_workbook))

    audit = next(item for item in analysis.intelligence.audits if item.metric == "تعداد")
    assert audit.status.value == "verified"
    assert audit.declared == Decimal("120")
    assert audit.computed == Decimal("120")
    assert not any(item.category == "declared-total-mismatch" for item in analysis.anomalies)

    totals = [
        item for item in analysis.sheets[0].column_totals if item["metric"] == "تعداد"
    ]
    assert totals[0]["total"] == Decimal("120")
    assert totals[0]["count"] == 3
    assert totals[0]["excluded_rows"] == [4]

    sums = [
        item
        for item in analysis.calculations
        if item.name.startswith("generic_sum::") and "تعداد" in item.name
    ]
    assert [item.value for item in sums] == [Decimal("120")]


def test_ambiguous_total_audit_and_calculations_are_not_published(
    settings, make_workbook
):
    path = make_workbook(
        "ambiguous_total.xlsx",
        {
            "گروه‌ها": [
                ["گزارش"],
                ["گروه", "تعداد"],
                ["اداری", 120],
                ["الف", 40],
                ["ب", 40],
                ["ج", 40],
                ["جمع", 180],
            ]
        },
    )
    analysis = _analysis(settings, path)

    audit = next(item for item in analysis.intelligence.audits if item.metric == "تعداد")
    assert audit.status.value == "not_verifiable"
    assert audit.computed is None
    assert not any(item.category == "declared-total-mismatch" for item in analysis.anomalies)

    totals = [
        item for item in analysis.sheets[0].column_totals if item["metric"] == "تعداد"
    ]
    assert totals[0]["total"] is None
    assert totals[0]["component_status"] == "non_additive"
    assert not [
        item
        for item in analysis.calculations
        if item.name.startswith("generic_sum::") and "تعداد" in item.name
    ]

    answer = next(
        item
        for item in analysis.request_answers
        if item.title == "آمار توصیفی | تعداد"
    )
    assert answer.verified is False
    assert answer.value == "منتشر نشد"

    group_frequency = next(
        item for item in analysis.generic.frequencies if item.header == "گروه"
    )
    assert group_frequency.rows
    assert all(row.percent is None for row in group_frequency.rows)


def test_provenance_records_excluded_and_ambiguous_parent_rows(
    settings, make_workbook
):
    confirmed = _analysis(settings, _confirmed_workbook(make_workbook))
    excluded = [
        item
        for item in confirmed.provenance.records
        if item.key.startswith("component.excluded_parent")
    ]
    assert excluded
    assert excluded[0].sheet == "گروه‌ها"
    assert excluded[0].cell == "B4"
    assert excluded[0].normalized_value == "120"
    assert excluded[0].validation_status == "PASS"

    ambiguous = _analysis(settings, _ambiguous_workbook(make_workbook))
    ambiguous_records = [
        item
        for item in ambiguous.provenance.records
        if item.key.startswith("component.ambiguous_parent")
    ]
    assert ambiguous_records
    assert ambiguous_records[0].cell == "B4"
    assert ambiguous_records[0].validation_status == "WARNING"


def test_crosstab_and_correlation_skip_the_excluded_parent(settings, make_workbook):
    path = make_workbook(
        "cross.xlsx",
        {
            "داده": [
                ["گزارش"],
                ["گروه", "زیرگروه", "تعداد", "مبلغ"],
                ["اداری", "کل", 120, 600],
                ["الف", "w", 20, 100],
                ["ب", "x", 30, 200],
                ["ج", "y", 40, 300],
                ["د", "z", 30, 400],
                ["جمع", "", 120, 600],
            ]
        },
    )
    analysis = _analysis(settings, path)

    crosstab = analysis.generic.crosstabs[0]
    assert crosstab.total == 4
    assert "اداری" not in {row.label for row in crosstab.rows}

    correlation = next(
        item
        for item in analysis.generic.correlations
        if {item.header_a, item.header_b} == {"تعداد", "مبلغ"}
    )
    assert correlation.count == 4
