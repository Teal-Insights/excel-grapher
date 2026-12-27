from __future__ import annotations

import re
import shutil
from collections import Counter
from pathlib import Path

import pytest

from scripts.build_workflow import (
    WorkflowIssue,
    _parse_graphviz_json,
    build_dot,
    build_workflow_issues,
    render_dot_to_svg,
)


def test_build_workflow_issues_uses_slash_labels_and_descriptions() -> None:
    issues_by_repo = {
        "excel-grapher": [
            {
                "number": 135,
                "title": "Redesign constraints API",
                "labels": [
                    {"name": "api_audit/leaf_config_api_audit"},
                    {"name": "priority/high"},
                ],
            },
            {
                "number": 118,
                "title": "No grouping label yet",
                "labels": [],
            },
            {
                "number": 119,
                "title": "Single-level grouped issue",
                "labels": [{"name": "major"}],
            },
            {
                "number": 117,
                "title": "By default, enforce behavioral parity",
                "labels": [{"name": "deliverables/whitepaper"}],
            },
        ]
    }
    label_descriptions_by_repo = {
        "excel-grapher": {
            "api_audit": "High-level API design audits and improvements",
            "api_audit/leaf_config_api_audit": "Audit configuration API and storage data model",
            "priority": "Priority",
            "priority/high": "High priority",
            "major": "Major/ambitious new features",
            "deliverables": "Prototypes and deliverables",
            "deliverables/whitepaper": "Whitepaper deliverable",
        }
    }

    workflow_issues = build_workflow_issues(issues_by_repo, label_descriptions_by_repo)

    assert sorted(i.number for i in workflow_issues) == [118, 119, 135]
    issue_by_number = {issue.number: issue for issue in workflow_issues}

    unlabeled_issue = issue_by_number[118]
    assert unlabeled_issue.pre_group_key is None
    assert unlabeled_issue.pre_group_label is None
    assert unlabeled_issue.post_group_key is None
    assert unlabeled_issue.post_group_label is None

    single_level_grouped = issue_by_number[119]
    assert single_level_grouped.pre_group_key == "major"
    assert single_level_grouped.pre_group_label == "Major/ambitious new features"
    assert single_level_grouped.post_group_key is None
    assert single_level_grouped.post_group_label is None

    grouped_issue = issue_by_number[135]
    assert grouped_issue.pre_group_key == "api_audit"
    assert grouped_issue.pre_group_label == "High-level API design audits and improvements"
    assert grouped_issue.post_group_key == "leaf_config_api_audit"
    assert grouped_issue.post_group_label == "Audit configuration API and storage data model"


def test_build_dot_renders_repo_pre_post_hierarchy_and_blocks_edges() -> None:
    issues = [
        WorkflowIssue(
            repo="excel-grapher",
            number=135,
            title="Redesign constraints API",
            pre_group_key="api_audit",
            pre_group_label="High-level API design audits and improvements",
            post_group_key="leaf_config_api_audit",
            post_group_label="Audit configuration API and storage data model",
        ),
        WorkflowIssue(
            repo="lic-dsf-extraction-pipeline",
            number=19,
            title="Update extraction script",
            pre_group_key="api_audit",
            pre_group_label="High-level API design audits and improvements",
            post_group_key="leaf_config_api_audit",
            post_group_label="Audit configuration API and storage data model",
        ),
    ]
    blocks_edges = [
        ("excel-grapher", 135, "lic-dsf-extraction-pipeline", 19),
    ]

    dot = build_dot(issues, blocks_edges)

    assert "rankdir=TB" in dot
    assert 'subgraph "cluster_repo_excel_grapher"' in dot
    assert 'subgraph "cluster_repo_lic_dsf_extraction_pipeline"' in dot
    assert "Redesign constraints API" in dot
    assert "Update extraction script" in dot
    assert 'WIDTH="200"' in dot
    assert "<TABLE" in dot
    assert '[label="blocks"]' in dot
    assert "cluster_repo_excel_grapher_unlabeled" not in dot


def test_build_dot_adds_clickable_issue_urls_when_owner_provided() -> None:
    issues = [
        WorkflowIssue(
            repo="excel-grapher",
            number=135,
            title="Redesign constraints API",
            pre_group_key=None,
            pre_group_label=None,
            post_group_key=None,
            post_group_label=None,
        ),
    ]
    dot = build_dot(issues, [], owner="Teal-Insights")

    assert 'URL="https://github.com/Teal-Insights/excel-grapher/issues/135"' in dot
    assert 'target="_blank"' in dot


def test_build_dot_supports_left_right_layout() -> None:
    dot = build_dot([], [], rankdir="LR")
    assert "rankdir=LR" in dot


def _issue(
    number: int,
    pre_group_key: str | None,
    post_group_key: str | None = None,
) -> WorkflowIssue:
    return WorkflowIssue(
        repo="excel-grapher",
        number=number,
        title=f"Issue {number}",
        pre_group_key=pre_group_key,
        pre_group_label=pre_group_key,
        post_group_key=post_group_key,
        post_group_label=post_group_key,
    )


def _cross_cluster_cycle_issues() -> tuple[list[WorkflowIssue], list[tuple[str, int, str, int]]]:
    """Live-shaped graph: overlapping pre-only/grouped clusters and a cluster cycle."""
    issues = [
        _issue(34, "guards", "strategy_planning"),
        _issue(35, "guards", "implementation"),
        _issue(110, "viz"),
        _issue(111, "guards", "implementation"),
        _issue(117, "api_audit", "visualization_api_enhancements"),
        _issue(722, "enhancement"),
        _issue(724, "enhancement"),
        _issue(725, "series_bindings", "tooling"),
        _issue(726, "series_bindings"),
        _issue(727, "export"),
        _issue(1036, "guards"),
        _issue(1095, "api_audit"),
    ]
    blocks_edges = [
        ("excel-grapher", 34, "excel-grapher", 35),
        ("excel-grapher", 35, "excel-grapher", 111),
        ("excel-grapher", 117, "excel-grapher", 110),
        ("excel-grapher", 722, "excel-grapher", 724),
        ("excel-grapher", 724, "excel-grapher", 725),
        ("excel-grapher", 724, "excel-grapher", 727),
        ("excel-grapher", 725, "excel-grapher", 727),
        ("excel-grapher", 726, "excel-grapher", 724),
        ("excel-grapher", 726, "excel-grapher", 727),
    ]
    return issues, blocks_edges


def test_build_dot_enables_newrank() -> None:
    dot = build_dot([], [])
    assert "newrank=true" in dot


def test_build_dot_emits_one_cluster_when_pre_group_has_direct_and_nested_issues() -> None:
    issues, blocks_edges = _cross_cluster_cycle_issues()
    dot = build_dot(issues, blocks_edges)

    cluster_names = re.findall(r'subgraph "([^"]+)"', dot)
    duplicates = {name: count for name, count in Counter(cluster_names).items() if count > 1}
    assert duplicates == {}
    assert cluster_names.count("cluster_repo_excel_grapher_series_bindings") == 1
    assert cluster_names.count("cluster_repo_excel_grapher_guards") == 1
    assert cluster_names.count("cluster_repo_excel_grapher_api_audit") == 1

    series_block = re.search(
        r'subgraph "cluster_repo_excel_grapher_series_bindings" \{(.*)\n    \}',
        dot,
        flags=re.DOTALL,
    )
    assert series_block is not None
    series_body = series_block.group(1)
    assert "excel_grapher_726" in series_body
    assert "excel_grapher_725" in series_body
    assert 'subgraph "cluster_repo_excel_grapher_series_bindings_tooling"' in series_body


@pytest.mark.skipif(shutil.which("dot") is None, reason="Graphviz dot is not installed")
def test_parse_graphviz_json_renders_cross_cluster_cycle() -> None:
    issues, blocks_edges = _cross_cluster_cycle_issues()
    dot = build_dot(issues, blocks_edges, owner="Teal-Insights", rankdir="LR")

    graph_json = _parse_graphviz_json(dot)

    node_names = {obj.get("name") for obj in graph_json.get("objects", []) if isinstance(obj, dict)}
    assert "excel_grapher_726" in node_names
    assert "excel_grapher_724" in node_names
    assert "excel_grapher_725" in node_names
    cluster_names = [
        name for name in node_names if isinstance(name, str) and name.startswith("cluster_")
    ]
    assert cluster_names.count("cluster_repo_excel_grapher_series_bindings") == 1


def test_parse_graphviz_json_disables_unused_splines(monkeypatch) -> None:
    calls: list[list[str]] = []

    class CompletedProcess:
        returncode = 0
        stdout = '{"objects": [], "edges": []}'
        stderr = ""

    def fake_run(cmd, input, capture_output, text, check):
        calls.append(cmd)
        return CompletedProcess()

    monkeypatch.setattr("subprocess.run", fake_run)

    _parse_graphviz_json("digraph workflow {}")

    assert calls == [["dot", "-Tjson", "-Gsplines=false"]]


def test_render_dot_to_svg_invokes_graphviz(monkeypatch, tmp_path: Path) -> None:
    dot_path = tmp_path / "workflow.dot"
    svg_path = tmp_path / "workflow.svg"
    dot_path.write_text("digraph workflow {}", encoding="utf-8")

    calls: list[list[str]] = []

    class CompletedProcess:
        returncode = 0

    def fake_run(cmd, capture_output, text, check):
        calls.append(cmd)
        return CompletedProcess()

    monkeypatch.setattr("subprocess.run", fake_run)

    render_dot_to_svg(dot_path=dot_path, svg_path=svg_path)

    assert calls == [["dot", "-Tsvg", str(dot_path), "-o", str(svg_path)]]
