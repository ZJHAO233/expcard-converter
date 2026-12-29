"""Semantic model and rule-driven classification for parsed experiment-card blocks.

This module deliberately does not evaluate or infer DCS runtime behaviour.  It only
adds stable semantic labels to the structural blocks produced by ``converter.py``.
It can be used independently, so callers may parse first and classify afterwards.
"""
from __future__ import annotations

import json
import re
import copy
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Iterable, Mapping, Sequence


_DEFAULT_RULES = Path(__file__).with_name("rules.json")


class RulesError(ValueError):
    """Raised when rules.json is missing required, well-typed sections."""


@dataclass(frozen=True)
class Rules:
    """Validated, immutable view of the external classification rules."""

    table: dict[str, Any] = field(default_factory=dict)
    aliases: dict[str, str] = field(default_factory=dict)
    qualified: list[dict[str, Any]] = field(default_factory=list)
    special_r: list[str] = field(default_factory=list)
    named_groups: list[dict[str, Any]] = field(default_factory=list)
    output: dict[str, Any] = field(default_factory=dict)
    raw: dict[str, Any] = field(default_factory=dict, repr=False, compare=False)

    def is_logic(self, value: Any) -> bool:
        """Return whether a cell is a configured operator/qualified operator."""
        text = str(value or "").strip()
        if not text:
            return False
        if text in self.aliases:
            return True
        for entry in self.qualified:
            pattern = entry.get("pattern")
            if pattern and re.fullmatch(str(pattern), text):
                return True
        return False

    def is_qualified_logic(self, value: Any) -> bool:
        """Return true only when value fully matches a configured qualifier regex."""
        text = str(value or "").strip()
        return any(
            entry.get("pattern") and re.fullmatch(str(entry["pattern"]), text)
            for entry in self.qualified
        )

    def normalize_logic(self, value: Any) -> str:
        """Return the configured operator while retaining unknown text verbatim."""
        operator, _qualifier = _operator_and_qualifier(str(value or "").strip(), self)
        return operator or str(value or "").strip()

    @classmethod
    def load(cls, path: str | Path | None = None) -> "Rules":
        """Load and validate rules JSON; omitted path means the bundled rules.json."""
        selected = Path(path) if path is not None else _DEFAULT_RULES
        if not selected.exists():
            raise FileNotFoundError(f"规则文件不存在: {selected}")
        try:
            payload = json.loads(selected.read_text(encoding="utf-8-sig"))
        except json.JSONDecodeError as exc:
            raise RulesError(f"规则 JSON 无效: {exc}") from exc
        return cls.from_mapping(payload)

    @classmethod
    def from_mapping(cls, payload: Mapping[str, Any]) -> "Rules":
        if not isinstance(payload, Mapping):
            raise RulesError("规则根节点必须是 JSON 对象")
        sections = {name: payload.get(name, default) for name, default in (
            ("table", {}), ("aliases", {}), ("qualified", []),
            ("specialR", []), ("namedGroups", []), ("output", {}),
        )}
        if not isinstance(sections["table"], Mapping):
            raise RulesError("table 必须是对象")
        if not isinstance(sections["aliases"], Mapping):
            raise RulesError("aliases 必须是对象")
        if not isinstance(sections["qualified"], list):
            raise RulesError("qualified 必须是数组")
        if not isinstance(sections["specialR"], list) or not all(isinstance(v, str) for v in sections["specialR"]):
            raise RulesError("specialR 必须是字符串数组")
        if not isinstance(sections["namedGroups"], list):
            raise RulesError("namedGroups 必须是对象数组")
        for entry in sections["qualified"] + sections["namedGroups"]:
            if not isinstance(entry, Mapping):
                raise RulesError("qualified/namedGroups 的成员必须是对象")
        if not isinstance(sections["output"], Mapping):
            raise RulesError("output 必须是对象")
        required_table = {
            "markers", "header", "conditionColumn", "stopColumns", "titlePatterns",
            "subtitlePatterns", "numberPatterns", "subitemPatterns", "preconditionSection", "headerSkipLabels",
            "contentSection", "skipSections",
        }
        missing = required_table.difference(sections["table"])
        if missing:
            raise RulesError(f"table 缺少字段: {', '.join(sorted(missing))}")
        for key in ("markers", "stopColumns", "titlePatterns", "subtitlePatterns", "numberPatterns", "subitemPatterns", "headerSkipLabels", "skipSections"):
            value = sections["table"].get(key)
            if not isinstance(value, list) or not all(isinstance(item, str) and item for item in value):
                raise RulesError(f"table.{key} 必须是非空字符串数组")
        for key in ("header", "conditionColumn", "preconditionSection", "contentSection"):
            if not isinstance(sections["table"].get(key), str) or not sections["table"][key]:
                raise RulesError(f"table.{key} 必须是非空字符串")
        for key in ("headerAliases", "conditionColumnAliases"):
            value = sections["table"].get(key, [])
            if not isinstance(value, list) or not all(isinstance(label, str) and label.strip() for label in value):
                raise RulesError(f"table.{key} 必须是字符串数组")
        annotation_columns = sections["table"].get("annotationColumns", {})
        if not isinstance(annotation_columns, Mapping) or any(
                not (isinstance(label, str) and label.strip() and isinstance(kind, str)
                     and kind in {"setpoint", "negation", "delay", "pulse", "timing"})
                for label, kind in annotation_columns.items()):
            raise RulesError("table.annotationColumns 必须将表头映射到有效的限定类型")
        for key in ("titlePatterns", "subtitlePatterns", "numberPatterns", "subitemPatterns"):
            for pattern in sections["table"][key]:
                try:
                    re.compile(pattern)
                except re.error as exc:
                    raise RulesError(f"table.{key} 正则无效: {pattern}") from exc
        aliases = {}
        valid_operators = {"且", "或", "或取反"}
        for key, value in sections["aliases"].items():
            if not isinstance(key, str) or not key or not isinstance(value, str) or value not in valid_operators:
                raise RulesError("aliases 必须将非空字符串映射到 且/或/或取反")
            aliases[key] = value
        for entry in sections["qualified"]:
            if not isinstance(entry.get("pattern"), str) or not entry["pattern"] or not isinstance(entry.get("operator"), str) or entry["operator"] not in valid_operators:
                raise RulesError("qualified 成员必须有 pattern 与合法 operator")
            try:
                re.compile(entry["pattern"])
            except re.error as exc:
                raise RulesError(f"qualified 正则无效: {entry['pattern']}") from exc
        for entry in sections["namedGroups"]:
            if not isinstance(entry.get("pattern"), str) or not entry["pattern"]:
                raise RulesError("namedGroups 成员必须有非空 pattern")
            try:
                re.compile(entry["pattern"])
            except re.error as exc:
                raise RulesError(f"namedGroups 正则无效: {entry['pattern']}") from exc
        for pattern in sections["specialR"]:
            try:
                re.compile(pattern)
            except re.error as exc:
                raise RulesError(f"specialR 正则无效: {pattern}") from exc
        confirmed_special = payload.get("confirmedSpecialR", [])
        if not isinstance(confirmed_special, list) or not all(isinstance(v, str) and v.strip() for v in confirmed_special):
            raise RulesError("confirmedSpecialR 必须是非空字符串的数组")
        embedded = payload.get("embeddedExpressions", [])
        if not isinstance(embedded, list) or not all(isinstance(pattern, str) and pattern for pattern in embedded):
            raise RulesError("embeddedExpressions 必须是字符串数组")
        for pattern in embedded:
            try:
                re.compile(pattern)
            except re.error as exc:
                raise RulesError(f"embeddedExpressions 正则无效: {pattern}") from exc
        mode = sections["output"].get("mode")
        if mode not in {"auto", "inline", "hierarchy"}:
            raise RulesError("output.mode 必须是 auto/inline/hierarchy")
        for key in ("max_inline_depth", "max_inline_length"):
            value = sections["output"].get(key)
            if not isinstance(value, int) or isinstance(value, bool) or value <= 0:
                raise RulesError(f"output.{key} 必须是正整数")
        return cls(
            table=dict(sections["table"]), aliases=aliases,
            qualified=[dict(v) for v in sections["qualified"]],
            special_r=[str(v) for v in sections["specialR"]],
            named_groups=[dict(v) for v in sections["namedGroups"]],
            output=dict(sections["output"]), raw=dict(payload),
        )


@dataclass
class LogicNode:
    """Structural block plus optional semantic annotations.

    The first six constructor fields intentionally match converter.Block exactly:
    ``kind, text, level, logic, children, source``.  Additional fields are safe to
    add after those positions and are serialized with the requested camelCase keys.
    """

    kind: str
    text: str = ""
    level: int = 0
    logic: str = ""
    children: list["LogicNode"] | None = None
    source: str = ""
    semantic_type: str = ""
    operator: str = ""
    qualifier: str = ""
    node_id: str = ""
    raw: str | None = None
    metadata: dict[str, Any] | None = None
    needs_review: bool = False

    @classmethod
    def from_node(cls, node: Any) -> "LogicNode":
        if isinstance(node, cls):
            return copy.deepcopy(node)
        children = getattr(node, "children", None)
        return cls(
            kind=str(getattr(node, "kind", "")), text=str(getattr(node, "text", "")),
            level=int(getattr(node, "level", 0) or 0), logic=str(getattr(node, "logic", "")),
            children=[cls.from_node(child) for child in children] if children is not None else None,
            source=str(getattr(node, "source", "") or ""),
            semantic_type=str(getattr(node, "semantic_type", "") or ""),
            operator=str(getattr(node, "operator", "") or ""),
            qualifier=str(getattr(node, "qualifier", "") or ""),
            node_id=str(getattr(node, "node_id", "") or ""),
            raw=getattr(node, "raw", None), metadata=getattr(node, "metadata", None),
            needs_review=bool(getattr(node, "needs_review", False)),
        )

    def to_dict(self) -> dict[str, Any]:
        """Return deterministic JSON-ready data, preserving original block fields."""
        value: dict[str, Any] = {
            "kind": self.kind, "text": self.text, "level": self.level, "logic": self.logic,
        }
        if self.children is not None:
            value["children"] = [child.to_dict() for child in self.children]
        if self.source:
            value["source"] = self.source
        value.update({
            "semanticType": self.semantic_type, "operator": self.operator,
            "qualifier": self.qualifier, "id": self.node_id,
            "needsReview": self.needs_review,
        })
        if self.raw is not None:
            value["raw"] = self.raw
        if self.metadata:
            value["metadata"] = _stable_value(self.metadata)
        return value

    def to_json(self, **kwargs: Any) -> str:
        options = {"ensure_ascii": False, "sort_keys": False, "separators": (",", ":")}
        options.update(kwargs)
        return json.dumps(self.to_dict(), **options)


# SemanticNode is an explicit alias for callers that prefer that name.
SemanticNode = LogicNode
# Integration compatibility: callers may construct ``Block`` with the same six
# leading fields as converter.Block, while receiving semantic fields as well.
Block = LogicNode


def _stable_value(value: Any) -> Any:
    if isinstance(value, Mapping):
        return {str(k): _stable_value(value[k]) for k in sorted(value, key=lambda x: str(x))}
    if isinstance(value, (list, tuple)):
        return [_stable_value(v) for v in value]
    return value


def _rule_matches(value: str, entry: Mapping[str, Any]) -> bool:
    pattern = entry.get("pattern", entry.get("name", ""))
    if not pattern:
        return False
    try:
        return re.search(str(pattern), value) is not None
    except re.error:
        return str(pattern) in value


def _operator_and_qualifier(value: str, rules: Rules) -> tuple[str, str]:
    """Normalize an operator without turning qualifiers into Boolean operands."""
    text = str(value or "").strip()
    if not text:
        return "", ""
    # Qualified operators are accepted only when their configured regex fullmatches.
    # Keep the complete source operator in qualifier so timing text cannot be lost.
    for entry in rules.qualified:
        pattern = entry.get("pattern")
        if pattern and re.fullmatch(str(pattern), text):
            return str(entry["operator"]), text
    for alias, operator in sorted(rules.aliases.items(), key=lambda item: len(item[0]), reverse=True):
        if text.startswith(alias):
            # An exact alias is an ordinary operator. Embedded text is not rewritten.
            if text == alias:
                return operator, ""
    return "", ""


def _classify_node(node: LogicNode, rules: Rules, path: str) -> LogicNode:
    node.node_id = node.node_id or f"n-{path}"
    if node.raw is None and node.logic:
        node.raw = node.logic
    operator, qualifier = _operator_and_qualifier(node.logic, rules)
    if node.kind == "subtitle" and operator in {"且", "或"} and not qualifier:
        # Applies to the following direct items up to the next heading; nested
        # groups own their own operators. Keep the layout as a flat heading/list.
        node.metadata = {**(node.metadata or {}), "scope": "section"}
    elif node.kind in {"title", "subtitle"}:
        # An unresolved/qualified heading does not imply a Boolean relation.
        operator, qualifier = "", ""
    node.operator = node.operator or operator
    node.qualifier = node.qualifier or qualifier

    if node.kind == "title":
        node.semantic_type = node.semantic_type or "section"
    elif node.kind == "subtitle":
        node.semantic_type = node.semantic_type or "subsection"
    else:
        # Group names are considered only when a node actually has children.
        if node.children:
            # A qualified operator remains qualified even when it owns children;
            # do not collapse timing semantics into ordinary ``and``/``or``.
            if operator == "或取反":
                node.semantic_type = "unknown"
                node.needs_review = True
                node.metadata = {**(node.metadata or {}), "reviewReason": "或取反 semantics not auto-booleanized"}
            elif qualifier:
                node.semantic_type = node.semantic_type or "qualified"
            else:
                special = any(re.search(pattern, node.logic or node.text) for pattern in rules.special_r)
                if special:
                    node.semantic_type = node.semantic_type or "special"
                    node.operator = node.operator or "R"
                    # Confirmed source labels retain their original group tree;
                    # this is not a Boolean or runtime interpretation of R.
                    confirmed = (node.logic or node.text).strip() in rules.raw.get("confirmedSpecialR", [])
                    node.needs_review = not confirmed
                    node.metadata = dict(node.metadata or {})
                    if confirmed:
                        node.metadata.pop("reviewReason", None)
                        node.metadata["structureConfirmed"] = True
                    else:
                        node.metadata.pop("structureConfirmed", None)
                        node.metadata["reviewReason"] = "special R group requires confirmation"
                else:
                    named = next((entry for entry in rules.named_groups if _rule_matches(node.logic or node.text, entry)), None)
                    if named:
                        node.semantic_type = node.semantic_type or "named"
                        node.metadata = {**(node.metadata or {}), "group": named.get("name", named.get("pattern"))}
                        node.needs_review = True
                        node.metadata["reviewReason"] = "named group requires confirmation"
                    elif operator == "且":
                        node.semantic_type = node.semantic_type or "and"
                    elif operator == "或":
                        node.semantic_type = node.semantic_type or "or"
                    elif operator == "或取反":
                        node.semantic_type = node.semantic_type or "unknown"
                        node.needs_review = True
                        node.metadata = {**(node.metadata or {}), "reviewReason": "或取反 semantics not auto-booleanized"}
                    else:
                        node.semantic_type = node.semantic_type or "unknown"
                        node.needs_review = True
                        node.metadata = {**(node.metadata or {}), "reviewReason": "group operator unknown"}
        elif node.logic and operator == "或取反":
            node.semantic_type = node.semantic_type or "unknown"
            node.needs_review = True
            node.metadata = {**(node.metadata or {}), "reviewReason": "或取反 semantics not auto-booleanized"}
        elif node.logic and operator and qualifier:
            node.semantic_type = node.semantic_type or "qualified"
        elif node.logic:
            # A connector on a leaf is preserved but never promoted to a group.
            node.semantic_type = node.semantic_type or "signal"
            node.needs_review = True
            node.metadata = {**(node.metadata or {}), "reviewReason": "leaf logic connector has no child operands"}
        else:
            node.semantic_type = node.semantic_type or "signal"
    # Configured embedded expressions remain unresolved semantic text.
    embedded = rules.raw.get("embeddedExpressions", [])
    if node.text and any(re.fullmatch(str(pattern), node.text) for pattern in embedded):
        node.semantic_type = "unknown"
        node.needs_review = True
        node.metadata = {**(node.metadata or {}), "reviewReason": "embedded expression preserved verbatim"}
    if node.qualifier:
        # Qualifier text is retained verbatim; no Boolean conversion is attempted.
        node.metadata = {**(node.metadata or {}), "qualified": True}
    if node.children is not None:
        node.children = [_classify_node(child, rules, f"{path}-{index:04d}") for index, child in enumerate(node.children, 1)]
    return node


def classify_tree(nodes: Sequence[Any], rules: Rules | Mapping[str, Any] | str | Path | None = None,
                  *, inplace: bool = False) -> list[LogicNode] | Sequence[Any]:
    """Classify a parsed tree and return nodes in deterministic depth-first IDs.

    By default new ``LogicNode`` objects are returned and source ``Block`` objects
    remain untouched.  ``inplace=True`` updates existing LogicNode objects and, for
    Block-compatible objects, attaches the semantic attributes dynamically; the
    same sequence object is returned.  This makes integration explicit rather than
    silently changing parser output.
    """
    if rules is None:
        resolved = Rules.load()
    elif isinstance(rules, Rules):
        resolved = rules
    elif isinstance(rules, (str, Path)):
        resolved = Rules.load(rules)
    else:
        resolved = Rules.from_mapping(rules)
    if inplace:
        out = nodes
        for index, source in enumerate(nodes, 1):
            if isinstance(source, LogicNode):
                _classify_node(source, resolved, f"{index:04d}")
            else:
                converted = LogicNode.from_node(source)
                _classify_node(converted, resolved, f"{index:04d}")
                for key in ("semantic_type", "operator", "qualifier", "node_id", "raw", "metadata", "needs_review"):
                    setattr(source, key, getattr(converted, key))
                if converted.children is not None:
                    source.children = converted.children
        return out
    return [_classify_node(LogicNode.from_node(node), resolved, f"{index:04d}") for index, node in enumerate(nodes, 1)]


def nodes_to_dict(nodes: Iterable[Any]) -> list[dict[str, Any]]:
    """Serialize LogicNode/Block-compatible trees with semantic fields included."""
    return [LogicNode.from_node(node).to_dict() for node in nodes]


# Compatibility spelling for integrations that use American-style in-place naming.
classify_blocks = classify_tree

__all__ = [
    "Block", "LogicNode", "SemanticNode", "Rules", "RulesError", "classify_tree",
    "classify_blocks", "nodes_to_dict",
]
