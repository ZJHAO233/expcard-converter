"""Pure document layout planning shared by Markdown and Word renderers.

The module deliberately knows nothing about either renderer.  It accepts the
legacy ``converter.Block`` shape as well as dictionary/object nodes produced by
newer logic models (duck typing is intentional), and returns a small stable
intermediate representation, :class:`LayoutLine`.
"""

from __future__ import annotations

from dataclasses import dataclass
import re
from typing import Any, Iterable, Mapping, Sequence


@dataclass(frozen=True)
class _Annotation:
    kind: str
    text: str
    source: str

    def to_dict(self) -> dict[str, str]:
        return {"kind": self.kind, "text": self.text, "source": self.source}


@dataclass(frozen=True)
class LayoutLine:
    """One planned document line consumed by a Markdown or Word renderer."""

    kind: str  # title, subtitle, item, or sheet
    text: str
    depth: int = 0
    marker: str = ""
    source: str = ""
    node_id: str = ""
    signal_sources: tuple[str, ...] = ()
    annotations: tuple[_Annotation, ...] = ()
    operand_sources: tuple[str, ...] = ()

    def to_dict(self) -> dict[str, Any]:
        result = {
            "kind": self.kind,
            "text": self.text,
            "depth": self.depth,
            "marker": self.marker,
            "source": self.source,
            "nodeId": self.node_id,
        }
        if self.signal_sources:
            result["signalSources"] = list(self.signal_sources)
        if self.annotations:
            result["annotations"] = [annotation.to_dict() for annotation in self.annotations]
        if self.operand_sources:
            result["operandSources"] = list(self.operand_sources)
        return result


_BOOL = {"与", "且", "或", "相与", "相或", "and", "or", "&&", "||"}
_QUALIFIED_RE = re.compile(r"^(?:[与或](?=延时)|(?:与|且|或|相与|相或|and|or)[，,]\s*)(?P<note>(?:脉冲|延时).*)$", re.I)
_OR_NEGATION_RE = re.compile(r"^或取反(?:$|[，,\s])")
_R_RE = re.compile(r"(?:^|[（(\s])R(?:优先)?(?:$|[）)\s])", re.I)
_ANNOTATION_KINDS = {"setpoint", "negation", "delay", "pulse", "timing"}
_ANNOTATION_LABELS = {"setpoint": "定值", "negation": "取反", "delay": "延时", "pulse": "脉冲"}
_ANNOTATION_RAW_LABELS = {"setpoint": ("定值：", "定值:"), "negation": ("取反",),
                          "delay": ("延时", "延迟"), "pulse": ("脉冲",)}


def _get(node: Any, name: str, default: Any = "") -> Any:
    if isinstance(node, Mapping):
        return node.get(name, default)
    return getattr(node, name, default)


def _children(node: Any) -> list[Any]:
    value = _get(node, "children", None)
    if value is None:
        return []
    if isinstance(value, (str, bytes)):
        return []
    try:
        return list(value)
    except TypeError:
        return []


def _text(node: Any) -> str:
    value = _get(node, "text", "")
    return "" if value is None else str(value).strip()


def _source(node: Any) -> str:
    value = _get(node, "source", "")
    return "" if value is None else str(value)


def _metadata(node: Any) -> Mapping[str, Any]:
    metadata = _get(node, "metadata", None)
    return metadata if isinstance(metadata, Mapping) else {}


def _signal_sources(node: Any, *, recursive: bool = False) -> tuple[str, ...]:
    source = _metadata(node).get("signalSource")
    sources = (source,) if isinstance(source, str) and source else ()
    if recursive:
        sources += tuple(s for child in _children(node) for s in _signal_sources(child, recursive=True))
    return tuple(dict.fromkeys(sources))


def _annotations(node: Any, *, recursive: bool = False) -> tuple[_Annotation, ...]:
    entries = _metadata(node).get("annotations", ())
    result = []
    if isinstance(entries, (list, tuple)):
        for entry in entries:
            if not isinstance(entry, Mapping):
                continue
            kind, text, source = (entry.get(key) for key in ("kind", "text", "source"))
            if (isinstance(kind, str) and kind in _ANNOTATION_KINDS
                    and isinstance(text, str) and text.strip() and isinstance(source, str)):
                result.append(_Annotation(kind, text, source))
    # Missing coordinates cannot establish that two otherwise equal entries
    # are references to the same cell. Inline parents may collect entries from
    # several descendants, but deduplication remains local to each node.
    seen: set[_Annotation] = set()
    distinct = []
    for annotation in result:
        if annotation.source and annotation in seen:
            continue
        distinct.append(annotation)
        seen.add(annotation)
    if recursive:
        distinct.extend(a for child in _children(node) for a in _annotations(child, recursive=True))
    return tuple(distinct)


def _annotation_suffix(node: Any, visible_raw: tuple[str, ...], *, group: bool = False) -> str:
    parts = []
    source = _source(node)
    same_sources = {source, source.partition(":")[0]} if source else set()
    qualified_notes = {match.group("note") for text in visible_raw if (match := _QUALIFIED_RE.fullmatch(text))}
    for annotation in _annotations(node):
        # The raw cell is already visible only if both its provenance and
        # the full cell or qualified clause match (not a substring).
        duplicate = annotation.text in visible_raw or (
            annotation.kind in {"delay", "pulse"} and annotation.text in qualified_notes)
        if annotation.source in same_sources and duplicate:
            continue
        label = _ANNOTATION_LABELS.get(annotation.kind, "")
        if label and not annotation.text.lstrip().startswith(_ANNOTATION_RAW_LABELS[annotation.kind]):
            prefix = f"组级{label}：" if group else f"{label}："
        else:
            prefix = "组级附注：" if group else ""
        parts.append(f"（{prefix}{annotation.text}）")
    return "".join(parts)


def _operand_sources(node: Any, *, recursive: bool = False) -> tuple[str, ...]:
    children = _children(node)
    sources = tuple(s for child in children if (s := _source(child)))
    if recursive:
        sources += tuple(s for child in children for s in _operand_sources(child, recursive=True))
    return tuple(dict.fromkeys(sources))


def _operator(node: Any) -> str:
    value = _get(node, "operator", "") or _get(node, "logic", "")
    return "" if value is None else str(value).strip()


def _qualifier(node: Any) -> str:
    value = _get(node, "qualifier", "")
    return "" if value is None else str(value).strip()


def _semantic_type(node: Any) -> str:
    value = _get(node, "semantic_type", "") or _get(node, "semanticType", "")
    return "" if value is None else str(value).strip().lower()


def _review(node: Any) -> bool:
    return bool(_get(node, "needs_review", _get(node, "needsReview", False)))


def _normal_operator(value: str) -> str:
    # Do not normalize qualified expressions: the punctuation and scope are
    # meaningful to the engineer reviewing the card.
    value = value.strip().strip("（）() ")
    return {"and": "且", "&&": "且", "与": "且", "or": "或", "||": "或",
            "相与": "且", "相或": "或"}.get(value.lower(), value)


def _is_boolean(value: str) -> bool:
    return _normal_operator(value) in _BOOL


def _is_qualified(node: Any, operator: str) -> bool:
    raw = str(_get(node, "logic", "") or _get(node, "raw", "") or "").strip()
    if _OR_NEGATION_RE.match(raw) or _OR_NEGATION_RE.match(operator):
        return False
    semantic = _semantic_type(node)
    if semantic:
        return semantic == "qualified"
    return bool(_qualifier(node)) or bool(_QUALIFIED_RE.match(raw or operator))


def _is_named_or_unknown(node: Any, operator: str) -> bool:
    semantic = _semantic_type(node)
    if any(word in semantic for word in ("unknown", "named", "special", "group", "r_priority", "r-priority")):
        return True
    if _R_RE.search(operator):
        return True
    return bool(operator) and not _is_boolean(operator) and not _is_qualified(node, operator)


def _node_requires_hierarchy(node: Any) -> bool:
    """Identify the node carrying the uncertain, original label."""
    semantic = _semantic_type(node)
    operator = _operator(node)
    raw = str(_get(node, "logic", "") or _get(node, "raw", "") or operator).strip()
    return (any(word in semantic for word in ("unknown", "named", "special", "group", "r_priority", "r-priority"))
            or _R_RE.search(raw) is not None or _R_RE.search(operator) is not None
            or _OR_NEGATION_RE.match(raw) is not None or _OR_NEGATION_RE.match(operator) is not None
            or (_children(node) and _is_named_or_unknown(node, operator)))


def _must_hierarchy(node: Any) -> bool:
    """Conservative groups remain inspectable even in explicit inline mode."""
    children = _children(node)
    return bool(_node_requires_hierarchy(node)
                or (len(children) > 1 and _is_qualified(node, _operator(node)))
                or (children and any(a.kind != "setpoint" for a in _annotations(node)))
                or any(_must_hierarchy(child) for child in children))


def _qualified_label(node: Any, operator: str) -> str:
    qualifier = _qualifier(node)
    raw = str(_get(node, "logic", "") or _get(node, "raw", "") or "").strip()
    if raw and (not qualifier or qualifier == raw or _QUALIFIED_RE.match(raw)):
        return raw
    if _QUALIFIED_RE.match(qualifier):
        return qualifier
    # A typed model may put timing text in qualifier and only ``and``/``or``
    # in operator; retain both so the original qualified logic is not lost.
    if qualifier and operator and qualifier != operator:
        return f"{_normal_operator(operator)}，{qualifier}"
    return operator if "," in operator or "，" in operator else (qualifier or _normal_operator(operator))


def _has_embedded_expression(value: str) -> bool:
    return bool(re.match(r"^(?:与|且|或|相与|相或)[（(]", value.strip()))


def _review_suffix(node: Any, *, embedded: bool = False) -> str:
    if _review(node):
        return "【需复核】"
    if _metadata(node).get("structureConfirmed"):
        return ""
    if _node_requires_hierarchy(node):
        return "【保留原名，待复核】"
    if embedded:
        return "【内嵌表达式，保留原文】"
    return ""


def _join_children(node: Any, rendered: list[str]) -> str:
    """Render a node without inventing semantics for unknown groups."""
    base = _text(node)
    operator = _operator(node)
    if _is_qualified(node, operator):
        label = _qualified_label(node, operator)
        if base:
            result = f"{base}（{'; '.join(rendered)}）"
            if label and label != base:
                result += f"（{label}）"
            return result
        if len(rendered) == 1:
            return f"{rendered[0]}（{label}）" if label else rendered[0]
        # The planner normally emits separate lines for a qualified group.
        # Even if rendered directly, the raw label must never become an
        # infix connector repeated between the group's conditions.
        return f"原分组限定：{label}（{'；'.join(rendered)}）"

    if _is_boolean(operator):
        scoped = []
        for child, value in zip(_children(node), rendered):
            # Parenthesize a qualified child even when it is a leaf: its
            # qualifier applies to that child, not to the enclosing Boolean.
            scoped.append(f"（{value}）" if _is_qualified(child, _operator(child)) else value)
        inner = f" {_normal_operator(operator)} ".join(scoped)
        return f"{base}（{inner}）" if base else (f"（{inner}）" if len(rendered) > 1 else inner)

    if _is_named_or_unknown(node, operator):
        # Group labels are never reinterpreted as Boolean operators.  Keep the
        # original name and enumerate children so a reviewer can resolve it.
        label = base or operator or "原分组"
        return f"{label}（{'; '.join(rendered)}）"

    # A legacy node can have children without a connector.  The conservative
    # default is explicit enumeration, not an invented AND.
    inner = "；".join(rendered)
    return f"{base}（{inner}）" if base else inner


def _render_inline(node: Any) -> str:
    children = _children(node)
    raw = _text(node)
    rendered_children = [_render_inline(child) for child in children]
    result = _join_children(node, rendered_children) if children else raw
    operator = _operator(node)
    visible_raw = [raw]
    if not children:
        suffix = (_qualified_label(node, operator) if _is_qualified(node, operator)
                  else str(_get(node, "logic", "") or _get(node, "raw", "") or operator).strip())
        if suffix and suffix != raw and not raw.endswith((f"（{suffix}）", f"({suffix})")):
            result = f"{result}（{suffix}）" if result else f"（{suffix}）"
        visible_raw.append(suffix)
        signal = _metadata(node).get("signalName")
        if isinstance(signal, str) and signal and not re.search(
                r"(?<![A-Za-z0-9_])" + re.escape(signal) + r"(?![A-Za-z0-9_])", raw):
            result += f"（{signal}）"
    elif _is_qualified(node, operator):
        visible_raw.append(_qualified_label(node, operator))
    result += _annotation_suffix(node, tuple(visible_raw), group=bool(children))
    result += _review_suffix(node, embedded=_has_embedded_expression(raw))
    return result


def _node_id(node: Any, path: tuple[int, ...]) -> str:
    explicit = _get(node, "node_id", "") or _get(node, "id", "")
    if explicit:
        return str(explicit)
    source = _source(node)
    if source:
        return source
    return "node-" + "-".join(str(p) for p in path)


def _max_depth(node: Any) -> int:
    children = _children(node)
    return 0 if not children else 1 + max(_max_depth(child) for child in children)


def _flatten_hierarchy(
    node: Any,
    *,
    depth: int,
    path: tuple[int, ...],
    marker: str,
    out: list[LayoutLine],
) -> None:
    kind = str(_get(node, "kind", "item") or "item").lower()
    if kind not in {"title", "subtitle", "item", "sheet"}:
        kind = "item"
    children = _children(node)
    text = _text(node)
    if kind == "item" and children:
        # The group heading is intentionally only the original label/operator;
        # child rows below it carry the actual conditions.
        operator = _operator(node)
        visible_raw = [text]
        if _is_qualified(node, operator):
            label = _qualified_label(node, operator)
            visible_raw.append(label)
            heading = f"原分组限定：{label}" if label else "原分组"
        elif _node_requires_hierarchy(node):
            label = str(_get(node, "logic", "") or _get(node, "raw", "") or operator).strip()
            visible_raw.append(label)
            heading = label or text or "原分组"
        elif _is_boolean(operator):
            normalized = _normal_operator(operator)
            heading = "以下条件同时满足（且）" if normalized == "且" else "以下条件满足任意一项（或）"
        else:
            label = _qualifier(node) or operator
            visible_raw.append(label)
            heading = label or text or "原分组"
        if text and text != heading and text not in visible_raw[1:]:
            heading = f"{text}；{heading}"
        heading += _annotation_suffix(node, tuple(visible_raw), group=True)
        heading += _review_suffix(node)
    else:
        heading = _render_inline(node)
    out.append(LayoutLine(kind, heading, max(0, depth), marker, _source(node), _node_id(node, path),
                          _signal_sources(node), _annotations(node), _operand_sources(node)))
    if not children:
        return
    for index, child in enumerate(children):
        child_marker = _child_marker(index, depth + 1)
        _flatten_hierarchy(
            child,
            depth=depth + 1,
            path=path + (index,),
            marker=child_marker,
            out=out,
        )


def _child_marker(index: int, depth: int) -> str:
    if depth == 1:
        return f"{chr(ord('a') + index)}." if index < 26 else "-"
    if depth == 2:
        return f"{index + 1}."
    return "-"


def plan_document(blocks: Iterable[Any], options: Mapping[str, Any] | None = None) -> list[LayoutLine]:
    """Plan legacy or typed nodes into renderer-neutral layout lines.

    ``mode`` is ``inline`` (prefer one line), ``hierarchy`` (always emit group
    and child rows), or ``auto`` (inline while both length and depth thresholds
    are met). Qualified or ambiguous groups can require a hierarchy even in
    inline mode. Unknown options are ignored so callers can pass a shared config.
    """
    opts = dict(options or {})
    mode = str(opts.get("mode", "auto")).lower()
    if mode not in {"auto", "inline", "hierarchy"}:
        mode = "auto"
    try:
        max_length = max(1, int(opts.get("max_inline_length", 72)))
    except (TypeError, ValueError):
        max_length = 72
    try:
        max_depth = max(0, int(opts.get("max_inline_depth", 2)))
    except (TypeError, ValueError):
        max_depth = 2

    result: list[LayoutLine] = []
    item_number = 0
    for index, node in enumerate(list(blocks)):
        kind = str(_get(node, "kind", "item") or "item").lower()
        if kind not in {"title", "subtitle", "item", "sheet"}:
            kind = "item"
        source = _source(node)
        node_id = _node_id(node, (index,))
        if kind in {"title", "subtitle", "sheet"}:
            depth = 0 if kind in {"title", "sheet"} else 1
            raw = _text(node)
            result.append(LayoutLine(kind, raw + _annotation_suffix(node, (raw,)), depth, "", source,
                                     node_id, _signal_sources(node), _annotations(node)))
            item_number = 0
            continue

        item_number += 1
        # ``inline`` is an explicit caller preference: keep the complete
        # expression together even when it is long/deep.  The thresholds are
        # intentionally reserved for ``auto`` mode, where they decide when a
        # hierarchy is safer to read.
        inline = mode != "hierarchy" and not _must_hierarchy(node)
        if inline:
            rendered = _render_inline(node)
            if mode == "auto":
                inline = len(rendered) <= max_length and _max_depth(node) <= max_depth
        if inline:
            result.append(LayoutLine("item", rendered, 0, f"{item_number}.", source, node_id,
                                     _signal_sources(node, recursive=True), _annotations(node, recursive=True),
                                     _operand_sources(node, recursive=True)))
        else:
            _flatten_hierarchy(
                node,
                depth=0,
                path=(index,),
                marker=f"{item_number}.",
                out=result,
            )
    return result


def layout_to_markdown(lines: Sequence[LayoutLine]) -> str:
    """Serialize planned lines to Markdown without reparsing their meaning."""
    output: list[str] = []
    for line in lines:
        kind = line.kind
        if kind == "title":
            if output and output[-1] != "":
                output.append("")
            output.append(f"## {line.text}")
        elif kind == "sheet":
            if output and output[-1] != "":
                output.append("")
            output.append(f"# {line.text}")
        elif kind == "subtitle":
            if output and output[-1] != "":
                output.append("")
            output.append(f"### {line.text}")
        else:
            marker = line.marker or "-"
            indent = "    " * max(0, int(line.depth))
            output.append(f"{indent}{marker} {line.text}".rstrip())
    return "\n".join(output).strip()


__all__ = ["LayoutLine", "plan_document", "layout_to_markdown"]


if __name__ == "__main__":  # small independent smoke sample for portable builds
    sample = [{
        "kind": "item",
        "logic": "与，脉冲3秒",
        "children": [
            {"kind": "item", "text": "干物抑尘联锁按钮"},
            {"kind": "item", "text": "压力检测75度（翻）"},
        ],
    }]
    lines = plan_document(sample, {"mode": "inline", "max_inline_length": 72})
    assert [line.text for line in lines] == ["原分组限定：与，脉冲3秒", "干物抑尘联锁按钮", "压力检测75度（翻）"]
    assert layout_to_markdown(lines).startswith("1. ")
    print(layout_to_markdown(lines))
