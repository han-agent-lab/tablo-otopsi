"""Hücre düzeyinde bağımlılık grafiği, yapısal denetçi ve 'Dokunma' risk motoru."""

from __future__ import annotations

import heapq
import math
from collections import Counter, defaultdict, deque
from dataclasses import dataclass, field
from typing import Any

from tablo_otopsi.formula_parser import (
    AxisRangeNode,
    BinaryOpNode,
    CellRefNode,
    ConditionalChain,
    FormulaNode,
    FormulaParseError,
    FuncCallNode,
    NameRefNode,
    NumberNode,
    RangeRefNode,
    UnaryOpNode,
    extract_conditional_chains,
    format_formula,
    normalize_formula_pattern,
    parse_formula,
)
from tablo_otopsi.models import (
    AuditFinding,
    AuditReport,
    Cell,
    CellDataType,
    DefinedName,
    DoNotTouchEntry,
    ExternalLink,
    FindingCategory,
    FindingSeverity,
    Sheet,
    SheetVisibility,
    Workbook,
    column_letter_to_index,
    index_to_column_letter,
    make_cell_address,
    parse_cell_ref,
)

_MAX_FULL_RANGE_EXPANSION = 2000
_MAX_CYCLES_PER_SCC = 50

_VOLATILE_FUNCTIONS = frozenset(
    {"NOW", "TODAY", "RAND", "RANDBETWEEN", "INDIRECT", "OFFSET", "INFO", "CELL"}
)
_ROUND_PRECISION_FUNCTIONS = frozenset({"ROUND", "ROUNDUP", "ROUNDDOWN"})
_SUMMARY_AGGREGATE_FUNCTIONS = frozenset(
    {"SUM", "AVERAGE", "COUNT", "COUNTA", "MIN", "MAX", "SUBTOTAL"}
)

_SEVERITY_ORDER: dict[FindingSeverity, int] = {
    FindingSeverity.CRITICAL: 0,
    FindingSeverity.HIGH: 1,
    FindingSeverity.MEDIUM: 2,
    FindingSeverity.LOW: 3,
    FindingSeverity.INFO: 4,
}


@dataclass(slots=True)
class DependencyGraph:
    """Çalışma kitabı hücreleri arasındaki yönlü bağımlılık grafiği."""

    nodes: set[str] = field(default_factory=set)
    dependencies: dict[str, set[str]] = field(default_factory=dict)
    dependents: dict[str, set[str]] = field(default_factory=dict)
    topological_order: list[str] = field(default_factory=list)
    cyclic_nodes: set[str] = field(default_factory=set)
    cycles: list[list[str]] = field(default_factory=list)
    external_refs: dict[str, list[dict[str, str | None]]] = field(default_factory=dict)
    cross_sheet_edge_count: int = 0

    @property
    def edge_count(self) -> int:
        """Grafikteki toplam yönlü bağımlılık kenarı sayısını döndürür."""
        return sum(len(deps) for deps in self.dependencies.values())

    @property
    def is_dag(self) -> bool:
        """Grafiğin döngüsüz (DAG) olup olmadığını döndürür."""
        return len(self.cycles) == 0

    def get_blast_radius(self, node: str) -> tuple[int, list[str]]:
        """Bir hücreden geçişli olarak etkilenen tüm bağımlı hücreleri döndürür."""
        visited: set[str] = set()
        queue: deque[str] = deque(sorted(self.dependents.get(node, ())))
        while queue:
            current = queue.popleft()
            if current == node or current in visited:
                continue
            visited.add(current)
            for nxt in self.dependents.get(current, ()):
                if nxt != node and nxt not in visited:
                    queue.append(nxt)
        ordered = sorted(visited)
        return len(ordered), ordered

    def to_dict(self) -> dict[str, Any]:
        return {
            "node_count": len(self.nodes),
            "edge_count": self.edge_count,
            "cross_sheet_edge_count": self.cross_sheet_edge_count,
            "is_dag": self.is_dag,
            "cyclic_node_count": len(self.cyclic_nodes),
            "cycle_count": len(self.cycles),
            "external_ref_cell_count": len(self.external_refs),
        }


@dataclass(slots=True)
class _ParsedCellInfo:
    cell: Cell
    address: str
    ast: FormulaNode
    pattern: str
    chain: ConditionalChain
    direct_deps: set[str]
    external_refs: list[dict[str, str | None]]
    volatile_functions: list[str]
    magic_numbers: list[int | float]


@dataclass(slots=True)
class _WorkbookIndex:
    workbook: Workbook
    sheets_by_name: dict[str, Sheet]
    sheets_by_lower: dict[str, Sheet]
    cells_by_address: dict[str, Cell]
    cell_sheet_by_address: dict[str, str]
    ext_links_by_index: dict[str, ExternalLink]
    defined_names_global: dict[str, DefinedName]
    defined_names_local: dict[tuple[str, str], DefinedName]


def _build_workbook_index(workbook: Workbook) -> _WorkbookIndex:
    sheets_by_name: dict[str, Sheet] = {}
    sheets_by_lower: dict[str, Sheet] = {}
    cells_by_address: dict[str, Cell] = {}
    cell_sheet_by_address: dict[str, str] = {}

    for sheet in workbook.sheets:
        sheets_by_name[sheet.name] = sheet
        sheets_by_lower[sheet.name.lower()] = sheet
        for cell in sheet.cells.values():
            addr = make_cell_address(sheet.name, cell.ref)
            cells_by_address[addr] = cell
            cell_sheet_by_address[addr] = sheet.name

    ext_links_by_index = {str(link.index): link for link in workbook.external_links}

    defined_names_global: dict[str, DefinedName] = {}
    defined_names_local: dict[tuple[str, str], DefinedName] = {}
    for dn in workbook.defined_names:
        key = dn.name.lower()
        if dn.scope is None:
            defined_names_global[key] = dn
        else:
            defined_names_local[(dn.scope.lower(), key)] = dn

    return _WorkbookIndex(
        workbook=workbook,
        sheets_by_name=sheets_by_name,
        sheets_by_lower=sheets_by_lower,
        cells_by_address=cells_by_address,
        cell_sheet_by_address=cell_sheet_by_address,
        ext_links_by_index=ext_links_by_index,
        defined_names_global=defined_names_global,
        defined_names_local=defined_names_local,
    )


def _resolve_sheet_name(index: _WorkbookIndex, raw_name: str | None, fallback: str) -> str:
    if raw_name is None:
        return fallback
    if raw_name in index.sheets_by_name:
        return raw_name
    matched = index.sheets_by_lower.get(raw_name.lower())
    if matched is not None:
        return matched.name
    return raw_name


def _resolve_defined_name(
    index: _WorkbookIndex,
    name: str,
    current_sheet: str,
    prefix_sheet: str | None,
) -> DefinedName | None:
    lower_name = name.lower()
    scope_sheet = _resolve_sheet_name(index, prefix_sheet, current_sheet).lower()
    local_match = index.defined_names_local.get((scope_sheet, lower_name))
    if local_match is not None:
        return local_match
    return index.defined_names_global.get(lower_name)


def _format_external_ref_record(
    index: _WorkbookIndex,
    external_book: str,
    sheet: str | None,
    reference: str,
) -> dict[str, str | None]:
    link = index.ext_links_by_index.get(external_book)
    return {
        "external_book": external_book,
        "resolved_target": link.target if link is not None else None,
        "sheet": sheet,
        "reference": reference,
    }


def _collect_references_from_ast(
    ast: FormulaNode,
    current_sheet: str,
    index: _WorkbookIndex,
    visited_names: frozenset[tuple[str, str]] = frozenset(),
) -> tuple[set[str], list[dict[str, str | None]]]:
    """AST içindeki hücre, aralık, eksen aralığı, tanımlı ad ve dış kitap başvurularını toplar."""
    refs: set[str] = set()
    ext_refs: list[dict[str, str | None]] = []
    seen_ext: set[tuple[str, str | None, str]] = set()

    def _add_ext(book: str, sheet: str | None, ref_text: str) -> None:
        key = (book, sheet, ref_text)
        if key not in seen_ext:
            seen_ext.add(key)
            ext_refs.append(_format_external_ref_record(index, book, sheet, ref_text))

    def _add_range(node: RangeRefNode) -> None:
        if node.start.external_book is not None or node.end.external_book is not None:
            book = node.start.external_book or node.end.external_book or ""
            sheet_label = node.start.sheet or node.end.sheet
            _add_ext(book, sheet_label, format_formula(node))
            return

        start_sheet = _resolve_sheet_name(index, node.start.sheet, current_sheet)
        end_sheet = _resolve_sheet_name(index, node.end.sheet, start_sheet)

        c1, c2 = sorted((node.start.col_index, node.end.col_index))
        r1, r2 = sorted((node.start.row, node.end.row))
        area = (c2 - c1 + 1) * (r2 - r1 + 1)

        target_sheets = [start_sheet]
        if end_sheet != start_sheet:
            target_sheets.append(end_sheet)

        for target_name in target_sheets:
            target_sheet = index.sheets_by_name.get(target_name)
            if area <= _MAX_FULL_RANGE_EXPANSION:
                for row_num in range(r1, r2 + 1):
                    for col_idx in range(c1, c2 + 1):
                        col_letter = index_to_column_letter(col_idx)
                        addr = make_cell_address(target_name, f"{col_letter}{row_num}")
                        refs.add(addr)
                        if addr not in index.cell_sheet_by_address:
                            index.cell_sheet_by_address[addr] = target_name
            elif target_sheet is not None:
                for cell in target_sheet.cells.values():
                    if c1 <= cell.col <= c2 and r1 <= cell.row <= r2:
                        addr = make_cell_address(target_name, cell.ref)
                        refs.add(addr)

    def _add_axis_range(node: AxisRangeNode) -> None:
        if node.external_book is not None:
            _add_ext(node.external_book, node.sheet, format_formula(node))
            return

        target_name = _resolve_sheet_name(index, node.sheet, current_sheet)
        target_sheet = index.sheets_by_name.get(target_name)
        if target_sheet is None:
            return

        if node.kind == "col":
            c1, c2 = sorted(
                (
                    column_letter_to_index(str(node.start)),
                    column_letter_to_index(str(node.end)),
                )
            )
            for cell in target_sheet.cells.values():
                if c1 <= cell.col <= c2:
                    refs.add(make_cell_address(target_name, cell.ref))
        else:
            r1, r2 = sorted((int(node.start), int(node.end)))
            for cell in target_sheet.cells.values():
                if r1 <= cell.row <= r2:
                    refs.add(make_cell_address(target_name, cell.ref))

    def _walk(node: FormulaNode) -> None:
        if isinstance(node, CellRefNode):
            if node.external_book is not None:
                _add_ext(node.external_book, node.sheet, format_formula(node))
                return
            target_name = _resolve_sheet_name(index, node.sheet, current_sheet)
            addr = make_cell_address(target_name, f"{node.col}{node.row}")
            refs.add(addr)
            if addr not in index.cell_sheet_by_address:
                index.cell_sheet_by_address[addr] = target_name
            return

        if isinstance(node, RangeRefNode):
            _add_range(node)
            return

        if isinstance(node, AxisRangeNode):
            _add_axis_range(node)
            return

        if isinstance(node, NameRefNode):
            if node.external_book is not None:
                _add_ext(node.external_book, node.sheet, format_formula(node))
                return
            dn = _resolve_defined_name(index, node.name, current_sheet, node.sheet)
            if dn is None or not dn.formula:
                return
            guard_key = ((dn.scope or "").lower(), dn.name.lower())
            if guard_key in visited_names:
                return
            try:
                dn_ast = parse_formula(dn.formula)
            except FormulaParseError:
                return
            dn_sheet = dn.scope if dn.scope in index.sheets_by_name else current_sheet
            sub_refs, sub_ext = _collect_references_from_ast(
                dn_ast,
                dn_sheet,
                index,
                visited_names | {guard_key},
            )
            refs.update(sub_refs)
            for rec in sub_ext:
                key = (
                    rec["external_book"] or "",
                    rec["sheet"],
                    rec["reference"] or "",
                )
                if key not in seen_ext:
                    seen_ext.add(key)
                    ext_refs.append(rec)
            return

        if isinstance(node, UnaryOpNode):
            _walk(node.operand)
            return

        if isinstance(node, BinaryOpNode):
            _walk(node.left)
            _walk(node.right)
            return

        if isinstance(node, FuncCallNode):
            for arg in node.args:
                _walk(arg)

    _walk(ast)
    return refs, ext_refs


def _extract_volatile_functions(ast: FormulaNode) -> list[str]:
    found: set[str] = set()

    def _walk(node: FormulaNode) -> None:
        if isinstance(node, FuncCallNode):
            upper_name = node.name.upper()
            if upper_name in _VOLATILE_FUNCTIONS:
                found.add(upper_name)
            for arg in node.args:
                _walk(arg)
        elif isinstance(node, BinaryOpNode):
            _walk(node.left)
            _walk(node.right)
        elif isinstance(node, UnaryOpNode):
            _walk(node.operand)

    _walk(ast)
    return sorted(found)


def _is_trivial_number(value: int | float) -> bool:
    return value in (0, 1, -1, 0.0, 1.0, -1.0)


def _extract_magic_numbers(ast: FormulaNode) -> list[int | float]:
    found: list[int | float] = []
    seen: set[tuple[str, float]] = set()

    def _record(val: int | float) -> None:
        if _is_trivial_number(val):
            return
        key = ("num", float(val))
        if key not in seen:
            seen.add(key)
            found.append(val)

    def _walk(node: FormulaNode) -> None:
        if isinstance(node, NumberNode):
            _record(node.value)
            return
        if isinstance(node, UnaryOpNode):
            if node.op in {"+", "-"} and isinstance(node.operand, NumberNode):
                signed = -node.operand.value if node.op == "-" else node.operand.value
                _record(signed)
                return
            _walk(node.operand)
            return
        if isinstance(node, BinaryOpNode):
            _walk(node.left)
            _walk(node.right)
            return
        if isinstance(node, FuncCallNode):
            upper_name = node.name.upper()
            for idx, arg in enumerate(node.args):
                if (
                    upper_name in _ROUND_PRECISION_FUNCTIONS
                    and idx == 1
                    and isinstance(arg, NumberNode | UnaryOpNode)
                ):
                    continue
                _walk(arg)

    _walk(ast)
    return found


def _tarjan_sccs(
    nodes: set[str],
    adjacency: dict[str, set[str]],
) -> list[list[str]]:
    """Özyineleme sınırı riski olmadan iteratif Tarjan SCC algoritmasını çalıştırır."""
    index_counter = 0
    indices: dict[str, int] = {}
    lowlink: dict[str, int] = {}
    on_stack: set[str] = set()
    tarjan_stack: list[str] = []
    sccs: list[list[str]] = []

    for root in sorted(nodes):
        if root in indices:
            continue

        indices[root] = lowlink[root] = index_counter
        index_counter += 1
        tarjan_stack.append(root)
        on_stack.add(root)

        call_stack: list[tuple[str, list[str], int]] = [
            (root, sorted(adjacency.get(root, ())), 0)
        ]

        while call_stack:
            v, neighbors, n_idx = call_stack[-1]
            if n_idx < len(neighbors):
                call_stack[-1] = (v, neighbors, n_idx + 1)
                w = neighbors[n_idx]
                if w not in nodes:
                    continue
                if w not in indices:
                    indices[w] = lowlink[w] = index_counter
                    index_counter += 1
                    tarjan_stack.append(w)
                    on_stack.add(w)
                    call_stack.append((w, sorted(adjacency.get(w, ())), 0))
                elif w in on_stack:
                    lowlink[v] = min(lowlink[v], indices[w])
            else:
                call_stack.pop()
                if call_stack:
                    parent = call_stack[-1][0]
                    lowlink[parent] = min(lowlink[parent], lowlink[v])
                if lowlink[v] == indices[v]:
                    scc: list[str] = []
                    while True:
                        w = tarjan_stack.pop()
                        on_stack.remove(w)
                        scc.append(w)
                        if w == v:
                            break
                    sccs.append(sorted(scc))

    return sccs


def _canonicalize_cycle(cycle: list[str]) -> list[str]:
    if not cycle:
        return cycle
    min_idx = min(range(len(cycle)), key=lambda i: cycle[i])
    rotated = cycle[min_idx:] + cycle[:min_idx]
    return [*rotated, rotated[0]]


def _extract_scc_cycles(
    scc: list[str],
    dependencies: dict[str, set[str]],
) -> list[list[str]]:
    scc_set = set(scc)
    if len(scc) == 1:
        node = scc[0]
        if node in dependencies.get(node, ()):
            return [[node, node]]
        return []

    found_cycles: list[list[str]] = []
    seen_keys: set[tuple[str, ...]] = set()
    covered_nodes: set[str] = set()

    # Küçük ve orta SCC'lerde düğüm sırasına göre sınırlı iteratif DFS ile döngüleri çıkar.
    for start_idx, start in enumerate(scc):
        if len(found_cycles) >= _MAX_CYCLES_PER_SCC:
            break
        allowed = set(scc[start_idx:])
        stack: list[tuple[str, list[str], set[str], list[str], int]] = [
            (start, [start], {start}, sorted(dependencies.get(start, ()) & allowed), 0)
        ]
        while stack and len(found_cycles) < _MAX_CYCLES_PER_SCC:
            node, path, path_set, neighbors, n_idx = stack[-1]
            if n_idx >= len(neighbors):
                stack.pop()
                continue
            stack[-1] = (node, path, path_set, neighbors, n_idx + 1)
            nxt = neighbors[n_idx]
            if nxt == start and len(path) >= 2:
                canonical = _canonicalize_cycle(path)
                key = tuple(canonical)
                if key not in seen_keys:
                    seen_keys.add(key)
                    found_cycles.append(canonical)
                    covered_nodes.update(path)
            elif nxt not in path_set and nxt in scc_set:
                next_neighbors = sorted(dependencies.get(nxt, ()) & allowed)
                stack.append((nxt, [*path, nxt], path_set | {nxt}, next_neighbors, 0))

    # Döngü tavanına ulaşıldıysa kapsanmayan SCC üyeleri için en kısa döngüyü BFS ile bul.
    for node in scc:
        if node in covered_nodes:
            continue
        queue: deque[list[str]] = deque()
        visited: set[str] = set()
        for nxt in sorted(dependencies.get(node, ()) & scc_set):
            if nxt == node:
                canonical = [node, node]
                key = tuple(canonical)
                if key not in seen_keys:
                    seen_keys.add(key)
                    found_cycles.append(canonical)
                covered_nodes.add(node)
                break
            queue.append([node, nxt])
            visited.add(nxt)
        else:
            while queue:
                path = queue.popleft()
                tail = path[-1]
                for nxt in sorted(dependencies.get(tail, ()) & scc_set):
                    if nxt == node:
                        canonical = _canonicalize_cycle(path)
                        key = tuple(canonical)
                        if key not in seen_keys:
                            seen_keys.add(key)
                            found_cycles.append(canonical)
                            covered_nodes.update(path)
                        queue.clear()
                        break
                    if nxt not in visited:
                        visited.add(nxt)
                        queue.append([*path, nxt])

    return found_cycles


def detect_cycles(dependencies: dict[str, set[str]]) -> list[list[str]]:
    """Bağımlılık sözlüğündeki tüm döngüsel başvuruları deterministik sırada döndürür."""
    nodes: set[str] = set(dependencies.keys())
    for deps in dependencies.values():
        nodes.update(deps)

    sccs = _tarjan_sccs(nodes, dependencies)
    all_cycles: list[list[str]] = []
    seen: set[tuple[str, ...]] = set()
    for scc in sccs:
        for cycle in _extract_scc_cycles(scc, dependencies):
            key = tuple(cycle)
            if key not in seen:
                seen.add(key)
                all_cycles.append(cycle)

    all_cycles.sort(key=lambda c: (len(c), c))
    return all_cycles


def compute_topological_order(
    dependencies: dict[str, set[str]],
    nodes: set[str] | None = None,
) -> tuple[list[str], list[str]]:
    """Öncüller bağımlılardan önce gelecek şekilde deterministik topolojik sıralama üretir."""
    all_nodes: set[str] = set(nodes) if nodes is not None else set(dependencies.keys())
    if nodes is None:
        for deps in dependencies.values():
            all_nodes.update(deps)

    in_degree: dict[str, int] = dict.fromkeys(all_nodes, 0)
    reverse_edges: dict[str, set[str]] = defaultdict(set)

    for node in all_nodes:
        for dep in dependencies.get(node, ()):
            if dep in all_nodes:
                in_degree[node] += 1
                reverse_edges[dep].add(node)

    heap: list[str] = [node for node, deg in in_degree.items() if deg == 0]
    heapq.heapify(heap)
    order: list[str] = []

    while heap:
        current = heapq.heappop(heap)
        order.append(current)
        for dependent in sorted(reverse_edges.get(current, ())):
            in_degree[dependent] -= 1
            if in_degree[dependent] == 0:
                heapq.heappush(heap, dependent)

    remaining = sorted(node for node, deg in in_degree.items() if deg > 0)
    return order, remaining


def _parse_workbook_formulas(
    index: _WorkbookIndex,
) -> dict[str, _ParsedCellInfo]:
    parsed: dict[str, _ParsedCellInfo] = {}
    for sheet in index.workbook.sheets:
        for cell in sheet.formula_cells():
            if not cell.formula:
                continue
            try:
                ast = parse_formula(cell.formula)
            except FormulaParseError:
                continue
            addr = make_cell_address(sheet.name, cell.ref)
            pattern = normalize_formula_pattern(ast, cell.row, cell.col)
            chain = extract_conditional_chains(ast)
            direct_deps, ext_refs = _collect_references_from_ast(ast, sheet.name, index)
            volatile = _extract_volatile_functions(ast)
            magic_nums = _extract_magic_numbers(ast)
            parsed[addr] = _ParsedCellInfo(
                cell=cell,
                address=addr,
                ast=ast,
                pattern=pattern,
                chain=chain,
                direct_deps=direct_deps,
                external_refs=ext_refs,
                volatile_functions=volatile,
                magic_numbers=magic_nums,
            )
    return parsed


def _build_graph_from_parsed(
    index: _WorkbookIndex,
    parsed_cells: dict[str, _ParsedCellInfo],
) -> DependencyGraph:
    nodes: set[str] = set(index.cells_by_address.keys())
    dependencies: dict[str, set[str]] = defaultdict(set)
    dependents: dict[str, set[str]] = defaultdict(set)
    external_refs: dict[str, list[dict[str, str | None]]] = {}
    cross_sheet_edges = 0

    for addr, info in parsed_cells.items():
        nodes.add(addr)
        src_sheet = info.cell.sheet
        if info.external_refs:
            external_refs[addr] = info.external_refs
        for dep_addr in info.direct_deps:
            nodes.add(dep_addr)
            if dep_addr not in dependencies[addr]:
                dependencies[addr].add(dep_addr)
                dependents[dep_addr].add(addr)
                dep_sheet = index.cell_sheet_by_address.get(dep_addr)
                if dep_sheet is not None and dep_sheet != src_sheet:
                    cross_sheet_edges += 1

    deps_dict: dict[str, set[str]] = {node: set(dependencies.get(node, ())) for node in nodes}
    rev_dict: dict[str, set[str]] = {node: set(dependents.get(node, ())) for node in nodes}
    topo_order, _remaining = compute_topological_order(deps_dict, nodes)
    cycles = detect_cycles(deps_dict)
    cyclic_nodes: set[str] = set()
    for cycle in cycles:
        cyclic_nodes.update(cycle)

    return DependencyGraph(
        nodes=nodes,
        dependencies=deps_dict,
        dependents=rev_dict,
        topological_order=topo_order,
        cyclic_nodes=cyclic_nodes,
        cycles=cycles,
        external_refs=external_refs,
        cross_sheet_edge_count=cross_sheet_edges,
    )


def build_dependency_graph(workbook: Workbook) -> DependencyGraph:
    """Çalışma kitabındaki tüm hücre ve formüllerden yönlü bağımlılık grafiği oluşturur."""
    index = _build_workbook_index(workbook)
    parsed_cells = _parse_workbook_formulas(index)
    return _build_graph_from_parsed(index, parsed_cells)


def _hidden_reason_for_address(index: _WorkbookIndex, address: str) -> str | None:
    sheet_name = index.cell_sheet_by_address.get(address)
    if sheet_name is None:
        return None
    sheet = index.sheets_by_name.get(sheet_name)
    if sheet is None:
        return None
    if sheet.is_hidden:
        return "hidden_sheet"

    cell = index.cells_by_address.get(address)
    if cell is not None:
        if cell.row in sheet.hidden_rows:
            return "hidden_row"
        if cell.col_letter in sheet.hidden_cols:
            return "hidden_column"
        if cell.is_hidden:
            return "hidden_cell"
        return None

    # Aralık genişletmesi sırasında oluşmuş ancak çalışma kitabında boş olan hücre.
    ref_part = address.rsplit("!", 1)[-1]
    try:
        col_letter, row_num = parse_cell_ref(ref_part)
    except ValueError:
        return None
    if row_num in sheet.hidden_rows:
        return "hidden_row"
    if col_letter in sheet.hidden_cols:
        return "hidden_column"
    return None


def _is_cell_hidden(index: _WorkbookIndex, cell: Cell) -> bool:
    sheet = index.sheets_by_name.get(cell.sheet)
    if sheet is None:
        return cell.is_hidden
    return (
        sheet.is_hidden
        or cell.row in sheet.hidden_rows
        or cell.col_letter in sheet.hidden_cols
        or cell.is_hidden
    )


def _is_summary_formula_in_same_column(ast: FormulaNode, col_letter: str) -> bool:
    if not isinstance(ast, FuncCallNode):
        return False
    if ast.name.upper() not in _SUMMARY_AGGREGATE_FUNCTIONS:
        return False
    upper_col = col_letter.upper()
    for arg in ast.args:
        if (
            isinstance(arg, RangeRefNode)
            and arg.start.col.upper() == upper_col
            and arg.end.col.upper() == upper_col
        ):
            return True
        if (
            isinstance(arg, AxisRangeNode)
            and arg.kind == "col"
            and str(arg.start).upper() == upper_col
            and str(arg.end).upper() == upper_col
        ):
            return True
    return False


def _audit_hidden_elements(
    index: _WorkbookIndex,
    parsed_cells: dict[str, _ParsedCellInfo],
) -> tuple[list[AuditFinding], set[str], set[str]]:
    """Gizli sayfa/satır/sütunları ve gizli hücrelere bağlı görünür formülleri bulur."""
    findings: list[AuditFinding] = []
    visible_formulas_using_hidden: set[str] = set()
    hidden_cells_used_by_visible: set[str] = set()

    for sheet in index.workbook.sheets:
        if sheet.is_hidden:
            severity = (
                FindingSeverity.HIGH
                if sheet.visibility == SheetVisibility.VERY_HIDDEN
                else FindingSeverity.MEDIUM
            )
            label = "çok gizli" if sheet.visibility == SheetVisibility.VERY_HIDDEN else "gizli"
            findings.append(
                AuditFinding(
                    id="",
                    category=FindingCategory.HIDDEN_SHEET,
                    severity=severity,
                    sheet=sheet.name,
                    cell_ref="SHEET",
                    message=f"'{sheet.name}' sayfası {label} ({sheet.visibility.value}) durumda.",
                    details={"visibility": sheet.visibility.value},
                )
            )

        for col_letter in sorted(sheet.hidden_cols, key=column_letter_to_index):
            findings.append(
                AuditFinding(
                    id="",
                    category=FindingCategory.HIDDEN_COLUMN,
                    severity=FindingSeverity.LOW,
                    sheet=sheet.name,
                    cell_ref=f"{col_letter}:{col_letter}",
                    message=f"'{sheet.name}' sayfasındaki {col_letter} sütunu gizli.",
                    details={"column": col_letter},
                )
            )

        for row_num in sorted(sheet.hidden_rows):
            findings.append(
                AuditFinding(
                    id="",
                    category=FindingCategory.HIDDEN_ROW,
                    severity=FindingSeverity.LOW,
                    sheet=sheet.name,
                    cell_ref=f"{row_num}:{row_num}",
                    message=f"'{sheet.name}' sayfasındaki {row_num}. satır gizli.",
                    details={"row": row_num},
                )
            )

    for addr, info in sorted(parsed_cells.items()):
        if _is_cell_hidden(index, info.cell):
            continue

        hidden_deps: list[str] = []
        hidden_reasons: set[str] = set()
        for dep_addr in sorted(info.direct_deps):
            reason = _hidden_reason_for_address(index, dep_addr)
            if reason is not None:
                hidden_deps.append(dep_addr)
                hidden_reasons.add(reason)

        if not hidden_deps:
            continue

        visible_formulas_using_hidden.add(addr)
        hidden_cells_used_by_visible.update(hidden_deps)

        if "hidden_sheet" in hidden_reasons:
            category = FindingCategory.HIDDEN_SHEET
        elif "hidden_row" in hidden_reasons:
            category = FindingCategory.HIDDEN_ROW
        else:
            category = FindingCategory.HIDDEN_COLUMN

        preview = ", ".join(hidden_deps[:5])
        suffix = f" (+{len(hidden_deps) - 5} hücre)" if len(hidden_deps) > 5 else ""
        findings.append(
            AuditFinding(
                id="",
                category=category,
                severity=FindingSeverity.HIGH,
                sheet=info.cell.sheet,
                cell_ref=info.cell.ref,
                message=(
                    f"Görünür formül ({info.cell.ref}), gizli hücrelere başvuruyor: "
                    f"{preview}{suffix}."
                ),
                details={
                    "referenced_hidden": hidden_deps,
                    "hidden_reasons": sorted(hidden_reasons),
                    "formula": info.cell.formula,
                },
            )
        )

    return findings, visible_formulas_using_hidden, hidden_cells_used_by_visible


def _audit_external_links(
    index: _WorkbookIndex,
    parsed_cells: dict[str, _ParsedCellInfo],
) -> tuple[list[AuditFinding], set[str]]:
    findings: list[AuditFinding] = []
    ext_formula_cells: set[str] = set()

    for link in sorted(index.workbook.external_links, key=lambda item: item.index):
        target_label = link.target or "(hedef belirtilmemiş)"
        findings.append(
            AuditFinding(
                id="",
                category=FindingCategory.EXTERNAL_LINK,
                severity=FindingSeverity.HIGH,
                sheet="",
                cell_ref=f"EXT:{link.index}",
                message=f"OOXML dış çalışma kitabı bağlantısı tespit edildi: {target_label}.",
                details={
                    "source": "ooxml_relationship",
                    "index": link.index,
                    "target": link.target,
                    "relation_id": link.relation_id,
                    "description": link.description,
                },
            )
        )

    for addr, info in sorted(parsed_cells.items()):
        if not info.external_refs:
            continue
        ext_formula_cells.add(addr)
        targets = sorted(
            {
                rec["resolved_target"] or f"[{rec['external_book']}]"
                for rec in info.external_refs
            }
        )
        findings.append(
            AuditFinding(
                id="",
                category=FindingCategory.EXTERNAL_LINK,
                severity=FindingSeverity.HIGH,
                sheet=info.cell.sheet,
                cell_ref=info.cell.ref,
                message=(
                    f"{info.cell.ref} formülü dış çalışma kitabına başvuruyor: "
                    f"{', '.join(targets)}."
                ),
                details={
                    "source": "formula_ast",
                    "external_references": info.external_refs,
                    "formula": info.cell.formula,
                },
            )
        )

    for dn in index.workbook.defined_names:
        if not dn.formula:
            continue
        try:
            dn_ast = parse_formula(dn.formula)
        except FormulaParseError:
            continue
        _, dn_ext = _collect_references_from_ast(dn_ast, dn.scope or "", index)
        if dn_ext:
            findings.append(
                AuditFinding(
                    id="",
                    category=FindingCategory.EXTERNAL_LINK,
                    severity=FindingSeverity.HIGH,
                    sheet=dn.scope or "",
                    cell_ref=f"NAME:{dn.name}",
                    message=f"'{dn.name}' tanımlı adı dış çalışma kitabına başvuruyor.",
                    details={
                        "source": "defined_name",
                        "defined_name": dn.name,
                        "formula": dn.formula,
                        "external_references": dn_ext,
                    },
                )
            )

    return findings, ext_formula_cells


def _audit_column_consistency(
    index: _WorkbookIndex,
    parsed_cells: dict[str, _ParsedCellInfo],
    dominant_ratio: float,
    min_formula_ratio: float,
) -> tuple[list[AuditFinding], set[str], set[str]]:
    """Formül çoğunluklu sütunlarda manuel istisnaları ve sapmış formülleri yakalar."""
    findings: list[AuditFinding] = []
    manual_override_cells: set[str] = set()
    deviated_formula_cells: set[str] = set()

    for sheet in index.workbook.sheets:
        if not sheet.cells:
            continue
        min_row = min(cell.row for cell in sheet.cells.values())
        columns: dict[str, list[Cell]] = defaultdict(list)
        for cell in sheet.cells.values():
            if not cell.is_empty:
                columns[cell.col_letter].append(cell)

        for col_letter in sorted(columns, key=column_letter_to_index):
            col_cells = sorted(columns[col_letter], key=lambda c: c.row)
            if not col_cells:
                continue

            # İlk satır metin başlığı ise ve aşağıda formül varsa başlığı analiz dışı bırak.
            has_formula_below = any(c.has_formula and c.row > min_row for c in col_cells)
            data_cells = [
                c
                for c in col_cells
                if not (
                    c.row == min_row
                    and not c.has_formula
                    and c.data_type == CellDataType.STRING
                    and has_formula_below
                )
            ]
            if len(data_cells) < 2:
                continue

            formula_cells = [c for c in data_cells if c.has_formula]
            if len(formula_cells) < 2:
                continue

            formula_share = len(formula_cells) / len(data_cells)
            if formula_share < min_formula_ratio:
                continue

            pattern_counts: Counter[str] = Counter()
            cell_patterns: dict[str, str] = {}
            for cell in formula_cells:
                addr = make_cell_address(sheet.name, cell.ref)
                info = parsed_cells.get(addr)
                if info is not None:
                    pattern_counts[info.pattern] += 1
                    cell_patterns[addr] = info.pattern

            if not pattern_counts:
                continue

            dominant_pattern, dominant_count = min(
                pattern_counts.items(),
                key=lambda item: (-item[1], item[0]),
            )
            pattern_share = dominant_count / len(formula_cells)
            if dominant_count < 2 or pattern_share < dominant_ratio:
                continue

            for cell in data_cells:
                addr = make_cell_address(sheet.name, cell.ref)
                if not cell.has_formula:
                    manual_override_cells.add(addr)
                    findings.append(
                        AuditFinding(
                            id="",
                            category=FindingCategory.MANUAL_OVERRIDE,
                            severity=FindingSeverity.HIGH,
                            sheet=sheet.name,
                            cell_ref=cell.ref,
                            message=(
                                f"{col_letter} sütunundaki baskın formül örüntüsüne rağmen "
                                f"{cell.ref} hücresinde elle girilmiş sabit değer ({cell.value!r}) "
                                "tespit edildi."
                            ),
                            details={
                                "column": col_letter,
                                "dominant_pattern": dominant_pattern,
                                "dominant_share": round(pattern_share, 4),
                                "formula_share": round(formula_share, 4),
                                "formula_count": len(formula_cells),
                                "data_count": len(data_cells),
                                "value": cell.value,
                                "data_type": cell.data_type.value,
                            },
                        )
                    )
                    continue

                cell_pattern = cell_patterns.get(addr)
                if cell_pattern is not None and cell_pattern != dominant_pattern:
                    deviated_formula_cells.add(addr)
                    info = parsed_cells[addr]
                    is_summary = _is_summary_formula_in_same_column(info.ast, col_letter)
                    severity = FindingSeverity.MEDIUM if is_summary else FindingSeverity.HIGH
                    findings.append(
                        AuditFinding(
                            id="",
                            category=FindingCategory.FORMULA_DEVIATION,
                            severity=severity,
                            sheet=sheet.name,
                            cell_ref=cell.ref,
                            message=(
                                f"{cell.ref} hücresindeki formül ({cell.formula}), "
                                f"{col_letter} sütunundaki baskın örüntüden sapıyor."
                            ),
                            details={
                                "column": col_letter,
                                "formula": cell.formula,
                                "pattern": cell_pattern,
                                "dominant_pattern": dominant_pattern,
                                "dominant_share": round(pattern_share, 4),
                                "formula_share": round(formula_share, 4),
                                "is_summary_formula": is_summary,
                            },
                        )
                    )

    return findings, manual_override_cells, deviated_formula_cells


def _audit_formula_quality(
    parsed_cells: dict[str, _ParsedCellInfo],
) -> tuple[list[AuditFinding], set[str], set[str], int]:
    """Sihirli sayılar, uçucu fonksiyonlar ve derin koşullu zincirleri raporlar."""
    findings: list[AuditFinding] = []
    magic_cells: set[str] = set()
    volatile_cells: set[str] = set()
    max_conditional_depth = 0

    for addr, info in sorted(parsed_cells.items()):
        if info.magic_numbers:
            magic_cells.add(addr)
            severity = (
                FindingSeverity.MEDIUM if len(info.magic_numbers) > 2 else FindingSeverity.LOW
            )
            numbers_str = ", ".join(str(n) for n in info.magic_numbers)
            findings.append(
                AuditFinding(
                    id="",
                    category=FindingCategory.MAGIC_NUMBER,
                    severity=severity,
                    sheet=info.cell.sheet,
                    cell_ref=info.cell.ref,
                    message=f"{info.cell.ref} formülünde sabit sihirli sayılar var: {numbers_str}.",
                    details={"numbers": info.magic_numbers, "formula": info.cell.formula},
                )
            )

        if info.volatile_functions:
            volatile_cells.add(addr)
            findings.append(
                AuditFinding(
                    id="",
                    category=FindingCategory.VOLATILE_FUNCTION,
                    severity=FindingSeverity.MEDIUM,
                    sheet=info.cell.sheet,
                    cell_ref=info.cell.ref,
                    message=(
                        f"{info.cell.ref} formülü deterministik olmayan/uçucu fonksiyon içeriyor: "
                        f"{', '.join(info.volatile_functions)}."
                    ),
                    details={
                        "functions": info.volatile_functions,
                        "formula": info.cell.formula,
                    },
                )
            )

        chain = info.chain
        if chain.max_depth > max_conditional_depth:
            max_conditional_depth = chain.max_depth

        if chain.max_depth >= 2:
            severity = (
                FindingSeverity.HIGH if chain.max_depth >= 3 else FindingSeverity.MEDIUM
            )
            findings.append(
                AuditFinding(
                    id="",
                    category=FindingCategory.COMPLEX_CONDITION,
                    severity=severity,
                    sheet=info.cell.sheet,
                    cell_ref=info.cell.ref,
                    message=(
                        f"{info.cell.ref} formülünde {chain.max_depth} seviyeli iç içe "
                        f"koşullu mantık zinciri var ({chain.branch_count} dal)."
                    ),
                    details=chain.to_dict(),
                )
            )

        nontrivial_thresholds = [
            t
            for t in chain.thresholds
            if t.kind == "number"
            and isinstance(t.value, int | float)
            and not _is_trivial_number(t.value)
        ]
        if nontrivial_thresholds:
            threshold_preview = ", ".join(
                f"{t.operator}{t.value}" for t in nontrivial_thresholds[:5]
            )
            findings.append(
                AuditFinding(
                    id="",
                    category=FindingCategory.HARDCODED_THRESHOLD,
                    severity=FindingSeverity.MEDIUM,
                    sheet=info.cell.sheet,
                    cell_ref=info.cell.ref,
                    message=(
                        f"{info.cell.ref} formülünde sabit kodlanmış eşik değerleri bulundu: "
                        f"{threshold_preview}."
                    ),
                    details={
                        "thresholds": [t.to_dict() for t in nontrivial_thresholds],
                        "formula": info.cell.formula,
                    },
                )
            )

    return findings, magic_cells, volatile_cells, max_conditional_depth


def _audit_cycles(
    index: _WorkbookIndex,
    cycles: list[list[str]],
) -> list[AuditFinding]:
    findings: list[AuditFinding] = []
    for cycle in cycles:
        start_addr = cycle[0]
        cell = index.cells_by_address.get(start_addr)
        sheet_name = cell.sheet if cell is not None else index.cell_sheet_by_address.get(
            start_addr, ""
        )
        cell_ref = cell.ref if cell is not None else start_addr.rsplit("!", 1)[-1]
        findings.append(
            AuditFinding(
                id="",
                category=FindingCategory.CIRCULAR_REFERENCE,
                severity=FindingSeverity.CRITICAL,
                sheet=sheet_name,
                cell_ref=cell_ref,
                message=f"Döngüsel başvuru tespit edildi: {' -> '.join(cycle)}.",
                details={"cycle": cycle, "length": len(cycle) - 1},
            )
        )
    return findings


def _build_do_not_touch_list(
    index: _WorkbookIndex,
    graph: DependencyGraph,
    parsed_cells: dict[str, _ParsedCellInfo],
    visible_formulas_using_hidden: set[str],
    hidden_cells_used_by_visible: set[str],
    ext_formula_cells: set[str],
    manual_override_cells: set[str],
    deviated_formula_cells: set[str],
    magic_cells: set[str],
    volatile_cells: set[str],
) -> tuple[list[DoNotTouchEntry], int]:
    entries: list[DoNotTouchEntry] = []
    max_blast_radius = 0

    for addr, cell in index.cells_by_address.items():
        blast_radius, dependents = graph.get_blast_radius(addr)
        if blast_radius > max_blast_radius:
            max_blast_radius = blast_radius

        score = 0
        reasons: list[str] = []

        if blast_radius > 0:
            blast_points = min(35, round(10 * math.log2(blast_radius + 1)))
            score += blast_points
            reasons.append(f"blast_radius:{blast_radius}")

        if addr in graph.cyclic_nodes:
            score += 30
            reasons.append("circular_reference")

        if addr in visible_formulas_using_hidden:
            score += 25
            reasons.append("hidden_dependency")
        elif addr in hidden_cells_used_by_visible:
            score += 20
            reasons.append("hidden_source_referenced")
        elif _is_cell_hidden(index, cell) and cell.has_formula:
            score += 10
            reasons.append("hidden_cell")

        if addr in ext_formula_cells:
            score += 25
            reasons.append("external_link")

        if addr in manual_override_cells:
            score += 25
            reasons.append("manual_override")

        if addr in deviated_formula_cells:
            score += 20
            reasons.append("formula_deviation")

        info = parsed_cells.get(addr)
        if info is not None and info.chain.max_depth >= 1:
            cond_points = min(20, info.chain.max_depth * 6)
            score += cond_points
            reasons.append(f"conditional_depth:{info.chain.max_depth}")

        if addr in volatile_cells:
            score += 10
            reasons.append("volatile_function")

        if addr in magic_cells:
            score += 5
            reasons.append("magic_number")

        if not reasons:
            continue

        entries.append(
            DoNotTouchEntry(
                sheet=cell.sheet,
                cell_ref=cell.ref,
                risk_score=min(100, score),
                reasons=reasons,
                blast_radius=blast_radius,
                dependents=dependents,
                formula=cell.formula,
            )
        )

    entries.sort(
        key=lambda e: (
            -e.risk_score,
            -e.blast_radius,
            e.sheet,
            parse_cell_ref(e.cell_ref)[1],
            column_letter_to_index(parse_cell_ref(e.cell_ref)[0]),
            e.cell_ref,
        )
    )
    return entries, max_blast_radius


def audit_workbook(
    workbook: Workbook,
    *,
    dominant_ratio: float = 0.60,
    min_formula_ratio: float = 0.50,
) -> AuditReport:
    """Çalışma kitabını denetleyip bulguları, döngüleri ve risk listesini üretir."""
    if not (0.0 < dominant_ratio <= 1.0):
        raise ValueError(
            f"dominant_ratio 0 ile 1 arasında olmalıdır: {dominant_ratio}"
        )
    if not (0.0 < min_formula_ratio <= 1.0):
        raise ValueError(
            f"min_formula_ratio 0 ile 1 arasında olmalıdır: {min_formula_ratio}"
        )

    index = _build_workbook_index(workbook)
    parsed_cells = _parse_workbook_formulas(index)
    graph = _build_graph_from_parsed(index, parsed_cells)

    all_findings: list[AuditFinding] = []
    all_findings.extend(_audit_cycles(index, graph.cycles))

    hidden_findings, vis_using_hidden, hidden_used_by_vis = _audit_hidden_elements(
        index, parsed_cells
    )
    all_findings.extend(hidden_findings)

    ext_findings, ext_formula_cells = _audit_external_links(index, parsed_cells)
    all_findings.extend(ext_findings)

    col_findings, manual_overrides, deviated_formulas = _audit_column_consistency(
        index,
        parsed_cells,
        dominant_ratio=dominant_ratio,
        min_formula_ratio=min_formula_ratio,
    )
    all_findings.extend(col_findings)

    quality_findings, magic_cells, volatile_cells, max_cond_depth = _audit_formula_quality(
        parsed_cells
    )
    all_findings.extend(quality_findings)

    all_findings.sort(
        key=lambda f: (
            _SEVERITY_ORDER[f.severity],
            f.sheet,
            f.cell_ref,
            f.category.value,
            f.message,
        )
    )
    for idx, finding in enumerate(all_findings, start=1):
        finding.id = f"F{idx:03d}"

    do_not_touch, max_blast_radius = _build_do_not_touch_list(
        index=index,
        graph=graph,
        parsed_cells=parsed_cells,
        visible_formulas_using_hidden=vis_using_hidden,
        hidden_cells_used_by_visible=hidden_used_by_vis,
        ext_formula_cells=ext_formula_cells,
        manual_override_cells=manual_overrides,
        deviated_formula_cells=deviated_formulas,
        magic_cells=magic_cells,
        volatile_cells=volatile_cells,
    )

    severity_counts = dict(sorted(Counter(f.severity.value for f in all_findings).items()))
    category_counts = dict(sorted(Counter(f.category.value for f in all_findings).items()))
    unique_ext_targets: set[str] = {
        link.target or f"EXT:{link.index}" for link in workbook.external_links
    }
    for refs in graph.external_refs.values():
        for rec in refs:
            unique_ext_targets.add(rec["resolved_target"] or f"[{rec['external_book']}]")

    summary: dict[str, Any] = {
        "total_sheets": len(workbook.sheets),
        "total_cells": workbook.total_cells,
        "total_formulas": workbook.total_formulas,
        "total_findings": len(all_findings),
        "severity_counts": severity_counts,
        "category_counts": category_counts,
        "hidden_sheets": sum(1 for s in workbook.sheets if s.is_hidden),
        "hidden_cols_count": sum(len(s.hidden_cols) for s in workbook.sheets),
        "hidden_rows_count": sum(len(s.hidden_rows) for s in workbook.sheets),
        "external_links_count": len(unique_ext_targets),
        "cycle_count": len(graph.cycles),
        "manual_override_count": len(manual_overrides),
        "formula_deviation_count": len(deviated_formulas),
        "do_not_touch_count": len(do_not_touch),
        "max_risk_score": do_not_touch[0].risk_score if do_not_touch else 0,
    }

    dependency_stats = graph.to_dict()
    dependency_stats["max_blast_radius"] = max_blast_radius
    dependency_stats["max_conditional_depth"] = max_cond_depth
    dependency_stats["topological_node_count"] = len(graph.topological_order)

    return AuditReport(
        source_path=workbook.path,
        summary=summary,
        findings=all_findings,
        do_not_touch=do_not_touch,
        cycles=graph.cycles,
        dependency_stats=dependency_stats,
    )


__all__ = [
    "DependencyGraph",
    "audit_workbook",
    "build_dependency_graph",
    "compute_topological_order",
    "detect_cycles",
]
