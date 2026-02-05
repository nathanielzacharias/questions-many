#!/usr/bin/env python
"""
manifest_parser.py

Reads the master manifest.json from the VBA export and generates
child JSON documents to aid iterative migration from VBA to Python Qt.

Output files:
  call_graph.json               - Directed edges between procedures
  translation_order.json        - Topologically sorted translation tiers
  module_signatures.json        - Public interfaces per module
  ui_event_map.json             - Event handlers -> business logic mapping
  data_model.json               - Worksheets and named ranges
  name_map.json                 - Auto-seeded name mapping (VBA -> Python)
  hub_analysis.json             - Module connectivity metrics
  cross_cutting_concerns.json   - Modules appearing in >50% of event handlers

Usage:
  python manifest_parser.py [path/to/manifest.json] [output_dir]

  Defaults: manifest.json in current dir, output to ./migration/
"""

import json
import os
import sys
from collections import defaultdict


def load_manifest(path):
    with open(path, "r", encoding="utf-8-sig") as f:
        return json.load(f)


def save_json(data, path):
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    print(f"  Written: {path}")


# ---------------------------------------------------------------------------
# 1. call_graph.json — directed edges only
# ---------------------------------------------------------------------------
def build_call_graph(manifest):
    edges = []
    for module in manifest.get("modules", []):
        mod_name = module["name"]
        for proc in module.get("procedures", []):
            for call in proc.get("calls", []):
                edges.append({
                    "source_module": mod_name,
                    "source_procedure": proc["name"],
                    "target_module": call["target_module"],
                    "target_procedure": call["target_procedure"],
                })
    return edges


# ---------------------------------------------------------------------------
# 2. translation_order.json — topological tiers (Kahn's algorithm)
#    Tier 0 = leaf modules (depend on nothing), translate first.
#    Higher tiers depend on lower tiers.
# ---------------------------------------------------------------------------
def build_translation_order(manifest, call_graph_edges):
    all_modules = {m["name"] for m in manifest.get("modules", [])}

    # Module A depends on Module B if any proc in A calls any proc in B
    deps = defaultdict(set)
    for edge in call_graph_edges:
        src, tgt = edge["source_module"], edge["target_module"]
        if src != tgt and src in all_modules and tgt in all_modules:
            deps[src].add(tgt)

    # in_degree[m] = count of modules m depends on
    in_degree = {m: len(deps.get(m, set())) for m in all_modules}

    # reverse map: module -> modules that depend on it
    dependents = defaultdict(set)
    for mod, mod_deps in deps.items():
        for dep in mod_deps:
            dependents[dep].add(mod)

    tiers = []
    remaining = set(all_modules)

    while remaining:
        tier = sorted(m for m in remaining if in_degree.get(m, 0) == 0)
        if not tier:
            # Circular dependencies — group whatever is left
            tiers.append({
                "tier": len(tiers),
                "label": "circular_dependency_group",
                "modules": sorted(remaining),
                "note": "Circular dependencies detected. Translate together.",
            })
            break

        tiers.append({"tier": len(tiers), "modules": tier})
        remaining -= set(tier)
        for m in tier:
            for dep in dependents.get(m, set()):
                in_degree[dep] -= 1

    return tiers


# ---------------------------------------------------------------------------
# 3. module_signatures.json — public interface per module
# ---------------------------------------------------------------------------
def build_module_signatures(manifest):
    signatures = {}
    for module in manifest.get("modules", []):
        public_procs = []
        for proc in module.get("procedures", []):
            if proc.get("scope", "").lower() == "public":
                public_procs.append({
                    "name": proc["name"],
                    "kind": proc.get("kind", ""),
                    "parameters": proc.get("parameters", []),
                    "return_type": proc.get("return_type", ""),
                })
        if public_procs:
            entry = {"type": module.get("type", ""), "procedures": public_procs}
            # Include worksheet mapping for Document modules
            if module.get("worksheet_name"):
                entry["worksheet_name"] = module["worksheet_name"]
            if module.get("codename"):
                entry["codename"] = module["codename"]
            signatures[module["name"]] = entry
    return signatures


# ---------------------------------------------------------------------------
# 4. ui_event_map.json — event handlers -> business logic calls
# ---------------------------------------------------------------------------
UI_EVENT_SUFFIXES = (
    "_Click", "_Change", "_MouseDown", "_MouseUp", "_DblClick",
    "_DropButtonClick", "_KeyDown", "_KeyUp", "_KeyPress",
    "_Enter", "_Exit", "_BeforeUpdate", "_AfterUpdate",
    "_Initialize", "_Activate", "_Deactivate",
)


def is_event_handler(name):
    return any(name.endswith(s) for s in UI_EVENT_SUFFIXES)


def build_ui_event_map(manifest, cross_cutting_modules):
    """Separates cross-cutting calls from business logic calls per handler."""
    event_map = []
    for module in manifest.get("modules", []):
        for proc in module.get("procedures", []):
            if not is_event_handler(proc["name"]):
                continue
            all_calls = proc.get("calls", [])
            cc_calls = [c for c in all_calls if c["target_module"] in cross_cutting_modules]
            biz_calls = [c for c in all_calls if c["target_module"] not in cross_cutting_modules]
            event_map.append({
                "module": module["name"],
                "handler": proc["name"],
                "business_logic": biz_calls,
                "cross_cutting": [c["target_module"] for c in cc_calls],
            })
    return event_map


# ---------------------------------------------------------------------------
# 5. data_model.json — worksheets + named ranges
# ---------------------------------------------------------------------------
def build_data_model(manifest):
    return {
        "worksheets": manifest.get("worksheets", []),
        "named_ranges": manifest.get("named_ranges", []),
    }


# ---------------------------------------------------------------------------
# 6. name_map.json — identity seed, manually refined over time
# ---------------------------------------------------------------------------
def build_name_map(manifest):
    name_map = {}
    for module in manifest.get("modules", []):
        mod = module["name"]
        name_map[mod] = mod
        for proc in module.get("procedures", []):
            name_map[f"{mod}.{proc['name']}"] = proc["name"]
    return name_map


# ---------------------------------------------------------------------------
# 7. hub_analysis.json — connectivity metrics per module
# ---------------------------------------------------------------------------
def build_hub_analysis(manifest, call_graph_edges):
    all_modules = {m["name"] for m in manifest.get("modules", [])}

    inbound = defaultdict(int)
    outbound = defaultdict(int)
    unique_callers = defaultdict(set)
    unique_callees = defaultdict(set)

    for edge in call_graph_edges:
        src, tgt = edge["source_module"], edge["target_module"]
        if src != tgt:
            outbound[src] += 1
            inbound[tgt] += 1
            unique_callers[tgt].add(src)
            unique_callees[src].add(tgt)

    analysis = []
    for mod in sorted(all_modules):
        analysis.append({
            "module": mod,
            "inbound_calls": inbound.get(mod, 0),
            "outbound_calls": outbound.get(mod, 0),
            "unique_callers": len(unique_callers.get(mod, set())),
            "unique_callees": len(unique_callees.get(mod, set())),
        })

    analysis.sort(key=lambda x: x["inbound_calls"], reverse=True)
    return analysis


# ---------------------------------------------------------------------------
# 8. cross_cutting_concerns.json — modules called by >50% of event handlers
# ---------------------------------------------------------------------------
def find_cross_cutting_modules(manifest):
    """Returns set of module names that are cross-cutting concerns."""
    handlers = []
    for module in manifest.get("modules", []):
        for proc in module.get("procedures", []):
            if is_event_handler(proc["name"]):
                handlers.append(proc)

    if not handlers:
        return set(), {"threshold_pct": 50, "total_event_handlers": 0, "concerns": []}

    total = len(handlers)
    threshold = total * 0.5

    module_count = defaultdict(int)
    for proc in handlers:
        called_modules = {c["target_module"] for c in proc.get("calls", [])}
        for mod in called_modules:
            module_count[mod] += 1

    concerns = []
    cc_modules = set()
    for mod, count in sorted(module_count.items(), key=lambda x: -x[1]):
        if count >= threshold:
            cc_modules.add(mod)
            concerns.append({
                "module": mod,
                "called_by_n_handlers": count,
                "percentage": round(count / total * 100, 1),
                "suggested_python_pattern": "decorator or signal",
            })

    report = {
        "threshold_pct": 50,
        "total_event_handlers": total,
        "concerns": concerns,
    }
    return cc_modules, report


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    manifest_path = sys.argv[1] if len(sys.argv) > 1 else "manifest.json"
    output_dir = sys.argv[2] if len(sys.argv) > 2 else "migration"

    print(f"Loading: {manifest_path}")
    manifest = load_manifest(manifest_path)

    print(f"Output:  {output_dir}/\n")
    out = lambda name: os.path.join(output_dir, name)

    # 1 — call graph
    call_graph = build_call_graph(manifest)
    save_json(call_graph, out("call_graph.json"))

    # 2 — translation order
    translation_order = build_translation_order(manifest, call_graph)
    save_json(translation_order, out("translation_order.json"))

    # 3 — module signatures
    module_sigs = build_module_signatures(manifest)
    save_json(module_sigs, out("module_signatures.json"))

    # 8 — cross-cutting concerns (computed before ui_event_map needs it)
    cc_modules, cc_report = find_cross_cutting_modules(manifest)
    save_json(cc_report, out("cross_cutting_concerns.json"))

    # 4 — UI event map (uses cross-cutting module set to separate concerns)
    ui_event_map = build_ui_event_map(manifest, cc_modules)
    save_json(ui_event_map, out("ui_event_map.json"))

    # 5 — data model
    data_model = build_data_model(manifest)
    save_json(data_model, out("data_model.json"))

    # 6 — name map
    name_map = build_name_map(manifest)
    save_json(name_map, out("name_map.json"))

    # 7 — hub analysis
    hub_analysis = build_hub_analysis(manifest, call_graph)
    save_json(hub_analysis, out("hub_analysis.json"))

    # Summary
    mod_count = len(manifest.get("modules", []))
    proc_count = sum(len(m.get("procedures", [])) for m in manifest.get("modules", []))
    tier_count = len(translation_order)

    print(f"\n--- Summary ---")
    print(f"  Modules:              {mod_count}")
    print(f"  Procedures:           {proc_count}")
    print(f"  Call graph edges:     {len(call_graph)}")
    print(f"  Translation tiers:    {tier_count}")
    print(f"  Event handlers:       {len(ui_event_map)}")
    print(f"  Cross-cutting modules:{len(cc_modules)}")

    if cc_modules:
        print(f"  Cross-cutting:        {', '.join(sorted(cc_modules))}")

    # Show first few tiers as preview
    print(f"\n--- Translation order preview ---")
    for tier in translation_order[:5]:
        label = tier.get("label", f"Tier {tier['tier']}")
        mods = tier["modules"]
        preview = ", ".join(mods[:5])
        suffix = f" ... +{len(mods)-5} more" if len(mods) > 5 else ""
        print(f"  {label}: {preview}{suffix}")
    if len(translation_order) > 5:
        print(f"  ... +{len(translation_order)-5} more tiers")


if __name__ == "__main__":
    main()
