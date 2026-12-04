import json
from datetime import date


def fmt(v):
    if v is None:
        return "—"
    if isinstance(v, float):
        return f"{v:.1%}"
    return str(v)


def build(all_results):
    """all_results: {case_id: [metric results]} -> (markdown, json-совместимый dict)."""
    cases = list(all_results)
    names = [r["name"] for r in next(iter(all_results.values()))]
    lines = [f"# Отчёт об оценке качества ({date.today().isoformat()})", "",
             "| Метрика | Цель MVP | " + " | ".join(cases) + " | Итог |", "|---|---|" + "---|" * (len(cases) + 1)]
    summary = {}
    for i, name in enumerate(names):
        row = [all_results[c][i] for c in cases]
        applicable = [r for r in row if r["applicable"]]
        ok = None if not applicable else all(r["passed"] for r in applicable)
        summary[name] = ok
        cells = []
        for r in row:
            mark = "" if r["passed"] is None else (" ✅" if r["passed"] else " ❌")
            cells.append(fmt(r["value"]) + mark)
        verdict = "н/п" if ok is None else ("✅ достигнута" if ok else "❌ не достигнута")
        lines.append(f"| {row[0]['title']} | {row[0]['target']} | " + " | ".join(cells) + f" | {verdict} |")
    lines += ["", "н/п — метрика не применима ни к одному набору.", "", "## Подробности по провалам", ""]
    any_fail = False
    for c in cases:
        for r in all_results[c]:
            if r["applicable"] and not r["passed"]:
                any_fail = True
                lines += [f"### {c}: {r['title']}", "", "```json", json.dumps(r["details"], ensure_ascii=False, indent=2)[:2500], "```", ""]
    if not any_fail:
        lines.append("Провалов нет.")
    lines += ["", "## Не применимо", ""]
    for c in cases:
        for r in all_results[c]:
            if not r["applicable"]:
                lines.append(f"- {c} / {r['title']}: {r['details'].get('reason')}")
    return "\n".join(lines) + "\n", {"cases": all_results, "summary": summary}
