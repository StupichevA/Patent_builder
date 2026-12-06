import argparse
import json
import sys
from pathlib import Path

from . import metrics, report


def find_cases(root):
    root = Path(root)
    if (root / "gold.json").exists() or (root / "inputs").is_dir():
        return [root]
    # набор = папка с gold.json или хотя бы с inputs/ (без эталона считаются метрики по документу)
    return sorted(p for p in root.glob("*/") if (p / "gold.json").exists() or (p / "inputs").is_dir())


def evaluate(cases_dir, outputs_dir, report_dir):
    results = {}
    for cdir in find_cases(cases_dir):
        case = metrics.load_case(cdir)
        from . import evalconfig
        out = metrics.load_outputs(Path(outputs_dir) / case["id"], evalconfig.load(cdir, case["gold"])["expected_sections"])
        results[case["id"]] = metrics.evaluate_case(case, out)
    if not results:
        sys.exit(f"В {cases_dir} не найдено наборов (папок с inputs/ или gold.json).")
    md, js = report.build(results)
    report_dir = Path(report_dir)
    report_dir.mkdir(parents=True, exist_ok=True)
    (report_dir / "report.md").write_text(md, encoding="utf-8")
    (report_dir / "report.json").write_text(json.dumps(js, ensure_ascii=False, indent=2), encoding="utf-8")
    print(md)
    return js


def lint(a):
    from . import docxio, quality
    doc = docxio.read_output(a.docx)
    case = {"dir": ".", "id": Path(a.docx).stem, "sdf": a.sdf, "gold": {"n_compounds": a.n} if a.n else {}}
    bad = 0
    for fn in quality.DOC_METRICS:
        r = fn(case, {"doc": doc})
        print(f"{'OK ' if r['passed'] else 'ERR'} {r['title']}: {r['value']}")
        for d in r["details"].get("defects", r["details"].get("hits", []))[:12]:
            print("     -", d.get("type", d.get("code")), "|", d.get("context"))
        bad += 0 if r["passed"] else 1
    return 1 if bad else 0


def main(argv=None):
    ap = argparse.ArgumentParser(prog="patent_eval", description="Оценка качества инструмента сборки патентных заявок")
    sub = ap.add_subparsers(dest="cmd", required=True)
    ev = sub.add_parser("evaluate", help="посчитать метрики по уже полученным результатам инструмента")
    ev.add_argument("--cases", default="cases")
    ev.add_argument("--outputs", default="outputs")
    ev.add_argument("--report", default="report")
    rn = sub.add_parser("run", help="прогнать инструмент Patent Builder на всех наборах и посчитать метрики")
    rn.add_argument("--repo", required=True, help="путь к папке репозитория Patent_builder")
    rn.add_argument("--cases", default="cases")
    rn.add_argument("--outputs", default="outputs")
    rn.add_argument("--report", default="report")
    rn.add_argument("--preset", default="broad", choices=["narrow", "medium", "broad"], help="уровень формулы Маркуша для прогона")
    rn.add_argument("--llm", default="none", choices=["none", "groq", "openai", "gemini"])
    rn.add_argument("--api-key", default="")
    ln = sub.add_parser("lint", help="проверить один DOCX без эталона: чистота, коды, формула, определения, раскрытие данных")
    ln.add_argument("docx")
    ln.add_argument("--sdf", help="SDF проекта (нужен, чтобы искать утечки внутренних кодов по заголовкам записей)")
    ln.add_argument("--n", type=int, help="ожидаемое число соединений")
    a = ap.parse_args(argv)
    if a.cmd == "lint":
        sys.exit(lint(a))
    if a.cmd == "run":
        from adapters import patent_builder
        for cdir in find_cases(a.cases):
            case = metrics.load_case(cdir)
            print(f"[run] {case['id']} ...", flush=True)
            patent_builder.run_case(a.repo, cdir, Path(a.outputs) / case["id"], a.preset, a.llm, a.api_key)
    evaluate(a.cases, a.outputs, a.report)


if __name__ == "__main__":
    main()
