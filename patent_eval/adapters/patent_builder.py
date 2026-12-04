"""Адаптер: прогоняет Patent Builder (веб-приложение) на одном наборе без браузера.
Нужны RDKit и зависимости репозитория (pip install -r requirements.txt)."""
import io
import json
import shutil
import sys
import time
from pathlib import Path

def _looks_like_repo(base):
    return (base / "webapp" / "app.py").exists() and (base / "patent_builder.py").exists()


def find_repo(repo):
    """Папка проекта, где лежат patent_builder.py и webapp/app.py: ищет в указанной папке, во вложенных (до 4 уровней) и рядом."""
    repo = Path(repo).resolve()
    roots = [repo] + ([repo.parent] if repo.parent != repo else [])
    for root in roots:
        if not root.exists():
            continue
        if _looks_like_repo(root):
            return root
        for app in root.rglob("app.py"):
            base = app.parent.parent
            if app.parent.name == "webapp" and _looks_like_repo(base) and len(app.relative_to(root).parts) <= 5:
                return base
    listing = ", ".join(sorted(x.name for x in repo.iterdir())[:30]) if repo.exists() else "папка не существует"
    raise SystemExit(
        f"Не найдено веб-приложение Patent Builder.\nИскал webapp\\app.py вместе с patent_builder.py в {repo} (включая вложенные папки) и рядом.\n"
        f"В указанной папке лежит: {listing}\n"
        "Распакуйте архивы patent_builder_web_v*.zip в папку репозитория (с заменой файлов), чтобы появилась папка webapp."
    )


PRESET_LEVEL = {"narrow": "narrow", "medium": "medium", "broad": "broad"}


def run_case(repo, case_dir, out_dir, preset="broad", llm="none", api_key=""):
    repo = find_repo(repo)
    sys.path[:0] = [str(repo), str(repo / "webapp")]
    import app as web  # noqa: E402  (веб-приложение Patent Builder)

    client = web.app.test_client()
    inputs = sorted(p for p in (Path(case_dir) / "inputs").glob("*") if p.is_file())
    t0 = time.time()
    r = client.post("/api/analyze", data={"files": [(io.BytesIO(p.read_bytes()), p.name) for p in inputs]},
                    content_type="multipart/form-data")
    j = r.get_json()
    if r.status_code != 200:
        raise RuntimeError(f"analyze: {j.get('error')}")
    status = {c["id"]: c["status"] for c in j["compounds"]}
    positions = {}
    for pos, defs in j["positions"].items():
        chosen = [d for d in defs if PRESET_LEVEL[preset] in d["levels"] and (preset != "broad" or True)]
        positions[pos] = [{"text": d["text"], "supported": any(status.get(e) == "confirmed" for e in d["examples"]),
                           "examples": d["examples"]} for d in chosen]
    selection = {"variable_atoms": j["variable_atoms"], "positions": positions,
                 "metrics": {"coverage": 1, "definitions": sum(map(len, positions.values())), "supported_share": 1, "breadth_log10": 0},
                 "risk": {"score": 0, "band": "н/д"}, "compound_status": {str(k): v for k, v in status.items()}}
    body = {"token": j["token"], "selection": selection, "use_llm": llm != "none", "provider": llm, "api_key": api_key}
    r = client.post("/api/build", data=json.dumps(body), content_type="application/json")
    if r.status_code != 200:
        raise RuntimeError(f"build: {r.get_json().get('error')}")
    wall = time.time() - t0
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    src = web.WORK / j["token"] / "out"
    for name in ("patent_draft.docx", "selection.json", "run_manifest.json", "patent_draft.report.json", "structures.docx"):
        if (src / name).exists():
            shutil.copy(src / name, out_dir / name)
    m = json.loads((out_dir / "run_manifest.json").read_text(encoding="utf-8"))
    m["elapsed_s"] = round(wall, 2)      # полное время, включая ожидание LLM
    (out_dir / "run_manifest.json").write_text(json.dumps(m, ensure_ascii=False, indent=2), encoding="utf-8")
