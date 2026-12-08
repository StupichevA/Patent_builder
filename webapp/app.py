#!/usr/bin/env python3
"""
Patent Builder: простой локальный веб-интерфейс.

Запуск:
    pip install -r requirements.txt
    python webapp/app.py            # откроется http://127.0.0.1:5000

Что делает:
  /api/analyze  - принимает загруженные файлы, разбирает их кодом patent_builder.py,
                  считает формулу Маркуша (markush_builder.py, нужен RDKit), определяет
                  подтверждённые/гипотетические соединения, возвращает всё для конструктора;
  /api/build    - принимает выбор пользователя из конструктора, собирает DOCX со структурами
                  и формулой, затем полный проект заявки (patent_builder.py);
  /download/... - отдаёт готовые файлы.

Данные остаются на вашем компьютере (кроме запросов к LLM, если вы их включили).
"""
import base64
import json
import os
import re
import sys
import tempfile
import time
import threading
import traceback
import uuid
import webbrowser
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "build_docx"))

from flask import Flask, abort, jsonify, request, send_from_directory  # noqa: E402

import activity_results as ar  # noqa: E402
import case_config as cc  # noqa: E402
import project_inputs as pi  # noqa: E402
import patent_builder as pb  # noqa: E402

WORK = Path(tempfile.gettempdir()) / "patent_builder_web"
WORK.mkdir(exist_ok=True)
app = Flask(__name__, static_folder=str(Path(__file__).parent / "static"), static_url_path="")
app.config["MAX_CONTENT_LENGTH"] = 300 * 1024 * 1024
app.json.sort_keys = False  # сохраняем порядок разделов заявки
SESSIONS = {}
ENV_LOCK = threading.Lock()
DOWNLOADS = {"patent_draft.docx", "patent_draft.report.json", "structures.docx"}


# ----------------------------------------------------------------------------- вспомогательное

def chem():
    """RDKit-зависимые модули импортируем лениво, чтобы дать понятную ошибку."""
    try:
        import markush_builder as mb
        import build_docx as bd
    except ImportError as exc:
        raise RuntimeError("Не найден RDKit (нужен для формулы Маркуша и рисунков). "
                           "Установите: conda install -c conda-forge rdkit  или  pip install rdkit") from exc
    return mb, bd


def safe_name(name):
    name = Path(name).name
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name) or "file"


ALLOWED = {".docx", ".pdf", ".xlsx", ".xlsm", ".csv", ".tsv", ".sdf", ".mol", ".txt", ".md", ".json"}


def pick_sdf(paths, notes, wd=None):
    """Структуры: первый SDF; если SDF нет, отдельные MOL-файлы склеиваются в один SDF."""
    sdfs = [p for p in paths if p.suffix.lower() == ".sdf"]
    if sdfs:
        if len(sdfs) > 1:
            notes.append(f"Загружено несколько SDF: использован «{sdfs[0].name}», остальные пропущены, чтобы не дублировать соединения.")
        return sdfs[0]
    mols = sorted(p for p in paths if p.suffix.lower() == ".mol")
    if not mols or wd is None:
        return None
    merged = wd / "uploads" / "structures_from_mol.sdf"
    merged.write_text("".join(m.read_text(encoding="utf-8", errors="replace").rstrip() + "\n$$$$\n" for m in mols), encoding="utf-8")
    notes.append(f"Структуры собраны из {len(mols)} MOL-файлов в алфавитном порядке имён; порядок задаёт нумерацию соединений.")
    return merged


def is_synthesis_note(path):
    if path.suffix.lower() != ".docx":
        return False
    try:
        import docx
        d = docx.Document(str(path))
        n = sum(1 for p in d.paragraphs if p.style.name.lower().startswith("heading") and re.search(r"(Соединение|Compound|Example)\s*\d+", p.text, flags=re.I))
        return n >= 2
    except Exception:
        return False


def b64(png):
    return base64.b64encode(png).decode("ascii")


def build_pool(mk):
    """Объединение трёх вариантов формулы в один список определений по позициям (для конструктора)."""
    positions = {}
    for lv in ("narrow", "medium", "broad"):
        for pos, defs in mk["levels"][lv]["positions"].items():
            pool = positions.setdefault(pos, {})
            for d in defs:
                k = (d["text"], d["kind"])
                e = pool.setdefault(k, {"text": d["text"], "kind": d["kind"], "cls": d["class"], "examples": [], "levels": []})
                e["levels"].append(lv)
                e["examples"] = sorted(set(e["examples"]) | set(d["examples"]))
    return {p: list(v.values()) for p, v in positions.items()}


# ----------------------------------------------------------------------------- API

@app.get("/")
def index():
    return send_from_directory(app.static_folder, "index.html")


@app.post("/api/analyze")
def analyze():
    try:
        files = request.files.getlist("files")
        if not files:
            return jsonify(error="Файлы не загружены."), 400
        t_start = time.time()
        token = uuid.uuid4().hex[:12]
        wd = WORK / token
        (wd / "uploads").mkdir(parents=True)
        paths, notes = [], []
        for f in files:
            p = wd / "uploads" / safe_name(f.filename)
            f.save(p)
            paths.append(p)
        sdf = pick_sdf(paths, notes, wd)
        if sdf is None:
            return jsonify(error="Нужен хотя бы один файл со структурами соединений (SDF или MOL)."), 400
        cfg_path = cc.find_config(paths)
        try:
            cfg = cc.load_config(cfg_path)
        except Exception as exc:
            return jsonify(error=f"Файл {cc.CONFIG_NAME} не прочитан: {exc}"), 400
        if cfg_path:
            notes.append(f"Параметры заявки взяты из {cfg_path.name}: " + (f"мишень {cfg.target}" if cfg.target else "мишень не указана") + ".")
        else:
            notes.append(f"Файл {cc.CONFIG_NAME} не найден: мишень и заболевание в тексте заявки не упоминаются, пункты формулы о применении не создаются. "
                         "Чтобы они появились, добавьте этот файл к материалам (пример: examples/case_config_usp1.json).")
        paths = [p for p in paths if p.name.lower() != cc.CONFIG_NAME]
        skipped = [p.name for p in paths if p.suffix.lower() not in ALLOWED]
        if skipped:
            notes.append("Пропущены файлы неподдерживаемого типа: " + ", ".join(skipped))
        # структуры берутся только из выбранного SDF; остальные SDF/MOL в разбор текста не попадают
        used = [p for p in paths if p.suffix.lower() in ALLOWED and p.suffix.lower() not in (".sdf", ".mol")] + [sdf]
        used.sort(key=lambda p: (p.suffix.lower() != ".docx", p.suffix.lower() == ".sdf"))  # записки первыми: LLM видит их в первую очередь

        # рабочий формат: записка на каждое соединение (ISM0247.docx), файл на каждый тест, отдельные методики
        project = {"notes": {}, "methods": {}, "assays": [], "ignored": []}
        sdf_titles = [r.lstrip("\n").split("\n")[0].strip() for r in sdf.read_text(encoding="utf-8", errors="replace").split("$$$$") if r.strip()]
        codes = {t for t in sdf_titles if pi.CODE_RE.fullmatch(t)}
        if codes:
            for p in list(used):
                if p.suffix.lower() == ".docx":
                    c = pi.classify_docx(p, codes, cfg)
                    if c["kind"] == "compound_note":
                        project["notes"][c["code"]] = p
                    elif c["kind"] != "unknown" and c["kind"] not in ("compound_note", "instructions"):
                        project["methods"][c["kind"]] = p
                    elif c["kind"] == "instructions":
                        project["ignored"].append(p.name)
                        project.setdefault("ignored_paths", []).append(p)
                    else:
                        continue
                    used.remove(p)
                elif p.suffix.lower() in (".xlsx", ".xlsm", ".csv", ".tsv"):
                    a = ar.load_assay_file(p, cfg)
                    if a:
                        project["assays"].append(a)
                        used.remove(p)
        project_mode = bool(project["notes"])
        if project["ignored"]:
            notes.append("Не используется как источник текста заявки: " + ", ".join(project["ignored"]) + " (указания внутри проекта).")
        # файл результатов испытаний (XLSX/CSV с колонками тестов активности и hERG): точные цифры в LLM и в разбор текста не попадают
        results = None
        for p in list(used) if not project_mode or not project["assays"] else []:
            if p.suffix.lower() in (".xlsx", ".xlsm", ".csv", ".tsv"):
                r = ar.load_results(p, cfg)
                if r:
                    results = r
                    used.remove(p)
                    notes.append(f"Распознан файл результатов испытаний «{p.name}»: соединений {len(r['compounds'])}, контрольных образцов {len(r['controls'])}. "
                                 "В заявку попадут категории активности, точные значения не раскрываются.")
                    break
        # повреждённые и пустые файлы пропускаются с понятным сообщением, а не роняют сборку
        readable, bad = [], set()
        for p in used:
            if p.suffix.lower() in (".sdf", ".mol"):
                readable.append(p)
                continue
            try:
                pb.parse_inputs(pb.expand_inputs([str(p)]))
                readable.append(p)
            except Exception as exc:
                bad.add(p)
                notes.append(f"Файл «{p.name}» не прочитан и пропущен ({type(exc).__name__}): проверьте, что он не повреждён.")
        used = readable
        paths = [p for p in paths if p not in bad]
        mb, bd = chem()
        sources = pb.expand_inputs([str(p) for p in used])
        fragments, rows, structures = pb.parse_inputs(sources)
        compounds = pb.build_compounds(structures, rows)
        mols = mb.load_mols(str(sdf))
        if len(mols) < 2:
            return jsonify(error="В SDF меньше двух читаемых структур: формулу Маркуша построить нельзя."), 400
        mk = mb.compute_json(mols, rules=cfg.markush_rules or None, extensions=cfg.markush_extensions)
        if cfg.markush_rules or cfg.markush_extensions is not None:
            notes.append("Определения заместителей для широкого варианта взяты из case_config.json (" + ", ".join(sorted(cfg.markush_rules)) + ("; расширения: " + (", ".join(cfg.markush_extensions) or "нет") if cfg.markush_extensions is not None else "") + "). Проверьте формулировки перед подачей.")
        if cfg.term_overrides:
            notes.append("Определения терминов в Detailed Description заменены из case_config.json: " + ", ".join(sorted(cfg.term_overrides)) + ".")
        pool = build_pool(mk)

        # Все данные берутся только из SDF и двух записок. Соединение подтверждено, если синтез описан с LC-MS и ЯМР.
        exp_status, exp_warnings, bio_paras, exp_match = {}, [], [], {}
        notes_data, cands, free_notes = {}, {}, []
        syn = next((p for p in paths if is_synthesis_note(p)), None) if not project_mode else None
        code_to_no, methods_general, methods_assays = {}, [], []
        if project_mode:
            import extract_experimental as ee
            masses = ee.sdf_masses(str(sdf))
            code_to_no = {m["title"]: j for j, m in masses.items() if pi.CODE_RE.fullmatch(m.get("title", ""))}
            props = {i + 1: c.properties for i, c in enumerate(compounds)}
            parsed = {code: pi.parse_compound_note(path) for code, path in project["notes"].items()}
            ev = pi.evaluate_notes(parsed, masses, props, code_to_no)
            exp_status, exp_match, notes_data = ev["status"], ev["match"], ev["data"]
            exp_warnings.extend(ev["warnings"])
            for j, d in ev["data"].items():
                if exp_status.get(j) and 0 < j <= len(compounds):
                    compounds[j - 1].synthesis = d["paragraphs"]
            free_notes = [{"no": j, "mh": notes_data[j]["final_lcms"] or "—"} for j in sorted(notes_data) if not exp_status.get(j)]
            cands = {f["no"]: [f["no"]] for f in free_notes}
            grads = sorted({g for nd in parsed.values() for g in nd["gradients"]})
            notes.append(f"Рабочий формат: записок о синтезе {len(parsed)}, подтверждено {sum(1 for v in exp_status.values() if v)} из {len(code_to_no)}. "
                         "Внутренние коды из файлов в заявку не попадают: соединения нумеруются по порядку записей SDF.")
            if "lcms" in project["methods"]:
                methods_general.append(("General Methods: LC-MS", [pi.scrub_codes(t, code_to_no) for t in pi.method_paragraphs(project["methods"]["lcms"])]))
                if grads:
                    notes.append("В записках используются градиенты LC-MS с начальным содержанием воды: " + ", ".join(f"{g}%" for g in grads) + ".")
            else:
                notes.append("Не найден файл с настройками LC-MS: раздел General Methods не будет добавлен.")
            by_kind = {a["kind"]: a for a in project["assays"]}
            kinds_present = ar.assay_order([k for k in list(by_kind) + list(project["methods"]) if k != "lcms"])
            for kind in kinds_present:
                paras = list(by_kind[kind]["protocol"]) if kind in by_kind else []
                if kind in project["methods"]:
                    paras = pi.method_paragraphs(project["methods"][kind]) + paras
                if paras:
                    title = ar.assay_title(kind, {"titles": {kind: by_kind[kind].get("title")} if kind in by_kind else {}}, cfg)
                    methods_assays.append((title, [pi.scrub_codes(t, code_to_no) for t in paras]))
            if project["assays"]:
                results = ar.resolve_codes(ar.merge_assays(project["assays"]), code_to_no)
                notes.append(f"Распознаны файлы результатов испытаний ({', '.join(a['file'] for a in project['assays'])}): "
                             f"соединений с данными {len(results['compounds'])}, контрольных образцов {len(results['controls'])}. "
                             "В заявку попадут категории активности, точные значения для серии не раскрываются.")
        if syn:
            try:
                import extract_experimental as ee
                secs = ee.parse_synthesis(str(syn), str(wd / "schemes"))
                summ = {no: ee.summarize_compound(no, s) for no, s in sorted(secs.items())}
                masses = ee.sdf_masses(str(sdf))
                assign, conf = ee.map_to_sdf(summ, masses)
                # Если порядок SDF почти не совпадает с запиской (файл перемешан), сопоставление по массе допустимо,
                # но только однозначное: масса уникальна и среди структур, и среди записей, а сумма интегралов ЯМР равна числу H.
                with_lcms = [n for n, v in summ.items() if v["final_lcms"] is not None]
                by_order = sum(1 for n in assign if conf[n] == "порядок + масса")
                shuffled = bool(with_lcms) and by_order / len(with_lcms) < 0.3
                for no, j in assign.items():
                    mh = summ[no]["final_lcms"]
                    n_struct = sum(1 for m in masses.values() if abs(m["mh"] - mh) <= 0.6)
                    n_notes = sum(1 for v in summ.values() if v["final_lcms"] is not None and abs(v["final_lcms"] - mh) <= 0.6)
                    nmr0 = summ[no]["nmr"]
                    unique = n_struct == 1 and n_notes == 1 and nmr0 is not None and nmr0["integral_sum"] == masses[j]["h"]
                    by_mass_only = conf[no].startswith("только масса")
                    if (by_mass_only and not (shuffled and unique)) or (shuffled and not by_mass_only and not unique):
                        # порядок не совпал или масса неоднозначна (изомеры): автоматически не подтверждаем
                        exp_warnings.append({"severity": "warning", "message": f"Раздел {no} записки синтетика сопоставлен со структурой {j} только по массе или неоднозначно "
                                             "(возможен изомер): соединение оставлено гипотетическим, проверьте вручную и при необходимости смените статус."})
                        exp_match[j] = {"note_no": no, "basis": conf[no] + " (не применено)"}
                        continue
                    if shuffled and by_mass_only:
                        exp_warnings.append({"severity": "review", "message": f"Порядок структур в SDF не совпадает с запиской: раздел {no} сопоставлен со структурой {j} "
                                             "по уникальной массе и сумме интегралов ЯМР. Проверьте вручную."})
                        conf[no] = "уникальная масса + ЯМР"
                    ok = summ[no]["final_lcms"] is not None and summ[no]["nmr"] is not None
                    exp_status[j] = ok
                    exp_match[j] = {"note_no": no, "basis": conf[no], "final_lcms": summ[no]["final_lcms"],
                                    "yield_pct": summ[no]["final_yield_pct"],
                                    "nmr_integral": (summ[no]["nmr"] or {}).get("integral_sum")}
                    if 0 < j <= len(compounds):
                        compounds[j - 1].synthesis = [x["text"] for x in secs[no]["paragraphs"]]
                    nmr = summ[no]["nmr"]
                    if nmr and j in masses and nmr["integral_sum"] != masses[j]["h"]:
                        exp_warnings.append({"severity": "warning", "message": f"Соединение {j}: сумма интегралов ЯМР ({nmr['integral_sum']}H) не совпадает с числом H в структуре ({masses[j]['h']}H)."})
                    amb = sorted({f["quote"] for f in summ[no]["flags"] if f["kind"] == "неоднозначность исходной записи"})
                    if amb:
                        exp_warnings.append({"severity": "review", "message": f"Соединение {j}: в записке синтетика есть неоднозначность, проверьте перевод: «{amb[0]}»."})
                for no, v in summ.items():
                    notes_data[no] = {"paragraphs": [x["text"] for x in secs[no]["paragraphs"]], "final_lcms": v["final_lcms"],
                                      "yield_pct": v["final_yield_pct"], "nmr_integral": (v["nmr"] or {}).get("integral_sum")}
                applied_notes = {m["note_no"] for m in exp_match.values() if "не применено" not in m["basis"]}
                free_notes = [{"no": no, "mh": v["final_lcms"]} for no, v in sorted(summ.items())
                              if no not in applied_notes and v["final_lcms"] is not None]
                for j, m in masses.items():
                    if exp_status.get(j):
                        continue
                    cands[j] = [f["no"] for f in free_notes if abs(f["mh"] - m["mh"]) <= 0.6]
                lost = sorted(set(summ) - set(assign))
                if lost:
                    exp_warnings.append({"severity": "warning", "message": "Разделы записки синтетика не удалось сопоставить со структурами SDF: соединения " + ", ".join(map(str, lost)) + "."})
            except Exception as exc:  # не критично
                notes.append(f"Записка синтетика не разобрана автоматически: {exc}")
        elif not project_mode:
            notes.append("Не найдено описание методов получения (записка синтетика): все соединения будут считаться неподтверждёнными.")
        if project_mode:  # протоколы уже собраны из файлов тестов и методик; нераспознанный DOCX считается протоколом
            bio = next((p for p in used if p.suffix.lower() == ".docx"), None)
            if not bio and not methods_assays:
                notes.append("Не найдены протоколы испытаний: раздел с биологическими методами будет пустым.")
        else:
            bio = next((p for p in paths if p.suffix.lower() == ".docx" and p != syn), None)
        if bio:
            import docx as _docx
            bio_paras = [x.text.strip() for x in _docx.Document(str(bio)).paragraphs if x.text.strip()]
        elif not project_mode:
            notes.append("Не найдены протоколы испытаний (записка биолога): раздел с биологическими методами будет пустым.")

        by_idx = dict(mols)
        comps = []
        for idx, mol in mols:
            ok = bool(exp_status.get(idx))
            comps.append({
                "id": idx, "label": str(idx), "code": {v: k for k, v in code_to_no.items()}.get(idx),
                "status": "confirmed" if ok else "prophetic",
                "reason": "описан синтез, есть LC-MS и ЯМР" if ok else "синтез с LC-MS и ЯМР не найден",
                "note_no": exp_match[idx]["note_no"] if ok else None,
                "candidates": cands.get(idx, []),
                "sub": mk["substituents"].get(str(idx), {}),
                "img": b64(bd.draw_mol_png(by_idx[idx], size=(300, 220))),
            })
        ref = mk["reference"]
        formula_img = b64(bd.draw_formula_png(by_idx[ref["sdf_index"]], ref["core_to_atom"], mk["core_labels"], size=(700, 440)))

        infer_texts = [t for _title, paras_ in (methods_general + methods_assays) for t in paras_]
        infer_texts += [a["title"] for a in project["assays"] if a.get("title")] + [a["file"] for a in project["assays"]]
        for ign in project.get("ignored_paths", []):
            try:
                infer_texts += [t for _, t in pi._paragraphs(ign)]
            except Exception:
                pass
        infer_texts += [f.text[:600] for f in fragments if f.kind != "structure" and not project_mode][:40]
        SESSIONS[token] = {"infer_texts": infer_texts, "cfg": cfg, "dir": wd, "sources": sources, "sdf": sdf, "mk": mk, "compounds": compounds,
                           "fragments": fragments, "notes": notes, "bio": bio_paras, "exp_warnings": exp_warnings,
                           "results": results, "project_mode": project_mode, "code_to_no": code_to_no, "methods_general": methods_general,
                           "methods_assays": methods_assays, "exp_match": exp_match, "notes_data": notes_data, "n_structures": len(structures), "analyze_s": time.time() - t_start}
        if mk.get("bridges"):
            notes.append("Часть заместителей соединена с ядром в нескольких точках (мостики, переменное кольцо): "
                         "они не вошли в конструктор и требуют ручного описания.")
        return jsonify(token=token, files=[p.name for p in used], compounds=comps, free_notes=free_notes,
                       variable_atoms=mk["variable_atoms"], positions=pool, formula_img=formula_img, class_sizes=cfg.class_sizes,
                       notes=notes, counts={"fragments": len(fragments), "rows": len(rows), "structures": len(structures)})
    except Exception as exc:
        traceback.print_exc()
        return jsonify(error=str(exc)), 500


@app.post("/api/build")
def build():
    try:
        t_build = time.time()
        data = request.get_json(force=True)
        st = SESSIONS.get(data.get("token"))
        if not st:
            return jsonify(error="Сессия не найдена: загрузите файлы заново."), 400
        mb, bd = chem()
        out = st["dir"] / "out"
        mk_dir = out / "markush"
        mk_dir.mkdir(parents=True, exist_ok=True)
        (mk_dir / "markush.json").write_text(json.dumps(st["mk"], ensure_ascii=False), encoding="utf-8")
        sel = data["selection"]
        (out / "selection.json").write_text(json.dumps(sel, ensure_ascii=False, indent=2), encoding="utf-8")
        structures_docx = out / "structures.docx"
        bd.build(str(st["sdf"]), str(mk_dir), "broad", None, str(structures_docx), False, 3, None,
                 selection_path=str(out / "selection.json"))

        compounds, fragments = st["compounds"], st["fragments"]
        # ручной выбор раздела записки для структуры: {id структуры: номер раздела или ""}
        chosen = {}
        for cid, no in (data.get("assignments") or {}).items():
            idx = int(cid) - 1
            if not 0 <= idx < len(compounds):
                continue
            if str(no) == "":
                compounds[idx].synthesis = []
                st["exp_match"].pop(int(cid), None)
                continue
            nd = st["notes_data"].get(int(no))
            if nd:
                compounds[idx].synthesis = nd["paragraphs"]
                st["exp_match"][int(cid)] = {"note_no": int(no), "basis": "выбрано вручную", "final_lcms": nd["final_lcms"],
                                             "yield_pct": nd["yield_pct"], "nmr_integral": nd["nmr_integral"]}
                chosen.setdefault(int(no), []).append(int(cid))
        manual_warnings = [{"severity": "warning", "message": f"Раздел {no} записки назначен нескольким соединениям: {', '.join(map(str, ids))}."}
                           for no, ids in chosen.items() if len(ids) > 1]
        manual_warnings += [{"severity": "review", "message": f"Соединение {cid}: раздел записки {no} выбран вручную, проверьте соответствие."}
                            for no, ids in chosen.items() for cid in ids]
        client = None
        if data.get("use_llm"):
            provider = data.get("provider", "groq")
            var = pb.PROVIDERS.get(provider, pb.PROVIDERS["groq"])["env"]
            with ENV_LOCK:
                old = os.environ.get(var)
                if data.get("api_key"):
                    os.environ[var] = data["api_key"].strip()
                try:
                    client = pb.LLMClient(provider, None)
                finally:
                    if old is None:
                        os.environ.pop(var, None)
                    else:
                        os.environ[var] = old
        code_to_no = st.get("code_to_no") or {}
        cfg, infer_notes = pb.infer_case_config(client, [pi.scrub_codes(t, code_to_no) for t in st.get("infer_texts", [])], st["cfg"])
        mctx = pb.markush_context(structures_docx)
        fallback = pb.deterministic_sections(fragments, compounds, cfg, mctx["lines"], mctx["dependents"])
        # в LLM уходят только факты без внутренних кодов и без структурных записей с кодами
        llm_fragments = [f for f in fragments if not (st.get("project_mode") and f.kind == "structure")]
        facts = pb.compact_facts(llm_fragments, compounds, 50000)
        facts = json.loads(pi.scrub_codes(json.dumps(facts, ensure_ascii=False), code_to_no))
        review_notes: list = []
        sections = pb.generate_sections(client, facts, fallback, compounds, review_notes, cfg, mctx["lines"])
        examples = pb.build_examples(client, compounds, st["bio"], st.get("methods_general"), st.get("methods_assays"))
        # страховка: ни один внутренний код не должен дойти до документа
        sections = {k: pi.scrub_codes(v, code_to_no) for k, v in sections.items()}
        for key in ("general", "intermediates", "bio", "text"):
            examples[key] = pi.scrub_codes(examples.get(key, ""), code_to_no)
        examples["by_compound"] = {k: pi.scrub_codes(v, code_to_no) for k, v in examples["by_compound"].items()}
        if examples["text"]:
            sections["EXAMPLES"] = examples["text"]
        docx_path = out / "patent_draft.docx"
        activity = ar.build_tables(st["results"], len(compounds), cfg) if st.get("results") else None
        pb.write_docx(docx_path, sections, compounds, st["sources"], structures_docx, examples=examples, activity=activity, cfg=cfg)
        source_text = "\n".join(f.text for f in fragments if f.source.lower().endswith(".docx"))
        if st.get("project_mode"):
            source_text += "\n" + "\n".join(t for d in st["notes_data"].values() for t in d["paragraphs"])
            source_text += "\n" + "\n".join(t for _, ps in (st.get("methods_general") or []) + (st.get("methods_assays") or []) for t in ps)
        warnings = pb.validate(sections, compounds, source_text=source_text, generated_text=examples["text"])
        leaks = pi.find_leaks("\n".join(list(sections.values()) + [examples["text"]]), code_to_no)
        if leaks or "[CODE REMOVED]" in examples["text"]:
            warnings.append({"severity": "error", "message": "В тексте заявки найден внутренний код или след его удаления: " + ", ".join(leaks or ["[CODE REMOVED]"]) + ". Проверьте исходные файлы."})
        if activity:
            warnings.extend({"severity": "warning", "message": m} for m in activity["warnings"])
            proph = [c.patent_id for c in compounds if not c.synthesis and st["results"]["compounds"].get(c.patent_id)]
            if proph:
                warnings.append({"severity": "review", "message": "Для гипотетических соединений (без синтеза) в файле есть результаты испытаний: "
                                 + ", ".join(map(str, proph)) + ". Проверьте, что они получены."})
        warnings.extend(review_notes)
        warnings.extend(examples.get("notes", []))
        if client is not None:
            warnings.extend(pb.llm_fact_review(client, sections, compounds, cfg))
        warnings.append({"severity": "review", "message": "Background не содержит анализа предшествующего уровня техники: добавьте его вручную."})
        warnings.extend(infer_notes)
        if mctx["unsupported"]:
            warnings.append({"severity": "review", "message": "Определения формулы без экспериментальных примеров (расширения широкого варианта): "
                             + "; ".join(mctx["unsupported"]) + ". В тексте они не помечены: подтвердите или удалите."})
        warnings.append({"severity": "review", "message": "Разделы о солях, композициях и введении написаны типовыми формулировками без доз: уточните их у патентного поверенного."})
        if not cfg.configured and not infer_notes:
            warnings.append({"severity": "review", "message": "Параметры заявки (case_config.json) не заданы: мишень и заболевание в тексте не упомянуты, "
                                                              "пункты формулы о применении не созданы, названия тестов взяты из имён файлов."})
        warnings.extend(st.get("exp_warnings", []))
        warnings.extend(manual_warnings)
        risk = sel.get("risk", {})
        cov = sel.get("metrics", {}).get("coverage", 1)
        if cov < 1:
            warnings.insert(0, {"severity": "error", "message": f"Выбранная формула Маркуша покрывает не все соединения ({cov:.0%}): "
                                                               "примеры выпадут из притязаний."})
        n_proph = sum(1 for v in sel.get("compound_status", {}).values() if v != "confirmed")
        if n_proph:
            warnings.append({"severity": "review", "message": f"{n_proph} соединений отмечены как не подтверждённые экспериментально: "
                                                              "в тексте они должны быть описаны как гипотетические (prophetic examples)."})
        if risk:
            warnings.append({"severity": "review", "message": f"Выбранный уровень риска формулы Маркуша: {risk.get('band')} ({risk.get('score')}/100)."})
        report = {"warnings": warnings, "selection_risk": risk, "notes": st["notes"]}
        (out / "patent_draft.report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        manifest = {
            "case_config": cfg.to_dict(),
            "case_files": [p.name for p in st["sources"]],
            "n_structures_parsed": st["n_structures"],
            "compounds": [{"id": c.patent_id, "confirmed": sel.get("compound_status", {}).get(str(c.patent_id)) == "confirmed",
                           **{k: v for k, v in st["exp_match"].get(c.patent_id, {}).items()}} for c in compounds],
            "used_llm": bool(data.get("use_llm")),
            "project_mode": bool(st.get("project_mode")),
            "internal_codes": {str(v): k for k, v in code_to_no.items()},  # только для работы внутри проекта, не публиковать
            "elapsed_s": round(st["analyze_s"] + (time.time() - t_build), 2),
        }
        (out / "run_manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
        t = data["token"]
        return jsonify(sections={k: v.replace(pb.FORMULA_MARK, "").replace("\n\n\n\n", "\n\n") for k, v in sections.items()}, warnings=warnings,
                       downloads={"docx": f"/download/{t}/patent_draft.docx", "report": f"/download/{t}/patent_draft.report.json",
                                  "structures": f"/download/{t}/structures.docx"})
    except Exception as exc:
        traceback.print_exc()
        return jsonify(error=str(exc)), 500


@app.get("/download/<token>/<name>")
def download(token, name):
    st = SESSIONS.get(token)
    if not st or name not in DOWNLOADS:
        abort(404)
    return send_from_directory(st["dir"] / "out", name, as_attachment=True)


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "5000"))
    threading.Timer(1.0, lambda: webbrowser.open(f"http://127.0.0.1:{port}")).start()
    app.run(host="127.0.0.1", port=port, debug=False)
