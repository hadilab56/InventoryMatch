"""
Serveur local pour l'outil de rapprochement d'inventaire.
"""
import io
import json
import time
import uuid
import traceback
import base64
from collections import OrderedDict

from flask import Flask, request, jsonify, render_template, send_from_directory

import reconciliation as engine

app = Flask(__name__, static_folder="static", static_url_path="/static", template_folder=".")

@app.route("/style.css")
def serve_style_css():
    return send_from_directory("static", "style.css")

@app.route("/app.js")
def serve_app_js():
    return send_from_directory("static", "app.js")

DEFAULT_CONFIG_PATH = "config_3.json"

# --------------------------------------------------------------------------
# Cache de session en mémoire : évite de re-uploader les fichiers Excel à
# chaque fois que l'utilisateur ajuste la correspondance des colonnes.
# Stocke les DataFrames BRUTS (juste après lecture, avant tout mapping/
# homogénéisation) pour pouvoir recalculer librement avec une nouvelle
# correspondance. Adapté à un usage local/mono-utilisateur ; on garde un
# nombre limité de sessions pour ne pas laisser grossir la mémoire
# indéfiniment sur un process qui tourne longtemps.
# --------------------------------------------------------------------------
SESSIONS = OrderedDict()
MAX_SESSIONS = 5


def _store_session(base1_raw, base2_raw, config):
    session_id = uuid.uuid4().hex
    SESSIONS[session_id] = {
        "base1_raw": base1_raw,
        "base2_raw": base2_raw,
        "config": config,
        "created": time.time(),
    }
    while len(SESSIONS) > MAX_SESSIONS:
        SESSIONS.popitem(last=False)
    return session_id


def load_default_config():
    with open(DEFAULT_CONFIG_PATH, encoding="utf-8") as f:
        return json.load(f)


def resolve_mapping(base1, base2, config, override):
    """
    Détermine la correspondance des colonnes à utiliser pour CETTE paire de
    fichiers. Priorité :
      1. `override` envoyé par le frontend (l'utilisateur a choisi/ajusté
         manuellement les colonnes pour ce run précis) — le manual_mapping
         du config.json n'est qu'un point de départ par défaut, il peut ne
         plus correspondre du tout à une autre paire de bases.
      2. À défaut, détection automatique / manual_mapping du config.json
         (comportement historique).
    """
    field_mapping = config.get("field_mapping", {})
    base_detection = config.get("base_detection", {})
    scenarios_all = config.get("scenarios", {})
    manual_mapping = config.get("manual_mapping", {})

    if override:
        b1_cols = [c for c in base1.columns if not c.startswith("__")]
        b2_cols = [c for c in base2.columns if not c.startswith("__")]
        b1_over = override.get("base1", {}) or {}
        b2_over = override.get("base2", {}) or {}
        b1_mapping = {k: v for k, v in b1_over.items() if v and v in b1_cols}
        b2_mapping = {k: v for k, v in b2_over.items() if v and v in b2_cols}
        if b1_mapping and b2_mapping:
            return b1_mapping, b2_mapping
        # override vide/invalide -> repli sur la détection habituelle

    return engine.detect_columns_mapping(
        base1, base2, field_mapping, base_detection, scenarios_all, manual_mapping
    )


def compute_preview_payload(base1_raw, base2_raw, config, override):
    b1_mapping, b2_mapping = resolve_mapping(base1_raw, base2_raw, config, override)
    base1, base2, b1_mapping, b2_mapping = engine.apply_lib_standard_homogenization(
        base1_raw.copy(), base2_raw.copy(), b1_mapping, b2_mapping
    )

    b1_cols = [c for c in base1_raw.columns if not c.startswith("__")]
    b2_cols = [c for c in base2_raw.columns if not c.startswith("__")]

    field_diagnostic = engine.field_overlap_diagnostic(base1, base2, b1_mapping, b2_mapping)
    field_mapping = config.get("field_mapping", {})

    return {
        "base1": {
            "rows": len(base1),
            "cols": len(b1_cols),
            "columns": b1_cols,
            "mapping": dict(b1_mapping),
        },
        "base2": {
            "rows": len(base2),
            "cols": len(b2_cols),
            "columns": b2_cols,
            "mapping": dict(b2_mapping),
        },
        "lib_standard_preview": {
            "base1_unique": base1["__LIB_STANDARD_HOM__"].nunique() if "__LIB_STANDARD_HOM__" in base1.columns else None,
            "base2_unique": base2["__LIB_STANDARD_HOM__"].nunique() if "__LIB_STANDARD_HOM__" in base2.columns else None,
        },
        "field_diagnostic": field_diagnostic,
        "fields": list(field_mapping.keys()),
    }


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/config", methods=["GET"])
def get_config():
    try:
        config = load_default_config()
        return jsonify({
            "scenarios": config.get("scenarios", {}),
            "field_mapping": config.get("field_mapping", {}),
            "base_detection": config.get("base_detection", {}),
            "executions": config.get("executions", []),
            "manual_mapping": config.get("manual_mapping", {}),
        })
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/preview", methods=["POST"])
def preview():
    try:
        if "base1" not in request.files or "base2" not in request.files:
            return jsonify({"error": "Les deux fichiers sont requis."}), 400

        base1_file = request.files["base1"]
        base2_file = request.files["base2"]

        override = None
        raw_override = request.form.get("mapping_override")
        if raw_override:
            try:
                override = json.loads(raw_override)
            except json.JSONDecodeError:
                return jsonify({"error": "Le champ 'mapping_override' doit être un JSON valide."}), 400

        config = load_default_config()
        base1_raw = engine.load_base(base1_file)
        base2_raw = engine.load_base(base2_file)

        payload = compute_preview_payload(base1_raw, base2_raw, config, override)
        payload["session_id"] = _store_session(base1_raw, base2_raw, config)

        return jsonify(payload)

    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


@app.route("/api/remap", methods=["POST"])
def remap():
    """
    Recalcule la correspondance des colonnes + le diagnostic de recouvrement
    pour une session déjà uploadée, SANS re-uploader les fichiers. Utilisé
    quand l'utilisateur ajuste manuellement une colonne dans le dashboard.
    """
    try:
        data = request.get_json(force=True, silent=True) or {}
        session_id = data.get("session_id")
        override = data.get("mapping")

        session = SESSIONS.get(session_id)
        if not session:
            return jsonify({"error": "Session expirée ou invalide, merci de ré-uploader les fichiers."}), 400

        payload = compute_preview_payload(
            session["base1_raw"], session["base2_raw"], session["config"], override
        )
        payload["session_id"] = session_id
        return jsonify(payload)

    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


@app.route("/api/rapprocher", methods=["POST"])
def rapprocher():
    try:
        session_id = request.form.get("session_id")
        session = SESSIONS.get(session_id) if session_id else None

        if session is not None:
            base1_raw = session["base1_raw"]
            base2_raw = session["base2_raw"]
            config = session["config"]
        else:
            # Repli : appel direct sans passer par /api/preview d'abord
            # (ex. usage API externe), on exige alors les fichiers.
            if "base1" not in request.files or "base2" not in request.files:
                return jsonify({"error": "Les deux fichiers base1 et base2 sont requis (ou fournir session_id)."}), 400
            base1_raw = engine.load_base(request.files["base1"])
            base2_raw = engine.load_base(request.files["base2"])
            config = load_default_config()

        override = None
        raw_override = request.form.get("mapping_override")
        if raw_override:
            try:
                override = json.loads(raw_override)
            except json.JSONDecodeError:
                return jsonify({"error": "Le champ 'mapping_override' doit être un JSON valide."}), 400

        try:
            selected_scenarios = json.loads(request.form.get("scenarios", "[]"))
        except json.JSONDecodeError:
            return jsonify({"error": "Le champ 'scenarios' doit être une liste JSON valide."}), 400

        if not selected_scenarios:
            return jsonify({"error": "Aucun scénario sélectionné."}), 400

        scenarios_all = config.get("scenarios", {})
        executions = config.get("executions", [])

        unknown = [s for s in selected_scenarios if s not in scenarios_all]
        if unknown:
            return jsonify({"error": f"Scénarios inconnus: {', '.join(unknown)}"}), 400

        b1_mapping, b2_mapping = resolve_mapping(base1_raw, base2_raw, config, override)
        base1, base2, b1_mapping, b2_mapping = engine.apply_lib_standard_homogenization(
            base1_raw.copy(), base2_raw.copy(), b1_mapping, b2_mapping
        )

        # === MULTI-PASSES ===
        all_matches = []
        all_doubles = []
        all_scenario_stats = {}
        execution_order_list = []
        excluded_b1 = set()
        excluded_b2 = set()

        for i, execution in enumerate(executions):
            if isinstance(execution, dict):
                pass_name = execution.get("name", f"Pass {i+1}")
                execution_order = execution.get("order", [])
            elif isinstance(execution, list):
                pass_name = f"Pass {i+1}"
                execution_order = execution
            else:
                continue

            filtered_order = [s for s in execution_order if s in selected_scenarios]
            if not filtered_order:
                continue

            result = engine.run_pass(
                base1, base2, filtered_order, scenarios_all, b1_mapping, b2_mapping, pass_name,
                excluded_b1=excluded_b1, excluded_b2=excluded_b2
            )
            all_matches.extend(result["matches"])
            all_doubles.extend(result["doubles"])
            all_scenario_stats.update(result["scenario_stats"])
            # Ce qui a été consommé par cette passe ne doit plus être proposé
            # aux passes suivantes (sinon une même ligne peut être rapprochée
            # deux fois, une par passe, ce qui gonflait le total "matched").
            excluded_b1 |= set(m["b1_idx"] for m in result["matches"]) | set(d["b1_idx"] for d in result["doubles"])
            excluded_b2 |= set(m["b2_idx"] for m in result["matches"]) | set(d["b2_idx"] for d in result["doubles"])
            execution_order_list.extend(filtered_order)

        matched_b1 = set(m["b1_idx"] for m in all_matches)
        matched_b2 = set(m["b2_idx"] for m in all_matches)
        double_b1 = set(d["b1_idx"] for d in all_doubles)
        double_b2 = set(d["b2_idx"] for d in all_doubles)
        final_unmatched_b1 = [
            idx for idx in base1["__original_idx__"] if idx not in matched_b1 and idx not in double_b1
        ]
        final_unmatched_b2 = [
            idx for idx in base2["__original_idx__"] if idx not in matched_b2 and idx not in double_b2
        ]

        # === BUILD MATCHES SAMPLE FOR FRONTEND ===
        matches_sample = []
        display_cols_b1 = [c for c in base1.columns if not c.startswith("__")][:5]  # First 5 real cols
        display_cols_b2 = [c for c in base2.columns if not c.startswith("__")][:5]

        for m in all_matches[:200]:  # Limit to 200 for performance
            b1_row = base1[base1["__original_idx__"] == m["b1_idx"]].iloc[0]
            b2_row = base2[base2["__original_idx__"] == m["b2_idx"]].iloc[0]

            match_entry = {
                "scenario": m["scenario"],
                "pass": m["pass"],
                "key": str(m["key"]),
                "b1": {col: str(b1_row.get(col, "")) for col in display_cols_b1},
                "b2": {col: str(b2_row.get(col, "")) for col in display_cols_b2},
            }
            matches_sample.append(match_entry)

        # === BUILD DOUBLES SAMPLE ===
        doubles_sample = []
        for d in all_doubles[:50]:
            b1_row = base1[base1["__original_idx__"] == d["b1_idx"]].iloc[0]
            b2_row = base2[base2["__original_idx__"] == d["b2_idx"]].iloc[0]

            double_entry = {
                "scenario": d["scenario"],
                "pass": d["pass"],
                "key": str(d["key"]),
                "b1": {col: str(b1_row.get(col, "")) for col in display_cols_b1},
                "b2": {col: str(b2_row.get(col, "")) for col in display_cols_b2},
            }
            doubles_sample.append(double_entry)

        # === STATS ===
        stats = {
            "matched": len(all_matches),
            "doubles": len(all_doubles),
            "unmatched_b1": len(final_unmatched_b1),
            "unmatched_b2": len(final_unmatched_b2),
            "total_b1": len(base1),
            "total_b2": len(base2),
            "pct_matched_b1": round(len(all_matches) * 100 / len(base1), 2) if len(base1) > 0 else 0,
            "pct_matched_b2": round(len(all_matches) * 100 / len(base2), 2) if len(base2) > 0 else 0,
        }

        # === GENERATE EXCEL ===
        dashboard_df = engine.build_annual_dashboard_base1(base1, b1_mapping)

        buffer = io.BytesIO()
        engine.write_results_to_excel(
            buffer, base1, base2, b1_mapping, b2_mapping,
            all_matches, all_doubles, final_unmatched_b1, final_unmatched_b2,
            all_scenario_stats, dashboard_df, execution_order_list, scenarios_all,
        )
        buffer.seek(0)
        excel_b64 = base64.b64encode(buffer.read()).decode("utf-8")

        return jsonify({
            "success": True,
            "stats": stats,
            "scenario_stats": all_scenario_stats,
            "matches_sample": matches_sample,
            "doubles_sample": doubles_sample,
            "excel_base64": excel_b64,
            "filename": "reconciliation_output.xlsx",
            "mapping": {
                "b1": {k: v for k, v in b1_mapping.items()},
                "b2": {k: v for k, v in b2_mapping.items()},
            }
        })

    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": f"Erreur pendant le rapprochement: {e}"}), 500


if __name__ == "__main__":
    app.run(debug=True, use_reloader=False, port=5000)