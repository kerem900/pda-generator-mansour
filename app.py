import json
import os
import uuid
from datetime import date, datetime, timedelta
from decimal import Decimal
from functools import wraps
from pathlib import Path

from flask import Flask, flash, redirect, render_template, request, send_file, session, url_for

import pda_engine
import tcmb_rates

APP_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = Path(os.environ.get("PDA_OUTPUT_DIR", "/tmp/pda_outputs"))
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

APP_PASSWORD = os.environ.get("PDA_APP_PASSWORD", "")
SECRET_KEY = os.environ.get("PDA_SECRET_KEY", "dev-secret-change-me")

app = Flask(__name__)
app.secret_key = SECRET_KEY

_tcmb_cache = {}  # {reference_date: {"eur_usd": ..., "usd_try": ...}}


def login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if APP_PASSWORD and not session.get("authed"):
            return redirect(url_for("login", next=request.path))
        return view(*args, **kwargs)
    return wrapped


@app.route("/login", methods=["GET", "POST"])
def login():
    if not APP_PASSWORD:
        session["authed"] = True
        return redirect(url_for("index"))
    error = None
    if request.method == "POST":
        if request.form.get("password") == APP_PASSWORD:
            session["authed"] = True
            session.permanent = True
            next_url = request.args.get("next") or url_for("index")
            return redirect(next_url)
        error = "Sifre yanlis."
    return render_template("login.html", error=error)


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


def _parse_form_date(text):
    text = (text or "").strip()
    if not text:
        return None
    try:
        return datetime.strptime(text, "%d.%m.%Y").date()
    except ValueError:
        return None


def _current_rates(tariff, reference_date=None):
    """Best-effort TCMB buying-rate fetch for the day before `reference_date`
    (tcmb_rates.fetch_tcmb_rates already looks one day back from whatever
    date it's given), cached per reference date for the process lifetime,
    with a fallback to whatever is saved in pda_tariff.json if TCMB is
    unreachable."""
    reference_date = reference_date or date.today()
    cached = _tcmb_cache.get(reference_date)
    if cached is None:
        try:
            rates = tcmb_rates.fetch_tcmb_rates(reference_date=reference_date)
            cached = {"eur_usd": str(rates["eur_usd"]), "usd_try": str(rates["usd_try"])}
            _tcmb_cache[reference_date] = cached
        except Exception:
            cached = None  # fall through to tariff defaults, don't cache the failure
    return cached or {
        "eur_usd": str(tariff["currency"]["eur_usd"]),
        "usd_try": str(tariff["currency"]["usd_try"]),
    }


_DARDANELLES_DIRECTIONS = ("Northbound Dardanelles", "Southbound Dardanelles")


def _option_items(tariff):
    """Per-option list of the individual line items the 'Detaylar' panel
    lets the user opt out of (each pilotage passage/tugboat escort, plus
    sanitary dues when that option actually charges it) and opt INTO
    (the optional Canakkale towage surcharge, offered per Dardanelles
    direction the option actually passes through)."""
    items = {}
    for key, opt in tariff["options"].items():
        escorts = [f"Tugboat Escort {e}" for e in opt.get("tugboat_escorts", [])]
        passages = opt.get("passages", [])
        items[key] = {
            "passages": passages + escorts,
            "sanitary": bool(opt.get("sanitary_transit_factor", 0)),
            "towage": [d for d in _DARDANELLES_DIRECTIONS if d in passages],
        }
    return items


@app.route("/", methods=["GET"])
@login_required
def index():
    tariff = pda_engine.load_tariff()
    options = [(key, opt["label"]) for key, opt in tariff["options"].items()]
    today = date.today()
    rates = _current_rates(tariff, today)
    return render_template(
        "index.html",
        options=options,
        default_date=today.strftime("%d.%m.%Y"),
        eur_usd=rates["eur_usd"],
        usd_try=rates["usd_try"],
        option_items_json=json.dumps(_option_items(tariff)),
    )


@app.route("/refresh-rate", methods=["POST"])
@login_required
def refresh_rate():
    tariff = pda_engine.load_tariff()
    reference_date = _parse_form_date(request.form.get("pda_date")) or date.today()
    rates = _current_rates(tariff, reference_date)
    return rates


@app.route("/generate", methods=["POST"])
@login_required
def generate():
    tariff = pda_engine.load_tariff()
    form = request.form

    values = {
        "option_key": form.get("option_key"),
        "to_company": form.get("to_company", "").strip(),
        "attention": form.get("attention", "").strip(),
        "vessel": form.get("vessel", "").strip(),
        "pda_date": form.get("pda_date", "").strip(),
        "grt": form.get("grt", "").strip(),
        "nrt": form.get("nrt", "").strip(),
        "eur_usd": form.get("eur_usd", "").strip(),
        "usd_try": form.get("usd_try", "").strip(),
        "attendance_fee_eur": form.get("attendance_fee_eur", "").strip(),
        "tanker": form.get("tanker") == "on",
        "overtime": form.get("overtime") == "on",
        "full_official_fee": form.get("full_official_fee") == "on",
        "excluded_items": [x for x in form.get("excluded_items", "").split("|") if x],
        "additional_items": [x for x in form.get("additional_items", "").split("|") if x],
    }

    try:
        job_id = uuid.uuid4().hex[:10]
        safe_vessel = "".join(c for c in values["vessel"] if c.isalnum() or c in " -_").strip().replace(" ", "_") or "VESSEL"
        base_name = f"{safe_vessel}_{job_id}"
        job_dir = OUTPUT_DIR / job_id
        xlsx_path, pdf_path, result = pda_engine.create_outputs_from_values(values, tariff, job_dir, base_name)
    except Exception as exc:
        flash(f"Hata: {exc}")
        return redirect(url_for("index"))

    return render_template(
        "result.html",
        job_id=job_id,
        xlsx_name=xlsx_path.name,
        pdf_name=pdf_path.name,
        vessel=values["vessel"],
        total_usd=pda_engine.fmt_money(result["total_usd"]),
        total_eur=pda_engine.fmt_money(result["total_eur"]),
        option_label=result["option"]["label"],
    )


@app.route("/download/<job_id>/<path:filename>")
@login_required
def download(job_id, filename):
    job_dir = OUTPUT_DIR / job_id
    file_path = job_dir / filename
    if not file_path.exists() or job_dir.resolve().parent != OUTPUT_DIR.resolve():
        return "Dosya bulunamadi", 404
    return send_file(file_path, as_attachment=True)


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8080))
    app.run(host="0.0.0.0", port=port, debug=bool(os.environ.get("FLASK_DEBUG")))
