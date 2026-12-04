#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
send_daily.py — Envía el informe diario de Capital Energy por SMTP (cuenta grupoloor.es, .env del pipeline RPI)
a los destinatarios de rpc_monitor.EMAIL_TO, con el informe del día y la última versión del informe principal.

Uso (en el Mac, de forma nativa):
  /usr/bin/python3 ~/RPI/Capital_Energy_RPC_Monitor/diario/send_daily.py AAAA-MM-DD "Asunto" [--dry-run]

Espera en diario/AAAA-MM-DD/:
  AAAA-MM-DD_Capital_Energy_Weekly_Intelligence_Update.docx (obligatorio) y .pdf (opcional)
  AAAA-MM-DD_email_body.txt (cuerpo bilingüe)
Adjunta además la última versión del informe principal (informe/*_vN.docx).
Registra el resultado en diario/AAAA-MM-DD/send_result.json y en RPC_Monitor_Log.csv.
No reenvía si send_result.json ya indica OK (usar --force para repetir).
"""
import json, os, sys, datetime as dt

BASE = os.path.join(os.path.expanduser("~"), "RPI", "Capital_Energy_RPC_Monitor")
sys.path.insert(0, BASE)
os.chdir(BASE)
import rpc_monitor as m  # noqa: E402


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    dry, force = "--dry-run" in sys.argv, "--force" in sys.argv
    day, subject = args[0], args[1]
    d = os.path.join(BASE, "diario", day)
    stem = "%s_Capital_Energy_Weekly_Intelligence_Update" % day
    atts = [os.path.join(d, stem + ".docx")]
    if os.path.exists(os.path.join(d, stem + ".pdf")):
        atts.append(os.path.join(d, stem + ".pdf"))
    report = m.latest_report()
    if report:
        atts.append(report)
    body_path = os.path.join(d, "%s_email_body.txt" % day)
    for a in atts + [body_path]:
        if not os.path.exists(a):
            print("FALTA", a); return 2
    res_path = os.path.join(d, "send_result.json")
    if os.path.exists(res_path) and not force:
        prev = json.load(open(res_path, encoding="utf-8"))
        if prev.get("ok"):
            print("YA ENVIADO", prev.get("detail")); return 0
    body = open(body_path, encoding="utf-8").read()
    print("Destinatarios:", m.EMAIL_TO, "CC:", m.EMAIL_CC)
    print("Adjuntos:", [os.path.basename(a) for a in atts], sum(os.path.getsize(a) for a in atts), "bytes")
    if dry:
        print("DRY-RUN: no se envía"); return 0
    ok, detail = m.send_email(subject, body, atts)
    now = dt.datetime.now().isoformat(timespec="seconds")
    json.dump({"time": now, "ok": ok, "detail": detail, "subject": subject,
               "attachments": [os.path.basename(a) for a in atts]}, open(res_path, "w", encoding="utf-8"),
              ensure_ascii=False, indent=2)
    m.append_csv([now[:16].replace("T", " "), "DAILY", "", "", "", "", ("DAILY EMAIL OK " if ok else "DAILY EMAIL FALLO ") + detail])
    print("OK" if ok else "FALLO", detail)
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
