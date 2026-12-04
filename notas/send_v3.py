import os, sys, smtplib, ssl
from email.message import EmailMessage
base = os.path.expanduser("~/RPI/Capital_Energy_RPC_Monitor")
cfg = {}
for p in [os.path.join(base, ".env"), os.path.expanduser("~/RPI/SCADA_Asiener/.env")]:
    if os.path.exists(p):
        for line in open(p, encoding="utf-8"):
            line = line.strip()
            if line and not line.startswith("#") and "=" in line:
                k, v = line.split("=", 1); cfg[k.strip()] = v.strip().strip('"').strip("'")
        break
d = os.path.expanduser("~/Library/CloudStorage/OneDrive-GRUPORPI/01_Dirección/2026_GEP Business Plan/2026_Estudios_Compañías/Capital_Energy/informe")
fn = "2026-10-20_Capital_Energy_Comprehensive_Corporate_and_Financial_Report_v3"
sender = cfg.get("SMTP_FROM") or cfg["SMTP_USER"]
to = ["santiagogarcia@rpi-e.com", "juan.revilla@ig4capital.com"]; cc = ["joselozano@rpi-e.com"]
m = EmailMessage()
m["Subject"] = "[RPI] Capital Energy — Informe v3 (inteligencia del proyecto Forestalia) / Report v3 — 2026-10-20"
m["From"] = sender; m["To"] = ", ".join(to); m["Cc"] = ", ".join(cc)
m.set_content("Versión HTML adjunta. / HTML version attached.")
m.add_alternative(open(os.path.join(base, "notas", "body_v3.html"), encoding="utf-8").read(), subtype="html")
for ext, mt in [("pdf", ("application", "pdf")), ("docx", ("application", "vnd.openxmlformats-officedocument.wordprocessingml.document"))]:
    m.add_attachment(open(os.path.join(d, fn + "." + ext), "rb").read(), maintype=mt[0], subtype=mt[1], filename=fn + "." + ext)
host, port = cfg["SMTP_HOST"], int(cfg.get("SMTP_PORT", 465))
if cfg.get("SMTP_SECURITY", "ssl").lower() == "starttls":
    s = smtplib.SMTP(host, port, timeout=60); s.starttls(context=ssl.create_default_context())
else:
    s = smtplib.SMTP_SSL(host, port, context=ssl.create_default_context(), timeout=60)
s.login(cfg["SMTP_USER"], cfg["SMTP_PASSWORD"]); s.send_message(m, from_addr=sender, to_addrs=to + cc); s.quit()
print("SENT from", sender, "to", to + cc)
