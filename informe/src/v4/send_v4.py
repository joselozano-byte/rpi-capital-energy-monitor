#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Envía el informe v4 de Capital Energy con la nota de cobertura bilingüe, usando la configuración SMTP de rpc_monitor."""
import os, sys
BASE = "/Users/joselozano/RPI/Capital_Energy_RPC_Monitor"
sys.path.insert(0, BASE)
os.chdir(BASE)
import rpc_monitor as m
SUBJECT = "[RPI] Capital Energy — Informe v4 con cuentas consolidadas auditadas 2024 / Report v4 with audited 2024 consolidated accounts"
body = open("informe/2026-10-20_Capital_Energy_v4_cover_email.txt", encoding="utf-8").read()
atts = ["informe/2026-10-20_Capital_Energy_Comprehensive_Corporate_and_Financial_Report_v4.docx",
        "informe/2026-10-20_Capital_Energy_Comprehensive_Corporate_and_Financial_Report_v4.pdf"]
for a in atts:
    assert os.path.exists(a), a
print("Destinatarios:", m.EMAIL_TO, "CC:", m.EMAIL_CC)
ok, detail = m.send_email(SUBJECT, body, atts)
print("OK" if ok else "FALLO", detail)
