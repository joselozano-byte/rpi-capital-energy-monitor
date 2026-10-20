#!/bin/zsh
# install.sh — instala la vigilancia diaria del Registro Público Concursal (08:00) en este Mac.
# Ejecutar una sola vez desde Terminal:  zsh ~/RPI/Capital_Energy_RPC_Monitor/install.sh
set -e
DIR="$HOME/RPI/Capital_Energy_RPC_Monitor"
PLIST_SRC="$DIR/com.rpi.rpc-monitor.plist"
PLIST_DST="$HOME/Library/LaunchAgents/com.rpi.rpc-monitor.plist"

echo "1) Comprobando Python y python-docx (opcional, para la nota en Word)…"
/usr/bin/python3 --version
if ! /usr/bin/python3 -c "import docx" 2>/dev/null; then
  echo "   python-docx no está instalado; intentando instalarlo (si falla, la nota se generará en Markdown)…"
  /usr/bin/python3 -m pip install --user python-docx || true
fi

echo "2) Creando carpetas y semilla del estado (primera consulta, sin generar nota)…"
mkdir -p "$DIR/state" "$DIR/logs" "$DIR/descargas" "$DIR/notas"
chmod +x "$DIR/rpc_monitor.py"
/usr/bin/python3 "$DIR/rpc_monitor.py" --reset

echo "3) Instalando la tarea programada de launchd (08:00 diario)…"
mkdir -p "$HOME/Library/LaunchAgents"
sed "s#__HOME__#$HOME#g" "$PLIST_SRC" > "$PLIST_DST"
launchctl bootout "gui/$(id -u)/com.rpi.rpc-monitor" 2>/dev/null || true
launchctl bootstrap "gui/$(id -u)" "$PLIST_DST"
launchctl enable "gui/$(id -u)/com.rpi.rpc-monitor"

echo "4) Instalando la réplica en SharePoint/OneDrive (08:30 diario)…"
MIR_DST="$HOME/Library/LaunchAgents/com.rpi.rpc-monitor-mirror.plist"
sed "s#__HOME__#$HOME#g" "$DIR/com.rpi.rpc-monitor-mirror.plist" > "$MIR_DST"
launchctl bootout "gui/$(id -u)/com.rpi.rpc-monitor-mirror" 2>/dev/null || true
launchctl bootstrap "gui/$(id -u)" "$MIR_DST"
launchctl enable "gui/$(id -u)/com.rpi.rpc-monitor-mirror"

echo
echo "Instalado. Comprobación:"
launchctl print "gui/$(id -u)/com.rpi.rpc-monitor" | grep -E "state|program|run interval|last exit" || true
echo
echo "Ejecución manual de prueba:   /usr/bin/python3 \"$DIR/rpc_monitor.py\""
echo "Forzar nota de ejemplo:        /usr/bin/python3 \"$DIR/rpc_monitor.py\" --force"
echo "Probar el correo SMTP ahora:   /usr/bin/python3 \"$DIR/rpc_monitor.py\" --email-test"
echo "Desinstalar:                   launchctl bootout gui/$(id -u)/com.rpi.rpc-monitor && rm \"$PLIST_DST\""
