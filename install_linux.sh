#!/bin/sh
# Installs uDNC for the current user: a virtual environment next to the program and a menu entry.
set -e
cd "$(dirname "$0")"
APP="$(pwd)"
python3 -m venv .venv || { echo "Install venv first: sudo apt install python3-venv"; exit 1; }
.venv/bin/pip install --quiet --upgrade pip
.venv/bin/pip install --quiet -r requirements.txt
mkdir -p "$HOME/.local/share/applications"
cat > "$HOME/.local/share/applications/udnc.desktop" <<EOF
[Desktop Entry]
Type=Application
Name=uDNC
Comment=Drip feed and program transfer
Exec="$APP/.venv/bin/python" "$APP/uDNC.pyw"
Terminal=false
Categories=Development;Engineering;
EOF
echo "Installed. Start it from the menu or: $APP/.venv/bin/python $APP/uDNC.pyw"
if ! id -nG | grep -qwE "dialout|uucp"; then
    echo "To open serial ports run: sudo usermod -aG dialout $USER   (Arch: uucp), then log in again."
fi
