#!/usr/bin/env bash
# Adds DocFormatter (run from this folder) to the application menu, with its icon.
set -e
DIR="$(cd "$(dirname "$0")" && pwd)"
mkdir -p ~/.local/share/applications
cat > ~/.local/share/applications/docfmt.desktop <<EOT
[Desktop Entry]
Type=Application
Name=DocFormatter
Exec="$DIR/run.sh"
Icon=$DIR/docfmt/assets/app256.png
StartupWMClass=Docfmt
Categories=Office;
EOT
echo "DocFormatter added to the application menu."
