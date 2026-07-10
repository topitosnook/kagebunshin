#!/bin/bash
cd "$(dirname "$0")"
python3 server.py
if [ $? -ne 0 ]; then
    echo ""
    echo "Hubo un problema al iniciar la aplicacion."
    echo "Verifica que Python este instalado (ver LEEME.md)."
    read -p "Presiona Enter para cerrar..."
fi
