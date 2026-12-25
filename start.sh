#!/bin/sh
# Start RaDUO: ./start.sh    The first start installs two small packages.
cd "$(dirname "$0")" || exit 1
if ! python3 -c 'import sys; sys.exit(sys.version_info < (3, 10))' 2>/dev/null; then
    echo "RaDUO needs Python 3.10 or newer: https://www.python.org/downloads/"
    exit 1
fi
if [ ! -x .venv/bin/python ]; then
    echo "First start: setting up..."
    python3 -m venv .venv || {
        echo "On Debian or Ubuntu run: sudo apt install python3-venv python3-tk"
        rm -rf .venv
        exit 1
    }
fi
if [ ! -f .venv/raduo-ready ]; then
    .venv/bin/python -m pip install --disable-pip-version-check -q \
        -r requirements.txt || exit 1
    echo ok > .venv/raduo-ready
fi
exec .venv/bin/python radio_dataset.py "$@"
