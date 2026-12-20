#!/bin/bash
# Double-click in Finder to install the pm-kit skills.
cd "$(dirname "$0")" && bash ./install.sh
echo
read -n 1 -s -r -p "Press any key to close the window"
