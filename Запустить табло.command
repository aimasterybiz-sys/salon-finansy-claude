#!/bin/bash
# Двойной щелчок открывает табло салона в браузере. Для macOS. Пока окно открыто, табло работает.
cd "$(dirname "$0")" || exit 1
if command -v python3 >/dev/null 2>&1; then
  python3 tablo/server.py
else
  echo "  На этом компьютере не найден python3."
  echo "  Откройте эту папку в Claude и напишите: «Табло не запускается» — Claude поможет поставить Python."
  read -r -p "  Нажмите Enter, чтобы закрыть. "
fi
