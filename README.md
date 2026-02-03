# Зарплатный проект

Desktop-приложение для учета сотрудников и расчета зарплаты.

## Быстрый старт

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python main.py
```

## Сборка в `.exe` (PyInstaller)

```bash
pip install pyinstaller
pyinstaller --noconfirm --onefile --windowed --name zarplata main.py
```

База SQLite создается автоматически в `~/.zarplata/zarplata.db`.
