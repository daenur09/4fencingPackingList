# 4fencingPackingList — Упаковочный лист

**Версия:** 1.0.0  
**Разработчик:** FisherVC  
**Платформа:** Windows 10/11, Python 3.11+

Десктопное приложение для загрузки PDF с таблицами, распределения позиций по упаковочным местам и экспорта упаковочных листов и этикеток.

---

## Возможности

- Загрузка PDF и извлечение таблиц
- Распределение позиций по местам (вручную и автоматически)
- Поиск и фильтр по месту
- Проверка «все места заполнены»
- Редактирование ячеек (двойной клик)
- Сохранение и загрузка сессии (JSON)
- Экспорт в Excel и PDF
- Упаковочные этикетки по местам (HTML / PDF)
- Печать упаковочного листа

---

## Запуск из исходников

```powershell
cd C:\Users\Administrator\Projects\4fencingPackingList
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python main.py
```

---

## Сборка EXE и установщика

### Требования для сборки

- Python 3.11 или новее (рекомендуется 3.13)
- [Inno Setup 6](https://jrsoftware.org/isinfo.php) — для создания `Setup.exe` (опционально)

### Одной командой

```powershell
.\build.ps1
```

Скрипт:

1. Создаёт `.venv` и ставит зависимости
2. Собирает `dist\4fencingPackingList\4fencingPackingList.exe` через PyInstaller
3. При наличии Inno Setup — создаёт `dist\installer\4fencingPackingList_Setup_1.0.0_FisherVC.exe`

### Вручную

```powershell
pip install -r requirements.txt pyinstaller
pyinstaller build.spec --noconfirm --clean
"C:\Program Files (x86)\Inno Setup 6\ISCC.exe" installer.iss
```

---

## Инструкция пользователя

1. **Загрузить PDF** — кнопка «Загрузить PDF», выбрать файл `.pdf`
2. **Количество мест** — ввести число, нажать «Применить количество мест»
3. **Распределить позиции** — выбрать место в столбце «Место» или «Распределить автоматически»
4. **Этикетки** — заполнить организацию получателя и номер договора → «Экспорт этикеток PDF»
5. **Экспорт** — «Экспорт в Excel» или «Экспорт PDF»
6. **Сессия** — «Сохранить сессию» для продолжения работы позже

---

## Структура проекта

```
4fencingPackingList/
├── main.py              # Приложение
├── requirements.txt     # Зависимости runtime
├── build.spec           # Конфигурация PyInstaller
├── build.ps1            # Скрипт сборки
├── installer.iss        # Inno Setup (FisherVC)
├── file_version_info.txt
└── README.md
```

---

## Зависимости

| Пакет | Назначение |
|-------|------------|
| pdfplumber | Чтение PDF |
| pandas | Обработка таблиц |
| openpyxl | Экспорт Excel |
| reportlab | Экспорт PDF |

PDF-экспорт использует системный шрифт Arial (`C:\Windows\Fonts\arial.ttf`).

---

## Ограничения

- PDF без видимых линий таблицы могут не распознаться
- Для этикеток и экспорта PDF требуется Windows с Arial
- Криптографическая подпись кода (Code Signing) в сборку не включена — указан издатель **FisherVC** в метаданных EXE и установщика

---

## Copyright

Copyright (C) 2026 **FisherVC**. All rights reserved.
