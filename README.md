# tree-doc-report

![Python](https://img.shields.io/badge/Python-3.8+-blue?style=flat&logo=python)
![License](https://img.shields.io/github/license/andvaz/tree-doc-report?style=flat)
![Release](https://img.shields.io/github/v/release/andvaz/tree-doc-report?style=flat)
![Last Commit](https://img.shields.io/github/last-commit/andvaz/tree-doc-report?style=flat)

Скрипт на Python для рекурсивного сканирования папки с вложенными подпапками и формирования сводного отчёта в формате **Microsoft Word (.docx)** по найденным документам (`.docx`, `.doc`, `.pdf`).

## Возможности

- Выбор исходной папки через графическое окно (`tkinter`) или аргумент командной строки.
- Выбор **места и имени сохранения отчёта** через диалог «Сохранить как...».
- Иерархический обход дерева папок любой глубины с пропуском временных файлов Word (`~$...`).
- Подсчёт количества документов как в самой папке, так и с учётом всех вложенных подпапок.
- Формирование структурированного `.docx`-отчёта:
  - общая сводка (путь, всего документов, папок с документами, максимальная глубина);
  - дерево папок с отступами и нумерованным списком файлов внутри каждой папки;
  - общий алфавитный список всех найденных документов с относительными путями.

## Требования

- Python 3.8 или выше
- Библиотека `python-docx`

## Установка

```bash
git clone https://github.com/andvaz/tree-doc-report.git
cd tree-doc-report
pip install -r requirements.txt
```

## Использование

### Интерактивный режим (с диалогами выбора папок и файла)

```bash
python tree-doc-report.py
```

### Через аргументы командной строки

```bash
python tree-doc-report.py "C:\Путь\к\папке"
python tree-doc-report.py "C:\Путь\к\папке" "C:\Путь\к\отчёту.docx"
```

## Лицензия

Проект распространяется под лицензией [MIT](LICENSE).
