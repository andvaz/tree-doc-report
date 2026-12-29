"""
tree-doc-report — генератор Word-отчёта о документах (.docx, .doc, .pdf)
в выбранной папке и всех её вложенных подпапках.
"""

import os
import sys
from pathlib import Path
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

EXTENSIONS = {'.docx', '.doc', '.pdf'}
ROOT_KEY = '(корень)'


def choose_folder() -> str:
    """Открывает диалог выбора папки с документами (или запрашивает путь в консоли)."""
    try:
        from tkinter import Tk, filedialog
        root = Tk()
        root.withdraw()
        root.attributes('-topmost', True)
        folder = filedialog.askdirectory(title="Выберите папку с документами")
        root.destroy()
        if folder:
            return folder
    except Exception:
        pass
    return input("Введите путь к папке: ").strip().strip('"')


def choose_save_path(default_dir: Path, default_name: str = "Отчёт_о_документах.docx") -> Path | None:
    """Открывает диалог выбора места и имени сохранения отчёта."""
    try:
        from tkinter import Tk, filedialog
        root = Tk()
        root.withdraw()
        root.attributes('-topmost', True)
        save_path = filedialog.asksaveasfilename(
            title="Сохранить отчёт как",
            initialdir=str(default_dir),
            initialfile=default_name,
            defaultextension=".docx",
            filetypes=[("Документ Word (*.docx)", "*.docx"), ("Все файлы (*.*)", "*.*")],
        )
        root.destroy()
        if save_path:
            return Path(save_path)
        return None
    except Exception:
        raw = input(
            f"Введите путь для сохранения отчёта [Enter — {default_dir / default_name}]: "
        ).strip().strip('"')
        return Path(raw) if raw else (default_dir / default_name)


def scan_tree(root: Path, exclude_file: Path | None = None) -> tuple[dict[str, list[str]], list[str]]:
    """
    Возвращает:
      - folders_with_docs: {относительный_путь_папки: [список_имён_файлов_непосредственно_в_ней]}
      - all_files: список относительных путей всех найденных документов

    Обходит дерево на любую глубину. Папки без документов не попадают в отчёт.
    """
    folders_with_docs: dict[str, list[str]] = {}
    all_files: list[str] = []
    exclude_resolved = exclude_file.resolve() if exclude_file else None

    for dirpath, dirnames, filenames in os.walk(root):
        dirnames.sort(key=str.lower)
        docs_here: list[str] = []

        for f in filenames:
            # Пропускаем временные файлы Word (~$...)
            if f.startswith('~$'):
                continue
            full_path = Path(dirpath) / f
            if full_path.suffix.lower() not in EXTENSIONS:
                continue
            if exclude_resolved and full_path.resolve() == exclude_resolved:
                continue
            docs_here.append(f)

        docs_here.sort(key=str.lower)
        if not docs_here:
            continue

        rel = Path(dirpath).relative_to(root)
        key = str(rel) if str(rel) != '.' else ROOT_KEY
        folders_with_docs[key] = docs_here

        for f in docs_here:
            all_files.append(str(rel / f) if str(rel) != '.' else f)

    return folders_with_docs, all_files


def count_descendants(folders: dict[str, list[str]], prefix: str) -> int:
    """Сколько документов в папке `prefix` включая все вложенные подпапки."""
    if prefix == ROOT_KEY:
        return sum(len(files) for files in folders.values())

    total = 0
    prefix_sep = prefix + os.sep
    for path, files in folders.items():
        if path == prefix or path.startswith(prefix_sep):
            total += len(files)
    return total


def sort_folder_paths(folders: dict[str, list[str]]) -> list[str]:
    """Иерархическая сортировка: корень → родитель → его дети → следующий родитель."""
    def sort_key(p: str) -> tuple:
        if p == ROOT_KEY:
            return ()
        return tuple(part.lower() for part in Path(p).parts)

    return sorted(folders.keys(), key=sort_key)


def create_report(root: Path, folders: dict[str, list[str]], all_files: list[str], out: Path) -> None:
    """Формирует и сохраняет документ Word (.docx) с отчётом."""
    doc = Document()
    doc.styles['Normal'].font.name = 'Times New Roman'
    doc.styles['Normal'].font.size = Pt(12)

    h = doc.add_heading('Отчёт о количестве документов', level=0)
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # -------- Сводка --------
    total = len(all_files)
    deepest = max(
        (0 if p == ROOT_KEY else len(Path(p).parts) for p in folders),
        default=0
    )

    doc.add_paragraph(f'Корневая папка: {root}')
    doc.add_paragraph(f'Всего документов: {total}')
    doc.add_paragraph(f'Папок с документами: {len(folders)}')
    doc.add_paragraph(f'Максимальная глубина вложенности: {deepest + 1}')

    # -------- Структура --------
    doc.add_heading('Структура папок', level=1)
    doc.add_paragraph(
        'Каждая папка показана с отступом по уровню. '
        'В скобках — количество документов (включая вложенные).'
    )

    for path in sort_folder_paths(folders):
        if path == ROOT_KEY:
            depth = 0
            name = root.name or str(root)
        else:
            depth = len(Path(path).parts)
            name = Path(path).name

        desc = count_descendants(folders, path)
        own = len(folders[path])

        # Заголовок папки с отступом
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Pt(18 * depth)
        run = p.add_run(f'📁 {name}')
        run.bold = True
        run2 = p.add_run(f'  (всего: {desc}, в ней самой: {own})')
        run2.italic = True
        run2.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

        # Файлы этой папки
        for i, fname in enumerate(folders[path], 1):
            fp = doc.add_paragraph()
            fp.paragraph_format.left_indent = Pt(18 * depth + 24)
            fp.add_run(f'{i}. {fname}')

    # -------- Общий алфавитный список --------
    doc.add_heading('Общий нумерованный список всех документов по алфавиту', level=1)
    doc.add_paragraph('Для однозначности указаны пути относительно корневой папки.')

    for i, rel_path in enumerate(sorted(all_files, key=str.lower), 1):
        doc.add_paragraph(f'{i}. {rel_path}')

    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out)


def main() -> None:
    folder = sys.argv[1] if len(sys.argv) > 1 else choose_folder()
    if not folder:
        print('Папка не выбрана.')
        return

    root = Path(folder).resolve()
    if not root.is_dir():
        print(f'Не найдено: {root}')
        return

    print(f'Сканирую: {root}')
    folders, all_files = scan_tree(root)

    if not all_files:
        print('Документы (.docx, .doc, .pdf) не найдены.')
        return

    out = Path(sys.argv[2]).resolve() if len(sys.argv) > 2 else choose_save_path(root)
    if not out:
        print('Сохранение отменено.')
        return

    create_report(root, folders, all_files, out)

    print(f'Папок с документами: {len(folders)}')
    print(f'Документов: {len(all_files)}')
    print(f'Отчёт сохранён: {out}')


if __name__ == '__main__':
    main()
