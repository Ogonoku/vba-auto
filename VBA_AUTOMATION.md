## Проблема
Сейчас процесс работы над VBA-макросом с ИИ-ассистентом - ручной:
1. ИИ по запросу пользователя редактирует `.bas` файл
2. Пользователь вручную переносит правки в VBA Editor
3. Office компилирует и показывает ошибки
4. Пользователь копирует ошибку и передаёт ИИ-ассистенту
5. Пользователь вручную запускает макрос
6. Пользователь проверяет результат и сообщает ИИ-ассистенту
7. Цикл повторяется

## Решение: ИИ ↔ Python-скрипты ↔ MS VBA
При правках макроса ИИ-ассистент через питон-скрипты сам компилирует, запускает и проверяет результат работы макроса в MS VBA. Обратная связь - через терминал и лог-файлы.

## Результат
Возможность работы с макросами в MS VBA через ИИ-агента для кодинга

## Как пользоваться
1. Установить зависимости: `pip install pywin32 pywinauto`
2. Включить доступ к VBA Project в нужном приложении:
   - Файл → Параметры → Центр управления безопасностью → Параметры центра управления безопасностью
   - Параметры макросов → "Доверять доступ к объектной модели проектов VBA"
3. Открыть обрабатываемый файл в Офисе, открыть макрос в редакторе кода с поддержкой ИИ-ассистента - Cursor, VS Code + Roo Code / Claude / Codex и т.п. Скормить ИИ-ассистенту этот файл.

## Принцип работы
**Компиляция:**
1. Python подключается к Office через COM (`GetActiveObject`)
2. Импортирует .bas файл в VBProject
3. Вызывает компиляцию через VBE CommandBars
4. Перехватывает диалог ошибки через pywinauto
5. Возвращает текст и позицию ошибки

**Запуск:**
1. Python подключается к Office через COM
2. Вызывает `Application.Run("DocName!Module.Proc")` (имя документа/книги/презентации + макрос)
3. Возвращает результат (exit code, сообщение в stdout); при необходимости проверяется лог-файл (если макрос пишет в лог)


## Ключевые точки адаптации

### 1. Подключение к приложению

```python
import win32com.client

# PowerPoint
app = win32com.client.GetActiveObject("PowerPoint.Application")
doc = app.ActivePresentation

# Excel
app = win32com.client.GetActiveObject("Excel.Application")
doc = app.ActiveWorkbook

# Word
app = win32com.client.GetActiveObject("Word.Application")
doc = app.ActiveDocument
```

### 2. Работа с VBProject

**Одинаково для всех приложений:**

```python
vb_project = doc.VBProject

# Удалить существующий модуль
for comp in vb_project.VBComponents:
    if comp.Name == "MyModule":
        vb_project.VBComponents.Remove(comp)
        break

# Импортировать .bas файл (полный путь или относительный от cwd)
vb_project.VBComponents.Import("module.bas")
```

### 3. Вызов компиляции

**Одинаково для всех приложений:**

```python
vbe = app.VBE
vbe.MainWindow.Visible = True

menu_bar = vbe.CommandBars("Menu Bar")
debug_menu = menu_bar.Controls("Debug")
compile_cmd = debug_menu.Controls("Compile VBAProject")

if compile_cmd.Enabled:
    compile_cmd.Execute()
```

### 4. Перехват ошибок

**Одинаково для всех приложений** — диалог "Microsoft Visual Basic for Applications" общий:

```python
from pywinauto import findwindows
from pywinauto.application import Application

keywords = ["Microsoft Visual Basic", "Compile error"]
all_windows = findwindows.find_elements(top_level_only=True)

for win in all_windows:
    title = win.name or ""
    if any(kw.lower() in title.lower() for kw in keywords):
        app = Application(backend="uia").connect(handle=win.handle)
        dlg = app.window(handle=win.handle)
        # ... читаем текст, закрываем диалог
```

В скриптах компиляции для диалога ошибки сначала используется backend="win32", при необходимости — "uia".

## Файлы решения

| Файл | Назначение | Статус |
|------|-----------|--------|
| `vba_common.py` | Общий код: COM, диалоги, VBE, модули | ✅ |
| `compile_check_ppt.py` | Проверка компиляции для PowerPoint | ✅ |
| `compile_check_excel.py` | Проверка компиляции для Excel | ✅ |
| `compile_check_word.py` | Проверка компиляции для Word | ✅ |
| `run_macro_ppt.py` | Запуск макроса в PowerPoint | ✅ |
| `run_macro_excel.py` | Запуск макроса в Excel | ✅ |
| `run_macro_word.py` | Запуск макроса в Word | ✅ |

## Применение

**PowerPoint:**
```bash
python compile_check_ppt.py TestPpt.bas
python run_macro_ppt.py "TestPpt.ProcessSlide"
```

**Excel:**
```bash
python compile_check_excel.py TestExcel.bas
python run_macro_excel.py "TestExcel.ProcessCells"
```

**Word:**
```bash
python compile_check_word.py TestWord.bas
python run_macro_word.py "TestWord.ProcessDocument"
```

## Цикл автоматизации

```
ИИ-ассистент
    ↓
редактирует *.bas
    ↓
python compile_check_*.py *.bas
    ↓
[ошибка?] ─── да ──→ исправить и повторить
    │
   нет
    ↓
python run_macro_*.py
    ↓
проверить вывод скрипта (для Excel/Word — при необходимости run_macro_*.log)
    ↓
[SUCCESS?] ─── нет ──→ исправить и повторить
    │
   да
    ↓
готово
```

## Проблема с MsgBox
`Application.Run()` блокируется пока открыт MsgBox.

## Решение
1. **Удалить MsgBox** из VBA кода — использовать только логирование в файл
2. **Скрипты запуска** (`run_macro_ppt.py`, `run_macro_excel.py`, `run_macro_word.py`):
   - Подключаются к приложению через COM
   - Запускают фоновый поток для мониторинга диалогов (на случай ошибок)
   - Вызывают `Application.Run("DocName!Module.Proc")`
   - Возвращают результат

## Логирование вместо MsgBox

VBA код может выводить результаты через Debug.Print (видно в Immediate Window VBE; скрипты получают результат из stdout/лога):

```vba
' Успех
Debug.Print "SUCCESS: Done"

' Ошибка
Debug.Print "ERROR: " & Err.Description
```

ИИ-ассистент проверяет результат:

```bash
# Последние 10 строк лога
powershell -Command "Get-Content '*.log' -Tail 10"
```

## Получение номера строки ошибки

После закрытия диалога ошибки курсор в VBE позиционируется на проблемной строке. Скрипт читает эту позицию:

```python
def get_vbe_cursor_position(vbe):
    code_pane = vbe.ActiveCodePane
    start_line, start_col, end_line, end_col = code_pane.GetSelection()
    module_name = code_pane.CodeModule.Parent.Name
    return (start_line, start_col, module_name)
```

Это позволяет выводить точное местоположение ошибки:
```
Location: ***, Line 206, Column 20
```

В разных версиях pywin32 `GetSelection` может возвращать значения по-разному (tuple или byref); скрипты обрабатывают оба варианта.

## Известные ограничения
1. **Требуется запущенное приложение** — headless режим Office не поддерживается
2. **Trust Center** — требуется включить доступ к VBA project object model

## Обработка Break Mode (runtime-ошибки VBA)

**Проблема:** При runtime-ошибке в VBA `Application.Run()` блокируется — VBE уходит в break mode и ждёт ручного нажатия Reset.

**Решение:** Фоновый поток `DialogCloser` в `run_macro_*.py`:
1. Мониторит окна с заголовком "Microsoft Visual Basic"
2. При появлении диалога ошибки — закрывает его (кнопка End/Завершить или OK/ОК)
3. Находит кнопку Reset в тулбаре VBE через pywinauto (backend="uia")
4. Кликает Reset — VBE выходит из break mode, `Application.Run()` возвращает управление

```python
def _vbe_reset_via_toolbar():
    """Reset VBE — ищем кнопку Reset в тулбаре и кликаем."""
    all_windows = findwindows.find_elements(top_level_only=True)
    for win in all_windows:
        title = win.name or ""
        if "Microsoft Visual Basic" in title and " - " in title:
            app = Application(backend="uia").connect(handle=win.handle)
            vbe_win = app.window(handle=win.handle)
            for child in vbe_win.descendants():
                name = child.window_text() or ""
                if name in ("Reset", "Сброс"):
                    child.click_input()
                    return True
    return False
```

Если кнопка не найдена, скрипт вызывает Run → Reset через меню.

## Для ИИ-ассистента

**Роль:** Прямого доступа к MS VBA у тебя нет. Всё, что происходит в MS VBA (ошибки компиляции, runtime, результат макроса), ты узнаёшь только из вывода скриптов (терминал) и при необходимости из лог-файлов (Excel/Word).

**Рабочая папка:** Запускай скрипты из `VBA_auto` (или передавай полные пути к .bas).

### Цикл после правки .bas

1. **Компиляция** — запусти соответствующий скрипт, передав путь к .bas (или имя файла, если он в текущей папке):
   - PowerPoint: `python compile_check_ppt.py путь/к/файлу.bas`
   - Excel: `python compile_check_excel.py путь/к/файлу.bas`
   - Word: `python compile_check_word.py путь/к/файлу.bas`
2. **Смотри вывод в терминале:**
   - `[OK] RESULT: ...` / "Compilation successful" → компиляция прошла, переходи к запуску макроса.
   - `[FAIL] RESULT: ERROR` / "Compile error:" → в выводе будет текст ошибки и при возможности **Location: Module, Line N, Column M**. Исправь .bas по этой позиции и повтори шаг 1.
3. **Запуск макроса** — запусти run_macro с именем макроса в формате `Module.Proc`:
   - PowerPoint: `python run_macro_ppt.py "Module.Procedure"`
   - Excel: `python run_macro_excel.py "Module.Procedure"`
   - Word: `python run_macro_word.py "Module.Procedure"`
4. **Результат запуска** — снова смотри вывод в терминале:
   - `[OK] RESULT: SUCCESS` → макрос отработал (при необходимости проверь лог приложения).
   - `[FAIL] RESULT: ERROR` → в выводе будет сообщение исключения (например, "Sub or function not defined"). Исправь код или путь/имя макроса и повтори с шага 1 или 3.
5. **Логи (по необходимости):** для Excel/Word часть вывода пишется в `run_macro_excel.log`, `run_macro_word.log`. Проверка: `Get-Content 'run_macro_excel.log' -Tail 10` (PowerShell). Для PowerPoint результат только в stdout.