# xlsx

Навык для работы с таблицами: создание, чтение, правка и починка файлов `.xlsx`, `.xlsm`,
`.xltx`, `.csv`, `.tsv` через `openpyxl` и `pandas`, с обязательным пересчётом формул и проверкой
ошибок перед выдачей результата.

Исходный навык — `xlsx` из набора Anthropic Agent Skills (лицензия Apache 2.0, см. `LICENSE.txt`).
Эта версия адаптирована для OpenCode и Codex и для обычного рабочего компьютера, а не только для
Linux-песочницы.

## Установка

Папка уже лежит в общем каталоге навыков:

```text
C:\Users\User\.agents\skills\xlsx\
```

- **OpenCode** и **Codex** читают пользовательские навыки из `~/.agents/skills/<имя>/`
  (в Windows это `C:\Users\User\.agents\skills\`).
- Для отдельного проекта скопируйте папку в `.agents/skills/xlsx/` внутри репозитория.
- Имя папки должно совпадать с полем `name` во frontmatter — здесь это `xlsx`.
- Перезапускать ничего не нужно: навык подхватывается при следующем запросе, если описание
  подходит под задачу.

## Зависимости

| Компонент | Зачем | Обязателен |
|---|---|---|
| Python 3.9+ | запуск скриптов | да |
| `openpyxl` | создание и правка книг | да |
| `pandas` | массовое чтение и запись, грязные данные | нет |
| `markitdown` | быстрый просмотр листов | нет |
| `defusedxml` | защищённый разбор XML в `recalc.py` | нет, есть запасной вариант |
| LibreOffice | пересчёт формул через `scripts/recalc.py` | нет |
| Microsoft Excel | пересчёт формул через `scripts/recalc_excel.ps1` (Windows) | нет |

Установка недостающих пакетов Python:

```powershell
python -m pip install openpyxl pandas markitdown
```

Нужен хотя бы один движок пересчёта: LibreOffice (любая ОС) или Excel (Windows). Без них навык
работает, но честно сообщает, что формулы не проверены, — вместо того чтобы выдумывать значения.

## Пересчёт формул

`openpyxl` записывает формулы без вычисленных значений. Пока книга не пересчитана, `pandas` и
`load_workbook(data_only=True)` видят в формульных ячейках `None`.

```powershell
# LibreOffice, любая ОС
python scripts\recalc.py "output.xlsx" 60

# Microsoft Excel, Windows, если LibreOffice не установлен
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\recalc_excel.ps1 "output.xlsx"
```

Оба скрипта печатают JSON с полями `status` (`success` или `errors_found`), `total_errors`,
`total_formulas` и `error_summary`. Ключ `error` вместо `status` означает, что пересчёт не
выполнился, и только этот случай даёт ненулевой код возврата.

Путь к LibreOffice можно задать переменной окружения `SOFFICE_PATH`, если программа установлена
в нестандартное место.

## Что изменено по сравнению с исходным архивом

- `SKILL.md` переписан под переносимый формат: убраны утверждения о предустановленных пакетах и
  Linux-песочнице, добавлены проверка окружения, выбор движка пересчёта, поведение при недоступном
  пересчёте, особенности CSV в русской локали, финальный чек-лист.
- Описание сокращено до лимита в 1024 символа и дополнено русскими формулировками запросов, чтобы
  навык срабатывал на «сделай таблицу в Excel», «почисти csv», «посчитай в xlsx».
- `scripts/office/soffice.py`: добавлен поиск `soffice` в стандартных каталогах Windows и macOS,
  поддержка `SOFFICE_PATH`, `LD_PRELOAD`-шим включается только на Linux.
- `scripts/recalc.py`: понятная ошибка при отсутствии LibreOffice, запасной разбор XML без
  `defusedxml`.
- Добавлен `scripts/recalc_excel.ps1` — пересчёт через COM-автоматизацию Excel для Windows, где
  LibreOffice обычно не установлен. Скрипт повторяет вызовы, пока Excel занят, проверяет, что файл
  не открыт только для чтения, и возвращает тот же формат JSON.
- Удалены каталоги `scripts/office/schemas`, `scripts/office/validators`, `scripts/office/helpers`
  и `scripts/office/validate.py`: они относятся к навыкам docx и pptx и в xlsx-навыке не
  используются. При необходимости их можно взять из исходного архива
  `C:\Users\User\Desktop\Навыки\.claude\xlsx-skill.zip`.

## Проверка

Выполнено на этой машине (Windows, Python 3.12, Microsoft Excel 2013, LibreOffice не установлен):

- `recalc.py` компилируется и корректно сообщает об отсутствии LibreOffice; для книги без формул
  возвращает `success` с `total_formulas: 0`.
- `recalc_excel.ps1`: успешный пересчёт (`B2 = 250`, `B3 = 125`, `B6 = 375`), обнаружение `#DIV/0!`
  и `#N/A` с адресами ячеек, отказ при файле, открытом только для чтения.
- Путь через LibreOffice не проверялся: программа на этой машине не установлена.

## Лицензия

Apache License 2.0, полный текст — в `LICENSE.txt`.
