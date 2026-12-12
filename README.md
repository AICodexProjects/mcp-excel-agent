# MCP Excel Agent — ДЗ Pro

AI-агент, который управляет реальным Excel-файлом через **MCP-сервер** (`@negokaz/excel-mcp-server`) и локальную или внешнюю LLM. Пользователь пишет команды на естественном языке — агент сам выбирает MCP-инструмент, читает/изменяет `requests.xlsx` и отвечает по-русски.

## Архитектура
Пользователь (консоль)
↓
AI-агент (Node.js + OpenAI SDK)
↓ tool_call
LLM (Ollama qwen2.5:7b ИЛИ Tatnet / GLM-5.2)
↓ выбранный инструмент
MCP-сервер (@negokaz/excel-mcp-server, stdio)
↓
Excel-файл requests.xlsx


Ключевой принцип: **все операции с Excel идут только через MCP**. Прямого чтения через `openpyxl`/`pandas`/`exceljs` в агенте нет (`exceljs` используется только в `create_xlsx.js` для создания исходного файла).

## MCP-сервер

- **Название:** `@negokaz/excel-mcp-server`
- **Ссылка:** https://www.npmjs.com/package/@negokaz/excel-mcp-server
- **Запуск:** `npx -y @negokaz/excel-mcp-server` (автоматически через `StdioClientTransport` в `agent.js`)
- **Транспорт:** stdio (локальный дочерний процесс)

### Используемые инструменты

| Инструмент | Назначение |
|---|---|
| `excel_read_sheet` | Чтение листа по диапазону |
| `excel_write_to_sheet` | Запись значений в диапазон |
| `excel_describe_sheets` | Метаданные листов |

## LLM: два провайдера

Код поддерживает **два режима** через переменные окружения:

| Провайдер | `LLM_PROVIDER` | Модель по умолчанию | Требуется |
|---|---|---|---|
| Ollama (локально) | `ollama` | `qwen2.5:7b` | `ollama serve` |
| Tatnet / GLM | `tatnet` | `glm-5.2` | `TATNET_AI_KEY` |

Переключение — без правки кода:

```powershell
# Ollama
$env:LLM_PROVIDER = "ollama"
$env:OLLAMA_MODEL = "qwen2.5:7b"

# Tatnet
$env:LLM_PROVIDER = "tatnet"
$env:TATNET_AI_KEY = "ваш_ключ"
$env:TATNET_MODEL = "glm-5.2"

Установка и запуск
1. Требования
Node.js 20+

Ollama (если локальная LLM): https://ollama.com

2. Установка зависимостей

cd D:\codex\10
npm install

3. Ollama (если используете локальную модель)

ollama pull qwen2.5:7b
ollama serve

Окно с ollama serve оставьте открытым.
4. Создание исходного Excel-файла

node create_xlsx.js

Создаёт requests.xlsx с тремя заявками (Иван Петров, Мария Соколова, Олег Иванов).

5. Запуск агента

# для Ollama
$env:LLM_PROVIDER = "ollama"
$env:OLLAMA_MODEL = "qwen2.5:7b"
node agent.js

# или для Tatnet
$env:LLM_PROVIDER = "tatnet"
$env:TATNET_AI_KEY = "ваш_ключ"
node agent.js

Демонстрируемые сценарии
Агент выполняет пять сценариев последовательно, печатая каждый вызов MCP (имя инструмента, аргументы, результат):

Добавление заявки: «Добавь заявку от Анны Смирновой: ноутбук сильно тормозит» → ID 104, статус «Новый».

Изменение статуса: «Измени статус заявки Анны Смирновой на "В работе"» → подтверждение → запись в D5.

Фильтрация: «Покажи все заявки со статусом "В работе"» → две заявки (Мария, Анна).

Ошибка — заявка не найдена: «Измени статус заявки №999 на "Готово"» → «Заявка с ID 999 не найдена. Изменения не внесены» (без записи).

Ошибка — недостаточно данных: «Добавь новую заявку от Дмитрия» → уточняющий вопрос, без вызова excel_write_to_sheet.

Пример вывода (реальный прогон на GLM-5.2):

══════════════════════════════════════════════════════════════════════
  СЦЕНАРИЙ 1. Добавить заявку Анны
══════════════════════════════════════════════════════════════════════

Пользователь: Добавь заявку от Анны Смирновой: ноутбук сильно тормозит.
[MCP] → excel_read_sheet — {"fileAbsolutePath":"D:/codex/10/requests.xlsx","sheetName":"Заявки"}
[MCP] ← excel_read_sheet — OK
[MCP] → excel_write_to_sheet — {"fileAbsolutePath":"D:/codex/10/requests.xlsx","sheetName":"Заявки","newSheet":false,"range":"A5:D5","values":[[104,"Анна Смирнова","Ноутбук сильно тормозит","Новый"]]}
[MCP] ← excel_write_to_sheet — OK
[MCP] → excel_read_sheet — {"fileAbsolutePath":"D:/codex/10/requests.xlsx","sheetName":"Заявки"}
[MCP] ← excel_read_sheet — OK
Агент: Заявка №104 добавлена. Клиент: Анна Смирнова, проблема: ноутбук сильно тормозит, статус: Новый.

Обработка ошибок
Заявка не найдена: модель получает данные через excel_read_sheet, не находит запись и не вызывает excel_write_to_sheet.

Недостаточно информации: промпт запрещает запись без описания проблемы — агент задаёт уточняющий вопрос.

Ошибка MCP: обёрнута в try/catch, пользователю выводится понятное сообщение без выдумывания данных.

Ошибка LLM: при недоступности провайдера агент сообщает Не удалось получить ответ от LLM (...) вместо галлюцинации.

Дополнительно в коде есть защиты:

[ЗАЩИТА] — если LLM пытается использовать путь, отличный от D:/codex/10/requests.xlsx, он принудительно заменяется.

[ПРОВЕРКА] — если LLM заявляет о выполненном действии без вызова excel_write_to_sheet, диалог повторяется с требованием вызвать инструмент.

Структура проекта

agent.js           — агент: MCP-клиент + LLM-цикл + демо-сценарии
create_xlsx.js     — генерация исходного requests.xlsx (exceljs)
package.json       — зависимости
requests.xlsx      — исходный Excel-файл (лист «Заявки»)
screenshots/       — скриншоты работы

Ограничения
Собственный MCP-сервер не создавался: используется готовый @negokaz/excel-mcp-server.

LLM: локальная Ollama (qwen2.5:7b) или OpenAI-совместимый API (Tatnet / GLM-5.2).

На CPU qwen2.5:7b может ошибаться в многошаговых диалогах; для стабильной работы рекомендуется GLM-5.2 через Tatnet.

## Скриншоты
<img width="826" height="601" alt="scenario_3_5" src="https://github.com/user-attachments/assets/32c07a10-fbb4-4bb7-9386-8931a86ffcdb" />
<img width="831" height="574" alt="scenario_1_2" src="https://github.com/user-attachments/assets/55d8f433-9124-4100-ab88-6c6378966e79" />





