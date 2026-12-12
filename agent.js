// ============================================================
//  AI-агент для работы с Excel через MCP
//  LLM: Ollama (локально) или Tatnet / GLM-5.2 (по env)
// ============================================================
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";
import OpenAI from "openai";

// ------------------ КОНФИГ ------------------
const FILE  = "D:/codex/10/requests.xlsx";
const SHEET = "Заявки";

const PROVIDERS = {
  ollama: {
    baseURL: "http://localhost:11434/v1/",
    apiKey:  "ollama",
    model:   process.env.OLLAMA_MODEL || "qwen2.5:7b",
  },
  tatnet: {
    baseURL: "https://ai.tatnet.cloud/v1",
    apiKey:  process.env.TATNET_AI_KEY || "",
    model:   process.env.TATNET_MODEL || "glm-5.2",
  },
};
const providerName = process.env.LLM_PROVIDER || "ollama";
const cfg = PROVIDERS[providerName];
if (!cfg) throw new Error(`Неизвестный LLM_PROVIDER: ${providerName}`);
if (providerName === "tatnet" && !cfg.apiKey) throw new Error("Нет TATNET_AI_KEY");

const llm = new OpenAI({ baseURL: cfg.baseURL, apiKey: cfg.apiKey });
const MODEL = cfg.model;

// ------------------ MCP ------------------
const transport = new StdioClientTransport({
  command: "npx",
  args: ["-y", "@negokaz/excel-mcp-server"],
});
const client = new Client({ name: "excel-agent", version: "1.0.0" });
await client.connect(transport);

function logMCP(arrow, tool, detail) {
  console.log(`[MCP] ${arrow} ${tool}${detail ? " — " + detail : ""}`);
}

async function callMCP(toolName, args) {
  logMCP("→", toolName, JSON.stringify(args));
  try {
    const res = await client.callTool({ name: toolName, arguments: args });
    const text = res.content?.find(c => c.type === "text")?.text ?? "";
    const isError = text.startsWith("Invalid") || /^error/i.test(text.slice(0, 100));
    logMCP("←", toolName, isError ? `ОШИБКА — ${text.slice(0, 200)}` : "OK");
    return { ok: !isError, text };
  } catch (e) {
    logMCP("←", toolName, `ОШИБКА — ${e.message}`);
    return { ok: false, text: `ОШИБКА MCP: ${e.message}` };
  }
}

const mcpTools = (await client.listTools()).tools.map(t => ({
  type: "function",
  function: {
    name: t.name,
    description: t.description || "",
    parameters: t.inputSchema,
  },
}));

// ------------------ ПРОМПТ ------------------
const SYSTEM_PROMPT = `Ты — AI-ассистент, управляющий Excel через MCP-инструменты.

⚠️ ФАЙЛ ФИКСИРОВАН, НИКОГДА НЕ МЕНЯЙ ПУТЬ:
   fileAbsolutePath = "${FILE}"
   sheetName = "${SHEET}"
ЗАПРЕЩЕНО использовать "/path/to/..." и любые другие пути. Только "${FILE}".

⚠️ ГЛАВНЫЕ ПРАВИЛА:
1. Добавить или изменить данные МОЖНО ТОЛЬКО через excel_write_to_sheet.
2. Слова "заявка добавлена", "статус изменён", "записано", "готово" ЗАПРЕЩЕНО говорить, если ты НЕ ВЫЗВАЛ excel_write_to_sheet в этом диалоге.
3. Данные бери ТОЛЬКО из excel_read_sheet. Не выдумывай ID, имена, статусы.
4. Если заявки с указанным ID/клиентом нет — скажи "Заявка не найдена. Изменения не внесены" и НЕ вызывай excel_write_to_sheet.
5. Если для новой заявки не указана проблема — задай уточняющий вопрос и НЕ вызывай excel_write_to_sheet.

АЛГОРИТМ "Добавь заявку":
  Шаг 1: excel_read_sheet({fileAbsolutePath: "${FILE}", sheetName: "${SHEET}"})
  Шаг 2: вычисли ID = max(существующих) + 1, номер строки N = кол-во строк данных + 2
  Шаг 3: excel_write_to_sheet({fileAbsolutePath: "${FILE}", sheetName: "${SHEET}", newSheet: false, range: "A{N}:D{N}", values: [[ID, "Клиент", "Проблема", "Новый"]]})
  Шаг 4: excel_read_sheet для проверки
  Шаг 5: только теперь скажи "Заявка №X добавлена"

АЛГОРИТМ "Измени статус":
  Шаг 1: excel_read_sheet
  Шаг 2: найди строку по ID или имени клиента
  Шаг 3: если не найдена — сообщи, НЕ вызывай write
  Шаг 4: excel_write_to_sheet только в колонку D нужной строки
  Шаг 5: excel_read_sheet для проверки
  Шаг 6: скажи "Статус заявки №X теперь «Y»"

АЛГОРИТМ "Покажи заявки":
  Шаг 1: excel_read_sheet
  Шаг 2: отфильтруй по статусу
  Шаг 3: выведи список (без вызова write)

Отвечай по-русски, кратко.`;

// ------------------ LLM-ЦИКЛ С ВАЛИДАЦИЕЙ ------------------
async function runAgent(userMessage, history = []) {
  const messages = [
    { role: "system", content: SYSTEM_PROMPT },
    ...history,
    { role: "user", content: userMessage },
  ];

  let writeWasCalled = false;
  let retriedForHallucination = false;

  for (let step = 0; step < 10; step++) {
    let response;
    try {
      response = await llm.chat.completions.create({
        model: MODEL,
        messages,
        tools: mcpTools,
        tool_choice: "auto",
        temperature: 0,
      });
    } catch (e) {
      return {
        answer: `Не удалось получить ответ от LLM (${providerName}): ${e.message}`,
        history: messages,
      };
    }

    const msg = response.choices[0].message;
    messages.push(msg);

    // Если LLM не вызывает инструменты — она хочет ответить
    if (!msg.tool_calls || msg.tool_calls.length === 0) {
      const content = msg.content || "";

      const claimsAction = /(заявк\w*\s+(успешно\s+)?(добавлен|создан|записан))|(статус\s+(успешно\s+)?(изменён|обновлён))|(изменил\s+статус)|(добавил\s+заявку)/i.test(content);

      if (claimsAction && !writeWasCalled && !retriedForHallucination) {
        console.log("[ПРОВЕРКА] LLM заявила о действии без вызова excel_write_to_sheet → принудительный повтор");
        messages.push({
          role: "user",
          content: "⚠️ СТОП. Ты утверждаешь, что действие выполнено, но НЕ ВЫЗВАЛ excel_write_to_sheet. Это запрещено. Вызови excel_write_to_sheet СЕЙЧАС с правильными параметрами или честно скажи, что не можешь выполнить.",
        });
        retriedForHallucination = true;
        continue;
      }

      return { answer: content || "(пустой ответ)", history: messages };
    }

    // Выполняем tool_calls
    for (const call of msg.tool_calls) {
      let args = {};
      try {
        args = JSON.parse(call.function.arguments || "{}");
      } catch (e) {
        messages.push({ role: "tool", tool_call_id: call.id, content: `Ошибка разбора аргументов: ${e.message}` });
        continue;
      }

      // Защита от выдуманного пути — принудительно подменяем
      if (args.fileAbsolutePath && args.fileAbsolutePath !== FILE) {
        console.log(`[ЗАЩИТА] LLM указала путь "${args.fileAbsolutePath}" → заменяю на ${FILE}`);
        args.fileAbsolutePath = FILE;
      }
      if (args.sheetName && args.sheetName !== SHEET) {
        args.sheetName = SHEET;
      }

      if (call.function.name === "excel_write_to_sheet") writeWasCalled = true;

      const { ok, text } = await callMCP(call.function.name, args);
      messages.push({
        role: "tool",
        tool_call_id: call.id,
        content: ok ? text : `ОШИБКА: ${text}`,
      });
    }
  }

  return {
    answer: "Агент превысил лимит шагов — проверьте логи MCP.",
    history: messages,
  };
}

// ------------------ ДЕМО ------------------
async function demo() {
  console.log(`\n=== LLM: ${providerName} / модель: ${MODEL} ===`);
  console.log(`=== Файл: ${FILE} (лист "${SHEET}") ===\n`);

  const script = [
    { name: "1. Добавить заявку Анны",        dialog: ["Добавь заявку от Анны Смирновой: ноутбук сильно тормозит."] },
    { name: "2. Изменить статус Анны",         dialog: ["Измени статус заявки Анны Смирновой на \"В работе\".", "Да, подтверждаю."] },
    { name: "3. Показать заявки «В работе»",   dialog: ["Покажи все заявки со статусом \"В работе\"."] },
    { name: "4. Ошибка: заявка №999",          dialog: ["Измени статус заявки №999 на \"Готово\"."] },
    { name: "5. Ошибка: без описания",         dialog: ["Добавь новую заявку от Дмитрия."] },
  ];

  for (const scenario of script) {
    console.log("\n" + "═".repeat(70));
    console.log(`  СЦЕНАРИЙ ${scenario.name}`);
    console.log("═".repeat(70));

    let history = [];
    for (const userMsg of scenario.dialog) {
      console.log(`\nПользователь: ${userMsg}`);
      const { answer, history: newHistory } = await runAgent(userMsg, history);
      history = newHistory;
      console.log(`Агент: ${answer}`);
    }
  }
}

try {
  await demo();
} catch (e) {
  console.error("\nКритическая ошибка:", e.message);
} finally {
  process.exit(0);
}