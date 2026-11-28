// Мост к хукам Claude Code: те же скрипты из ~/.claude/hooks
// работают и в OpenCode 2.x (программа OpenCode Desktop и команда opencode в терминале).
// - protect.py (до действия): "deny" -> действие запрещено; "ask" -> подтверждение
//   даёт правило permission в opencode.json (удаление спрашивается там).
// - check_after_edit.py (после правки): ошибка синтаксиса -> текст ошибки
//   добавляется к результату инструмента, агент видит его и исправляет.
import { spawnSync } from "node:child_process";
import { appendFileSync } from "node:fs";

const HOOKS = "__HOME__/.claude/hooks";
const DEBUG_LOG = process.env.CLAUDE_HOOKS_DEBUG ? "__HOME__/.config/opencode/claude-hooks.log" : null;
const NAMES = { shell: "PowerShell", bash: "Bash", edit: "Edit", write: "Write", multiedit: "MultiEdit", apply_patch: "Edit" };
const EDIT_TOOLS = ["edit", "write", "multiedit", "apply_patch"];

function log(...a) {
  if (DEBUG_LOG) try { appendFileSync(DEBUG_LOG, JSON.stringify(a) + "\n"); } catch {}
}

function toClaude(tool, args = {}) {
  const t = String(tool || "").toLowerCase();
  const name = NAMES[t] || (t.includes("_") ? "mcp__" + tool : tool);
  const input = { ...args };
  const path = args.filePath || args.file_path || args.path;
  if (path) input.file_path = path;
  return { tool_name: name, tool_input: input };
}

function run(script, payload) {
  const r = spawnSync("python", ["-I", `${HOOKS}/${script}`], {
    input: Buffer.from(JSON.stringify(payload), "utf8"),
    timeout: 60000,
  });
  return {
    code: r.status ?? 0,
    out: (r.stdout || "").toString("utf8"),
    err: (r.stderr || "").toString("utf8"),
  };
}

// Решение protect.py: { decision: "deny" | "ask", reason } или null
function protectDecision(tool, args) {
  const res = run("protect.py", toClaude(tool, args));
  try {
    const d = JSON.parse(res.out).hookSpecificOutput;
    if (d?.permissionDecision === "deny" || d?.permissionDecision === "ask")
      return { decision: d.permissionDecision, reason: d.permissionDecisionReason };
  } catch {}
  return null;
}

// Возвращает текст ошибки синтаксиса или null
function syntaxError(tool, args) {
  if (!EDIT_TOOLS.includes(String(tool || "").toLowerCase())) return null;
  const res = run("check_after_edit.py", toClaude(tool, args));
  return res.code === 2 && res.err ? res.err.trim() : null;
}

// Формат плагина OpenCode 2.x: default { id, setup }
export default {
  id: "claude-hooks",
  setup: async (api) => {
    api.tool.hook("execute.before", async (call) => {
      log("before", Object.keys(call), call.tool, call.input, call.sessionID);
      const d = protectDecision(call.tool, call.input);
      if (!d) return;
      if (d.decision === "deny") throw new Error(d.reason);
      // "ask": спросить пользователя через систему подтверждений OpenCode
      // (в приложении — окно, с телефона — кнопки в мессенджере).
      const what = call.input?.command || call.input?.filePath || call.input?.path || call.tool;
      await api.permission.assert({
        sessionID: call.sessionID,
        action: "delete",
        resources: [String(what)],
        metadata: { reason: d.reason },
      });
    });
    api.tool.hook("execute.after", async (call) => {
      log("after", call.tool, call.status, typeof call.result, call.result);
      if (call.status !== "completed") return;
      const err = syntaxError(call.tool, call.input);
      if (!err) return;
      const r = call.result;
      if (typeof r === "string") { call.result = `${r}\n\n${err}`; return; }
      const next = { ...(r || {}) };
      if (typeof next.output === "string" || !Array.isArray(next.content)) next.output = `${next.output ?? ""}\n\n${err}`;
      if (Array.isArray(next.content)) next.content = [...next.content, { type: "text", text: err }];
      call.result = next;
    });
  },
};
