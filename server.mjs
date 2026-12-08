import https from 'node:https';
import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { spawn, spawnSync } from 'node:child_process';
import { DatabaseSync } from 'node:sqlite';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const HOST = '127.0.0.1';
const PORT = 38443;
const PUBLIC_DIR = path.join(__dirname, 'public');
const SANDBOX_CWD = path.join(__dirname, 'sandbox_cwd');
const LABELS_FILE = path.join(__dirname, 'session_labels.json');
const DESKTOP_BRAIN_DIR = path.join(os.homedir(), '.gemini', 'antigravity', 'brain');
const DESKTOP_SUMMARIES_DB = path.join(os.homedir(), '.gemini', 'antigravity', 'conversation_summaries.db');
const MAX_BODY_BYTES = 2 * 1024 * 1024; // 2MB
const ALLOWED_EFFORTS = new Set(['low', 'medium', 'high']);
const ID_REGEX = /^[a-zA-Z0-9_-]{4,128}$/;

const MIME_TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.png': 'image/png',
  '.svg': 'image/svg+xml',
  '.json': 'application/json; charset=utf-8',
  '.ico': 'image/x-icon',
};

/**
 * 加载本地 HTTPS 证书：优先使用 office-addin-dev-certs，其次回退项目内 certs 目录。
 */
function loadCertificates() {
  const devCertDir = path.join(os.homedir(), '.office-addin-dev-certs');
  const devKey = path.join(devCertDir, 'localhost.key');
  const devCrt = path.join(devCertDir, 'localhost.crt');

  if (fs.existsSync(devKey) && fs.existsSync(devCrt)) {
    return {
      certSource: 'office-addin-dev-certs',
      key: fs.readFileSync(devKey),
      cert: fs.readFileSync(devCrt),
    };
  }

  const localKey = path.join(__dirname, 'certs', 'localhost.key');
  const localCrt = path.join(__dirname, 'certs', 'localhost.crt');
  if (fs.existsSync(localKey) && fs.existsSync(localCrt)) {
    return {
      certSource: 'local-certs',
      key: fs.readFileSync(localKey),
      cert: fs.readFileSync(localCrt),
    };
  }

  throw new Error(
    '未找到本地 HTTPS 证书。请先运行 ./install_mac_word.sh 生成受信任证书，或在 ./certs/ 下放置 localhost.key 与 localhost.crt。'
  );
}

/**
 * 读取并解析 JSON 请求体。
 */
function readJsonBody(req) {
  return new Promise((resolve, reject) => {
    let size = 0;
    const chunks = [];
    req.on('data', (chunk) => {
      size += chunk.length;
      if (size > MAX_BODY_BYTES) {
        reject(new Error('请求体过大'));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => {
      try {
        const raw = Buffer.concat(chunks).toString('utf8');
        resolve(raw ? JSON.parse(raw) : {});
      } catch {
        reject(new Error('无效的 JSON 请求体'));
      }
    });
    req.on('error', (err) => reject(err));
  });
}

/**
 * 发送单条 SSE 事件。
 */
function sendSse(res, event, data) {
  if (res.writableEnded) return;
  res.write(`event: ${event}\ndata: ${JSON.stringify(data)}\n\n`);
}

/**
 * 发送 JSON 响应。
 */
function sendJson(res, status, data) {
  res.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Cache-Control': 'no-store',
  });
  res.end(JSON.stringify(data));
}

/**
 * 读取本地会话别名映射。
 */
function loadLabels() {
  try {
    if (!fs.existsSync(LABELS_FILE)) return {};
    const parsed = JSON.parse(fs.readFileSync(LABELS_FILE, 'utf8'));
    return parsed && typeof parsed === 'object' && !Array.isArray(parsed) ? parsed : {};
  } catch {
    return {};
  }
}

/**
 * 保存本地会话别名映射。
 */
function saveLabels(labels) {
  fs.writeFileSync(LABELS_FILE, JSON.stringify(labels, null, 2), 'utf8');
}

/**
 * 格式化本地时间为 YYYY-MM-DD HH:MM。
 */
function formatLocalTime(ms) {
  const d = new Date(ms);
  const pad = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

/**
 * 列出本机 agy CLI 历史对话（用于 Word 共创续接）。
 */
function listWordConversations() {
  return new Promise((resolve, reject) => {
    if (!fs.existsSync(SANDBOX_CWD)) {
      fs.mkdirSync(SANDBOX_CWD, { recursive: true });
    }
    const child = spawn('agy', ['conversations', 'list', '--sort', 'age', '--limit', '0'], {
      cwd: SANDBOX_CWD,
      stdio: ['ignore', 'pipe', 'pipe'],
    });
    let stdout = '';
    let stderr = '';
    child.stdout.on('data', (c) => {
      stdout += c.toString('utf8');
    });
    child.stderr.on('data', (c) => {
      if (stderr.length < 240) stderr += c.toString('utf8');
    });
    child.on('error', (err) => reject(err));
    child.on('close', (code) => {
      if (code !== 0 && !stdout) {
        reject(new Error(stderr.trim() || `agy conversations list exited ${code}`));
        return;
      }
      const labels = loadLabels();
      const items = [];
      const rowRegex = /^\s*([a-zA-Z0-9_-]{8,128})\s+([\d.]+\s+[KMGT]?B)\s+(\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2})\s+(\S+)\s+(.*)$/i;
      for (const line of stdout.split(/\r?\n/)) {
        const m = line.match(rowRegex);
        if (!m) continue;
        const id = m[1];
        const size = m[2];
        const modified = m[3];
        const rawTitle = (m[5] || '').trim();
        const customLabel = typeof labels[id] === 'string' ? labels[id].trim() : '';
        let displayTitle = customLabel;
        if (!displayTitle) {
          if (!rawTitle || rawTitle.startsWith('你正在作为 Microsoft Word 文档共创助手')) {
            displayTitle = `Word 共创 (${modified})`;
          } else {
            displayTitle = rawTitle.length > 40 ? `${rawTitle.slice(0, 40)}…` : rawTitle;
          }
        }
        items.push({
          id,
          title: displayTitle,
          modified,
          size,
          hasCustomLabel: Boolean(customLabel),
        });
      }
      items.sort((a, b) => b.modified.localeCompare(a.modified));
      resolve(items.slice(0, 30));
    });
  });
}

/**
 * 清理消息中的内部 XML 标签并压缩空白。
 */
function stripUserRequestTags(text) {
  if (typeof text !== 'string') return '';
  return text
    .replace(/<\/?USER_REQUEST>/gi, ' ')
    .replace(/<ADDITIONAL_METADATA>[\s\S]*?<\/ADDITIONAL_METADATA>/gi, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * 截断过长标题。
 */
function truncateTitle(text, maxLen = 48) {
  if (!text) return '';
  return text.length > maxLen ? `${text.slice(0, maxLen)}…` : text;
}

/**
 * 获取指定桌面端对话根目录下的 .md 产物文件名。
 */
function getArtifactsForDesktopConv(id) {
  const convDir = path.join(DESKTOP_BRAIN_DIR, id);
  try {
    return fs
      .readdirSync(convDir, { withFileTypes: true })
      .filter((d) => d.isFile() && d.name.toLowerCase().endsWith('.md'))
      .map((d) => d.name)
      .sort();
  } catch {
    return [];
  }
}

/**
 * 获取桌面端对话 transcript.jsonl 路径及 mtimeMs（不存在则返回 null）。
 */
function getDesktopTranscriptStat(id) {
  if (!ID_REGEX.test(id)) return null;
  const transcriptPath = path.join(DESKTOP_BRAIN_DIR, id, '.system_generated', 'logs', 'transcript.jsonl');
  if (!fs.existsSync(transcriptPath)) return null;
  try {
    return { transcriptPath, mtimeMs: fs.statSync(transcriptPath).mtimeMs };
  } catch {
    return null;
  }
}

/**
 * 优先 1：通过本地 ConversationService 获取桌面端真实标题与列表。
 */
function fetchDesktopFromService() {
  return new Promise((resolve, reject) => {
    const lsAddress = (process.env.ANTIGRAVITY_LS_ADDRESS || '').trim();
    const csrfToken = (process.env.ANTIGRAVITY_CSRF_TOKEN || '').trim();
    if (!lsAddress || !csrfToken) {
      reject(new Error('ConversationService env unavailable'));
      return;
    }

    const colonIdx = lsAddress.lastIndexOf(':');
    if (colonIdx <= 0) {
      reject(new Error('Invalid ANTIGRAVITY_LS_ADDRESS'));
      return;
    }
    const hostname = lsAddress.slice(0, colonIdx);
    const port = Number(lsAddress.slice(colonIdx + 1));
    if (!port) {
      reject(new Error('Invalid LS port'));
      return;
    }

    const body = JSON.stringify({
      pageSize: 50,
      parentConversationId: '',
      includeArchived: false,
    });

    const req = http.request(
      {
        hostname,
        port,
        path: '/product.v1.ConversationService/ListConversations',
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'Content-Length': Buffer.byteLength(body),
          'Connect-Protocol-Version': '1',
          'x-antigravity-csrf-token': csrfToken,
        },
        timeout: 2000,
      },
      (res) => {
        const chunks = [];
        res.on('data', (c) => chunks.push(c));
        res.on('end', () => {
          if (res.statusCode !== 200) {
            reject(new Error(`LS HTTP ${res.statusCode}`));
            return;
          }
          try {
            const parsed = JSON.parse(Buffer.concat(chunks).toString('utf8'));
            const convs = Array.isArray(parsed.conversations) ? parsed.conversations : [];
            const items = [];
            for (const c of convs) {
              const id = typeof c.id === 'string' ? c.id.trim() : '';
              const stat = getDesktopTranscriptStat(id);
              if (!stat) continue;
              const annTitle = stripUserRequestTags(c.annotations?.title || '');
              const summary = stripUserRequestTags(c.state?.summary || '');
              const artifacts = getArtifactsForDesktopConv(id);
              const title = truncateTitle(
                annTitle || summary || (artifacts.length > 0 ? artifacts[0] : `桌面对话 (${id.slice(0, 8)})`)
              );
              let modifiedMs = stat.mtimeMs;
              if (c.state?.updateTime) {
                const parsedMs = Date.parse(c.state.updateTime);
                if (!Number.isNaN(parsedMs)) modifiedMs = parsedMs;
              }
              items.push({
                id,
                title,
                modified: formatLocalTime(modifiedMs),
                artifacts,
              });
              if (items.length >= 30) break;
            }
            resolve(items);
          } catch (err) {
            reject(err);
          }
        });
      }
    );

    req.on('timeout', () => {
      req.destroy(new Error('LS request timeout'));
    });
    req.on('error', (err) => reject(err));
    req.write(body);
    req.end();
  });
}

/**
 * 优先 2：只读查询 conversation_summaries.db 获取桌面端真实标题与主对话列表。
 */
function readDesktopFromSqlite() {
  if (!fs.existsSync(DESKTOP_SUMMARIES_DB)) {
    throw new Error('conversation_summaries.db not found');
  }
  const db = new DatabaseSync(DESKTOP_SUMMARIES_DB, { readOnly: true });
  try {
    const rows = db
      .prepare(
        "SELECT conversation_id, title, preview, last_modified_time FROM conversation_summaries WHERE parent_conversation_id = '' AND nesting_depth = 0 ORDER BY last_modified_time DESC LIMIT 50"
      )
      .all();

    const items = [];
    for (const row of rows) {
      const id = typeof row.conversation_id === 'string' ? row.conversation_id.trim() : '';
      const stat = getDesktopTranscriptStat(id);
      if (!stat) continue;
      const cleanTitle = stripUserRequestTags(row.title || '');
      const cleanPreview = stripUserRequestTags(row.preview || '');
      const artifacts = getArtifactsForDesktopConv(id);
      const title = truncateTitle(
        cleanTitle || cleanPreview || (artifacts.length > 0 ? artifacts[0] : `桌面对话 (${id.slice(0, 8)})`)
      );
      let modifiedMs = stat.mtimeMs;
      if (row.last_modified_time) {
        const parsedMs = Date.parse(String(row.last_modified_time));
        if (!Number.isNaN(parsedMs)) modifiedMs = parsedMs;
      }
      items.push({
        id,
        title,
        modified: formatLocalTime(modifiedMs),
        artifacts,
      });
      if (items.length >= 30) break;
    }
    return items;
  } finally {
    db.close();
  }
}

/**
 * 优先 3：兜底扫描 ~/.gemini/antigravity/brain/（过滤无 USER_INPUT 且无产物的子代理目录）。
 */
function scanDesktopBrainFallback() {
  if (!fs.existsSync(DESKTOP_BRAIN_DIR)) return [];
  const dirEntries = fs.readdirSync(DESKTOP_BRAIN_DIR, { withFileTypes: true });
  const candidates = [];

  for (const entry of dirEntries) {
    if (!entry.isDirectory()) continue;
    const id = entry.name;
    if (id.startsWith('.') || id === 'tempmediaStorage') continue;
    const stat = getDesktopTranscriptStat(id);
    if (!stat) continue;
    candidates.push({ id, transcriptPath: stat.transcriptPath, mtimeMs: stat.mtimeMs });
  }

  candidates.sort((a, b) => b.mtimeMs - a.mtimeMs);
  const items = [];

  for (const { id, transcriptPath, mtimeMs } of candidates) {
    const artifacts = getArtifactsForDesktopConv(id);
    let title = '';
    try {
      const lines = fs.readFileSync(transcriptPath, 'utf8').split(/\r?\n/);
      for (const line of lines) {
        if (!line.trim()) continue;
        let obj;
        try {
          obj = JSON.parse(line);
        } catch {
          continue;
        }
        if (obj.type === 'USER_INPUT' && typeof obj.content === 'string' && obj.content.trim()) {
          title = truncateTitle(stripUserRequestTags(obj.content));
          break;
        }
      }
    } catch {
      // 忽略读取异常
    }

    // 跳过没有用户输入且没有产物的内部子代理目录
    if (!title && artifacts.length === 0) continue;

    items.push({
      id,
      title: title || artifacts[0],
      modified: formatLocalTime(mtimeMs),
      artifacts,
    });
    if (items.length >= 30) break;
  }
  return items;
}

/**
 * 列出 Antigravity 桌面端工作区历史对话（三层只读优先级：LS 接口 -> SQLite 摘要库 -> 目录扫描）。
 */
async function listDesktopConversations() {
  try {
    const items = await fetchDesktopFromService();
    if (items.length > 0) return items;
  } catch {
    // 回退到 SQLite 只读读取
  }

  try {
    const items = readDesktopFromSqlite();
    if (items.length > 0) return items;
  } catch {
    // 回退到目录扫描
  }

  return scanDesktopBrainFallback();
}

/**
 * 只读提取指定桌面端工作区对话的上下文与 Markdown 产物。
 */
function extractDesktopContext(desktopConversationId) {
  if (!ID_REGEX.test(desktopConversationId)) {
    throw new Error('桌面端对话 ID 格式无效');
  }
  const convDir = path.resolve(DESKTOP_BRAIN_DIR, desktopConversationId);
  if (!convDir.startsWith(DESKTOP_BRAIN_DIR + path.sep) || !fs.existsSync(convDir)) {
    throw new Error('指定的桌面端对话不存在');
  }

  const transcriptPath = path.join(convDir, '.system_generated', 'logs', 'transcript.jsonl');
  const turns = [];
  if (fs.existsSync(transcriptPath)) {
    const lines = fs.readFileSync(transcriptPath, 'utf8').split(/\r?\n/);
    for (const line of lines) {
      if (!line.trim()) continue;
      let obj;
      try {
        obj = JSON.parse(line);
      } catch {
        continue;
      }
      if (obj.type === 'USER_INPUT' && typeof obj.content === 'string' && obj.content.trim()) {
        turns.push(`用户: ${obj.content.trim()}`);
      } else if (
        obj.type === 'PLANNER_RESPONSE' &&
        (!Array.isArray(obj.tool_calls) || obj.tool_calls.length === 0) &&
        typeof obj.content === 'string' &&
        obj.content.trim()
      ) {
        turns.push(`助手: ${obj.content.trim()}`);
      }
    }
  }

  // 从后往前保留最近若干轮，总字符上限 10000
  const selectedTurns = [];
  let turnsChars = 0;
  for (let i = turns.length - 1; i >= 0; i--) {
    const t = turns[i];
    if (turnsChars + t.length > 10000) {
      if (selectedTurns.length === 0) {
        selectedTurns.unshift(t.slice(-10000));
      }
      break;
    }
    selectedTurns.unshift(t);
    turnsChars += t.length + 2;
  }

  // 读取根目录下的 .md 产物文件（最多 3 个，总计上限 6000 字符）
  const artifactBlocks = [];
  let mdChars = 0;
  try {
    const mdNames = fs
      .readdirSync(convDir, { withFileTypes: true })
      .filter((d) => d.isFile() && d.name.toLowerCase().endsWith('.md'))
      .map((d) => d.name)
      .sort()
      .slice(0, 3);
    for (const name of mdNames) {
      const remaining = 6000 - mdChars;
      if (remaining <= 0) break;
      const raw = fs.readFileSync(path.join(convDir, name), 'utf8').trim();
      if (!raw) continue;
      const snippet = raw.length > remaining ? `${raw.slice(0, remaining)}\n…（已截断）` : raw;
      artifactBlocks.push(`--- 产物文件: ${name} ---\n${snippet}`);
      mdChars += snippet.length;
    }
  } catch {
    // 忽略产物读取失败
  }

  const sections = [];
  if (selectedTurns.length > 0) {
    sections.push('【历史对话摘要】\n' + selectedTurns.join('\n\n'));
  }
  if (artifactBlocks.length > 0) {
    sections.push('【工作区产出文档】\n' + artifactBlocks.join('\n\n'));
  }
  return sections.join('\n\n');
}

const SYSTEM_PROMPT = [
  '你正在作为 Microsoft Word 文档共创助手，帮助用户润色、修改或审阅文稿。请全程使用简体中文进行说明与沟通（原文为英文或双语学术术语时保持对应语言）。',
  '输出规范：',
  '1. 当需要给出可直接写回文档的改写/译文/扩写结果时，请严格使用 <revised>修改后的纯净文本</revised> 包裹最终文本，其中不要夹杂多余引号、序号或说明。',
  '2. 请严格使用 <explanation>简明修改理由或核心建议</explanation> 包裹修改说明。',
  '3. 如果用户的指令只是提问、逻辑挑刺或审阅意见（无需直接替换原文），可以省略 <revised> 标签，仅用 <explanation> 给出建议。',
].join('\n');

/**
 * 构造用户侧上下文与指令消息（不包含任何本地日志输出）。
 */
function buildUserMessage({ selectedText, instruction, fullContext, desktopContext, isFollowUp }) {
  const parts = [];

  if (desktopContext && desktopContext.trim()) {
    parts.push(
      '【引用的 Antigravity 桌面端工作区对话上下文（仅供背景参考，勿直接改写）】',
      desktopContext.trim(),
      ''
    );
  }

  if (fullContext && fullContext.trim()) {
    parts.push('【文档参考上下文（仅供理解语境，勿整体改写）】', fullContext.trim(), '');
  }

  if (selectedText && selectedText.trim()) {
    parts.push('【用户当前选中的目标文本】', selectedText.trim(), '');
  } else if (!isFollowUp) {
    parts.push('【用户当前选中的目标文本】', '（当前未选中特定句子，请根据用户指令直接创作或作答）', '');
  }

  parts.push('【用户本次修改/共创指令】', instruction.trim());
  return parts.join('\n');
}

/**
 * 构造发送给 agy 的完整共创提示词。
 */
function buildPrompt(params) {
  return `${SYSTEM_PROMPT}\n\n${buildUserMessage(params)}`;
}

/**
 * 检测本机是否已安装 agy CLI。
 */
function hasAgyCli() {
  try {
    return spawnSync('which', ['agy'], { stdio: 'ignore' }).status === 0;
  } catch {
    return false;
  }
}

/**
 * 校验并规范化 OpenAI 兼容接口地址。
 */
function normalizeOpenAiUrl(rawBaseUrl) {
  const raw = typeof rawBaseUrl === 'string' && rawBaseUrl.trim()
    ? rawBaseUrl.trim()
    : 'https://api.openai.com/v1';
  let parsed;
  try {
    parsed = new URL(raw);
  } catch {
    throw new Error('OpenAI Base URL 格式无效');
  }
  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
    throw new Error('OpenAI Base URL 必须以 http:// 或 https:// 开头');
  }
  const cleanPath = parsed.pathname.replace(/\/+$/, '');
  if (!cleanPath.endsWith('/chat/completions')) {
    parsed.pathname = `${cleanPath}/chat/completions`;
  } else {
    parsed.pathname = cleanPath;
  }
  return parsed.toString();
}

/**
 * 处理静态资源请求。
 */
function handleStatic(req, res, urlPath) {
  const cleanPath = urlPath === '/' ? '/taskpane.html' : urlPath;
  const resolved = path.resolve(PUBLIC_DIR, '.' + cleanPath);
  if (!resolved.startsWith(PUBLIC_DIR + path.sep) && resolved !== PUBLIC_DIR) {
    res.writeHead(403, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end('Forbidden');
    return;
  }

  if (!fs.existsSync(resolved) || fs.statSync(resolved).isDirectory()) {
    res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end('Not Found');
    return;
  }

  const ext = path.extname(resolved).toLowerCase();
  const contentType = MIME_TYPES[ext] || 'application/octet-stream';
  res.writeHead(200, {
    'Content-Type': contentType,
    'Cache-Control': 'no-store',
  });
  fs.createReadStream(resolved).pipe(res);
}

/**
 * 处理 OpenAI 兼容接口流式对话请求（绝不打印或落盘 apiKey 与正文）。
 */
async function handleOpenAiChat(req, res, payload, desktopContext) {
  const selectedText = typeof payload.selectedText === 'string' ? payload.selectedText : '';
  const instruction = typeof payload.instruction === 'string' ? payload.instruction : '';
  const fullContext = typeof payload.fullContext === 'string' ? payload.fullContext : '';
  const cfg = payload.openaiConfig && typeof payload.openaiConfig === 'object' ? payload.openaiConfig : {};

  let endpointUrl;
  try {
    endpointUrl = normalizeOpenAiUrl(cfg.baseUrl);
  } catch (err) {
    sendJson(res, 400, { error: err.message });
    return;
  }

  const model = typeof cfg.model === 'string' && cfg.model.trim() ? cfg.model.trim() : 'gpt-4o-mini';
  const apiKey = typeof cfg.apiKey === 'string' ? cfg.apiKey.trim() : '';

  const safeHistory = [];
  if (Array.isArray(payload.history)) {
    for (const item of payload.history.slice(-16)) {
      if (!item || typeof item !== 'object') continue;
      if (item.role !== 'user' && item.role !== 'assistant') continue;
      if (typeof item.content !== 'string' || !item.content.trim()) continue;
      safeHistory.push({ role: item.role, content: item.content });
    }
  }

  const userMessage = buildUserMessage({
    selectedText,
    instruction,
    fullContext,
    desktopContext,
    isFollowUp: safeHistory.length > 0,
  });

  const messages = [
    { role: 'system', content: SYSTEM_PROMPT },
    ...safeHistory,
    { role: 'user', content: userMessage },
  ];

  res.writeHead(200, {
    'Content-Type': 'text/event-stream; charset=utf-8',
    'Cache-Control': 'no-store, no-transform',
    'Connection': 'keep-alive',
  });

  const abortController = new AbortController();
  let clientClosed = false;
  res.on('close', () => {
    if (!res.writableEnded) {
      clientClosed = true;
      abortController.abort();
    }
  });

  const startMs = Date.now();
  const headers = { 'Content-Type': 'application/json' };
  if (apiKey) {
    headers.Authorization = `Bearer ${apiKey}`;
  }

  try {
    const upstream = await fetch(endpointUrl, {
      method: 'POST',
      headers,
      body: JSON.stringify({ model, messages, stream: true }),
      signal: abortController.signal,
    });

    if (!upstream.ok || !upstream.body) {
      let errMsg = `上游接口返回 HTTP ${upstream.status}`;
      try {
        const rawErr = (await upstream.text()).slice(0, 240).trim();
        if (rawErr) {
          try {
            const parsed = JSON.parse(rawErr);
            if (parsed?.error?.message) {
              errMsg = `上游错误 (${upstream.status}): ${String(parsed.error.message).slice(0, 180)}`;
            }
          } catch {
            errMsg = `上游错误 (${upstream.status}): ${rawErr.slice(0, 140)}`;
          }
        }
      } catch {
        // 忽略读取错误体失败
      }
      if (!clientClosed && !res.writableEnded) {
        sendSse(res, 'error', { message: errMsg });
        res.end();
      }
      return;
    }

    sendSse(res, 'init', { provider: 'openai' });

    const reader = upstream.body.getReader();
    const decoder = new TextDecoder('utf-8');
    let buffer = '';
    let accumulated = '';
    let finished = false;

    while (!finished && !clientClosed) {
      const { done, value } = await reader.read();
      if (done) break;
      buffer += decoder.decode(value, { stream: true });

      let nlIdx;
      while ((nlIdx = buffer.indexOf('\n')) !== -1) {
        const line = buffer.slice(0, nlIdx).replace(/\r$/, '').trim();
        buffer = buffer.slice(nlIdx + 1);
        if (!line || !line.startsWith('data:')) continue;
        const dataStr = line.slice(5).trim();
        if (dataStr === '[DONE]') {
          finished = true;
          break;
        }
        let chunk;
        try {
          chunk = JSON.parse(dataStr);
        } catch {
          continue;
        }
        const delta = chunk?.choices?.[0]?.delta?.content;
        if (typeof delta === 'string' && delta.length > 0) {
          accumulated += delta;
          sendSse(res, 'delta', { text: delta });
        }
      }
    }

    if (!clientClosed && !res.writableEnded) {
      sendSse(res, 'done', {
        provider: 'openai',
        response: accumulated,
        durationSeconds: Number(((Date.now() - startMs) / 1000).toFixed(2)),
      });
      res.end();
    }
  } catch (err) {
    if (!clientClosed && !res.writableEnded && err?.name !== 'AbortError') {
      sendSse(res, 'error', { message: `请求 OpenAI 兼容接口失败: ${err.message}` });
      res.end();
    }
  }
}

/**
 * 处理 /api/chat SSE 流式请求，支持本地 agy CLI 与 OpenAI 兼容接口。
 */
async function handleChat(req, res) {
  let payload;
  try {
    payload = await readJsonBody(req);
  } catch (err) {
    sendJson(res, 400, { error: err.message });
    return;
  }

  const selectedText = typeof payload.selectedText === 'string' ? payload.selectedText : '';
  const instruction = typeof payload.instruction === 'string' ? payload.instruction : '';
  const fullContext = typeof payload.fullContext === 'string' ? payload.fullContext : '';
  const rawEffort = typeof payload.effort === 'string' ? payload.effort : 'low';
  const safeEffort = ALLOWED_EFFORTS.has(rawEffort) ? rawEffort : 'low';
  const provider = payload.provider === 'openai' ? 'openai' : 'agy';

  if (!instruction.trim()) {
    sendJson(res, 400, { error: '请输入修改意见或指令' });
    return;
  }

  let desktopContext = '';
  const attachDesktop = payload.attachDesktopContext !== false;
  if (
    attachDesktop &&
    typeof payload.desktopConversationId === 'string' &&
    payload.desktopConversationId.trim()
  ) {
    const desktopId = payload.desktopConversationId.trim();
    try {
      desktopContext = extractDesktopContext(desktopId);
    } catch (err) {
      sendJson(res, 400, { error: err.message });
      return;
    }
  }

  if (provider === 'openai') {
    await handleOpenAiChat(req, res, payload, desktopContext);
    return;
  }

  let safeConversationId = '';
  if (typeof payload.conversationId === 'string' && payload.conversationId.trim()) {
    const trimmedId = payload.conversationId.trim();
    if (!ID_REGEX.test(trimmedId)) {
      sendJson(res, 400, { error: '会话 ID 格式无效' });
      return;
    }
    safeConversationId = trimmedId;
  }

  let safeRefDir = '';
  if (typeof payload.referenceDir === 'string' && payload.referenceDir.trim()) {
    const candidate = path.resolve(payload.referenceDir.trim());
    try {
      if (!fs.existsSync(candidate) || !fs.statSync(candidate).isDirectory()) {
        sendJson(res, 400, { error: '指定的本地参考资料目录不存在或不是文件夹' });
        return;
      }
      safeRefDir = candidate;
    } catch {
      sendJson(res, 400, { error: '无法访问指定的本地参考资料目录' });
      return;
    }
  }

  if (!fs.existsSync(SANDBOX_CWD)) {
    fs.mkdirSync(SANDBOX_CWD, { recursive: true });
  }

  const prompt = buildPrompt({
    selectedText,
    instruction,
    fullContext,
    desktopContext,
    isFollowUp: Boolean(safeConversationId),
  });

  const args = [
    '--output-format', 'stream-json',
    '--disable-slash-commands',
    '--effort', safeEffort,
  ];
  if (safeConversationId) {
    args.push('--conversation', safeConversationId);
  }
  if (safeRefDir) {
    args.push('--add-dir', safeRefDir);
  }
  args.push(`--print=${prompt}`);

  res.writeHead(200, {
    'Content-Type': 'text/event-stream; charset=utf-8',
    'Cache-Control': 'no-store, no-transform',
    'Connection': 'keep-alive',
  });

  const child = spawn('agy', args, {
    cwd: SANDBOX_CWD,
    stdio: ['ignore', 'pipe', 'pipe'],
  });

  let stdoutBuffer = '';
  let doneSent = false;
  let clientClosed = false;
  let stderrSnippet = '';

  res.on('close', () => {
    if (!res.writableEnded) {
      clientClosed = true;
      if (!child.killed) {
        child.kill('SIGTERM');
      }
    }
  });

  child.stderr.on('data', (chunk) => {
    if (stderrSnippet.length < 240) {
      stderrSnippet += chunk.toString('utf8').slice(0, 240 - stderrSnippet.length);
    }
  });

  const processLine = (line) => {
    const trimmed = line.trim();
    if (!trimmed) return;
    let obj;
    try {
      obj = JSON.parse(trimmed);
    } catch {
      return;
    }

    if (obj.event === 'init' && obj.conversation_id) {
      sendSse(res, 'init', { conversationId: obj.conversation_id });
      return;
    }

    if (
      obj.event === 'step_update' &&
      obj.step_update?.step_type === 'agent_response' &&
      typeof obj.step_update.text_delta === 'string' &&
      obj.step_update.text_delta.length > 0
    ) {
      sendSse(res, 'delta', { text: obj.step_update.text_delta });
      return;
    }

    if (obj.event === 'result') {
      doneSent = true;
      sendSse(res, 'done', {
        conversationId: obj.result?.conversation_id || obj.conversation_id || safeConversationId,
        response: obj.result?.response || '',
        durationSeconds: obj.result?.duration_seconds ?? null,
      });
    }
  };

  child.stdout.on('data', (chunk) => {
    stdoutBuffer += chunk.toString('utf8');
    let idx;
    while ((idx = stdoutBuffer.indexOf('\n')) !== -1) {
      const line = stdoutBuffer.slice(0, idx);
      stdoutBuffer = stdoutBuffer.slice(idx + 1);
      processLine(line);
    }
  });

  child.on('error', (err) => {
    if (!clientClosed && !res.writableEnded) {
      sendSse(res, 'error', { message: `启动 agy 失败: ${err.message}` });
      res.end();
    }
  });

  child.on('close', (code) => {
    if (stdoutBuffer.trim()) {
      processLine(stdoutBuffer);
      stdoutBuffer = '';
    }
    if (clientClosed || res.writableEnded) {
      return;
    }
    if (!doneSent) {
      if (code !== 0) {
        const reason = stderrSnippet.trim()
          ? `agy 执行异常退出 (code ${code}): ${stderrSnippet.trim()}`
          : `agy 执行异常退出 (code ${code})`;
        sendSse(res, 'error', { message: reason });
      } else {
        sendSse(res, 'done', {
          conversationId: safeConversationId,
          response: '',
          durationSeconds: null,
        });
      }
    }
    res.end();
  });
}

function startServer() {
  const { certSource, key, cert } = loadCertificates();
  const server = https.createServer({ key, cert }, (req, res) => {
    const reqUrl = new URL(req.url || '/', `https://${HOST}:${PORT}`);

    if (req.method === 'GET' && reqUrl.pathname === '/api/health') {
      sendJson(res, 200, { ok: true, certSource, port: PORT, hasAgy: hasAgyCli() });
      return;
    }

    if (req.method === 'GET' && reqUrl.pathname === '/api/conversations/word') {
      listWordConversations()
        .then((items) => sendJson(res, 200, { items }))
        .catch((err) => sendJson(res, 500, { error: `获取历史对话失败: ${err.message}` }));
      return;
    }

    if (req.method === 'POST' && reqUrl.pathname === '/api/conversations/word/rename') {
      readJsonBody(req)
        .then((body) => {
          const cid = typeof body.conversationId === 'string' ? body.conversationId.trim() : '';
          if (!ID_REGEX.test(cid)) {
            sendJson(res, 400, { error: '会话 ID 格式无效' });
            return;
          }
          const rawLabel = typeof body.label === 'string' ? body.label.trim().slice(0, 60) : '';
          const labels = loadLabels();
          if (rawLabel) {
            labels[cid] = rawLabel;
          } else {
            delete labels[cid];
          }
          saveLabels(labels);
          sendJson(res, 200, { ok: true });
        })
        .catch((err) => sendJson(res, 400, { error: err.message }));
      return;
    }

    if (req.method === 'GET' && reqUrl.pathname === '/api/conversations/desktop') {
      listDesktopConversations()
        .then((items) => sendJson(res, 200, { items }))
        .catch((err) => sendJson(res, 500, { error: `获取桌面端对话失败: ${err.message}` }));
      return;
    }

    if (req.method === 'POST' && reqUrl.pathname === '/api/chat') {
      handleChat(req, res).catch(() => {
        if (!res.headersSent) {
          res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
          res.end(JSON.stringify({ error: '内部服务错误' }));
        } else if (!res.writableEnded) {
          sendSse(res, 'error', { message: '内部服务错误' });
          res.end();
        }
      });
      return;
    }

    if (req.method === 'GET' || req.method === 'HEAD') {
      handleStatic(req, res, reqUrl.pathname);
      return;
    }

    res.writeHead(405, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end('Method Not Allowed');
  });

  server.listen(PORT, HOST, () => {
    console.log(`[Word-Antigravity] 服务已启动: https://${HOST}:${PORT} (证书来源: ${certSource})`);
    console.log('[Word-Antigravity] 隐私模式: 仅监听 127.0.0.1，不打印或落盘任何手稿内容。');
  });
}

startServer();
