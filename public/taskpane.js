(() => {
  const statusDot = document.getElementById('statusDot');
  const statusText = document.getElementById('statusText');
  const providerSelect = document.getElementById('providerSelect');
  const effortSelect = document.getElementById('effortSelect');
  const newChatBtn = document.getElementById('newChatBtn');
  const browserNotice = document.getElementById('browserNotice');

  const openaiConfigCard = document.getElementById('openaiConfigCard');
  const presetBtns = Array.from(document.querySelectorAll('.preset-btn'));
  const openaiBaseUrlInput = document.getElementById('openaiBaseUrlInput');
  const openaiApiKeyInput = document.getElementById('openaiApiKeyInput');
  const openaiModelInput = document.getElementById('openaiModelInput');

  const contextCard = document.getElementById('contextCard');
  const wordConvRow = document.getElementById('wordConvRow');
  const wordConvSelect = document.getElementById('wordConvSelect');
  const renameConvBtn = document.getElementById('renameConvBtn');
  const refreshConvsBtn = document.getElementById('refreshConvsBtn');
  const desktopConvRow = document.getElementById('desktopConvRow');
  const desktopConvSelect = document.getElementById('desktopConvSelect');
  const desktopSyncRow = document.getElementById('desktopSyncRow');
  const desktopSyncStatus = document.getElementById('desktopSyncStatus');
  const resyncDesktopBtn = document.getElementById('resyncDesktopBtn');
  const advancedPanel = document.getElementById('advancedPanel');

  const selectionTextEl = document.getElementById('selectionText');
  const selectionCountEl = document.getElementById('selectionCount');
  const readSelectionBtn = document.getElementById('readSelectionBtn');
  const includeContextCheckbox = document.getElementById('includeContextCheckbox');
  const refDirInput = document.getElementById('refDirInput');

  const chipBtns = Array.from(document.querySelectorAll('.chip-btn'));
  const instructionInput = document.getElementById('instructionInput');
  const sendBtn = document.getElementById('sendBtn');
  const sessionBadge = document.getElementById('sessionBadge');

  const resultSection = document.getElementById('resultSection');
  const revisedCard = document.getElementById('revisedCard');
  const revisedBody = document.getElementById('revisedBody');
  const explanationCard = document.getElementById('explanationCard');
  const explanationBody = document.getElementById('explanationBody');
  const fallbackActions = document.getElementById('fallbackActions');
  const streamingCard = document.getElementById('streamingCard');
  const streamingBody = document.getElementById('streamingBody');

  const trackReplaceBtn = document.getElementById('trackReplaceBtn');
  const commentBtn = document.getElementById('commentBtn');
  const directReplaceBtn = document.getElementById('directReplaceBtn');
  const copyRevisedBtn = document.getElementById('copyRevisedBtn');
  const commentOnlyBtn = document.getElementById('commentOnlyBtn');
  const copyExplanationBtn = document.getElementById('copyExplanationBtn');
  const toastEl = document.getElementById('toast');

  const LS_PROVIDER_KEY = 'word_agy_provider';
  const LS_OPENAI_CFG_KEY = 'word_agy_openai_config';
  const OPENAI_PRESETS = {
    openai: { baseUrl: 'https://api.openai.com/v1', model: 'gpt-4o-mini' },
    deepseek: { baseUrl: 'https://api.deepseek.com/v1', model: 'deepseek-chat' },
    openrouter: { baseUrl: 'https://openrouter.ai/api/v1', model: 'openai/gpt-4o-mini' },
    ollama: { baseUrl: 'http://localhost:11434/v1', model: 'qwen2.5:14b' },
  };

  let isWordHost = false;
  let hasAgyOnHost = true;
  let currentProvider = localStorage.getItem(LS_PROVIDER_KEY) === 'openai' ? 'openai' : 'agy';
  let conversationId = '';
  let selectedDesktopConvId = '';
  let injectedDesktopConvId = '';
  let wordConversations = [];
  let desktopConversationsCount = 0;
  let openaiHistory = [];
  let currentAbortController = null;
  let lastRevisedText = '';
  let lastExplanationText = '';
  let toastTimer = null;

  function loadOpenAiConfig() {
    try {
      const raw = localStorage.getItem(LS_OPENAI_CFG_KEY);
      const parsed = raw ? JSON.parse(raw) : {};
      openaiBaseUrlInput.value = parsed.baseUrl || OPENAI_PRESETS.openai.baseUrl;
      openaiApiKeyInput.value = parsed.apiKey || '';
      openaiModelInput.value = parsed.model || OPENAI_PRESETS.openai.model;
    } catch {
      openaiBaseUrlInput.value = OPENAI_PRESETS.openai.baseUrl;
      openaiApiKeyInput.value = '';
      openaiModelInput.value = OPENAI_PRESETS.openai.model;
    }
  }

  function saveOpenAiConfig() {
    try {
      localStorage.setItem(
        LS_OPENAI_CFG_KEY,
        JSON.stringify({
          baseUrl: openaiBaseUrlInput.value.trim(),
          apiKey: openaiApiKeyInput.value.trim(),
          model: openaiModelInput.value.trim(),
        })
      );
    } catch {
      // 忽略浏览器存储异常
    }
  }

  function applyProviderUi() {
    const isOpenAi = currentProvider === 'openai';
    providerSelect.value = currentProvider;
    openaiConfigCard.classList.toggle('hidden', !isOpenAi);
    effortSelect.classList.toggle('hidden', isOpenAi);
    wordConvRow.classList.toggle('hidden', isOpenAi);
    advancedPanel.classList.toggle('hidden', isOpenAi);

    const showDesktopRow = desktopConversationsCount > 0;
    desktopConvRow.classList.toggle('hidden', !showDesktopRow);
    const showContextCard = !isOpenAi || showDesktopRow;
    contextCard.classList.toggle('hidden', !showContextCard);

    updateDesktopSyncUi();
    updateSessionBadge();
  }

  function showToast(message, isError = false) {
    toastEl.textContent = message;
    toastEl.classList.remove('hidden', 'error');
    if (isError) toastEl.classList.add('error');
    if (toastTimer) clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      toastEl.classList.add('hidden');
    }, 3200);
  }

  function updateSelectionCount() {
    const len = selectionTextEl.value.trim().length;
    selectionCountEl.textContent = `${len} 字`;
  }

  function updateSessionBadge() {
    if (currentProvider === 'openai') {
      const turns = Math.floor(openaiHistory.length / 2);
      sessionBadge.textContent = turns > 0
        ? `OpenAI 模式 · 已续接 ${turns} 轮`
        : 'OpenAI 模式 · 新会话';
      return;
    }
    if (!conversationId) {
      sessionBadge.textContent = '新会话';
      return;
    }
    const found = wordConversations.find((c) => c.id === conversationId);
    sessionBadge.textContent = found
      ? `当前: ${found.title}`
      : `对话已连接 (${conversationId.slice(0, 8)})`;
  }

  function updateDesktopSyncUi() {
    if (!selectedDesktopConvId || desktopConversationsCount === 0) {
      desktopSyncRow.classList.add('hidden');
      return;
    }
    desktopSyncRow.classList.remove('hidden');
    if (injectedDesktopConvId === selectedDesktopConvId) {
      desktopSyncStatus.textContent = '✓ 已注入桌面端对话背景';
    } else {
      desktopSyncStatus.textContent = '已关联桌面端背景，下次发送自动带入';
    }
  }

  async function loadConversations() {
    try {
      const [wordResp, desktopResp] = await Promise.all([
        fetch('/api/conversations/word', { cache: 'no-store' }),
        fetch('/api/conversations/desktop', { cache: 'no-store' }),
      ]);

      if (wordResp.ok) {
        const wordData = await wordResp.json();
        wordConversations = Array.isArray(wordData.items) ? wordData.items : [];
        wordConvSelect.innerHTML = '';
        const newOpt = document.createElement('option');
        newOpt.value = '';
        newOpt.textContent = '+ 新建共创对话';
        wordConvSelect.appendChild(newOpt);

        let matched = false;
        for (const item of wordConversations) {
          const opt = document.createElement('option');
          opt.value = item.id;
          opt.textContent = item.title;
          if (item.id === conversationId) matched = true;
          wordConvSelect.appendChild(opt);
        }
        if (conversationId && !matched) {
          const curOpt = document.createElement('option');
          curOpt.value = conversationId;
          curOpt.textContent = `当前会话 (${conversationId.slice(0, 8)})`;
          wordConvSelect.appendChild(curOpt);
        }
        wordConvSelect.value = conversationId || '';
        updateSessionBadge();
      }

      if (desktopResp.ok) {
        const desktopData = await desktopResp.json();
        const items = Array.isArray(desktopData.items) ? desktopData.items : [];
        desktopConversationsCount = items.length;
        const prevVal = selectedDesktopConvId;
        desktopConvSelect.innerHTML = '';
        const noneOpt = document.createElement('option');
        noneOpt.value = '';
        noneOpt.textContent = '不引用（仅当前选区）';
        desktopConvSelect.appendChild(noneOpt);

        let matchedDesktop = false;
        for (const item of items) {
          const opt = document.createElement('option');
          opt.value = item.id;
          const artBadge = item.artifacts && item.artifacts.length > 0 ? ` [${item.artifacts.length}文档]` : '';
          opt.textContent = `${item.title}${artBadge} · ${item.modified.slice(5)}`;
          if (item.id === prevVal) matchedDesktop = true;
          desktopConvSelect.appendChild(opt);
        }
        desktopConvSelect.value = matchedDesktop ? prevVal : '';
        selectedDesktopConvId = desktopConvSelect.value;
        applyProviderUi();
      }
    } catch {
      // 忽略刷新异常，健康检查会提示服务状态
    }
  }

  async function checkHealth() {
    try {
      const resp = await fetch('/api/health', { cache: 'no-store' });
      if (!resp.ok) throw new Error('status');
      const data = await resp.json();
      if (data.ok) {
        hasAgyOnHost = data.hasAgy !== false;
        if (!hasAgyOnHost && !localStorage.getItem(LS_PROVIDER_KEY) && currentProvider !== 'openai') {
          currentProvider = 'openai';
          applyProviderUi();
        }
        statusDot.className = 'status-dot online';
        statusText.textContent = currentProvider === 'openai'
          ? 'OpenAI 模式就绪'
          : (hasAgyOnHost ? 'Antigravity 已连接' : '本地服务已连接');
        return;
      }
      throw new Error('not ok');
    } catch {
      statusDot.className = 'status-dot offline';
      statusText.textContent = '本地服务未启动';
    }
  }

  /**
   * 从 Word 读取当前选区文本。
   */
  async function readSelectionFromWord(silent = false) {
    if (!isWordHost || typeof Word === 'undefined') {
      if (!silent) showToast('当前不在 Word 环境中，请直接输入文本测试', true);
      return selectionTextEl.value;
    }

    try {
      let text = '';
      await Word.run(async (context) => {
        const range = context.document.getSelection();
        range.load('text');
        await context.sync();
        text = (range.text || '').replace(/\r/g, '\n');
      });
      selectionTextEl.value = text;
      updateSelectionCount();
      if (!silent) {
        showToast(text.trim() ? '已读取当前 Word 选区' : '当前未选中文本');
      }
      return text;
    } catch (err) {
      if (!silent) showToast(`读取选区失败: ${err.message}`, true);
      return selectionTextEl.value;
    }
  }

  /**
   * 按需读取文档全文上下文（仅用户勾选“附带全文上下文”时触发）。
   */
  async function readFullContextFromWord() {
    if (!isWordHost || typeof Word === 'undefined') return '';
    try {
      let bodyText = '';
      await Word.run(async (context) => {
        const body = context.document.body;
        body.load('text');
        await context.sync();
        bodyText = (body.text || '').replace(/\r/g, '\n');
      });
      // 防止超长书稿一次性撑爆上下文，保留前 12000 字符作为参考
      return bodyText.slice(0, 12000);
    } catch {
      return '';
    }
  }

  /**
   * 提取流式或最终文本中的 <revised> 与 <explanation> 标签。
   */
  function parseStructuredOutput(rawText) {
    const revisedMatch = rawText.match(/<revised>([\s\S]*?)<\/revised>/i);
    const explanationMatch = rawText.match(/<explanation>([\s\S]*?)<\/explanation>/i);

    const revised = revisedMatch ? revisedMatch[1].trim() : '';
    let explanation = explanationMatch ? explanationMatch[1].trim() : '';

    // 如果模型未按标签输出，在最终结束时把全文当作说明展示
    const hasTags = Boolean(revisedMatch || explanationMatch);
    return { revised, explanation, hasTags };
  }

  function renderOutput(rawText, isFinal) {
    resultSection.classList.remove('hidden');
    const { revised, explanation, hasTags } = parseStructuredOutput(rawText);

    if (hasTags) {
      streamingCard.classList.add('hidden');
      if (revised) {
        lastRevisedText = revised;
        revisedBody.textContent = revised;
        revisedCard.classList.remove('hidden');
      } else {
        lastRevisedText = '';
        revisedCard.classList.add('hidden');
      }

      if (explanation) {
        lastExplanationText = explanation;
        explanationBody.textContent = explanation;
        explanationCard.classList.remove('hidden');
        fallbackActions.classList.toggle('hidden', Boolean(revised));
      } else {
        lastExplanationText = '';
        explanationCard.classList.add('hidden');
      }
      return;
    }

    if (!isFinal) {
      revisedCard.classList.add('hidden');
      explanationCard.classList.add('hidden');
      streamingCard.classList.remove('hidden');
      streamingBody.textContent = rawText;
      return;
    }

    // 最终结束但没有标签：当作纯建议/解释展示
    streamingCard.classList.add('hidden');
    revisedCard.classList.add('hidden');
    lastRevisedText = '';
    lastExplanationText = rawText.trim();
    if (lastExplanationText) {
      explanationBody.textContent = lastExplanationText;
      explanationCard.classList.remove('hidden');
      fallbackActions.classList.remove('hidden');
    }
  }

  function setBusy(busy) {
    chipBtns.forEach((btn) => {
      btn.disabled = busy;
    });
    if (busy) {
      sendBtn.textContent = '停止';
      sendBtn.classList.add('is-stop');
    } else {
      sendBtn.textContent = '发送';
      sendBtn.classList.remove('is-stop');
    }
  }

  /**
   * 发起 SSE 对话请求。
   */
  async function sendChat(overrideInstruction = '') {
    if (currentAbortController) {
      currentAbortController.abort();
      currentAbortController = null;
      setBusy(false);
      showToast('已停止生成');
      return;
    }

    const instruction = (overrideInstruction || instructionInput.value).trim();
    if (!instruction) {
      showToast('请先输入修改要求或点击快捷指令', true);
      return;
    }

    // 在 Word 环境下若选区为空，先静默尝试同步一次当前选区
    if (isWordHost && !selectionTextEl.value.trim()) {
      await readSelectionFromWord(true);
    }

    const selectedText = selectionTextEl.value;
    let fullContext = '';
    if (includeContextCheckbox.checked) {
      fullContext = await readFullContextFromWord();
    }

    const shouldAttachDesktop = Boolean(
      selectedDesktopConvId && selectedDesktopConvId !== injectedDesktopConvId
    );

    const openaiConfig = {
      baseUrl: openaiBaseUrlInput.value.trim(),
      apiKey: openaiApiKeyInput.value.trim(),
      model: openaiModelInput.value.trim(),
    };

    if (currentProvider === 'openai') {
      saveOpenAiConfig();
    }

    const bodyPayload = {
      provider: currentProvider,
      selectedText,
      instruction,
      fullContext,
      conversationId: currentProvider === 'agy' ? conversationId : '',
      desktopConversationId: shouldAttachDesktop ? selectedDesktopConvId : '',
      attachDesktopContext: shouldAttachDesktop,
      effort: effortSelect.value,
      referenceDir: currentProvider === 'agy' ? refDirInput.value.trim() : '',
      openaiConfig: currentProvider === 'openai' ? openaiConfig : undefined,
      history: currentProvider === 'openai' ? openaiHistory.slice(-12) : undefined,
    };

    currentAbortController = new AbortController();
    setBusy(true);
    lastRevisedText = '';
    lastExplanationText = '';
    renderOutput(
      currentProvider === 'openai' ? '正在调用 OpenAI 兼容模型…' : '正在调用 Antigravity…',
      false
    );

    let accumulated = '';
    try {
      const resp = await fetch('/api/chat', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(bodyPayload),
        signal: currentAbortController.signal,
      });

      if (!resp.ok || !resp.body) {
        let msg = `请求失败 (${resp.status})`;
        try {
          const errJson = await resp.json();
          if (errJson.error) msg = errJson.error;
        } catch {
          // ignore
        }
        throw new Error(msg);
      }

      const reader = resp.body.getReader();
      const decoder = new TextDecoder('utf-8');
      let buffer = '';
      let currentEvent = 'message';

      while (true) {
        const { done, value } = await reader.read();
        if (done) break;
        buffer += decoder.decode(value, { stream: true });

        let newlineIdx;
        while ((newlineIdx = buffer.indexOf('\n')) !== -1) {
          const line = buffer.slice(0, newlineIdx).replace(/\r$/, '');
          buffer = buffer.slice(newlineIdx + 1);

          if (line.startsWith('event:')) {
            currentEvent = line.slice(6).trim();
          } else if (line.startsWith('data:')) {
            const rawData = line.slice(5).trim();
            if (!rawData) continue;
            let parsed;
            try {
              parsed = JSON.parse(rawData);
            } catch {
              continue;
            }

            if (currentEvent === 'init' && parsed.conversationId) {
              const wasNew = !conversationId;
              conversationId = parsed.conversationId;
              updateSessionBadge();
              if (wasNew) {
                loadConversations();
              }
            } else if (currentEvent === 'delta' && typeof parsed.text === 'string') {
              accumulated += parsed.text;
              renderOutput(accumulated, false);
            } else if (currentEvent === 'done') {
              if (currentProvider === 'agy' && parsed.conversationId) {
                const wasNew = !conversationId;
                conversationId = parsed.conversationId;
                updateSessionBadge();
                if (wasNew) {
                  loadConversations();
                }
              }
              if (shouldAttachDesktop) {
                injectedDesktopConvId = selectedDesktopConvId;
                updateDesktopSyncUi();
              }
              const finalText = parsed.response ? parsed.response : accumulated;
              if (currentProvider === 'openai' && finalText) {
                const userTurn = selectedText.trim()
                  ? `选区文本:\n${selectedText.trim()}\n\n指令:\n${instruction}`
                  : instruction;
                openaiHistory.push({ role: 'user', content: userTurn });
                openaiHistory.push({ role: 'assistant', content: finalText });
                if (openaiHistory.length > 12) {
                  openaiHistory = openaiHistory.slice(-12);
                }
                updateSessionBadge();
              }
              renderOutput(finalText, true);
            } else if (currentEvent === 'error') {
              throw new Error(parsed.message || '生成过程中发生错误');
            }
          } else if (line === '') {
            currentEvent = 'message';
          }
        }
      }

      if (!lastRevisedText && !lastExplanationText && accumulated) {
        renderOutput(accumulated, true);
      }
    } catch (err) {
      if (err.name !== 'AbortError') {
        streamingCard.classList.add('hidden');
        showToast(err.message || '请求失败', true);
      }
    } finally {
      currentAbortController = null;
      setBusy(false);
    }
  }

  /**
   * 写回 Word：修订模式替换 / 直接替换。
   */
  async function replaceInWord(useTrackChanges) {
    if (!lastRevisedText) return;
    if (!isWordHost || typeof Word === 'undefined') {
      showToast('浏览器预览模式无法写回 Word，请先点击“复制”', true);
      return;
    }

    try {
      let trackFallback = false;
      await Word.run(async (context) => {
        const doc = context.document;
        const selection = doc.getSelection();
        let prevMode = null;

        if (useTrackChanges) {
          try {
            doc.load('changeTrackingMode');
            await context.sync();
            prevMode = doc.changeTrackingMode;
            if (prevMode !== Word.ChangeTrackingMode.trackAll) {
              doc.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
            }
          } catch {
            trackFallback = true;
          }
        }

        selection.insertText(lastRevisedText, Word.InsertLocation.replace);
        await context.sync();

        if (useTrackChanges && !trackFallback && prevMode && prevMode !== Word.ChangeTrackingMode.trackAll) {
          try {
            doc.changeTrackingMode = prevMode;
            await context.sync();
          } catch {
            // 忽略恢复模式失败
          }
        }
      });

      if (useTrackChanges && trackFallback) {
        showToast('当前版本不支持自动切修订模式，已完成直接替换（可 Cmd+Z 撤销）');
      } else {
        showToast(useTrackChanges ? '已按修订模式写回 Word' : '已直接替换选区');
      }
    } catch (err) {
      showToast(`写回失败: ${err.message}`, true);
    }
  }

  /**
   * 写回 Word：插入批注。
   */
  async function insertCommentInWord() {
    const parts = [];
    if (lastRevisedText) parts.push(`【建议改为】\n${lastRevisedText}`);
    if (lastExplanationText) parts.push(`【说明】\n${lastExplanationText}`);
    const commentBody = parts.join('\n\n').trim();
    if (!commentBody) return;

    if (!isWordHost || typeof Word === 'undefined') {
      showToast('浏览器预览模式无法插入批注，请先点击“复制”', true);
      return;
    }

    try {
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.insertComment(commentBody);
        await context.sync();
      });
      showToast('已插入 Word 批注');
    } catch (err) {
      showToast(`插入批注失败（当前 Word 版本可能不支持 API 批注）: ${err.message}`, true);
    }
  }

  async function copyText(text) {
    if (!text) return;
    try {
      await navigator.clipboard.writeText(text);
      showToast('已复制到剪贴板');
    } catch {
      showToast('复制失败，请手动选中复制', true);
    }
  }

  // 事件绑定
  selectionTextEl.addEventListener('input', updateSelectionCount);
  readSelectionBtn.addEventListener('click', () => readSelectionFromWord(false));

  providerSelect.addEventListener('change', () => {
    currentProvider = providerSelect.value === 'openai' ? 'openai' : 'agy';
    try {
      localStorage.setItem(LS_PROVIDER_KEY, currentProvider);
    } catch {
      // ignore
    }
    openaiHistory = [];
    injectedDesktopConvId = '';
    applyProviderUi();
    checkHealth();
    showToast(currentProvider === 'openai' ? '已切换到 OpenAI 兼容模式' : '已切换到 Antigravity 模式');
  });

  presetBtns.forEach((btn) => {
    btn.addEventListener('click', () => {
      const key = btn.getAttribute('data-preset');
      const preset = OPENAI_PRESETS[key];
      if (!preset) return;
      openaiBaseUrlInput.value = preset.baseUrl;
      openaiModelInput.value = preset.model;
      saveOpenAiConfig();
      showToast(`已填入 ${btn.textContent} 默认配置`);
    });
  });

  [openaiBaseUrlInput, openaiApiKeyInput, openaiModelInput].forEach((el) => {
    el.addEventListener('change', saveOpenAiConfig);
  });

  newChatBtn.addEventListener('click', () => {
    conversationId = '';
    openaiHistory = [];
    injectedDesktopConvId = '';
    wordConvSelect.value = '';
    updateSessionBadge();
    updateDesktopSyncUi();
    resultSection.classList.add('hidden');
    lastRevisedText = '';
    lastExplanationText = '';
    showToast('已开启新对话');
  });

  wordConvSelect.addEventListener('change', () => {
    conversationId = wordConvSelect.value;
    injectedDesktopConvId = '';
    updateSessionBadge();
    updateDesktopSyncUi();
    showToast(conversationId ? '已切换到历史共创对话' : '已切换为新建共创对话');
  });

  desktopConvSelect.addEventListener('change', () => {
    selectedDesktopConvId = desktopConvSelect.value;
    updateDesktopSyncUi();
    if (selectedDesktopConvId) {
      showToast('已关联桌面端工作区对话背景');
    }
  });

  resyncDesktopBtn.addEventListener('click', () => {
    injectedDesktopConvId = '';
    updateDesktopSyncUi();
    showToast('将在下次发送时重新带入桌面端背景');
  });

  refreshConvsBtn.addEventListener('click', async () => {
    await loadConversations();
    showToast('已刷新对话列表');
  });

  renameConvBtn.addEventListener('click', async () => {
    if (!conversationId) {
      showToast('请先选择或发起一个共创对话后再命名', true);
      return;
    }
    const found = wordConversations.find((c) => c.id === conversationId);
    const defaultName = found ? found.title : '';
    const nextName = window.prompt('请输入当前共创对话名称（留空恢复默认）：', defaultName);
    if (nextName === null) return;
    try {
      const resp = await fetch('/api/conversations/word/rename', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ conversationId, label: nextName }),
      });
      if (!resp.ok) throw new Error('命名失败');
      await loadConversations();
      showToast('对话名称已更新');
    } catch (err) {
      showToast(err.message || '命名失败', true);
    }
  });

  chipBtns.forEach((btn) => {
    btn.addEventListener('click', () => {
      const prompt = btn.getAttribute('data-prompt') || '';
      instructionInput.value = prompt;
      sendChat(prompt);
    });
  });

  instructionInput.addEventListener('keydown', (e) => {
    if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {
      e.preventDefault();
      sendChat();
    }
  });

  sendBtn.addEventListener('click', () => sendChat());
  trackReplaceBtn.addEventListener('click', () => replaceInWord(true));
  directReplaceBtn.addEventListener('click', () => replaceInWord(false));
  commentBtn.addEventListener('click', insertCommentInWord);
  commentOnlyBtn.addEventListener('click', insertCommentInWord);
  copyRevisedBtn.addEventListener('click', () => copyText(lastRevisedText));
  copyExplanationBtn.addEventListener('click', () => copyText(lastExplanationText));

  // 初始化配置、Office.js 与健康检查
  loadOpenAiConfig();
  applyProviderUi();
  checkHealth();
  loadConversations();
  setInterval(checkHealth, 15000);

  function initFallbackPreview() {
    isWordHost = false;
    browserNotice.classList.remove('hidden');
  }

  if (typeof Office !== 'undefined' && Office.onReady) {
    Office.onReady((info) => {
      if (info && info.host === Office.HostType.Word) {
        isWordHost = true;
        browserNotice.classList.add('hidden');
        readSelectionFromWord(true);
        try {
          let debounceTimer = null;
          Office.context.document.addHandlerAsync(
            Office.EventType.DocumentSelectionChanged,
            () => {
              if (debounceTimer) clearTimeout(debounceTimer);
              debounceTimer = setTimeout(() => {
                readSelectionFromWord(true);
              }, 250);
            }
          );
        } catch {
          // 忽略事件注册异常，用户仍可点击“读取选区”
        }
      } else {
        initFallbackPreview();
      }
    });
  } else {
    initFallbackPreview();
  }
})();
