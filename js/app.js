// 主流程：上传 → 压缩图片 → 调视觉大模型 → 解析 JSON → 预览 → 生成 Excel
// 通道优先级：① 商汤日日新 6.8-Flash-Lite（经自有 CF 代理，实测最快最好） ② Agnes 3.0-Flash（国内需系统代理）
//            ③ 硅基流动 GLM-5.3-Flash（直连·便宜）—— 三者互为降级备份。
// 智谱 GLM-4.6v 已于 2026-12-14 移除（额度不够/不可用）。
(function () {
  const $ = id => document.getElementById(id);
  const status = $("status");
  const logEl = $("log");
  let lastWorkbook = null;
  let stopCtl = null;  // 「停止」按钮的 AbortController

  // 脚本版本（每次改版本号即可一眼确认"浏览器跑的是不是最新代码"）
  const APP_VER = "2026-12-14 20:10";

  // 模型预设（声明顺序 = 下拉顺序 = 降级顺序；baseUrl 已含完整 /chat/completions 端点）
  // think 字段 = 各厂商「关闭思考」的官方写法（三者互不相同，已按官方文档对齐）：
  //   商汤   → reasoning_effort:"none"（官方唯一关闭方式，默认 medium）
  //   Agnes  → chat_template_kwargs.enable_thinking:false（官方 OpenAI 兼容格式）
  //   硅基流动 → 顶层 enable_thinking:false（官方推荐；实测该模型不遵守，仍会输出 reasoning_content）
  const MODEL_PRESETS = {
    sensenova: {
      name: "商汤日日新 6.8-Flash-Lite（首选·经 CF 代理）",
      baseUrl: "https://token.sensenova.cn/v1/chat/completions",
      model: "sensenova-6.8-flash-lite", key: "sensenova",
      proxy: "https://proxy.hellohopo.dpdns.org/",
      think: { reasoning_effort: "none" }
    },

    agnes: {
      name: "Agnes 3.0-Flash（免费·需系统代理）",
      baseUrl: "https://apihub.agnes-ai.com/v1/chat/completions",
      model: "agnes-3.0-flash", key: "agnes",
      think: { chat_template_kwargs: { enable_thinking: false } }
    },

    glm53: {
      name: "硅基流动 GLM-5.3-Flash（便宜·直连）",
      baseUrl: "https://api.siliconflow.cn/v1/chat/completions",
      model: "zai-org/GLM-5.3-Flash", key: "siliconflow",
      think: { enable_thinking: false }
    },
  };

  function log(msg) { logEl.textContent += msg + "\n"; logEl.scrollTop = logEl.scrollHeight; }
  function setStatus(msg) { status.textContent = msg; }

  // 预设下拉变更即保存
  $("preset").addEventListener("change", () => localStorage.setItem("do_preset", $("preset").value));

  // 恢复预设（默认商汤日日新 6.8-Flash-Lite）
  const savedPreset = localStorage.getItem("do_preset");
  $("preset").value = (savedPreset && MODEL_PRESETS[savedPreset]) ? savedPreset : "sensenova";

  // 恢复 API Key（持久化）：sensenova / agnes / siliconflow
  ["sensenova", "agnes", "siliconflow"].forEach(k => {
    const el = $(k + "ApiKey");
    if (!el) return;                       // 旧版 HTML 里没有该框 → 跳过，不报错
    const stat = $(k + "ApiKeyStat");
    const saved = localStorage.getItem("do_" + k + "Key") || "";
    el.value = saved;
    if (stat && saved.trim()) { stat.textContent = "已从本机读取"; stat.classList.add("on"); }
    const save = () => {
      localStorage.setItem("do_" + k + "Key", el.value);
      if (!stat) return;
      const has = !!el.value.trim();
      stat.textContent = has ? "✅ 已保存到本机" : "";
      stat.classList.toggle("on", has);
    };
    el.addEventListener("input", save);
    el.addEventListener("change", save);   // 粘贴后直接失焦也保证落库
  });

  // 页脚显示脚本版本（用于判断浏览器是否还在跑旧缓存）
  if ($("ver")) $("ver").textContent = "脚本版本 " + APP_VER;

  // ——— 图片压缩 ———
  function compressImage(file, maxDim = 2000, quality = 0.85) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => {
        const img = new Image();
        img.onload = () => {
          let { width, height } = img;
          const scale = Math.min(1, maxDim / Math.max(width, height));
          width = Math.round(width * scale); height = Math.round(height * scale);
          const canvas = document.createElement("canvas");
          canvas.width = width; canvas.height = height;
          canvas.getContext("2d").drawImage(img, 0, 0, width, height);
          resolve(canvas.toDataURL("image/jpeg", quality));
        };
        img.onerror = reject;
        img.src = reader.result;
      };
      reader.onerror = reject;
      reader.readAsDataURL(file);
    });
  }

  // 预览缩略图
  $("fileInput").addEventListener("change", async (e) => {
    const files = [...e.target.files];
    const prev = $("preview"); prev.innerHTML = "";
    for (const f of files) {
      const url = URL.createObjectURL(f);
      const im = document.createElement("img"); im.src = url; prev.appendChild(im);
    }
  });

  // 从模型回复中提取 JSON 数组
  function extractJSON(text) {
    let t = (text || "").trim();
    t = t.replace(/<think>[\s\S]*?<\/think>/gi, "");
    // 剥离可能不闭合的代码围栏（模型被截断时常见）
    t = t.replace(/^```(?:json)?\s*/i, "").replace(/```\s*$/i, "");
    const fence = t.match(/```(?:json)?\s*([\s\S]*?)```/i);
    if (fence) t = fence[1].trim();
    const s = t.indexOf("["), e = t.lastIndexOf("]");
    if (s !== -1 && e !== -1 && e > s) t = t.slice(s, e + 1);
    if (!t) throw new Error("模型未输出任何内容");
    // 截断容错：以 [ 开头但缺结尾 ] 时，尝试补 ] 修复
    if (t.startsWith("[") && !t.endsWith("]")) {
      t = t.replace(/,\s*$/, "").replace(/\s+$/, "") + "]";
    }
    try { return JSON.parse(t); }
    catch (err) {
      throw new Error("JSON 不完整/被截断（可能触及 max_tokens）：" + err.message);
    }
  }

  // 多级容错归一化：数组→直接用；对象→取数组字段/包成单元素；字符串→原文重截取 [..]/{..} 再解析；全部失败返回 null
  function normalizeRows(v, raw) {
    if (Array.isArray(v)) return v;
    if (v && typeof v === "object") {
      for (const k of Object.keys(v)) {
        if (Array.isArray(v[k])) return v[k];
      }
      return [v];
    }
    const text = (typeof raw === "string" && raw.trim()) ? raw : (typeof v === "string" ? v : "");
    if (text) {
      const arrM = text.match(/\[[\s\S]*\]/);
      if (arrM) {
        try { const a = JSON.parse(arrM[0]); if (Array.isArray(a)) return a; } catch (e) {}
      }
      const objM = text.match(/\{[\s\S]*\}/);
      if (objM) {
        try {
          const o = JSON.parse(objM[0]);
          if (o && typeof o === "object") {
            for (const k of Object.keys(o)) { if (Array.isArray(o[k])) return o[k]; }
            return [o];
          }
        } catch (e) {}
      }
    }
    return null;
  }

  // ——— CORS 代理（仅配置了 proxy 的预设使用）：代理?url=<目标> ———
  function proxiedUrl(base, proxy) {
    const p = (proxy || "").trim();
    if (!p) return base;
    const enc = encodeURIComponent(base);
    if (p.indexOf("url=") >= 0) return p + enc;
    return p + (p.indexOf("?") >= 0 ? "&" : "?") + "url=" + enc;
  }

  // ——— 单次调用（SSE 流式）：onToken(t, full) 增量回调 → 流式；否则非流式。90s（流式 120s）超时 ———
  async function callLLMOnce(cfg, messages, opts) {
    const stream = !!opts.onToken;
    const body = { model: cfg.model, messages, temperature: 0 };
    body.max_tokens = 8192;
    if (cfg.think) Object.assign(body, cfg.think);   // 各厂商「关闭思考」的官方写法（见文件顶部注释）
    body.stream = stream;
    // 空闲超时：流式 40s 内零数据（无任何思考/输出）即中断 → 触发降级；每收到一块数据即重置
    const ctl = new AbortController();
    const IDLE = stream ? 40000 : 90000;
    let to = null;
    const arm = () => { if (to) clearTimeout(to); to = setTimeout(() => ctl.abort(), IDLE); };
    arm();
    // 「停止」按钮联动：用户中止 → 同步 abort 本次请求
    if (opts.signal) {
      if (opts.signal.aborted) return { error: "stopped" };
      opts.signal.addEventListener("abort", () => ctl.abort(), { once: true });
    }
    const url = (cfg.proxy && !opts.direct) ? proxiedUrl(cfg.baseUrl, cfg.proxy) : cfg.baseUrl;
    let resp;
    try {
      resp = await fetch(url, { method: "POST", headers: { "Content-Type": "application/json", "Authorization": "Bearer " + cfg.apiKey }, body: JSON.stringify(body), signal: ctl.signal });
    } catch (e) { if (to) clearTimeout(to); return { error: "net", msg: String(e) }; }
    if (to) clearTimeout(to);
    arm();   // 修复盲区：响应头已到但正文首块未到时也保持计时（40s 无正文同样中断降级）
    if (!resp.ok) { let t = ""; try { t = await resp.text(); } catch (_) {} return { error: "http", status: resp.status, msg: (t || "").slice(0, 300) }; }
    if (stream) {
      try {
        if (!resp.body) return { error: "parse", msg: "no stream body" };
        const reader = resp.body.getReader();
        const dec = new TextDecoder();
        let buf = "", full = "", reason = "";
        for (;;) {
          const { done, value } = await reader.read();
          if (done) break;
          arm();
          buf += dec.decode(value, { stream: true });
          let idx;
          while ((idx = buf.indexOf("\n")) >= 0) {
            const line = buf.slice(0, idx).trim(); buf = buf.slice(idx + 1);
            if (line.indexOf("data:") !== 0) continue;
            const data = line.slice(5).trim();
            if (!data || data === "[DONE]") continue;
            try {
              const j = JSON.parse(data);
              const dd = (j.choices && j.choices[0] && j.choices[0].delta) || {};
              if (dd.content) { full += dd.content; opts.onToken(dd.content, full); }
              else if (dd.reasoning_content) { reason += dd.reasoning_content; }   // 商汤等：答案可能落在 reasoning_content
            } catch (e) {}
          }
        }
        if (!full && reason) full = reason;   // 无 content 时回退到 reasoning_content
        if (!full) return { error: "empty" };
        if (opts.json) {
          try { return { content: extractJSON(full), raw: full }; }
          catch (e) { return { error: "json", content: full, msg: e.message }; }
        }
        return { content: full };
      } catch (e) { return { error: "net", msg: String(e) }; }
    }
    let j; try { j = await resp.json(); } catch (e) { return { error: "parse", msg: String(e) }; }
    const c = (j && j.choices && j.choices[0] && j.choices[0].message) ? (j.choices[0].message.content || j.choices[0].message.reasoning || "") : "";
    if (c === "") return { error: "empty", raw: j };
    if (opts.json) {
      try { return { content: extractJSON(c), raw: c }; }
      catch (e) { return { error: "json", content: c, msg: e.message }; }
    }
    return { content: c };
  }

  // ——— 带自动降级的调用：最多 MAX_ROUNDS 轮循环，任意一轮成功即返回；无 Key 跳过；「停止」可随时中止 ———
  async function callLLM(messages, opts) {
    opts = opts || {};
    const cur = $("preset").value;
    const order = [cur].concat(Object.keys(MODEL_PRESETS).filter(p => p !== cur));
    const usable = order.filter(p => $(MODEL_PRESETS[p].key + "ApiKey").value.trim());
    if (!usable.length) return { error: "nokey" };
    const MAX_ROUNDS = opts.maxRounds || 3;
    const dead = new Set();        // 本次识别中已"网络级失联"的通道 → 后续轮次跳过（避免每轮白等连接超时）
    const deadLogged = new Set();
    let lastErr = null, first = true;
    for (let round = 0; round < MAX_ROUNDS; round++) {
      for (const p of usable) {
        if (opts.signal && opts.signal.aborted) return { error: "stopped" };
        if (dead.has(p)) {
          if (!deadLogged.has(p)) { log("⏭️ 跳过已失联通道：" + MODEL_PRESETS[p].name); deadLogged.add(p); }
          continue;
        }
        const p0 = MODEL_PRESETS[p];
        const cfg = Object.assign({}, p0, { apiKey: $(p0.key + "ApiKey").value.trim() });
        if (!first) {
          if (opts.onReset) opts.onReset();
          log((round > 0 ? "↻ 第 " + (round + 1) + " 轮 " : "↻ ") + "尝试 " + cfg.name);
        }
        first = false;
        const attempts = cfg.proxy ? [false, true] : [false];
        for (const direct of attempts) {
          const r = await callLLMOnce(cfg, messages, Object.assign({}, opts, { direct }));
          if (opts.signal && opts.signal.aborted) return { error: "stopped" };
          if (!r.error) return r;
          lastErr = r;
          log("✗ " + cfg.name + (direct ? "（直连兜底）" : "") + " 失败：" + errMsg(r));
          if (r.error === "net") dead.add(p);   // 网络连不通 → 本次识别后续轮次不再重试该通道
        }
      }
    }
    return lastErr || { error: "nokey" };
  }

  function errMsg(e) {
    if (e.status === 401) return "API Key 无效或已失效（401）：请检查本页对应 Key 框是否填入完整正确的 Key（前后无空格、格式完整）" + (e.msg ? "｜" + e.msg.slice(0, 120) : "");
    if (e.status === 403) return "无权限或账户余额/积分不足（403）：硅基流动 GLM-5.3-Flash、商汤 6.8-Flash-Lite 均需账户有余额/积分" + (e.msg ? "｜" + e.msg.slice(0, 120) : "");
    const hints = {
      nokey: "未配置可用的 API Key",
      stopped: "已手动停止",
      net: "网络/代理失败（" + (e.msg || "Key 无效、代理不可达或浏览器拦截") + "）",
      http: "接口返回 " + (e.status || "") + "：" + (e.msg || ""),
      json: "模型未按约定输出 JSON（" + (e.msg || "") + "）",
      empty: "模型返回为空（可能服务繁忙/被限流）",
      timeout: "请求超时，已自动尝试备用通道"
    };
    return (hints[e.error] || e.msg || e.error || "未知错误") + (e.content ? "\n（原文前 300 字：\n" + e.content.slice(0, 300) + "）" : "");
  }

  // ——— 主流程：识别（SSE 流式 + 自动降级） ———
  $("runBtn").addEventListener("click", async () => {
    const presetKey = $("preset").value;
    const cfg = MODEL_PRESETS[presetKey];
    const files = [...$("fileInput").files];
    const streamBox = $("streamBox");

    // 防御：预设不存在 = 浏览器跑的是旧脚本（缓存），旧版完全没有 glm53 / sensenova 这两个预设
    if (!cfg) {
      const m = "❌ 模型预设 [" + presetKey + "] 不存在：页面脚本是旧版本（浏览器缓存）。请按 Ctrl+F5 强制刷新，手机端可换无痕窗口打开。当前脚本版本 " + APP_VER;
      logEl.textContent = ""; log(m); setStatus("失败：页面脚本为旧版本，请 Ctrl+F5 强制刷新");
      return;
    }

    const keyEl = $(cfg.key + "ApiKey");
    const apiKey = keyEl ? keyEl.value.trim() : "";
    if (!apiKey) {
      const m = "❌ 未填写「" + cfg.name + "」的 API Key。请在「API Key 设置」里找到对应输入框粘贴后，再点识别。";
      logEl.textContent = ""; log(m);
      setStatus("失败：缺少 " + cfg.name + " 的 API Key");
      if (keyEl) {
        if (keyEl.scrollIntoView) keyEl.scrollIntoView({ block: "center", behavior: "smooth" });
        keyEl.focus();
      }
      return;
    }
    if (!files.length) {
      const m = "❌ 请先上传送货单图片（可多选，3–4 张）。";
      logEl.textContent = ""; log(m); setStatus("失败：未选择图片");
      return;
    }

    logEl.textContent = "";
    log("页面脚本版本 " + APP_VER);
    lastWorkbook = null;
    $("downloadBtn").disabled = true;
    $("tableWrap").innerHTML = "";
    if (streamBox) { streamBox.style.display = "block"; streamBox.textContent = "等待模型输出…"; }
    $("runBtn").disabled = true;
    stopCtl = new AbortController();
    if ($("stopBtn")) $("stopBtn").disabled = false;
    setStatus("压缩图片中…");

    // 执行总耗时计时（点击开始 → 完成停表）
    const elapsedEl = $("elapsed");
    const t0 = Date.now();
    const tick = () => { elapsedEl.textContent = "⏱ " + ((Date.now() - t0) / 1000).toFixed(1) + "s"; };
    elapsedEl.textContent = "⏱ 计时中…";
    const timer = setInterval(tick, 200);

    let images;
    try {
      // 多图时自动降低压缩质量与分辨率，避免免费层限流
      const maxDim = files.length > 2 ? 1200 : 2000;
      const quality = files.length > 2 ? 0.7 : 0.85;
      images = await Promise.all(files.map(f => compressImage(f, maxDim, quality)));
      log(`已压缩 ${images.length} 张图片（maxDim=${maxDim} quality=${quality}）`);
    } catch (err) {
      setStatus("图片处理失败：" + err.message); $("runBtn").disabled = false;
      clearInterval(timer); tick();
      return;
    }

    // 图像部分：统一 {url: ...} 格式送图（base64 内联，Agnes 实测兼容）
    const imgParts = images.map(b64 => ({ type: "image_url", image_url: { url: b64 } }));

    // 消息构造：标准 system（提示词）+ user（指令 + 图片）
    const messages = [
      { role: "system", content: SYSTEM_PROMPT },
      { role: "user", content: [{ type: "text", text: "请识别以下送货单图片，严格按系统提示词输出 JSON 数组。" }, ...imgParts] }
    ];

    setStatus("调用模型中（SSE 流式）…");
    log("channel=" + cfg.name + "  model=" + cfg.model + (cfg.proxy ? "（经 Cloudflare 代理）" : "（直连）"));
    try {
      const r = await callLLM(messages, {
        json: true,
        signal: stopCtl.signal,
        onToken: (t, full) => {
          if (streamBox) { streamBox.textContent = full; streamBox.scrollTop = streamBox.scrollHeight; }
        },
        onReset: () => { if (streamBox) streamBox.innerHTML = ""; }
      });
      if (r.error) throw new Error(errMsg(r));
      const rows = normalizeRows(r.content, r.raw);
      if (!rows) throw new Error("返回不是数组（模型输出格式异常）：模型原文前 200 字：\n" + String(r.raw || r.content || "").slice(0, 200));

      // 规整字段
      const norm = rows.map(r2 => {
        const o = {};
        EXCEL_HEADERS.forEach(h => { o[h] = (r2[h] === undefined ? "" : r2[h]); });
        return o;
      });
      log(`识别成功，共 ${norm.length} 行`);
      if (streamBox) streamBox.style.display = "none";
      renderTable(norm);
      lastWorkbook = buildWorkbook(norm);
      $("downloadBtn").disabled = false;
      setStatus(`完成：识别 ${norm.length} 行，可下载`);
    } catch (err) {
      log("错误：" + err.message);
      setStatus("失败：" + err.message);
    } finally {
      clearInterval(timer);
      tick();
      $("runBtn").disabled = false;
      if ($("stopBtn")) $("stopBtn").disabled = true;
      stopCtl = null;
    }
  });

  // 「停止」按钮：中止本轮识别（中断当前请求与后续循环切换）
  if ($("stopBtn")) $("stopBtn").addEventListener("click", () => {
    if (stopCtl) { stopCtl.abort(); setStatus("已停止，正在中止本轮…"); }
  });

  function renderTable(rows) {
    let html = "<table><thead><tr>" +
      EXCEL_HEADERS.map(h => `<th>${h}</th>`).join("") +
      "</tr></thead><tbody>";
    rows.forEach(r => {
      html += "<tr>" + EXCEL_HEADERS.map(h => `<td>${r[h]}</td>`).join("") + "</tr>";
    });
    html += "</tbody></table>";
    $("tableWrap").innerHTML = html;
  }

  $("downloadBtn").addEventListener("click", () => {
    if (lastWorkbook) {
      const name = "送货单_" + new Date().toISOString().slice(0, 10) + ".xlsx";
      downloadWorkbook(lastWorkbook, name);
    }
  });
})();
