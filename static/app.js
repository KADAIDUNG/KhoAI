// Quản lý trạng thái ứng dụng KhoAI
const state = {
  sessionId: "kho_" + Math.random().toString(36).slice(2, 10),
  catalog: [],
  files: [],
  googleSheets: [],
  sops: [],
  currentSop: null,
  isSending: false,
  recognition: null,
  isRecording: false,
  sheetSearchTimer: null,
  isMini: false,
  workspaceContextEnabled: true,
  workspaceContext: null,
  wsPollTimer: null,
  chatSessions: [],
  historySearchTimer: null,
  historyQuery: "",
  updateInfo: null,
  updateDismissedVersion: "",
  updateCheckTimer: null,
};

const MASCOT_SRC = "/static/mascot_logo.png";

document.addEventListener("DOMContentLoaded", () => {
  initTheme();
  initMiniMode();
  updateWelcomeHeroGreeting();
  loadDashboard();
  initSpeechRecognition();
  initChatFileDrop();
  initWorkspaceContext();
  loadChatHistory("");
  initUpdateChecker();
});

// ==================== TIỆN ÍCH GIAO DIỆN ====================

function icon(name, cls = "") {
  return `<svg class="i ${cls}"><use href="#i-${name}"/></svg>`;
}

// ==================== CHỦ ĐỀ SÁNG / TỐI (LIGHT / DARK) ====================

function applyTheme(theme) {
  const mode = theme === "dark" ? "dark" : "light";
  document.documentElement.setAttribute("data-theme", mode);
  try {
    localStorage.setItem("khoai_theme", mode);
  } catch (_) {}
  const title = mode === "dark" ? "Chuyển sang chế độ Sáng" : "Chuyển sang chế độ Tối";
  document.querySelectorAll(".theme-toggle-btn").forEach((btn) => {
    btn.title = title;
    btn.setAttribute("aria-label", title);
  });
}

function initTheme() {
  let saved = "light";
  try {
    saved = localStorage.getItem("khoai_theme") || document.documentElement.getAttribute("data-theme") || "light";
  } catch (_) {}
  applyTheme(saved);
}

function toggleTheme() {
  const cur = document.documentElement.getAttribute("data-theme") === "dark" ? "dark" : "light";
  applyTheme(cur === "dark" ? "light" : "dark");
}

function updateWelcomeHeroGreeting() {
  const el = document.getElementById("heroGreeting");
  if (!el) return;
  const h = new Date().getHours();
  const part = h < 12 ? "Chào buổi sáng" : h < 18 ? "Chào buổi chiều" : "Chào buổi tối";
  el.textContent = `${part} — Hôm nay tôi giúp gì cho Phòng Kho?`;
}

// ==================== LIVE WORKSPACE CONTEXT (EXCEL / SHEETS / SAP / PDF / WORD) ====================

const WS_APP_LABELS = {
  excel: "Excel",
  google_sheets: "Google Sheets",
  sap_gui: "SAP GUI",
  word: "Word",
  pdf: "PDF",
  browser: "Trình duyệt",
  other: "Cửa sổ",
};

function initWorkspaceContext() {
  let enabled = true;
  try {
    const saved = localStorage.getItem("khoai_ws_ctx");
    if (saved === "0" || saved === "false") enabled = false;
  } catch (_) {}
  state.workspaceContextEnabled = enabled;
  renderWorkspaceContextBar();

  if (enabled) {
    refreshWorkspaceContext(false);
  }

  if (state.wsPollTimer) clearInterval(state.wsPollTimer);
  state.wsPollTimer = setInterval(() => {
    if (state.workspaceContextEnabled && document.visibilityState === "visible") {
      refreshWorkspaceContext(false);
    }
  }, 4000);

  window.addEventListener("focus", () => {
    if (state.workspaceContextEnabled) refreshWorkspaceContext(false);
  });
  document.addEventListener("visibilitychange", () => {
    if (state.workspaceContextEnabled && document.visibilityState === "visible") {
      refreshWorkspaceContext(false);
    }
  });
}

function toggleWorkspaceContext() {
  state.workspaceContextEnabled = !state.workspaceContextEnabled;
  try {
    localStorage.setItem("khoai_ws_ctx", state.workspaceContextEnabled ? "1" : "0");
  } catch (_) {}
  renderWorkspaceContextBar();
  if (state.workspaceContextEnabled) {
    refreshWorkspaceContext(true);
  }
}

async function refreshWorkspaceContext(manual = false) {
  if (!state.workspaceContextEnabled) {
    renderWorkspaceContextBar();
    return;
  }
  const refBtn = document.getElementById("wsContextRefreshBtn");
  if (manual && refBtn) refBtn.classList.add("spinning");
  try {
    const res = await fetch("/api/workspace/context");
    if (res.ok) {
      state.workspaceContext = await res.json();
    }
  } catch (_) {
    // Im lặng khi đang khởi động hoặc ngoại tuyến
  } finally {
    if (manual && refBtn) {
      setTimeout(() => refBtn.classList.remove("spinning"), 350);
    }
    renderWorkspaceContextBar();
  }
}

function formatWorkspaceDisplayText(ctx) {
  if (!ctx || !ctx.available) return "";
  const appName = WS_APP_LABELS[ctx.app_type] || "Ứng dụng";
  const xl = ctx.excel || {};
  if (ctx.app_type === "excel" && xl.workbook) {
    const sheetPart = xl.sheet ? (xl.address ? `${xl.sheet} • ${xl.address}` : xl.sheet) : "";
    return sheetPart ? `${appName} • ${xl.workbook} (${sheetPart})` : `${appName} • ${xl.workbook}`;
  }
  const label = ctx.display_label || ctx.window_title || "";
  return label ? `${appName} • ${label}` : appName;
}

function renderWorkspaceContextBar() {
  const bar = document.getElementById("workspaceContextBar");
  const textWrap = document.getElementById("wsContextText");
  const toggleBtn = document.getElementById("wsContextToggleBtn");
  const refreshBtn = document.getElementById("wsContextRefreshBtn");
  if (!bar || !textWrap || !toggleBtn) return;

  const labelEl = textWrap.querySelector(".ws-label");
  const toggleSpan = toggleBtn.querySelector(".ws-toggle-text");
  const enabled = !!state.workspaceContextEnabled;
  const ctx = state.workspaceContext;

  toggleBtn.classList.toggle("is-on", enabled);
  toggleBtn.setAttribute("aria-pressed", enabled ? "true" : "false");
  if (toggleSpan) toggleSpan.textContent = enabled ? "Đang bật" : "Đã tắt";
  if (refreshBtn) refreshBtn.disabled = !enabled;

  bar.classList.remove("is-active", "is-idle", "is-off");

  if (!enabled) {
    bar.classList.add("is-off");
    if (labelEl) labelEl.textContent = "Theo dõi phiên làm việc: Tắt";
    textWrap.title = "Bấm để bật chế độ KhoAI tự nhận diện Excel, Google Sheets, SAP GUI, PDF hoặc Word đang mở";
    return;
  }

  if (ctx && ctx.available) {
    bar.classList.add("is-active");
    const display = formatWorkspaceDisplayText(ctx);
    if (labelEl) labelEl.textContent = `Đang làm việc: ${display}`;
    const tipParts = [`Đang làm việc: ${display}`];
    if (ctx.window_title && ctx.window_title !== ctx.display_label) {
      tipParts.push(`Cửa sổ: ${ctx.window_title}`);
    }
    if (Array.isArray(ctx.matched_tables) && ctx.matched_tables.length) {
      tipParts.push(`Bảng dữ liệu khớp: ${ctx.matched_tables.slice(0, 3).join(", ")}`);
    }
    if (Array.isArray(ctx.matched_docs) && ctx.matched_docs.length) {
      tipParts.push(`Tài liệu khớp: ${ctx.matched_docs.slice(0, 2).join(", ")}`);
    }
    textWrap.title = tipParts.join("\n");
  } else {
    bar.classList.add("is-idle");
    if (labelEl) labelEl.textContent = "Chưa phát hiện cửa sổ Excel / Sheet";
    textWrap.title = "Mở Excel, Google Sheets, SAP GUI, PDF hoặc Word rồi quay lại KhoAI — AI sẽ tự nhận diện ngữ cảnh";
  }
}

// ==================== LỊCH SỬ TRÒ CHUYỆN BỀN VỮNG (SQLITE) ====================

function formatRelativeTime(isoStr) {
  if (!isoStr) return "";
  const dt = new Date(isoStr.includes("T") ? isoStr : isoStr.replace(" ", "T"));
  if (isNaN(dt.getTime())) return String(isoStr).slice(0, 10);
  const diffSec = Math.max(0, Math.floor((Date.now() - dt.getTime()) / 1000));
  if (diffSec < 60) return "Vừa xong";
  if (diffSec < 3600) return `${Math.floor(diffSec / 60)} phút trước`;
  if (diffSec < 86400) return `${Math.floor(diffSec / 3600)} giờ trước`;
  const days = Math.floor(diffSec / 86400);
  if (days === 1) return "Hôm qua";
  if (days < 7) return `${days} ngày trước`;
  const dd = String(dt.getDate()).padStart(2, "0");
  const mm = String(dt.getMonth() + 1).padStart(2, "0");
  return `${dd}/${mm}`;
}

function debounceLoadChatHistory(val) {
  const q = String(val || "");
  state.historyQuery = q.trim();
  const deskInp = document.getElementById("historySearchInput");
  const miniInp = document.getElementById("miniHistorySearchInput");
  if (deskInp && deskInp.value !== q) deskInp.value = q;
  if (miniInp && miniInp.value !== q) miniInp.value = q;
  clearTimeout(state.historySearchTimer);
  state.historySearchTimer = setTimeout(() => loadChatHistory(state.historyQuery), 220);
}

async function loadChatHistory(query = state.historyQuery) {
  try {
    const q = String(query || "").trim();
    const res = await fetch(`/api/history/sessions?q=${encodeURIComponent(q)}&limit=60`);
    if (!res.ok) return;
    const data = await res.json();
    state.chatSessions = Array.isArray(data.sessions) ? data.sessions : [];
    renderChatHistoryLists();
  } catch (_) {}
}

function renderChatHistoryLists() {
  const targets = [
    document.getElementById("chatHistoryList"),
    document.getElementById("miniHistoryList"),
  ].filter(Boolean);
  if (!targets.length) return;

  const sessions = state.chatSessions || [];
  const html = !sessions.length
    ? `<div class="history-empty">${state.historyQuery ? "Không tìm thấy cuộc trò chuyện nào" : "Chưa có lịch sử trò chuyện"}</div>`
    : sessions
        .map((s) => {
          const sid = escapeHtml(s.session_id || "");
          const title = escapeHtml(s.title || "Cuộc trò chuyện");
          const rel = escapeHtml(formatRelativeTime(s.updated_at || s.created_at));
          const activeCls = s.session_id === state.sessionId ? " active" : "";
          return `
            <div class="history-item${activeCls}" onclick="openHistorySession('${sid}')" title="${title}">
              <div class="history-item-main">
                <span class="history-item-title">${title}</span>
                <span class="history-item-meta">${rel}</span>
              </div>
              <button type="button" class="history-del-btn" onclick="event.stopPropagation(); deleteHistorySession('${sid}')" title="Xóa cuộc trò chuyện" aria-label="Xóa">
                ${icon("x")}
              </button>
            </div>`;
        })
        .join("");

  targets.forEach((box) => {
    box.innerHTML = html;
  });
}

async function openHistorySession(sessionId) {
  if (!sessionId || state.isSending) return;
  try {
    const res = await fetch(`/api/history/sessions/${encodeURIComponent(sessionId)}`);
    if (!res.ok) {
      showToast("Không tìm thấy cuộc trò chuyện này.", "warn");
      return;
    }
    const data = await res.json();
    state.sessionId = data.session_id || sessionId;

    const container = document.getElementById("chatMessages");
    if (container) {
      Array.from(container.querySelectorAll(".msg-row")).forEach((el) => el.remove());
    }
    const hero = document.getElementById("welcomeHero");
    if (hero) hero.style.display = "none";

    const msgs = Array.isArray(data.messages) ? data.messages : [];
    msgs.forEach((m) => {
      if (m.role === "user") {
        appendUserMessage(m.content || "");
      } else {
        const meta = m.meta || {};
        appendAssistantMessage(m.content || "", meta.tool_traces || [], [], meta.elapsed_sec);
      }
    });

    switchView("chat");
    toggleMiniHistoryDrawer(false);
    renderChatHistoryLists();
    scrollChatToBottom();
  } catch (err) {
    showToast(`Lỗi tải lịch sử: ${err.message}`, "err");
  }
}

async function deleteHistorySession(sessionId) {
  if (!sessionId) return;
  try {
    const res = await fetch(`/api/history/sessions/${encodeURIComponent(sessionId)}`, { method: "DELETE" });
    if (!res.ok) return;
    if (state.sessionId === sessionId) {
      await resetConversation();
    }
    await loadChatHistory();
    showToast("Đã xóa cuộc trò chuyện khỏi lịch sử", "info", 2400);
  } catch (err) {
    showToast(`Không thể xóa: ${err.message}`, "err");
  }
}

function toggleMiniHistoryDrawer(forceOpen) {
  const drawer = document.getElementById("miniHistoryDrawer");
  const backdrop = document.getElementById("miniHistoryBackdrop");
  if (!drawer || !backdrop) return;
  const open = typeof forceOpen === "boolean" ? forceOpen : !drawer.classList.contains("open");
  drawer.classList.toggle("open", open);
  backdrop.classList.toggle("open", open);
  if (open) {
    loadChatHistory();
  }
}

// ==================== THÔNG BÁO CẬP NHẬT TỰ ĐỘNG TRONG UI ====================

function initUpdateChecker() {
  checkSystemUpdate(false);
  if (state.updateCheckTimer) clearInterval(state.updateCheckTimer);
  state.updateCheckTimer = setInterval(() => checkSystemUpdate(false), 15 * 60 * 1000);
}

async function checkSystemUpdate(manual = false) {
  const btn = document.getElementById("checkUpdateBtn");
  if (manual && btn) btn.classList.add("spinning");
  try {
    const res = await fetch("/api/system/check-update");
    if (!res.ok) return;
    const data = await res.json();
    state.updateInfo = data;

    const verLabel = document.getElementById("appVersionLabel");
    if (verLabel && data.current_version) {
      verLabel.textContent = `v${data.current_version}`;
    }

    const banner = document.getElementById("updateNotifyBanner");
    const textEl = document.getElementById("updateBannerText");
    if (!banner || !textEl) return;

    if (data.has_update && data.latest_version) {
      if (manual || state.updateDismissedVersion !== data.latest_version) {
        textEl.textContent = `✨ Có bản mới v${data.latest_version} — Cập nhật ngay`;
        banner.title = data.notes ? `Có bản mới v${data.latest_version}: ${data.notes}` : `Bản mới v${data.latest_version}`;
        banner.style.display = "";
      }
      if (manual) {
        showToast(`Đã phát hiện phiên bản mới v${data.latest_version}!`, "ok");
      }
    } else {
      banner.style.display = "none";
      if (manual) {
        showToast(`Bạn đang dùng phiên bản mới nhất (v${data.current_version || "--"})`, "ok", 2800);
      }
    }
  } catch (_) {
    if (manual) showToast("Không kiểm tra được cập nhật lúc này.", "warn");
  } finally {
    if (manual && btn) {
      setTimeout(() => btn.classList.remove("spinning"), 350);
    }
  }
}

async function applySystemUpdate() {
  const btn = document.getElementById("applyUpdateBtn");
  if (btn) {
    btn.disabled = true;
    btn.textContent = "Đang cập nhật...";
  }
  showToast("Đang tải & áp dụng bản cập nhật KhoAI...", "info", 5000);
  try {
    const res = await fetch("/api/system/apply-update", { method: "POST" });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(data.detail || `Lỗi cập nhật (HTTP ${res.status})`);
    showToast(data.message || "Đang khởi động trình cập nhật KhoAI...", "ok", 6000);
    if (!data.restarting && btn) {
      btn.disabled = false;
      btn.textContent = "Cập nhật ngay";
    }
  } catch (err) {
    showToast(`Không thể tự động cập nhật: ${err.message}`, "err", 5000);
    if (btn) {
      btn.disabled = false;
      btn.textContent = "Cập nhật ngay";
    }
  }
}

function dismissUpdateBanner() {
  const banner = document.getElementById("updateNotifyBanner");
  if (banner) banner.style.display = "none";
  if (state.updateInfo && state.updateInfo.latest_version) {
    state.updateDismissedVersion = state.updateInfo.latest_version;
  }
}

/** Hiển thị thông báo trạng thái. kind: info | ok | err | warn */
function setStatus(el, kind, text) {
  if (!el) return;
  el.className = el.className.replace(/\bis-(info|ok|err|warn)\b/g, "").trim();
  el.classList.add("is-" + kind);
  el.textContent = text;
}

function initMiniMode() {
  const isMini = new URLSearchParams(location.search).get("mini") === "1";
  state.isMini = isMini;
  if (isMini) {
    document.body.classList.add("mini");
    document.title = "KhoAI Mini";
  } else {
    document.body.classList.remove("mini");
    if (document.title === "KhoAI Mini") document.title = "KhoAI — Trợ Lý AI Bộ Phận Kho";
  }
}

async function openFullWindow() {
  const isLocal = ["127.0.0.1", "localhost"].includes(location.hostname);
  if (isLocal) {
    try {
      const res = await fetch("/api/ui/open-full", { method: "POST" });
      if (res.ok) {
        const j = await res.json();
        if (j.ok) return;
      }
    } catch (_) {}
  }
  window.open("/", "_blank", "noopener,noreferrer");
}

function scrollChatToBottom() {
  const c = document.getElementById("chatMessages");
  if (c) c.scrollTop = c.scrollHeight;
}

/** Hiển thị thông báo toast gọn nhẹ (kind: info | ok | err | warn) */
function showToast(message, kind = "info", durationMs = 3600) {
  const host = document.getElementById("toastContainer");
  if (!host) return;
  const toast = document.createElement("div");
  toast.className = `toast-item toast-${kind}`;
  const iconName = kind === "ok" ? "check" : kind === "err" ? "x" : "sparkles";
  toast.innerHTML = `${icon(iconName)}<span>${escapeHtml(message)}</span>`;
  host.appendChild(toast);
  requestAnimationFrame(() => toast.classList.add("show"));
  setTimeout(() => {
    toast.classList.remove("show");
    setTimeout(() => toast.remove(), 220);
  }, durationMs);
}

/** Sao chép văn bản vào clipboard (hỗ trợ cả HTTP nội bộ) */
async function copyTextToClipboard(text) {
  const str = String(text || "");
  if (navigator.clipboard && window.isSecureContext) {
    try {
      await navigator.clipboard.writeText(str);
      return true;
    } catch (_) {}
  }
  const ta = document.createElement("textarea");
  ta.value = str;
  ta.style.position = "fixed";
  ta.style.opacity = "0";
  ta.style.left = "-9999px";
  document.body.appendChild(ta);
  ta.focus();
  ta.select();
  let ok = false;
  try {
    ok = document.execCommand("copy");
  } catch (_) {}
  ta.remove();
  return ok;
}

function flashCopyButton(btn, ok) {
  if (!btn) return;
  if (!btn.dataset.origHtml) btn.dataset.origHtml = btn.innerHTML;
  btn.classList.toggle("copied", !!ok);
  btn.innerHTML = ok ? `${icon("check")}<span>Đã sao chép</span>` : `${icon("x")}<span>Lỗi</span>`;
  clearTimeout(btn._copyTimer);
  btn._copyTimer = setTimeout(() => {
    btn.classList.remove("copied");
    btn.innerHTML = btn.dataset.origHtml;
  }, 1800);
}

async function copyAssistantMessage(btn) {
  const content = btn.closest(".msg-content");
  const bubble = content ? content.querySelector(".msg-bubble") : null;
  if (!bubble) return;
  const raw = bubble.dataset.rawMarkdown || bubble.innerText || "";
  const ok = await copyTextToClipboard(raw.trim());
  flashCopyButton(btn, ok);
}

async function copyCodeBlock(btn) {
  const block = btn.closest(".code-block");
  const codeEl = block ? block.querySelector("pre code") : null;
  if (!codeEl) return;
  const ok = await copyTextToClipboard(codeEl.textContent || "");
  flashCopyButton(btn, ok);
}

// ==================== ĐIỀU HƯỚNG GIAO DIỆN ====================

function toggleSidebar(open) {
  const sb = document.getElementById("sidebar");
  const ov = document.getElementById("sidebarOverlay");
  sb.classList.toggle("open", !!open);
  ov.classList.toggle("open", !!open);
}

function switchView(viewName) {
  if (state.isMini) viewName = "chat";
  document.querySelectorAll(".nav-item[data-view]").forEach((btn) => {
    btn.classList.toggle("active", btn.dataset.view === viewName);
  });
  document.querySelectorAll(".view-panel").forEach((panel) => {
    panel.classList.toggle("active", panel.id === `view-${viewName}`);
  });

  const titles = {
    chat: ["Trợ lý AI Kho", "Hỏi đáp tức thì về vật tư, phiếu kho, nhân sự & quy trình"],
    explorer: ["Tra bảng dữ liệu", "Xem và lọc nhanh các Sheet Excel / Google Sheets đang nạp"],
    sources: ["Nguồn Excel & Google Sheets", "Đồng bộ Google Sheets, thư mục LAN hoặc tải lên file Excel"],
    sap: ["Kết nối SAP GUI", "Tự mở SAP Logon, đăng nhập và trích xuất ZMM07, MB51, MB52, MMBE..."],
    sop: ["Kho Quy trình SOP", "Quy trình nhập xuất, kiểm kê, an toàn kho để AI tham chiếu"],
  };
  const [t, sub] = titles[viewName] || titles.chat;
  document.getElementById("viewTitle").textContent = t;
  document.getElementById("viewSubtitle").textContent = sub;

  toggleSidebar(false);

  if (viewName === "explorer") {
    loadSelectedSheet();
  } else if (viewName === "sources") {
    loadLanFoldersUi();
    loadMemoriesUi();
  } else if (viewName === "sap") {
    loadSapSettings();
  } else if (viewName === "sop" && state.sops.length > 0 && !state.currentSop) {
    openSopDocument(state.sops[0].filename);
  }
}

// ==================== NẠP DASHBOARD & KPI ====================

async function loadDashboard() {
  try {
    const res = await fetch("/api/dashboard");
    const data = await res.json();

    state.catalog = data.catalog || [];
    state.files = data.files || [];
    state.googleSheets = data.google_sheets || [];
    state.sops = data.sops || [];

    const sum = data.summary || {};
    const mat = sum.materials;
    const slp = sum.slips;
    const stf = sum.staff;
    const fmt = (n) => Number(n || 0).toLocaleString("vi-VN");

    document.getElementById("kpiTotalSku").textContent = mat ? fmt(mat.total_sku) : `${sum.total_sheets ?? "--"} sheet`;
    document.getElementById("kpiLowStock").textContent = mat
      ? `${fmt(mat.low_stock_count)} lô chú ý/Block`
      : `${fmt(sum.total_rows_all_sheets)} dòng`;

    document.getElementById("kpiTotalSlips").textContent = slp ? fmt(slp.total_slips) : "--";
    document.getElementById("kpiPendingSlips").textContent = slp ? `${fmt(slp.pending_count)} KH giao hàng` : "Giao dịch";

    document.getElementById("kpiActiveStaff").textContent = stf ? stf.active_on_shift : "--";
    document.getElementById("kpiTotalStaff").textContent = stf ? `trên ${stf.total_staff} NV` : "Nhân sự";

    document.getElementById("kpiSopCount").textContent = sum.sop_documents_count || 0;
    document.getElementById("lastSyncText").textContent = `Đồng bộ: ${sum.synced_at || "--"}`;

    // Cập nhật pill badges sống trên Welcome Hero
    const sheetsBadge = document.querySelector("#heroSheetsBadge span");
    if (sheetsBadge) {
      const sheetCount = sum.total_sheets ?? state.catalog.length;
      const srcCount = state.files.length;
      sheetsBadge.textContent = `${fmt(sheetCount)} bảng · ${fmt(srcCount)} nguồn dữ liệu`;
    }
    const docsBadge = document.querySelector("#heroDocsBadge span");
    if (docsBadge) {
      docsBadge.textContent = `${fmt(sum.sop_documents_count || state.sops.length)} tài liệu PDF / Word`;
    }

    // Trạng thái AI
    const ai = data.ai_status || {};
    const badge = document.getElementById("aiModeBadge");
    const miniDot = document.getElementById("miniStatusDot");
    const label = ai.has_api_key
      ? `Đang hoạt động${ai.model ? " · " + modelDisplayName(ai.model) : ""}`
      : "Chế độ tra cứu cục bộ";
    badge.className = "status-line " + (ai.has_api_key ? "status-ok" : "status-warn");
    badge.querySelector(".status-text").textContent = label;
    badge.title = label;
    if (miniDot) {
      miniDot.className = "mini-dot " + (ai.has_api_key ? "ok" : "warn");
      miniDot.title = label;
    }

    if (ai.model) {
      document.getElementById("quickModelSelect").value = ai.model;
      document.getElementById("settingsModelSelect").value = ai.model;
      const heroModelSpan = document.querySelector("#heroModelBadge span");
      if (heroModelSpan) heroModelSpan.textContent = modelDisplayName(ai.model);
    }
    document.getElementById("currentKeyStatus").textContent = ai.has_api_key
      ? `Đã lưu (${ai.masked_api_key})`
      : "Chưa nhập API Key";

    if (ai.google_sheet_url) {
      document.getElementById("gsheetUrlInput").value = ai.google_sheet_url;
    }
    if (typeof ai.auto_sync_minutes === "number") {
      document.getElementById("autoSyncSelect").value = String(ai.auto_sync_minutes);
    }

    renderSheetSelector();
    renderGoogleSheetsList();
    renderFilesList();
    renderSopList();
  } catch (err) {
    console.error("Không thể tải dashboard:", err);
    const badge = document.getElementById("aiModeBadge");
    if (badge) {
      badge.className = "status-line status-warn";
      badge.querySelector(".status-text").textContent = "Không kết nối được máy chủ";
    }
  }
}

function modelDisplayName(value) {
  const opt = Array.from(document.getElementById("quickModelSelect").options).find((o) => o.value === value);
  return opt ? opt.textContent : value;
}

async function reloadWarehouseData() {
  try {
    await fetch("/api/data/reload", { method: "POST" });
    await loadDashboard();
  } catch (err) {
    alert("Lỗi làm mới dữ liệu: " + err.message);
  }
}

// ==================== CHAT AI ====================

function autoResizeTextarea(el) {
  if (!el) return;
  const maxH = state.isMini ? 96 : 126; // ~4-5 dòng mượt mà
  el.style.height = "auto";
  if (!el.value) {
    el.style.height = "";
    el.style.overflowY = "hidden";
    return;
  }
  const nextH = Math.min(el.scrollHeight, maxH);
  el.style.height = nextH + "px";
  el.style.overflowY = el.scrollHeight > maxH ? "auto" : "hidden";
}

function handleInputKeydown(e) {
  if (e.key === "Enter" && !e.shiftKey && !e.isComposing) {
    e.preventDefault();
    handleChatSubmit(e);
  }
}

function quickAskFromSidebar(question) {
  switchView("chat");
  sendPrompt(question);
}

function handleChatSubmit(e) {
  e.preventDefault();
  const input = document.getElementById("chatInput");
  const text = input.value.trim();
  if (!text || state.isSending) return;
  input.value = "";
  autoResizeTextarea(input);
  sendPrompt(text);
}

/** Tạo khung tin nhắn trợ lý: avatar + cột nội dung */
function createAssistantRow() {
  const row = document.createElement("div");
  row.className = "msg-row assistant";
  const avatar = document.createElement("img");
  avatar.className = "msg-avatar";
  avatar.src = MASCOT_SRC;
  avatar.alt = "";
  const content = document.createElement("div");
  content.className = "msg-content";
  row.appendChild(avatar);
  row.appendChild(content);
  return { row, content };
}

/** Khối "Đã tra cứu" thu gọn chứa các bước gọi công cụ */
function createTraceBox() {
  const details = document.createElement("details");
  details.className = "tool-traces";
  details.style.display = "none";
  details.innerHTML = `<summary>${icon("search")}<span class="trace-summary">Đã tra cứu</span>${icon("chevron", "chev")}</summary><div class="trace-list"></div>`;
  return details;
}

function addTrace(details, t) {
  const list = details.querySelector(".trace-list");
  const chip = document.createElement("div");
  chip.className = "trace-chip";
  chip.title = JSON.stringify(t.arguments || {});
  chip.innerHTML = `<b>${escapeHtml(t.label || "Công cụ")}</b>${t.summary ? " · " + escapeHtml(t.summary) : ""}`;
  list.appendChild(chip);
  const n = list.children.length;
  const first = list.children[0].querySelector("b").textContent;
  details.querySelector(".trace-summary").textContent =
    n === 1 ? `Đã tra cứu: ${first}` : `Đã tra cứu ${n} nguồn: ${first}…`;
  details.style.display = "";
}

function renderFollowups(container, followups) {
  if (!followups || !followups.length) return;
  // Chỉ giữ gợi ý dưới câu trả lời mới nhất
  document.querySelectorAll("#chatMessages .followup-bar").forEach((el) => el.remove());
  const fBar = document.createElement("div");
  fBar.className = "followup-bar";
  followups.forEach((q) => {
    const btn = document.createElement("button");
    btn.className = "followup-chip";
    btn.innerHTML = `${icon("chevron")}<span></span>`;
    btn.querySelector("span").textContent = q;
    btn.onclick = () => sendPrompt(q);
    fBar.appendChild(btn);
  });
  container.appendChild(fBar);
}

function renderMessageFooter(container, sec) {
  if (!container) return;
  const existing = container.querySelector(".msg-footer");
  if (existing) existing.remove();
  const footer = document.createElement("div");
  footer.className = "msg-footer";

  const copyBtn = document.createElement("button");
  copyBtn.type = "button";
  copyBtn.className = "msg-action-btn copy-msg-btn";
  copyBtn.title = "Sao chép toàn bộ nội dung phản hồi";
  copyBtn.innerHTML = `${icon("copy")}<span>Sao chép</span>`;
  copyBtn.onclick = () => copyAssistantMessage(copyBtn);
  footer.appendChild(copyBtn);

  if (sec) {
    const meta = document.createElement("span");
    meta.className = "msg-meta";
    meta.innerHTML = `${icon("clock")}<span>${escapeHtml(String(sec))} giây</span>`;
    footer.appendChild(meta);
  }
  container.appendChild(footer);
}

function renderElapsed(container, sec) {
  renderMessageFooter(container, sec);
}

async function sendPrompt(messageText) {
  if (state.isSending) return;
  state.isSending = true;

  const hero = document.getElementById("welcomeHero");
  if (hero) hero.style.display = "none";
  document.querySelectorAll("#chatMessages .followup-bar").forEach((el) => el.remove());

  appendUserMessage(messageText);
  const loadingRow = appendLoadingMessage();
  const sendBtn = document.getElementById("sendBtn");
  sendBtn.disabled = true;
  let bubble = null;

  try {
    const model = document.getElementById("quickModelSelect").value;
    const res = await fetch("/api/chat/stream", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        message: messageText,
        session_id: state.sessionId,
        model: model,
        use_workspace_context: !!state.workspaceContextEnabled,
      }),
    });

    if (!res.ok) {
      loadingRow.remove();
      const errData = await res.json().catch(() => ({}));
      appendAssistantMessage(`⚠️ Lỗi xử lý: ${errData.detail || "Không xác định"}`, [], []);
      return;
    }

    const container = document.getElementById("chatMessages");
    let content = null;
    let traceBox = null;
    let accumulated = "";

    // Giữ chỉ báo "đang gõ" cho tới khi có chữ đầu tiên; trace hiển thị ngay trong khung chờ
    const ensureTraceBox = () => {
      if (traceBox) return;
      traceBox = createTraceBox();
      const host = content || loadingRow.querySelector(".msg-content");
      host.insertBefore(traceBox, host.firstChild);
    };

    const ensureLiveRow = () => {
      if (content) return;
      const created = createAssistantRow();
      content = created.content;
      if (traceBox) content.appendChild(traceBox);
      bubble = document.createElement("div");
      bubble.className = "msg-bubble markdown-body streaming";
      content.appendChild(bubble);
      container.replaceChild(created.row, loadingRow);
    };

    const reader = res.body.getReader();
    const decoder = new TextDecoder("utf-8");
    let buffer = "";

    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      buffer += decoder.decode(value, { stream: true });
      const lines = buffer.split("\n");
      buffer = lines.pop() || "";

      for (const line of lines) {
        if (!line.trim()) continue;
        let evt;
        try {
          evt = JSON.parse(line);
        } catch (_) {
          continue;
        }

        if (evt.type === "trace") {
          ensureTraceBox();
          const t = evt.trace || {};
          addTrace(traceBox, t);
          if (!content && loadingRow.isConnected) {
            const lbl = loadingRow.querySelector(".thinking-shimmer");
            if (lbl && t.label) lbl.textContent = `Đang phân tích: ${t.label}...`;
          }
          scrollChatToBottom();
        } else if (evt.type === "delta") {
          ensureLiveRow();
          accumulated += evt.text || "";
          bubble.dataset.rawMarkdown = accumulated;
          bubble.innerHTML = renderMarkdown(accumulated);
          scrollChatToBottom();
        } else if (evt.type === "replace") {
          ensureLiveRow();
          accumulated = evt.text || "";
          bubble.dataset.rawMarkdown = accumulated;
          bubble.innerHTML = renderMarkdown(accumulated);
          scrollChatToBottom();
        } else if (evt.type === "done") {
          ensureLiveRow();
          bubble.dataset.rawMarkdown = accumulated;
          bubble.classList.remove("streaming");
          renderMessageFooter(content, evt.elapsed_sec);
          renderFollowups(content, evt.suggested_followups || []);
          scrollChatToBottom();
          loadChatHistory();
        }
      }
    }
    if (!content && loadingRow.isConnected) {
      // Luồng kết thúc mà không có nội dung
      loadingRow.remove();
      appendAssistantMessage("⚠️ Không nhận được phản hồi từ máy chủ.", [], []);
    }
  } catch (err) {
    if (loadingRow.isConnected) loadingRow.remove();
    appendAssistantMessage(`⚠️ Không thể kết nối máy chủ: ${err.message}`, [], []);
  } finally {
    if (bubble) bubble.classList.remove("streaming");
    state.isSending = false;
    sendBtn.disabled = false;
  }
}

function appendUserMessage(text) {
  const container = document.getElementById("chatMessages");
  const row = document.createElement("div");
  row.className = "msg-row user";
  const bubble = document.createElement("div");
  bubble.className = "msg-bubble";
  bubble.textContent = text;
  row.appendChild(bubble);
  container.appendChild(row);
  scrollChatToBottom();
}

function appendLoadingMessage(labelText = "Đang suy nghĩ & phân tích...") {
  const container = document.getElementById("chatMessages");
  const { row, content } = createAssistantRow();
  row.classList.add("loading");
  content.innerHTML = `
    <div class="thinking-indicator">
      <span class="thinking-orb" aria-hidden="true"></span>
      <span class="thinking-shimmer">${escapeHtml(labelText)}</span>
    </div>`;
  container.appendChild(row);
  scrollChatToBottom();
  return row;
}

function appendAssistantMessage(markdown, toolTraces, followups, elapsedSec) {
  const container = document.getElementById("chatMessages");
  const { row, content } = createAssistantRow();

  if (toolTraces && toolTraces.length > 0) {
    const traceBox = createTraceBox();
    toolTraces.forEach((t) => addTrace(traceBox, t));
    content.appendChild(traceBox);
  }

  const bubble = document.createElement("div");
  bubble.className = "msg-bubble markdown-body";
  bubble.dataset.rawMarkdown = markdown || "";
  bubble.innerHTML = renderMarkdown(markdown);
  content.appendChild(bubble);

  renderMessageFooter(content, elapsedSec);
  container.appendChild(row);
  renderFollowups(content, followups);
  scrollChatToBottom();
}

// ==================== ĐÍNH KÈM / KÉO THẢ FILE NGAY KHUNG CHAT ====================

const ALLOWED_ATTACH_EXTS = [".xlsx", ".csv", ".pdf", ".docx", ".pptx", ".md", ".txt", ".png", ".jpg", ".jpeg", ".webp"];

function initChatFileDrop() {
  const chatView = document.getElementById("view-chat");
  const overlay = document.getElementById("chatDropOverlay");
  if (!chatView || !overlay) return;
  let dragDepth = 0;

  const hasFiles = (e) => e.dataTransfer && Array.from(e.dataTransfer.types || []).includes("Files");

  chatView.addEventListener("dragenter", (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    dragDepth++;
    overlay.classList.add("active");
  });

  chatView.addEventListener("dragover", (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    e.dataTransfer.dropEffect = "copy";
  });

  chatView.addEventListener("dragleave", (e) => {
    if (!hasFiles(e)) return;
    dragDepth = Math.max(0, dragDepth - 1);
    if (dragDepth === 0) overlay.classList.remove("active");
  });

  chatView.addEventListener("drop", (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    dragDepth = 0;
    overlay.classList.remove("active");
    const file = e.dataTransfer.files && e.dataTransfer.files[0];
    if (file) uploadChatAttachment(file);
  });
}

function handleChatFileAttach(event) {
  const file = event.target.files && event.target.files[0];
  event.target.value = "";
  if (!file) return;
  uploadChatAttachment(file);
}

async function uploadChatAttachment(file) {
  if (!file || state.isSending) return;
  const lower = file.name.toLowerCase();
  const isAllowed = ALLOWED_ATTACH_EXTS.some((ext) => lower.endsWith(ext));
  if (!isAllowed) {
    showToast(`Định dạng '${file.name}' chưa được hỗ trợ. Chọn PDF, Word, Excel, PowerPoint hoặc Ảnh.`, "warn", 4500);
    return;
  }

  state.isSending = true;
  const sendBtn = document.getElementById("sendBtn");
  const attachBtn = document.getElementById("attachFileBtn");
  if (sendBtn) sendBtn.disabled = true;
  if (attachBtn) {
    attachBtn.disabled = true;
    attachBtn.classList.add("uploading");
  }

  const hero = document.getElementById("welcomeHero");
  if (hero) hero.style.display = "none";
  document.querySelectorAll("#chatMessages .followup-bar").forEach((el) => el.remove());

  const sizeKb = Math.max(1, Math.round(file.size / 1024));
  appendUserMessage(`📎 Đính kèm tài liệu: ${file.name} (${sizeKb.toLocaleString("vi-VN")} KB)`);
  const loadingRow = appendLoadingMessage(`Đang đọc & nạp '${file.name}' vào Kho Tri Thức AI...`);

  const fd = new FormData();
  fd.append("file", file);
  fd.append("note", "");

  try {
    const res = await fetch("/api/learn/upload-file", { method: "POST", body: fd });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(data.detail || `Không thể nạp file (HTTP ${res.status})`);

    if (loadingRow.isConnected) loadingRow.remove();

    const analysis = data.analysis || {};
    const memId = analysis.memory && analysis.memory.id ? ` (\`${analysis.memory.id}\`)` : "";
    const summaryText = analysis.summary ? `\n\n> **Tóm tắt AI tự học:** ${analysis.summary}` : "";
    const replyMd = `✅ **${data.message || `Đã nạp thành công '${file.name}'`}**${memId}${summaryText}\n\nBạn có thể đặt câu hỏi ngay về nội dung tài liệu này!`;

    const followups =
      Array.isArray(analysis.suggested_questions) && analysis.suggested_questions.length
        ? analysis.suggested_questions
        : [`Tóm tắt nội dung chính trong tài liệu "${file.name}"`];

    appendAssistantMessage(replyMd, [{ label: "Nạp & tự học tài liệu", summary: file.name }], followups);
    showToast(`Đã nạp '${file.name}' vào Kho Tri Thức AI`, "ok");
    loadDashboard();
  } catch (err) {
    if (loadingRow.isConnected) loadingRow.remove();
    appendAssistantMessage(`⚠️ Không thể nạp file \`${file.name}\`: ${err.message}`, [], []);
    showToast(`Lỗi nạp file: ${err.message}`, "err", 4500);
  } finally {
    state.isSending = false;
    if (sendBtn) sendBtn.disabled = false;
    if (attachBtn) {
      attachBtn.disabled = false;
      attachBtn.classList.remove("uploading");
    }
  }
}

async function resetConversation() {
  try {
    await fetch("/api/chat/reset", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ session_id: state.sessionId }),
    });
  } catch (_) {}
  state.sessionId = "kho_" + Math.random().toString(36).slice(2, 10);
  const container = document.getElementById("chatMessages");
  Array.from(container.querySelectorAll(".msg-row")).forEach((el) => el.remove());
  const hero = document.getElementById("welcomeHero");
  if (hero) {
    hero.style.display = "";
    updateWelcomeHeroGreeting();
  }
  switchView("chat");
  toggleMiniHistoryDrawer(false);
  renderChatHistoryLists();
  const input = document.getElementById("chatInput");
  if (input) input.focus();
}

// ==================== BỘ RENDER MARKDOWN & BẢNG KHO (KHÔNG CẦN CDN) ====================

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function decorateWarehouseStatus(cellHtml) {
  const rules = [
    { re: /\b(Cần nhập gấp|Lệch thiếu)\b/gi, cls: "badge-red" },
    { re: /\b(Sắp hết hàng|Sắp hết &amp; Cận date|Cận date|Tạm hoãn|Chờ duyệt)\b/gi, cls: "badge-amber" },
    { re: /\b(Hoàn thành|Đủ tồn|Đạt chuẩn|Khớp tồn|Đang làm việc)\b/gi, cls: "badge-green" },
    { re: /\b(Đang xử lý|Đang kiểm QC|Đang nhặt hàng)\b/gi, cls: "badge-blue" },
  ];
  let out = cellHtml;
  rules.forEach(({ re, cls }) => {
    out = out.replace(re, (m) => `<span class="badge ${cls}">${m}</span>`);
  });
  return out;
}

function formatInline(text) {
  let s = escapeHtml(text);
  const tokens = [];
  const stash = (html) => {
    const token = `\uE000TK_${tokens.length}\uE001`;
    tokens.push(html);
    return token;
  };
  // Mã nội dòng (giữ nguyên, không xử lý tiếp) — gắn pill badge nổi bật cho SAP T-Code / mã ngắn
  s = s.replace(/`([^`]+)`/g, (_m, code) => {
    const isCodeBadge = /^[A-Z0-9][A-Z0-9_\/-]{1,15}$/.test(code) && /[A-Z0-9]/.test(code);
    const cls = isCodeBadge ? "code-pill code-tcode" : "code-pill";
    return stash(`<code class="${cls}">${code}</code>`);
  });
  // Liên kết Markdown [Tên hiển thị](https://...)
  s = s.replace(/\[([^\]]+)\]\((https?:\/\/[^\s)]+)\)/g, (_m, lbl, url) =>
    stash(`<a href="${url}" target="_blank" rel="noopener noreferrer">${lbl} ↗</a>`)
  );
  // URL trần https://...
  s = s.replace(/(https?:\/\/[^\s<]+)/g, (url) =>
    stash(`<a href="${url}" target="_blank" rel="noopener noreferrer">Mở liên kết ↗</a>`)
  );
  s = s.replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>");
  s = s.replace(/(^|[^*\w])\*([^*\s][^*]*)\*(?!\w)/g, "$1<em>$2</em>");
  tokens.forEach((html, idx) => {
    s = s.replace(`\uE000TK_${idx}\uE001`, html);
  });
  return s;
}

const NUMERIC_CELL_RE = /^[-+−]?\(?[\d.,\s]*\d[\d.,\s]*\)?\s*(%|đ|₫|kg|m|m2|m²|t|tấn|cái|bộ|cuộn|lít|l|pcs|ea)?$/i;

function renderMarkdown(md) {
  if (!md) return "";
  const lines = md.replace(/\r\n/g, "\n").split("\n");
  let html = "";
  let i = 0;

  while (i < lines.length) {
    const line = lines[i];
    const trimmed = line.trim();

    if (!trimmed) {
      i++;
      continue;
    }

    // Khối mã ```
    if (trimmed.startsWith("```")) {
      const langLabel = trimmed.slice(3).trim().split(/\s+/)[0] || "";
      i++;
      const codeLines = [];
      while (i < lines.length && !lines[i].trim().startsWith("```")) {
        codeLines.push(lines[i]);
        i++;
      }
      i++; // bỏ qua dòng đóng ```
      html +=
        `<div class="code-block">` +
        `<div class="code-block-header">` +
        `<span class="code-lang">${escapeHtml(langLabel || "Mã")}</span>` +
        `<button type="button" class="code-copy-btn" onclick="copyCodeBlock(this)" title="Sao chép đoạn mã">${icon("copy")}<span>Sao chép</span></button>` +
        `</div>` +
        `<pre><code>${escapeHtml(codeLines.join("\n"))}</code></pre>` +
        `</div>`;
      continue;
    }

    // Bảng Markdown
    if (trimmed.includes("|") && i + 1 < lines.length && /^\s*\|?[\s:-]+\|[\s|:-]*$/.test(lines[i + 1])) {
      const parseCells = (rowStr) =>
        rowStr
          .trim()
          .replace(/^\|/, "")
          .replace(/\|$/, "")
          .split("|")
          .map((c) => c.trim());

      const headers = parseCells(lines[i]);
      i += 2; // bỏ qua dòng phân cách |---|---|
      const rows = [];
      while (i < lines.length && lines[i].trim().includes("|")) {
        rows.push(parseCells(lines[i]));
        i++;
      }
      // Cột số: mọi ô không rỗng đều là số → căn phải
      const numericCols = headers.map((_, idx) => {
        const vals = rows.map((r) => (r[idx] || "").replace(/\*\*/g, "").trim()).filter((v) => v && v !== "-");
        return vals.length > 0 && vals.every((v) => NUMERIC_CELL_RE.test(v));
      });
      const thead =
        "<thead><tr>" +
        headers.map((h, idx) => `<th${numericCols[idx] ? ' class="num"' : ""}>${formatInline(h)}</th>`).join("") +
        "</tr></thead>";
      const tbody = rows
        .map(
          (cells) =>
            "<tr>" +
            headers
              .map(
                (_, idx) =>
                  `<td${numericCols[idx] ? ' class="num"' : (cells[idx] || "").length > 36 ? ' class="wrap"' : ""}>${decorateWarehouseStatus(formatInline(cells[idx] || ""))}</td>`
              )
              .join("") +
            "</tr>"
        )
        .join("");
      html += `<div class="table-scroll"><table>${thead}<tbody>${tbody}</tbody></table></div>`;
      continue;
    }

    // Đường kẻ ngang
    if (/^(-{3,}|\*{3,}|_{3,})$/.test(trimmed)) {
      html += "<hr/>";
      i++;
      continue;
    }

    // Tiêu đề
    const hMatch = trimmed.match(/^(#{1,6})\s+(.+)$/);
    if (hMatch) {
      const level = Math.min(4, Math.max(2, hMatch[1].length + 1));
      html += `<h${level}>${formatInline(hMatch[2])}</h${level}>`;
      i++;
      continue;
    }

    // Blockquote -> Callout card
    if (trimmed.startsWith(">")) {
      const qLines = [];
      while (i < lines.length && lines[i].trim().startsWith(">")) {
        qLines.push(lines[i].trim().replace(/^>\s?/, ""));
        i++;
      }
      html += `<blockquote class="callout-card">${qLines.map((l) => decorateWarehouseStatus(formatInline(l))).join("<br/>")}</blockquote>`;
      continue;
    }

    // Danh sách không thứ tự
    if (/^[-*•]\s+/.test(trimmed)) {
      const items = [];
      while (i < lines.length && /^[-*•]\s+/.test(lines[i].trim())) {
        items.push(lines[i].trim().replace(/^[-*•]\s+/, ""));
        i++;
      }
      html += "<ul>" + items.map((it) => `<li>${decorateWarehouseStatus(formatInline(it))}</li>`).join("") + "</ul>";
      continue;
    }

    // Danh sách có thứ tự
    if (/^\d+[.)]\s+/.test(trimmed)) {
      const items = [];
      const startNum = parseInt(trimmed, 10) || 1;
      while (i < lines.length && /^\d+[.)]\s+/.test(lines[i].trim())) {
        items.push(lines[i].trim().replace(/^\d+[.)]\s+/, ""));
        i++;
      }
      html +=
        `<ol${startNum !== 1 ? ` start="${startNum}"` : ""}>` +
        items.map((it) => `<li>${decorateWarehouseStatus(formatInline(it))}</li>`).join("") +
        "</ol>";
      continue;
    }

    // Đoạn văn thường
    html += `<p>${decorateWarehouseStatus(formatInline(trimmed))}</p>`;
    i++;
  }

  return html;
}

// ==================== GIỌNG NÓI TIẾNG VIỆT (WEB SPEECH API) ====================

function initSpeechRecognition() {
  const SpeechRec = window.SpeechRecognition || window.webkitSpeechRecognition;
  const btn = document.getElementById("voiceBtn");
  if (!SpeechRec) {
    btn.style.display = "none";
    return;
  }
  const rec = new SpeechRec();
  rec.lang = "vi-VN";
  rec.interimResults = false;
  rec.maxAlternatives = 1;

  rec.onresult = (event) => {
    const transcript = event.results[0][0].transcript;
    const input = document.getElementById("chatInput");
    input.value = (input.value ? input.value + " " : "") + transcript;
    autoResizeTextarea(input);
    input.focus();
  };

  rec.onend = () => {
    state.isRecording = false;
    btn.classList.remove("recording");
  };

  rec.onerror = () => {
    state.isRecording = false;
    btn.classList.remove("recording");
  };

  state.recognition = rec;
}

function toggleVoiceInput() {
  if (!state.recognition) return;
  const btn = document.getElementById("voiceBtn");
  if (state.isRecording) {
    state.recognition.stop();
  } else {
    state.isRecording = true;
    btn.classList.add("recording");
    state.recognition.start();
  }
}

// ==================== DATA EXPLORER ====================

function renderSheetSelector() {
  const sel = document.getElementById("sheetSelector");
  const prev = sel.value;
  sel.innerHTML = "";
  state.catalog.forEach((t) => {
    const opt = document.createElement("option");
    opt.value = t.table_name;
    opt.textContent = `${t.sheet_name} (${t.row_count} dòng — ${t.source_file})`;
    sel.appendChild(opt);
  });
  if (prev && state.catalog.some((t) => t.table_name === prev)) {
    sel.value = prev;
  }
}

function debounceLoadSheet() {
  clearTimeout(state.sheetSearchTimer);
  state.sheetSearchTimer = setTimeout(loadSelectedSheet, 250);
}

async function loadSelectedSheet() {
  const sel = document.getElementById("sheetSelector");
  const tableName = sel.value;
  const wrap = document.getElementById("explorerTableWrap");
  const metaBar = document.getElementById("sheetMetaBar");

  if (!tableName) {
    wrap.innerHTML = `<p class="muted-text pad">Chưa có bảng dữ liệu nào. Hãy tải file Excel lên ở mục Nguồn dữ liệu.</p>`;
    return;
  }

  const search = document.getElementById("tableSearchInput").value.trim();
  try {
    const res = await fetch(
      `/api/data/table/${encodeURIComponent(tableName)}?search=${encodeURIComponent(search)}&limit=150`
    );
    const data = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(data.detail || `Máy chủ chưa đọc được bảng này (HTTP ${res.status}). Dữ liệu có thể đang đồng bộ — thử lại sau ít giây.`);

    metaBar.innerHTML = `Sheet <strong>${escapeHtml(data.sheet_name)}</strong> · <code>${escapeHtml(data.source_file)}</code> · Hiển thị <strong>${data.rows.length}</strong> / ${data.total_rows} dòng`;

    if (!data.rows.length) {
      wrap.innerHTML = `<p class="muted-text pad">Không tìm thấy dòng dữ liệu nào khớp từ khóa.</p>`;
      return;
    }

    const cols = data.columns || [];
    const thead = "<thead><tr>" + cols.map((c) => `<th>${escapeHtml(c.original_name)}</th>`).join("") + "</tr></thead>";

    const tbody =
      "<tbody>" +
      data.rows
        .map(
          (r) =>
            "<tr>" +
            cols
              .map((c) => {
                const rawVal = r[c.name] === null || r[c.name] === undefined ? "" : String(r[c.name]);
                if (/^https?:\/\/\S+$/i.test(rawVal.trim())) {
                  const safeUrl = escapeHtml(rawVal.trim());
                  return `<td><a href="${safeUrl}" target="_blank" rel="noopener noreferrer">Mở file / ảnh ↗</a></td>`;
                }
                return `<td${rawVal.length > 40 ? ' class="wrap"' : ""}>${decorateWarehouseStatus(escapeHtml(rawVal))}</td>`;
              })
              .join("") +
            "</tr>"
        )
        .join("") +
      "</tbody>";

    wrap.innerHTML = `<table class="data-table">${thead}${tbody}</table>`;
  } catch (err) {
    wrap.innerHTML = `<p class="muted-text pad">Lỗi: ${escapeHtml(err.message)}</p>`;
  }
}

function askAiAboutCurrentSheet() {
  const sel = document.getElementById("sheetSelector");
  const meta = state.catalog.find((t) => t.table_name === sel.value);
  if (!meta) return;
  switchView("chat");
  sendPrompt(`Phân tích tổng quan dữ liệu trong Sheet "${meta.sheet_name}" và chỉ ra các điểm đáng chú ý hoặc cần xử lý.`);
}

// ==================== QUẢN LÝ FILE EXCEL & GOOGLE SHEETS ====================

function renderGoogleSheetsList() {
  const box = document.getElementById("connectedGsheetsList");
  if (!box) return;
  if (!state.googleSheets.length) {
    box.innerHTML = `<p class="muted-text">Chưa có Google Sheets nào được liên kết.</p>`;
    return;
  }
  box.innerHTML = state.googleSheets
    .map(
      (g) => `
      <div class="file-item">
        <div class="file-main">
          <span class="file-icon green">${icon("sheet")}</span>
          <div>
            <strong>${escapeHtml(g.label || g.sheet_id)}</strong>
            <div class="muted-text">ID: <code>${escapeHtml(g.sheet_id.slice(0, 18))}…</code>${g.last_synced_at ? " · Đồng bộ: " + escapeHtml(g.last_synced_at) : ""}</div>
          </div>
        </div>
        <div class="file-actions">
          <a class="btn btn-outline btn-sm" href="${escapeHtml(g.url)}" target="_blank" rel="noopener">${icon("link")} Mở</a>
          <button class="btn-danger-sm" onclick="removeGoogleSheet('${escapeHtml(g.sheet_id)}')">Gỡ</button>
        </div>
      </div>
    `
    )
    .join("");
}

async function syncAllGoogleSheets() {
  const btn = document.getElementById("syncAllGsheetsBtn");
  const msgEl = document.getElementById("gsheetStatusMsg");
  if (btn) btn.disabled = true;
  setStatus(msgEl, "info", "Đang đồng bộ song song toàn bộ các Google Sheets kho...");
  try {
    const res = await fetch("/api/data/sync-all-google-sheets", { method: "POST" });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Lỗi đồng bộ");
    setStatus(msgEl, "ok", `✓ ${data.message}`);
    await loadDashboard();
  } catch (err) {
    setStatus(msgEl, "err", err.message);
  } finally {
    if (btn) btn.disabled = false;
  }
}

async function removeGoogleSheet(sheetId) {
  if (!confirm("Bạn có chắc muốn gỡ Google Sheets này khỏi danh sách đồng bộ tự động?")) return;
  await fetch("/api/data/google-sheets/remove", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ sheet_id: sheetId }),
  });
  await loadDashboard();
}

function renderFilesList() {
  const container = document.getElementById("activeFilesList");
  if (!state.files.length) {
    container.innerHTML = `<p class="muted-text">Chưa có file dữ liệu nào.</p>`;
    return;
  }

  container.innerHTML = state.files
    .map((f) => {
      const sheetsSummary = (f.sheets || [])
        .map((s) => `${s.sheet_name.split(" — ")[0]} (${s.row_count} dòng)`)
        .join(" · ");
      const actionRight = f.sheet_url
        ? `<a class="btn btn-outline btn-sm" href="${escapeHtml(f.sheet_url)}" target="_blank" rel="noopener">${icon("link")} Google Sheets</a>`
        : `<button class="btn-danger-sm" onclick="deleteExcelFile('${escapeHtml(f.filename)}')">${icon("trash")} Xóa</button>`;
      return `
        <div class="file-item">
          <div class="file-main">
            <span class="file-icon ${f.is_google_sheet ? "green" : "blue"}">${icon(f.is_google_sheet ? "globe" : "sheet")}</span>
            <div>
              <strong>${escapeHtml(f.display_name || f.filename)}</strong>
              <div class="muted-text">${f.size_kb} KB · Cập nhật: ${escapeHtml(f.modified_at)}</div>
              <div class="muted-text" title="${escapeHtml(sheetsSummary)}">Sheet: ${escapeHtml(sheetsSummary || "Không có")}</div>
            </div>
          </div>
          <div class="file-actions">
            <a class="btn btn-outline btn-sm" href="/api/data/download/${encodeURIComponent(f.filename)}" download>${icon("download")} .xlsx</a>
            ${actionRight}
          </div>
        </div>
      `;
    })
    .join("");
}

async function handleExcelFileSelected(event) {
  const file = event.target.files[0];
  if (!file) return;
  const msgEl = document.getElementById("uploadStatusMsg");
  const replaceExisting = document.getElementById("replaceExistingCheckbox").checked;

  setStatus(msgEl, "info", `Đang tải lên và phân tích cấu trúc '${file.name}'...`);

  const formData = new FormData();
  formData.append("file", file);
  formData.append("replace_existing", replaceExisting ? "true" : "false");

  try {
    const res = await fetch("/api/data/upload-excel", {
      method: "POST",
      body: formData,
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Tải file thất bại");

    setStatus(msgEl, "ok", `✓ ${data.message} (Đã nạp ${data.reload.tables_count} Sheet)`);
    event.target.value = "";
    await loadDashboard();
  } catch (err) {
    setStatus(msgEl, "err", err.message);
  }
}

async function deleteExcelFile(filename) {
  if (!confirm(`Bạn có chắc muốn xóa file '${filename}' khỏi bộ nhớ kho?`)) return;
  await fetch(`/api/data/files/${encodeURIComponent(filename)}`, { method: "DELETE" });
  await loadDashboard();
}

async function restoreSampleData() {
  await fetch("/api/data/reset-sample", { method: "POST" });
  await loadDashboard();
}

async function syncGoogleSheet() {
  const url = document.getElementById("gsheetUrlInput").value.trim();
  const labelEl = document.getElementById("gsheetLabelInput");
  const label = labelEl ? labelEl.value.trim() : "";
  const autoMin = parseInt(document.getElementById("autoSyncSelect").value, 10) || 0;
  const msgEl = document.getElementById("gsheetStatusMsg");
  const btn = document.getElementById("syncGsheetBtn");

  if (!url) {
    setStatus(msgEl, "warn", "Vui lòng dán đường dẫn Google Sheets cần thêm.");
    return;
  }

  btn.disabled = true;
  setStatus(msgEl, "info", "Đang kết nối và tải các Sheet từ Google Sheets...");

  try {
    const res = await fetch("/api/data/sync-google-sheet", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ sheet_url: url, label: label, auto_sync_minutes: autoMin }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Không thể đồng bộ");

    setStatus(msgEl, "ok", `✓ ${data.message}`);
    document.getElementById("gsheetUrlInput").value = "";
    if (labelEl) labelEl.value = "";
    await loadDashboard();
  } catch (err) {
    setStatus(msgEl, "err", err.message);
  } finally {
    btn.disabled = false;
  }
}

// ==================== QUẢN LÝ TÀI LIỆU QUY TRÌNH (SOP) ====================

function renderSopList() {
  const container = document.getElementById("sopListContainer");
  if (!state.sops.length) {
    container.innerHTML = `<p class="muted-text">Chưa có tài liệu quy trình nào.</p>`;
    return;
  }

  container.innerHTML = state.sops
    .map((d) => {
      const activeCls = state.currentSop && state.currentSop.filename === d.filename ? "active" : "";
      return `
        <div class="sop-item ${activeCls}" onclick="openSopDocument('${escapeHtml(d.filename)}')">
          <div class="file-main">
            <span class="file-icon">${icon("file")}</span>
            <div>
              <strong>${escapeHtml(d.title)}</strong>
              <div class="muted-text">${escapeHtml(d.filename)} · ${d.sections_count} mục</div>
            </div>
          </div>
          <button class="btn-danger-sm" title="Xóa" onclick="event.stopPropagation(); deleteSop('${escapeHtml(d.filename)}')">${icon("trash")}</button>
        </div>
      `;
    })
    .join("");
}

async function openSopDocument(filename) {
  try {
    const res = await fetch(`/api/sops/${encodeURIComponent(filename)}`);
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Không đọc được quy trình");

    state.currentSop = data;
    document.getElementById("sopReaderTitle").textContent = data.title;
    document.getElementById("sopReaderBody").innerHTML = renderMarkdown(data.content);
    document.getElementById("askAiSopBtn").style.display = "inline-flex";
    renderSopList();
  } catch (err) {
    alert(err.message);
  }
}

function askAiCurrentSop() {
  if (!state.currentSop) return;
  switchView("chat");
  sendPrompt(`Tóm tắt các bước quan trọng, lưu ý bắt buộc và đầu mối nhân sự phụ trách trong tài liệu "${state.currentSop.title}".`);
}

async function createNewSop() {
  const titleEl = document.getElementById("newSopTitle");
  const contentEl = document.getElementById("newSopContent");
  const title = titleEl.value.trim();
  const content = contentEl.value.trim();
  if (!title || !content) {
    alert("Vui lòng nhập đầy đủ tiêu đề và nội dung quy trình.");
    return;
  }

  const res = await fetch("/api/sops", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ title, content }),
  });
  const data = await res.json();
  if (res.ok) {
    titleEl.value = "";
    contentEl.value = "";
    await loadDashboard();
    openSopDocument(data.filename);
  } else {
    alert(data.detail || "Lỗi lưu quy trình");
  }
}

async function uploadSopFile(event) {
  const file = event.target.files[0];
  if (!file) return;
  const formData = new FormData();
  formData.append("file", file);
  const res = await fetch("/api/sops/upload", { method: "POST", body: formData });
  const data = await res.json();
  event.target.value = "";
  if (res.ok) {
    await loadDashboard();
    openSopDocument(data.filename);
  } else {
    alert(data.detail || "Lỗi tải tài liệu SOP");
  }
}

async function deleteSop(filename) {
  if (!confirm(`Xóa tài liệu quy trình '${filename}'?`)) return;
  await fetch(`/api/sops/${encodeURIComponent(filename)}`, { method: "DELETE" });
  if (state.currentSop && state.currentSop.filename === filename) {
    state.currentSop = null;
    document.getElementById("sopReaderTitle").textContent = "Chọn một tài liệu để xem";
    document.getElementById("sopReaderBody").innerHTML = `<p class="muted-text">Đã xóa tài liệu.</p>`;
    document.getElementById("askAiSopBtn").style.display = "none";
  }
  await loadDashboard();
}

// ==================== THƯ MỤC MẠNG LAN (172.18.100.60) ====================

async function loadLanFoldersUi() {
  const listEl = document.getElementById("lanFoldersList");
  if (!listEl) return;
  try {
    const res = await fetch("/api/data/lan-folders");
    const data = await res.json();
    const folders = data.folders || [];
    const availFiles = data.available_files || [];

    if (!folders.length) {
      listEl.innerHTML = `<p class="muted-text">Chưa gắn thư mục mạng LAN nào.</p>`;
      return;
    }

    listEl.innerHTML = folders
      .map(
        (f) => `
        <div class="file-item">
          <div class="file-main">
            <span class="file-icon">${icon("server")}</span>
            <div>
              <strong>${escapeHtml(f.label || f.path)}</strong>
              <div class="muted-text"><code>${escapeHtml(f.path)}</code></div>
              <div class="muted-text">Tìm thấy ${availFiles.length} file Excel trong thư mục con</div>
            </div>
          </div>
          <button class="btn-danger-sm" onclick="removeLanFolderFromUi(${JSON.stringify(f.path).replace(/"/g, "&quot;")})">Gỡ</button>
        </div>
      `
      )
      .join("");
  } catch (err) {
    console.error("Lỗi nạp danh sách LAN:", err);
  }
}

async function addLanFolderFromUi() {
  const inp = document.getElementById("lanFolderInput");
  const msgEl = document.getElementById("lanStatusMsg");
  const rawPath = inp.value.trim();
  if (!rawPath) return;

  setStatus(msgEl, "info", "Đang kết nối và đồng bộ thư mục mạng LAN...");

  try {
    const res = await fetch("/api/data/lan-folders", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ path: rawPath, recent_only: true }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Không truy cập được thư mục LAN");

    inp.value = "";
    setStatus(msgEl, "ok", "✓ " + data.message);
    await loadLanFoldersUi();
    await loadDashboard();
  } catch (err) {
    setStatus(msgEl, "err", err.message);
  }
}

async function removeLanFolderFromUi(folderPath) {
  if (!confirm(`Gỡ đồng bộ thư mục mạng LAN:\n${folderPath}?`)) return;
  await fetch("/api/data/lan-folders/remove", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ path: folderPath }),
  });
  await loadLanFoldersUi();
  await loadDashboard();
}

async function syncLanFoldersNow() {
  const msgEl = document.getElementById("lanStatusMsg");
  setStatus(msgEl, "info", "Đang quét và đồng bộ các file Excel mới nhất từ mạng LAN...");
  try {
    const res = await fetch("/api/data/lan-sync", { method: "POST" });
    const data = await res.json();
    setStatus(msgEl, "ok", "✓ " + (data.message || "Đã đồng bộ xong!"));
    await loadLanFoldersUi();
    await loadDashboard();
  } catch (err) {
    setStatus(msgEl, "err", err.message);
  }
}

// ==================== CẤU HÌNH & KIỂM TRA SAP GUI ====================

async function loadSapSettings() {
  try {
    const res = await fetch("/api/sap/config");
    const cfg = await res.json();

    const banner = document.getElementById("sapInstalledBanner");
    if (cfg.saplogon_installed) {
      banner.innerHTML = `<span class="text-ok">●</span> Đã tìm thấy SAP GUI: <code>${escapeHtml(cfg.saplogon_path)}</code>`;
    } else {
      banner.innerHTML = `<span style="color:var(--amber)">●</span> Không tìm thấy <code>saplogon.exe</code> ở đường dẫn mặc định trên máy này.`;
    }

    document.getElementById("sapConnName").value = cfg.connection_name || "";
    document.getElementById("sapClient").value = cfg.client || "";
    document.getElementById("sapLanguage").value = cfg.language || "EN";
    document.getElementById("sapDateFormat").value = cfg.date_format || "DD.MM.YYYY";
    document.getElementById("sapUsername").value = cfg.username || "";
    document.getElementById("sapPassword").value = "";
    document.getElementById("sapDefaultPlant").value = cfg.default_plant || "";
    document.getElementById("sapDefaultSloc").value = cfg.default_sloc || "";
    document.getElementById("sapAutoLoginCheck").checked = cfg.auto_login !== false;
    document.getElementById("sapExtraTcodes").value = (cfg.extra_allowed_tcodes || ["ZMM07"]).join(", ");

    document.getElementById("sapPwdStatusText").innerHTML = cfg.has_password
      ? "Mật khẩu: <strong class='text-ok'>Đã mã hóa & lưu an toàn trên máy (DPAPI)</strong>"
      : "Mật khẩu: <strong>Chưa lưu</strong>";

    const chipsBox = document.getElementById("sapDiscoveredChips");
    const conns = cfg.discovered_connections || [];
    if (conns.length > 0) {
      chipsBox.innerHTML =
        `<span class="muted-text">Tìm thấy trên máy (bấm để chọn):</span>` +
        conns
          .map(
            (c) =>
              `<button type="button" class="followup-chip" onclick="document.getElementById('sapConnName').value='${escapeHtml(c.name)}'">${escapeHtml(c.name)} ${c.system_id ? "(" + escapeHtml(c.system_id) + ")" : ""}</button>`
          )
          .join("");
    } else {
      chipsBox.innerHTML = `<span class="muted-text">Gợi ý: mở SAP Logon để xem chính xác tên dòng kết nối rồi điền vào ô trên.</span>`;
    }

    const allowed = cfg.allowed_tcodes || {};
    const listBox = document.getElementById("sapAllowedTcodesList");
    listBox.innerHTML = Object.entries(allowed)
      .map(
        ([tc, desc]) => `
        <div class="file-item tcode-item">
          <div class="file-main"><div><strong>${escapeHtml(tc)}</strong> <span class="tcode-desc">— ${escapeHtml(desc)}</span></div></div>
          <button class="btn btn-ghost btn-sm" onclick="document.getElementById('sapInspectInput').value='${escapeHtml(tc)}'">Chọn</button>
        </div>`
      )
      .join("");
  } catch (err) {
    console.error("Lỗi nạp cấu hình SAP:", err);
  }
}

async function saveSapSettings() {
  const msgEl = document.getElementById("sapStatusMsg");
  setStatus(msgEl, "info", "Đang mã hóa thông tin và lưu cấu hình SAP...");

  const payload = {
    auto_login: document.getElementById("sapAutoLoginCheck").checked,
    connection_name: document.getElementById("sapConnName").value.trim(),
    client: document.getElementById("sapClient").value.trim(),
    language: document.getElementById("sapLanguage").value.trim() || "EN",
    date_format: document.getElementById("sapDateFormat").value,
    username: document.getElementById("sapUsername").value.trim(),
    default_plant: document.getElementById("sapDefaultPlant").value.trim(),
    default_sloc: document.getElementById("sapDefaultSloc").value.trim(),
    extra_allowed_tcodes: document.getElementById("sapExtraTcodes").value.trim(),
  };
  const pwd = document.getElementById("sapPassword").value;
  if (pwd.trim()) {
    payload.password = pwd.trim();
  }

  try {
    const res = await fetch("/api/sap/config", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Lỗi lưu cấu hình SAP");

    setStatus(msgEl, "ok", "✓ " + data.message);
    await loadSapSettings();
  } catch (err) {
    setStatus(msgEl, "err", err.message);
  }
}

async function testSapConnectionNow() {
  await saveSapSettings();
  const msgEl = document.getElementById("sapStatusMsg");
  setStatus(msgEl, "info", "Đang kết nối / mở SAP Logon và kiểm tra phiên đăng nhập...");

  try {
    const res = await fetch("/api/sap/test", { method: "POST" });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Kết nối thất bại");
    setStatus(msgEl, "ok", "✓ " + data.message);
  } catch (err) {
    setStatus(msgEl, "err", err.message);
  }
}

async function inspectSapTcodeFromUi() {
  const tc = document.getElementById("sapInspectInput").value.trim();
  const box = document.getElementById("sapInspectResult");
  if (!tc) return;

  box.innerHTML = `<div class="loading-line"><div class="typing-dots"><span></span><span></span><span></span></div><span>Đang mở màn hình <strong>${escapeHtml(tc.toUpperCase())}</strong> trên SAP GUI...</span></div>`;
  try {
    const res = await fetch("/api/sap/inspect", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ tcode: tc }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Không đọc được màn hình T-Code");

    const rows = (data.fields || [])
      .map(
        (f) =>
          `<tr><td><code>${escapeHtml(f.name)}</code></td><td>${escapeHtml(f.label)}</td><td>${escapeHtml(f.current_value)}</td></tr>`
      )
      .join("");
    box.innerHTML = `
      <div class="sheet-meta-bar"><strong>${escapeHtml(data.screen_title)}</strong> · ${data.fields_count} ô nhập</div>
      <table class="data-table">
        <thead><tr><th>Tên trường SAP</th><th>Nhãn hiển thị</th><th>Giá trị mặc định</th></tr></thead>
        <tbody>${rows || "<tr><td colspan='3'>Không có ô nhập liệu nào</td></tr>"}</tbody>
      </table>
    `;
  } catch (err) {
    box.innerHTML = `<p class="status-feedback is-err">${escapeHtml(err.message)}</p>`;
  }
}

function askAiRunTcode() {
  const tc = document.getElementById("sapInspectInput").value.trim().toUpperCase() || "ZMM07";
  switchView("chat");
  sendPrompt(`Vào SAP kiểm tra màn hình và chạy mã lệnh ${tc} để lấy dữ liệu kho mới nhất cho tôi.`);
}

// ==================== CẤU HÌNH AI ====================

function openSettingsModal() {
  const msg = document.getElementById("settingsStatusMsg");
  msg.textContent = "";
  msg.className = "status-feedback";
  document.getElementById("settingsModal").style.display = "flex";
  toggleSidebar(false);
}

function closeSettingsModal() {
  document.getElementById("settingsModal").style.display = "none";
}

document.addEventListener("keydown", (e) => {
  if (e.key === "Escape") {
    const m = document.getElementById("settingsModal");
    if (m && m.style.display !== "none") closeSettingsModal();
  }
});

function toggleApiKeyVisibility() {
  const inp = document.getElementById("apiKeyInput");
  inp.type = inp.type === "password" ? "text" : "password";
}

async function handleQuickModelChange(newModel) {
  await fetch("/api/settings", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ model: newModel }),
  });
  document.getElementById("settingsModelSelect").value = newModel;
  const badgeText = document.querySelector("#aiModeBadge.status-ok .status-text");
  if (badgeText) badgeText.textContent = `Đang hoạt động · ${modelDisplayName(newModel)}`;
  const heroModelSpan = document.querySelector("#heroModelBadge span");
  if (heroModelSpan) heroModelSpan.textContent = modelDisplayName(newModel);
}

async function saveAiSettings() {
  const keyInput = document.getElementById("apiKeyInput");
  const model = document.getElementById("settingsModelSelect").value;
  const msgEl = document.getElementById("settingsStatusMsg");

  const payload = { model };
  if (keyInput.value.trim()) {
    payload.api_key = keyInput.value.trim();
  }

  try {
    const res = await fetch("/api/settings", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Lỗi lưu cấu hình");

    keyInput.value = "";
    setStatus(msgEl, "ok", "✓ Đã lưu cấu hình AI thành công!");
    await loadDashboard();
    setTimeout(closeSettingsModal, 700);
  } catch (err) {
    setStatus(msgEl, "err", err.message);
  }
}

// ==================== NẠP DATA MỚI CHO AI TỰ HỌC & TRÍ NHỚ AI_TriThuc ====================

function renderLearnAnalysisResult(analysis) {
  const box = document.getElementById("learnResultBox");
  if (!box || !analysis) return;
  const qs = analysis.suggested_questions || [];
  const memId = analysis.memory ? analysis.memory.id : "";
  const qsHtml = qs.length
    ? `<div style="margin-top:8px; display:flex; flex-wrap:wrap; gap:6px;">` +
      qs
        .map(
          (q) =>
            `<button type="button" class="followup-chip" onclick="quickAskFromSidebar(${JSON.stringify(q).replace(/"/g, "&quot;")})">↳ ${escapeHtml(q)}</button>`
        )
        .join("") +
      `</div>`
    : "";
  box.style.display = "block";
  box.innerHTML = `
    <div class="learn-result-title">🧠 AI đã tự hiểu nguồn dữ liệu mới ${memId ? `<code>${escapeHtml(memId)}</code>` : ""}:</div>
    <div class="learn-result-summary">${escapeHtml(analysis.summary || "")}</div>
    ${qsHtml}
  `;
}

async function submitLearnGoogleSheet() {
  const urlEl = document.getElementById("learnSheetUrl");
  const noteEl = document.getElementById("learnSheetNote");
  const btn = document.getElementById("learnSheetBtn");
  const msgEl = document.getElementById("learnStatusMsg");
  const url = (urlEl?.value || "").trim();
  const note = (noteEl?.value || "").trim();
  if (!url) {
    setStatus(msgEl, "warn", "Vui lòng dán đường dẫn Google Sheets mới.");
    return;
  }
  btn.disabled = true;
  setStatus(msgEl, "info", "⏳ Đang tải Google Sheet, lưu trữ SQLite và để AI tự đọc hiểu cấu trúc bảng...");
  try {
    const res = await fetch("/api/learn/google-sheet", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ sheet_url: url, label: note, note: note }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Không thể nạp Google Sheet");
    setStatus(msgEl, "ok", "✓ " + data.message);
    urlEl.value = "";
    if (noteEl) noteEl.value = "";
    renderLearnAnalysisResult(data.analysis);
    await loadDashboard();
    await loadMemoriesUi();
  } catch (err) {
    setStatus(msgEl, "err", err.message);
  } finally {
    btn.disabled = false;
  }
}

async function handleLearnFileSelected(event) {
  const file = event.target.files[0];
  if (!file) return;
  const noteEl = document.getElementById("learnSheetNote");
  const msgEl = document.getElementById("learnStatusMsg");
  setStatus(msgEl, "info", `⏳ Đang lưu '${file.name}' và để AI tự đọc hiểu nội dung...`);
  const fd = new FormData();
  fd.append("file", file);
  fd.append("note", (noteEl?.value || "").trim());
  try {
    const res = await fetch("/api/learn/upload-file", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Lỗi nạp file");
    setStatus(msgEl, "ok", "✓ " + data.message);
    event.target.value = "";
    renderLearnAnalysisResult(data.analysis);
    await loadDashboard();
    await loadMemoriesUi();
  } catch (err) {
    setStatus(msgEl, "err", err.message);
  }
}

async function loadMemoriesUi() {
  const box = document.getElementById("memoryListContainer");
  const cntEl = document.getElementById("memoryCountBadge");
  if (!box) return;
  try {
    const res = await fetch("/api/memory");
    const data = await res.json();
    const list = data.memories || [];
    if (cntEl) cntEl.textContent = `${list.length} mục đã nhớ`;
    if (!list.length) {
      box.innerHTML = `<p class="muted-text">Chưa có kiến thức nào. Dạy AI ngay trong khung chat (VD: "Ghi nhớ: ...") hoặc thả file vào khung trên!</p>`;
      return;
    }
    box.innerHTML = list
      .slice()
      .reverse()
      .map(
        (m) => `
        <div class="file-item">
          <div class="file-main">
            <div><strong>[${escapeHtml(m.phan_loai || "Ghi nhớ")}]</strong> ${escapeHtml(m.noi_dung || "")}</div>
            <div class="muted-text"><code>${escapeHtml(m.id || "")}</code> · ${escapeHtml(m.thoi_gian || "")} · ${m.synced_to_sheet ? "✅ Đã ghi Sheet AI_TriThuc" : "⏳ Đã lưu cục bộ"}</div>
          </div>
          <button class="btn-danger-sm" onclick="deleteMemoryFromUi('${escapeHtml(m.id)}')">Xóa</button>
        </div>`
      )
      .join("");
  } catch (err) {
    console.error("Lỗi tải trí nhớ AI:", err);
  }
}

async function addQuickMemoryFromUi() {
  const inp = document.getElementById("quickMemoryInput");
  const msgEl = document.getElementById("learnStatusMsg");
  const fact = (inp?.value || "").trim();
  if (!fact) return;
  setStatus(msgEl, "info", "⏳ Đang lưu kiến thức vào bộ nhớ & Google Sheet AI_TriThuc...");
  try {
    const res = await fetch("/api/memory", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ fact }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Lỗi lưu kiến thức");
    inp.value = "";
    setStatus(msgEl, "ok", `✓ Đã ghi nhớ (${data.record?.id || ""})`);
    await loadMemoriesUi();
  } catch (err) {
    setStatus(msgEl, "err", err.message);
  }
}

async function deleteMemoryFromUi(memId) {
  await fetch(`/api/memory/${encodeURIComponent(memId)}`, { method: "DELETE" });
  await loadMemoriesUi();
}

async function syncMemoriesNow() {
  const msgEl = document.getElementById("learnStatusMsg");
  setStatus(msgEl, "info", "⏳ Đang đồng bộ 2 chiều với tab AI_TriThuc trên Google Sheet...");
  try {
    const res = await fetch("/api/memory/sync", { method: "POST" });
    const data = await res.json();
    const pushed = data.pushed_to_sheet || {};
    setStatus(msgEl, "ok", `✓ Đã đồng bộ (nhận ${data.pulled_from_sheet || 0} từ Sheet · đẩy ${pushed.synced || 0}/${pushed.pending || 0} lên Sheet)`);
    await loadMemoriesUi();
  } catch (err) {
    setStatus(msgEl, "err", err.message);
  }
}
