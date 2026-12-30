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
  lastWsRefreshAt: 0,
  chatSessions: [],
  historySearchTimer: null,
  historyQuery: "",
  updateInfo: null,
  updateDismissedVersion: "",
  updateCheckTimer: null,
  lastUpdateCheckAt: 0,
  skills: [],
  activeSkillSlug: null,
  isViewerOnly: false,
  timelineSuggestTimer: null,
  timelineLastParams: null,
  mediaViewer: {
    open: false,
    gallery: [],
    index: 0,
    scale: 1,
    rotate: 0,
    tx: 0,
    ty: 0,
    dragging: false,
    dragStartX: 0,
    dragStartY: 0,
  },
};

const MASCOT_SRC = "/static/mascot_logo.png";

document.addEventListener("DOMContentLoaded", () => {
  initTheme();
  initMediaViewer();
  if (initStandaloneViewerMode()) {
    return;
  }
  initMiniMode();
  updateWelcomeHeroGreeting();
  loadDashboard();
  initSpeechRecognition();
  initChatFileDrop();
  initWorkspaceContext();
  loadChatHistory("");
  initUpdateChecker();
  loadSkills();
  loadDailyBriefing();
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
    if (state.workspaceContextEnabled && !state.isSending && document.visibilityState === "visible") {
      refreshWorkspaceContext(false);
    }
  }, 10000);

  const onFocusRefresh = () => {
    if (!state.workspaceContextEnabled || state.isSending) return;
    if (Date.now() - (state.lastWsRefreshAt || 0) < 2000) return;
    refreshWorkspaceContext(false);
  };

  window.addEventListener("focus", onFocusRefresh);
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "visible") onFocusRefresh();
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
  state.lastWsRefreshAt = Date.now();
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
        const traces = meta.tool_traces || meta.traces || [];
        const elapsed =
          meta.elapsed_sec != null
            ? meta.elapsed_sec
            : meta.elapsed_ms != null
              ? +(meta.elapsed_ms / 1000).toFixed(2)
              : null;
        appendAssistantMessage(m.content || "", traces, meta.suggested_followups || [], elapsed);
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
  // Kiểm tra tự động mỗi 2 phút + khi quay lại cửa sổ (throttle 60 giây)
  state.updateCheckTimer = setInterval(() => checkSystemUpdate(false), 2 * 60 * 1000);
  window.addEventListener("focus", () => {
    if (Date.now() - (state.lastUpdateCheckAt || 0) >= 60 * 1000) {
      checkSystemUpdate(false);
    }
  });
}

async function checkSystemUpdate(manual = false) {
  state.lastUpdateCheckAt = Date.now();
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

    if (data.ok === false) {
      showToast(data.message || "Không thể tự động cập nhật ở chế độ hiện tại.", "warn", 5000);
      if (btn) {
        btn.disabled = false;
        btn.textContent = "Cập nhật ngay";
      }
      return;
    }

    showToast(data.message || "Đang khởi động trình cập nhật KhoAI...", "ok", 6000);

    if (data.restarting || data.reload_after_ms) {
      // Xóa cache PWA / Service Worker để đảm bảo nạp đúng bản mới trên Mobile & APK
      try {
        if ("caches" in window) {
          const keys = await caches.keys();
          await Promise.all(keys.map((k) => caches.delete(k)));
        }
        if (navigator.serviceWorker && navigator.serviceWorker.getRegistrations) {
          const regs = await navigator.serviceWorker.getRegistrations();
          regs.forEach((r) => {
            try {
              r.update();
            } catch (_) {}
          });
        }
      } catch (_) {}

      const initialDelay = Number(data.reload_after_ms) || 3500;
      setTimeout(async () => {
        for (let attempt = 0; attempt < 8; attempt++) {
          try {
            const hRes = await fetch(`/api/health?_t=${Date.now()}`, { cache: "no-store" });
            if (hRes.ok) {
              window.location.reload();
              return;
            }
          } catch (_) {}
          await new Promise((r) => setTimeout(r, 1200));
        }
        window.location.reload();
      }, initialDelay);
    } else if (btn) {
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

// ==================== KHOAI PRO SKILLS & GITHUB SKILL INSTALLER ====================

async function loadSkills() {
  try {
    const res = await fetch("/api/skills");
    if (!res.ok) return;
    const data = await res.json();
    state.skills = Array.isArray(data.skills) ? data.skills : [];
    renderSkillPickerList();
    renderActiveSkillChip();
  } catch (_) {}
}

function toggleSkillPicker(forceOpen) {
  const pop = document.getElementById("skillPickerPopover");
  const btn = document.getElementById("skillPickerBtn");
  if (!pop) return;
  const currentlyOpen = pop.style.display !== "none";
  const nextOpen = typeof forceOpen === "boolean" ? forceOpen : !currentlyOpen;
  pop.style.display = nextOpen ? "flex" : "none";
  if (btn) btn.classList.toggle("is-open", nextOpen);
  if (nextOpen && !state.skills.length) {
    loadSkills();
  }
}

document.addEventListener("click", (e) => {
  const pop = document.getElementById("skillPickerPopover");
  const btn = document.getElementById("skillPickerBtn");
  if (!pop || pop.style.display === "none") return;
  if (!pop.contains(e.target) && (!btn || !btn.contains(e.target))) {
    toggleSkillPicker(false);
  }
});

function renderSkillPickerList() {
  const box = document.getElementById("skillPickerList");
  if (!box) return;
  const list = state.skills || [];
  if (!list.length) {
    box.innerHTML = `<div class="history-empty">Chưa có Skill nào được nạp.</div>`;
    return;
  }
  box.innerHTML = list
    .map((sk) => {
      const slug = escapeHtml(sk.slug || "");
      const iconTxt = escapeHtml(sk.icon || "⚡");
      const name = escapeHtml(sk.name || sk.slug || "Skill");
      const slash = escapeHtml(sk.slash || "");
      const desc = escapeHtml(sk.description || "");
      const activeCls = state.activeSkillSlug === sk.slug ? " active" : "";
      const isCustom = sk.source && sk.source !== "builtin";
      const delBtn = isCustom
        ? `<button type="button" class="history-del-btn" style="opacity:0.8" onclick="event.stopPropagation(); deleteCustomSkill('${slug}')" title="Gỡ Skill">${icon("trash")}</button>`
        : "";
      return `
        <div class="skill-item${activeCls}" onclick="selectSkill('${slug}')">
          <span class="skill-item-icon">${iconTxt}</span>
          <div class="skill-item-body">
            <div class="skill-item-top">
              <strong>${name}</strong>
              ${slash ? `<code class="code-pill code-tcode">${slash}</code>` : ""}
            </div>
            <div class="skill-item-desc">${desc}</div>
          </div>
          ${delBtn}
        </div>`;
    })
    .join("");
}

function selectSkill(slug) {
  state.activeSkillSlug = slug || null;
  renderActiveSkillChip();
  renderSkillPickerList();
  toggleSkillPicker(false);
  const inp = document.getElementById("chatInput");
  if (inp) inp.focus();
}

function clearActiveSkill() {
  state.activeSkillSlug = null;
  renderActiveSkillChip();
  renderSkillPickerList();
}

function renderActiveSkillChip() {
  const chip = document.getElementById("activeSkillChip");
  const btn = document.getElementById("skillPickerBtn");
  if (!chip) return;
  const sk = (state.skills || []).find((s) => s.slug === state.activeSkillSlug);
  if (btn) btn.classList.toggle("has-skill", !!sk);
  if (!sk) {
    chip.style.display = "none";
    chip.innerHTML = "";
    return;
  }
  chip.style.display = "inline-flex";
  chip.innerHTML = `
    <span class="active-skill-label">${escapeHtml(sk.icon || "⚡")} <strong>${escapeHtml(sk.name)}</strong>${sk.slash ? ` <code>${escapeHtml(sk.slash)}</code>` : ""}</span>
    <button type="button" class="active-skill-clear" onclick="clearActiveSkill()" title="Bỏ chọn Skill" aria-label="Bỏ chọn Skill">${icon("x")}</button>`;
}

async function installGithubSkill() {
  const inp = document.getElementById("githubSkillUrlInput");
  const btn = document.getElementById("installGithubSkillBtn");
  const url = (inp?.value || "").trim();
  if (!url) {
    showToast("Vui lòng dán đường dẫn GitHub SKILL.md", "warn");
    return;
  }
  if (btn) {
    btn.disabled = true;
    btn.textContent = "Đang cài...";
  }
  try {
    const res = await fetch("/api/skills/install-github", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ url, name: "" }),
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(data.detail || `Không thể cài Skill (HTTP ${res.status})`);
    if (inp) inp.value = "";
    showToast(data.message || `Đã cài Skill từ GitHub thành công!`, "ok");
    await loadSkills();
    if (data.skill && data.skill.slug) {
      selectSkill(data.skill.slug);
    }
  } catch (err) {
    showToast(`Lỗi cài Skill: ${err.message}`, "err", 4500);
  } finally {
    if (btn) {
      btn.disabled = false;
      btn.textContent = "Cài";
    }
  }
}

async function deleteCustomSkill(slug) {
  if (!slug) return;
  try {
    const res = await fetch(`/api/skills/${encodeURIComponent(slug)}`, { method: "DELETE" });
    if (!res.ok) return;
    if (state.activeSkillSlug === slug) state.activeSkillSlug = null;
    await loadSkills();
    showToast("Đã gỡ Skill khỏi danh sách", "info", 2400);
  } catch (_) {}
}

// ==================== BẢN TIN NHANH KHO HÀNG NGÀY (DAILY BRIEFING) ====================

async function loadDailyBriefing() {
  const strip = document.getElementById("dailyBriefingStrip");
  if (!strip) return;
  try {
    const res = await fetch("/api/briefing/daily");
    if (!res.ok) return;
    const d = await res.json();
    const pills = [];

    if (d.latest_tx_date) {
      const txDate = typeof d.latest_tx_date === "object" ? d.latest_tx_date.date || "" : String(d.latest_tx_date);
      const txCount = typeof d.latest_tx_date === "object" ? d.latest_tx_date.count : d.latest_tx_count;
      if (txDate) {
        const countTxt = txCount ? ` (${Number(txCount).toLocaleString("vi-VN")} GD)` : "";
        pills.push({
          text: `📦 GD mới nhất: ${txDate}${countTxt}`,
          prompt: `Tóm tắt chi tiết tình hình nhập xuất kho ngày ${txDate}`,
        });
      }
    }

    const pending = typeof d.pending_deliveries === "object" && d.pending_deliveries !== null
      ? d.pending_deliveries.count
      : d.pending_deliveries;
    if (typeof pending === "number") {
      pills.push({
        text: `🚚 Hàng sắp về: ${pending.toLocaleString("vi-VN")} mục mở`,
        prompt: "Liệt kê kế hoạch giao hàng đang mở (còn lại > 0) sắp về kho",
      });
    }

    if (Array.isArray(d.top_gas_debts) && d.top_gas_debts.length) {
      const top = d.top_gas_debts[0];
      const gasName = top.loai_khi || top.name || top.ten_khi || "Vỏ khí";
      const gasQty = top.cong_no ?? top.so_luong ?? top.value ?? "";
      pills.push({
        text: `🧪 Công nợ vỏ khí: ${gasName}${gasQty !== "" ? ` (${Number(gasQty).toLocaleString("vi-VN")})` : ""}`,
        prompt: "Tổng hợp công nợ vỏ khí hiện tại theo từng loại khí và cảnh báo tồn lâu",
      });
    }

    if (!pills.length) {
      strip.style.display = "none";
      return;
    }

    strip.innerHTML = pills
      .map(
        (p) =>
          `<button type="button" class="briefing-pill" onclick="sendPrompt('${escapeHtml(p.prompt)}')">${escapeHtml(p.text)}</button>`
      )
      .join("");
    strip.style.display = "flex";
  } catch (_) {}
}

// ==================== XUẤT BẢNG MARKDOWN RA EXCEL (.XLSX) ====================

async function exportMessageToExcel(btn) {
  const content = btn.closest(".msg-content");
  const bubble = content ? content.querySelector(".msg-bubble") : null;
  if (!bubble) return;
  const rawMd = (bubble.dataset.rawMarkdown || "").trim();
  if (!rawMd) return;

  const origHtml = btn.innerHTML;
  btn.disabled = true;
  btn.innerHTML = `${icon("download")}<span>Đang xuất...</span>`;
  try {
    const res = await fetch("/api/export/excel", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ title: "Bao_Cao_KhoAI", markdown: rawMd }),
    });
    if (!res.ok) {
      const err = await res.json().catch(() => ({}));
      throw new Error(err.detail || `Lỗi xuất Excel (HTTP ${res.status})`);
    }
    const blob = await res.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    const stamp = new Date().toISOString().slice(0, 10).replace(/-/g, "");
    a.href = url;
    a.download = `Bao_Cao_KhoAI_${stamp}.xlsx`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1500);
    btn.classList.add("copied");
    btn.innerHTML = `${icon("check")}<span>Đã tải Excel</span>`;
    showToast("Đã tải file Excel báo cáo (.xlsx)", "ok", 2600);
    setTimeout(() => {
      btn.classList.remove("copied");
      btn.innerHTML = origHtml;
      btn.disabled = false;
    }, 1800);
  } catch (err) {
    showToast(`Lỗi xuất Excel: ${err.message}`, "err", 4000);
    btn.innerHTML = origHtml;
    btn.disabled = false;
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
    timeline: ["Truy xuất Nguồn gốc Lô hàng", "Vòng đời vật tư & số lô từ ZMM07 tồn kho đến toàn bộ lịch sử MB51"],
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
  } else if (viewName === "timeline") {
    const inp = document.getElementById("timelineSearchInput");
    if (inp && !inp.value.trim()) inp.focus();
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

  const bubble = container.querySelector(".msg-bubble");
  const rawMd = bubble ? bubble.dataset.rawMarkdown || "" : "";
  if (/\|.+\|\s*\r?\n\s*\|?[\s:-]+\|[\s|:-]*/.test(rawMd)) {
    const xlBtn = document.createElement("button");
    xlBtn.type = "button";
    xlBtn.className = "msg-action-btn export-excel-btn";
    xlBtn.title = "Tải bảng dữ liệu dưới dạng file Excel (.xlsx)";
    xlBtn.innerHTML = `${icon("sheet")}<span>📊 Tải Excel</span>`;
    xlBtn.onclick = () => exportMessageToExcel(xlBtn);
    footer.appendChild(xlBtn);
  }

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
        skill_slug: state.activeSkillSlug || null,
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

const STATUS_BADGE_MAP = {
  "cần nhập gấp": "badge-red",
  "lệch thiếu": "badge-red",
  "thiếu checkout": "badge-red",
  "quên checkout": "badge-red",
  "đi trễ": "badge-red",
  "về sớm hơn đk": "badge-red",
  "vắng không phép": "badge-red",
  "nghỉ không phép": "badge-red",
  "nghỉ ốm": "badge-red",
  "chưa kéo po": "badge-red",
  "chưa xuất": "badge-red",
  "trễ": "badge-red",
  "sắp hết &amp; cận date": "badge-amber",
  "sắp hết hàng": "badge-amber",
  "cận date": "badge-amber",
  "tạm hoãn": "badge-amber",
  "chờ duyệt": "badge-amber",
  "chưa đk": "badge-amber",
  "vượt đk": "badge-amber",
  "nghỉ phép": "badge-amber",
  "nghỉ chế độ": "badge-amber",
  "chưa về": "badge-amber",
  "đang xuất dở": "badge-amber",
  "nghỉ": "badge-amber",
  "hoàn thành": "badge-green",
  "đã xuất đủ": "badge-green",
  "đã xuất": "badge-green",
  "đủ tồn": "badge-green",
  "đạt chuẩn": "badge-green",
  "khớp tồn": "badge-green",
  "đang làm việc": "badge-green",
  "đúng giờ": "badge-green",
  "đi làm": "badge-green",
  "đang xử lý": "badge-blue",
  "đang kiểm qc": "badge-blue",
  "đang nhặt hàng": "badge-blue",
  "tăng ca xuyên đêm": "badge-blue",
  "nghỉ thai sản": "badge-blue",
  "đang về": "badge-blue",
  "xuất vượt": "badge-blue",
};

const STATUS_BADGE_RE =
  /(<[^>]+>)|(?<![\p{L}\p{N}_])(Sắp hết &amp; Cận date|Cần nhập gấp|Lệch thiếu|Thiếu checkout|Quên checkout|Đi trễ|Về sớm hơn ĐK|Vắng không phép|Nghỉ không phép|Chưa kéo PO|Nghỉ thai sản|Nghỉ chế độ|Nghỉ phép|Nghỉ ốm|Đang xuất dở|Đã xuất đủ|Đã xuất|Chưa xuất|Xuất vượt|Sắp hết hàng|Cận date|Tạm hoãn|Chờ duyệt|Chưa ĐK|Vượt ĐK|Chưa về|Hoàn thành|Đủ tồn|Đạt chuẩn|Khớp tồn|Đang làm việc|Đúng giờ|Đi làm|Đang xử lý|Đang kiểm QC|Đang nhặt hàng|Tăng ca xuyên đêm|Đang về|Nghỉ|Trễ)(?![\p{L}\p{N}_])/giu;

function decorateWarehouseStatus(cellHtml) {
  return String(cellHtml || "").replace(STATUS_BADGE_RE, (full, tag, status) => {
    if (tag) return tag;
    const cls = STATUS_BADGE_MAP[status.toLowerCase()];
    return cls ? `<span class="badge ${cls}">${status}</span>` : full;
  });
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
  s = s.replace(/\[([^\]]+)\]\((https?:\/\/[^\s)]+)\)/g, (_m, lbl, url) => {
    const rawUrl = url.replace(/&amp;/g, "&");
    if (isMediaViewerUrl(rawUrl, lbl)) {
      return stash(
        `<a href="${url}" class="media-inline-link" data-media-link="1" rel="noopener noreferrer">🖼️ ${lbl}</a>`
      );
    }
    return stash(`<a href="${url}" target="_blank" rel="noopener noreferrer">${lbl} ↗</a>`);
  });
  // URL trần https://...
  s = s.replace(/(https?:\/\/[^\s<]+)/g, (url) => {
    const rawUrl = url.replace(/&amp;/g, "&");
    if (isMediaViewerUrl(rawUrl, "")) {
      return stash(
        `<a href="${url}" class="media-inline-link" data-media-link="1" rel="noopener noreferrer">🖼️ Xem ảnh / tài liệu</a>`
      );
    }
    return stash(`<a href="${url}" target="_blank" rel="noopener noreferrer">Mở liên kết ↗</a>`);
  });
  s = s.replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>");
  s = s.replace(/(^|[^*\w])\*([^*\s][^*]*)\*(?!\w)/g, "$1<em>$2</em>");
  tokens.forEach((html, idx) => {
    s = s.replace(`\uE000TK_${idx}\uE001`, html);
  });
  return s;
}

const NUMERIC_CELL_RE = /^[-+−]?\(?[\d.,\s]*\d[\d.,\s]*\)?\s*(%|đ|₫|kg|m|m2|m²|t|tấn|cái|bộ|cuộn|lít|l|pcs|ea|h|giờ)?$/i;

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

    // Khối mã ``` (hỗ trợ chart-json -> SVG chart offline)
    if (trimmed.startsWith("```")) {
      const langLabel = trimmed.slice(3).trim().split(/\s+/)[0] || "";
      i++;
      const codeLines = [];
      while (i < lines.length && !lines[i].trim().startsWith("```")) {
        codeLines.push(lines[i]);
        i++;
      }
      i++; // bỏ qua dòng đóng ```
      const rawCode = codeLines.join("\n");
      if (langLabel.toLowerCase() === "chart-json") {
        const chartHtml = tryRenderChartJson(rawCode);
        if (chartHtml) {
          html += chartHtml;
          continue;
        }
      }
      html +=
        `<div class="code-block">` +
        `<div class="code-block-header">` +
        `<span class="code-lang">${escapeHtml(langLabel || "Mã")}</span>` +
        `<button type="button" class="code-copy-btn" onclick="copyCodeBlock(this)" title="Sao chép đoạn mã">${icon("copy")}<span>Sao chép</span></button>` +
        `</div>` +
        `<pre><code>${escapeHtml(rawCode)}</code></pre>` +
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
      // Cột số: mọi ô không rỗng đều là số → căn phải (KHÔNG áp dụng cho cột Mã VT / Số PR / Lệnh xuất / Lô / Batch / MSNV / Ngày)
      const TEXT_CODE_HDR_RE = /(?:^|[\s_/(-])(mã|ma|material|lô|lo|batch|msnv|wbs|po|số pr|so pr|mã pr|ma pr|lệnh xuất|lenh xuat|số lệnh|so lenh|mã ct|ma ct|mã ck|ma ck|số xe|so xe|mvt|ngày|date)(?:$|[\s_/):-])|^pr$/i;
      const numericCols = headers.map((hdr, idx) => {
        if (TEXT_CODE_HDR_RE.test(String(hdr || "").trim())) return false;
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

// ==================== BỘ VẼ BIỂU ĐỒ SVG OFFLINE (KHÔNG CẦN CDN) ====================

const CHART_PALETTE = ["#6366f1", "#0ea5e9", "#10b981", "#f59e0b", "#ec4899", "#8b5cf6", "#14b8a6", "#f97316"];

function formatChartNum(v) {
  const n = Number(v);
  if (!isFinite(n)) return "0";
  if (Math.abs(n) >= 1e6) return (n / 1e6).toFixed(1).replace(/\.0$/, "") + "M";
  if (Math.abs(n) >= 1e4) return (n / 1e3).toFixed(1).replace(/\.0$/, "") + "k";
  return Number.isInteger(n) ? n.toLocaleString("vi-VN") : n.toLocaleString("vi-VN", { maximumFractionDigits: 2 });
}

function tryRenderChartJson(rawJson) {
  let spec;
  try {
    spec = JSON.parse(rawJson);
  } catch (_) {
    return "";
  }
  if (!spec || typeof spec !== "object") return "";
  const labels = Array.isArray(spec.labels) ? spec.labels.map(String) : [];
  const datasets = Array.isArray(spec.datasets) ? spec.datasets : [];
  if (!labels.length || !datasets.length) return "";
  const type = String(spec.type || "bar").toLowerCase();
  const title = spec.title ? escapeHtml(spec.title) : "Biểu đồ dữ liệu kho";
  const unit = spec.unit ? escapeHtml(spec.unit) : "";

  let svgHtml = "";
  if (type === "donut" || type === "pie") {
    svgHtml = renderDonutSvg(labels, datasets[0], unit);
  } else if (type === "hbar") {
    svgHtml = renderHBarSvg(labels, datasets, unit);
  } else if (type === "line") {
    svgHtml = renderLineSvg(labels, datasets, unit);
  } else {
    svgHtml = renderBarSvg(labels, datasets, unit);
  }

  const legendHtml =
    type !== "donut" && type !== "pie" && datasets.length > 1
      ? `<div class="chart-legend">` +
        datasets
          .map(
            (ds, idx) =>
              `<span class="chart-legend-item"><i style="background:${CHART_PALETTE[idx % CHART_PALETTE.length]}"></i>${escapeHtml(ds.label || `Nhóm ${idx + 1}`)}</span>`
          )
          .join("") +
        `</div>`
      : "";

  return `
    <div class="chart-card">
      <div class="chart-card-head">
        <span class="chart-title">${title}</span>
        ${unit ? `<span class="chart-unit">${unit}</span>` : ""}
      </div>
      ${legendHtml}
      <div class="chart-body">${svgHtml}</div>
    </div>`;
}

function renderBarSvg(labels, datasets, unit) {
  const W = 560, H = 250, padL = 48, padR = 16, padT = 24, padB = 54;
  const plotW = W - padL - padR, plotH = H - padT - padB;
  const allVals = datasets.flatMap((ds) => (Array.isArray(ds.data) ? ds.data.map((x) => Math.max(0, Number(x) || 0)) : []));
  const maxVal = Math.max(1, ...allVals) * 1.12;
  const groupW = plotW / labels.length;
  const dsCount = datasets.length;
  const barW = Math.max(8, Math.min(36, (groupW * 0.72) / dsCount));
  const groupInner = barW * dsCount + Math.max(0, dsCount - 1) * 3;

  let grid = "";
  for (let g = 0; g <= 4; g++) {
    const val = (maxVal / 4) * g;
    const y = padT + plotH - (val / maxVal) * plotH;
    grid += `<line x1="${padL}" y1="${y.toFixed(1)}" x2="${W - padR}" y2="${y.toFixed(1)}" class="chart-grid"/>`;
    grid += `<text x="${padL - 6}" y="${(y + 4).toFixed(1)}" text-anchor="end" class="chart-axis">${formatChartNum(val)}</text>`;
  }

  let bars = "";
  labels.forEach((lbl, i) => {
    const gx = padL + i * groupW + (groupW - groupInner) / 2;
    datasets.forEach((ds, dIdx) => {
      const val = Math.max(0, Number((ds.data || [])[i]) || 0);
      const bh = (val / maxVal) * plotH;
      const x = gx + dIdx * (barW + 3);
      const y = padT + plotH - bh;
      const color = CHART_PALETTE[dIdx % CHART_PALETTE.length];
      const tip = `${lbl}${ds.label ? " · " + ds.label : ""}: ${val.toLocaleString("vi-VN")}${unit ? " " + unit : ""}`;
      bars += `<g class="chart-bar-g"><rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${barW.toFixed(1)}" height="${Math.max(1, bh).toFixed(1)}" rx="4" fill="${color}"><title>${escapeHtml(tip)}</title></rect>`;
      if (labels.length <= 10 && dsCount <= 2) {
        bars += `<text x="${(x + barW / 2).toFixed(1)}" y="${Math.max(12, y - 5).toFixed(1)}" text-anchor="middle" class="chart-val">${formatChartNum(val)}</text>`;
      }
      bars += `</g>`;
    });
    const shortLbl = lbl.length > 14 ? lbl.slice(0, 13) + "…" : lbl;
    const lx = padL + i * groupW + groupW / 2;
    bars += `<text x="${lx.toFixed(1)}" y="${H - padB + 16}" text-anchor="middle" class="chart-lbl"><title>${escapeHtml(lbl)}</title>${escapeHtml(shortLbl)}</text>`;
  });

  return `<svg viewBox="0 0 ${W} ${H}" class="chart-svg" role="img">${grid}${bars}</svg>`;
}

function renderHBarSvg(labels, datasets, unit) {
  const ds = datasets[0] || { data: [] };
  const vals = labels.map((_, i) => Math.max(0, Number((ds.data || [])[i]) || 0));
  const maxVal = Math.max(1, ...vals) * 1.15;
  const rowH = 30, padL = 138, padR = 54, padT = 10, padB = 12;
  const W = 560, H = padT + padB + labels.length * rowH;
  const plotW = W - padL - padR;

  let rows = "";
  labels.forEach((lbl, i) => {
    const val = vals[i];
    const bw = (val / maxVal) * plotW;
    const y = padT + i * rowH;
    const color = CHART_PALETTE[i % CHART_PALETTE.length];
    const shortLbl = lbl.length > 20 ? lbl.slice(0, 19) + "…" : lbl;
    const tip = `${lbl}: ${val.toLocaleString("vi-VN")}${unit ? " " + unit : ""}`;
    rows += `<g class="chart-bar-g">`;
    rows += `<text x="${padL - 8}" y="${y + 18}" text-anchor="end" class="chart-lbl"><title>${escapeHtml(lbl)}</title>${escapeHtml(shortLbl)}</text>`;
    rows += `<rect x="${padL}" y="${y + 5}" width="${Math.max(2, bw).toFixed(1)}" height="18" rx="5" fill="${color}"><title>${escapeHtml(tip)}</title></rect>`;
    rows += `<text x="${(padL + bw + 6).toFixed(1)}" y="${y + 18}" class="chart-val">${formatChartNum(val)}</text>`;
    rows += `</g>`;
  });
  return `<svg viewBox="0 0 ${W} ${H}" class="chart-svg" role="img">${rows}</svg>`;
}

function renderLineSvg(labels, datasets, unit) {
  const W = 560, H = 240, padL = 48, padR = 20, padT = 22, padB = 46;
  const plotW = W - padL - padR, plotH = H - padT - padB;
  const allVals = datasets.flatMap((ds) => (Array.isArray(ds.data) ? ds.data.map((x) => Number(x) || 0) : []));
  const maxVal = Math.max(1, ...allVals) * 1.12;
  const minVal = Math.min(0, ...allVals);
  const span = Math.max(1, maxVal - minVal);
  const stepX = labels.length > 1 ? plotW / (labels.length - 1) : plotW / 2;

  let grid = "";
  for (let g = 0; g <= 4; g++) {
    const val = minVal + (span / 4) * g;
    const y = padT + plotH - ((val - minVal) / span) * plotH;
    grid += `<line x1="${padL}" y1="${y.toFixed(1)}" x2="${W - padR}" y2="${y.toFixed(1)}" class="chart-grid"/>`;
    grid += `<text x="${padL - 6}" y="${(y + 4).toFixed(1)}" text-anchor="end" class="chart-axis">${formatChartNum(val)}</text>`;
  }

  let series = "";
  datasets.forEach((ds, dIdx) => {
    const color = CHART_PALETTE[dIdx % CHART_PALETTE.length];
    const pts = labels.map((lbl, i) => {
      const val = Number((ds.data || [])[i]) || 0;
      const x = labels.length > 1 ? padL + i * stepX : padL + plotW / 2;
      const y = padT + plotH - ((val - minVal) / span) * plotH;
      return { x, y, val, lbl };
    });
    const pathD = pts.map((p, i) => `${i === 0 ? "M" : "L"}${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(" ");
    series += `<path d="${pathD}" fill="none" stroke="${color}" stroke-width="2.5" stroke-linejoin="round" stroke-linecap="round"/>`;
    pts.forEach((p) => {
      const tip = `${p.lbl}${ds.label ? " · " + ds.label : ""}: ${p.val.toLocaleString("vi-VN")}${unit ? " " + unit : ""}`;
      series += `<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="4" fill="${color}" stroke="var(--surface)" stroke-width="1.5"><title>${escapeHtml(tip)}</title></circle>`;
      if (labels.length <= 10 && datasets.length === 1) {
        series += `<text x="${p.x.toFixed(1)}" y="${Math.max(12, p.y - 8).toFixed(1)}" text-anchor="middle" class="chart-val">${formatChartNum(p.val)}</text>`;
      }
    });
  });

  let xLabels = "";
  labels.forEach((lbl, i) => {
    if (labels.length > 12 && i % Math.ceil(labels.length / 8) !== 0 && i !== labels.length - 1) return;
    const x = labels.length > 1 ? padL + i * stepX : padL + plotW / 2;
    const shortLbl = lbl.length > 12 ? lbl.slice(0, 11) + "…" : lbl;
    xLabels += `<text x="${x.toFixed(1)}" y="${H - padB + 18}" text-anchor="middle" class="chart-lbl">${escapeHtml(shortLbl)}</text>`;
  });

  return `<svg viewBox="0 0 ${W} ${H}" class="chart-svg" role="img">${grid}${series}${xLabels}</svg>`;
}

function renderDonutSvg(labels, ds, unit) {
  const vals = labels.map((_, i) => Math.max(0, Number((ds.data || [])[i]) || 0));
  const total = vals.reduce((a, b) => a + b, 0) || 1;
  const cx = 92, cy = 92, r = 68, circ = 2 * Math.PI * r;
  let offset = 0;
  let arcs = "";
  const legendItems = [];

  vals.forEach((v, i) => {
    const pct = v / total;
    const dash = pct * circ;
    const color = CHART_PALETTE[i % CHART_PALETTE.length];
    const tip = `${labels[i]}: ${v.toLocaleString("vi-VN")}${unit ? " " + unit : ""} (${(pct * 100).toFixed(1)}%)`;
    arcs += `<circle cx="${cx}" cy="${cy}" r="${r}" fill="none" stroke="${color}" stroke-width="24" stroke-dasharray="${dash.toFixed(2)} ${(circ - dash).toFixed(2)}" stroke-dashoffset="${(-offset).toFixed(2)}" transform="rotate(-90 ${cx} ${cy})"><title>${escapeHtml(tip)}</title></circle>`;
    offset += dash;
    legendItems.push(
      `<div class="donut-legend-row"><i style="background:${color}"></i><span class="donut-lbl" title="${escapeHtml(labels[i])}">${escapeHtml(labels[i])}</span><span class="donut-val">${formatChartNum(v)} (${(pct * 100).toFixed(0)}%)</span></div>`
    );
  });

  return `
    <div class="donut-wrap">
      <svg viewBox="0 0 184 184" class="donut-svg" role="img">
        ${arcs}
        <text x="${cx}" y="${cy - 3}" text-anchor="middle" class="donut-total-val">${formatChartNum(total)}</text>
        <text x="${cx}" y="${cy + 14}" text-anchor="middle" class="donut-total-sub">${unit || "Tổng"}</text>
      </svg>
      <div class="donut-legend">${legendItems.join("")}</div>
    </div>`;
}

// ==================== TRÌNH XEM ẢNH & PDF TÍCH HỢP TRONG KHOAI (v2.0.1) ====================

function stripViAccents(str) {
  return String(str || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/đ/g, "d")
    .replace(/Đ/g, "D")
    .toLowerCase();
}

function extractGoogleDriveId(url) {
  const s = String(url || "");
  let m = s.match(/drive\.google\.com\/file\/d\/([a-zA-Z0-9_-]{10,})/i);
  if (m) return m[1];
  m = s.match(/drive\.google\.com\/(?:open|uc)\?[^#]*\bid=([a-zA-Z0-9_-]{10,})/i);
  if (m) return m[1];
  m = s.match(/lh3\.googleusercontent\.com\/d\/([a-zA-Z0-9_-]{10,})/i);
  if (m) return m[1];
  return "";
}

function isMediaViewerUrl(url, linkText = "") {
  const u = String(url || "").trim();
  if (!/^https?:\/\//i.test(u)) return false;
  const lower = u.toLowerCase();
  if (/\.(png|jpe?g|webp|gif|bmp|svg|pdf)(\?|#|$)/i.test(lower)) return true;
  if (
    /(?:^https?:\/\/)(?:i\.)?(?:postimg\.cc|imgur\.com|ibb\.co)|googleusercontent\.com|cloudinary\.com|drive\.google\.com\/(?:file\/d\/|open\?|uc\?)/i.test(
      lower
    )
  ) {
    return true;
  }
  const normTxt = stripViAccents(linkText);
  if (
    normTxt &&
    /(xem anh|hinh anh|\banh\b|photo|image|xem pdf|chung tu|mo file \/ anh)/.test(normTxt)
  ) {
    return true;
  }
  return false;
}

function deriveLinkTitle(anchorEl, url) {
  const tr = anchorEl ? anchorEl.closest("tr") : null;
  if (tr) {
    const cells = Array.from(tr.querySelectorAll("td"))
      .filter((td) => !td.contains(anchorEl))
      .map((td) => (td.textContent || "").trim())
      .filter(Boolean)
      .slice(0, 2);
    if (cells.length) return cells.join(" · ");
  }
  const txt = anchorEl ? (anchorEl.textContent || "").replace(/[🖼️↗]/g, "").trim() : "";
  if (txt && !/^xem ảnh|^mở liên kết|^mở file/i.test(txt)) return txt;
  try {
    const pathname = new URL(url).pathname.split("/").filter(Boolean).pop();
    if (pathname) return decodeURIComponent(pathname);
  } catch (_) {}
  return txt || "Ảnh / Tài liệu KhoAI";
}

function initStandaloneViewerMode() {
  const sp = new URLSearchParams(location.search);
  const viewerUrl = sp.get("viewer");
  if (!viewerUrl) return false;
  state.isViewerOnly = true;
  document.body.classList.add("viewer-only");
  const title = sp.get("title") || "KhoAI Viewer";
  document.title = `KhoAI Viewer — ${title}`;
  openMediaViewer([{ url: viewerUrl, title }], 0);
  return true;
}

function initMediaViewer() {
  const handleContainerClick = (e) => {
    const a = e.target && e.target.closest ? e.target.closest("a[href]") : null;
    if (!a) return;
    const url = a.getAttribute("href") || "";
    const txt = a.textContent || "";
    if (!isMediaViewerUrl(url, txt)) return;

    e.preventDefault();
    e.stopPropagation();

    const scope = a.closest(".msg-bubble") || a.closest("#explorerTableWrap") || document;
    const allMediaLinks = Array.from(scope.querySelectorAll("a[href]")).filter((el) =>
      isMediaViewerUrl(el.getAttribute("href") || "", el.textContent || "")
    );
    const gallery = allMediaLinks.map((el) => ({
      url: el.getAttribute("href") || "",
      title: deriveLinkTitle(el, el.getAttribute("href") || ""),
    }));
    const idx = Math.max(0, allMediaLinks.indexOf(a));
    openMediaViewer(gallery.length ? gallery : [{ url, title: deriveLinkTitle(a, url) }], idx);
  };

  const chatBox = document.getElementById("chatMessages");
  if (chatBox) chatBox.addEventListener("click", handleContainerClick);
  const explorerBox = document.getElementById("explorerTableWrap");
  if (explorerBox) explorerBox.addEventListener("click", handleContainerClick);

  // Phím tắt Esc / Left / Right / + / - trong Media Viewer
  document.addEventListener("keydown", (e) => {
    if (!state.mediaViewer.open) return;
    if (e.key === "Escape" && !state.isViewerOnly) {
      e.preventDefault();
      closeMediaViewer();
    } else if (e.key === "ArrowLeft") {
      stepMediaViewer(-1);
    } else if (e.key === "ArrowRight") {
      stepMediaViewer(1);
    } else if (e.key === "+" || e.key === "=") {
      zoomMediaViewer(0.25);
    } else if (e.key === "-") {
      zoomMediaViewer(-0.25);
    } else if (e.key === "0") {
      resetMediaViewerTransform();
    }
  });

  // Mouse wheel zoom + kéo ảnh (pan) khi phóng to
  const stage = document.getElementById("mediaViewerStage");
  if (stage) {
    stage.addEventListener(
      "wheel",
      (e) => {
        if (!state.mediaViewer.open) return;
        const img = document.getElementById("mediaViewerImg");
        if (!img || img.style.display === "none") return;
        e.preventDefault();
        zoomMediaViewer(e.deltaY < 0 ? 0.2 : -0.2);
      },
      { passive: false }
    );

    stage.addEventListener("mousedown", (e) => {
      const img = document.getElementById("mediaViewerImg");
      if (!img || img.style.display === "none" || state.mediaViewer.scale <= 1) return;
      if (e.button !== 0) return;
      e.preventDefault();
      state.mediaViewer.dragging = true;
      state.mediaViewer.dragStartX = e.clientX - state.mediaViewer.tx;
      state.mediaViewer.dragStartY = e.clientY - state.mediaViewer.ty;
      img.classList.add("is-dragging");
    });

    window.addEventListener("mousemove", (e) => {
      if (!state.mediaViewer.dragging) return;
      state.mediaViewer.tx = e.clientX - state.mediaViewer.dragStartX;
      state.mediaViewer.ty = e.clientY - state.mediaViewer.dragStartY;
      applyMediaViewerTransform();
    });

    window.addEventListener("mouseup", () => {
      if (!state.mediaViewer.dragging) return;
      state.mediaViewer.dragging = false;
      const img = document.getElementById("mediaViewerImg");
      if (img) img.classList.remove("is-dragging");
    });
  }
}

function openMediaViewer(gallery, startIndex = 0) {
  const modal = document.getElementById("mediaViewerModal");
  if (!modal || !gallery || !gallery.length) return;
  state.mediaViewer.gallery = gallery;
  state.mediaViewer.index = Math.max(0, Math.min(startIndex, gallery.length - 1));
  state.mediaViewer.open = true;
  modal.style.display = "flex";
  renderCurrentMediaItem();
}

function closeMediaViewer() {
  if (state.isViewerOnly) {
    window.close();
    return;
  }
  const modal = document.getElementById("mediaViewerModal");
  const img = document.getElementById("mediaViewerImg");
  const frame = document.getElementById("mediaViewerFrame");
  state.mediaViewer.open = false;
  if (modal) modal.style.display = "none";
  if (img) {
    img.src = "";
    img.style.display = "none";
  }
  if (frame) {
    frame.src = "about:blank";
    frame.style.display = "none";
  }
}

function stepMediaViewer(delta) {
  const total = state.mediaViewer.gallery.length;
  if (total <= 1) return;
  state.mediaViewer.index = (state.mediaViewer.index + delta + total) % total;
  renderCurrentMediaItem();
}

function resetMediaViewerTransform() {
  state.mediaViewer.scale = 1;
  state.mediaViewer.rotate = 0;
  state.mediaViewer.tx = 0;
  state.mediaViewer.ty = 0;
  applyMediaViewerTransform();
}

function zoomMediaViewer(delta) {
  const next = Math.max(0.4, Math.min(5, +(state.mediaViewer.scale + delta).toFixed(2)));
  state.mediaViewer.scale = next;
  if (next <= 1) {
    state.mediaViewer.tx = 0;
    state.mediaViewer.ty = 0;
  }
  applyMediaViewerTransform();
}

function rotateMediaViewer() {
  state.mediaViewer.rotate = (state.mediaViewer.rotate + 90) % 360;
  applyMediaViewerTransform();
}

function applyMediaViewerTransform() {
  const img = document.getElementById("mediaViewerImg");
  const pctBtn = document.getElementById("mediaZoomResetBtn");
  const { scale, rotate, tx, ty } = state.mediaViewer;
  if (img) {
    img.style.transform = `translate(${tx}px, ${ty}px) scale(${scale}) rotate(${rotate}deg)`;
    img.classList.toggle("is-zoomed", scale > 1);
  }
  if (pctBtn) {
    pctBtn.textContent = `${Math.round(scale * 100)}%`;
  }
}

function popoutMediaViewer() {
  const item = state.mediaViewer.gallery[state.mediaViewer.index];
  if (!item) return;
  const viewerUrl = `/?viewer=${encodeURIComponent(item.url)}&title=${encodeURIComponent(item.title || "KhoAI Viewer")}`;
  window.open(
    viewerUrl,
    "KhoAI_Media_Viewer",
    "width=1040,height=760,menubar=no,toolbar=no,location=no,status=no,resizable=yes"
  );
}

function renderCurrentMediaItem() {
  const item = state.mediaViewer.gallery[state.mediaViewer.index];
  if (!item) return;
  const total = state.mediaViewer.gallery.length;
  const titleEl = document.getElementById("mediaViewerTitle");
  const counterEl = document.getElementById("mediaViewerCounter");
  const prevBtn = document.getElementById("mediaPrevBtn");
  const nextBtn = document.getElementById("mediaNextBtn");
  const dlBtn = document.getElementById("mediaDownloadBtn");
  const popBtn = document.getElementById("mediaPopoutBtn");
  const loadingEl = document.getElementById("mediaLoadingState");
  const errEl = document.getElementById("mediaErrorState");
  const img = document.getElementById("mediaViewerImg");
  const frame = document.getElementById("mediaViewerFrame");

  resetMediaViewerTransform();

  if (titleEl) {
    titleEl.textContent = item.title || "Xem tài liệu";
    titleEl.title = `${item.title || ""}\n${item.url}`;
  }
  if (counterEl) {
    counterEl.style.display = total > 1 ? "" : "none";
    counterEl.textContent = `${state.mediaViewer.index + 1} / ${total}`;
  }
  if (prevBtn) prevBtn.style.display = total > 1 ? "inline-flex" : "none";
  if (nextBtn) nextBtn.style.display = total > 1 ? "inline-flex" : "none";
  if (popBtn) popBtn.style.display = state.isViewerOnly ? "none" : "inline-flex";

  const proxyUrl = `/api/media/proxy?url=${encodeURIComponent(item.url)}`;
  if (dlBtn) {
    dlBtn.href = `${proxyUrl}&download=1`;
  }

  if (loadingEl) loadingEl.style.display = "inline-flex";
  if (errEl) errEl.style.display = "none";
  if (img) {
    img.style.display = "none";
    img.onload = null;
    img.onerror = null;
  }
  if (frame) {
    frame.style.display = "none";
    frame.src = "about:blank";
  }

  const lower = item.url.toLowerCase();
  const driveId = extractGoogleDriveId(item.url);
  const isPdf = /\.pdf(\?|#|$)/i.test(lower);

  const showIframe = (iframeSrc) => {
    if (loadingEl) loadingEl.style.display = "none";
    if (img) img.style.display = "none";
    if (frame) {
      frame.src = iframeSrc;
      frame.style.display = "block";
    }
  };

  if (isPdf) {
    showIframe(proxyUrl);
    return;
  }

  if (!img) return;
  let triedProxy = false;

  img.onload = () => {
    if (loadingEl) loadingEl.style.display = "none";
    if (errEl) errEl.style.display = "none";
    img.style.display = "block";
  };

  img.onerror = () => {
    if (!triedProxy) {
      triedProxy = true;
      img.src = proxyUrl;
      return;
    }
    if (driveId) {
      showIframe(`https://drive.google.com/file/d/${encodeURIComponent(driveId)}/preview`);
      return;
    }
    if (loadingEl) loadingEl.style.display = "none";
    img.style.display = "none";
    if (errEl) {
      errEl.style.display = "flex";
      errEl.innerHTML = `<span>Không tải được ảnh trực tiếp. Bạn có thể bấm <strong>Tải</strong> hoặc mở trong cửa sổ lớn.</span>`;
    }
  };

  // Google Drive: thử proxy ảnh trước (tự fallback iframe /preview nếu là PDF); ảnh trực tiếp (postimg.cc...) tải thẳng trước
  if (driveId) {
    triedProxy = true;
    img.src = proxyUrl;
  } else {
    img.src = item.url;
  }
}

// ==================== TRUY XUẤT NGUỒN GỐC LÔ HÀNG (MATERIAL TIMELINE v3.0.0) ====================

function fmtTlNum(val) {
  const n = Number(val || 0);
  if (!isFinite(n)) return "0";
  return Number.isInteger(n) ? n.toLocaleString("vi-VN") : n.toLocaleString("vi-VN", { maximumFractionDigits: 2 });
}

function hideTimelineSuggest() {
  const dd = document.getElementById("timelineSuggestDropdown");
  if (dd) dd.style.display = "none";
}

document.addEventListener("click", (e) => {
  const dd = document.getElementById("timelineSuggestDropdown");
  const inp = document.getElementById("timelineSearchInput");
  if (!dd || dd.style.display === "none") return;
  if (!dd.contains(e.target) && (!inp || !inp.contains(e.target))) {
    hideTimelineSuggest();
  }
});

function debounceTimelineSuggest(val) {
  clearTimeout(state.timelineSuggestTimer);
  const q = String(val || "").trim();
  if (q.length < 2) {
    hideTimelineSuggest();
    return;
  }
  state.timelineSuggestTimer = setTimeout(() => fetchTimelineSuggestions(q), 250);
}

async function fetchTimelineSuggestions(q) {
  const dd = document.getElementById("timelineSuggestDropdown");
  if (!dd) return;
  try {
    const res = await fetch(`/api/materials/timeline/suggest?q=${encodeURIComponent(q)}&limit=12`);
    if (!res.ok) return;
    const data = await res.json();
    const items = Array.isArray(data.items) ? data.items : [];
    if (!items.length) {
      dd.style.display = "none";
      return;
    }
    dd.innerHTML = items
      .map((it) => {
        const ma = escapeHtml(it.ma_vt || "");
        const ten = escapeHtml(it.ten_vt || "");
        const batch = escapeHtml(it.batch || "");
        const duAn = escapeHtml(it.du_an || "");
        const kho = escapeHtml(it.kho || "");
        const dvt = escapeHtml(it.dvt || "");
        const ton = it.tong_ton != null ? `${fmtTlNum(it.tong_ton)} ${dvt}`.trim() : "";
        const pickQ = escapeHtml(it.ma_vt || it.batch || it.ten_vt || "");
        return `
          <button type="button" class="tl-suggest-item" onclick="selectTimelineSuggestion('${pickQ}', '${batch}')">
            <div class="tl-suggest-top">
              ${ma ? `<code class="code-pill code-tcode">${ma}</code>` : ""}
              ${batch ? `<span class="tl-batch-pill">Lô: ${batch}</span>` : ""}
              ${ton ? `<span class="tl-suggest-qty">${escapeHtml(ton)}</span>` : ""}
            </div>
            <div class="tl-suggest-name">${ten || "(Chưa có tên)"}</div>
            ${duAn || kho ? `<div class="tl-suggest-sub">${duAn}${duAn && kho ? " · " : ""}${kho}</div>` : ""}
          </button>`;
      })
      .join("");
    dd.style.display = "flex";
  } catch (_) {}
}

function selectTimelineSuggestion(q, batch) {
  const qInp = document.getElementById("timelineSearchInput");
  const bInp = document.getElementById("timelineBatchInput");
  if (qInp) qInp.value = q || "";
  if (bInp) bInp.value = batch || "";
  hideTimelineSuggest();
  runMaterialTimeline();
}

function openMaterialTimeline(q = "", batch = "", project = "") {
  if (state.isMini) {
    // Trong chế độ Mini 420px, mở cửa sổ đầy đủ hoặc chuyển thẳng
    openFullWindow();
    return;
  }
  switchView("timeline");
  const qInp = document.getElementById("timelineSearchInput");
  const bInp = document.getElementById("timelineBatchInput");
  const pInp = document.getElementById("timelineProjectInput");
  if (qInp) qInp.value = q || "";
  if (bInp) bInp.value = batch || "";
  if (pInp) pInp.value = project || "";
  hideTimelineSuggest();
  if ((q || "").trim() || (batch || "").trim() || (project || "").trim()) {
    runMaterialTimeline();
  }
}
window.openMaterialTimeline = openMaterialTimeline;

async function runMaterialTimeline() {
  const q = (document.getElementById("timelineSearchInput")?.value || "").trim();
  const batch = (document.getElementById("timelineBatchInput")?.value || "").trim();
  const project = (document.getElementById("timelineProjectInput")?.value || "").trim();
  if (!q && !batch && !project) {
    showToast("Vui lòng nhập mã vật tư, số lô hoặc tên hàng để truy xuất.", "warn");
    return;
  }
  hideTimelineSuggest();

  const runBtn = document.getElementById("timelineRunBtn");
  const expBtn = document.getElementById("timelineExportBtn");
  const emptyCard = document.getElementById("timelineEmptyState");
  const resWrap = document.getElementById("timelineResultWrap");
  if (runBtn) runBtn.disabled = true;

  try {
    const params = new URLSearchParams();
    if (q) params.set("q", q);
    if (batch) params.set("batch", batch);
    if (project) params.set("project", project);
    params.set("limit", "200");

    const res = await fetch(`/api/materials/timeline?${params.toString()}`);
    const data = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(data.detail || `Lỗi truy xuất (HTTP ${res.status})`);

    state.timelineLastParams = { q, batch, project };
    if (expBtn) expBtn.disabled = !data.found;

    if (!data.found) {
      if (resWrap) resWrap.style.display = "none";
      if (emptyCard) {
        emptyCard.style.display = "";
        emptyCard.innerHTML = `
          <div class="timeline-empty-icon"><svg class="i"><use href="#i-search"/></svg></div>
          <h4>Không tìm thấy dữ liệu cho "${escapeHtml(q || batch || project)}"</h4>
          <p class="muted-text">Thử kiểm tra lại mã vật tư, bỏ bớt bộ lọc Lô/Dự án hoặc bấm các mã gợi ý nhanh phía trên.</p>`;
      }
      return;
    }

    if (emptyCard) emptyCard.style.display = "none";
    if (resWrap) resWrap.style.display = "flex";
    renderTimelineResult(data);
  } catch (err) {
    showToast(`Lỗi truy xuất lô hàng: ${err.message}`, "err", 4500);
  } finally {
    if (runBtn) runBtn.disabled = false;
  }
}

function renderTimelineResult(data) {
  const sum = data.summary || {};
  const stock = Array.isArray(data.current_stock) ? data.current_stock : [];
  const events = Array.isArray(data.events) ? data.events : [];
  const deliveries = Array.isArray(data.upcoming_deliveries) ? data.upcoming_deliveries : [];
  const dvt = escapeHtml(sum.dvt || "");

  // 1) 4 KPI Cards
  const kpiGrid = document.getElementById("timelineKpiGrid");
  if (kpiGrid) {
    const blockedNum = Number(sum.ton_blocked || 0);
    const blockedBadge =
      blockedNum > 0
        ? `<span class="badge badge-red">Blocked: ${escapeHtml(fmtTlNum(blockedNum))} ${dvt}</span>`
        : `<span class="muted-text">Blocked: 0</span>`;
    const dateSpan =
      sum.ngay_dau_tien && sum.ngay_gan_nhat
        ? `${escapeHtml(sum.ngay_dau_tien)} → ${escapeHtml(sum.ngay_gan_nhat)}`
        : escapeHtml(sum.ngay_gan_nhat || sum.ngay_dau_tien || "Chưa có ngày GD");

    kpiGrid.innerHTML = `
      <div class="tl-kpi-card tl-kpi-in">
        <span class="tl-kpi-label">Tổng Nhập (MB51)</span>
        <strong class="tl-kpi-val">+${escapeHtml(fmtTlNum(sum.tong_nhap))} ${dvt}</strong>
        <span class="tl-kpi-sub">${escapeHtml((sum.ma_vt_list || []).slice(0, 3).join(", ") || sum.query || "")}</span>
      </div>
      <div class="tl-kpi-card tl-kpi-out">
        <span class="tl-kpi-label">Tổng Xuất (MB51)</span>
        <strong class="tl-kpi-val">-${escapeHtml(fmtTlNum(sum.tong_xuat))} ${dvt}</strong>
        <span class="tl-kpi-sub">${escapeHtml((sum.kho_list || []).join(" · ") || "Tất cả kho")}</span>
      </div>
      <div class="tl-kpi-card tl-kpi-stock">
        <span class="tl-kpi-label">Tồn hiện tại (ZMM07)</span>
        <strong class="tl-kpi-val">${escapeHtml(fmtTlNum(sum.tong_ton_hien_tai))} ${dvt}</strong>
        <div class="tl-kpi-sub-row"><span>UU: <b>${escapeHtml(fmtTlNum(sum.ton_uu))}</b></span>${blockedBadge}</div>
      </div>
      <div class="tl-kpi-card tl-kpi-events">
        <span class="tl-kpi-label">Sự kiện &amp; Thời gian</span>
        <strong class="tl-kpi-val">${escapeHtml(fmtTlNum(sum.so_su_kien))} lượt GD</strong>
        <span class="tl-kpi-sub">${dateSpan}</span>
      </div>`;
  }

  // 2) Current Stock Table (ZMM07)
  const stockMeta = document.getElementById("timelineStockMeta");
  const stockBox = document.getElementById("timelineStockTable");
  if (stockMeta) stockMeta.textContent = `${stock.length} dòng tồn ZMM07`;
  if (stockBox) {
    if (!stock.length) {
      stockBox.innerHTML = `<p class="muted-text pad">Hiện không còn tồn kho trên ZMM07 (đã xuất hết hoặc chỉ có trong lịch sử MB51).</p>`;
    } else {
      const rowsHtml = stock
        .map((r) => {
          const blk = Number(r.ton_blocked || 0);
          return `
            <tr>
              <td><code class="code-pill code-tcode">${escapeHtml(r.ma_vt || "")}</code></td>
              <td class="wrap">${escapeHtml(r.ten_vt || "")}</td>
              <td>${r.batch ? `<code class="code-pill">${escapeHtml(r.batch)}</code>` : "-"}</td>
              <td class="wrap">${escapeHtml(r.du_an || "-")}</td>
              <td>${escapeHtml(r.vi_tri || "-")}</td>
              <td class="num">${escapeHtml(fmtTlNum(r.ton_kha_dung))}</td>
              <td class="num">${blk > 0 ? `<span class="badge badge-red">${escapeHtml(fmtTlNum(blk))}</span>` : "0"}</td>
              <td class="num"><strong>${escapeHtml(fmtTlNum(r.tong_ton))}</strong> ${escapeHtml(r.dvt || "")}</td>
              <td>${escapeHtml(r.kho || "-")}</td>
            </tr>`;
        })
        .join("");
      stockBox.innerHTML = `
        <table class="data-table">
          <thead><tr>
            <th>Mã VT</th><th>Tên vật tư</th><th>Lô</th><th>Dự án</th><th>Vị trí</th>
            <th class="num">Khả dụng (UU)</th><th class="num">Blocked</th><th class="num">Tổng tồn</th><th>Kho</th>
          </tr></thead>
          <tbody>${rowsHtml}</tbody>
        </table>`;
    }
  }

  // 3) Vertical Timeline (MB51)
  const evMeta = document.getElementById("timelineEventsMeta");
  const evList = document.getElementById("timelineEventsList");
  if (evMeta) evMeta.textContent = `${events.length} sự kiện (cũ → mới)`;
  if (evList) {
    if (!events.length) {
      evList.innerHTML = `<p class="muted-text">Chưa ghi nhận giao dịch Nhập / Xuất trên MB51 cho bộ lọc này.</p>`;
    } else {
      evList.innerHTML = events
        .map((ev) => {
          const etype = ev.event_type === "in" ? "in" : ev.event_type === "transfer" ? "transfer" : "out";
          const qtyNum = Number(ev.so_luong || 0);
          const sign = etype === "in" ? "+" : etype === "out" ? "-" : "";
          const qtyStr = `${sign}${fmtTlNum(Math.abs(qtyNum))} ${ev.dvt || sum.dvt || ""}`.trim();
          const typeLabel =
            etype === "in" ? "Nhập kho" : etype === "transfer" ? "Chuyển kho" : "Xuất kho";
          const mvt = ev.movement_type ? `<code class="code-pill code-tcode">MVT ${escapeHtml(ev.movement_type)}</code>` : "";
          const capPhat = ev.loai_cap_phat ? `<span class="badge badge-blue">${escapeHtml(ev.loai_cap_phat)}</span>` : "";
          const batchPill = ev.batch ? `<span class="tl-meta-pill">Lô: <code>${escapeHtml(ev.batch)}</code></span>` : "";
          const projPill = ev.du_an ? `<span class="tl-meta-pill">Dự án: <b>${escapeHtml(ev.du_an)}</b></span>` : "";
          const khoPill = ev.kho ? `<span class="tl-meta-pill">${escapeHtml(ev.kho)}</span>` : "";
          const noteText = [
            ev.so_phieu ? `Phiếu: ${ev.so_phieu}` : "",
            ev.so_po ? `PO: ${ev.so_po}` : "",
            ev.so_ct || "",
            ev.ghi_chu || "",
          ]
            .filter(Boolean)
            .join(" · ");

          return `
            <div class="tl-item tl-${etype}">
              <div class="tl-dot" aria-hidden="true"></div>
              <div class="tl-card">
                <div class="tl-card-top">
                  <div class="tl-card-left">
                    <span class="tl-date">${escapeHtml(ev.ngay || "--")}</span>
                    <span class="tl-type-badge tl-badge-${etype}">${escapeHtml(ev.loai_gd || typeLabel)}</span>
                    ${mvt}
                    ${capPhat}
                  </div>
                  <div class="tl-qty tl-qty-${etype}">${escapeHtml(qtyStr)}</div>
                </div>
                <div class="tl-card-meta">
                  ${batchPill}${projPill}${khoPill}
                </div>
                ${noteText ? `<div class="tl-card-note">${escapeHtml(noteText)}</div>` : ""}
              </div>
            </div>`;
        })
        .join("");
    }
  }

  // 4) Upcoming Deliveries
  const delCard = document.getElementById("timelineDeliveriesCard");
  const delMeta = document.getElementById("timelineDeliveriesMeta");
  const delBox = document.getElementById("timelineDeliveriesTable");
  if (delCard && delBox) {
    if (!deliveries.length) {
      delCard.style.display = "none";
    } else {
      delCard.style.display = "";
      if (delMeta) delMeta.textContent = `${deliveries.length} dòng kế hoạch`;
      const dRows = deliveries
        .map(
          (d) => `
          <tr>
            <td><code class="code-pill code-tcode">${escapeHtml(d.ma_vt || "")}</code></td>
            <td class="wrap">${escapeHtml(d.ten_vt || "")}</td>
            <td class="wrap">${escapeHtml(d.du_an || d.nha_cung_cap || "-")}</td>
            <td>${escapeHtml(d.ngay_giao || d.ngay || "-")}</td>
            <td class="num">${escapeHtml(fmtTlNum(d.sl_con_lai ?? d.so_luong ?? 0))} ${escapeHtml(d.dvt || "")}</td>
            <td>${decorateWarehouseStatus(escapeHtml(d.trang_thai || ""))}</td>
          </tr>`
        )
        .join("");
      delBox.innerHTML = `
        <table class="data-table">
          <thead><tr>
            <th>Mã VT</th><th>Tên vật tư</th><th>Dự án / NCC</th><th>Ngày giao</th><th class="num">SL còn lại</th><th>Trạng thái</th>
          </tr></thead>
          <tbody>${dRows}</tbody>
        </table>`;
    }
  }
}

function exportMaterialTimelineExcel() {
  const p = state.timelineLastParams;
  if (!p) return;
  const params = new URLSearchParams();
  if (p.q) params.set("q", p.q);
  if (p.batch) params.set("batch", p.batch);
  if (p.project) params.set("project", p.project);
  const url = `/api/materials/timeline/export?${params.toString()}`;
  const a = document.createElement("a");
  a.href = url;
  a.download = "";
  document.body.appendChild(a);
  a.click();
  a.remove();
  showToast("Đang tải file Excel truy xuất lô hàng (ZMM07 & MB51)...", "ok", 2800);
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

// ==================== MOBILE PWA & KHÓA MÃ PIN (v2.1.0) ====================
async function checkMobilePinLock() {
  try {
    const res = await fetch("/api/auth/pin-status");
    if (!res.ok) return;
    const data = await res.json();
    const overlay = document.getElementById("pinLockOverlay");
    if (!overlay) return;
    if (data.pin_required) {
      overlay.style.display = "flex";
      const inp = document.getElementById("pinLockInput");
      if (inp) setTimeout(() => inp.focus(), 100);
    } else {
      overlay.style.display = "none";
    }
  } catch (_) {}
}

async function submitMobilePin(ev) {
  if (ev) ev.preventDefault();
  const inp = document.getElementById("pinLockInput");
  const errEl = document.getElementById("pinLockErr");
  const btn = document.getElementById("pinLockSubmitBtn");
  const pin = (inp?.value || "").trim();
  if (!pin) return;
  if (btn) btn.disabled = true;
  if (errEl) errEl.style.display = "none";
  try {
    const res = await fetch("/api/auth/verify-pin", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ pin }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Mã PIN không đúng.");
    const overlay = document.getElementById("pinLockOverlay");
    if (overlay) overlay.style.display = "none";
    if (inp) inp.value = "";
    location.reload();
  } catch (err) {
    if (errEl) {
      errEl.textContent = err.message;
      errEl.style.display = "block";
    }
  } finally {
    if (btn) btn.disabled = false;
  }
}

(function initMobilePwa() {
  if ("serviceWorker" in navigator) {
    window.addEventListener("load", () => {
      navigator.serviceWorker.register("/sw.js").catch(() => {});
    });
  }
  window.addEventListener("DOMContentLoaded", () => {
    checkMobilePinLock();
  });
})();
