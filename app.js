import { initializeApp } from "https://www.gstatic.com/firebasejs/11.1.0/firebase-app.js";
import {
  getAuth,
  onAuthStateChanged,
  signInWithEmailAndPassword,
  signOut,
} from "https://www.gstatic.com/firebasejs/11.1.0/firebase-auth.js";
import {
  collection,
  doc,
  getDoc,
  getDocs,
  getFirestore,
  onSnapshot,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
  where,
  writeBatch,
} from "https://www.gstatic.com/firebasejs/11.1.0/firebase-firestore.js";
import { firebaseConfig } from "./firebase-config.js";

// ==================== MVP 対象スロット定義 ====================
// 将来「24か月（24M_AP / 24M_AX）」や「紙CRF（CRF_SC / CRF_BASE / CRF_OP / CRF_FU / CRF_EV）」を
// 追加するときは、この配列に項目を足すだけでUI・撮影・ファイル名照合がそのまま拡張できます。
const SLOTS = [
  { key: "PRE_AP", label: "術前 AP", timing: "PRE", view: "AP", needsXrDate: false, pair: "PRE_AX" },
  { key: "PRE_AX", label: "術前 軸位", timing: "PRE", view: "AX", needsXrDate: false, pair: "PRE_AP" },
  { key: "POST_AP", label: "術直後 AP", timing: "POST", view: "AP", needsXrDate: false, pair: "POST_AX" },
  { key: "POST_AX", label: "術直後 軸位", timing: "POST", view: "AX", needsXrDate: false, pair: "POST_AP" },
  { key: "12M_AP", label: "12か月 AP", timing: "12M", view: "AP", needsXrDate: true, pair: "12M_AX" },
  { key: "12M_AX", label: "12か月 軸位", timing: "12M", view: "AX", needsXrDate: true, pair: "12M_AP" },
];

const SLOT_MAP = Object.fromEntries(SLOTS.map((s) => [s.key, s]));

const STATUS_LABEL = {
  missing: "⬜ 未撮影",
  reported: "🟡 提出済",
  verified: "✅ 確認済",
  rejected: "🔴 要再提出",
};

const $ = (id) => document.getElementById(id);

const state = {
  auth: null,
  db: null,
  user: null,
  profile: null,        // { role, site_code, email }
  sites: {},            // { "01": { site_code, name, sharepoint_url } }
  cases: [],            // Firestore cases docs
  unsubCases: null,
  unsubSites: null,
  unsubUsers: null,
  usersList: [],

  // 撮影フロー対象
  activeStudyId: null,
  activeSlotKey: null,
  cameraStream: null,
  tiltListening: false,

  // エディタ
  workCanvas: null,
  actions: [],
  tool: "rect",
  drawing: false,
  dragStart: null,
  activeBrush: null,
  crop: { top: 0, bottom: 0, left: 0, right: 0 },

  // 最終生成
  finalBlob: null,
  finalFilename: "",
  finalPreviewUrl: null,

  // 事務局照合プレビュー
  pendingSyncMatches: [],
};

// ==================== ユーティリティ ====================

function showToast(msg) {
  const t = $("toast");
  t.textContent = msg;
  t.classList.remove("hidden");
  clearTimeout(showToast._timer);
  showToast._timer = setTimeout(() => t.classList.add("hidden"), 2800);
}

function escapeHtml(s) {
  return String(s ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function todayYmd() {
  const d = new Date();
  const p = (n) => String(n).padStart(2, "0");
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
}

function compactNow() {
  const d = new Date();
  const p = (n) => String(n).padStart(2, "0");
  return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}-${p(d.getHours())}${p(d.getMinutes())}`;
}

function formatBytes(b) {
  if (b < 1024) return `${b} B`;
  if (b < 1024 * 1024) return `${(b / 1024).toFixed(1)} KB`;
  return `${(b / (1024 * 1024)).toFixed(2)} MB`;
}

function isFirebaseConfigured() {
  return Boolean(firebaseConfig && firebaseConfig.apiKey && firebaseConfig.projectId);
}

function showTopView(viewId) {
  ["viewNotConfigured", "viewLogin", "viewNoProfile", "viewApp"].forEach((id) => {
    $(id).classList.toggle("hidden", id !== viewId);
  });
}

function isAdmin() {
  return state.profile && state.profile.role === "admin";
}

function getCaseById(studyId) {
  return state.cases.find((c) => c.study_id === studyId) || null;
}

function makeEmptySlots() {
  const slots = {};
  SLOTS.forEach((s) => {
    slots[s.key] = { status: "missing", filename: "", xr_date: "", note: "", updated_by: "", updated_at: "" };
  });
  return slots;
}

// ==================== 論理ファイル名生成 & 逆算パーサー ====================

function buildLogicalFilename(studyId, slotKey, xrDate = "") {
  const safeId = studyId.replace(/[^A-Za-z0-9-]/g, "");
  const xrPart = xrDate ? `__XR${xrDate.replace(/-/g, "")}` : "";
  return `${safeId}__${slotKey}${xrPart}__${compactNow()}.jpg`;
}

// SharePoint に保存されたファイル名から { studyId, slotKey, xrDate, filename } を機械解析する
function parseLogicalFilename(rawName) {
  const base = rawName.split("/").pop().split("\\").pop().trim();
  const slotKeysPattern = SLOTS.map((s) => s.key).join("|");
  const re = new RegExp(`^([A-Za-z0-9-]+)__(${slotKeysPattern})(?:__XR(\\d{8}))?(?:__[^.]+)?\\.(jpg|jpeg|png|pdf)$`, "i");
  const m = base.match(re);
  if (!m) return null;
  const xrRaw = m[3] || "";
  const xrDate = xrRaw ? `${xrRaw.slice(0, 4)}-${xrRaw.slice(4, 6)}-${xrRaw.slice(6, 8)}` : "";
  return {
    studyId: m[1].toUpperCase(),
    slotKey: m[2].toUpperCase(),
    xrDate,
    filename: base,
  };
}

// ==================== Firebase 認証・購読 ====================

function cleanupSubscriptions() {
  if (state.unsubCases) { state.unsubCases(); state.unsubCases = null; }
  if (state.unsubSites) { state.unsubSites(); state.unsubSites = null; }
  if (state.unsubUsers) { state.unsubUsers(); state.unsubUsers = null; }
}

async function loadProfileAndStart(user) {
  cleanupSubscriptions();
  state.user = user;
  $("btnSignOut").classList.remove("hidden");

  try {
    const snap = await getDoc(doc(state.db, "users", user.uid));
    if (!snap.exists()) {
      state.profile = null;
      $("noProfileEmail").textContent = user.email || "";
      $("noProfileUid").textContent = user.uid;
      showTopView("viewNoProfile");
      return;
    }

    state.profile = snap.data();
    const admin = isAdmin();

    $("headerSub").textContent = admin
      ? `中央事務局（admin） ・ ${user.email}`
      : `施設 ${state.profile.site_code} ・ ${user.email}`;

    $("tabSync").classList.toggle("hidden", !admin);
    $("tabAdmin").classList.toggle("hidden", !admin);
    $("adminSiteFilter").classList.toggle("hidden", !admin);
    $("addCaseSiteWrap").classList.toggle("hidden", !admin);
    $("casesTitle").textContent = admin ? "全施設 症例・撮影進捗（X線 6項目）" : `自施設（${state.profile.site_code}）症例・撮影進捗`;

    showTopView("viewApp");
    switchMainTab("cases");
    subscribeData();
  } catch (err) {
    showToast(`権限読み込みエラー: ${err.message}`);
    console.error(err);
  }
}

function subscribeData() {
  const admin = isAdmin();

  // 施設マスタ（SharePoint URL）購読
  if (admin) {
    state.unsubSites = onSnapshot(collection(state.db, "sites"), (snap) => {
      const next = {};
      snap.forEach((d) => { next[d.id] = d.data(); });
      state.sites = next;
      renderAdminSiteFilter();
      renderSitesList();
    });
    state.unsubUsers = onSnapshot(collection(state.db, "users"), (snap) => {
      state.usersList = snap.docs.map((d) => ({ uid: d.id, ...d.data() }));
      renderUsersList();
    });
  } else {
    const sc = state.profile.site_code;
    state.unsubSites = onSnapshot(doc(state.db, "sites", sc), (d) => {
      state.sites = d.exists() ? { [sc]: d.data() } : {};
    });
  }

  // 症例＆進捗台帳のリアルタイム購読
  const casesQuery = admin
    ? collection(state.db, "cases")
    : query(collection(state.db, "cases"), where("site_code", "==", state.profile.site_code));

  state.unsubCases = onSnapshot(
    casesQuery,
    (snap) => {
      state.cases = snap.docs.map((d) => d.data());
      renderCasesMatrix();
      if (state.activeStudyId && state.activeSlotKey) {
        renderActiveSlotInfo();
      }
    },
    (err) => {
      showToast(`台帳の取得に失敗: ${err.message}`);
      console.error(err);
    }
  );
}

// ==================== 画面・タブ切替 ====================

function switchMainTab(tabName) {
  exitCaptureFlow(false);
  document.querySelectorAll(".main-tab").forEach((b) => b.classList.toggle("active", b.dataset.tab === tabName));
  ["cases", "sync", "admin"].forEach((t) => {
    const pane = $(`pane${t.charAt(0).toUpperCase() + t.slice(1)}`);
    pane.classList.toggle("active", t === tabName);
  });
}

function renderAdminSiteFilter() {
  const sel = $("adminSiteFilter");
  const prev = sel.value;
  sel.innerHTML = `<option value="ALL">全施設を表示</option>`;
  const codes = new Set([
    ...Object.keys(state.sites),
    ...state.cases.map((c) => c.site_code).filter(Boolean),
  ]);
  [...codes].sort().forEach((code) => {
    const opt = document.createElement("option");
    opt.value = code;
    const label = state.sites[code] ? `${code}：${state.sites[code].name}` : `施設 ${code}`;
    opt.textContent = label;
    sel.appendChild(opt);
  });
  if ([...sel.options].some((o) => o.value === prev)) sel.value = prev;
}

// ==================== タブ1: 症例マトリクス描画 ====================

function renderCasesMatrix() {
  const q = $("caseSearch").value.trim().toLowerCase();
  const siteFilter = isAdmin() ? $("adminSiteFilter").value : "ALL";
  const container = $("casesContainer");
  container.innerHTML = "";

  const filtered = state.cases
    .filter((c) => {
      if (siteFilter !== "ALL" && c.site_code !== siteFilter) return false;
      if (!q) return true;
      return `${c.study_id} ${c.surgery_date || ""} ${c.site_code || ""}`.toLowerCase().includes(q);
    })
    .sort((a, b) => String(b.surgery_date || "").localeCompare(String(a.surgery_date || "")));

  if (filtered.length === 0) {
    container.innerHTML = `
      <div class="case-empty">
        該当する症例がありません。<br />
        右上の <strong>「＋ 症例追加」</strong> から研究 ID と手術日を登録してください。
      </div>
    `;
    return;
  }

  filtered.forEach((c) => {
    const card = document.createElement("div");
    card.className = "case-card";
    const slotsObj = c.slots || {};

    const cellsHtml = SLOTS.map((s) => {
      const slotData = slotsObj[s.key] || { status: "missing" };
      const st = STATUS_LABEL[slotData.status] ? slotData.status : "missing";
      return `
        <button type="button" class="slot-cell ${st}" data-study="${escapeHtml(c.study_id)}" data-slot="${escapeHtml(s.key)}">
          <span class="slot-label">${escapeHtml(s.label)}</span>
          <span class="slot-state">${STATUS_LABEL[st]}</span>
        </button>
      `;
    }).join("");

    card.innerHTML = `
      <div class="case-card-head">
        <div>
          <span class="case-id">${escapeHtml(c.study_id)}</span>
          ${isAdmin() ? `<span class="case-site-pill">施設 ${escapeHtml(c.site_code)}</span>` : ""}
        </div>
        <span class="case-opdate">手術日: ${escapeHtml(c.surgery_date || "未設定")}</span>
      </div>
      <div class="slot-matrix">${cellsHtml}</div>
    `;

    card.querySelectorAll(".slot-cell").forEach((btn) => {
      btn.addEventListener("click", () => {
        openCaptureFlow(btn.dataset.study, btn.dataset.slot);
      });
    });

    container.appendChild(card);
  });
}

// ==================== 撮影・匿名化・提出フロー ====================

function openCaptureFlow(studyId, slotKey) {
  state.activeStudyId = studyId;
  state.activeSlotKey = slotKey;
  state.workCanvas = null;
  state.actions = [];
  state.finalBlob = null;

  document.querySelectorAll(".tab-pane").forEach((p) => p.classList.remove("active"));
  $("viewCaptureFlow").classList.remove("hidden");

  const slotMeta = SLOT_MAP[slotKey];
  $("flowTargetLabel").textContent = `${studyId} ｜ ${slotMeta.label}`;
  $("adminSlotBar").classList.toggle("hidden", !isAdmin());

  const c = getCaseById(studyId);
  const slotData = (c && c.slots && c.slots[slotKey]) || {};

  $("flowXrDateRow").classList.toggle("hidden", !slotMeta.needsXrDate);
  $("flowXrDate").value = slotData.xr_date || (slotMeta.needsXrDate ? todayYmd() : "");

  renderActiveSlotInfo();
  showFlowStep("capture");
  window.scrollTo({ top: 0, behavior: "smooth" });
}

function renderActiveSlotInfo() {
  const c = getCaseById(state.activeStudyId);
  const slotData = (c && c.slots && c.slots[state.activeSlotKey]) || { status: "missing" };
  const box = $("slotInfoBox");
  if (!slotData.status || slotData.status === "missing") {
    box.classList.add("hidden");
    return;
  }
  box.classList.remove("hidden");
  box.classList.toggle("rejected", slotData.status === "rejected");
  const lines = [
    `現在の状態：${STATUS_LABEL[slotData.status] || slotData.status}`,
    slotData.filename ? `記録ファイル名：${slotData.filename}` : "",
    slotData.note ? `事務局コメント：${slotData.note}` : "",
  ].filter(Boolean);
  box.textContent = lines.join("\n");
}

function exitCaptureFlow(restoreCases = true) {
  stopCamera();
  state.activeStudyId = null;
  state.activeSlotKey = null;
  $("viewCaptureFlow").classList.add("hidden");
  if (restoreCases) {
    $("paneCases").classList.add("active");
    document.querySelectorAll(".main-tab").forEach((b) => b.classList.toggle("active", b.dataset.tab === "cases"));
  }
}

function showFlowStep(step) {
  if (step !== "capture") stopCamera();
  $("flowStepCapture").classList.toggle("hidden", step !== "capture");
  $("flowStepEdit").classList.toggle("hidden", step !== "edit");
  $("flowStepSubmit").classList.toggle("hidden", step !== "submit");
  if (step === "edit") redrawEditorCanvas();
}

// カメラ・傾き検知
async function startCamera() {
  try {
    stopCamera();
    const stream = await navigator.mediaDevices.getUserMedia({
      video: { facingMode: { ideal: "environment" }, width: { ideal: 2560 }, height: { ideal: 1920 } },
      audio: false,
    });
    state.cameraStream = stream;
    $("cameraVideo").srcObject = stream;
    $("cameraLaunchArea").classList.add("hidden");
    $("cameraLiveArea").classList.remove("hidden");
  } catch (err) {
    showToast(`カメラ起動不可（HTTPSが必要）: ${err.message}`);
  }
}

function stopCamera() {
  if (state.cameraStream) {
    state.cameraStream.getTracks().forEach((t) => t.stop());
    state.cameraStream = null;
  }
  $("cameraVideo").srcObject = null;
  $("cameraLiveArea").classList.add("hidden");
  $("cameraLaunchArea").classList.remove("hidden");
}

async function enableTiltSensor() {
  if (typeof DeviceOrientationEvent === "undefined") {
    showToast("この端末では傾きセンサーを利用できません");
    return;
  }
  try {
    if (typeof DeviceOrientationEvent.requestPermission === "function") {
      const res = await DeviceOrientationEvent.requestPermission();
      if (res !== "granted") return showToast("センサー許可が拒否されました");
    }
    if (!state.tiltListening) {
      window.addEventListener("deviceorientation", (ev) => {
        if (ev.beta === null || ev.gamma === null) return;
        const tilt = Math.abs(90 - Math.abs(ev.beta));
        const roll = Math.abs(ev.gamma);
        const el = $("tiltIndicator");
        if (tilt <= 10 && roll <= 8) {
          el.textContent = `水平 OK（傾き ${Math.round(tilt)}°）`;
          el.className = "pill-tilt good";
        } else {
          el.textContent = `⚠ 斜め注意（前後 ${Math.round(tilt)}° / 左右 ${Math.round(roll)}°）`;
          el.className = "pill-tilt warn";
        }
      });
      state.tiltListening = true;
    }
    showToast("傾き検知を ON にしました");
  } catch (err) {
    showToast(err.message);
  }
}

// エディタ（切り抜き・黒塗り・90°回転）
function loadSourceIntoEditor(source, w, h) {
  const maxSide = 2048;
  const scale = Math.min(1, maxSide / Math.max(w, h));
  const cw = Math.round(w * scale);
  const ch = Math.round(h * scale);

  const c = document.createElement("canvas");
  c.width = cw;
  c.height = ch;
  c.getContext("2d").drawImage(source, 0, 0, cw, ch);

  state.workCanvas = c;
  state.actions = [];
  resetCropSliders();
  setEditorTool("rect");
  showFlowStep("edit");
}

function resetCropSliders() {
  state.crop = { top: 0, bottom: 0, left: 0, right: 0 };
  ["Top", "Bottom", "Left", "Right"].forEach((d) => {
    $(`crop${d}`).value = "0";
    $(`crop${d}Val`).textContent = "0%";
  });
}

function setEditorTool(tool) {
  state.tool = tool;
  document.querySelectorAll(".tool-tab").forEach((b) => b.classList.toggle("active", b.dataset.tool === tool));
  $("subbarRect").classList.toggle("hidden", tool !== "rect");
  $("subbarBrush").classList.toggle("hidden", tool !== "brush");
  $("subbarCrop").classList.toggle("hidden", tool !== "crop");
  redrawEditorCanvas();
}

function drawActions(ctx, actions) {
  ctx.fillStyle = "#000000";
  ctx.strokeStyle = "#000000";
  ctx.lineCap = "round";
  ctx.lineJoin = "round";
  for (const act of actions) {
    if (act.type === "rect") {
      ctx.fillRect(act.x, act.y, act.w, act.h);
    } else if (act.type === "brush" && act.points.length > 0) {
      ctx.lineWidth = act.size;
      ctx.beginPath();
      ctx.moveTo(act.points[0].x, act.points[0].y);
      for (let i = 1; i < act.points.length; i++) ctx.lineTo(act.points[i].x, act.points[i].y);
      if (act.points.length === 1) {
        ctx.arc(act.points[0].x, act.points[0].y, act.size / 2, 0, Math.PI * 2);
        ctx.fill();
      } else {
        ctx.stroke();
      }
    }
  }
}

function redrawEditorCanvas(previewRect = null) {
  const canvas = $("editorCanvas");
  if (!state.workCanvas) return;
  canvas.width = state.workCanvas.width;
  canvas.height = state.workCanvas.height;
  const ctx = canvas.getContext("2d");
  ctx.clearRect(0, 0, canvas.width, canvas.height);
  ctx.drawImage(state.workCanvas, 0, 0);
  drawActions(ctx, state.actions);
  if (state.activeBrush) drawActions(ctx, [state.activeBrush]);

  if (previewRect) {
    ctx.fillStyle = "rgba(0,0,0,0.75)";
    ctx.fillRect(previewRect.x, previewRect.y, previewRect.w, previewRect.h);
    ctx.strokeStyle = "#facc15";
    ctx.lineWidth = Math.max(3, canvas.width * 0.003);
    ctx.strokeRect(previewRect.x, previewRect.y, previewRect.w, previewRect.h);
  }

  if (state.tool === "crop") {
    const t = Math.round(canvas.height * (state.crop.top / 100));
    const b = Math.round(canvas.height * (state.crop.bottom / 100));
    const l = Math.round(canvas.width * (state.crop.left / 100));
    const r = Math.round(canvas.width * (state.crop.right / 100));
    ctx.fillStyle = "rgba(220,38,38,0.42)";
    ctx.fillRect(0, 0, canvas.width, t);
    ctx.fillRect(0, canvas.height - b, canvas.width, b);
    ctx.fillRect(0, t, l, canvas.height - t - b);
    ctx.fillRect(canvas.width - r, t, r, canvas.height - t - b);
    ctx.strokeStyle = "#facc15";
    ctx.lineWidth = Math.max(3, canvas.width * 0.003);
    ctx.strokeRect(l, t, canvas.width - l - r, canvas.height - t - b);
  }
}

function bakeMasks() {
  if (!state.workCanvas || state.actions.length === 0) return;
  drawActions(state.workCanvas.getContext("2d"), state.actions);
  state.actions = [];
}

function applyCrop() {
  if (!state.workCanvas) return;
  const { top, bottom, left, right } = state.crop;
  if (!top && !bottom && !left && !right) return;
  bakeMasks();
  const w = state.workCanvas.width;
  const h = state.workCanvas.height;
  const sx = Math.round(w * (left / 100));
  const sy = Math.round(h * (top / 100));
  const sw = Math.max(50, w - sx - Math.round(w * (right / 100)));
  const sh = Math.max(50, h - sy - Math.round(h * (bottom / 100)));
  const dst = document.createElement("canvas");
  dst.width = sw;
  dst.height = sh;
  dst.getContext("2d").drawImage(state.workCanvas, sx, sy, sw, sh, 0, 0, sw, sh);
  state.workCanvas = dst;
  resetCropSliders();
  setEditorTool("rect");
  showToast(`切り抜き完了（${sw} × ${sh} px）`);
}

function rotate90() {
  if (!state.workCanvas) return;
  bakeMasks();
  const src = state.workCanvas;
  const dst = document.createElement("canvas");
  dst.width = src.height;
  dst.height = src.width;
  const ctx = dst.getContext("2d");
  ctx.translate(dst.width / 2, dst.height / 2);
  ctx.rotate(Math.PI / 2);
  ctx.drawImage(src, -src.width / 2, -src.height / 2);
  state.workCanvas = dst;
  redrawEditorCanvas();
}

function initEditorCanvasEvents() {
  const canvas = $("editorCanvas");
  const pos = (ev) => {
    const r = canvas.getBoundingClientRect();
    return {
      x: (ev.clientX - r.left) * (canvas.width / r.width),
      y: (ev.clientY - r.top) * (canvas.height / r.height),
    };
  };

  canvas.addEventListener("pointerdown", (ev) => {
    if (!state.workCanvas || state.tool === "crop") return;
    canvas.setPointerCapture(ev.pointerId);
    state.drawing = true;
    const p = pos(ev);
    if (state.tool === "rect") {
      state.dragStart = p;
    } else if (state.tool === "brush") {
      const scale = canvas.width / Math.max(1, canvas.getBoundingClientRect().width);
      state.activeBrush = { type: "brush", size: Number($("brushSize").value) * scale, points: [p] };
      redrawEditorCanvas();
    }
  });

  canvas.addEventListener("pointermove", (ev) => {
    if (!state.drawing) return;
    const p = pos(ev);
    if (state.tool === "rect" && state.dragStart) {
      redrawEditorCanvas({
        x: Math.min(state.dragStart.x, p.x),
        y: Math.min(state.dragStart.y, p.y),
        w: Math.abs(p.x - state.dragStart.x),
        h: Math.abs(p.y - state.dragStart.y),
      });
    } else if (state.tool === "brush" && state.activeBrush) {
      state.activeBrush.points.push(p);
      redrawEditorCanvas();
    }
  });

  const end = (ev) => {
    if (!state.drawing) return;
    const p = pos(ev);
    if (state.tool === "rect" && state.dragStart) {
      const r = {
        type: "rect",
        x: Math.min(state.dragStart.x, p.x),
        y: Math.min(state.dragStart.y, p.y),
        w: Math.abs(p.x - state.dragStart.x),
        h: Math.abs(p.y - state.dragStart.y),
      };
      if (r.w >= 6 && r.h >= 6) state.actions.push(r);
    } else if (state.tool === "brush" && state.activeBrush) {
      state.actions.push(state.activeBrush);
      state.activeBrush = null;
    }
    state.drawing = false;
    state.dragStart = null;
    redrawEditorCanvas();
  };

  canvas.addEventListener("pointerup", end);
  canvas.addEventListener("pointercancel", end);
}

// 最終 JPEG 生成
function finalizeImage() {
  if (!state.workCanvas) return;
  const { top, bottom, left, right } = state.crop;
  if (top || bottom || left || right) applyCrop();

  const out = document.createElement("canvas");
  out.width = state.workCanvas.width;
  out.height = state.workCanvas.height;
  const ctx = out.getContext("2d");
  ctx.drawImage(state.workCanvas, 0, 0);
  drawActions(ctx, state.actions);

  out.toBlob((blob) => {
    if (!blob) return showToast("JPEG 生成に失敗しました");
    if (state.finalPreviewUrl) URL.revokeObjectURL(state.finalPreviewUrl);
    state.finalBlob = blob;
    const slotMeta = SLOT_MAP[state.activeSlotKey];
    const xrDate = slotMeta.needsXrDate ? $("flowXrDate").value : "";
    state.finalFilename = buildLogicalFilename(state.activeStudyId, state.activeSlotKey, xrDate);
    state.finalPreviewUrl = URL.createObjectURL(blob);

    $("finalPreviewImg").src = state.finalPreviewUrl;
    $("finalMeta").innerHTML = `<span>解像度: ${out.width} × ${out.height} px</span><span>${formatBytes(blob.size)} ・ EXIF 消去済</span>`;
    $("generatedFilename").textContent = state.finalFilename;
    $("chkNoPii").checked = false;
    $("chkRightView").checked = false;
    $("reportedDoneBox").classList.add("hidden");
    updateSubmitButtons();

    const testFile = new File([blob], state.finalFilename, { type: "image/jpeg" });
    const canShare = Boolean(navigator.canShare && navigator.canShare({ files: [testFile] }));
    $("btnShareJpeg").classList.toggle("hidden", !canShare);

    if (slotMeta.pair && SLOT_MAP[slotMeta.pair]) {
      $("btnNextPair").textContent = `続けて同じ症例の「${SLOT_MAP[slotMeta.pair].label}」を撮影する →`;
      $("nextPairWrap").classList.remove("hidden");
    } else {
      $("nextPairWrap").classList.add("hidden");
    }

    showFlowStep("submit");
  }, "image/jpeg", 0.92);
}

function updateSubmitButtons() {
  const ok = Boolean(state.finalBlob && $("chkNoPii").checked && $("chkRightView").checked);
  $("btnSaveJpeg").disabled = !ok;
  $("btnShareJpeg").disabled = !ok;
  $("btnOpenSiteSp").disabled = !ok;
  $("btnMarkReported").disabled = !ok;
}

async function updateSlotStatusInFirestore(studyId, slotKey, status, extra = {}) {
  const ref = doc(state.db, "cases", studyId);
  const payload = {
    [`slots.${slotKey}.status`]: status,
    [`slots.${slotKey}.updated_by`]: state.user.email || state.user.uid,
    [`slots.${slotKey}.updated_at`]: new Date().toISOString(),
    updated_at: serverTimestamp(),
  };
  if (extra.filename !== undefined) payload[`slots.${slotKey}.filename`] = extra.filename;
  if (extra.xr_date !== undefined) payload[`slots.${slotKey}.xr_date`] = extra.xr_date;
  if (extra.note !== undefined) payload[`slots.${slotKey}.note`] = extra.note;

  await updateDoc(ref, payload);
}

// ==================== タブ2: 中央事務局 SharePoint フォルダ一括照合 ====================

function runFilenameScan(rawNames) {
  const matches = [];
  const ignored = [];
  const missingCases = [];

  // 同じ studyId + slotKey が複数版ある場合は最新のファイル名を採用
  const latestMap = new Map();

  for (const name of rawNames) {
    const parsed = parseLogicalFilename(name);
    if (!parsed) {
      if (name.trim()) ignored.push(name.trim());
      continue;
    }
    const key = `${parsed.studyId}__${parsed.slotKey}`;
    const prev = latestMap.get(key);
    if (!prev || parsed.filename > prev.filename) {
      latestMap.set(key, parsed);
    }
  }

  for (const parsed of latestMap.values()) {
    const c = getCaseById(parsed.studyId);
    if (!c) {
      missingCases.push(parsed);
      continue;
    }
    const currentStatus = (c.slots && c.slots[parsed.slotKey] && c.slots[parsed.slotKey].status) || "missing";
    matches.push({
      ...parsed,
      currentStatus,
      needsUpdate: currentStatus !== "verified",
    });
  }

  state.pendingSyncMatches = matches;

  const tbody = $("syncTableBody");
  tbody.innerHTML = "";
  matches.sort((a, b) => a.studyId.localeCompare(b.studyId) || a.slotKey.localeCompare(b.slotKey));

  matches.forEach((m) => {
    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td><strong>${escapeHtml(m.studyId)}</strong></td>
      <td>${escapeHtml(SLOT_MAP[m.slotKey].label)}</td>
      <td>${STATUS_LABEL[m.currentStatus] || m.currentStatus}</td>
      <td>${m.needsUpdate ? "<strong>✅ 確認済へ更新</strong>" : "確認済（変更なし）"}</td>
      <td><code>${escapeHtml(m.filename)}</code></td>
    `;
    tbody.appendChild(tr);
  });

  missingCases.forEach((m) => {
    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td><strong>${escapeHtml(m.studyId)}</strong></td>
      <td>${escapeHtml(SLOT_MAP[m.slotKey].label)}</td>
      <td colspan="2">⚠️ 台帳に未登録の研究ID（先に症例追加が必要）</td>
      <td><code>${escapeHtml(m.filename)}</code></td>
    `;
    tbody.appendChild(tr);
  });

  const updateCount = matches.filter((m) => m.needsUpdate).length;
  $("syncSummary").className = "msg-box ok";
  $("syncSummary").textContent = [
    `スキャンしたファイル名数：${rawNames.length} 件`,
    `命名規則に一致：${matches.length + missingCases.length} 件（うち今回 ✅ 確認済へ更新対象：${updateCount} 件）`,
    missingCases.length > 0 ? `台帳未登録の研究 ID：${missingCases.length} 件` : "",
    ignored.length > 0 ? `対象外ファイル（命名規則外）：${ignored.length} 件` : "",
  ].filter(Boolean).join("\n");

  $("btnApplySync").disabled = updateCount === 0;
  $("syncPreviewArea").classList.remove("hidden");
}

async function applySyncToFirestore() {
  const targets = state.pendingSyncMatches.filter((m) => m.needsUpdate);
  if (targets.length === 0) return;

  $("btnApplySync").disabled = true;
  try {
    // 1症例につき複数スロット更新をまとめて writeBatch で反映
    const byStudy = new Map();
    targets.forEach((m) => {
      if (!byStudy.has(m.studyId)) byStudy.set(m.studyId, []);
      byStudy.get(m.studyId).push(m);
    });

    const batch = writeBatch(state.db);
    const nowIso = new Date().toISOString();
    const actor = state.user.email || state.user.uid;

    for (const [studyId, list] of byStudy.entries()) {
      const ref = doc(state.db, "cases", studyId);
      const upd = { updated_at: serverTimestamp() };
      list.forEach((m) => {
        upd[`slots.${m.slotKey}.status`] = "verified";
        upd[`slots.${m.slotKey}.filename`] = m.filename;
        if (m.xrDate) upd[`slots.${m.slotKey}.xr_date`] = m.xrDate;
        upd[`slots.${m.slotKey}.note`] = "";
        upd[`slots.${m.slotKey}.updated_by`] = actor;
        upd[`slots.${m.slotKey}.updated_at`] = nowIso;
      });
      batch.update(ref, upd);
    }

    await batch.commit();
    showToast(`${targets.length} 件を ✅ 中央確認済 に一括更新しました！`);
    $("syncPreviewArea").classList.add("hidden");
  } catch (err) {
    showToast(`一括更新エラー: ${err.message}`);
    $("btnApplySync").disabled = false;
  }
}

// ==================== タブ3: 事務局管理画面 ====================

function renderSitesList() {
  const el = $("sitesList");
  el.innerHTML = "";
  Object.values(state.sites)
    .sort((a, b) => String(a.site_code).localeCompare(String(b.site_code)))
    .forEach((s) => {
      const div = document.createElement("div");
      div.className = "mini-item";
      div.innerHTML = `
        <div><strong>施設 ${escapeHtml(s.site_code)}：${escapeHtml(s.name)}</strong><br /><small>${escapeHtml(s.sharepoint_url || "URL未設定")}</small></div>
        <button type="button" class="btn btn-sm btn-ghost">編集</button>
      `;
      div.querySelector("button").addEventListener("click", () => {
        $("adminSiteCode").value = s.site_code;
        $("adminSiteName").value = s.name;
        $("adminSiteSpUrl").value = s.sharepoint_url || "";
      });
      el.appendChild(div);
    });
}

function renderUsersList() {
  const el = $("usersList");
  el.innerHTML = "";
  state.usersList
    .sort((a, b) => String(a.site_code || "").localeCompare(String(b.site_code || "")))
    .forEach((u) => {
      const div = document.createElement("div");
      div.className = "mini-item";
      div.innerHTML = `
        <div><strong>${escapeHtml(u.email || u.uid)}</strong>（${escapeHtml(u.role)} / 施設: ${escapeHtml(u.site_code)}）<br /><code>${escapeHtml(u.uid)}</code></div>
        <button type="button" class="btn btn-sm btn-ghost">編集</button>
      `;
      div.querySelector("button").addEventListener("click", () => {
        $("adminUserUid").value = u.uid;
        $("adminUserEmail").value = u.email || "";
        $("adminUserRole").value = u.role || "site";
        $("adminUserSiteCode").value = u.site_code || "";
      });
      el.appendChild(div);
    });
}

// ==================== 起動＆イベント結線 ====================

function suggestNextStudyId(siteCode) {
  const prefix = `V65-${siteCode}-`;
  let maxNum = 0;
  state.cases.forEach((c) => {
    if (String(c.study_id).startsWith(prefix)) {
      const n = parseInt(String(c.study_id).slice(prefix.length), 10);
      if (!Number.isNaN(n) && n > maxNum) maxNum = n;
    }
  });
  return `${prefix}${String(maxNum + 1).padStart(3, "0")}`;
}

function bindEvents() {
  // ログイン・ログアウト
  $("loginForm").addEventListener("submit", async (ev) => {
    ev.preventDefault();
    $("loginError").classList.add("hidden");
    $("btnLoginSubmit").disabled = true;
    try {
      await signInWithEmailAndPassword(state.auth, $("loginEmail").value.trim(), $("loginPassword").value);
    } catch (err) {
      $("loginError").textContent = `ログイン失敗: ${err.code || err.message}`;
      $("loginError").classList.remove("hidden");
    } finally {
      $("btnLoginSubmit").disabled = false;
    }
  });

  $("btnSignOut").addEventListener("click", async () => {
    cleanupSubscriptions();
    await signOut(state.auth);
    showToast("ログアウトしました");
  });

  $("btnCopyUid").addEventListener("click", async () => {
    await navigator.clipboard.writeText($("noProfileUid").textContent);
    showToast("UID をコピーしました");
  });

  $("btnReloadProfile").addEventListener("click", () => {
    if (state.user) loadProfileAndStart(state.user);
  });

  // タブ
  document.querySelectorAll(".main-tab").forEach((btn) => {
    btn.addEventListener("click", () => switchMainTab(btn.dataset.tab));
  });

  // 検索・フィルタ
  $("caseSearch").addEventListener("input", renderCasesMatrix);
  $("adminSiteFilter").addEventListener("change", renderCasesMatrix);

  // 新規症例追加
  $("btnOpenAddCase").addEventListener("click", () => {
    const sc = isAdmin() ? ($("adminSiteFilter").value !== "ALL" ? $("adminSiteFilter").value : "01") : state.profile.site_code;
    $("newCaseSiteCode").value = sc;
    $("newCaseStudyId").value = suggestNextStudyId(sc);
    $("newCaseSurgeryDate").value = todayYmd();
    $("addCaseModal").classList.remove("hidden");
  });

  $("btnCloseAddCase").addEventListener("click", () => $("addCaseModal").classList.add("hidden"));

  $("newCaseSiteCode").addEventListener("input", () => {
    const sc = $("newCaseSiteCode").value.trim();
    if (/^\d{2}$/.test(sc)) $("newCaseStudyId").value = suggestNextStudyId(sc);
  });

  $("addCaseForm").addEventListener("submit", async (ev) => {
    ev.preventDefault();
    const siteCode = isAdmin() ? $("newCaseSiteCode").value.trim() : state.profile.site_code;
    const studyId = $("newCaseStudyId").value.trim().toUpperCase();
    const surgeryDate = $("newCaseSurgeryDate").value;

    if (!/^\d{2}$/.test(siteCode)) return showToast("施設コードは 2 桁の数字で入力してください");
    if (!studyId) return showToast("研究 ID を入力してください");
    if (getCaseById(studyId)) return showToast("同じ研究 ID が既に台帳に登録されています");

    try {
      await setDoc(doc(state.db, "cases", studyId), {
        study_id: studyId,
        site_code: siteCode,
        surgery_date: surgeryDate,
        slots: makeEmptySlots(),
        created_at: serverTimestamp(),
        updated_at: serverTimestamp(),
      });
      $("addCaseModal").classList.add("hidden");
      showToast(`${studyId} を台帳に追加しました`);
    } catch (err) {
      showToast(`登録エラー: ${err.message}`);
    }
  });

  // 撮影フロー操作
  $("btnExitFlow").addEventListener("click", () => exitCaptureFlow(true));
  $("btnStartCamera").addEventListener("click", startCamera);
  $("btnCloseCamera").addEventListener("click", stopCamera);
  $("btnToggleGrid").addEventListener("click", () => $("gridLines").classList.toggle("hidden"));
  $("btnEnableTilt").addEventListener("click", enableTiltSensor);

  $("btnShutter").addEventListener("click", () => {
    const v = $("cameraVideo");
    if (!v.videoWidth) return;
    loadSourceIntoEditor(v, v.videoWidth, v.videoHeight);
    stopCamera();
  });

  $("fallbackFileInput").addEventListener("change", (ev) => {
    const f = ev.target.files && ev.target.files[0];
    if (!f) return;
    const url = URL.createObjectURL(f);
    const img = new Image();
    img.onload = () => {
      loadSourceIntoEditor(img, img.naturalWidth, img.naturalHeight);
      URL.revokeObjectURL(url);
    };
    img.src = url;
    ev.target.value = "";
  });

  // 管理者ステータス直接操作
  $("btnAdminVerify").addEventListener("click", async () => {
    await updateSlotStatusInFirestore(state.activeStudyId, state.activeSlotKey, "verified", { note: "" });
    showToast("✅ 中央確認済 に更新しました");
  });
  $("btnAdminReject").addEventListener("click", async () => {
    const reason = prompt("再提出依頼の理由を入力してください（例：軸位像が斜め・氏名映り込みなど）");
    if (reason === null) return;
    await updateSlotStatusInFirestore(state.activeStudyId, state.activeSlotKey, "rejected", { note: reason.trim() });
    showToast("🔴 再提出依頼 に更新しました");
  });
  $("btnAdminReset").addEventListener("click", async () => {
    if (!confirm("この項目を「未撮影」に戻しますか？")) return;
    await updateSlotStatusInFirestore(state.activeStudyId, state.activeSlotKey, "missing", { filename: "", note: "" });
    showToast("⬜ 未撮影 に戻しました");
  });

  // エディタ操作
  initEditorCanvasEvents();
  document.querySelectorAll(".tool-tab").forEach((b) => b.addEventListener("click", () => setEditorTool(b.dataset.tool)));
  ["Top", "Bottom", "Left", "Right"].forEach((d) => {
    const k = d.toLowerCase();
    $(`crop${d}`).addEventListener("input", (ev) => {
      state.crop[k] = Number(ev.target.value);
      $(`crop${d}Val`).textContent = `${state.crop[k]}%`;
      redrawEditorCanvas();
    });
  });
  $("btnCropQuick").addEventListener("click", () => {
    state.crop = { top: 10, bottom: 10, left: 6, right: 6 };
    ["Top", "Bottom"].forEach((d) => { $(`crop${d}`).value = "10"; $(`crop${d}Val`).textContent = "10%"; });
    ["Left", "Right"].forEach((d) => { $(`crop${d}`).value = "6"; $(`crop${d}Val`).textContent = "6%"; });
    redrawEditorCanvas();
  });
  $("btnCropReset").addEventListener("click", () => { resetCropSliders(); redrawEditorCanvas(); });
  $("btnApplyCrop").addEventListener("click", applyCrop);
  $("btnRotate90").addEventListener("click", rotate90);
  $("btnUndo").addEventListener("click", () => { state.actions.pop(); redrawEditorCanvas(); });
  $("btnClearMasks").addEventListener("click", () => { state.actions = []; redrawEditorCanvas(); });
  $("btnRetake").addEventListener("click", () => showFlowStep("capture"));
  $("btnFinalizeEdit").addEventListener("click", finalizeImage);

  // 提出ステップ
  $("chkNoPii").addEventListener("change", updateSubmitButtons);
  $("chkRightView").addEventListener("change", updateSubmitButtons);
  $("btnBackToEdit").addEventListener("click", () => showFlowStep("edit"));

  $("btnCopyFilename").addEventListener("click", async () => {
    await navigator.clipboard.writeText(state.finalFilename);
    showToast("ファイル名をコピーしました");
  });

  $("btnSaveJpeg").addEventListener("click", () => {
    if (!state.finalBlob) return;
    const url = URL.createObjectURL(state.finalBlob);
    const a = document.createElement("a");
    a.href = url;
    a.download = state.finalFilename;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1500);
    showToast("匿名化 JPEG を保存しました（次に ② SharePoint へアップロード）");
  });

  $("btnShareJpeg").addEventListener("click", async () => {
    if (!state.finalBlob) return;
    const file = new File([state.finalBlob], state.finalFilename, { type: "image/jpeg" });
    try {
      await navigator.share({ files: [file], title: state.finalFilename });
    } catch { /* ignore */ }
  });

  $("btnOpenSiteSp").addEventListener("click", () => {
    const c = getCaseById(state.activeStudyId);
    const sc = (c && c.site_code) || state.profile.site_code;
    const spUrl = state.sites[sc] && state.sites[sc].sharepoint_url;
    if (!spUrl) {
      showToast(`施設 ${sc} の SharePoint URL が未登録です（事務局管理で登録できます）`);
      return;
    }
    window.open(spUrl, "_blank", "noopener,noreferrer");
  });

  $("btnMarkReported").addEventListener("click", async () => {
    try {
      const slotMeta = SLOT_MAP[state.activeSlotKey];
      const xrDate = slotMeta.needsXrDate ? $("flowXrDate").value : "";
      await updateSlotStatusInFirestore(state.activeStudyId, state.activeSlotKey, "reported", {
        filename: state.finalFilename,
        xr_date: xrDate,
        note: "",
      });
      $("reportedDoneBox").textContent = `✅ Firebase 台帳を「🟡 提出済」に更新しました（${state.finalFilename}）。\nSharePoint へアップロード済みであれば、端末のダウンロードフォルダ内の一時ファイルは削除してください。`;
      $("reportedDoneBox").classList.remove("hidden");
      showToast("台帳を「🟡 提出済」に更新しました！");
    } catch (err) {
      showToast(`更新エラー: ${err.message}`);
    }
  });

  $("btnNextPair").addEventListener("click", () => {
    const pairKey = SLOT_MAP[state.activeSlotKey] && SLOT_MAP[state.activeSlotKey].pair;
    if (pairKey) openCaptureFlow(state.activeStudyId, pairKey);
  });

  // 中央事務局：SharePoint ファイル名照合
  const handleFileList = (fileList) => {
    const names = [...fileList].map((f) => f.name);
    runFilenameScan(names);
  };
  $("spFolderInput").addEventListener("change", (ev) => {
    if (ev.target.files.length) handleFileList(ev.target.files);
    ev.target.value = "";
  });
  $("spFilesInput").addEventListener("change", (ev) => {
    if (ev.target.files.length) handleFileList(ev.target.files);
    ev.target.value = "";
  });
  $("btnParsePasted").addEventListener("click", () => {
    const lines = $("spPasteInput").value.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
    runFilenameScan(lines);
  });
  $("btnApplySync").addEventListener("click", applySyncToFirestore);

  // 中央事務局：施設・ユーザー登録
  $("siteForm").addEventListener("submit", async (ev) => {
    ev.preventDefault();
    const code = $("adminSiteCode").value.trim();
    if (!/^\d{2}$/.test(code)) return showToast("施設コードは 2 桁の数字です");
    try {
      await setDoc(doc(state.db, "sites", code), {
        site_code: code,
        name: $("adminSiteName").value.trim(),
        sharepoint_url: $("adminSiteSpUrl").value.trim(),
        updated_at: serverTimestamp(),
      });
      showToast(`施設 ${code} の情報を保存しました`);
    } catch (err) {
      showToast(`保存エラー: ${err.message}`);
    }
  });

  $("userForm").addEventListener("submit", async (ev) => {
    ev.preventDefault();
    const uid = $("adminUserUid").value.trim();
    try {
      await setDoc(doc(state.db, "users", uid), {
        email: $("adminUserEmail").value.trim(),
        role: $("adminUserRole").value,
        site_code: $("adminUserSiteCode").value.trim(),
        updated_at: serverTimestamp(),
      });
      showToast("ユーザー権限を保存しました");
    } catch (err) {
      showToast(`保存エラー: ${err.message}`);
    }
  });
}

// ==================== エントリーポイント ====================

function boot() {
  bindEvents();

  if (!isFirebaseConfigured()) {
    showTopView("viewNotConfigured");
    return;
  }

  const app = initializeApp(firebaseConfig);
  state.auth = getAuth(app);
  state.db = getFirestore(app);

  onAuthStateChanged(state.auth, (user) => {
    if (!user) {
      cleanupSubscriptions();
      state.user = null;
      state.profile = null;
      $("btnSignOut").classList.add("hidden");
      $("headerSub").textContent = "台帳: Firebase（非識別のみ） ／ 画像: SharePoint";
      showTopView("viewLogin");
    } else {
      loadProfileAndStart(user);
    }
  });
}

document.addEventListener("DOMContentLoaded", boot);
