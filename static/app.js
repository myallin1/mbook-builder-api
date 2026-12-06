const DRAFT_KEY = "mbook_project_draft_v2";
const TASK_KEY = "mbook_daily_tasks_v1";
const HISTORY_KEY = "mbook_project_history_v1";
const REDO_KEY = "mbook_project_redo_v1";
const PROJECTS_KEY = "mbook_projects_v1";
const ACTIVE_PROJECT_KEY = "mbook_active_project_v1";
const CHITTI_HISTORY_KEY = "mbook_chitti_chat_v1";
const POSITION_KEY = "mbook_last_position_v1";
const RETRIEVED_DOCS_KEY = "mbook_retrieved_docs_v1";

let activeProjectId = localStorage.getItem(ACTIVE_PROJECT_KEY) || "default";
let currentLanguage = localStorage.getItem("mbook_language_v1") || "ta";
let restoringHistory = false;
const collapsedItems = new Set();
let knownTemplateCatalog = [];
let activeTemplateProfile = null;
let commandProjectId = activeProjectId;

function escapeHtml(value) {
    return String(value ?? "")
        .replaceAll("&", "&amp;")
        .replaceAll("<", "&lt;")
        .replaceAll(">", "&gt;")
        .replaceAll('"', "&quot;")
        .replaceAll("'", "&#039;");
}

function scopedKey(base) { return `${base}_${activeProjectId}`; }

/* ==========================================================================
   Sprint 05: Configurable Backend API URL & Availability Gate
   ========================================================================== */
const API_BASE_STORAGE_KEY = "mbook_api_base_url_v1";
const TRUSTED_BACKEND_ORIGINS = [
    "https://mbook-builder-api.onrender.com",
    "http://127.0.0.1:8000",
    "http://localhost:8000",
];
window.backendAvailable = false;

function isApprovedBackendUrl(url) {
    const cleaned = String(url || "").trim().replace(/\/+$/, "");
    if (!cleaned) return true;
    try {
        const u = new URL(cleaned);
        return TRUSTED_BACKEND_ORIGINS.includes(u.origin);
    } catch {
        return false;
    }
}

function _tokenKeyForOrigin(origin) {
    return `mbook_api_token_${origin || window.location.origin}`;
}

function getApiBaseUrl() {
    try {
        const saved = (localStorage.getItem(API_BASE_STORAGE_KEY) || "").trim().replace(/\/+$/, "");
        if (saved && !isApprovedBackendUrl(saved)) {
            localStorage.removeItem(API_BASE_STORAGE_KEY);
            return "";
        }
        return saved;
    } catch {
        return "";
    }
}

(function wrapFetchForBackendBase() {
    const nativeFetch = window.fetch.bind(window);
    window.fetch = async function (input, init) {
        if (typeof input === "string" && input.startsWith("/api/v1/")) {
            const base = getApiBaseUrl();
            if (base && !isApprovedBackendUrl(base)) {
                throw new Error("Blocked unapproved backend URL.");
            }
            const targetOrigin = base ? new URL(base).origin : window.location.origin;
            if (base) input = `${base}${input}`;
            const token = sessionStorage.getItem(_tokenKeyForOrigin(targetOrigin)) || "";
            if (token) {
                init = init ? { ...init } : {};
                const hdrs = new Headers(init.headers || {});
                if (!hdrs.has("X-API-Key")) hdrs.set("X-API-Key", token);
                init.headers = hdrs;
            }
            const res = await nativeFetch(input, init);
            if (res.status === 401 && typeof showStatus === "function") {
                showStatus("Authentication failed (401): Click 'Connect Backend URL' to enter a valid API Access Token.", "error");
            }
            return res;
        }
        return nativeFetch(input, init);
    };
})();

function configureBackendApiUrl() {
    const current = getApiBaseUrl();
    const entered = prompt(
        `Enter Trusted Backend Origin:\nAllowed: ${TRUSTED_BACKEND_ORIGINS.join(", ")}\nLeave blank for same-origin local server:`,
        current || TRUSTED_BACKEND_ORIGINS[0]
    );
    if (entered === null) return;
    const cleaned = entered.trim().replace(/\/+$/, "");
    if (cleaned && !isApprovedBackendUrl(cleaned)) {
        showStatus(`Rejected: Only exact trusted origins are allowed (${TRUSTED_BACKEND_ORIGINS.join(", ")}).`, "error");
        return;
    }
    const targetOrigin = cleaned ? new URL(cleaned).origin : window.location.origin;
    if (cleaned) {
        localStorage.setItem(API_BASE_STORAGE_KEY, targetOrigin);
    } else {
        localStorage.removeItem(API_BASE_STORAGE_KEY);
    }
    const tok = prompt(`Enter API Access Token for ${targetOrigin} (bound strictly to this origin in sessionStorage):`, sessionStorage.getItem(_tokenKeyForOrigin(targetOrigin)) || "");
    if (tok !== null) {
        if (tok.trim()) sessionStorage.setItem(_tokenKeyForOrigin(targetOrigin), tok.trim());
        else sessionStorage.removeItem(_tokenKeyForOrigin(targetOrigin));
    }
    updateAgentBadge();
    if (typeof studioRefreshAiBadge === "function") studioRefreshAiBadge();
}

function updateBackendAvailabilityUI(isOnline) {
    window.backendAvailable = Boolean(isOnline);
    const banner = document.getElementById("backendStatusBanner");
    if (banner) {
        banner.style.display = isOnline ? "none" : "flex";
    }
    document.querySelectorAll("[data-requires-backend='true']").forEach(el => {
        el.disabled = !isOnline;
        if (!isOnline) {
            el.dataset.origTitle = el.dataset.origTitle || el.title || "";
            el.title = "Python FastAPI Backend required (currently offline). Click 'Connect Backend URL' to enable.";
            el.style.opacity = "0.55";
        } else {
            if (el.dataset.origTitle !== undefined) el.title = el.dataset.origTitle;
            el.style.opacity = "";
        }
    });
}

/* ==========================================================================
   Chitti Chatbot System (Adapted from My All in One & Biz App)
   ========================================================================== */
function chittiMessages() {
    try {
        return JSON.parse(localStorage.getItem(scopedKey(CHITTI_HISTORY_KEY)) || "[]");
    } catch {
        return [];
    }
}

function renderChittiChat() {
    const host = document.getElementById("chittiMessages");
    if (!host) return;
    const messages = chittiMessages();
    const defaultMsg = currentLanguage === "ta"
        ? "வணக்கம்! நான் உங்கள் சிட்டி (Chitti). சைட் அளவீடுகள், குறிப்புகள் ஸ்கேன், செல் மாற்றங்களை எனக்கு சொல்லுங்கள்."
        : "Vanakkam! I am Chitti, your M-Book assistant. Tell me what measurement to read, update or scan.";

    host.innerHTML = (messages.length ? messages : [{ role: "assistant", text: defaultMsg }]).map(m => `
        <div class="chitti-message ${escapeHtml(m.role)}">
            ${escapeHtml(m.text)}
        </div>
    `).join("");
    host.scrollTop = host.scrollHeight;
}

function chittiAddMessage(role, message) {
    const text = String(message || "").trim();
    if (!text) return;
    const messages = chittiMessages();
    if (messages.at(-1)?.role === role && messages.at(-1)?.text === text) return;
    messages.push({ role, text, at: new Date().toLocaleTimeString() });
    try {
        localStorage.setItem(scopedKey(CHITTI_HISTORY_KEY), JSON.stringify(messages.slice(-50)));
    } catch { }
    renderChittiChat();
}

function openChittiChat() {
    showWorkspace("mbook");
    const chat = document.getElementById("chittiChat");
    if (chat) {
        chat.scrollIntoView({ behavior: "smooth", block: "center" });
        document.getElementById("agentCommandInput")?.focus();
    }
}

function chittiSuggestion(action) {
    if (action === "scan") {
        document.getElementById("scanPanel")?.scrollIntoView({ behavior: "smooth", block: "start" });
        document.getElementById("measurementFile")?.click();
    } else if (action === "find") {
        openChittiChat();
        const input = document.getElementById("agentCommandInput");
        if (input) {
            input.value = "Find Item ";
            input.focus();
        }
    } else if (action === "undo") {
        undoLastChange();
        chittiAddMessage("assistant", currentLanguage === "ta" ? "முந்தைய மாற்றம் மீட்டமைக்கப்பட்டது." : "Previous change undone.");
    } else if (action === "tasks") {
        showWorkspace("tasks");
        chittiAddMessage("assistant", currentLanguage === "ta" ? "இன்றைய சைட் பணிகள் திறக்கப்பட்டது." : "Opened today's site tasks.");
    } else if (action === "rate") {
        openChittiChat();
        const input = document.getElementById("agentCommandInput");
        if (input) {
            input.value = "Earth work விலை என்ன";
            input.focus();
        }
    }
}

/* ==========================================================================
   Project Management & Work Files
   ========================================================================== */
function getProjects() {
    try {
        return JSON.parse(localStorage.getItem(PROJECTS_KEY) || '[{"id":"default","name":"Current Project"}]');
    } catch {
        return [{ id: "default", name: "Current Project" }];
    }
}

function touchProject() {
    const projects = getProjects();
    const project = projects.find(entry => entry.id === activeProjectId);
    if (project) {
        project.updated_at = new Date().toISOString();
        project.name = String(projectData.header?.work_name || project.name).trim() || project.name;
        localStorage.setItem(PROJECTS_KEY, JSON.stringify(projects));
    }
}

function renderProjectSelector() {
    const select = document.getElementById("projectSelector");
    if (select) {
        select.innerHTML = getProjects().map(p => `
            <option value="${escapeHtml(p.id)}" ${p.id === activeProjectId ? "selected" : ""}>${escapeHtml(p.name)}</option>
        `).join("");
    }
}

function createProject() {
    const name = prompt(currentLanguage === "ta" ? "புதிய திட்டப் பெயர் (Work Name):" : "New project name:");
    if (!name?.trim()) return;
    const projects = getProjects();
    const id = `p_${Date.now()}`;
    projects.push({ id, name: name.trim(), updated_at: new Date().toISOString() });
    localStorage.setItem(PROJECTS_KEY, JSON.stringify(projects));
    activeProjectId = id;
    commandProjectId = id;
    localStorage.setItem(ACTIVE_PROJECT_KEY, id);
    projectData = {
        header: { corporation: "ERODE CITY MUNICIPAL CORPORATION", zone: "ZONE-III", work_name: name.trim(), sheet_title: name.trim() },
        items: [],
        custom_columns: []
    };
    localStorage.setItem(scopedKey(DRAFT_KEY), JSON.stringify(projectData));
    localStorage.removeItem(scopedKey(HISTORY_KEY));
    localStorage.removeItem(scopedKey(REDO_KEY));
    populateHeader();
    renderProjectSelector();
    renderItems();
    saveDraft();
    chittiAddMessage("assistant", currentLanguage === "ta" ? `புதிய திட்டம் '${name.trim()}' உருவாக்கப்பட்டது.` : `New project '${name.trim()}' created.`);
}

function switchProject(id) {
    if (id === activeProjectId) return;
    activeProjectId = id;
    commandProjectId = id;
    localStorage.setItem(ACTIVE_PROJECT_KEY, id);
    restoringHistory = true;
    if (!restoreDraft()) {
        const project = getProjects().find(p => p.id === id);
        projectData = { header: { work_name: project?.name || "" }, items: [], custom_columns: [] };
    }
    populateHeader();
    renderItems();
    restoringHistory = false;
    renderProjectSelector();
    renderTasks();
    renderChittiChat();
    updateReviewPanel();
}

function renderWorkFiles() {
    const host = document.getElementById("workFilesList");
    if (!host) return;
    const list = getProjects().filter(p => localStorage.getItem(`${DRAFT_KEY}_${p.id}`)).sort((a, b) => String(b.updated_at || "").localeCompare(String(a.updated_at || "")));
    host.innerHTML = list.length ? list.map(p => {
        const id = escapeHtml(p.id);
        const name = escapeHtml(p.name);
        const updated = p.updated_at ? new Date(p.updated_at).toLocaleString() : "Earlier work";
        return `
            <div class="history-entry" style="display:flex;justify-content:space-between;align-items:center;padding:10px 0;border-bottom:1px solid #e2e8f0;">
                <div>
                    <b>${name}</b><br>
                    <small style="color:var(--text-sub);">${escapeHtml(updated)}${p.id === activeProjectId ? " • <span style='color:var(--secondary);font-weight:bold'>Active</span>" : ""}</small>
                </div>
                <div style="display:flex;gap:6px;flex-wrap:wrap;">
                    <button class="btn btn-primary btn-sm" onclick="openWorkFile('${id}')">Open</button>
                    <button class="btn btn-secondary btn-sm" onclick="renameWorkFile('${id}')">Rename</button>
                    <button class="btn btn-success btn-sm" onclick="shareWorkFile('${id}')">Share</button>
                </div>
            </div>
        `;
    }).join("") : "<p>No saved work files found.</p>";
}

function openWorkFiles() {
    renderWorkFiles();
    document.getElementById("workFilesModal").hidden = false;
}

function closeWorkFiles() {
    document.getElementById("workFilesModal").hidden = true;
}

function openWorkFile(id) {
    if (!getProjects().some(p => p.id === id)) return;
    switchProject(id);
    closeWorkFiles();
    showWorkspace("mbook");
    showStatus("Work restored where you left off.", "success");
}

function renameWorkFile(id) {
    const projects = getProjects();
    const project = projects.find(p => p.id === id);
    if (!project) return;
    const name = prompt(currentLanguage === "ta" ? "திட்டத்தின் புதிய பெயர்:" : "Work file name:", project.name)?.trim();
    if (!name) return;
    project.name = name;
    localStorage.setItem(PROJECTS_KEY, JSON.stringify(projects));
    if (id === activeProjectId) {
        projectData.header ||= {};
        projectData.header.work_name = name;
        populateHeader();
        saveDraft();
    } else {
        const key = `${DRAFT_KEY}_${id}`;
        const saved = localStorage.getItem(key);
        if (saved) {
            try {
                const data = JSON.parse(saved);
                data.header ||= {};
                data.header.work_name = name;
                localStorage.setItem(key, JSON.stringify(data));
            } catch { }
        }
    }
    renderProjectSelector();
    renderWorkFiles();
}

async function shareWorkFile(id) {
    if (!getProjects().some(p => p.id === id)) return;
    if (id !== activeProjectId) switchProject(id);
    closeWorkFiles();
    try {
        syncHeader();
        saveDraft();
        const workName = projectData.header?.work_name || "MBook_Measurement";
        showStatus("Preparing official Excel for WhatsApp sharing...", "success");
        const response = await fetch("/api/v1/export-excel", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify(projectData)
        });
        if (!response.ok) throw new Error("Excel generation failed.");
        const safeName = String(workName).replace(/[^a-zA-Z0-9_-]/g, "_");
        const blob = await response.blob();
        const file = new File([blob], `${safeName}_Audited.xlsx`, { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
        if (navigator.canShare?.({ files: [file] }) && navigator.share) {
            await navigator.share({ files: [file], title: workName, text: `${workName} - Civil M-Book & Working Sheet` });
            showStatus("WhatsApp share sheet opened.", "success");
        } else {
            const url = URL.createObjectURL(file);
            const link = document.createElement("a");
            link.href = url;
            link.download = file.name;
            document.body.appendChild(link);
            link.click();
            link.remove();
            setTimeout(() => URL.revokeObjectURL(url), 1000);
            showStatus("Excel downloaded. Attach it directly in WhatsApp.", "success");
            alert(currentLanguage === "ta"
                ? "எக்ஸெல் கோப்பு பதிவிறக்கம் செய்யப்பட்டது. வாட்ஸ்அப்பில் நேரடியாக இணைத்து அனுப்பவும்."
                : "Excel downloaded. Attach it in WhatsApp to share.");
        }
    } catch (error) {
        if (error.name !== "AbortError") showStatus(error.message, "error");
    }
}

function showResumeChoice() {
    const project = getProjects().find(p => p.id === activeProjectId);
    const workName = project?.name || projectData.header?.work_name || "Saved work";
    const el = document.getElementById("resumeWorkName");
    if (el) el.textContent = `${workName} (கடைசியாக சேமிக்கப்பட்ட வேலை)`;
    const modal = document.getElementById("resumeModal");
    if (modal) modal.hidden = false;
}

function continueSavedWork() {
    const modal = document.getElementById("resumeModal");
    if (modal) modal.hidden = true;
    let position = {};
    try {
        position = JSON.parse(localStorage.getItem(scopedKey(POSITION_KEY)) || "{}");
    } catch { }
    showWorkspace(position.workspace === "tasks" ? "tasks" : "mbook");
    requestAnimationFrame(() => window.scrollTo({ top: Math.max(0, Number(position.scrollY) || 0), behavior: "smooth" }));
    showStatus("Continuing saved work.", "success");
    chittiAddMessage("assistant", currentLanguage === "ta" ? "நீங்கள் விட்ட இடத்திலிருந்தே தொடர்கிறீர்கள்." : "Continuing right where you stopped.");
}

function startNewWork() {
    const modal = document.getElementById("resumeModal");
    if (modal) modal.hidden = true;
    createProject();
}

/* ==========================================================================
   Project Backup & Restore (JSON / Provenance Bundle)
   ========================================================================== */
function backupProject() {
    syncHeader();
    saveDraft();
    const backupData = {
        version: "2.0",
        exported_at: new Date().toISOString(),
        project: projectData,
        tasks: tasks(),
        chitti: chittiMessages(),
        history: readSnapshots(HISTORY_KEY)
    };
    const jsonStr = JSON.stringify(backupData, null, 2);
    const blob = new Blob([jsonStr], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    const safeName = (projectData.header?.work_name || "MBook_Project").replace(/[^a-zA-Z0-9_-]/g, "_");
    a.href = url;
    a.download = `${safeName}_Backup_${new Date().toISOString().slice(0, 10)}.json`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    showStatus("Full project backup downloaded.", "success");
}

function restoreProjectBackup(file) {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = e => {
        try {
            const data = JSON.parse(e.target.result);
            if (!data.project || !data.project.header) throw new Error("Invalid backup JSON format");
            if (!confirm(currentLanguage === "ta" ? "இந்த பேக்கப்பை மீட்டமைக்க விரும்புகிறீர்களா? தற்போதைய தரவு மாற்றப்படும்." : "Restore this project backup? Current unsaved changes will be replaced.")) return;

            projectData = data.project;
            if (data.tasks) saveTasks(data.tasks);
            if (data.chitti) localStorage.setItem(scopedKey(CHITTI_HISTORY_KEY), JSON.stringify(data.chitti));
            if (data.history) localStorage.setItem(scopedKey(HISTORY_KEY), JSON.stringify(data.history));

            populateHeader();
            renderItems();
            saveDraft();
            renderTasks();
            renderChittiChat();
            updateReviewPanel();
            showStatus("Project backup restored successfully.", "success");
            chittiAddMessage("assistant", currentLanguage === "ta" ? "பேக்கப் வெற்றிகரமாக மீட்டமைக்கப்பட்டது!" : "Project backup restored!");
        } catch (err) {
            alert("Backup restore failed: " + err.message);
        }
    };
    reader.readAsText(file);
}

/* ==========================================================================
   Original Note Provenance & Source Viewer
   ========================================================================== */
function closeRowSource() {
    const modal = document.getElementById("sourceModal");
    if (modal) modal.hidden = true;
}

function viewRowSource(itemIdx, pageIdx, rowIdx) {
    const row = projectData.items[itemIdx]?.pages[pageIdx]?.measurements[rowIdx];
    if (!row) return;
    const modal = document.getElementById("sourceModal");
    const view = document.getElementById("sourceModalView");
    const label = document.getElementById("sourceModalLabel");
    if (!modal || !view) return;

    label.textContent = `Original Note: ${row.source_file || "Site Note"} (Page ${row.source_page || 1})`;
    view.innerHTML = `
        <div style="padding:10px;background:#f8fafc;border-radius:8px;margin-bottom:10px;">
            <b>Row:</b> ${escapeHtml(row.description)}<br>
            <b>Dimensions:</b> ${escapeHtml(row.nos_1 ?? 1)} x ${escapeHtml(row.nos_2 ?? 1)} x ${escapeHtml(row.length ?? "-")} x ${escapeHtml(row.breadth ?? "-")} x ${escapeHtml(row.depth_text ?? row.depth ?? "-")}<br>
            <b>Confidence:</b> <span class="badge ${Number(row.confidence) < 0.6 ? "badge-danger" : "badge-success"}">${(Number(row.confidence ?? 1) * 100).toFixed(0)}%</span>
        </div>
        <p style="color:var(--text-sub);"><small>Visual provenance stored in session storage.</small></p>
    `;
    modal.hidden = false;
}

/* ==========================================================================
   Audit & Review Panel (Pre-export Verification)
   ========================================================================== */
function updateReviewPanel() {
    const panel = document.getElementById("reviewPanel");
    const countEl = document.getElementById("reviewCount");
    const issuesEl = document.getElementById("reviewIssues");
    if (!panel || !issuesEl) return;

    const issues = [];
    (projectData.items || []).forEach((item, itemIdx) => {
        (item.pages || []).forEach((page, pageIdx) => {
            const pageName = page.page_name || `Page ${pageIdx + 1}`;
            let pageTotal = 0;
            const signatures = new Set();
            (page.measurements || []).forEach((row, rowIdx) => {
                const qty = calculateRowQty(row);
                pageTotal += qty;
                if (isMeasurementIncomplete(row)) {
                    issues.push({ type: "incomplete", text: `Item ${item.sl_no || itemIdx + 1} (${pageName}), Row ${rowIdx + 1}: Incomplete Measurement — Review Required` });
                }

                const sig = [row.description, row.nos_1, row.nos_2, row.length, row.breadth, row.depth_text ?? row.depth].join("|").toLowerCase();
                if (sig !== "|||||" && signatures.has(sig)) {
                    issues.push({ type: "duplicate", text: `Item ${item.sl_no || itemIdx + 1} (${pageName}): Repeated measurement "${row.description}"` });
                }
                signatures.add(sig);

                if (row.confidence !== null && row.confidence !== undefined && Number(row.confidence) < 0.65) {
                    issues.push({ type: "confidence", text: `Item ${item.sl_no || itemIdx + 1} (${pageName}): Low scan confidence (${(Number(row.confidence) * 100).toFixed(0)}%) on "${row.description}"` });
                }
            });

            const noteTotal = toNullableNumber(page.note_total);
            if (noteTotal !== null && Math.abs(noteTotal - pageTotal) > 0.01) {
                issues.push({ type: "mismatch", text: `Item ${item.sl_no || itemIdx + 1} (${pageName}): Note Total (${noteTotal.toFixed(2)}) ≠ Calculated (${pageTotal.toFixed(2)})` });
            }
        });
    });

    if (countEl) {
        countEl.textContent = issues.length ? `(${issues.length} warnings — Review Required)` : "(All Verified ✓)";
        countEl.style.color = issues.length ? "var(--danger)" : "var(--secondary)";
    }
    issuesEl.innerHTML = issues.length
        ? issues.map(iss => `<div class="status-message ${iss.type === "confidence" ? "warning" : "error"}" style="margin:4px 0;">⚠ ${escapeHtml(iss.text)}</div>`).join("")
        : "<p style='color:var(--secondary);font-weight:600;'>✓ No calculation mismatches or duplicate entries detected. Clean for official export.</p>";
}

/* ==========================================================================
   Data Helpers & Arithmetic Engine
   ========================================================================== */
function toNullableNumber(value) {
    if (value === "" || value === null || value === undefined) return null;
    const number = Number(value);
    return Number.isFinite(number) ? number : null;
}

function customColumns() { return projectData.custom_columns || []; }

function addCustomColumn() {
    const name = prompt(currentLanguage === "ta" ? "புதிய காலம் பெயர் (எ.கா: தரை / Floor, தடிமன் / Dia):" : "Column name (example: Floor, Steel Dia, Location):");
    if (!name?.trim()) return;
    projectData.custom_columns ||= [];
    projectData.custom_columns.push({ id: `custom_${Date.now()}`, name: name.trim(), type: "text" });
    renderItems(); saveDraft();
}

function removeCustomColumn() {
    const columns = customColumns();
    if (!columns.length) return alert("No custom columns to remove.");
    const name = prompt(`Column to remove: ${columns.map(c => c.name).join(", ")}`);
    const target = columns.find(c => c.name.toLowerCase() === String(name || "").trim().toLowerCase());
    if (!target) return;
    projectData.custom_columns = columns.filter(c => c.id !== target.id);
    projectData.items.forEach(item => (item.pages || []).forEach(page => (page.measurements || []).forEach(row => { if (row.custom) delete row.custom[target.id]; })));
    renderItems(); saveDraft();
}

function updateCustomValue(itemIdx, pageIdx, rowIdx, columnId, value) {
    const row = projectData.items[itemIdx].pages[pageIdx].measurements[rowIdx];
    row.custom ||= {}; row.custom[columnId] = value; saveDraft();
}

function safeEvaluateExpression(input) {
    const source = String(input ?? "").trim().replace(/^=/, "");
    if (!source || !/^[0-9+\-*/().\s]+$/.test(source)) {
        throw new Error("Only numbers and + - * / ( ) are allowed");
    }
    let pos = 0;
    const skip = () => { while (/\s/.test(source[pos] || "")) pos += 1; };
    const expression = () => {
        let value = term();
        skip();
        while (source[pos] === "+" || source[pos] === "-") {
            const op = source[pos++];
            const rhs = term();
            value = op === "+" ? value + rhs : value - rhs;
            skip();
        }
        return value;
    };
    const term = () => {
        let value = factor();
        skip();
        while (source[pos] === "*" || source[pos] === "/") {
            const op = source[pos++];
            const rhs = factor();
            if (op === "/" && rhs === 0) throw new Error("Division by zero");
            value = op === "*" ? value * rhs : value / rhs;
            skip();
        }
        return value;
    };
    const factor = () => {
        skip();
        if (source[pos] === "+" || source[pos] === "-") {
            const sign = source[pos++] === "-" ? -1 : 1;
            return sign * factor();
        }
        if (source[pos] === "(") {
            pos += 1;
            const value = expression();
            skip();
            if (source[pos] !== ")") throw new Error("Missing closing bracket");
            pos += 1;
            return value;
        }
        const match = source.slice(pos).match(/^(?:\d+(?:\.\d*)?|\.\d+)/);
        if (!match) throw new Error("Invalid number");
        pos += match[0].length;
        return Number(match[0]);
    };
    const result = expression();
    skip();
    if (pos !== source.length || !Number.isFinite(result)) throw new Error("Invalid expression");
    return result;
}

function showStatus(message, type = "") {
    const el = document.getElementById("statusMessage");
    if (!el) return;
    el.textContent = message;
    el.className = `status-message ${type}`.trim();
}

/* ==========================================================================
   Measurement Scan Extraction & Preview
   ========================================================================== */
function renderExtractionPreview(result) {
    const box = document.getElementById("extractionPreview");
    const rows = result?.preview?.rows || [];
    box.hidden = false;
    if (!rows.length) { box.innerHTML = "<b>No measurement rows detected.</b>"; return; }
    box.innerHTML = `<b>Review before adding (${rows.length} rows)</b><div class="preview-row" style="display:grid;grid-template-columns:50px 2fr 1fr 1fr 1fr 1fr 1.5fr 1fr;gap:6px;font-weight:bold;padding:6px 0;"><b>Page</b><b>Description</b><b>Nos</b><b>Nos</b><b>L</b><b>B</b><b>D</b><b>Confidence</b></div>` + rows.map((row, i) => `
        <div class="preview-row" data-row="${i}" style="display:grid;grid-template-columns:50px 2fr 1fr 1fr 1fr 1fr 1.5fr 1fr;gap:6px;margin-bottom:4px;">
            <span>${escapeHtml(row.source_page ?? "?")}</span>
            <input value="${escapeHtml(row.description)}" class="form-control" style="padding:4px;">
            <input type="number" step="any" value="${escapeHtml(row.nos_1)}" class="form-control" style="padding:4px;">
            <input type="number" step="any" value="${escapeHtml(row.nos_2)}" class="form-control" style="padding:4px;">
            <input type="number" step="any" value="${escapeHtml(row.length)}" class="form-control" style="padding:4px;">
            <input type="number" step="any" value="${escapeHtml(row.breadth)}" class="form-control" style="padding:4px;">
            <input value="${escapeHtml(row.depth_text ?? row.depth)}" class="form-control" style="padding:4px;">
            <span>${row.confidence == null ? "?" : (Number(row.confidence) * 100).toFixed(0) + "%"}</span>
        </div>
    `).join("") + `<div style="margin-top:10px; display:flex; gap:8px;"><button class="btn btn-success" onclick="approveExtraction()">Approve & Add to Excel</button><button class="btn btn-secondary" onclick="cancelExtraction()">Cancel</button></div>`;

    rows.forEach((row, i) => {
        const hasConf = row.confidence != null;
        const confidence = Number(row.confidence ?? 0);
        const node = box.querySelector(`[data-row="${i}"]`);
        const cls = !hasConf ? "confidence-low" : confidence < 0.6 ? "confidence-low" : confidence < 0.8 ? "confidence-medium" : "confidence-high";
        if (node && cls) node.classList.add(cls);
    });
    window.pendingExtraction = { ...result, projectId: result.projectId ?? activeProjectId };
}

function cancelExtraction() {
    window.pendingExtraction = null;
    const box = document.getElementById("extractionPreview");
    if (box) { box.hidden = true; box.innerHTML = ""; }
    const status = document.getElementById("extractionStatus");
    if (status) status.textContent = "Pending extraction cancelled.";
}

async function extractMeasurementFile() {
    const files = [...document.getElementById("measurementFile").files];
    const status = document.getElementById("extractionStatus");
    if (!files.length) { status.textContent = "Choose one or more photo pages first."; status.className = "status-message error"; return; }
    if (files.length > 25) { status.textContent = "Maximum 25 image pages per scan."; status.className = "status-message error"; return; }
    const requestProjectId = activeProjectId;
    const isPdf = files.length === 1 && files[0].type === "application/pdf";
    const form = new FormData();
    if (isPdf) form.append("file", files[0]); else files.forEach(file => form.append("files", file));
    form.append("instruction", document.getElementById("extractionInstruction").value);
    status.textContent = "Reading file and preparing preview..."; status.className = "status-message";
    try {
        const health = await fetch("/api/v1/health").then(r => r.json()).catch(() => ({}));
        const endpoint = isPdf ? "/api/v1/extract-measurement" : (health.deepseek_configured ? "/api/v1/assistant-scan" : "/api/v1/extract-measurements-batch");
        const response = await fetch(endpoint, { method: "POST", body: form });
        const result = await response.json(); if (!response.ok) throw new Error(result.detail || "Extraction failed");
        if (requestProjectId !== activeProjectId) { status.textContent = "Project changed during scan; results discarded."; status.className = "status-message error"; return; }
        result.projectId = requestProjectId;
        renderExtractionPreview(result); status.textContent = "Preview ready. Verify every value before approval."; status.className = "status-message success";
        chittiAddMessage("assistant", currentLanguage === "ta" ? "அளவீடுகள் படிக்கப்பட்டுவிட்டன! சரிபார்த்துவிட்டு 'Approve' பட்டனைத் தட்டவும்." : "Measurements extracted! Review the preview and click Approve.");
    } catch (error) { status.textContent = error.message; status.className = "status-message error"; }
}

function approveExtraction() {
    const result = window.pendingExtraction; if (!result?.preview?.rows?.length) return;
    if (result.projectId && result.projectId !== activeProjectId) {
        cancelExtraction();
        document.getElementById("extractionStatus").textContent = "Project changed; pending extraction was discarded.";
        return;
    }
    const itemIdx = Number(document.getElementById("extractionItem").value || 0);
    const pageIdx = Number(document.getElementById("extractionPage").value || 0);
    const page = projectData.items[itemIdx]?.pages?.[pageIdx];
    if (!page) { document.getElementById("extractionStatus").textContent = "Choose the item and page before adding these rows."; return; }
    const rowNodes = [...document.querySelectorAll("#extractionPreview .preview-row[data-row]")];
    result.preview.rows.forEach((row, i) => {
        const inputs = rowNodes[i].querySelectorAll("input");
        row.description = inputs[0].value; row.nos_1 = toNullableNumber(inputs[1].value); row.nos_2 = toNullableNumber(inputs[2].value); row.length = toNullableNumber(inputs[3].value); row.breadth = toNullableNumber(inputs[4].value);
        const depth = inputs[5].value.trim(); row.depth_text = /[+*/()]/.test(depth) ? depth : null; row.depth_calc = row.depth_text ? `=${depth}` : null; row.depth = row.depth_text ? null : toNullableNumber(depth);
        const rowSourceFile = row.source_file || result.files?.[Math.max(0, Number(row.source_page || 1) - 1)] || result.filename;
        page.measurements.push({
            description: row.description,
            nos_1: row.nos_1,
            operator: row.operator || "x",
            nos_2: row.nos_2,
            length: row.length,
            breadth: row.breadth,
            depth: row.depth,
            depth_text: row.depth_text,
            depth_calc: row.depth_calc,
            direct_qty: row.direct_qty,
            source_file: rowSourceFile,
            source_page: row.source_page || 1,
            confidence: row.confidence ?? null
        });
    });
    const approvedCount = result.preview.rows.length;
    window.pendingExtraction = null;
    renderItems(); saveDraft(); updateReviewPanel();
    const previewBox = document.getElementById("extractionPreview");
    previewBox.hidden = true; previewBox.innerHTML = "";
    document.getElementById("measurementFile").value = "";
    document.getElementById("extractionInstruction").value = "";
    document.getElementById("extractionStatus").textContent = `Approved ${approvedCount} rows for Item ${itemIdx + 1}, ${page.page_name || "page"}.`;
    chittiAddMessage("assistant", currentLanguage === "ta" ? `${approvedCount} அளவீட்டு வரிகள் Item ${itemIdx + 1}-ல் சேர்க்கப்பட்டன!` : `Approved ${approvedCount} rows into Item ${itemIdx + 1}.`);
}

/* ==========================================================================
   Workbook Profiles & Templates
   ========================================================================== */
async function loadTemplateCatalog() {
    const select = document.getElementById("templateChoice"); if (!select) return;
    try { const response = await fetch("/api/v1/templates"); const body = await response.json(); knownTemplateCatalog = body.templates || []; select.innerHTML = knownTemplateCatalog.map(profile => `<option value="${escapeHtml(profile.id)}">${escapeHtml(profile.label)}</option>`).join(""); }
    catch { select.innerHTML = "<option value=\"\">Samples unavailable</option>"; }
}

function renderTemplateProfile(profile) {
    activeTemplateProfile = profile; const host = document.getElementById("templateReport");
    const sheets = profile?.sheets || []; if (!sheets.length) { host.textContent = "No sheet details were found."; return; }
    host.className = "";
    host.innerHTML = `<h4>${escapeHtml(profile.file || "Workbook")}</h4>` + sheets.map((sheet, index) => {
        const headings = sheet.headings || sheet.top_headers || []; const formulas = sheet.formulas || [];
        const headerText = headings.slice(0, 16).map(h => `${h.cell}: ${h.value}`).join(" · ");
        const formulaText = formulas.slice(0, 5).map(f => `${f.cell} ${f.formula}`).join(" | ");
        return `<details class="task-card"><summary><b>${escapeHtml(sheet.name)}</b> · ${escapeHtml(sheet.dimensions || "")} · ${sheet.formula_count ?? formulas.length} formulas</summary><p><b>Headings:</b> ${escapeHtml(headerText || "None detected")}</p><p><b>Formula samples:</b> ${escapeHtml(formulaText || "No formulas detected")}</p><p><b>Merged cells:</b> ${escapeHtml((sheet.merged_ranges || []).slice(0, 8).join(", ") || "None")}</p><button class="btn btn-secondary btn-sm" onclick="applyDetectedHeadings(${index})">Add detected headings as columns</button></details>`;
    }).join("");
}

async function inspectKnownTemplate() {
    const id = document.getElementById("templateChoice").value; const choice = knownTemplateCatalog.find(profile => profile.id === id); const host = document.getElementById("templateReport");
    if (!choice) { host.textContent = "Choose a sample workbook first."; return; }
    host.textContent = "Reading workbook profile…";
    try { const response = await fetch("/api/v1/templates"); const body = await response.json(); const profile = (body.templates || []).find(value => value.id === id); renderTemplateProfile(profile); }
    catch (error) { host.textContent = error.message; }
}

async function inspectUploadedTemplate() {
    const file = document.getElementById("templateWorkbook").files[0]; const host = document.getElementById("templateReport");
    if (!file) { host.textContent = "Choose an .xlsx workbook first."; return; }
    host.textContent = "Reading workbook…"; const form = new FormData(); form.append("file", file);
    try { const response = await fetch("/api/v1/analyze-template", { method: "POST", body: form }); const profile = await response.json(); if (!response.ok) throw new Error(profile.detail || "Workbook could not be read."); renderTemplateProfile(profile); }
    catch (error) { host.textContent = error.message; }
}

function applyDetectedHeadings(sheetIndex) {
    const sheet = activeTemplateProfile?.sheets?.[sheetIndex]; if (!sheet) return;
    const headers = (sheet.headings || sheet.top_headers || []).map(value => String(value.value || "").trim()).filter(value => value && !value.startsWith("="));
    const names = [...new Set(headers)].filter(name => !customColumns().some(column => column.name.toLowerCase() === name.toLowerCase())).slice(0, 12);
    if (!names.length) { showStatus("No new headings to add."); return; }
    projectData.custom_columns ||= []; names.forEach(name => projectData.custom_columns.push({ id: `custom_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`, name, type: "text" }));
    renderItems(); saveDraft(); showStatus(`${names.length} headings added as editable columns.`, "success");
}

function setExportLayout(layout) {
    projectData.export_layout = layout;
    saveDraft(); showStatus(layout === "hospital_abstract" ? "Abstract layout selected." : "Working Sheet layout selected.", "success");
}
function setAbstractAdjustment(field, value) {
    projectData.abstract_adjustments ||= {}; projectData.abstract_adjustments[field] = toNullableNumber(value) || 0; saveDraft();
}
function syncExportLayoutControls() {
    const layout = document.getElementById("exportLayout"); if (!layout) return;
    layout.value = projectData.export_layout || "working_sheet";
    document.getElementById("abstractPercentage").value = projectData.abstract_adjustments?.percentage ?? 0;
    document.getElementById("abstractAllowance").value = projectData.abstract_adjustments?.allowance ?? 0;
}

/* ==========================================================================
   Header Sync & Draft Persistence
   ========================================================================== */
function syncHeader() {
    projectData.header ||= {};
    projectData.header.corporation = document.getElementById("corpInput")?.value.trim() || "";
    projectData.header.zone = document.getElementById("zoneInput")?.value.trim() || "";
    projectData.header.work_name = document.getElementById("workNameInput")?.value.trim() || "";
}

function readSnapshots(key) {
    try { return JSON.parse(localStorage.getItem(scopedKey(key)) || "[]").map(entry => typeof entry === "string" ? { state: entry, at: "" } : entry); } catch { return []; }
}

function saveDraft() {
    syncHeader();
    if (!restoringHistory) {
        const history = readSnapshots(HISTORY_KEY);
        const current = JSON.stringify(projectData);
        if (history.at(-1)?.state !== current) {
            history.push({ state: current, at: new Date().toLocaleString() });
            localStorage.setItem(scopedKey(HISTORY_KEY), JSON.stringify(history.slice(-20)));
            localStorage.removeItem(scopedKey(REDO_KEY));
        }
    }
    localStorage.setItem(scopedKey(DRAFT_KEY), JSON.stringify(projectData));
    touchProject();
    showStatus("Draft saved locally", "success");
}

function undoLastChange() {
    const history = readSnapshots(HISTORY_KEY);
    if (history.length < 2) { showStatus("No earlier change to undo."); return; }
    const redo = readSnapshots(REDO_KEY); redo.push(history.pop());
    restoringHistory = true;
    projectData = JSON.parse(history.at(-1).state);
    localStorage.setItem(scopedKey(HISTORY_KEY), JSON.stringify(history));
    localStorage.setItem(scopedKey(REDO_KEY), JSON.stringify(redo.slice(-20)));
    localStorage.setItem(scopedKey(DRAFT_KEY), JSON.stringify(projectData));
    populateHeader(); renderItems(); restoringHistory = false; updateReviewPanel();
    showStatus("Previous version restored.", "success");
}

function redoLastChange() {
    const redo = readSnapshots(REDO_KEY); if (!redo.length) { showStatus("No change to redo."); return; }
    const history = readSnapshots(HISTORY_KEY); const next = redo.pop(); history.push(next);
    restoringHistory = true; projectData = JSON.parse(next.state); localStorage.setItem(scopedKey(HISTORY_KEY), JSON.stringify(history)); localStorage.setItem(scopedKey(REDO_KEY), JSON.stringify(redo)); localStorage.setItem(scopedKey(DRAFT_KEY), next.state); populateHeader(); renderItems(); restoringHistory = false; updateReviewPanel(); showStatus("Next version restored.", "success");
}

function openHistoryPanel() {
    const history = readSnapshots(HISTORY_KEY), redo = readSnapshots(REDO_KEY); const list = document.getElementById("historyList");
    list.innerHTML = `<h4>Previous stages</h4>` + history.slice(0, -1).reverse().map((entry, i) => `<div class="history-entry"><span>${escapeHtml(entry.at || "Saved change")}</span><button class="btn btn-secondary btn-sm" onclick="restoreHistoryIndex(${history.length - 2 - i})">Restore</button></div>`).join("") + `<h4>Redo stages</h4>` + redo.slice().reverse().map((entry, i) => `<div class="history-entry"><span>${escapeHtml(entry.at || "Next change")}</span><button class="btn btn-secondary btn-sm" onclick="redoLastChange()">Redo</button></div>`).join("");
    document.getElementById("historyModal").hidden = false;
}
function closeHistoryPanel() { document.getElementById("historyModal").hidden = true; }
function restoreHistoryIndex(index) {
    const history = readSnapshots(HISTORY_KEY); if (index < 0 || index >= history.length) return;
    const redo = history.splice(index + 1); restoringHistory = true; projectData = JSON.parse(history.at(-1).state); localStorage.setItem(scopedKey(HISTORY_KEY), JSON.stringify(history)); localStorage.setItem(scopedKey(REDO_KEY), JSON.stringify(readSnapshots(REDO_KEY).concat(redo))); localStorage.setItem(scopedKey(DRAFT_KEY), JSON.stringify(projectData)); populateHeader(); renderItems(); restoringHistory = false; closeHistoryPanel(); updateReviewPanel(); showStatus("Selected stage restored.", "success");
}

function clearProjectData() {
    if (!confirm(currentLanguage === "ta" ? "அனைத்து M-Book தரவையும் அழிக்க விரும்புகிறீர்களா? உடனே Undo செய்ய முடியும்." : "Clear all current M-Book data? You can use Undo immediately after clearing.")) return;
    const header = { ...projectData.header };
    projectData = { header, items: [], custom_columns: [] };
    renderItems(); saveDraft(); updateReviewPanel(); showStatus("Current data cleared. Use Undo if needed.", "success");
}

function restoreDraft() {
    try {
        const saved = localStorage.getItem(scopedKey(DRAFT_KEY)) || (activeProjectId === "default" ? localStorage.getItem(DRAFT_KEY) : null);
        if (!saved) return false;
        projectData = JSON.parse(saved);
        populateHeader();
        renderItems();
        updateReviewPanel();
        showStatus("Saved draft restored", "success");
        return true;
    } catch (error) {
        localStorage.removeItem(DRAFT_KEY);
        return false;
    }
}

function populateHeader() {
    if (document.getElementById("corpInput")) document.getElementById("corpInput").value = projectData.header?.corporation || "";
    if (document.getElementById("zoneInput")) document.getElementById("zoneInput").value = projectData.header?.zone || "";
    if (document.getElementById("workNameInput")) document.getElementById("workNameInput").value = projectData.header?.work_name || "";
    syncExportLayoutControls();
}

async function loadSampleData() {
    try {
        showStatus("Loading sample...");
        const res = await fetch("/api/v1/sample-project");
        if (!res.ok) throw new Error("Failed to fetch sample data");
        projectData = await res.json();
        populateHeader();
        renderItems();
        saveDraft();
        updateReviewPanel();
        showStatus("15-item audited sample loaded", "success");
    } catch (error) {
        showStatus(error.message, "error");
    }
}

/* ==========================================================================
   Table & Item Rendering
   ========================================================================== */
function renderItems() {
    const container = document.getElementById("itemsContainer");
    if (!container) return;
    container.innerHTML = "";
    document.getElementById("totalItemsCount").textContent = projectData.items.length;
    const namedPages = projectData.items.flatMap(item => item.pages || []).filter(page => page.page_name).length;
    document.getElementById("totalPagesCount").textContent = namedPages;
    const itemSelect = document.getElementById("extractionItem");
    if (itemSelect) {
        const previous = itemSelect.value;
        itemSelect.innerHTML = projectData.items.map((item, i) => `<option value="${i}">Item ${escapeHtml(item.sl_no || i + 1)}</option>`).join("");
        if (previous != "" && projectData.items[Number(previous)]) itemSelect.value = previous;
        updateExtractionPages(Number(itemSelect.value || 0));
    }

    projectData.items.forEach((item, itemIdx) => {
        const itemCard = document.createElement("div");
        itemCard.dataset.searchText = `${item.sl_no || itemIdx + 1} ${item.title || ""} ${item.specification || ""} ${(item.pages || []).flatMap(p => p.measurements || []).map(r => r.description || "").join(" ")}`.toLowerCase();
        itemCard.className = `item-card${collapsedItems.has(itemIdx) ? " collapsed" : ""}`;
        itemCard.innerHTML = `
            <div class="item-header">
                <div class="item-title-box">
                    <span class="item-badge">Item #${escapeHtml(item.sl_no || itemIdx + 1)}</span>
                    <textarea class="item-spec-input" rows="2" aria-label="Item ${itemIdx + 1} specification"
                        onchange="updateItemSpec(${itemIdx}, this.value)">${escapeHtml(item.specification || item.title || "")}</textarea>
                    <div class="item-meta-row" style="margin-top:4px;">
                        <label>Rate: <input class="rate-input" type="number" step="any" value="${escapeHtml(item.rate ?? "")}" 
                            onchange="updateItemRate(${itemIdx}, this.value)" placeholder="Optional"></label>
                    </div>
                </div>
                <div class="item-header-actions" style="display:flex;gap:6px;align-items:center;">
                    <button class="btn btn-secondary btn-sm" onclick="toggleItem(${itemIdx})">${collapsedItems.has(itemIdx) ? "Expand" : "Collapse"}</button>
                    <button class="btn btn-secondary btn-sm" onclick="addPageToItem(${itemIdx})">+ Add Page</button>
                    <button class="btn btn-danger btn-sm" onclick="deleteItem(${itemIdx})">Delete</button>
                </div>
            </div>
            <div class="table-responsive">
                <table class="mbook-table" id="table-item-${itemIdx}">
                    <thead><tr>
                        <th style="width:40px">#</th><th style="width:280px">Description of Work</th>
                        <th style="width:60px">Nos</th><th style="width:30px">x</th><th style="width:60px">Nos</th>
                        <th style="width:80px">Length</th><th style="width:80px">Breadth</th>
                        <th style="width:120px">Depth / Ht</th>${customColumns().map(c => `<th>${escapeHtml(c.name)}</th>`).join("")}<th style="width:100px">Quantity</th><th style="width:110px">Action</th>
                    </tr></thead><tbody id="tbody-item-${itemIdx}"></tbody>
                </table>
            </div>`;
        container.appendChild(itemCard);
        renderItemRows(itemIdx);
    });
}

function updateExtractionPages(itemIdx, preferredName) {
    const select = document.getElementById("extractionPage"); if (!select) return;
    const pages = projectData.items[itemIdx]?.pages || []; const previous = preferredName || select.value;
    select.innerHTML = pages.map((page, index) => `<option value="${index}">${escapeHtml(page.page_name || `Page ${index + 1}`)}</option>`).join("");
    const match = pages.findIndex((page, index) => String(page.page_name || `Page ${index + 1}`).toLowerCase() === String(previous || "").toLowerCase());
    if (match >= 0) select.value = String(match);
}

function setScanTargetFromTranscript(transcript) {
    const text = String(transcript || "");
    const itemMatch = text.match(/(?:item|ஐட்டம்)\s*(?:number\s*)?(\d+)/i);
    const pageMatch = text.match(/(?:page|பேஜ்|பக்கம்)\s*(?:number\s*)?(\d+)/i);
    if (itemMatch) { const itemIndex = projectData.items.findIndex(item => Number(item.sl_no) === Number(itemMatch[1])); if (itemIndex >= 0) { document.getElementById("extractionItem").value = String(itemIndex); updateExtractionPages(itemIndex, pageMatch ? `Page ${pageMatch[1]}` : undefined); } }
    else updateExtractionPages(Number(document.getElementById("extractionItem").value || 0), pageMatch ? `Page ${pageMatch[1]}` : undefined);
}

function filterItems(query) {
    const term = String(query || "").trim().toLowerCase();
    document.querySelectorAll("#itemsContainer .item-card").forEach(card => { card.style.display = !term || card.dataset.searchText.includes(term) ? "" : "none"; });
}

function toggleLanguage() {
    currentLanguage = currentLanguage === "en" ? "ta" : "en";
    localStorage.setItem("mbook_language_v1", currentLanguage);
    const tamil = currentLanguage === "ta";
    const langBtn = document.getElementById("languageButton");
    if (langBtn) langBtn.textContent = tamil ? "English" : "தமிழ்";
    const qs = document.getElementById("quickSearch");
    if (qs) qs.placeholder = tamil ? "ஐட்டம் அல்லது விவரத்தை தேடவும்..." : "Search item or description...";
    if (document.getElementById("corpInput")?.previousElementSibling) document.getElementById("corpInput").previousElementSibling.textContent = tamil ? "துறை / நிறுவனம்" : "Corporation / Department";
    if (document.getElementById("zoneInput")?.previousElementSibling) document.getElementById("zoneInput").previousElementSibling.textContent = tamil ? "மண்டலம் / வார்டு" : "Zone / Ward";
    if (document.getElementById("workNameInput")?.previousElementSibling) document.getElementById("workNameInput").previousElementSibling.textContent = tamil ? "வேலையின் பெயர்" : "Name of Work";
    renderChittiChat();
}

function renderTaskLinkedItemOptions() {
    const select = document.getElementById("taskLinkedItem");
    if (!select) return;
    const currentVal = select.value;
    select.innerHTML = '<option value="">No linked M-Book item</option>' +
        (projectData.items || []).map((it, idx) => `
            <option value="${it.sl_no || idx + 1}">Item #${it.sl_no || idx + 1} - ${escapeHtml(it.specification || it.title || "").slice(0, 35)}...</option>
        `).join("");
    if (currentVal) select.value = currentVal;
}

function showWorkspace(name) {
    document.getElementById("mbookWorkspace").hidden = name !== "mbook";
    document.getElementById("tasksWorkspace").hidden = name !== "tasks";
    const studioWs = document.getElementById("studioWorkspace");
    if (studioWs) studioWs.hidden = name !== "studio";
    try {
        localStorage.setItem(scopedKey(POSITION_KEY), JSON.stringify({ workspace: name, scrollY: window.scrollY }));
    } catch { }
    if (name === "tasks") {
        renderTaskLinkedItemOptions();
        renderTasks();
    } else if (name === "studio") {
        initTemplateStudio();
    }
}

/* ==========================================================================
   Tasks Workspace & Measurement Linking
   ========================================================================== */
function tasks() { try { return JSON.parse(localStorage.getItem(scopedKey(TASK_KEY)) || "[]"); } catch { return []; } }
function saveTasks(list) { localStorage.setItem(scopedKey(TASK_KEY), JSON.stringify(list)); }

function addTask() {
    const title = document.getElementById("taskTitle").value.trim();
    if (!title) return;
    const list = tasks();
    list.push({
        id: Date.now(),
        title,
        place: document.getElementById("taskPlace").value.trim(),
        reminder: document.getElementById("taskReminder").value,
        done: false,
        linked_item: document.getElementById("taskLinkedItem")?.value || null
    });
    saveTasks(list);
    ["taskTitle", "taskPlace", "taskReminder"].forEach(id => { if (document.getElementById(id)) document.getElementById(id).value = ""; });
    renderTasks();
    chittiAddMessage("assistant", currentLanguage === "ta" ? `சைட் பணி '${title}' சேர்க்கப்பட்டது.` : `Site task '${title}' added.`);
}

function toggleTask(id) { const list = tasks(); const task = list.find(t => t.id === id); if (task) task.done = !task.done; saveTasks(list); renderTasks(); }
function deleteTask(id) { saveTasks(tasks().filter(t => t.id !== id)); renderTasks(); }

function jumpToTaskItem(itemNo) {
    showWorkspace("mbook");
    const itemIdx = projectData.items.findIndex(it => Number(it.sl_no) === Number(itemNo));
    if (itemIdx >= 0) {
        document.querySelectorAll("#itemsContainer .item-card")[itemIdx]?.scrollIntoView({ behavior: "smooth", block: "center" });
    }
}

function renderTasks() {
    const list = tasks();
    const host = document.getElementById("taskList");
    if (!host) return;
    host.innerHTML = list.length ? list.map(task => {
        const map = task.place ? `https://www.google.com/maps/search/?api=1&query=${encodeURIComponent(task.place)}` : "";
        const itemLink = task.linked_item ? `<button class="btn btn-secondary btn-sm" onclick="jumpToTaskItem(${task.linked_item})">Jump to Item ${task.linked_item}</button>` : "";
        return `
            <div class="task-card ${task.done ? "task-done" : ""}" style="background:#fff;border:1px solid var(--border);border-radius:8px;padding:12px;margin-bottom:10px;">
                <b>${escapeHtml(task.title)}</b>
                <div style="color:var(--text-sub);margin:4px 0;">${escapeHtml(task.place || "No location")}</div>
                <small style="color:#64748b;">${escapeHtml(task.reminder || "No reminder set")}</small>
                <div style="margin-top:8px;display:flex;gap:6px;flex-wrap:wrap;">
                    <button class="btn btn-secondary btn-sm" onclick="toggleTask(${task.id})">${task.done ? "Reopen" : "Done ✓"}</button>
                    ${map ? `<a class="btn btn-primary btn-sm" target="_blank" rel="noopener" href="${map}">Open Google Map 📍</a>` : ""}
                    ${itemLink}
                    <button class="btn btn-danger btn-sm" onclick="deleteTask(${task.id})">Delete</button>
                </div>
            </div>
        `;
    }).join("") : "<p>No site tasks for today. Add one above.</p>";
}

function requestReminderPermission() {
    if (!("Notification" in window)) return alert("Browser reminders are not supported here.");
    Notification.requestPermission().then(result => alert(result === "granted" ? "Reminder permission enabled." : "Reminder permission not granted."));
}

/* ==========================================================================
   Voice & Chitti Command Execution
   ========================================================================== */
function assistantContext() {
    const extItemIdx = Number(document.getElementById("extractionItem")?.value ?? 0);
    const extPageIdx = Number(document.getElementById("extractionPage")?.value ?? 0);
    const activeItem = projectData.items[extItemIdx] || projectData.items[0];
    const activePage = activeItem?.pages?.[extPageIdx] || activeItem?.pages?.[0];
    return {
        work_name: projectData.header?.work_name,
        active_project_id: activeProjectId,
        active_item_no: activeItem?.sl_no ?? (extItemIdx + 1),
        active_page_name: activePage?.page_name || "Page 1",
        items: projectData.items.map(item => ({
            sl_no: item.sl_no,
            title: item.title,
            specification: item.specification,
            pages: (item.pages || []).map(page => ({
                page_name: page.page_name,
                measurements: (page.measurements || []).slice(0, 80).map(row => ({
                    description: row.description,
                    nos_1: row.nos_1,
                    nos_2: row.nos_2,
                    length: row.length,
                    breadth: row.breadth,
                    depth: row.depth,
                    depth_text: row.depth_text
                }))
            }))
        }))
    };
}

function findCommandTarget(command, pageRequired = true) {
    const itemIndex = projectData.items.findIndex(item => Number(item.sl_no) === Number(command.item_no));
    if (itemIndex < 0) return { error: currentLanguage === "ta" ? "எந்த ஐட்டம் எண் மாற்றப்பட வேண்டும் என்று சொல்லுங்கள்." : "Please say which item number to change." };
    const item = projectData.items[itemIndex]; let pageIndex = -1;
    if (command.page_name) pageIndex = item.pages.findIndex(page => String(page.page_name || "").toLowerCase() === String(command.page_name).toLowerCase());
    if (pageIndex < 0 && command.page_name) { const number = String(command.page_name).match(/\d+/); if (number) pageIndex = Number(number[0]) - 1; }
    if (!pageRequired) return { itemIndex, item };
    if (pageIndex < 0 && item.pages.length === 1) pageIndex = 0;
    if (pageIndex < 0 || !item.pages[pageIndex]) return { error: currentLanguage === "ta" ? "பேஜ் எண் அல்லது பெயரைச் சொல்லுங்கள்." : "Please say the page name or number." };
    return { itemIndex, pageIndex, item, page: item.pages[pageIndex] };
}

function resolveCommandRow(page, command) {
    const rows = page.measurements || [];
    const requested = String(command.target_description || "").trim().toLocaleLowerCase();
    const candidates = requested ? rows.map((row, index) => ({ row, index })).filter(entry => String(entry.row.description || "").toLocaleLowerCase().includes(requested)) : [];
    const stated = command.row_index == null ? -1 : Number(command.row_index) - 1;
    if (stated >= 0 && (!Number.isInteger(stated) || !rows[stated])) return { error: "That row number was not found on this page." };
    if (requested && !candidates.length) return { error: `No row matching ${command.target_description} was found on this page.` };
    if (requested && stated >= 0 && !candidates.some(entry => entry.index === stated)) return { error: `The row number and ${command.target_description} point to different rows. Please say the correct row number.` };
    if (requested && candidates.length > 1 && stated < 0) return { error: `Multiple matching rows: ${candidates.map(entry => entry.index + 1).join(", ")}. Please say the row number.` };
    const index = stated >= 0 ? stated : (candidates.length === 1 ? candidates[0].index : -1);
    return index >= 0 ? { index, row: rows[index] } : { error: "Please say the measurement row number or its unique description." };
}

function speakVoiceResponse(text) {
    if (!window.speechSynthesis || !text) return;
    try {
        window.speechSynthesis.cancel();
        const utter = new SpeechSynthesisUtterance(text);
        utter.lang = currentLanguage === "en" ? "en-IN" : "ta-IN";
        utter.rate = 1.05;
        window.speechSynthesis.speak(utter);
    } catch (e) { }
}

function flashTargetRow(itemIdx, pageIdx, rowIdx) {
    setTimeout(() => {
        const tr = document.getElementById(`mbook-row-${itemIdx}-${pageIdx}-${rowIdx}`);
        if (tr) {
            tr.scrollIntoView({ behavior: "smooth", block: "center" });
            tr.classList.add("cell-flash");
            setTimeout(() => tr.classList.remove("cell-flash"), 2500);
        }
    }, 120);
}

async function updateAgentBadge() {
    const badge = document.getElementById("activeAgentBadge");
    try {
        const res = await fetch("/api/v1/health");
        if (res.ok) {
            const data = await res.json();
            if (badge) {
                const name = data.active_agent || "Ready";
                badge.textContent = `Chitti (${name})`;
                badge.style.background = data.deepseek_configured ? "#059669" : (data.gemini_configured ? "#2563eb" : "#475569");
            }
            updateBackendAvailabilityUI(true);
            return;
        }
    } catch (e) { }
    if (badge) {
        badge.textContent = "Chitti (Static Hosting — Backend Offline)";
        badge.style.background = "#b45309";
    }
    updateBackendAvailabilityUI(false);
}

function sendAgentTextInput() {
    const input = document.getElementById("agentCommandInput");
    const text = input ? input.value.trim() : "";
    if (!text) return;
    document.getElementById("agentCommand").value = text;
    document.getElementById("voiceTranscript").textContent = text;
    chittiAddMessage("user", text);
    if (document.getElementById("measurementFile").files.length > 0) {
        document.getElementById("extractionInstruction").value = text;
        setScanTargetFromTranscript(text);
        extractMeasurementFile();
    } else {
        runAgentCommand(text);
    }
    input.value = "";
}

async function runAgentCommand(commandText) {
    const transcript = String(commandText || document.getElementById("agentCommand").value || "").trim();
    const status = document.getElementById("agentStatus"); if (!transcript) return;
    if (typeof tryStudioVoiceCustomization === "function" && tryStudioVoiceCustomization(transcript)) {
        return;
    }
    const commandProjectId = activeProjectId;
    status.textContent = "Chitti யோசிக்கிறார்… (Thinking...)"; status.className = "status-message";
    try {
        const response = await fetch("/api/v1/interpret-command", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ transcript, context: assistantContext() }) });
        const body = await response.json(); if (!response.ok) throw new Error(body.detail || "Could not understand the instruction.");
        if (commandProjectId !== activeProjectId) { status.textContent = "Project changed; instruction discarded."; return; }
        const command = body.command || {};
        if (command.action === "reply" && command.message) {
            status.textContent = command.message; status.className = "status-message success";
            speakVoiceResponse(command.message);
            chittiAddMessage("assistant", command.message);
            return;
        }
        if (command.confidence < 0.55 || command.action === "no_action") {
            const clarify = command.clarification || "I could not identify the exact change. Please say it again.";
            status.textContent = clarify; status.className = "status-message error";
            chittiAddMessage("assistant", clarify);
            return;
        }
        if (command.action === "undo") {
            undoLastChange();
            const msg = currentLanguage === "ta" ? "முந்தைய நிலை மீட்டமைக்கப்பட்டது." : "Previous change restored.";
            status.textContent = msg; speakVoiceResponse(msg); chittiAddMessage("assistant", msg);
            return;
        }
        if (command.action === "redo") {
            redoLastChange();
            const msg = currentLanguage === "ta" ? "மீண்டும் செய்யப்பட்டது." : "Change restored.";
            status.textContent = msg; speakVoiceResponse(msg); chittiAddMessage("assistant", msg);
            return;
        }
        if (command.action === "export_excel") {
            exportToExcel();
            const msg = currentLanguage === "ta" ? "எக்ஸெல் கோப்பு தயாராகிறது." : "Preparing the Excel file.";
            status.textContent = msg; speakVoiceResponse(msg); chittiAddMessage("assistant", msg);
            return;
        }
        if (command.action === "share_whatsapp") {
            shareWorkFile(activeProjectId);
            const recipText = command.recipient ? `${command.recipient} அவர்களுக்கு ` : "";
            const msg = `${recipText}WhatsApp பகிர்வு தயாராகிறது.`;
            status.textContent = msg; speakVoiceResponse(msg); chittiAddMessage("assistant", msg);
            return;
        }
        if (command.action === "customize_format") {
            const cols = Array.isArray(command.columns) ? command.columns.join(", ") : (command.columns || "");
            const applied = applyOutputFormatSpec(cols);
            const msg = applied
                ? (command.voice_feedback || `Output format updated: ${cols}`)
                : "Could not update output format: no columns specified.";
            status.textContent = msg; speakVoiceResponse(msg); chittiAddMessage("assistant", msg);
            return;
        }
        if (command.action === "add_rows_batch" && Array.isArray(command.rows)) {
            showProposedBatchPreview(command.rows, commandProjectId);
            const msg = command.voice_feedback || `Prepared ${command.rows.length} measurement rows for review.`;
            status.textContent = msg; speakVoiceResponse(msg); chittiAddMessage("assistant", msg);
            return;
        }
        if (command.action === "lookup_rate") {
            const query = command.query || command.value || "";
            status.textContent = `அரசு SOR விலைப்பட்டியலில் "${query}" தேடப்படுகிறது...`;
            chittiAddMessage("assistant", `அரசு SOR விலைப்பட்டியலில் "${query}" தேடப்படுகிறது...`);
            try {
                const res = await fetch(`/api/v1/sor-rates?query=${encodeURIComponent(query)}`);
                const data = await res.json();
                const matched = data.items || [];
                if (!matched.length) {
                    const noMsg = `மன்னிக்கவும், "${query}" தொடர்பான SOR விலை விவரம் கிடைக்கவில்லை.`;
                    status.textContent = noMsg;
                    chittiAddMessage("assistant", noMsg);
                    speakVoiceResponse(noMsg);
                } else {
                    const top = matched.slice(0, 3);
                    let reply = `அரசு SOR 2025-26 விலை விபரம்:\n` + top.map(it => `• ${it.description} (${it.unit}): ₹${Number(it.rate).toFixed(2)}`).join("\n");
                    status.textContent = `விலை விபரம் சாட்டில் காட்டப்பட்டுள்ளது.`;
                    chittiAddMessage("assistant", reply);
                    speakVoiceResponse(`${top[0].description} விலை ஒரு ${top[0].unit}-க்கு ரூபாய் ${top[0].rate}.`);
                }
            } catch (err) {
                status.textContent = "SOR விலை பெற முடியவில்லை.";
            }
            return;
        }
        if (command.action === "search") {
            const query = command.value || command.description || "";
            document.getElementById("quickSearch").value = query;
            filterItems(query);
            showWorkspace("mbook");
            status.textContent = `Showing matching items for "${query}".`;
            speakVoiceResponse(`${query} தேடப்படுகிறது.`);
            chittiAddMessage("assistant", `தேடப்படுகிறது: ${query}`);
            return;
        }
        if (command.action === "add_custom_column") {
            const name = String(command.value || command.description || "").trim();
            if (!name) { status.textContent = "Please say the new column name."; return; }
            projectData.custom_columns ||= [];
            projectData.custom_columns.push({ id: `custom_${Date.now()}`, name, type: "text" });
            renderItems(); saveDraft();
            status.textContent = `Added the ${name} column.`; status.className = "status-message success";
            speakVoiceResponse(`${name} காலம் சேர்க்கப்பட்டது.`);
            chittiAddMessage("assistant", `புதிய காலம் '${name}' சேர்க்கப்பட்டது.`);
            return;
        }
        if (command.action === "remove_custom_column") {
            const name = String(command.value || command.description || "").trim();
            const col = customColumns().find(c => c.name.toLowerCase() === name.toLowerCase());
            if (!col) { status.textContent = `Could not find a column named ${name}.`; return; }
            if (!confirm(`Remove the ${col.name} column and its values?`)) return;
            projectData.custom_columns = customColumns().filter(c => c.id !== col.id);
            projectData.items.forEach(it => (it.pages || []).forEach(pg => (pg.measurements || []).forEach(row => { if (row.custom) delete row.custom[col.id]; })));
            renderItems(); saveDraft();
            status.textContent = `Removed the ${name} column.`;
            chittiAddMessage("assistant", `காலம் '${name}' நீக்கப்பட்டது.`);
            return;
        }

        const needsPage = !new Set(["set_specification", "set_rate"]).has(command.action);
        const target = findCommandTarget(command, needsPage);
        if (target.error) { status.textContent = target.error; status.className = "status-message error"; chittiAddMessage("assistant", target.error); return; }
        const { itemIndex, pageIndex, item, page } = target;
        let targetRowIndex = undefined;

        if (command.action === "set_specification") {
            item.specification = String(command.value ?? command.description ?? "");
        } else if (command.action === "set_rate") {
            item.rate = toNullableNumber(command.value);
        } else if (command.action === "set_note_total") {
            page.note_total = toNullableNumber(command.value);
        } else if (command.action === "add_row") {
            const depthValue = command.depth_text ?? command.value;
            const formula = typeof depthValue === "string" && /[+*/()]/.test(depthValue);
            page.measurements.push({
                description: String(command.description || ""),
                nos_1: toNullableNumber(command.nos_1),
                operator: "x",
                nos_2: toNullableNumber(command.nos_2) ?? 1,
                length: toNullableNumber(command.length),
                breadth: toNullableNumber(command.breadth),
                depth: formula ? null : toNullableNumber(depthValue),
                depth_text: formula ? String(depthValue) : null,
                depth_calc: formula ? `=${depthValue}` : null,
                direct_qty: null
            });
            targetRowIndex = page.measurements.length - 1;
        } else if (command.action === "update_field") {
            const resolved = resolveCommandRow(page, command);
            if (resolved.error) { status.textContent = resolved.error; status.className = "status-message error"; speakVoiceResponse(resolved.error); chittiAddMessage("assistant", resolved.error); return; }
            const rowIndex = resolved.index;
            const allowed = new Set(["description", "nos_1", "nos_2", "length", "breadth", "depth", "depth_text"]);
            if (!Number.isInteger(rowIndex) || rowIndex < 0 || !page.measurements[rowIndex]) { status.textContent = "Please say the measurement row number to change."; status.className = "status-message error"; return; }
            if (!allowed.has(command.field)) { status.textContent = "I could not identify which cell to update."; status.className = "status-message error"; return; }
            const numeric = new Set(["nos_1", "nos_2", "length", "breadth", "depth"]);
            page.measurements[rowIndex][command.field] = numeric.has(command.field) ? toNullableNumber(command.value) : String(command.value ?? "");
            targetRowIndex = rowIndex;
        } else if (command.action === "set_custom_value") {
            const resolved = resolveCommandRow(page, command);
            if (resolved.error) { status.textContent = resolved.error; return; }
            const rowIndex = resolved.index;
            const col = customColumns().find(c => c.name.toLowerCase() === String(command.field || "").toLowerCase());
            if (!col) { status.textContent = `Could not find a column named ${command.field || ""}.`; return; }
            page.measurements[rowIndex].custom ||= {};
            page.measurements[rowIndex].custom[col.id] = String(command.value ?? "");
            targetRowIndex = rowIndex;
        } else if (command.action === "toggle_df") {
            const resolved = resolveCommandRow(page, command);
            if (resolved.error) { status.textContent = resolved.error; return; }
            const rowIndex = resolved.index;
            const row = resolved.row;
            row.nos_1 = (toNullableNumber(row.nos_1) || 1) * -1;
            if (!String(row.description || "").startsWith("D/F")) row.description = `D/F ${row.description || ""}`.trim();
            targetRowIndex = rowIndex;
        } else if (command.action === "delete_row") {
            const resolved = resolveCommandRow(page, command);
            if (resolved.error) { status.textContent = resolved.error; return; }
            const rowIndex = resolved.index;
            if (!confirm(`Delete row ${rowIndex + 1} from Item ${command.item_no}, ${page.page_name || "Page"}?`)) return;
            page.measurements.splice(rowIndex, 1);
        } else {
            status.textContent = "That spoken action is not supported yet."; return;
        }

        renderItems(); saveDraft(); updateReviewPanel(); showWorkspace("mbook");
        if (itemIndex !== undefined && pageIndex !== undefined && targetRowIndex !== undefined) {
            flashTargetRow(itemIndex, pageIndex, targetRowIndex);
        } else if (itemIndex !== undefined) {
            document.querySelectorAll("#itemsContainer .item-card")[itemIndex]?.scrollIntoView({ behavior: "smooth", block: "center" });
        }
        const agentName = command.agent_used ? ` [${command.agent_used}]` : "";
        const feedback = command.voice_feedback || (page ? `Updated Item ${command.item_no}, ${page.page_name || "page"}.` : `Updated Item ${command.item_no}.`);
        status.textContent = feedback + agentName; status.className = "status-message success";
        chittiAddMessage("assistant", feedback);
        if (command.voice_feedback) speakVoiceResponse(command.voice_feedback);
    } catch (error) { status.textContent = error.message; status.className = "status-message error"; chittiAddMessage("assistant", error.message); }
}

function voiceCommand() {
    const Recognition = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!Recognition) return alert("Voice input is not supported in this browser. Please use Gboard voice input in the text box.");
    const rec = new Recognition();
    rec.lang = currentLanguage === "en" ? "en-IN" : "ta-IN";
    rec.interimResults = false;
    rec.maxAlternatives = 1;
    const micBtn = document.getElementById("voiceMicBtn");
    if (micBtn) micBtn.classList.add("mic-listening");
    const status = document.getElementById("agentStatus");
    status.textContent = "🎙️ கேட்கிறது... (Listening...)"; status.className = "status-message";

    rec.onresult = event => {
        if (micBtn) micBtn.classList.remove("mic-listening");
        const text = event.results[0][0].transcript.trim();
        document.getElementById("agentCommand").value = text;
        document.getElementById("voiceTranscript").textContent = text;
        chittiAddMessage("user", text);
        const hasUploads = document.getElementById("measurementFile").files.length > 0;
        if (hasUploads) {
            document.getElementById("extractionInstruction").value = text;
            setScanTargetFromTranscript(text);
            extractMeasurementFile();
        } else {
            runAgentCommand(text);
        }
    };
    rec.onerror = event => {
        if (micBtn) micBtn.classList.remove("mic-listening");
        status.textContent = event.error === "not-allowed" ? "Allow microphone access and try again." : "Could not hear that. Please speak once more.";
        status.className = "status-message error";
    };
    rec.onend = () => {
        if (micBtn) micBtn.classList.remove("mic-listening");
    };
    rec.start();
}

/* ==========================================================================
   Item Row Operations & Excel Live Math
   ========================================================================== */
function renderItemRows(itemIdx) {
    const item = projectData.items[itemIdx];
    const tbody = document.getElementById(`tbody-item-${itemIdx}`);
    if (!tbody) return;
    tbody.innerHTML = "";
    let itemTotal = 0;
    let globalRowIndex = 1;
    (item.pages || []).forEach((page, pageIdx) => {
        if (page.page_name) {
            const pageRow = document.createElement("tr");
            pageRow.className = "page-header-row";
            pageRow.innerHTML = `<td colspan="${9 + customColumns().length}"><b>${escapeHtml(page.page_name)}</b> &nbsp; Note Total: <input type="number" step="any" value="${escapeHtml(page.note_total ?? "")}" onchange="setPageNoteTotal(${itemIdx},${pageIdx},this.value)" style="width:90px"></td><td><button class="btn btn-primary btn-sm" onclick="addRowToPage(${itemIdx},${pageIdx})">+ Add Row</button></td>`;
            tbody.appendChild(pageRow);
        }
        let pageTotal = 0;
        let duplicateCount = 0;
        const signatures = new Set();
        (page.measurements || []).forEach((row, rowIdx) => {
            const tr = document.createElement("tr");
            tr.id = `mbook-row-${itemIdx}-${pageIdx}-${rowIdx}`;
            const isDF = Number(row.nos_1) < 0 || String(row.description || "").toLowerCase().startsWith("d/f");
            if (isDF) tr.className = "row-df";
            const qty = calculateRowQty(row);
            itemTotal += qty;
            pageTotal += qty;
            const signature = [row.description, row.nos_1, row.nos_2, row.length, row.breadth, row.depth_text ?? row.depth].join("|").toLowerCase();
            const duplicate = signature !== "|||||" && signatures.has(signature);
            signatures.add(signature);
            if (duplicate) { tr.classList.add("confidence-medium"); duplicateCount += 1; }
            const value = v => escapeHtml(v ?? "");
            const hasSource = row.source_file || row.confidence;
            tr.innerHTML = `
                <td>${globalRowIndex++}</td>
                <td>
                    <input type="text" class="cell-input text-left" value="${value(row.description)}" onchange="updateRowField(${itemIdx},${pageIdx},${rowIdx},'description',this.value)">
                    ${hasSource ? `<small style="display:block;color:#64748b;font-size:0.75rem;"><a href="javascript:void(0)" onclick="viewRowSource(${itemIdx},${pageIdx},${rowIdx})">🔍 Note p.${row.source_page || 1}</a></small>` : ""}
                </td>
                <td><input type="number" step="any" class="cell-input" value="${value(row.nos_1)}" onchange="updateRowField(${itemIdx},${pageIdx},${rowIdx},'nos_1',toNullableNumber(this.value))"></td>
                <td><span style="color:#94a3b8;font-weight:bold">${value(row.operator || "x")}</span></td>
                <td><input type="number" step="any" class="cell-input" value="${value(row.nos_2)}" onchange="updateRowField(${itemIdx},${pageIdx},${rowIdx},'nos_2',toNullableNumber(this.value))"></td>
                <td><input type="number" step="any" class="cell-input text-right" value="${value(row.length)}" onchange="updateRowField(${itemIdx},${pageIdx},${rowIdx},'length',toNullableNumber(this.value))"></td>
                <td><input type="number" step="any" class="cell-input text-right" value="${value(row.breadth)}" onchange="updateRowField(${itemIdx},${pageIdx},${rowIdx},'breadth',toNullableNumber(this.value))"></td>
                <td><input type="text" class="cell-input text-right" value="${value(row.depth_text ?? row.depth)}" onchange="handleDepthChange(${itemIdx},${pageIdx},${rowIdx},this.value)" placeholder="e.g. 0.58 or (3+5)/2"></td>${customColumns().map(c => `<td><input class="cell-input" value="${value(row.custom?.[c.id])}" onchange="updateCustomValue(${itemIdx},${pageIdx},${rowIdx},'${c.id}',this.value)"></td>`).join("")}
                <td class="text-right text-bold">${Number(row.direct_qty ?? qty).toFixed(2)}</td>
                <td style="white-space:nowrap;">
                    <button class="btn ${isDF ? "btn-danger" : "btn-secondary"} btn-sm" onclick="toggleDF(${itemIdx},${pageIdx},${rowIdx})">${isDF ? "D/F (-)" : "+/-"}</button>
                    <button class="btn btn-secondary btn-sm" style="color:red" onclick="deleteRow(${itemIdx},${pageIdx},${rowIdx})">✕</button>
                </td>`;
            tbody.appendChild(tr);
        });
        const noteTotal = toNullableNumber(page.note_total);
        if (noteTotal !== null && Math.abs(noteTotal - pageTotal) > 0.01) {
            const warning = document.createElement("tr"); warning.className = "confidence-low";
            warning.innerHTML = `<td colspan="${10 + customColumns().length}"><b>⚠ Total mismatch:</b> Note ${noteTotal.toFixed(2)} | Calculated ${pageTotal.toFixed(2)} | Difference ${Math.abs(noteTotal - pageTotal).toFixed(2)}</td>`; tbody.appendChild(warning);
        }
        if (duplicateCount) { const warning = document.createElement("tr"); warning.className = "confidence-medium"; warning.innerHTML = `<td colspan="${10 + customColumns().length}"><b>⚠ Duplicate measurement:</b> ${duplicateCount} repeated row${duplicateCount === 1 ? "" : "s"} on ${escapeHtml(page.page_name || `Page ${pageIdx + 1}`)}. Review before export.</td>`; tbody.appendChild(warning); }
    });
    const totalTr = document.createElement("tr");
    totalTr.className = "total-row";
    totalTr.innerHTML = `<td colspan="${8 + customColumns().length}" class="text-right">Total Quantity:</td><td class="text-right" style="color:var(--primary);font-size:1rem">${itemTotal.toFixed(2)}</td><td></td>`;
    tbody.appendChild(totalTr);
}

function setPageNoteTotal(itemIdx, pageIdx, value) { projectData.items[itemIdx].pages[pageIdx].note_total = toNullableNumber(value); renderItemRows(itemIdx); saveDraft(); updateReviewPanel(); }

function isMeasurementIncomplete(row) {
    if (!row) return true;
    if (row.direct_qty !== null && row.direct_qty !== undefined && row.direct_qty !== "") return false;
    const hasL = toNullableNumber(row.length) !== null;
    const hasB = toNullableNumber(row.breadth) !== null;
    const hasD = toNullableNumber(row.depth) !== null || Boolean(row.depth_calc) || Boolean(String(row.depth_text || "").trim());
    return !hasL && !hasB && !hasD;
}

function calculateRowQty(row) {
    if (row.direct_qty !== null && row.direct_qty !== undefined && row.direct_qty !== "") return toNullableNumber(row.direct_qty) || 0;
    if (isMeasurementIncomplete(row)) return 0;
    const parts = [row.nos_1 ?? 1, row.nos_2 ?? 1];
    if (row.length !== null && row.length !== undefined) parts.push(row.length);
    if (row.breadth !== null && row.breadth !== undefined) parts.push(row.breadth);
    if (row.depth_calc) {
        try { parts.push(safeEvaluateExpression(row.depth_calc)); }
        catch { if (row.depth !== null && row.depth !== undefined) parts.push(row.depth); }
    } else if (row.depth !== null && row.depth !== undefined) parts.push(row.depth);
    const result = parts.reduce((acc, value) => acc * (toNullableNumber(value) ?? 1), 1);
    return Math.round(result * 100) / 100;
}

function handleDepthChange(itemIdx, pageIdx, rowIdx, value) {
    const row = projectData.items[itemIdx].pages[pageIdx].measurements[rowIdx];
    const val = value.trim();
    if (/[+*/()]/.test(val) || (val.slice(1).includes("-"))) {
        row.depth_text = val;
        row.depth_calc = val.startsWith("=") ? val : `=${val}`;
        try { row.depth = safeEvaluateExpression(val); showStatus("Formula accepted", "success"); }
        catch (error) { row.depth = null; showStatus(error.message, "error"); }
    } else {
        row.depth = toNullableNumber(val);
        row.depth_text = null;
        row.depth_calc = null;
    }
    renderItemRows(itemIdx); saveDraft(); updateReviewPanel();
}

function updateRowField(itemIdx, pageIdx, rowIdx, field, value) { projectData.items[itemIdx].pages[pageIdx].measurements[rowIdx][field] = value; renderItemRows(itemIdx); saveDraft(); updateReviewPanel(); }
function updateItemSpec(itemIdx, value) { projectData.items[itemIdx].specification = value; saveDraft(); }
function updateItemRate(itemIdx, value) { projectData.items[itemIdx].rate = toNullableNumber(value); saveDraft(); }
function toggleItem(itemIdx) { collapsedItems.has(itemIdx) ? collapsedItems.delete(itemIdx) : collapsedItems.add(itemIdx); renderItems(); }
function setAllCollapsed(collapse) { collapsedItems.clear(); if (collapse) projectData.items.forEach((_, i) => collapsedItems.add(i)); renderItems(); }

function toggleDF(itemIdx, pageIdx, rowIdx) {
    const row = projectData.items[itemIdx].pages[pageIdx].measurements[rowIdx];
    const current = toNullableNumber(row.nos_1) ?? 1;
    row.nos_1 = current > 0 ? -Math.abs(current) : Math.abs(current);
    if (row.nos_1 < 0 && !String(row.description || "").startsWith("D/F")) row.description = `D/F ${row.description || ""}`.trim();
    renderItemRows(itemIdx); saveDraft(); updateReviewPanel();
}

function addRowToPage(itemIdx, pageIdx) {
    projectData.items[itemIdx].pages[pageIdx].measurements.push({ description: "", nos_1: 1, operator: "x", nos_2: 1, length: null, breadth: null, depth: null, depth_text: null, depth_calc: null, direct_qty: null });
    renderItemRows(itemIdx); saveDraft(); updateReviewPanel();
}
function addPageToItem(itemIdx) {
    const pages = projectData.items[itemIdx].pages ||= [];
    pages.push({ page_name: `Page ${pages.filter(p => p.page_name).length + 1}`, measurements: [] }); renderItems(); saveDraft();
}
function addNewItem() {
    const next = projectData.items.length + 1;
    projectData.items.push({ sl_no: next, title: `Item ${next}`, specification: `Specification for Item ${next}`, rate: null, pages: [{ page_name: "Page 1", measurements: [] }] }); renderItems(); saveDraft();
}
function deleteItem(itemIdx) { if (confirm(currentLanguage === "ta" ? "இந்த ஐட்டத்தை நீக்க விரும்புகிறீர்களா?" : "Delete this item?")) { projectData.items.splice(itemIdx, 1); renderItems(); saveDraft(); updateReviewPanel(); } }
function deleteRow(itemIdx, pageIdx, rowIdx) { projectData.items[itemIdx].pages[pageIdx].measurements.splice(rowIdx, 1); renderItemRows(itemIdx); saveDraft(); updateReviewPanel(); }

async function exportToExcel() {
    const button = document.getElementById("exportButton");
    syncHeader(); saveDraft();
    button.disabled = true; button.textContent = currentLanguage === "ta" ? "எக்ஸெல் தயாராகிறது..." : "Generating Excel...";
    showStatus("Generating audited workbook...");
    try {
        const response = await fetch("/api/v1/export-excel", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(projectData) });
        if (!response.ok) { const err = await response.json(); throw new Error(err.detail || "Export failed"); }
        const blob = await response.blob();
        const url = URL.createObjectURL(blob); const a = document.createElement("a");
        const safeName = (projectData.header.work_name || "Working_Sheet").replace(/[^a-zA-Z0-9_-]/g, "_");
        a.href = url; a.download = `${safeName}_Audited.xlsx`; document.body.appendChild(a); a.click(); a.remove(); URL.revokeObjectURL(url);
        showStatus("Excel downloaded successfully", "success");
        chittiAddMessage("assistant", currentLanguage === "ta" ? `அரசு விதிகளுக்கு உட்பட்ட '${safeName}_Audited.xlsx' கோப்பு பதிவிறக்கம் செய்யப்பட்டது!` : `Audited '${safeName}_Audited.xlsx' workbook downloaded successfully!`);
    } catch (error) { showStatus(error.message, "error"); alert(`Export error: ${error.message}`); }
    finally { button.disabled = false; button.textContent = "📥 Export Official Excel (.xlsx)"; }
}

/* ==========================================================================
   App Lifecycle Initialization
   ========================================================================== */
window.addEventListener("DOMContentLoaded", () => {
    // Register PWA Service Worker for Offline Site Use
    if ("serviceWorker" in navigator) {
        navigator.serviceWorker.register("/static/sw.js").catch(() => { });
    }

    updateAgentBadge();
    renderProjectSelector();
    loadTemplateCatalog();
    renderChittiChat();

    document.getElementById("extractionItem")?.addEventListener("change", event => updateExtractionPages(Number(event.target.value || 0)));
    ["corpInput", "zoneInput", "workNameInput"].forEach(id => document.getElementById(id)?.addEventListener("change", saveDraft));

    const undoButton = document.getElementById("undoButton");
    if (undoButton) {
        let holdTimer; let longPressed = false;
        undoButton.addEventListener("pointerdown", () => { longPressed = false; holdTimer = setTimeout(() => { longPressed = true; openHistoryPanel(); }, 650); });
        ["pointerup", "pointerleave", "pointercancel"].forEach(event => undoButton.addEventListener(event, () => clearTimeout(holdTimer)));
        undoButton.addEventListener("click", event => { if (longPressed) { event.preventDefault(); return; } undoLastChange(); });
    }

    const restored = restoreDraft();
    if (!restored) {
        loadSampleData();
    } else {
        showResumeChoice();
    }

    if (currentLanguage === "ta") {
        currentLanguage = "en";
        toggleLanguage();
    }
});

// --- Bottom Embedded Browser & Gemini File-Attach Drawer ---
function toggleBottomBrowserDrawer(forceState) {
    const drawer = document.getElementById("bottomBrowserDrawer");
    if (!drawer) return;
    const isOpen = drawer.style.display === "flex";
    const nextOpen = typeof forceState === "boolean" ? forceState : !isOpen;
    drawer.style.display = nextOpen ? "flex" : "none";
    if (nextOpen) {
        const frame = document.getElementById("embeddedBrowserFrame");
        if (frame && frame.src === "about:blank") {
            loadBrowserUrl();
        }
    }
}

function setDrawerStatus(message, isError = false) {
    const banner = document.getElementById("drawerStatusBanner");
    if (!banner) return;
    if (!message) {
        banner.style.display = "none";
        banner.textContent = "";
        return;
    }
    banner.style.display = "block";
    banner.style.background = isError ? "#fef2f2" : "#eff6ff";
    banner.style.color = isError ? "#991b1b" : "#1e40af";
    banner.textContent = message;
}

function loadBrowserUrl() {
    const input = document.getElementById("browserUrlInput");
    const frame = document.getElementById("embeddedBrowserFrame");
    if (!input || !frame) return;
    let url = (input.value || "").trim();
    if (!url) return;
    if (!/^https?:\/\//i.test(url)) url = "https://" + url;
    input.value = url;

    const lower = url.toLowerCase();
    if (lower.includes("gemini.google.com") || lower.includes("google.com")) {
        frame.src = "about:blank";
        setDrawerStatus(
            "Gemini & Google block embedding inside an iframe (X-Frame-Options security). Click '↗ Open Gemini' to open https://gemini.google.com/ in a separate tab/window, or use Template Studio AI directly in the app."
        );
        return;
    }

    setDrawerStatus("Loading " + url + " ...");
    frame.src = url;
}

function openGeminiDirect() {
    window.open("https://gemini.google.com/", "_blank", "noopener");
}

function openGeminiPopup() {
    window.open("https://gemini.google.com/", "GeminiSideWindow", "width=540,height=780,resizable=yes,scrollbars=yes");
}

async function handleDrawerFileAttach(fileList) {
    if (!fileList || !fileList.length) return;
    const files = Array.from(fileList);
    const requestProjectId = typeof activeProjectId !== "undefined" ? activeProjectId : null;
    setDrawerStatus(`Extracting data from ${files.length} file(s) via Gemini API...`);

    const pdfFiles = files.filter(f => f.type === "application/pdf" || f.name.toLowerCase().endsWith(".pdf"));
    const imageFiles = files.filter(f => !pdfFiles.includes(f));
    const extractedRows = [];

    try {
        if (imageFiles.length) {
            const formData = new FormData();
            imageFiles.forEach(f => formData.append("files", f));
            const res = await fetch("/api/v1/extract-measurements-batch", { method: "POST", body: formData });
            if (!res.ok) {
                const err = await res.json().catch(() => ({}));
                throw new Error(err.detail || "Image extraction failed");
            }
            const data = await res.json();
            const rows = data.preview?.rows || data.measurements || data.rows || [];
            rows.forEach(r => {
                const imgIdx = Math.max(0, Math.min(imageFiles.length - 1, Number(r.source_page || 1) - 1));
                extractedRows.push({ ...r, source_file: imageFiles[imgIdx].name, source_page: r.source_page || 1, confidence: r.confidence ?? null });
            });
        }

        for (const pdf of pdfFiles) {
            const formData = new FormData();
            formData.append("file", pdf);
            const res = await fetch("/api/v1/extract-measurement", { method: "POST", body: formData });
            if (!res.ok) {
                const err = await res.json().catch(() => ({}));
                throw new Error(err.detail || `PDF extraction failed (${pdf.name})`);
            }
            const data = await res.json();
            const rows = data.preview?.rows || data.measurements || data.rows || [];
            rows.forEach(r => {
                extractedRows.push({ ...r, source_file: pdf.name, source_page: r.source_page || 1, confidence: r.confidence ?? null });
            });
        }

        if (typeof activeProjectId !== "undefined" && activeProjectId !== requestProjectId) {
            setDrawerStatus("Active project changed during extraction; results discarded to prevent cross-project edits.", true);
            return;
        }

        if (!extractedRows.length) {
            setDrawerStatus("No measurement rows detected in the attached file(s).", true);
            return;
        }

        // Preserve source filename, page, confidence & depth_text and route through mandatory user approval
        const normalizedRows = extractedRows.map(r => ({
            ...r,
            source_file: r.source_file || files[Math.max(0, Math.min(files.length - 1, (Number(r.source_page || 1) - 1)))]?.name || files[0].name,
            source_page: r.source_page || 1,
            confidence: r.confidence ?? null,
            depth_text: r.depth_text ?? r.depth ?? null
        }));

        if (typeof renderExtractionPreview === "function") {
            renderExtractionPreview({
                filename: files[0].name,
                files: files.map(f => f.name),
                projectId: requestProjectId,
                preview: { rows: normalizedRows },
                requires_approval: true
            });
            setDrawerStatus(`Extracted ${normalizedRows.length} row(s). Review & click 'Approve & Add to Excel' above.`);
        } else {
            setDrawerStatus("Preview UI unavailable; extraction held for review.", true);
        }
    } catch (e) {
        setDrawerStatus("Extract error: " + e.message, true);
    } finally {
        const input = document.getElementById("drawerFileInput");
        if (input) input.value = "";
    }
}

function applyOutputFormatSpec(specText) {
    const names = String(specText || "")
        .split(/[,|\n]+/)
        .map(s => s.trim())
        .filter(Boolean);
    if (!names.length) return false;
    const existingByLower = new Map(
        (projectData.custom_columns || []).map(c => [String(c.name || "").toLowerCase(), c])
    );
    projectData.custom_columns = names.map((name, idx) => {
        const existing = existingByLower.get(name.toLowerCase());
        return existing ? { ...existing, name } : { id: `custom_${Date.now()}_${idx}`, name, type: "text" };
    });
    projectData.output_format = names;
    if (typeof renderItems === "function") renderItems();
    if (typeof saveDraft === "function") saveDraft("Updated output format");
    setDrawerStatus(`Output format updated with columns: ${names.join(", ")}`);
    return true;
}

function openOutputFormatPrompt() {
    const current = (projectData.custom_columns || []).map(c => c.name).join(", ");
    const input = prompt(
        "Enter custom output columns (comma-separated), e.g. Remarks, Rate, Amount, Contractor:",
        current || "Remarks, Rate, Amount"
    );
    if (input !== null && input.trim()) {
        applyOutputFormatSpec(input);
    }
}

function renderMappingReview(summary) {
    const box = document.getElementById("mappingReviewBox");
    if (!box) return;
    const reviews = summary?.needs_review || [];
    if (!reviews.length) { box.style.display = "none"; box.innerHTML = ""; return; }
    box.style.display = "block";
    box.innerHTML = `<strong>⚠️ Ambiguous Item Mappings (${reviews.length}) — Review Required:</strong><br>` +
        reviews.map((item, idx) => {
            const cands = (item.candidates || []).map(c =>
                `<label style="margin-right:8px;"><input type="radio" name="map_${idx}" data-est-sno="${escapeHtml(item.estimate_sno)}" value="${c.row}"> Row ${c.row}: ${escapeHtml(c.desc)} (Qty ${c.qty}, Rate ${c.rate})</label>`
            ).join("") + `<label><input type="radio" name="map_${idx}" data-est-sno="${escapeHtml(item.estimate_sno)}" value="reject" checked> Reject / Leave Unmapped</label>`;
            return `<div style="margin-top:4px; padding:4px; background:#fff; border:1px solid #fde68a;"><b>Est #${escapeHtml(item.estimate_sno)}:</b> ${escapeHtml(item.estimate_desc)}<div style="margin-top:2px;">${cands}</div></div>`;
        }).join("") +
        `<div style="margin-top:6px; display:flex; gap:8px;">` +
        `<button class="btn btn-primary btn-sm" onclick="applySelectedMappingsAndVerify()">✅ Apply Selected &amp; Re-Verify</button>` +
        `<button class="btn btn-secondary btn-sm" onclick="runBillFormReconcile(true)">📄 Proceed as Draft Export</button>` +
        `</div>`;
}

function collectSelectedManualMappings() {
    const box = document.getElementById("mappingReviewBox");
    if (!box) return {};
    const mappings = {};
    box.querySelectorAll('input[type="radio"]:checked').forEach(radio => {
        const sno = radio.getAttribute("data-est-sno");
        if (sno) mappings[sno] = radio.value;
    });
    return mappings;
}

function applySelectedMappingsAndVerify() {
    const mappings = collectSelectedManualMappings();
    runBillFormReconcile(false, mappings);
}

async function runBillFormReconcile(allowDraft = false, manualMappings = null) {
    const estFile = document.getElementById("reconcileEstInput")?.files?.[0];
    const billFile = document.getElementById("reconcileBillInput")?.files?.[0];
    if (!estFile || !billFile) {
        setDrawerStatus("Please select both Estimate (.xls/.xlsx) and Bill Form (.xls/.xlsx) files.", true);
        return;
    }
    const alignment = document.getElementById("reconcileAlignSelect")?.value || "center";
    const rounding = document.getElementById("reconcileRoundSelect")?.value || "rounddown";
    setDrawerStatus(allowDraft ? "Generating Draft Reconciled Excel..." : "Running Verified Reconciliation & Audit Gate...");

    const formData = new FormData();
    formData.append("estimate_file", estFile);
    formData.append("bill_form_file", billFile);
    formData.append("alignment", alignment);
    formData.append("rounding_mode", rounding);
    formData.append("allow_draft", String(Boolean(allowDraft)));
    if (manualMappings && Object.keys(manualMappings).length) {
        formData.append("manual_mappings", JSON.stringify(manualMappings));
    }

    try {
        const res = await fetch("/api/v1/reconcile-bill-form", { method: "POST", body: formData });
        if (res.status === 409) {
            const err = await res.json().catch(() => ({}));
            const summary = err.detail?.summary || {};
            renderMappingReview(summary);
            setDrawerStatus(`Verified Export blocked: ${summary.audit_status || "UNVERIFIED"} (findings: ${summary.audit_findings ?? "?"}, review: ${(summary.needs_review || []).length}). Review below or use Draft Export.`, true);
            return;
        }
        if (!res.ok) {
            const err = await res.json().catch(() => ({}));
            throw new Error(typeof err.detail === "string" ? err.detail : (err.detail?.message || "Reconciliation failed"));
        }
        renderMappingReview(null);
        const cd = res.headers.get("Content-Disposition") || "";
        const fnameMatch = cd.match(/filename="([^"]+)"/i);
        const downloadName = fnameMatch ? fnameMatch[1] : `${allowDraft ? "DRAFT" : "VERIFIED"}_Reconciled_Bill_Form.xlsx`;
        const summary = JSON.parse(res.headers.get("X-Reconcile-Summary") || "{}");
        const blob = await res.blob();
        const url = window.URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = downloadName;
        document.body.appendChild(a);
        a.click();
        a.remove();
        window.URL.revokeObjectURL(url);
        setDrawerStatus(`Downloaded ${downloadName} | Matched: ${summary.matched_items ?? "?"}, Audit: ${summary.audit_status ?? "?"}, Verified: ${Boolean(summary.export_verified)}`);
    } catch (e) {
        setDrawerStatus("Reconcile error: " + e.message, true);
    }
}

function triggerMobileVoice() {
    const Recognition = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (Recognition) {
        voiceCommand();
        return;
    }
    const visibleInput = document.getElementById("agentCommandInput");
    if (visibleInput) {
        visibleInput.scrollIntoView({ behavior: "smooth", block: "center" });
        visibleInput.focus();
    }
}

function filterProjectsBySearch(query) {
    const select = document.getElementById("projectSelector");
    if (!select) return;
    const q = String(query || "").trim().toLowerCase();
    Array.from(select.options).forEach(opt => {
        const match = !q || opt.textContent.toLowerCase().includes(q);
        opt.hidden = !match;
    });
}

async function generateBillPackage(allowDraft = false) {
    const status = document.getElementById("billBuilderStatus");
    const billType = document.getElementById("billTypeSelect")?.value || "first_final";
    const prevPaid = toNullableNumber(document.getElementById("prevBillPaidInput")?.value);
    const payload = {
        ...projectData,
        bill_type: billType,
        allow_draft: Boolean(allowDraft),
        header: {
            ...(projectData.header || {}),
            previous_bill_paid: prevPaid,
        },
        deductions: {
            gst_pct: Number(document.getElementById("billGstPct")?.value ?? 18),
            lwf_pct: Number(document.getElementById("billLwfPct")?.value ?? 1),
            stability_pct: Number(document.getElementById("billStabPct")?.value ?? 2.5),
            it_pct: Number(document.getElementById("billItPct")?.value ?? 2),
        },
    };
    if (status) { status.textContent = "Building Bill Package..."; status.className = "status-message"; }
    try {
        const res = await fetch("/api/v1/build-bill", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify(payload),
        });
        if (res.status === 409) {
            const err = await res.json().catch(() => ({}));
            const msgs = (err.detail?.validation?.findings || []).map(f => f.message).join(" | ");
            if (status) { status.textContent = `Verified Bill blocked: ${msgs || "Validation issues found."}`; status.className = "status-message error"; }
            return;
        }
        if (!res.ok) {
            const err = await res.json().catch(() => ({}));
            throw new Error(err.detail || "Bill generation failed");
        }
        const cd = res.headers.get("Content-Disposition") || "";
        const m = cd.match(/filename="([^"]+)"/i);
        const fname = m ? m[1] : `${allowDraft ? "DRAFT" : "VERIFIED"}_Bill_Package.xlsx`;
        const blob = await res.blob();
        const url = window.URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url; a.download = fname;
        document.body.appendChild(a); a.click(); a.remove();
        window.URL.revokeObjectURL(url);
        if (status) { status.textContent = `Downloaded ${fname}`; status.className = "status-message success"; }
    } catch (e) {
        if (status) { status.textContent = e.message; status.className = "status-message error"; }
    }
}

function recalcBatchPreviewRow(inputEl) {
    const rowEl = inputEl?.closest(".batch-prop-row");
    if (!rowEl) return;
    const inputs = rowEl.querySelectorAll("input");
    const n1 = toNullableNumber(inputs[3].value) ?? 1;
    const n2 = toNullableNumber(inputs[4].value) ?? 1;
    const l = toNullableNumber(inputs[5].value);
    const b = toNullableNumber(inputs[6].value);
    const dRaw = inputs[7].value.trim();
    let d = toNullableNumber(dRaw);
    if (d === null && dRaw) {
        try {
            const nums = dRaw.replace(/[()]/g, "").split("+").map(Number).filter(Number.isFinite);
            if (nums.length) d = nums.reduce((a, c) => a + c, 0) / (dRaw.includes("/") ? nums.length : 1);
        } catch {}
    }
    const qtyEl = rowEl.querySelector(".batch-est-qty");
    if (!qtyEl) return;
    if (l === null && b === null && d === null) { qtyEl.textContent = "?"; return; }
    const qty = n1 * n2 * (l ?? 1) * (b ?? 1) * (d ?? 1);
    qtyEl.textContent = qty.toFixed(3);
}

function showProposedBatchPreview(rows, projectId) {
    window.pendingBatchProposal = { rows, projectId };
    const box = document.getElementById("proposedChangesBox");
    if (!box) return;
    box.style.display = "block";
    box.innerHTML = `<strong>📋 Proposed Voice Measurements (${rows.length} rows) — Edit &amp; Verify Destination before adding:</strong>` +
        `<div style="display:grid;grid-template-columns:55px 75px 2fr 55px 55px 60px 60px 75px 75px;gap:4px;font-weight:bold;margin-top:6px;"><span>Item#</span><span>Page</span><span>Description</span><span>Nos1</span><span>Nos2</span><span>L</span><span>B</span><span>D</span><span>Est.Qty</span></div>` +
        rows.map((r, i) => {
            const dVal = r.depth ?? toNullableNumber(r.depth_text) ?? r.depth_text ?? "";
            const dNum = toNullableNumber(dVal);
            const hasDim = r.length != null || r.breadth != null || dNum != null;
            const qty = (Number(r.nos_1 ?? 1) * Number(r.nos_2 ?? 1) * Number(r.length ?? 1) * Number(r.breadth ?? 1) * Number(dNum ?? 1));
            return `<div class="batch-prop-row" data-idx="${i}" style="display:grid;grid-template-columns:55px 75px 2fr 55px 55px 60px 60px 75px 75px;gap:4px;margin-top:4px;">` +
                `<input type="number" class="form-control" value="${escapeHtml(r.item_no ?? 1)}" style="padding:3px;">` +
                `<input type="text" class="form-control" value="${escapeHtml(r.page_name || "Page 1")}" style="padding:3px;">` +
                `<input type="text" class="form-control" value="${escapeHtml(r.description || "")}" style="padding:3px;">` +
                `<input type="number" step="any" class="form-control" value="${escapeHtml(r.nos_1 ?? 1)}" oninput="recalcBatchPreviewRow(this)" style="padding:3px;">` +
                `<input type="number" step="any" class="form-control" value="${escapeHtml(r.nos_2 ?? 1)}" oninput="recalcBatchPreviewRow(this)" style="padding:3px;">` +
                `<input type="number" step="any" class="form-control" value="${escapeHtml(r.length ?? "")}" oninput="recalcBatchPreviewRow(this)" style="padding:3px;">` +
                `<input type="number" step="any" class="form-control" value="${escapeHtml(r.breadth ?? "")}" oninput="recalcBatchPreviewRow(this)" style="padding:3px;">` +
                `<input type="text" class="form-control" value="${escapeHtml(dVal)}" oninput="recalcBatchPreviewRow(this)" style="padding:3px;">` +
                `<span class="batch-est-qty" style="align-self:center;font-weight:600;">${hasDim ? qty.toFixed(3) : "?"}</span></div>`;
        }).join("") +
        `<div id="batchPropError" class="status-message error" style="margin-top:4px;"></div>` +
        `<div style="display:flex; gap:8px; margin-top:6px;">` +
        `<button class="btn btn-success btn-sm" onclick="applyProposedBatchChanges()">✅ Approve &amp; Add Rows</button>` +
        `<button class="btn btn-secondary btn-sm" onclick="cancelProposedBatchChanges()">Cancel</button></div>`;
}

function applyProposedBatchChanges() {
    const prop = window.pendingBatchProposal;
    if (!prop || !prop.rows?.length) return;
    if (prop.projectId && prop.projectId !== activeProjectId) {
        cancelProposedBatchChanges();
        return;
    }
    const errEl = document.getElementById("batchPropError");
    const rowEls = [...document.querySelectorAll("#proposedChangesBox .batch-prop-row")];
    const validated = [];

    for (let i = 0; i < rowEls.length; i++) {
        const orig = prop.rows[i] || {};
        const inputs = rowEls[i].querySelectorAll("input");
        const itemNo = Number(inputs[0].value);
        const pageName = inputs[1].value.trim();
        const desc = inputs[2].value.trim();
        const nos1 = toNullableNumber(inputs[3].value);
        const nos2 = toNullableNumber(inputs[4].value);
        const length = toNullableNumber(inputs[5].value);
        const breadth = toNullableNumber(inputs[6].value);
        const depthRaw = inputs[7].value.trim();
        const isDepthExpr = /[+*/()]/.test(depthRaw);
        const depthText = isDepthExpr ? depthRaw : null;
        const depthCalc = isDepthExpr ? `=${depthRaw}` : null;
        const depth = isDepthExpr ? null : toNullableNumber(depthRaw);

        // Strict stable item ID match (NO positional array fallback)
        const item = projectData.items.find(it => Number(it.sl_no) === itemNo);
        if (!item) {
            if (errEl) errEl.textContent = `Row ${i + 1}: Item sl_no #${inputs[0].value} not found in this project.`;
            return;
        }
        const page = (item.pages || []).find(p => String(p.page_name || "").toLowerCase() === pageName.toLowerCase());
        if (!page) {
            if (errEl) errEl.textContent = `Row ${i + 1}: Page "${pageName}" not found in Item #${itemNo}.`;
            return;
        }
        if (length === null && breadth === null && depth === null && !depthText) {
            if (errEl) errEl.textContent = `Row ${i + 1}: At least one dimension (L, B, or D) is required.`;
            return;
        }
        validated.push({
            page,
            row: {
                description: desc || "Measurement Row",
                nos_1: nos1 ?? 1,
                nos_2: nos2 ?? 1,
                length,
                breadth,
                depth,
                depth_text: depthText,
                depth_calc: depthCalc,
                formula_type: orig.formula_type || null,
                unit_hint: orig.unit_hint || null,
                diameter_mm: orig.diameter_mm || null,
                source_file: orig.source_file || "voice-batch",
                source_page: orig.source_page || 1,
            },
        });
    }

    validated.forEach(({ page, row }) => page.measurements.push(row));
    window.pendingBatchProposal = null;
    const box = document.getElementById("proposedChangesBox");
    if (box) { box.style.display = "none"; box.innerHTML = ""; }
    if (typeof renderItems === "function") renderItems();
    if (typeof saveDraft === "function") saveDraft("Voice batch measurements");
    if (typeof updateReviewPanel === "function") updateReviewPanel();
}

function cancelProposedBatchChanges() {
    window.pendingBatchProposal = null;
    const box = document.getElementById("proposedChangesBox");
    if (box) { box.style.display = "none"; box.innerHTML = ""; }
}


/* ==========================================================================
   Sprint 04C: AI Excel Template Studio & Voice Customization
   ========================================================================== */
let studioProfile = null;
let studioTemplate = null;
let studioFormulaTemplates = {
    none: { label: "None (Data / Manual)" },
    lbd: { label: "Volume (=Nos x L x B x D)" },
    area: { label: "Area (=Nos x L x B)" },
    rate_qty: { label: "Amount (=Qty x Rate)" },
    diff_est_exec: { label: "More / Less (=Exec - Est)" },
    percent_var: { label: "Variance % (=(Exec-Est)/Est)" },
    custom_expr: { label: "Custom Safe Formula" },
};
let studioInitialized = false;
let pendingExternalImport = null;
let pendingStudioVoiceChange = null;

async function initTemplateStudio() {
    await studioRefreshAiBadge();
    await studioLoadReferenceSamples();
    await studioRefreshSavedList();
    studioInitialized = true;
}

async function studioRefreshAiBadge() {
    const badge = document.getElementById("studioAiStatusBadge");
    if (!badge) return;
    try {
        const res = await fetch("/api/v1/health");
        if (res.ok) {
            const data = await res.json();
            const active = data.active_agent || "Built-in";
            badge.textContent = `Active AI: ${active}`;
            badge.style.background = data.gemini_configured ? "#dbeafe" : (data.deepseek_configured ? "#d1fae5" : "#f1f5f9");
            badge.style.color = data.gemini_configured ? "#1e40af" : (data.deepseek_configured ? "#065f46" : "#334155");
            return;
        }
    } catch { }
    badge.textContent = "Backend API: Offline (Static Hosting — Local Mode)";
    badge.style.background = "#fef3c7";
    badge.style.color = "#92400e";
}

async function studioLoadReferenceSamples() {
    const sel = document.getElementById("studioSampleSelect");
    if (!sel) return;
    try {
        const res = await fetch("/api/v1/studio/reference-samples");
        if (!res.ok) return;
        const data = await res.json();
        if (data.formula_templates) studioFormulaTemplates = data.formula_templates;
        const current = sel.value;
        sel.innerHTML = `<option value="">-- Choose Reference Workbook --</option>` +
            (data.samples || []).map(s => `<option value="${escapeHtml(s.id)}">${escapeHtml(s.label)} (${escapeHtml(s.filename)})</option>`).join("");
        if (current) sel.value = current;
    } catch { }
}

async function studioInspectSample() {
    const sampleId = document.getElementById("studioSampleSelect")?.value;
    const status = document.getElementById("studioInspectStatus");
    if (!sampleId) {
        if (status) status.textContent = "Choose a reference sample first.";
        return;
    }
    const form = new FormData();
    form.append("sample_id", sampleId);
    await _runStudioInspect(form);
}

async function studioInspectUpload() {
    const file = document.getElementById("studioFileInput")?.files?.[0];
    const status = document.getElementById("studioInspectStatus");
    if (!file) {
        if (status) status.textContent = "Choose an .xls or .xlsx file first.";
        return;
    }
    const form = new FormData();
    form.append("file", file);
    await _runStudioInspect(form);
}

async function _runStudioInspect(formData) {
    const status = document.getElementById("studioInspectStatus");
    if (status) { status.textContent = "Inspecting workbook sheets, formulas & print settings..."; status.className = "status-message"; }
    try {
        const res = await fetch("/api/v1/studio/inspect", { method: "POST", body: formData });
        const data = await res.json();
        if (!res.ok) throw new Error(data.detail || "Inspection failed");
        studioProfile = data;
        studioTemplate = JSON.parse(JSON.stringify(data.default_template));
        if (status) { status.textContent = `Inspected '${data.file}' (${data.sheet_count} sheet(s)) — original file preserved.`; status.className = "status-message success"; }
        studioRenderInspection();
        studioRenderCustomizer();
        studioRenderPreview();
    } catch (err) {
        if (status) { status.textContent = err.message; status.className = "status-message error"; }
    }
}

function studioRenderInspection() {
    const card = document.getElementById("studioAnalysisCard");
    if (!card || !studioProfile) return;
    card.hidden = false;
    document.getElementById("studioWorkbookTypeBadge").textContent = `Type: ${studioProfile.workbook_type || "Custom"}`;

    const sheetsHtml = (studioProfile.sheets || []).map(s => {
        const printStr = s.print_settings ? `${s.print_settings.paper || "A4"} · ${s.print_settings.orientation || "portrait"}` : "A4";
        return `<details class="task-card" style="margin-bottom:6px;">
            <summary><b>${escapeHtml(s.name)}</b> · ${s.rows}×${s.columns} · ${s.formula_count} formulas · Print: ${escapeHtml(printStr)}</summary>
            <div style="font-size:0.84rem;margin-top:6px;">
                <p><b>Columns (${(s.detected_columns || []).length}):</b> ${escapeHtml((s.detected_columns || []).map(c => c.label).join(", ") || "None")}</p>
                <p><b>Merged Ranges:</b> ${escapeHtml((s.merged_ranges || []).slice(0, 8).join(", ") || "None")}</p>
                <p><b>Formula Samples:</b> ${escapeHtml((s.formulas || []).slice(0, 5).map(f => `${f.cell} ${f.formula}`).join(" | ") || "None")}</p>
            </div>
        </details>`;
    }).join("");

    const linksCount = (studioProfile.cross_sheet_dependencies || []).length;
    const namedCount = (studioProfile.named_ranges || []).length;
    document.getElementById("studioStructureDetails").innerHTML =
        `<p style="margin:0 0 8px;"><b>Named Ranges:</b> ${namedCount} · <b>Cross-Sheet Links:</b> ${linksCount}</p>` + sheetsHtml;

    const exp = studioProfile.explanation || {};
    document.getElementById("studioAiExplanation").textContent =
        `[Built-in Analyzer]\n${exp.tamil || ""}\n\n${exp.english || ""}`;
}

async function studioAskAi(action) {
    if (!studioProfile) return;
    const box = document.getElementById("studioAiExplanation");
    const question = document.getElementById("studioAiQuestion")?.value?.trim() || "";
    box.textContent = "Analyzing workbook...";
    try {
        const res = await fetch("/api/v1/studio/explain", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ profile: studioProfile, action, question }),
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.detail || "AI explanation failed");
        const issues = (data.potential_issues || []).length ? `\n\nIssues:\n- ${data.potential_issues.join("\n- ")}` : "";
        box.textContent = `[Provider: ${data.provider}]\n${data.tamil || ""}\n\n${data.english || ""}${issues}`;
    } catch (err) {
        box.textContent = `Error: ${err.message}`;
    }
}

async function studioCompareFiles() {
    const fA = document.getElementById("studioCompareA")?.files?.[0];
    const fB = document.getElementById("studioCompareB")?.files?.[0];
    const out = document.getElementById("studioCompareResult");
    if (!fA || !fB) { if (out) out.textContent = "Select both File A and File B."; return; }
    out.textContent = "Comparing workbooks...";
    const form = new FormData();
    form.append("file_a", fA);
    form.append("file_b", fB);
    try {
        const res = await fetch("/api/v1/studio/compare", { method: "POST", body: form });
        const data = await res.json();
        if (!res.ok) throw new Error(data.detail || "Compare failed");
        out.textContent = data.summary;
        out.className = "status-message success";
    } catch (err) {
        out.textContent = err.message;
        out.className = "status-message error";
    }
}

function studioRenderCustomizer() {
    const card = document.getElementById("studioCustomizeCard");
    if (!card || !studioTemplate) return;
    card.hidden = false;
    document.getElementById("studioTplName").value = studioTemplate.name || "";
    document.getElementById("studioTplHeader").value = studioTemplate.header_title || "";
    document.getElementById("studioTplFooter").value = studioTemplate.footer_text || "";
    document.getElementById("studioTplDecimals").value = String(studioTemplate.rounding?.decimals ?? 2);
    document.getElementById("studioTplPaper").value = studioTemplate.print_settings?.paper || "A4";
    document.getElementById("studioTplOrientation").value = studioTemplate.print_settings?.orientation || "portrait";

    const cols = studioTemplate.sheets?.[0]?.columns || [];
    const tbody = document.getElementById("studioColumnsBody");
    const tplOptions = Object.entries(studioFormulaTemplates).map(([k, v]) => `<option value="${k}">${escapeHtml(v.label || k)}</option>`).join("");

    tbody.innerHTML = cols.map((col, idx) => `
        <tr>
            <td style="padding:4px;border:1px solid #cbd5e1;text-align:center;">${idx + 1}</td>
            <td style="padding:4px;border:1px solid #cbd5e1;"><input type="text" value="${escapeHtml(col.label)}" onchange="studioUpdateCol(${idx}, 'label', this.value)" style="width:100%;min-width:110px;"></td>
            <td style="padding:4px;border:1px solid #cbd5e1;">
                <select onchange="studioUpdateCol(${idx}, 'align', this.value)">
                    <option value="left" ${col.align === "left" ? "selected" : ""}>Left</option>
                    <option value="center" ${col.align === "center" ? "selected" : ""}>Center</option>
                    <option value="right" ${col.align === "right" ? "selected" : ""}>Right</option>
                </select>
            </td>
            <td style="padding:4px;border:1px solid #cbd5e1;"><input type="number" min="0" max="4" value="${col.decimals ?? 2}" onchange="studioUpdateCol(${idx}, 'decimals', Number(this.value))" style="width:55px;"></td>
            <td style="padding:4px;border:1px solid #cbd5e1;"><input type="number" min="6" max="60" value="${col.width ?? 16}" onchange="studioUpdateCol(${idx}, 'width', Number(this.value))" style="width:55px;"></td>
            <td style="padding:4px;border:1px solid #cbd5e1;">
                <select id="studioColFormula_${idx}" onchange="studioUpdateCol(${idx}, 'formula_template', this.value)">${tplOptions}</select>
            </td>
            <td style="padding:4px;border:1px solid #cbd5e1;"><input type="text" value="${escapeHtml(col.custom_formula || "")}" placeholder="{qty}*{rate}" onchange="studioUpdateCol(${idx}, 'custom_formula', this.value)" style="width:100%;min-width:95px;"></td>
            <td style="padding:4px;border:1px solid #cbd5e1;white-space:nowrap;">
                <button class="btn btn-secondary btn-sm" onclick="studioMoveCol(${idx}, -1)">↑</button>
                <button class="btn btn-secondary btn-sm" onclick="studioMoveCol(${idx}, 1)">↓</button>
                <button class="btn btn-danger btn-sm" onclick="studioRemoveCol(${idx})">✕</button>
            </td>
        </tr>
    `).join("");

    cols.forEach((col, idx) => {
        const sel = document.getElementById(`studioColFormula_${idx}`);
        if (sel) sel.value = col.formula_template || "none";
    });
}

function studioSyncMeta() {
    if (!studioTemplate) return;
    studioTemplate.name = document.getElementById("studioTplName").value.trim() || "Custom Template";
    studioTemplate.header_title = document.getElementById("studioTplHeader").value.trim();
    studioTemplate.footer_text = document.getElementById("studioTplFooter").value.trim();
    studioTemplate.rounding = { decimals: Number(document.getElementById("studioTplDecimals").value || 2), mode: "round" };
    studioTemplate.print_settings = {
        ...(studioTemplate.print_settings || {}),
        paper: document.getElementById("studioTplPaper").value,
        orientation: document.getElementById("studioTplOrientation").value,
    };
    studioRenderPreview();
}

function studioUpdateCol(idx, field, val) {
    const cols = studioTemplate?.sheets?.[0]?.columns;
    if (!cols || !cols[idx]) return;
    cols[idx][field] = val;
    if (field === "label" && !cols[idx].key) {
        cols[idx].key = String(val).toLowerCase().replace(/[^a-z0-9]+/g, "_");
    }
    if (field === "decimals") {
        cols[idx].number_format = val === 0 ? "0" : ("0." + "0".repeat(val));
    }
    studioRenderPreview();
}

function studioAddColumn(label = "Remarks", formulaTpl = "none", decimals = 2) {
    if (!studioTemplate) return;
    studioTemplate.sheets[0].columns.push({
        key: String(label).toLowerCase().replace(/[^a-z0-9]+/g, "_") + "_" + (studioTemplate.sheets[0].columns.length + 1),
        label,
        align: "left",
        width: 16,
        number_format: decimals === 0 ? "0" : ("0." + "0".repeat(decimals)),
        decimals,
        formula_template: formulaTpl,
        custom_formula: "",
        font_bold: false,
    });
    studioRenderCustomizer();
    studioRenderPreview();
}

function studioMoveCol(idx, delta) {
    const cols = studioTemplate?.sheets?.[0]?.columns;
    if (!cols) return;
    const target = idx + delta;
    if (target < 0 || target >= cols.length) return;
    [cols[idx], cols[target]] = [cols[target], cols[idx]];
    studioRenderCustomizer();
    studioRenderPreview();
}

function studioRemoveCol(idx) {
    const cols = studioTemplate?.sheets?.[0]?.columns;
    if (!cols) return;
    cols.splice(idx, 1);
    studioRenderCustomizer();
    studioRenderPreview();
}

function _getStudioPreviewRows() {
    const src = document.getElementById("studioPreviewSource")?.value || "reference";
    if (src === "mbook") {
        return (projectData.items || []).map((it, i) => ({
            sl_no: it.sl_no || i + 1,
            description: it.specification || it.title || "",
            qty: Number(it.estimate_qty || 0),
            rate: Number(it.rate || 0),
            unit: it.unit || "",
        }));
    }
    return studioProfile?.sheets?.[0]?.sample_rows || [];
}

function studioRenderPreview() {
    const card = document.getElementById("studioPreviewCard");
    const host = document.getElementById("studioLivePreviewTable");
    if (!card || !host || !studioTemplate) return;
    card.hidden = false;
    const cols = studioTemplate.sheets?.[0]?.columns || [];
    const rows = _getStudioPreviewRows();
    const defaultDec = Number(studioTemplate.rounding?.decimals ?? 2);

    const headerHtml = cols.map(c => `<th style="padding:6px;border:1px solid #94a3b8;background:#1e3a8a;color:#fff;text-align:${c.align || "center"};">${escapeHtml(c.label)}</th>`).join("");
    const bodyHtml = (rows.length ? rows : [{}]).map(r => {
        const tds = cols.map(c => {
            let val = r[c.key] ?? "";
            if (c.formula_template === "rate_qty") {
                const q = Number(r.qty ?? r.quantity ?? 0);
                const rt = Number(r.rate ?? 0);
                val = (q * rt).toFixed(c.decimals ?? defaultDec);
            } else if (val !== "" && !isNaN(Number(val)) && /qty|rate|amount|total|length|breadth|depth/i.test(c.key)) {
                val = Number(val).toFixed(c.decimals ?? defaultDec);
            }
            return `<td style="padding:5px;border:1px solid #cbd5e1;text-align:${c.align || "left"};">${escapeHtml(String(val))}</td>`;
        }).join("");
        return `<tr>${tds}</tr>`;
    }).join("");

    host.innerHTML = `<div style="font-weight:700;margin-bottom:6px;color:#0f172a;">${escapeHtml(studioTemplate.header_title || studioTemplate.name)}</div>
        <table style="width:100%;border-collapse:collapse;font-size:0.83rem;"><thead><tr>${headerHtml}</tr></thead><tbody>${bodyHtml}</tbody></table>`;
}

async function studioExportExcel() {
    if (!studioTemplate) return;
    const rows = _getStudioPreviewRows();
    try {
        const res = await fetch("/api/v1/studio/export", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ template: studioTemplate, rows, header: projectData.header || {} }),
        });
        if (!res.ok) {
            const err = await res.json().catch(() => ({}));
            throw new Error(err.detail || "Export failed");
        }
        const blob = await res.blob();
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `${(studioTemplate.name || "Custom_Template").replace(/\s+/g, "_")}.xlsx`;
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(url);
        showStatus("Customized Excel exported as a new file (original preserved).", "success");
    } catch (err) {
        showStatus(err.message, "error");
    }
}

const STUDIO_TEMPLATES_KEY = "mbook_studio_templates_v1";

function _readLocalStudioTemplates() {
    try {
        const list = JSON.parse(localStorage.getItem(STUDIO_TEMPLATES_KEY) || "[]");
        return Array.isArray(list) ? list : [];
    } catch {
        return [];
    }
}

function _writeLocalStudioTemplates(list) {
    localStorage.setItem(STUDIO_TEMPLATES_KEY, JSON.stringify(list));
}

async function studioRefreshSavedList() {
    const sel = document.getElementById("studioSavedSelect");
    if (!sel) return;
    window._studioSavedTemplates = _readLocalStudioTemplates();
    sel.innerHTML = `<option value="">-- Local Templates (${window._studioSavedTemplates.length}) --</option>` +
        window._studioSavedTemplates.map(t => `<option value="${escapeHtml(t.id)}">${escapeHtml(t.name)}</option>`).join("");
}

async function studioSaveTemplate() {
    if (!studioTemplate) return;
    studioSyncMeta();
    const list = _readLocalStudioTemplates();
    const id = studioTemplate.id || `tpl_${Date.now()}`;
    const record = { ...studioTemplate, id, updated_at: new Date().toISOString() };
    const idx = list.findIndex(t => t.id === id);
    if (idx >= 0) list[idx] = record;
    else list.unshift(record);
    _writeLocalStudioTemplates(list);
    studioTemplate = record;
    await studioRefreshSavedList();
    showStatus(`Template '${studioTemplate.name}' saved locally to this device.`, "success");
}

function studioLoadSavedTemplate(id) {
    const found = (window._studioSavedTemplates || []).find(t => t.id === id);
    if (!found) return;
    studioTemplate = JSON.parse(JSON.stringify(found));
    studioRenderCustomizer();
    studioRenderPreview();
}

async function studioDuplicateTemplate() {
    if (!studioTemplate) return;
    const copy = JSON.parse(JSON.stringify(studioTemplate));
    copy.id = `tpl_${Date.now()}`;
    copy.name = `${studioTemplate.name || "Template"} (Copy)`;
    const list = _readLocalStudioTemplates();
    list.unshift(copy);
    _writeLocalStudioTemplates(list);
    studioTemplate = copy;
    await studioRefreshSavedList();
    studioRenderCustomizer();
    showStatus(`Duplicated as '${studioTemplate.name}'.`, "success");
}

async function studioDeleteTemplate() {
    if (!studioTemplate?.id) return;
    const list = _readLocalStudioTemplates().filter(t => t.id !== studioTemplate.id);
    _writeLocalStudioTemplates(list);
    await studioRefreshSavedList();
    showStatus("Saved template deleted from local storage.", "success");
}

function studioExportTemplatesJson() {
    const list = _readLocalStudioTemplates();
    const blob = new Blob([JSON.stringify(list, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "mbook_studio_templates_backup.json";
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    showStatus(`Exported ${list.length} template(s) as portable JSON.`, "success");
}

function studioImportTemplatesJson(fileList) {
    const file = fileList?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async () => {
        try {
            const imported = JSON.parse(String(reader.result || "[]"));
            if (!Array.isArray(imported)) throw new Error("Invalid template backup JSON");
            const existing = _readLocalStudioTemplates();
            const byId = new Map(existing.map(t => [t.id, t]));
            imported.forEach(t => { if (t && t.id && t.name) byId.set(t.id, t); });
            _writeLocalStudioTemplates(Array.from(byId.values()));
            await studioRefreshSavedList();
            showStatus(`Imported ${imported.length} template(s) locally.`, "success");
        } catch (err) {
            showStatus(err.message, "error");
        }
    };
    reader.readAsText(file);
}

async function studioPreviewExternalImport() {
    const raw = document.getElementById("studioExternalAiText")?.value || "";
    const host = document.getElementById("studioExternalImportPreview");
    try {
        const res = await fetch("/api/v1/studio/import-ai-mapping", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ raw_text: raw, current_template: studioTemplate }),
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.detail || "Import parse failed");
        pendingExternalImport = data.preview_template;
        host.hidden = false;
        host.innerHTML = `<div style="padding:8px;background:#fffbeb;border:1px solid #fde68a;border-radius:6px;font-size:0.85rem;">
            <strong>Proposed Changes:</strong> ${(data.changes || []).map(c => escapeHtml(c)).join(" · ")}
            <div style="margin-top:6px;display:flex;gap:8px;">
                <button class="btn btn-primary btn-sm" onclick="studioApproveExternalImport()">✅ Approve &amp; Apply</button>
                <button class="btn btn-secondary btn-sm" onclick="document.getElementById('studioExternalImportPreview').hidden=true; pendingExternalImport=null;">Cancel</button>
            </div>
        </div>`;
    } catch (err) {
        host.hidden = false;
        host.innerHTML = `<span style="color:#b91c1c;">${escapeHtml(err.message)}</span>`;
    }
}

function studioApproveExternalImport() {
    if (!pendingExternalImport) return;
    studioTemplate = pendingExternalImport;
    pendingExternalImport = null;
    document.getElementById("studioExternalImportPreview").hidden = true;
    studioRenderCustomizer();
    studioRenderPreview();
    showStatus("External AI mapping applied to Template Studio.", "success");
}

function tryStudioVoiceCustomization(transcript) {
    const t = transcript.toLowerCase();
    const isTemplateIntent = /remarks|decimal|rate into quantity|template|column|landscape|portrait/.test(t) && (studioTemplate || !document.getElementById("studioWorkspace")?.hidden);
    if (!isTemplateIntent) return false;

    if (!studioTemplate) {
        chittiAddMessage("assistant", currentLanguage === "ta"
            ? "முதலில் Template Studio-ல் ஒரு Excel-ஐ inspect செய்யுங்கள்."
            : "Please inspect a reference Excel in Template Studio first.");
        return true;
    }

    const preview = JSON.parse(JSON.stringify(studioTemplate));
    const changes = [];
    if (/remarks/i.test(transcript)) {
        preview.sheets[0].columns.push({
            key: "remarks", label: "Remarks", align: "left", width: 20,
            number_format: "@", decimals: 0, formula_template: "none", custom_formula: "", font_bold: false,
        });
        changes.push("Add 'Remarks' column at the end");
    }
    if (/2\s*decimal|இரண்டு\s*decimal|two\s*decimal/i.test(transcript)) {
        preview.rounding = { decimals: 2, mode: "round" };
        preview.sheets[0].columns.forEach(c => {
            if (/qty|quantity|rate|amount/i.test(c.key)) { c.decimals = 2; c.number_format = "0.00"; }
        });
        changes.push("Set Quantity/Amount precision to 2 decimals");
    }
    if (/rate into quantity|rate\s*\*\s*qty|rate\s*x\s*qty/i.test(transcript)) {
        const amtCol = preview.sheets[0].columns.find(c => /amount|total/i.test(c.key));
        if (amtCol) { amtCol.formula_template = "rate_qty"; changes.push(`Set '${amtCol.label}' formula to Rate × Qty`); }
    }
    if (/landscape/i.test(transcript)) {
        preview.print_settings.orientation = "landscape";
        changes.push("Set print orientation to Landscape");
    }
    if (!changes.length) return false;

    pendingStudioVoiceChange = preview;
    const box = document.getElementById("proposedChangesBox");
    if (box) {
        box.style.display = "block";
        box.innerHTML = `<strong>📊 Proposed Template Customization:</strong><ul>${changes.map(c => `<li>${escapeHtml(c)}</li>`).join("")}</ul>
            <button class="btn btn-primary btn-sm" onclick="approveStudioVoiceChange()">✅ Apply to Template</button>
            <button class="btn btn-secondary btn-sm" onclick="cancelStudioVoiceChange()">Cancel</button>`;
    }
    chittiAddMessage("assistant", `Preview ready: ${changes.join(", ")}. Click Apply to confirm.`);
    return true;
}

function approveStudioVoiceChange() {
    if (!pendingStudioVoiceChange) return;
    studioTemplate = pendingStudioVoiceChange;
    pendingStudioVoiceChange = null;
    const box = document.getElementById("proposedChangesBox");
    if (box) { box.style.display = "none"; box.innerHTML = ""; }
    showWorkspace("studio");
    studioRenderCustomizer();
    studioRenderPreview();
}

function cancelStudioVoiceChange() {
    pendingStudioVoiceChange = null;
    const box = document.getElementById("proposedChangesBox");
    if (box) { box.style.display = "none"; box.innerHTML = ""; }
}
