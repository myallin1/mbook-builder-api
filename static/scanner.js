/**
 * M-Book Integrated Multi-Page Document Scanner (Offline Engine)
 * Supports continuous multi-page capture (10-30+ pages), rotate, reorder, delete,
 * Canvas filters (Original, Color, B&W, Grayscale), brightness/contrast,
 * and offline multi-page PDF generation (Save, Share, or Use in M-Book).
 */
(function () {
    "use strict";

    let scannerPages = []; // { id, rawDataUrl, width, height, rotation, filter, brightness, contrast }
    let activePageIdx = -1;
    let lastGeneratedPdf = null;
    let activeScannerWork = null;
    let persistTimer = null;
    let retakePageIdx = -1;
    let nativeScanSyncTimer = null;
    let lastNativeScanSignature = "";
    let scannerLibraryWorks = [];
    const handledNativeScanIds = new Set();
    const SCANNER_DB_NAME = "mbook_scanner_library_v1";
    const SCANNER_DB_VERSION = 1;

    function _openScannerDb() {
        return new Promise((resolve, reject) => {
            if (!window.indexedDB) return reject(new Error("IndexedDB is unavailable"));
            const req = indexedDB.open(SCANNER_DB_NAME, SCANNER_DB_VERSION);
            req.onupgradeneeded = () => {
                if (!req.result.objectStoreNames.contains("documents")) {
                    req.result.createObjectStore("documents", { keyPath: "id" });
                }
            };
            req.onsuccess = () => resolve(req.result);
            req.onerror = () => reject(req.error || new Error("Could not open scan storage"));
        });
    }

    async function _getScannerWorks() {
        const db = await _openScannerDb();
        return new Promise((resolve, reject) => {
            const req = db.transaction("documents", "readonly").objectStore("documents").getAll();
            req.onsuccess = () => {
                const rawWorks = req.result || [];
                const normalized = rawWorks.map(_normalizeScannerWork);
                normalized.forEach((work, index) => {
                    if (work !== rawWorks[index]) _putScannerWork(work).catch(() => { });
                });
                resolve(normalized.sort((a, b) => (b.updatedAt || 0) - (a.updatedAt || 0)));
            };
            req.onerror = () => reject(req.error || new Error("Could not read scan library"));
        });
    }

    function _normalizeScannerWork(work) {
        const source = work && typeof work === "object" ? work : {};
        const pages = Array.isArray(source.pages) ? source.pages : [];
        const createdAt = Number(source.createdAt) || Number(source.updatedAt) || Date.now();
        const updatedAt = Number(source.updatedAt) || createdAt;
        const tags = Array.isArray(source.tags)
            ? source.tags.map((tag) => String(tag).trim()).filter(Boolean)
            : String(source.tags || "").split(",").map((tag) => tag.trim()).filter(Boolean);
        const normalized = {
            ...source,
            id: String(source.id || _uid()),
            schemaVersion: 2,
            name: String(source.name || "Untitled Document").trim() || "Untitled Document",
            subject: String(source.subject || "").trim(),
            notes: String(source.notes || "").trim(),
            tags,
            starred: Boolean(source.starred),
            createdAt,
            updatedAt,
            pages,
        };
        const alreadyCurrent = source.schemaVersion === 2 && Array.isArray(source.tags)
            && typeof source.subject === "string" && typeof source.notes === "string"
            && typeof source.starred === "boolean";
        return alreadyCurrent ? source : normalized;
    }

    async function _putScannerWork(work) {
        const db = await _openScannerDb();
        return new Promise((resolve, reject) => {
            const tx = db.transaction("documents", "readwrite");
            tx.objectStore("documents").put(work);
            tx.oncomplete = resolve;
            tx.onerror = () => reject(tx.error || new Error("Could not save scan work"));
        });
    }

    async function _deleteScannerWork(id) {
        const db = await _openScannerDb();
        return new Promise((resolve, reject) => {
            const tx = db.transaction("documents", "readwrite");
            tx.objectStore("documents").delete(id);
            tx.oncomplete = resolve;
            tx.onerror = () => reject(tx.error || new Error("Could not delete scan work"));
        });
    }

    function _scheduleWorkSave() {
        if (!activeScannerWork) return;
        clearTimeout(persistTimer);
        persistTimer = setTimeout(() => {
            activeScannerWork.pages = scannerPages;
            activeScannerWork.updatedAt = Date.now();
            _putScannerWork(activeScannerWork).catch((e) => _showToast(e.message));
        }, 120);
        _scheduleNativeScanSync();
    }

    function _flushScannerWork() {
        if (!activeScannerWork) return;
        clearTimeout(persistTimer);
        activeScannerWork.pages = scannerPages;
        activeScannerWork.updatedAt = Date.now();
        _putScannerWork(activeScannerWork).catch(() => { });
        _scheduleNativeScanSync();
    }

    function _pageLabel(index) {
        return `Page ${String(index + 1).padStart(2, "0")}`;
    }

    function _renumberPages() {
        scannerPages.forEach((page, index) => {
            if (page && !page.customName) page.name = _pageLabel(index);
        });
    }

    function _scannerPagesSignature() {
        return JSON.stringify(scannerPages.map((p, idx) => [p.id, p.name || _pageLabel(idx), p.rotation || 0, p.filter || "color", (p.rawDataUrl || "").length]));
    }

    function _scheduleNativeScanSync() {
        if (!window.MBookNative || typeof window.MBookNative.saveScanWorkPages !== "function") return;
        clearTimeout(nativeScanSyncTimer);
        nativeScanSyncTimer = setTimeout(_syncScannerWorkToNative, 1200);
    }

    function _syncScannerWorkToNative() {
        if (!window.MBookNative || typeof window.MBookNative.saveScanWorkPages !== "function") return;
        if (!activeScannerWork) return;
        const signature = `${activeScannerWork.id}|${activeScannerWork.name}|${_scannerPagesSignature()}`;
        if (signature === lastNativeScanSignature) return;
        const pages = scannerPages.map((p, idx) => {
            const raw = String(p.rawDataUrl || "");
            const mime = raw.startsWith("data:image/png") ? "image/png" : "image/jpeg";
            const b64 = raw.includes(",") ? raw.split(",")[1] : "";
            const baseName = String(p.name || _pageLabel(idx)).replace(/[\\/:*?"<>|]+/g, "_").trim() || _pageLabel(idx);
            return { name: `${baseName}.jpg`, mime, b64 };
        }).filter((p) => p.b64);
        try {
            const res = JSON.parse(window.MBookNative.saveScanWorkPages(activeScannerWork.name || "Untitled Document", JSON.stringify(pages)) || "{}");
            if (res && res.ok) {
                lastNativeScanSignature = signature;
            } else {
                _showToast(`Scan folder save failed: ${res && res.error ? res.error : "unknown error"}`);
            }
        } catch (e) {
            _showToast(`Scan folder save failed: ${e.message || e}`);
        }
    }

    window.addEventListener("pagehide", _flushScannerWork);
    document.addEventListener("visibilitychange", () => {
        if (document.visibilityState === "hidden") _flushScannerWork();
    });

    async function _ensureScannerWork() {
        if (activeScannerWork) return activeScannerWork;
        const works = await _getScannerWorks().catch(() => []);
        activeScannerWork = works[0] || {
            id: _uid(), name: "New Scan", createdAt: Date.now(), updatedAt: Date.now(), pages: []
        };
        scannerPages = Array.isArray(activeScannerWork.pages) ? activeScannerWork.pages : [];
        activePageIdx = scannerPages.length ? scannerPages.length - 1 : -1;
        if (!works.length) await _putScannerWork(activeScannerWork);
        return activeScannerWork;
    }

    function _uid() {
        return "pg_" + Date.now() + "_" + Math.floor(Math.random() * 10000);
    }

    function _showToast(msg) {
        const el = document.getElementById("scannerStatusNote");
        if (el) el.textContent = msg;
    }

    window.openAttachMenu = function () {
        const menu = document.getElementById("simpleAttachMenu");
        if (menu) menu.hidden = !menu.hidden;
    };

    window.closeAttachMenu = function () {
        const menu = document.getElementById("simpleAttachMenu");
        if (menu) menu.hidden = true;
    };

    window.openScannerLibrary = async function () {
        const modal = document.getElementById("scannerLibraryModal");
        if (!modal) return;
        modal.hidden = false;
        const empty = document.getElementById("scannerLibraryEmpty");
        try {
            scannerLibraryWorks = await _getScannerWorks();
            window.renderScannerLibrary();
            if (empty) empty.hidden = scannerLibraryWorks.length > 0;
        } catch (e) { if (empty) { empty.hidden = false; empty.textContent = e.message; } }
    };

    function _formatScannerDate(value) {
        try { return new Date(value || Date.now()).toLocaleString([], { dateStyle: "medium", timeStyle: "short" }); }
        catch (_) { return new Date(value || Date.now()).toLocaleString(); }
    }

    function _safeText(value) {
        return String(value ?? "").replace(/[&<>\"']/g, (char) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;", "'": "&#39;" }[char]));
    }

    window.renderScannerLibrary = function () {
        const list = document.getElementById("scannerLibraryList");
        const empty = document.getElementById("scannerLibraryEmpty");
        const summary = document.getElementById("scannerLibrarySummary");
        if (!list) return;
        const query = String(document.getElementById("scannerLibrarySearch")?.value || "").trim().toLowerCase();
        const sort = document.getElementById("scannerLibrarySort")?.value || "updated";
        const works = scannerLibraryWorks.filter((work) => {
            const haystack = [work.name, work.subject, work.notes, ...(work.tags || [])].join(" ").toLowerCase();
            return !query || haystack.includes(query);
        });
        works.sort((a, b) => {
            if (sort === "name") return a.name.localeCompare(b.name);
            if (sort === "created") return (b.createdAt || 0) - (a.createdAt || 0);
            if (sort === "pages") return (b.pages?.length || 0) - (a.pages?.length || 0);
            return (b.updatedAt || 0) - (a.updatedAt || 0);
        });
        if (summary) summary.textContent = `${works.length} document${works.length === 1 ? "" : "s"} • ${works.reduce((sum, work) => sum + (work.pages?.length || 0), 0)} pages`;
        if (empty) {
            empty.hidden = works.length > 0;
            empty.textContent = scannerLibraryWorks.length && query ? "No documents match this search." : "No scanned works yet.";
        }
        list.innerHTML = "";
        works.forEach((work) => {
            const row = document.createElement("article");
            row.style.cssText = "display:grid;grid-template-columns:64px minmax(0,1fr);gap:12px;border:1px solid #cbd5e1;border-radius:14px;padding:11px;background:#fff;box-shadow:0 2px 8px rgba(15,23,42,.05);";
            const cover = document.createElement("button");
            cover.type = "button";
            cover.setAttribute("aria-label", `Open ${work.name}`);
            cover.style.cssText = "width:64px;height:82px;border:0;border-radius:9px;background:#e2e8f0;overflow:hidden;padding:0;display:grid;place-items:center;color:#1e3a8a;";
            if (work.pages?.[0]?.rawDataUrl) {
                const image = document.createElement("img");
                image.src = work.pages[0].rawDataUrl;
                image.alt = "";
                image.style.cssText = "width:100%;height:100%;object-fit:cover;";
                cover.appendChild(image);
            } else {
                cover.innerHTML = '<svg class="modern-icon" style="width:30px;height:30px"><use href="#i-file"/></svg>';
            }
            cover.onclick = () => window.openScannerWork(work.id);
            const body = document.createElement("div");
            body.style.minWidth = "0";
            const tags = (work.tags || []).slice(0, 3).map((tag) => `<span style="background:#eef2ff;color:#3730a3;border-radius:999px;padding:2px 7px;font-size:.68rem">${_safeText(tag)}</span>`).join("");
            body.innerHTML = `<div style="display:flex;align-items:start;justify-content:space-between;gap:8px"><div style="min-width:0"><strong style="display:block;white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${_safeText(work.name)}</strong><small style="display:block;color:#64748b;white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${_safeText(work.subject || "No subject")}</small></div><button type="button" data-star-work="${_safeText(work.id)}" class="btn btn-sm" style="border:0;background:transparent;color:${work.starred ? "#d97706" : "#94a3b8"};font-size:1.15rem;padding:0 4px" aria-label="${work.starred ? "Unstar" : "Star"} document">${work.starred ? "★" : "☆"}</button></div><div style="font-size:.75rem;color:#475569;margin-top:6px">${work.pages?.length || 0} page(s) • ${_safeText(_formatScannerDate(work.updatedAt))}</div><div style="display:flex;gap:4px;flex-wrap:wrap;margin-top:5px">${tags}</div>`;
            const actions = document.createElement("div");
            actions.style.cssText = "display:flex;gap:6px;flex-wrap:wrap;margin-top:8px";
            const actionDefs = [
                ["Open", "btn-primary", () => window.openScannerWork(work.id)],
                ["Details", "btn-secondary", () => window.editScannerWorkDetails(work.id)],
                ["PDF", "btn-secondary", () => window.scannerLibrarySavePdf(work.id)],
                ["Share", "btn-secondary", () => window.scannerLibrarySharePdf(work.id)],
                ["Delete", "btn-danger", () => window.deleteScannerWork(work.id)],
            ];
            actionDefs.forEach(([label, className, handler]) => {
                const button = document.createElement("button");
                button.type = "button";
                button.className = `btn ${className} btn-sm`;
                button.textContent = label;
                button.onclick = handler;
                actions.appendChild(button);
            });
            body.appendChild(actions);
            body.querySelector("[data-star-work]").onclick = () => window.toggleScannerWorkStar(work.id);
            row.append(cover, body);
            list.appendChild(row);
        });
    };

    window.closeScannerLibrary = function () {
        const modal = document.getElementById("scannerLibraryModal");
        if (modal) modal.hidden = true;
    };

    async function _activateScannerWorkById(id) {
        _flushScannerWork();
        const work = scannerLibraryWorks.find((item) => item.id === id)
            || (await _getScannerWorks()).find((item) => item.id === id);
        if (!work) throw new Error("Document not found");
        activeScannerWork = _normalizeScannerWork(work);
        scannerPages = activeScannerWork.pages;
        activePageIdx = scannerPages.length ? scannerPages.length - 1 : -1;
        lastGeneratedPdf = null;
        lastNativeScanSignature = "";
        return activeScannerWork;
    }

    window.toggleScannerWorkStar = async function (id) {
        const work = scannerLibraryWorks.find((item) => item.id === id);
        if (!work) return;
        work.starred = !work.starred;
        work.updatedAt = Date.now();
        await _putScannerWork(work);
        window.renderScannerLibrary();
    };

    window.editScannerWorkDetails = async function (id) {
        const work = scannerLibraryWorks.find((item) => item.id === id);
        if (!work) return;
        const name = prompt("Document name", work.name || "");
        if (name === null) return;
        const subject = prompt("Subject / project", work.subject || "");
        if (subject === null) return;
        const tags = prompt("Tags (comma separated)", (work.tags || []).join(", "));
        if (tags === null) return;
        const notes = prompt("Document notes", work.notes || "");
        if (notes === null) return;
        const oldName = work.name;
        work.name = name.trim() || work.name || "Untitled Document";
        work.subject = subject.trim();
        work.tags = tags.split(",").map((tag) => tag.trim()).filter(Boolean);
        work.notes = notes.trim();
        work.updatedAt = Date.now();
        if (oldName !== work.name && window.MBookNative && typeof window.MBookNative.deleteScanWorkFolder === "function") {
            try { window.MBookNative.deleteScanWorkFolder(oldName || "Untitled Document"); } catch (_) { }
            lastNativeScanSignature = "";
        }
        await _putScannerWork(work);
        if (activeScannerWork?.id === work.id) activeScannerWork = work;
        window.renderScannerLibrary();
    };

    window.deleteScannerWork = async function (id) {
        const work = scannerLibraryWorks.find((item) => item.id === id);
        if (!work || !confirm(`Delete ${work.name || "this document"} and all of its pages?`)) return;
        await _deleteScannerWork(id);
        if (activeScannerWork?.id === id) {
            activeScannerWork = null;
            scannerPages = [];
            activePageIdx = -1;
        }
        if (window.MBookNative && typeof window.MBookNative.deleteScanWorkFolder === "function") {
            try { window.MBookNative.deleteScanWorkFolder(work.name || "Untitled Document"); } catch (_) { }
            lastNativeScanSignature = "";
        }
        scannerLibraryWorks = scannerLibraryWorks.filter((item) => item.id !== id);
        window.renderScannerLibrary();
    };

    window.scannerLibrarySavePdf = async function (id) {
        try {
            await _activateScannerWorkById(id);
            if (!scannerPages.length) return alert("Add at least one page before exporting PDF.");
            await window.scannerSavePdf();
        } catch (error) { alert(error.message || "PDF export failed"); }
    };

    window.scannerLibrarySharePdf = async function (id) {
        try {
            await _activateScannerWorkById(id);
            if (!scannerPages.length) return alert("Add at least one page before sharing PDF.");
            await window.scannerSharePdf();
        } catch (error) { alert(error.message || "PDF share failed"); }
    };

    window.createScannerWork = async function () {
        const input = document.getElementById("scannerWorkNameInput");
        const name = input?.value?.trim() || `Scan ${new Date().toLocaleDateString()}`;
        activeScannerWork = _normalizeScannerWork({
            id: _uid(), name, subject: "", notes: "", tags: [], starred: false,
            createdAt: Date.now(), updatedAt: Date.now(), pages: []
        });
        scannerPages = [];
        activePageIdx = -1;
        lastGeneratedPdf = null;
        lastNativeScanSignature = "";
        await _putScannerWork(activeScannerWork);
        if (input) input.value = "";
        window.closeScannerLibrary();
        window.openDocumentScanner();
    };

    window.openScannerWork = async function (id) {
        try { await _activateScannerWorkById(id); }
        catch (error) { return alert(error.message || "Document could not be opened"); }
        window.closeScannerLibrary();
        window.openDocumentScanner();
    };

    window.openDocumentScanner = async function () {
        window.closeAttachMenu();
        const modal = document.getElementById("scannerModal");
        if (!modal) return;
        modal.hidden = false;
        await _ensureScannerWork().catch((e) => _showToast(e.message));
        _renderScannerUI();
    };

    window.closeDocumentScanner = function () {
        retakePageIdx = -1;
        _flushScannerWork();
        const modal = document.getElementById("scannerModal");
        if (modal) modal.hidden = true;
    };

    function _nativeSmartScannerAvailable() {
        return Boolean(window.MBookNative
            && typeof window.MBookNative.startDocumentScanner === "function"
            && typeof window.MBookNative.getNativeScanFileBase64 === "function"
            && typeof window.MBookNative.discardNativeScan === "function");
    }

    window.triggerScannerCamera = async function () {
        retakePageIdx = -1;
        if (_nativeSmartScannerAvailable()) {
            try {
                await _ensureScannerWork();
                _showToast("Opening Smart Scan… detect edges, crop and confirm your pages.");
                const launched = window.MBookNative.startDocumentScanner();
                if (launched !== false) return;
                _showToast("Smart Scan unavailable. Opening camera fallback…");
            } catch (error) {
                _showToast(`Smart Scan could not start: ${error.message || error}. Opening camera fallback…`);
            }
        }
        _openScannerCameraFallback();
    };

    function _openScannerCameraFallback() {
        const inp = document.getElementById("scannerCameraInput");
        if (inp) {
            inp.value = "";
            inp.click();
        }
    }

    function _decodeNativeScanPage(page, base64Data, position) {
        return new Promise((resolve, reject) => {
            const mimeType = String(page?.mimeType || "image/jpeg");
            const dataUrl = `data:${mimeType};base64,${base64Data}`;
            const image = new Image();
            image.onload = () => resolve({
                id: _uid(),
                name: _pageLabel(Number.isInteger(position) ? position : scannerPages.length),
                rawDataUrl: dataUrl,
                width: image.naturalWidth || image.width,
                height: image.naturalHeight || image.height,
                rotation: 0,
                filter: "color",
                brightness: 105,
                contrast: 120,
                captureSource: "android-smart-scan",
            });
            image.onerror = () => reject(new Error(`Smart Scan page ${page?.index || "?"} is unreadable`));
            image.src = dataUrl;
        });
    }

    async function _handleNativeScanPayload(rawPayload) {
        let payload = rawPayload;
        if (typeof payload === "string") {
            try { payload = JSON.parse(payload); }
            catch (_) { return _showToast("Smart Scan returned an invalid result."); }
        }
        if (!payload || typeof payload !== "object") return;
        const status = String(payload.status || "").toLowerCase();
        if (status === "cancelled") {
            _showToast("Smart Scan cancelled. No pages were changed.");
            return;
        }
        if (status === "error") {
            _showToast(`Smart Scan failed: ${payload.message || "Unknown scanner error"}. Opening camera fallback…`);
            setTimeout(_openScannerCameraFallback, 350);
            return;
        }
        if (status !== "completed") return;
        const scanId = String(payload.scanId || "");
        if (!scanId || handledNativeScanIds.has(scanId)) return;
        handledNativeScanIds.add(scanId);
        const pages = Array.isArray(payload.pages) ? payload.pages.slice() : [];
        pages.sort((a, b) => Number(a?.index || 0) - Number(b?.index || 0));
        try {
            if (!pages.length) throw new Error("Smart Scan returned no pages");
            await _ensureScannerWork();
            _showToast(`Importing ${pages.length} Smart Scan page(s)…`);
            const imported = [];
            for (let index = 0; index < pages.length; index++) {
                const page = pages[index];
                const token = String(page?.token || "");
                if (!token) throw new Error(`Smart Scan page ${index + 1} has no file token`);
                _showToast(`Importing Smart Scan page ${index + 1} of ${pages.length}…`);
                const base64Data = String(window.MBookNative.getNativeScanFileBase64(token) || "");
                if (!base64Data) throw new Error(`Could not read Smart Scan page ${index + 1}`);
                imported.push(await _decodeNativeScanPage(page, base64Data, scannerPages.length + imported.length));
            }
            scannerPages.push(...imported);
            activePageIdx = scannerPages.length - 1;
            lastGeneratedPdf = null;
            _renderScannerUI();
            _flushScannerWork();
            _showToast(`Smart Scan complete: ${imported.length} page(s) added to ${activeScannerWork?.name || "document"}.`);
        } catch (error) {
            _showToast(`Smart Scan import failed: ${error.message || error}. No partial pages were added.`);
        } finally {
            try { window.MBookNative.discardNativeScan(scanId); } catch (_) { }
        }
    }

    window.onMBookNativeScanResult = _handleNativeScanPayload;
    window.addEventListener("mbook-native-scan", (event) => _handleNativeScanPayload(event.detail));

    window.retakeScannerPage = function () {
        if (activePageIdx < 0 || activePageIdx >= scannerPages.length) return;
        retakePageIdx = activePageIdx;
        const inp = document.getElementById("scannerCameraInput");
        if (inp) {
            inp.value = "";
            inp.click();
        }
    };

    window.triggerScannerGallery = function () {
        retakePageIdx = -1;
        const inp = document.getElementById("scannerGalleryInput");
        if (inp) {
            inp.value = "";
            inp.click();
        }
    };

    window.handleScannerFilesAdded = function (fileList) {
        if (!fileList || !fileList.length) return;
        const files = Array.from(fileList).filter((f) => f && f.type && f.type.startsWith("image/"));
        if (!files.length) {
            _showToast("Please select image files.");
            return;
        }
        let loaded = 0;
        let failed = 0;
        const baseIndex = scannerPages.length;
        const loadedPages = new Array(files.length);
        const requestedRetakeIndex = files.length === 1 ? retakePageIdx : -1;
        const finishOne = () => {
            if (loaded + failed === files.length) {
                const orderedPages = loadedPages.filter(Boolean);
                if (requestedRetakeIndex >= 0 && requestedRetakeIndex < scannerPages.length && orderedPages.length === 1) {
                    const prev = scannerPages[requestedRetakeIndex];
                    orderedPages[0].name = prev?.name || _pageLabel(requestedRetakeIndex);
                    orderedPages[0].customName = Boolean(prev?.customName);
                    scannerPages[requestedRetakeIndex] = orderedPages[0];
                    activePageIdx = requestedRetakeIndex;
                } else if (orderedPages.length) {
                    scannerPages.push(...orderedPages);
                    activePageIdx = scannerPages.length - 1;
                }
                retakePageIdx = -1;
                lastGeneratedPdf = null;
                if (failed > 0) {
                    _showToast(`Added ${loaded} page(s); skipped ${failed} unreadable file(s). Total: ${scannerPages.length}`);
                } else {
                    _showToast(`Added ${loaded} page(s). Total: ${scannerPages.length}`);
                }
                _renderScannerUI();
            }
        };
        _showToast(`Adding ${files.length} page(s)...`);
        files.forEach((file, fileIndex) => {
            const reader = new FileReader();
            reader.onerror = () => {
                failed++;
                finishOne();
            };
            reader.onload = () => {
                const img = new Image();
                img.onerror = () => {
                    failed++;
                    finishOne();
                };
                img.onload = () => {
                    loadedPages[fileIndex] = {
                        id: _uid(),
                        name: _pageLabel(baseIndex + fileIndex),
                        rawDataUrl: reader.result,
                        width: img.naturalWidth || img.width,
                        height: img.naturalHeight || img.height,
                        rotation: 0,
                        filter: "color",
                        brightness: 105,
                        contrast: 120,
                    };
                    loaded++;
                    finishOne();
                };
                img.src = reader.result;
            };
            reader.readAsDataURL(file);
        });
    };

    function _renderFilteredToCanvas(page, canvas, maxSide = 1600) {
        return new Promise((resolve) => {
            const img = new Image();
            img.onload = () => {
                const rot = ((page.rotation || 0) % 360 + 360) % 360;
                const swapped = rot === 90 || rot === 270;
                let srcW = img.naturalWidth || img.width;
                let srcH = img.naturalHeight || img.height;
                const scale = Math.min(1, maxSide / Math.max(srcW, srcH));
                const drawW = Math.max(1, Math.round(srcW * scale));
                const drawH = Math.max(1, Math.round(srcH * scale));
                canvas.width = swapped ? drawH : drawW;
                canvas.height = swapped ? drawW : drawH;

                const ctx = canvas.getContext("2d");
                ctx.save();
                ctx.fillStyle = "#ffffff";
                ctx.fillRect(0, 0, canvas.width, canvas.height);
                ctx.translate(canvas.width / 2, canvas.height / 2);
                ctx.rotate((rot * Math.PI) / 180);

                const b = page.brightness ?? 100;
                const c = page.contrast ?? 100;
                if (page.filter === "original") {
                    ctx.filter = "none";
                } else if (page.filter === "color") {
                    ctx.filter = `brightness(${b}%) contrast(${c}%) saturate(125%)`;
                } else if (page.filter === "grayscale") {
                    ctx.filter = `grayscale(100%) brightness(${b}%) contrast(${c}%)`;
                } else if (page.filter === "bw") {
                    ctx.filter = `grayscale(100%) brightness(${b}%) contrast(${Math.max(c, 160)}%)`;
                }
                ctx.drawImage(img, -drawW / 2, -drawH / 2, drawW, drawH);
                ctx.restore();

                // Crisp threshold pass for B&W document clarity (shadow removal)
                if (page.filter === "bw") {
                    try {
                        const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);
                        const d = imgData.data;
                        for (let i = 0; i < d.length; i += 4) {
                            const lum = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
                            const v = lum > 145 ? 255 : (lum < 75 ? 0 : Math.round(((lum - 75) / 70) * 255));
                            d[i] = d[i + 1] = d[i + 2] = v;
                        }
                        ctx.putImageData(imgData, 0, 0);
                    } catch (_) { }
                }
                resolve();
            };
            img.src = page.rawDataUrl;
        });
    }

    function _renderScannerUI() {
        _renumberPages();
        const countEl = document.getElementById("scannerPageCount");
        if (countEl) {
            countEl.textContent = `${scannerPages.length} ${scannerPages.length === 1 ? "Page" : "Pages"}`;
        }
        const workNameEl = document.getElementById("scannerWorkName");
        if (workNameEl) workNameEl.textContent = activeScannerWork?.name ? `— ${activeScannerWork.name}` : "";
        const emptyEl = document.getElementById("scannerEmptyState");
        const canvas = document.getElementById("scannerPreviewCanvas");
        const controls = document.getElementById("scannerPageControls");
        const strip = document.getElementById("scannerThumbStrip");
        const actions = document.getElementById("scannerFinishActions");

        const hasPages = scannerPages.length > 0;
        if (emptyEl) emptyEl.hidden = hasPages;
        if (canvas) canvas.hidden = !hasPages;
        if (controls) controls.hidden = !hasPages;
        if (actions) actions.hidden = !hasPages;

        if (!hasPages) {
            if (strip) strip.innerHTML = "";
            _scheduleWorkSave();
            return;
        }

        if (activePageIdx < 0 || activePageIdx >= scannerPages.length) {
            activePageIdx = scannerPages.length - 1;
        }
        const page = scannerPages[activePageIdx];
        if (canvas) _renderFilteredToCanvas(page, canvas, 1100);

        const bright = document.getElementById("scannerBrightness");
        const contr = document.getElementById("scannerContrast");
        if (bright) bright.value = page.brightness ?? 100;
        if (contr) contr.value = page.contrast ?? 100;

        document.querySelectorAll("[data-scan-filter]").forEach((btn) => {
            const active = btn.getAttribute("data-scan-filter") === page.filter;
            btn.style.background = active ? "#1e3a8a" : "#e2e8f0";
            btn.style.color = active ? "#ffffff" : "#0f172a";
        });

        if (strip) {
            strip.innerHTML = "";
            scannerPages.forEach((p, idx) => {
                const wrap = document.createElement("button");
                wrap.type = "button";
                wrap.style.cssText = `border:2px solid ${idx === activePageIdx ? "#1e3a8a" : "#cbd5e1"};border-radius:8px;padding:2px;background:#fff;flex-shrink:0;position:relative;cursor:pointer;`;
                wrap.onclick = () => {
                    activePageIdx = idx;
                    _renderScannerUI();
                };
                const img = document.createElement("img");
                img.src = p.rawDataUrl;
                img.style.cssText = `width:52px;height:66px;object-fit:cover;border-radius:5px;transform:rotate(${p.rotation || 0}deg);display:block;`;
                const badge = document.createElement("span");
                badge.textContent = String(idx + 1);
                badge.style.cssText = "position:absolute;bottom:3px;right:3px;background:rgba(15,23,42,0.8);color:#fff;font-size:0.65rem;padding:1px 4px;border-radius:4px;";
                wrap.appendChild(img);
                wrap.appendChild(badge);
                strip.appendChild(wrap);
            });
        }
        _scheduleWorkSave();
    }

    window.setScannerFilter = function (filter) {
        const page = scannerPages[activePageIdx];
        if (!page) return;
        page.filter = filter;
        if (filter === "original") {
            page.brightness = 100;
            page.contrast = 100;
        } else if (filter === "bw") {
            page.brightness = 110;
            page.contrast = 165;
        } else if (filter === "color") {
            page.brightness = 105;
            page.contrast = 120;
        } else if (filter === "grayscale") {
            page.brightness = 105;
            page.contrast = 125;
        }
        lastGeneratedPdf = null;
        _renderScannerUI();
    };

    window.updateScannerAdjust = function () {
        const page = scannerPages[activePageIdx];
        if (!page) return;
        page.brightness = Number(document.getElementById("scannerBrightness")?.value || 100);
        page.contrast = Number(document.getElementById("scannerContrast")?.value || 100);
        lastGeneratedPdf = null;
        const canvas = document.getElementById("scannerPreviewCanvas");
        if (canvas) _renderFilteredToCanvas(page, canvas, 1100);
    };

    window.rotateScannerPage = function () {
        const page = scannerPages[activePageIdx];
        if (!page) return;
        page.rotation = ((page.rotation || 0) + 90) % 360;
        lastGeneratedPdf = null;
        _renderScannerUI();
    };

    window.moveScannerPage = function (delta) {
        const target = activePageIdx + delta;
        if (target < 0 || target >= scannerPages.length) return;
        const tmp = scannerPages[activePageIdx];
        scannerPages[activePageIdx] = scannerPages[target];
        scannerPages[target] = tmp;
        activePageIdx = target;
        lastGeneratedPdf = null;
        _renderScannerUI();
    };

    window.deleteScannerPage = function () {
        if (activePageIdx < 0 || activePageIdx >= scannerPages.length) return;
        scannerPages.splice(activePageIdx, 1);
        activePageIdx = Math.min(activePageIdx, scannerPages.length - 1);
        lastGeneratedPdf = null;
        _renderScannerUI();
    };

    window.renameScannerPage = function () {
        const page = scannerPages[activePageIdx];
        if (!page) return;
        const name = prompt("Page name", page.name || _pageLabel(activePageIdx));
        if (name && name.trim()) { page.name = name.trim(); page.customName = true; _scheduleWorkSave(); _renderScannerUI(); }
    };

    window.clearScannerPages = function () {
        scannerPages = [];
        activePageIdx = -1;
        lastGeneratedPdf = null;
        _showToast("Cleared all scanned pages.");
        _renderScannerUI();
    };

    function _dataUrlToBytes(dataUrl) {
        const b64 = dataUrl.split(",")[1] || "";
        const bin = atob(b64);
        const out = new Uint8Array(bin.length);
        for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
        return out;
    }

    function _concatUint8(arrays) {
        const total = arrays.reduce((s, a) => s + a.length, 0);
        const out = new Uint8Array(total);
        let offset = 0;
        for (const a of arrays) {
            out.set(a, offset);
            offset += a.length;
        }
        return out;
    }

    function _strBytes(s) {
        const out = new Uint8Array(s.length);
        for (let i = 0; i < s.length; i++) out[i] = s.charCodeAt(i) & 0xff;
        return out;
    }

    async function _buildMultiPagePdf(pages = scannerPages, filenameSuffix = "") {
        if (!pages.length) return null;
        const isCompleteWork = pages === scannerPages && !filenameSuffix;
        if (isCompleteWork && lastGeneratedPdf) return lastGeneratedPdf;
        _showToast(`Building ${pages.length}-page PDF offline...`);

        const jpegs = [];
        for (const p of pages) {
            const c = document.createElement("canvas");
            await _renderFilteredToCanvas(p, c, 1400);
            const dataUrl = c.toDataURL("image/jpeg", 0.82);
            jpegs.push({ bytes: _dataUrlToBytes(dataUrl), w: c.width, h: c.height });
        }

        // Minimal, standards-compliant PDF 1.4 writer (offline, zero dependencies)
        const parts = [_strBytes("%PDF-1.4\n")];
        const offsets = [0];
        let cursor = parts[0].length;
        const addObj = (id, bodyBytes) => {
            offsets[id] = cursor;
            const head = _strBytes(`${id} 0 obj\n`);
            const tail = _strBytes("\nendobj\n");
            parts.push(head, bodyBytes, tail);
            cursor += head.length + bodyBytes.length + tail.length;
        };

        const n = jpegs.length;
        const kids = [];
        for (let i = 0; i < n; i++) kids.push(`${3 + i * 3} 0 R`);

        addObj(1, _strBytes("<< /Type /Catalog /Pages 2 0 R >>"));
        addObj(2, _strBytes(`<< /Type /Pages /Kids [${kids.join(" ")}] /Count ${n} >>`));

        jpegs.forEach((j, i) => {
            const pageId = 3 + i * 3;
            const contentId = pageId + 1;
            const imgId = pageId + 2;
            const pw = 595.28; // A4 width in pt
            const ph = 841.89; // A4 height in pt
            const scale = Math.min(pw / j.w, ph / j.h);
            const dw = (j.w * scale).toFixed(2);
            const dh = (j.h * scale).toFixed(2);
            const dx = ((pw - j.w * scale) / 2).toFixed(2);
            const dy = ((ph - j.h * scale) / 2).toFixed(2);

            addObj(
                pageId,
                _strBytes(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${pw} ${ph}] /Resources << /XObject << /Im0 ${imgId} 0 R >> >> /Contents ${contentId} 0 R >>`)
            );
            const stream = `q\n${dw} 0 0 ${dh} ${dx} ${dy} cm\n/Im0 Do\nQ\n`;
            addObj(contentId, _strBytes(`<< /Length ${stream.length} >>\nstream\n${stream}endstream`));
            const imgHead = _strBytes(`<< /Type /XObject /Subtype /Image /Width ${j.w} /Height ${j.h} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${j.bytes.length} >>\nstream\n`);
            const imgTail = _strBytes("\nendstream");
            addObj(imgId, _concatUint8([imgHead, j.bytes, imgTail]));
        });

        const xrefStart = cursor;
        let xref = `xref\n0 ${offsets.length}\n0000000000 65535 f \n`;
        for (let i = 1; i < offsets.length; i++) {
            xref += `${String(offsets[i]).padStart(10, "0")} 00000 n \n`;
        }
        const trailer = `trailer\n<< /Size ${offsets.length} /Root 1 0 R >>\nstartxref\n${xrefStart}\n%%EOF`;
        parts.push(_strBytes(xref + trailer));

        const blob = new Blob([_concatUint8(parts)], { type: "application/pdf" });
        const stamp = new Date().toISOString().replace(/[-:T]/g, "").slice(0, 15);
        const workName = String(activeScannerWork?.name || "MBook_Scan")
            .replace(/[^A-Za-z0-9._-]+/g, "_")
            .replace(/^_+|_+$/g, "") || "MBook_Scan";
        const filename = `${workName}${filenameSuffix}_${stamp}.pdf`;
        const result = { blob, filename, file: new File([blob], filename, { type: "application/pdf" }) };
        if (isCompleteWork) lastGeneratedPdf = result;
        _showToast(`PDF ready: ${filename} (${Math.round(blob.size / 1024)} KB)`);
        return result;
    }

    function _attachPdfToMBook(res) {
        const input = document.getElementById("simpleFileInput");
        try {
            if (typeof window.adoptSimpleSelectedFiles === "function") {
                window.adoptSimpleSelectedFiles([res.file]);
            }
            if (input && typeof DataTransfer !== "undefined") {
                const dt = new DataTransfer();
                dt.items.add(res.file);
                input.files = dt.files;
                // Some WebViews ignore assignment without throwing. Only dispatch
                // change if the native input actually contains this exact file;
                // otherwise its stale selection could overwrite the authoritative one.
                const assigned = Array.from(input.files || []);
                const accepted = assigned.length === 1 && assigned[0] === res.file;
                if (accepted) input.dispatchEvent(new Event("change", { bubbles: true }));
            }
        } catch (error) {
            // The authoritative selection was already adopted; native bridging is
            // best-effort and must not prevent closing the scanner.
        } finally {
            window.closeDocumentScanner();
            if (typeof toggleSimpleMode === "function") toggleSimpleMode(true);
        }
    }

    window.scannerUseSelectedPageInMBook = async function () {
        const page = scannerPages[activePageIdx];
        if (!page) return;
        const res = await _buildMultiPagePdf([page], `_Page_${String(activePageIdx + 1).padStart(2, "0")}`);
        if (res) _attachPdfToMBook(res);
    };

    window.scannerUseInMBook = async function () {
        const res = await _buildMultiPagePdf();
        if (!res) return;
        _attachPdfToMBook(res);
    };

    function _blobToBase64(blob) {
        return new Promise((resolve, reject) => {
            const r = new FileReader();
            r.onload = () => {
                const res = String(r.result || "");
                resolve(res.includes(",") ? res.split(",")[1] : res);
            };
            r.onerror = () => reject(new Error("Failed to encode PDF"));
            r.readAsDataURL(blob);
        });
    }

    window.scannerExportPdf = async function () {
        const res = await _buildMultiPagePdf();
        if (!res) return;
        _showToast(`PDF exported: ${res.filename} (${Math.round(res.blob.size / 1024)} KB). Tap Save to store it.`);
    };

    window.scannerSavePdf = async function () {
        const res = await _buildMultiPagePdf();
        if (!res) return;
        if (window.MBookNative && typeof window.MBookNative.savePdfBase64 === "function") {
            const b64 = await _blobToBase64(res.blob);
            const ok = window.MBookNative.savePdfBase64(res.filename, b64);
            _showToast(ok ? `Saved: ${res.filename}` : "PDF save failed.");
            return;
        }
        const url = URL.createObjectURL(res.blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = res.filename;
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 5000);
    };

    window.scannerSharePdf = async function () {
        const res = await _buildMultiPagePdf();
        if (!res) return;
        if (window.MBookNative && typeof window.MBookNative.sharePdfBase64 === "function") {
            const b64 = await _blobToBase64(res.blob);
            const ok = window.MBookNative.sharePdfBase64(res.filename, b64);
            if (!ok) _showToast("Share failed. Tap Save PDF instead.");
            return;
        }
        if (navigator.canShare && navigator.canShare({ files: [res.file] })) {
            try {
                await navigator.share({ files: [res.file], title: res.filename, text: "M-Book Scanned Document" });
                return;
            } catch (err) {
                if (err && err.name === "AbortError") {
                    _showToast("Share cancelled.");
                    return;
                }
            }
        }
        _showToast("Direct share unavailable on this browser. Tap Save PDF instead.");
    };

    function _bindScannerLongPress() {
        document.querySelectorAll("[data-scanner-longpress]").forEach((button) => {
            if (button.dataset.longPressBound === "1") return;
            button.dataset.longPressBound = "1";
            let timer = null;
            let handled = false;
            const cancel = () => {
                if (timer) clearTimeout(timer);
                timer = null;
            };
            button.addEventListener("pointerdown", () => {
                handled = false;
                cancel();
                timer = setTimeout(() => {
                    handled = true;
                    window.openScannerLibrary();
                }, 650);
            });
            button.addEventListener("pointerup", cancel);
            button.addEventListener("pointercancel", cancel);
            button.addEventListener("pointerleave", cancel);
            button.addEventListener("contextmenu", (event) => {
                event.preventDefault();
                handled = true;
                cancel();
                window.openScannerLibrary();
            });
            button.addEventListener("click", (event) => {
                if (!handled) return;
                event.preventDefault();
                event.stopImmediatePropagation();
                handled = false;
            }, true);
        });
    }

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", _bindScannerLongPress, { once: true });
    } else {
        _bindScannerLongPress();
    }
})();
