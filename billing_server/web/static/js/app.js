// app.js — Billing Desk Controller (Personal Display Zoom/Themes, Smart Excel Diff Sync, Granular RBAC)

let currentUser = null;
let currentBrand = { brand_title: "Billing Desk", brand_subtitle: "Client Accounts & Statements | 客户账务台" };
let cachedClients = [];
let cachedCustomCols = [];

// Apply cached personal display preferences immediately before paint to avoid flicker
(function applySavedLocalPrefsImmediately() {
    try {
        const raw = localStorage.getItem("bdesk_user_prefs");
        if (raw) {
            const p = JSON.parse(raw);
            applyVisualPreferences(p);
        }
    } catch (e) {}
})();

function applyVisualPreferences(prefs) {
    if (!prefs) return;
    const scaleMap = { "92": "14.7px", "100": "16px", "112": "17.9px", "125": "20px" };
    const scale = String(prefs.font_scale || "100");
    document.documentElement.style.fontSize = scaleMap[scale] || "16px";

    if (document.body) {
        document.body.classList.toggle("density-compact", prefs.density === "compact");
        document.body.classList.remove("theme-warm", "theme-contrast");
        if (prefs.theme === "warm") document.body.classList.add("theme-warm");
        if (prefs.theme === "contrast") document.body.classList.add("theme-contrast");
    }
    try {
        localStorage.setItem("bdesk_user_prefs", JSON.stringify(prefs));
    } catch (e) {}
}

async function apiRequest(url, method = "GET", data = null) {
    const opts = { method, headers: {} };
    if (data && !(data instanceof FormData)) {
        opts.headers["Content-Type"] = "application/json";
        opts.body = JSON.stringify(data);
    } else if (data instanceof FormData) {
        opts.body = data;
    }
    try {
        const res = await fetch(url, opts);
        if (res.status === 401) {
            window.location.href = "/login";
            return null;
        }
        const text = await res.text();
        try {
            return JSON.parse(text);
        } catch (e) {
            return { success: false, error: "Invalid server response" };
        }
    } catch (err) {
        return { success: false, error: err.message };
    }
}

function userHasPerm(permKey, serviceCode = null) {
    if (!currentUser) return false;
    if (currentUser.is_admin) return true;
    const p = currentUser.permissions || {};
    if (!p[permKey]) return false;
    if (serviceCode) {
        const allowed = currentUser.allowed_services_list || [];
        if (allowed.includes("ALL")) return true;
        return allowed.includes(String(serviceCode).toUpperCase());
    }
    return true;
}

function escapeHtml(str) {
    if (str === null || str === undefined) return "";
    return String(str)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#39;");
}

// -------------------------------------------------------------
// GLOBAL AUTH, BRANDING, PERSONAL PREFS & NAV PERMISSIONS
// -------------------------------------------------------------
function formatLocalDateYMD(d = new Date()) {
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, "0");
    const day = String(d.getDate()).padStart(2, "0");
    return `${y}-${m}-${day}`;
}

function getAuthoritativeDate() {
    return window.serverDate || formatLocalDateYMD();
}

async function initAuthAndNav() {
    if (window.location.search.includes("error=access_denied")) {
        const container = document.querySelector(".container");
        if (container) {
            const b = document.createElement("div");
            b.style.cssText = "background:#FEE2E2;border:1px solid #EF4444;color:#991B1B;padding:0.8rem 1.15rem;border-radius:6px;margin-bottom:1.15rem;font-size:0.88rem;font-weight:500;";
            b.innerHTML = "⛔ <strong>Permission Needed:</strong> Your account does not currently have access to that action. Ask your Administrator to enable it in Settings.";
            container.insertBefore(b, container.firstChild);
        }
    }

    const res = await apiRequest("/api/current-user");
    if (!res || !res.success || !res.user) return;
    currentUser = res.user;
    window.serverDate = res.server_date || formatLocalDateYMD();
    if (res.brand) {
        currentBrand = res.brand;
        applyBrandHeader();
    }
    if (currentUser.preferences) {
        applyVisualPreferences(currentUser.preferences);
    }
    applyDomPermissions();
    ensureSmartExcelDiffModalInDOM();
    document.dispatchEvent(new CustomEvent("userReady", { detail: currentUser }));
}

function applyBrandHeader() {
    const brandEl = document.querySelector(".navbar .brand");
    if (brandEl && currentBrand) {
        brandEl.innerHTML = `📒 ${escapeHtml(currentBrand.brand_title)} <span class="sub">| ${escapeHtml(currentBrand.brand_subtitle || "")}</span>`;
    }
}

function applyDomPermissions() {
    if (!currentUser) return;
    const userDisp = document.getElementById("user-display");
    const roleBadge = document.getElementById("role-badge");
    if (userDisp) {
        const sid = currentUser.staff_id ? ` (${currentUser.staff_id})` : "";
        userDisp.innerText = `${currentUser.display_name || currentUser.username}${sid}`;
    }
    if (roleBadge) {
        if (currentUser.is_admin) {
            roleBadge.innerText = "👑 ADMIN";
            roleBadge.className = "role-badge role-admin";
        } else {
            const scope = (currentUser.allowed_services_list || []).join(",") || "VIEWER";
            roleBadge.innerText = `👤 ${scope === "ALL" ? "ALL DEPTS" : scope}`;
            roleBadge.className = "role-badge role-staff";
        }
    }

    if (currentUser.is_admin) {
        document.body.classList.add("is-admin");
        document.body.classList.remove("is-staff");
        document.querySelectorAll(".staff-only").forEach(el => el.style.setProperty("display", "none", "important"));
        document.querySelectorAll(".admin-only").forEach(el => el.style.removeProperty("display"));
    } else {
        document.body.classList.remove("is-admin");
        document.body.classList.add("is-staff");
        document.querySelectorAll(".admin-only").forEach(el => el.style.setProperty("display", "none", "important"));
        document.querySelectorAll(".staff-only").forEach(el => el.style.removeProperty("display"));
    }

    document.querySelectorAll("[data-perm]").forEach(el => {
        const reqPerm = el.getAttribute("data-perm");
        if (!userHasPerm(reqPerm)) {
            el.style.setProperty("display", "none", "important");
        } else {
            el.style.removeProperty("display");
        }
    });

    document.querySelectorAll("[data-perm-any]").forEach(el => {
        const keys = (el.getAttribute("data-perm-any") || "").split(",").map(s => s.trim()).filter(Boolean);
        const ok = keys.some(k => userHasPerm(k));
        if (!ok) {
            el.style.setProperty("display", "none", "important");
        } else {
            el.style.removeProperty("display");
        }
    });
}

if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", initAuthAndNav);
} else {
    initAuthAndNav();
}

// -------------------------------------------------------------
// SMART 2-STEP EXCEL UPLOAD & DIFF PREVIEW MODAL (CLIENTS & BILLING)
// -------------------------------------------------------------
let activeDiffPreview = null;
let onDiffAppliedCallback = null;

function ensureSmartExcelDiffModalInDOM() {
    if (document.getElementById("smart-excel-modal")) return;
    const html = `
    <div id="smart-excel-modal" class="modal-overlay" style="display:none;">
        <div class="modal-content" style="max-width: 920px; border-top: 5px solid var(--primary);">
            <div style="display:flex;justify-content:space-between;align-items:center;border-bottom:1px solid var(--border);padding-bottom:0.65rem;margin-bottom:1rem;">
                <div>
                    <h3 id="sem-title" style="color:var(--primary);margin:0;">📤 Upload & Preview Excel Changes</h3>
                    <small id="sem-subtitle" class="text-muted">Upload a filled template OR an edited live Excel export — review every Added, Edited, and Removed row before saving!</small>
                </div>
                <button type="button" onclick="closeSmartExcelModal()" style="background:none;border:none;font-size:1.5rem;cursor:pointer;color:var(--text-muted);">&times;</button>
            </div>

            <form id="sem-upload-form" onsubmit="event.preventDefault(); runSmartExcelPreview();" style="background:#F8FAFC;padding:1rem;border-radius:6px;border:1px solid var(--border);margin-bottom:1rem;">
                <input type="hidden" id="sem-mode" value="CLIENTS">
                <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:0.85rem;align-items:end;">
                    <div class="form-group" id="sem-dept-wrap" style="margin-bottom:0;display:none;">
                        <label>Default Department Folder:</label>
                        <select id="sem-dept-select" name="service_code"></select>
                    </div>
                    <div class="form-group" style="margin-bottom:0;">
                        <label>Choose Excel Workbook (.xlsx):</label>
                        <input type="file" id="sem-file-input" name="file" accept=".xlsx" required>
                    </div>
                    <div>
                        <button type="submit" class="btn btn-primary" id="sem-btn-scan" style="width:100%;justify-content:center;padding:0.58rem;">
                            🔍 Step 1: Scan & Show What Changed
                        </button>
                    </div>
                </div>
                <div id="sem-missing-wrap" style="margin-top:0.65rem;display:none;">
                    <label class="perm-item" style="font-size:0.8rem;color:var(--text-muted);">
                        <input type="checkbox" id="sem-detect-missing" name="detect_missing" value="1">
                        Full-Sheet Replacement Mode: Also mark existing DB records missing from this Excel file as Deactivated/Voided (Leave unchecked when uploading partial/new rows; you can also type <code>#DELETE</code> on specific rows)
                    </label>
                </div>
            </form>

            <div id="sem-preview-area" style="display:none;"></div>
        </div>
    </div>`;
    const div = document.createElement("div");
    div.innerHTML = html;
    document.body.appendChild(div.firstElementChild);
}

async function openSmartExcelModal(mode = "CLIENTS", defaultDept = "", afterApplyFn = null) {
    ensureSmartExcelDiffModalInDOM();
    activeDiffPreview = null;
    onDiffAppliedCallback = afterApplyFn;

    document.getElementById("sem-mode").value = mode;
    document.getElementById("sem-file-input").value = "";
    document.getElementById("sem-detect-missing").checked = false;
    document.getElementById("sem-preview-area").style.display = "none";
    document.getElementById("sem-preview-area").innerHTML = "";

    const deptWrap = document.getElementById("sem-dept-wrap");
    const missWrap = document.getElementById("sem-missing-wrap");

    if (mode === "CLIENTS") {
        document.getElementById("sem-title").innerText = "📤 Smart Client Master Excel Upload & Change Preview";
        deptWrap.style.display = "none";
        missWrap.style.display = userHasPerm("clients_delete") ? "block" : "none";
    } else {
        document.getElementById("sem-title").innerText = "📤 Smart Billing Excel Upload & Change Preview";
        deptWrap.style.display = "block";
        missWrap.style.display = userHasPerm("tx_delete") ? "block" : "none";

        const sel = document.getElementById("sem-dept-select");
        const dRes = await apiRequest("/api/departments?scoped=1");
        sel.innerHTML = "";
        if (dRes && dRes.departments) {
            dRes.departments.forEach(d => {
                const o = document.createElement("option");
                o.value = d.code;
                o.text = `${d.code} — ${d.name} (${d.firm_code})`;
                sel.appendChild(o);
            });
        }
        if (defaultDept) sel.value = defaultDept;
    }

    document.getElementById("smart-excel-modal").style.display = "flex";
}

function closeSmartExcelModal() {
    const m = document.getElementById("smart-excel-modal");
    if (m) m.style.display = "none";
}

async function runSmartExcelPreview() {
    const mode = document.getElementById("sem-mode").value;
    const fileInput = document.getElementById("sem-file-input");
    const area = document.getElementById("sem-preview-area");
    const btn = document.getElementById("sem-btn-scan");

    if (!fileInput.files || fileInput.files.length === 0) return;

    btn.disabled = true;
    area.style.display = "block";
    area.innerHTML = `<div style="padding:1.25rem;text-align:center;color:var(--primary);">⏳ Comparing Excel rows against live database...</div>`;

    const fd = new FormData();
    fd.append("file", fileInput.files[0]);
    if (document.getElementById("sem-detect-missing").checked) {
        fd.append("detect_missing", "1");
    }
    if (mode === "BILLING") {
        fd.append("service_code", document.getElementById("sem-dept-select").value || "AR");
    }

    const url = mode === "CLIENTS" ? "/api/excel/preview-client-master" : "/api/excel/preview-billing-sheet";
    const res = await apiRequest(url, "POST", fd);
    btn.disabled = false;

    if (!res || !res.success) {
        area.innerHTML = `<div style="background:#FEE2E2;color:#991B1B;padding:0.85rem;border-radius:6px;">❌ <strong>Scan Error:</strong> ${escapeHtml(res ? res.error : "Upload failed")}</div>`;
        return;
    }

    activeDiffPreview = res;
    const s = res.summary;
    const caps = res.user_caps || { can_add: true, can_edit: true, can_delete: false };
    const changes = res.changes || [];
    const rowErrors = res.errors || (s && s.errors) || [];

    let warnHtml = "";
    if (rowErrors.length > 0) {
        warnHtml += `<div style="background:#FEE2E2;border:1px solid #EF4444;color:#991B1B;padding:0.75rem 0.9rem;border-radius:6px;margin-bottom:0.75rem;font-size:0.83rem;">
            🚨 <strong>${rowErrors.length} Invalid Row Error(s) Detected — Apply Blocked:</strong>
            <div style="margin-top:0.35rem;max-height:150px;overflow-y:auto;line-height:1.45;">${rowErrors.map(escapeHtml).join("<br>")}</div>
            <div style="margin-top:0.45rem;font-weight:600;">Please fix these rows in Excel and re-upload so no records are silently dropped.</div>
        </div>`;
    }
    if (s.new_custom_columns && s.new_custom_columns.length > 0) {
        warnHtml += `<div style="background:#EFF6FF;border:1px solid #93C5FD;color:#1E40AF;padding:0.6rem 0.85rem;border-radius:5px;margin-bottom:0.75rem;font-size:0.83rem;">🧩 <strong>New Custom Columns Detected in Excel:</strong> ${s.new_custom_columns.map(escapeHtml).join(", ")}</div>`;
    }
    if (s.warnings && s.warnings.length > 0) {
        warnHtml += `<div style="background:#FEF3C7;border:1px solid #F59E0B;color:#92400E;padding:0.6rem 0.85rem;border-radius:5px;margin-bottom:0.75rem;font-size:0.82rem;">⚠️ <strong>Attention:</strong><br>${s.warnings.map(escapeHtml).join("<br>")}</div>`;
    }

    const summaryBar = `
        <div style="display:flex;gap:0.65rem;flex-wrap:wrap;align-items:center;margin-bottom:0.85rem;">
            <span class="badge badge-col" style="font-size:0.82rem;padding:0.3rem 0.65rem;">🟢 +${s.added} New Added</span>
            <span class="badge badge-warn" style="font-size:0.82rem;padding:0.3rem 0.65rem;">🟡 ~${s.edited} Edited</span>
            <span class="badge badge-cn" style="font-size:0.82rem;padding:0.3rem 0.65rem;">🔴 -${s.deleted} Deleted / Void</span>
            <span class="badge" style="background:#E2E8F0;color:#475569;font-size:0.82rem;padding:0.3rem 0.65rem;">⚪ ${s.unchanged} Unchanged (Ignored)</span>
            ${rowErrors.length > 0 ? `<span class="badge badge-cn" style="font-size:0.82rem;padding:0.3rem 0.65rem;">🚨 ${rowErrors.length} Invalid Row(s)</span>` : ""}
        </div>`;

    if (changes.length === 0) {
        const emptyMsg = rowErrors.length > 0
            ? "❌ No valid rows could be staged until the errors above are fixed."
            : "✅ Every row in this Excel file already matches the live database — no changes needed!";
        area.innerHTML = summaryBar + warnHtml + `<div style="background:#F8FAFC;padding:1.25rem;text-align:center;border-radius:6px;border:1px solid var(--border);color:var(--text-muted);">${emptyMsg}</div>`;
        return;
    }

    const hasBlockingErrors = rowErrors.length > 0;
    const rowsHtml = changes.map(c => {
        const permitted = !hasBlockingErrors && ((c.action === "ADD" && caps.can_add) || (c.action === "EDIT" && caps.can_edit) || (c.action === "DELETE" && caps.can_delete));
        const badgeCls = c.action === "ADD" ? "badge-col" : (c.action === "EDIT" ? "badge-warn" : "badge-cn");
        const diffsHtml = (c.diffs || []).map(d => {
            if (c.action === "ADD") {
                return `<div><strong>${escapeHtml(d.field)}:</strong> <span class="diff-pill-new">${escapeHtml(d.new)}</span></div>`;
            }
            return `<div><strong>${escapeHtml(d.field)}:</strong> <span class="diff-pill-old">${escapeHtml(d.old)}</span> ➡️ <span class="diff-pill-new">${escapeHtml(d.new)}</span></div>`;
        }).join("");

        const permAllowed = (c.action === "ADD" && caps.can_add) || (c.action === "EDIT" && caps.can_edit) || (c.action === "DELETE" && caps.can_delete);
        return `
        <tr>
            <td class="text-center">
                <input type="checkbox" name="sem-pick-chg" value="${escapeHtml(c.change_id)}" ${permitted ? "checked" : "disabled"}>
            </td>
            <td><span class="badge ${badgeCls}">${escapeHtml(c.action)}</span></td>
            <td class="font-mono"><strong>${escapeHtml(c.key)}</strong></td>
            <td><strong>${escapeHtml(c.title)}</strong>${c.warning ? `<br><small style="color:var(--warning);">⚠️ ${escapeHtml(c.warning)}</small>` : ""}</td>
            <td style="font-size:0.81rem;line-height:1.55;">
                ${diffsHtml}
                ${!permAllowed ? `<div style="color:var(--danger);font-weight:700;">🔒 Blocked: Your account does not have '${c.action}' permission</div>` : ""}
            </td>
        </tr>`;
    }).join("");

    area.innerHTML = `
        ${summaryBar}
        ${warnHtml}
        <div class="table-responsive" style="max-height:340px;overflow-y:auto;border:1px solid var(--border);border-radius:6px;">
            <table class="data-table">
                <thead>
                    <tr>
                        <th style="width:42px;" class="text-center"><input type="checkbox" ${hasBlockingErrors ? "disabled" : "checked"} onchange="document.querySelectorAll('input[name=sem-pick-chg]:not(:disabled)').forEach(cb=>cb.checked=this.checked)"></th>
                        <th style="width:80px;">Change</th>
                        <th style="width:130px;">Code / Ref</th>
                        <th>Company / Title</th>
                        <th>Detected Content Changes (Old ➡️ New)</th>
                    </tr>
                </thead>
                <tbody>${rowsHtml}</tbody>
            </table>
        </div>
        <div style="display:flex;justify-content:space-between;align-items:center;margin-top:1rem;">
            <small class="text-muted">${hasBlockingErrors ? "Fix all invalid row errors in Excel and re-scan before confirming." : "Untick any row you do not wish to apply. Every confirmed batch can also be undone by Admin."}</small>
            <div style="display:flex;gap:0.6rem;">
                <button type="button" class="btn btn-secondary" onclick="closeSmartExcelModal()">Cancel</button>
                <button type="button" class="btn btn-success" id="sem-btn-apply" ${hasBlockingErrors ? "disabled title='Fix invalid row errors before applying'" : ""} onclick="confirmApplySmartDiff()">✅ Step 2: Confirm & Apply Selected Changes</button>
            </div>
        </div>`;
}

async function confirmApplySmartDiff() {
    if (!activeDiffPreview) return;
    const selectedIds = Array.from(document.querySelectorAll("input[name='sem-pick-chg']:checked")).map(cb => cb.value);
    if (selectedIds.length === 0) {
        alert("Please select at least one change row to apply.");
        return;
    }

    const btn = document.getElementById("sem-btn-apply");
    btn.disabled = true;
    const mode = document.getElementById("sem-mode").value;
    const url = mode === "CLIENTS" ? "/api/excel/apply-client-master" : "/api/excel/apply-billing-sheet";

    const res = await apiRequest(url, "POST", {
        preview_id: activeDiffPreview.preview_id,
        selected_ids: selectedIds
    });
    btn.disabled = false;

    if (res && res.success) {
        closeSmartExcelModal();
        if (res.errors && res.errors.length > 0) {
            alert(`Applied with warnings (${res.errors.length} row(s) skipped):\n` + res.errors.slice(0, 5).join("\n"));
        }
        if (typeof onDiffAppliedCallback === "function") {
            onDiffAppliedCallback(res);
        } else {
            location.reload();
        }
    } else {
        alert(`Apply failed: ${res ? res.error : "Unknown error"}`);
    }
}

// Keep direct uploadExcel helper working too
async function uploadExcel(formId, apiUrl, resultDivId) {
    const form = document.getElementById(formId);
    const outBox = document.getElementById(resultDivId);
    if (!form || !outBox) return;
    const fd = new FormData(form);
    const res = await apiRequest(apiUrl, "POST", fd);
    if (res && res.success) {
        outBox.innerHTML = `<div style="background:#DCFCE7;color:#166534;padding:0.75rem;border-radius:6px;">✅ Sync complete!</div>`;
        form.reset();
    } else {
        outBox.innerHTML = `<div style="background:#FEE2E2;color:#991B1B;padding:0.75rem;border-radius:6px;">❌ ${escapeHtml(res ? res.error : "Upload failed")}</div>`;
    }
}

// -------------------------------------------------------------
// BILLING ENTRY AUTO-REF HELPER
// -------------------------------------------------------------
async function updateSuggestedRef() {
    const srvElem = document.getElementById("entry-service");
    const typeElem = document.getElementById("entry-type");
    const dateElem = document.getElementById("entry-date");
    const refElem = document.getElementById("entry-ref");
    if (!srvElem || !typeElem || !refElem || !srvElem.value) return;

    const res = await apiRequest(`/api/ref-next?service=${encodeURIComponent(srvElem.value)}&type=${encodeURIComponent(typeElem.value)}&date=${encodeURIComponent(dateElem ? dateElem.value : "")}`);
    if (res && res.success && res.next_ref) {
        refElem.value = res.next_ref;
    }
}

// -------------------------------------------------------------
// DASHBOARD CONTROLLER
// -------------------------------------------------------------
async function loadDashboard() {
    const res = await apiRequest("/api/dashboard");
    if (!res || !res.success) return;
    if (res.user) {
        currentUser = res.user;
        if (res.brand) { currentBrand = res.brand; applyBrandHeader(); }
        applyDomPermissions();
    }

    const clockElem = document.getElementById("server-clock");
    if (clockElem) clockElem.innerText = res.server_date;
    const staffClock = document.getElementById("staff-server-clock");
    if (staffClock) staffClock.innerText = res.server_date;

    const ovElem = document.getElementById("override-status");
    if (ovElem) {
        ovElem.innerText = res.year_override ? `⚠️ Year Override: ${res.year_override}` : "Authoritative Server Time";
        ovElem.style.color = res.year_override ? "var(--warning)" : "var(--success)";
    }

    const scopeElem = document.getElementById("staff-dept-scope");
    if (scopeElem && currentUser) {
        const list = currentUser.allowed_services_list || [];
        scopeElem.innerText = list.length ? list.join(", ") : "Client Directory Viewer";
    }

    const s = res.summary;
    if (s) {
        const staffCCount = document.getElementById("staff-client-count");
        if (staffCCount) staffCCount.innerText = s.client_count || 0;

        const grandElem = document.getElementById("grand-bal");
        if (grandElem) grandElem.innerText = `RM ${(s.grand_balance || 0).toLocaleString(undefined, {minimumFractionDigits: 2})}`;
        const cCount = document.getElementById("client-count");
        if (cCount) cCount.innerText = s.client_count || 0;
        const txCount = document.getElementById("tx-count");
        if (txCount) txCount.innerText = s.tx_count || 0;

        const firmBody = document.getElementById("firm-table-body");
        if (firmBody) {
            const fEntries = Object.entries(s.firm_stats || {});
            firmBody.innerHTML = fEntries.length === 0
                ? "<tr><td colspan='4' class='text-center text-muted'>No billing records yet.</td></tr>"
                : fEntries.map(([code, st]) => `
                    <tr>
                        <td><strong>${escapeHtml(code)}</strong></td>
                        <td class="text-right">${(st.total_dr || 0).toLocaleString(undefined, {minimumFractionDigits: 2})}</td>
                        <td class="text-right">${(st.total_cr || 0).toLocaleString(undefined, {minimumFractionDigits: 2})}</td>
                        <td class="text-right"><strong>RM ${(st.balance || 0).toLocaleString(undefined, {minimumFractionDigits: 2})}</strong></td>
                    </tr>`).join("");
        }

        const debtorBody = document.getElementById("top-debtors-body");
        if (debtorBody) {
            debtorBody.innerHTML = (!s.top_debtors || s.top_debtors.length === 0)
                ? "<tr><td colspan='4' class='text-center text-muted'>No outstanding debtors.</td></tr>"
                : s.top_debtors.map(d => `
                    <tr>
                        <td><strong>${escapeHtml(d.client_code)}</strong></td>
                        <td>${escapeHtml(d.company_name)}</td>
                        <td class="text-right" style="color:var(--danger);font-weight:700;">RM ${(d.outstanding || 0).toLocaleString(undefined, {minimumFractionDigits: 2})}</td>
                        <td class="text-right"><a href="/statements?code=${encodeURIComponent(d.client_code)}" class="btn btn-secondary btn-sm">Statement</a></td>
                    </tr>`).join("");
        }

        if (s.aging_buckets) {
            const b = s.aging_buckets;
            const bTot = b.total || 1;
            const pCur = Math.round((b.current / bTot) * 100);
            const p30 = Math.round((b.days_30 / bTot) * 100);
            const p60 = Math.round((b.days_60 / bTot) * 100);
            const p90 = Math.round((b.days_90 / bTot) * 100);
            const barContainer = document.getElementById("aging-dist-bar");
            if (barContainer) {
                barContainer.innerHTML = `
                    <div style="display:flex;height:18px;border-radius:4px;overflow:hidden;margin-top:0.5rem;background:#E2E8F0;">
                        <div style="width:${pCur}%;background:#22C55E;"></div>
                        <div style="width:${p30}%;background:#3B82F6;"></div>
                        <div style="width:${p60}%;background:#F59E0B;"></div>
                        <div style="width:${p90}%;background:#EF4444;"></div>
                    </div>
                    <div style="display:flex;justify-content:space-between;flex-wrap:wrap;gap:0.5rem;font-size:0.78rem;margin-top:0.4rem;color:var(--text-muted);">
                        <span><strong style="color:#16A34A;">● 0-30 Days:</strong> RM ${b.current.toLocaleString()}</span>
                        <span><strong style="color:#2563EB;">● 31-60 Days:</strong> RM ${b.days_30.toLocaleString()}</span>
                        <span><strong style="color:#D97706;">● 61-90 Days:</strong> RM ${b.days_60.toLocaleString()}</span>
                        <span><strong style="color:#DC2626;">● >90 Days:</strong> RM ${b.days_90.toLocaleString()}</span>
                    </div>`;
            }
        }
    }

    if (res.storage) {
        const st = res.storage;
        const stElem = document.getElementById("storage-info-box");
        if (stElem) {
            stElem.innerHTML = `
                <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));gap:1rem;font-size:0.85rem;">
                    <div><span class="text-muted">Server Data Folder:</span><br><strong style="word-break:break-all;font-family:monospace;">${escapeHtml(st.active_data_dir)}</strong></div>
                    <div><span class="text-muted">Office LAN Address:</span><br><strong style="color:var(--success);font-family:monospace;">${escapeHtml(st.lan_url)}</strong></div>
                    <div><span class="text-muted">Database & Backups:</span><br><strong>${st.database_size_kb} KB</strong> (${st.backup_count} Backups)</div>
                </div>`;
        }
    }
}

// -------------------------------------------------------------
// CLIENT MASTER CONTROLLER (+ DYNAMIC CUSTOM COLUMNS!)
// -------------------------------------------------------------
async function loadClients(search = "") {
    const tableHead = document.getElementById("client-table-head");
    const tableBody = document.getElementById("client-table-body");
    if (!tableBody) return;

    const res = await apiRequest(`/api/clients?q=${encodeURIComponent(search)}`);
    if (!res || !res.clients) return;
    cachedClients = res.clients;
    cachedCustomCols = res.custom_columns || [];

    const visibleCustomCols = cachedCustomCols.filter(c => Boolean(c.show_in_table));
    const totalColCount = 7 + visibleCustomCols.length;

    if (tableHead) {
        tableHead.innerHTML = `
            <tr>
                <th style="width:95px;">Code</th>
                <th>Company Name / 公司名称</th>
                <th style="width:155px;">SSM Reg No</th>
                <th style="width:130px;">Attn</th>
                <th>Address</th>
                ${visibleCustomCols.map(cc => `<th>${escapeHtml(cc.col_label)}</th>`).join("")}
                <th style="width:135px;" class="text-right">Balance (RM)</th>
                <th style="width:190px;" class="text-right">Actions</th>
            </tr>`;
    }

    if (res.clients.length === 0) {
        tableBody.innerHTML = `<tr><td colspan="${totalColCount}" class="text-center text-muted">No matching clients found.</td></tr>`;
        return;
    }

    const canEdit = userHasPerm("clients_edit");
    const canDel = userHasPerm("clients_delete");
    const canStmt = userHasPerm("stmt_view");

    tableBody.innerHTML = res.clients.map((c, idx) => {
        const cf = c.custom_fields || {};
        return `
        <tr>
            <td><strong>${escapeHtml(c.client_code)}</strong></td>
            <td><strong>${escapeHtml(c.company_name)}</strong></td>
            <td>${escapeHtml(c.co_new || "-")}</td>
            <td>${escapeHtml(c.attn || "-")}</td>
            <td style="max-width:210px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${escapeHtml(c.address || "-")}</td>
            ${visibleCustomCols.map(cc => `<td>${escapeHtml(cf[cc.col_key] || "-")}</td>`).join("")}
            <td class="text-right font-mono" style="font-weight:700;color:${c.current_balance > 0 ? "var(--danger)" : "var(--text-main)"};">
                RM ${(c.current_balance || 0).toLocaleString(undefined, {minimumFractionDigits: 2})}
            </td>
            <td class="text-right" style="white-space:nowrap;">
                ${canEdit ? `<button class="btn btn-secondary btn-sm" onclick="editClientByIdx(${idx})">✏️ Edit</button>` : ""}
                ${canStmt ? `<a href="/statements?code=${encodeURIComponent(c.client_code)}" class="btn btn-primary btn-sm">📄 Statement</a>` : ""}
                ${canDel ? `<button class="btn btn-danger btn-sm" title="Deactivate" onclick="deactivateClientByIdx(${idx})">🗑️</button>` : ""}
            </td>
        </tr>`;
    }).join("");
}

function renderCustomFieldsInClientModal(values = {}) {
    const box = document.getElementById("modal-custom-fields-box");
    if (!box) return;
    if (!cachedCustomCols || cachedCustomCols.length === 0) {
        box.innerHTML = "";
        return;
    }
    box.innerHTML = `
        <div style="display:grid;grid-template-columns:1fr 1fr;gap:0.75rem;padding-top:0.5rem;border-top:1px dashed var(--border);margin-bottom:0.5rem;">
            ${cachedCustomCols.map(cc => `
                <div class="form-group" style="margin-bottom:0.25rem;">
                    <label>${escapeHtml(cc.col_label)}:</label>
                    <input type="text" data-custom-key="${escapeHtml(cc.col_key)}" value="${escapeHtml(values[cc.col_key] || "")}" placeholder="${escapeHtml(cc.placeholder || "")}">
                </div>
            `).join("")}
        </div>`;
}

function openAddClientModal() {
    document.getElementById("modal-client-code").value = "";
    document.getElementById("modal-company-name").value = "";
    document.getElementById("modal-co-new").value = "";
    document.getElementById("modal-attn").value = "";
    document.getElementById("modal-address").value = "";
    document.getElementById("modal-phone").value = "";
    document.getElementById("modal-email").value = "";
    document.getElementById("dup-warning-box").style.display = "none";
    renderCustomFieldsInClientModal({});
    document.getElementById("client-modal-title").innerText = "Add New Master Client / 新增客户";
    document.getElementById("client-modal").style.display = "flex";
}

function editClientByIdx(idx) {
    const c = cachedClients[idx];
    if (!c) return;
    document.getElementById("modal-client-code").value = c.client_code;
    document.getElementById("modal-company-name").value = c.company_name;
    document.getElementById("modal-co-new").value = c.co_new || "";
    document.getElementById("modal-attn").value = c.attn || "";
    document.getElementById("modal-address").value = c.address || "";
    document.getElementById("modal-phone").value = c.phone || "";
    document.getElementById("modal-email").value = c.email || "";
    document.getElementById("dup-warning-box").style.display = "none";
    renderCustomFieldsInClientModal(c.custom_fields || {});
    document.getElementById("client-modal-title").innerText = `Edit Client: ${c.client_code}`;
    document.getElementById("client-modal").style.display = "flex";
}

function closeClientModal() {
    document.getElementById("client-modal").style.display = "none";
}

async function checkClientDuplicates() {
    const name = document.getElementById("modal-company-name").value.trim();
    const reg = document.getElementById("modal-co-new").value.trim();
    const code = document.getElementById("modal-client-code").value.trim();
    const warnBox = document.getElementById("dup-warning-box");
    if (!name || name.length < 3) {
        warnBox.style.display = "none";
        return;
    }
    const res = await apiRequest(`/api/clients/check-similar?name=${encodeURIComponent(name)}&co_new=${encodeURIComponent(reg)}&ignore=${encodeURIComponent(code)}`);
    if (res && res.warnings && res.warnings.length > 0) {
        warnBox.style.display = "block";
        warnBox.innerHTML = `<strong>⚠️ Similar Client Found:</strong><br>${res.warnings.map(escapeHtml).join("<br>")}`;
    } else {
        warnBox.style.display = "none";
    }
}

async function saveClient() {
    const customFields = {};
    document.querySelectorAll("[data-custom-key]").forEach(inp => {
        customFields[inp.getAttribute("data-custom-key")] = inp.value.trim();
    });

    const payload = {
        code: document.getElementById("modal-client-code").value.trim(),
        name: document.getElementById("modal-company-name").value.trim(),
        co_new: document.getElementById("modal-co-new").value.trim(),
        attn: document.getElementById("modal-attn").value.trim(),
        address: document.getElementById("modal-address").value.trim(),
        phone: document.getElementById("modal-phone").value.trim(),
        email: document.getElementById("modal-email").value.trim(),
        custom_fields: customFields,
    };
    if (!payload.name) {
        alert("Company Name is required!");
        return;
    }
    const res = await apiRequest("/api/clients", "POST", payload);
    if (res && res.success) {
        closeClientModal();
        loadClients(document.getElementById("client-search") ? document.getElementById("client-search").value : "");
    } else {
        alert(`Error: ${res ? res.error : "Unknown"}`);
    }
}

async function deactivateClientByIdx(idx) {
    const c = cachedClients[idx];
    if (!c) return;
    await deactivateClient(c.client_code);
}

async function deactivateClient(code) {
    if (!confirm(`Deactivate client ${code}? (Existing historical ledger entries remain safe)`)) return;
    const res = await apiRequest("/api/clients/deactivate", "POST", { code });
    if (res && res.success) {
        loadClients(document.getElementById("client-search") ? document.getElementById("client-search").value : "");
    } else {
        alert(`Error: ${res ? res.error : "Failed"}`);
    }
}

// -------------------------------------------------------------
// BILLING LEDGER CONTROLLER
// -------------------------------------------------------------
let curLedgerOffset = 0;
const LEDGER_LIMIT = 50;
let currentLedgerRows = [];
let currentLedgerTotal = 0;

function updateLedgerPagerButtons() {
    const prevBtn = document.getElementById("btn-ledger-prev");
    const nextBtn = document.getElementById("btn-ledger-next");
    if (prevBtn) prevBtn.disabled = (curLedgerOffset <= 0);
    if (nextBtn) nextBtn.disabled = (curLedgerOffset + LEDGER_LIMIT >= currentLedgerTotal);
}

async function loadLedger(reset = false) {
    if (reset) curLedgerOffset = 0;
    const body = document.getElementById("ledger-table-body");
    if (!body) return;
    body.innerHTML = "<tr><td colspan='11' class='text-center'>Loading ledger...</td></tr>";

    const q = document.getElementById("ledger-search") ? document.getElementById("ledger-search").value : "";
    const srv = document.getElementById("ledger-service") ? document.getElementById("ledger-service").value : "";
    const firm = document.getElementById("ledger-firm") ? document.getElementById("ledger-firm").value : "";
    const type = document.getElementById("ledger-type") ? document.getElementById("ledger-type").value : "";
    const startD = document.getElementById("ledger-start") ? document.getElementById("ledger-start").value : "";
    const endD = document.getElementById("ledger-end") ? document.getElementById("ledger-end").value : "";
    const incVoid = document.getElementById("ledger-voided") && document.getElementById("ledger-voided").checked ? "1" : "0";

    const res = await apiRequest(`/api/ledger?q=${encodeURIComponent(q)}&service=${encodeURIComponent(srv)}&firm=${encodeURIComponent(firm)}&type=${encodeURIComponent(type)}&start=${startD}&end=${endD}&voided=${incVoid}&limit=${LEDGER_LIMIT}&offset=${curLedgerOffset}`);
    if (!res || !res.success || !res.rows) {
        body.innerHTML = `<tr><td colspan='11' class='text-center' style='color:var(--danger);'>❌ ${escapeHtml(res && res.error ? res.error : "Failed to load ledger.")}</td></tr>`;
        return;
    }
    currentLedgerRows = res.rows;
    currentLedgerTotal = Number(res.total || 0);
    updateLedgerPagerButtons();

    if (res.rows.length === 0) {
        body.innerHTML = "<tr><td colspan='11' class='text-center text-muted'>No transactions found.</td></tr>";
        document.getElementById("ledger-pagination").innerText = "Showing 0 records";
        return;
    }

    document.getElementById("ledger-pagination").innerText = `Showing ${curLedgerOffset + 1} - ${curLedgerOffset + res.rows.length} of ${currentLedgerTotal} records`;

    body.innerHTML = res.rows.map((r, idx) => {
        const isVoid = Boolean(r.is_voided);
        const isOwn = currentUser && (r.created_by || "").toLowerCase() === currentUser.username.toLowerCase();
        const canEditRow = userHasPerm("tx_edit_any", r.service_code) || (userHasPerm("tx_edit_own", r.service_code) && isOwn);
        const canDelRow = userHasPerm("tx_delete", r.service_code);
        const canRestore = isVoid && userHasPerm("tx_delete", r.service_code);

        return `
        <tr class="${isVoid ? "row-voided" : ""}">
            <td>${escapeHtml(r.tx_date)}</td>
            <td><strong>${escapeHtml(r.ref_no)}</strong> ${isVoid ? `<span class="badge badge-cn">VOID</span>` : ""}</td>
            <td><strong>${escapeHtml(r.client_code)}</strong></td>
            <td>${escapeHtml(r.company_name)}</td>
            <td><span class="badge ${r.firm_code === "CO1" ? "badge-inv" : "badge-col"}">${escapeHtml(r.firm_code)}</span></td>
            <td>${escapeHtml(r.service_code)}</td>
            <td>${escapeHtml(r.particular || "-")}${isVoid && r.void_reason ? ` <small>[${escapeHtml(r.void_reason)}]</small>` : ""}</td>
            <td class="text-right font-mono">${r.dr > 0 ? r.dr.toLocaleString(undefined, {minimumFractionDigits: 2}) : "-"}</td>
            <td class="text-right font-mono">${r.cr > 0 ? r.cr.toLocaleString(undefined, {minimumFractionDigits: 2}) : "-"}</td>
            <td class="text-muted" style="font-size:0.78rem;">${escapeHtml(r.created_by || "-")}</td>
            <td class="text-right" style="white-space:nowrap;">
                ${!isVoid && canEditRow ? `<button class="btn btn-secondary btn-sm" onclick="openEditTxModal(${idx})">✏️</button>` : ""}
                ${!isVoid && canDelRow ? `<button class="btn btn-danger btn-sm" onclick="voidTxByIdx(${idx})" title="Void / Delete">🗑️</button>` : ""}
                ${canRestore ? `<button class="btn btn-success btn-sm" onclick="restoreTx(${r.id})">↩️ Restore</button>` : ""}
            </td>
        </tr>`;
    }).join("");
}

function nextLedgerPage() {
    if (curLedgerOffset + LEDGER_LIMIT >= currentLedgerTotal) return;
    curLedgerOffset += LEDGER_LIMIT;
    loadLedger();
}
function prevLedgerPage() {
    if (curLedgerOffset <= 0) return;
    curLedgerOffset = Math.max(0, curLedgerOffset - LEDGER_LIMIT);
    loadLedger();
}

// -------------------------------------------------------------
// REPORTS & BATCH STATEMENTS
// -------------------------------------------------------------
async function loadBossAgedDebtors() {
    const body = document.getElementById("boss-report-body");
    if (!body) return;
    body.innerHTML = "<tr><td colspan='9' class='text-center'>Calculating FIFO aging...</td></tr>";
    const dVal = document.getElementById("boss-date") ? document.getElementById("boss-date").value : "";
    const res = await apiRequest(`/api/reports/aged-debtors?date=${encodeURIComponent(dVal)}`);
    if (!res || !res.success) {
        body.innerHTML = `<tr><td colspan='9' class='text-center' style='color:var(--danger);'>❌ ${escapeHtml(res && res.error ? res.error : "Failed to load aged debtors report.")}</td></tr>`;
        return;
    }
    if (!res.rows || res.rows.length === 0) {
        body.innerHTML = "<tr><td colspan='9' class='text-center text-muted'>No outstanding balances.</td></tr>";
        return;
    }
    let totCur = 0, tot30 = 0, tot60 = 0, tot90 = 0, totAdv = 0, totNet = 0;
    body.innerHTML = res.rows.map(r => {
        const adv = Number(r.on_account_credit || 0);
        totCur += r.current; tot30 += r.days_30; tot60 += r.days_60; tot90 += r.days_90; totAdv += adv; totNet += r.net_balance;
        return `
            <tr>
                <td><strong>${escapeHtml(r.client_code)}</strong></td>
                <td><strong>${escapeHtml(r.company_name)}</strong>${r.is_active === false ? ' <span class="badge badge-warn">Inactive</span>' : ''}</td>
                <td>${escapeHtml(r.co_new || "-")}</td>
                <td class="text-right">${r.current > 0 ? r.current.toLocaleString(undefined, {minimumFractionDigits: 2}) : "-"}</td>
                <td class="text-right">${r.days_30 > 0 ? r.days_30.toLocaleString(undefined, {minimumFractionDigits: 2}) : "-"}</td>
                <td class="text-right">${r.days_60 > 0 ? r.days_60.toLocaleString(undefined, {minimumFractionDigits: 2}) : "-"}</td>
                <td class="text-right" style="color:var(--danger);font-weight:700;">${r.days_90 > 0 ? r.days_90.toLocaleString(undefined, {minimumFractionDigits: 2}) : "-"}</td>
                <td class="text-right" style="color:var(--success);font-weight:600;">${adv > 0 ? "-" + adv.toLocaleString(undefined, {minimumFractionDigits: 2}) : "-"}</td>
                <td class="text-right" style="font-weight:800;color:var(--primary-dark);">RM ${r.net_balance.toLocaleString(undefined, {minimumFractionDigits: 2})}</td>
            </tr>`;
    }).join("") + `
        <tr style="background:#EAEFF5;font-weight:800;">
            <td colspan="3" class="text-right">GRAND TOTALS:</td>
            <td class="text-right">RM ${totCur.toLocaleString(undefined, {minimumFractionDigits: 2})}</td>
            <td class="text-right">RM ${tot30.toLocaleString(undefined, {minimumFractionDigits: 2})}</td>
            <td class="text-right">RM ${tot60.toLocaleString(undefined, {minimumFractionDigits: 2})}</td>
            <td class="text-right" style="color:var(--danger);">RM ${tot90.toLocaleString(undefined, {minimumFractionDigits: 2})}</td>
            <td class="text-right" style="color:var(--success);">${totAdv > 0 ? "-RM " + totAdv.toLocaleString(undefined, {minimumFractionDigits: 2}) : "-"}</td>
            <td class="text-right" style="color:var(--primary-dark);">RM ${totNet.toLocaleString(undefined, {minimumFractionDigits: 2})}</td>
        </tr>`;
}

async function loadBankRecon() {
    const body = document.getElementById("bank-recon-body");
    if (!body) return;
    const s = document.getElementById("recon-start") ? document.getElementById("recon-start").value : "";
    const e = document.getElementById("recon-end") ? document.getElementById("recon-end").value : "";
    const res = await apiRequest(`/api/reports/bank-recon?start=${s}&end=${e}`);
    if (!res || !res.success) {
        body.innerHTML = `<tr><td colspan='4' class='text-center' style='color:var(--danger);'>❌ ${escapeHtml(res && res.error ? res.error : "Failed to load bank reconciliation report.")}</td></tr>`;
        return;
    }
    if (!res.rows || res.rows.length === 0) {
        body.innerHTML = "<tr><td colspan='4' class='text-center text-muted'>No collections recorded.</td></tr>";
        return;
    }
    let totCnt = 0, totAmt = 0;
    body.innerHTML = res.rows.map(r => {
        totCnt += (r.count || 0); totAmt += (r.total_collected || 0);
        return `
            <tr>
                <td><strong>${escapeHtml(r.bank_account)}</strong></td>
                <td><span class="badge badge-inv">${escapeHtml(r.firm_code)}</span></td>
                <td class="text-right">${r.count}</td>
                <td class="text-right font-mono" style="font-weight:700;color:var(--success);">RM ${(r.total_collected || 0).toLocaleString(undefined, {minimumFractionDigits:2})}</td>
            </tr>`;
    }).join("") + `
        <tr style="background:#EAEFF5;font-weight:800;">
            <td colspan="2" class="text-right">TOTAL COLLECTIONS:</td>
            <td class="text-right">${totCnt}</td>
            <td class="text-right font-mono" style="color:var(--success);">RM ${totAmt.toLocaleString(undefined, {minimumFractionDigits:2})}</td>
        </tr>`;
}

async function triggerBatchStatements() {
    const checkedBoxes = Array.from(document.querySelectorAll("input[name='batch-client']:checked"));
    if (checkedBoxes.length === 0) { alert("Select at least one client."); return; }
    const btn = document.getElementById("btn-batch-generate");
    if (btn) btn.disabled = true;
    const codes = checkedBoxes.map(cb => cb.value);
    const asAt = document.getElementById("batch-date") ? document.getElementById("batch-date").value : "";
    const firms = Array.from(document.querySelectorAll("input[name='batch-firm']:checked")).map(cb => cb.value);

    try {
        const res = await fetch("/api/statements/batch", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ client_codes: codes, as_at_date: asAt, firms: firms })
        });
        if (res.status === 401) {
            window.location.href = "/login";
            return;
        }
        if (res.ok) {
            const blob = await res.blob();
            const url = window.URL.createObjectURL(blob);
            const a = document.createElement("a");
            a.href = url; a.download = `Batch_Statements_${asAt}.zip`;
            document.body.appendChild(a); a.click(); a.remove();
            window.URL.revokeObjectURL(url);
        } else {
            let errMsg = "Batch export failed (check permission).";
            try {
                const errJson = await res.json();
                if (errJson && errJson.error) errMsg = errJson.error;
            } catch (e) {}
            alert(`Error: ${errMsg}`);
        }
    } catch (err) {
        alert(`Network error during batch export: ${err.message}`);
    } finally {
        if (btn) btn.disabled = false;
    }
}

async function doLogout() {
    await apiRequest("/api/logout", "POST", {});
    window.location.href = "/login";
}

function downloadSelectedDeptTemplate() {
    const sel = document.getElementById("tpl-dept-picker");
    const svc = sel ? sel.value : "";
    window.location.href = `/api/excel/templates/department-billing?service=${encodeURIComponent(svc)}`;
}
