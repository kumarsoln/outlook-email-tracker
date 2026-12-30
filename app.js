const STORAGE_WORKER_URL = "abvfx_tracker_worker_url";
const STORAGE_API_KEY = "abvfx_tracker_api_key";

let isComposeMode = false;

function getWorkerUrl() {
  return (localStorage.getItem(STORAGE_WORKER_URL) || "").trim().replace(/\/+$/, "");
}

function getApiKey() {
  return (localStorage.getItem(STORAGE_API_KEY) || "").trim();
}

function getCurrentSender() {
  try {
    return (Office.context.mailbox?.userProfile?.emailAddress || "").trim();
  } catch {
    return "";
  }
}

function apiHeaders() {
  const headers = { "Content-Type": "application/json" };
  const key = getApiKey();
  if (key) headers["X-Tracker-Key"] = key;
  return headers;
}

Office.onReady((info) => {
  initTabs();
  loadSettingsUI();
  checkWorkerConfigured();

  if (info.host === Office.HostType.Outlook && Office.context.mailbox && Office.context.mailbox.item) {
    const item = Office.context.mailbox.item;
    isComposeMode = typeof item.body?.setAsync === "function" && typeof item.subject?.getAsync === "function";
    document.getElementById("modeBadge").textContent = isComposeMode ? "Compose" : "Read";

    if (isComposeMode) {
      populateComposeFields(item);
    } else {
      switchTab("dashboard");
      document.getElementById("insertPixelBtn").disabled = true;
      document.getElementById("trackStatus").textContent = "Open this add-in while composing an email to insert a tracking pixel.";
    }
  } else {
    document.getElementById("modeBadge").textContent = "Browser";
  }

  document.getElementById("insertPixelBtn").addEventListener("click", insertTrackingPixel);
  document.getElementById("refreshStatsBtn").addEventListener("click", loadStats);
  document.getElementById("saveSettingsBtn").addEventListener("click", saveSettings);
});

function initTabs() {
  document.querySelectorAll(".tab-btn").forEach((btn) => {
    btn.addEventListener("click", () => switchTab(btn.dataset.tab));
  });
}

function switchTab(tabName) {
  document.querySelectorAll(".tab-btn").forEach((b) => {
    b.classList.toggle("active", b.dataset.tab === tabName);
  });
  document.querySelectorAll(".panel").forEach((p) => {
    p.classList.toggle("active", p.id === `tab-${tabName}`);
  });
  if (tabName === "dashboard") {
    loadStats();
  }
}

function checkWorkerConfigured() {
  const configured = Boolean(getWorkerUrl());
  document.getElementById("workerWarning").style.display = configured ? "none" : "block";
  if (configured) loadStats();
}

async function loadSettingsUI() {
  const url = getWorkerUrl();
  document.getElementById("workerUrlInput").value = url;
  document.getElementById("apiKeyInput").value = getApiKey();
  if (!url) return;

  try {
    const res = await fetch(`${url}/api/config`, { headers: apiHeaders() });
    if (res.ok) {
      const cfg = await res.json();
      document.getElementById("ignoreSelfInput").value = cfg.ignore_self_open_seconds ?? 15;
      document.getElementById("officeIpsInput").value = cfg.office_ips || "";
    }
  } catch (err) {
    console.error("Could not fetch remote config:", err);
  }
}

async function saveSettings() {
  const statusEl = document.getElementById("settingsStatus");
  const url = document.getElementById("workerUrlInput").value.trim().replace(/\/+$/, "");
  const key = document.getElementById("apiKeyInput").value.trim();
  const ignoreSecs = parseInt(document.getElementById("ignoreSelfInput").value || "15", 10);
  const officeIps = document.getElementById("officeIpsInput").value.trim();

  if (!url.startsWith("https://")) {
    statusEl.style.color = "#dc2626";
    statusEl.textContent = "Please enter a valid https:// Worker URL.";
    return;
  }

  localStorage.setItem(STORAGE_WORKER_URL, url);
  if (key) localStorage.setItem(STORAGE_API_KEY, key);
  else localStorage.removeItem(STORAGE_API_KEY);

  try {
    const res = await fetch(`${url}/api/config`, {
      method: "POST",
      headers: apiHeaders(),
      body: JSON.stringify({ ignore_self_open_seconds: ignoreSecs, office_ips: officeIps }),
    });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const saved = await res.json();
    document.getElementById("officeIpsInput").value = saved.office_ips || "";
    statusEl.style.color = "#065f46";
    statusEl.textContent = "Connected & settings saved.";
    checkWorkerConfigured();
  } catch (err) {
    statusEl.style.color = "#dc2626";
    statusEl.textContent = "Saved locally, but could not reach Worker (check URL or API key).";
  }
}

function populateComposeFields(item) {
  item.subject.getAsync((res) => {
    if (res.status === Office.AsyncResultStatus.Succeeded) {
      document.getElementById("subjectInput").value = res.value || "";
    }
  });
  if (item.to && item.to.getAsync) {
    item.to.getAsync((res) => {
      if (res.status === Office.AsyncResultStatus.Succeeded && Array.isArray(res.value)) {
        const emails = res.value.map((r) => r.emailAddress).filter(Boolean);
        document.getElementById("recipientInput").value = emails.join(", ");
      }
    });
  }
}

function extractUrls(html) {
  const regex = /href=["'](https?:\/\/[^"']+)["']/gi;
  const urls = new Set();
  let match;
  while ((match = regex.exec(html)) !== null) urls.add(match[1]);
  return Array.from(urls);
}

async function insertTrackingPixel() {
  const workerUrl = getWorkerUrl();
  const statusEl = document.getElementById("trackStatus");
  if (!workerUrl) {
    statusEl.style.color = "#dc2626";
    statusEl.textContent = "Set your Cloudflare Worker URL in Settings first.";
    return;
  }

  const btn = document.getElementById("insertPixelBtn");
  const item = Office.context.mailbox.item;
  if (!item || !item.body) {
    statusEl.style.color = "#dc2626";
    statusEl.textContent = "Not in Outlook compose mode.";
    return;
  }

  btn.disabled = true;
  statusEl.style.color = "#4b5563";
  statusEl.textContent = "Reading email body...";

  item.body.getAsync(Office.CoercionType.Html, async (bodyRes) => {
    if (bodyRes.status !== Office.AsyncResultStatus.Succeeded) {
      btn.disabled = false;
      statusEl.style.color = "#dc2626";
      statusEl.textContent = "Could not read email body.";
      return;
    }

    let html = bodyRes.value || "";
    if (html.includes(`${workerUrl}/t/`) || html.includes('data-abvfx-tracker="1"')) {
      btn.disabled = false;
      statusEl.style.color = "#92400e";
      statusEl.textContent = "Tracking pixel is already inserted in this draft.";
      return;
    }

    const wrapLinks = document.getElementById("wrapLinksCheck").checked;
    const urls = wrapLinks ? extractUrls(html) : [];
    const subject = document.getElementById("subjectInput").value.trim() || "(No Subject)";
    const recipient = document.getElementById("recipientInput").value.trim() || "Unknown recipient";
    const sender = getCurrentSender();

    try {
      const apiRes = await fetch(`${workerUrl}/api/track`, {
        method: "POST",
        headers: apiHeaders(),
        body: JSON.stringify({ subject, recipient, sender, urls }),
      });
      if (!apiRes.ok) throw new Error(`HTTP ${apiRes.status}`);
      const data = await apiRes.json();

      if (wrapLinks && data.wrapped_links) {
        for (const [orig, wrapped] of Object.entries(data.wrapped_links)) {
          html = html.split(`"${orig}"`).join(`"${wrapped}"`);
          html = html.split(`'${orig}'`).join(`'${wrapped}'`);
        }
      }

      // Avoid display:none — Gmail, Outlook, and Apple Mail skip/strip hidden images with display:none
      const pixelTag = `<img src="${data.pixel_url}" width="1" height="1" alt="" border="0" style="width:1px;height:1px;max-width:1px;max-height:1px;border:0;opacity:0.01;outline:none;text-decoration:none;display:block;" />`;
      const updatedHtml = html.includes("</body>")
        ? html.replace("</body>", `${pixelTag}</body>`)
        : `${html}${pixelTag}`;

      item.body.setAsync(updatedHtml, { coercionType: Office.CoercionType.Html }, (setRes) => {
        btn.disabled = false;
        if (setRes.status === Office.AsyncResultStatus.Succeeded) {
          statusEl.style.color = "#065f46";
          statusEl.textContent = `Tracking active (ID: ${data.tracking_id}).`;
          loadStats();
        } else {
          statusEl.style.color = "#dc2626";
          statusEl.textContent = "Failed to insert pixel into body.";
        }
      });
    } catch (err) {
      btn.disabled = false;
      statusEl.style.color = "#dc2626";
      statusEl.textContent = "Error reaching Cloudflare Worker.";
    }
  });
}

function formatTime(iso) {
  if (!iso) return "";
  try { return new Date(iso).toLocaleString(); } catch { return iso; }
}

function formatGeo(ev) {
  const parts = [ev.city, ev.region, ev.country].filter(Boolean);
  return parts.length ? ` • ${parts.join(", ")}` : "";
}

function escapeHtml(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

async function deleteTracked(tid) {
  const workerUrl = getWorkerUrl();
  if (!workerUrl) return;
  await fetch(`${workerUrl}/api/track/${tid}`, { method: "DELETE", headers: apiHeaders() });
  loadStats();
}

async function loadStats() {
  const container = document.getElementById("statsList");
  const workerUrl = getWorkerUrl();
  if (!workerUrl) {
    container.innerHTML = `<div class="card" style="color:#6b7280;">Set your Cloudflare Worker URL in Settings to view tracking stats.</div>`;
    return;
  }

  try {
    const res = await fetch(`${workerUrl}/api/stats`, { headers: apiHeaders() });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const data = await res.json();
    const emails = data.emails || [];
    if (!emails.length) {
      container.innerHTML = `<div class="card" style="color:#6b7280;">No tracked emails yet.</div>`;
      return;
    }

    container.innerHTML = emails.map((em) => {
      const opened = em.open_count > 0;
      const badgeClass = opened ? "opened" : "unopened";
      const badgeText = opened
        ? `Opened ${em.open_count}x${em.click_count ? ` • ${em.click_count} click` : ""}`
        : "Unopened";

      const openRows = (em.opens || []).slice(0, 10).map((o) => {
        const localTime = formatTime(o.opened_at);
        const utcTime = o.opened_at ? o.opened_at.slice(11, 19) + " UTC" : "";
        const timeStr = utcTime ? `${localTime} (${utcTime})` : localTime;
        const geoStr = formatGeo(o);
        const ipStr = o.ip_address ? ` • IP: ${o.ip_address}` : "";
        const officeTag = o.is_office ? `<span class="tag-office">Office</span>` : "";
        const label = o.proxy_label ? ` (${o.proxy_label})` : "";
        return `<div class="event-row">Open: ${escapeHtml(timeStr)}${escapeHtml(geoStr)}${escapeHtml(ipStr)}${officeTag}${escapeHtml(label)}</div>`;
      }).join("");

      const clickRows = (em.clicks || []).slice(0, 10).map((c) => {
        const localTime = formatTime(c.clicked_at);
        const utcTime = c.clicked_at ? c.clicked_at.slice(11, 19) + " UTC" : "";
        const timeStr = utcTime ? `${localTime} (${utcTime})` : localTime;
        const geoStr = formatGeo(c);
        const ipStr = c.ip_address ? ` • IP: ${c.ip_address}` : "";
        const officeTag = c.is_office ? `<span class="tag-office">Office</span>` : "";
        return `<div class="event-row">Click: ${escapeHtml(timeStr)}${escapeHtml(geoStr)}${escapeHtml(ipStr)}${officeTag} → ${escapeHtml(c.target_url)}</div>`;
      }).join("");

      const senderRow = em.sender ? `<div class="email-meta">From: ${escapeHtml(em.sender)}</div>` : "";

      return `
        <div class="email-item">
          <div class="email-top">
            <div>
              <div class="email-subject">${escapeHtml(em.subject)}</div>
              ${senderRow}
              <div class="email-meta">To: ${escapeHtml(em.recipient)}</div>
              <div class="email-meta">Sent: ${escapeHtml(formatTime(em.created_at))}</div>
              <div class="email-meta">ID: ${escapeHtml(em.tracking_id)} • Opens: ${em.open_count || 0}</div>
            </div>
            <div style="display:flex; flex-direction:column; align-items:flex-end; gap:6px;">
              <span class="badge ${badgeClass}">${badgeText}</span>
              <button class="btn btn-danger" onclick="deleteTracked('${escapeHtml(em.tracking_id)}')">Delete</button>
            </div>
          </div>
          ${openRows || clickRows ? `<div class="events-list">${openRows}${clickRows}</div>` : ""}
        </div>
      `;
    }).join("");
  } catch (err) {
    container.innerHTML = `<div class="card" style="color:#dc2626;">Could not load stats from Worker.</div>`;
  }
}
