const API_BASE = window.location.origin.includes("localhost")
  ? (window.location.port === "8000" ? window.location.origin : "http://localhost:8000")
  : "http://localhost:8000";

document.getElementById("apiBaseLabel").textContent = API_BASE;

let lastEvents = [];
let excelUploaded = false;
let birthdayTemplateFile = null;
let anniversaryTemplateFile = null;
let lastResults = [];
let excelHasEmail = false;

(function spawnConfetti() {
  const field = document.getElementById("confettiField");
  const colors = ["#FF6859", "#C8932B", "#3F6B53", "#2B1E35"];
  for (let i = 0; i < 26; i++) {
    const s = document.createElement("span");
    s.style.left = Math.random() * 100 + "vw";
    s.style.background = colors[i % colors.length];
    s.style.animationDelay = (Math.random() * 14) + "s";
    s.style.animationDuration = (10 + Math.random() * 10) + "s";
    field.appendChild(s);
  }
})();

function setStatus(el, message, kind) {
  el.textContent = message;
  el.classList.remove("error", "success");
  if (kind) el.classList.add(kind);
}

function show(el) { el.hidden = false; }
function hide(el) { el.hidden = true; }

function parseErrorDetail(data) {
  if (!data) return "Request failed";
  if (typeof data.detail === "string") return data.detail;
  if (Array.isArray(data.detail)) return data.detail.map((d) => d.msg || JSON.stringify(d)).join("; ");
  if (data.message) return data.message;
  return "Request failed";
}

function hasBirthdayEvents() {
  return lastEvents.some((e) => e.event_type === "birthday");
}

function hasAnniversaryEvents() {
  return lastEvents.some((e) => e.event_type === "anniversary");
}

function updateGenerateButton() {
  const btn = document.getElementById("generateBtn");
  if (!excelUploaded || lastEvents.length === 0) {
    btn.disabled = true;
    return;
  }

  const birthdayMode = document.querySelector('input[name="birthdayBgMode"]:checked')?.value || "ai";
  const anniversaryMode = document.querySelector('input[name="anniversaryBgMode"]:checked')?.value || "ai";

  const birthdayOk = !hasBirthdayEvents() || birthdayMode !== "template" || birthdayTemplateFile;
  const anniversaryOk = !hasAnniversaryEvents() || anniversaryMode !== "template" || anniversaryTemplateFile;

  btn.disabled = !(birthdayOk && anniversaryOk);
}

async function checkBackend() {
  const el = document.getElementById("backendStatus");
  try {
    const res = await fetch(`${API_BASE}/health`, { signal: AbortSignal.timeout(4000) });
    if (!res.ok) throw new Error("offline");
    el.textContent = "— backend connected";
    el.style.color = "var(--sage)";
  } catch {
    el.textContent = "— backend not reachable (start uvicorn on port 8000)";
    el.style.color = "var(--coral)";
  }
}

checkBackend();

const excelFile = document.getElementById("excelFile");
const dropzone = document.getElementById("dropzone");
const dropzoneText = document.getElementById("dropzoneText");
const scanBtn = document.getElementById("scanBtn");
const uploadStatus = document.getElementById("uploadStatus");

["dragover", "dragenter"].forEach((evt) =>
  dropzone.addEventListener(evt, (e) => { e.preventDefault(); dropzone.classList.add("drag-over"); })
);
["dragleave", "drop"].forEach((evt) =>
  dropzone.addEventListener(evt, (e) => { e.preventDefault(); dropzone.classList.remove("drag-over"); })
);
dropzone.addEventListener("drop", (e) => {
  const file = e.dataTransfer.files[0];
  if (file) {
    excelFile.files = e.dataTransfer.files;
    handleExcelSelected(file);
  }
});
excelFile.addEventListener("change", () => {
  if (excelFile.files[0]) handleExcelSelected(excelFile.files[0]);
});

function handleExcelSelected(file) {
  dropzoneText.textContent = file.name;
  scanBtn.disabled = false;
}

document.getElementById("downloadSample").addEventListener("click", () => {
  window.open("sample_employees.xlsx", "_blank");
});

scanBtn.addEventListener("click", async () => {
  const file = excelFile.files[0];
  if (!file) return;

  const daysAhead = document.getElementById("daysAhead").value || 7;
  scanBtn.disabled = true;
  setStatus(uploadStatus, "Reading the sheet…");

  try {
    const form = new FormData();
    form.append("file", file);

    const res = await fetch(`${API_BASE}/api/upload-excel?days_ahead=${daysAhead}`, {
      method: "POST",
      body: form,
    });
    const data = await res.json();

    if (!res.ok) throw new Error(parseErrorDetail(data));

    excelUploaded = true;
    lastEvents = data.events || [];
    renderEvents(lastEvents);
    setStatus(uploadStatus, `Found ${data.count} upcoming event(s).`, "success");

    const emailRes = await fetch(`${API_BASE}/api/excel-has-email`);
    const emailData = await emailRes.json();
    excelHasEmail = emailData.has_email || false;

    show(document.getElementById("panel-events"));
    show(document.getElementById("panel-style"));
    updateGenerateButton();
  } catch (err) {
    setStatus(uploadStatus, err.message, "error");
  } finally {
    scanBtn.disabled = false;
  }
});

function renderEvents(events) {
  const title = document.getElementById("eventsTitle");
  const rail = document.getElementById("ticketRail");
  title.textContent = `Found ${events.length} upcoming event${events.length === 1 ? "" : "s"}`;
  rail.innerHTML = "";

  if (events.length === 0) {
    rail.innerHTML = `<p class="panel-copy">Nobody has a birthday or work anniversary in that window. Try a longer lookahead (up to 90 days).</p>`;
    return;
  }

  for (const ev of events) {
    const ticket = document.createElement("div");
    ticket.className = `ticket is-${ev.event_type}`;
    const kindLabel = ev.event_type === "birthday" ? "Birthday" : "Work anniversary";
    const metaBits = [new Date(ev.event_date).toLocaleDateString(undefined, { month: "short", day: "numeric" })];
    if (ev.event_type === "anniversary" && ev.years) metaBits.push(`${ev.years} year${ev.years === 1 ? "" : "s"}`);
    if (ev.department) metaBits.push(ev.department);

    ticket.innerHTML = `
      <div class="ticket-main">
        <span class="ticket-kind">${kindLabel}</span>
        <span class="ticket-name">${escapeHtml(ev.name)}</span>
        <span class="ticket-meta">${metaBits.map(escapeHtml).join(" · ")}</span>
      </div>
      <div class="ticket-stub">
        <span class="stub-days">${ev.days_left === 0 ? "Today" : ev.days_left}</span>
        <span class="stub-label">${ev.days_left === 0 ? "" : (ev.days_left === 1 ? "day left" : "days left")}</span>
      </div>
    `;
    rail.appendChild(ticket);
  }
}

function escapeHtml(str) {
  return String(str).replace(/[&<>"']/g, (c) => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;",
  }[c]));
}

function wireBgMode(groupName, boxId) {
  document.querySelectorAll(`input[name="${groupName}"]`).forEach((radio) => {
    radio.addEventListener("change", () => {
      const box = document.getElementById(boxId);
      if (document.querySelector(`input[name="${groupName}"]:checked`).value === "template") {
        show(box);
      } else {
        hide(box);
      }
      updateGenerateButton();
    });
  });
}

wireBgMode("birthdayBgMode", "birthdayTemplateBox");
wireBgMode("anniversaryBgMode", "anniversaryTemplateBox");

document.getElementById("birthdayTemplateFile").addEventListener("change", (e) => {
  birthdayTemplateFile = e.target.files[0] || null;
  if (birthdayTemplateFile) {
    document.getElementById("birthdayTemplateText").textContent = birthdayTemplateFile.name;
  }
  updateGenerateButton();
});

document.getElementById("anniversaryTemplateFile").addEventListener("change", (e) => {
  anniversaryTemplateFile = e.target.files[0] || null;
  if (anniversaryTemplateFile) {
    document.getElementById("anniversaryTemplateText").textContent = anniversaryTemplateFile.name;
  }
  updateGenerateButton();
});

const generateBtn = document.getElementById("generateBtn");
const generateStatus = document.getElementById("generateStatus");
const gallery = document.getElementById("gallery");

generateBtn.addEventListener("click", async () => {
  if (!excelUploaded) {
    setStatus(generateStatus, "Scan a roster first.", "error");
    return;
  }
  if (lastEvents.length === 0) {
    setStatus(generateStatus, "No upcoming events in that window. Increase the day range and scan again.", "error");
    return;
  }

  const birthdayMode = document.querySelector('input[name="birthdayBgMode"]:checked').value;
  const anniversaryMode = document.querySelector('input[name="anniversaryBgMode"]:checked').value;

  if (hasBirthdayEvents() && birthdayMode === "template" && !birthdayTemplateFile) {
    setStatus(generateStatus, "Upload a birthday template, or switch birthday cards to AI.", "error");
    return;
  }
  if (hasAnniversaryEvents() && anniversaryMode === "template" && !anniversaryTemplateFile) {
    setStatus(generateStatus, "Upload an anniversary template, or switch anniversary cards to AI.", "error");
    return;
  }

  const textColor = document.getElementById("textColor").value;
  const daysAhead = document.getElementById("daysAhead").value || 7;
  const aiCount = lastEvents.filter((e) =>
    (e.event_type === "birthday" && birthdayMode === "ai") ||
    (e.event_type === "anniversary" && anniversaryMode === "ai")
  ).length;

  generateBtn.disabled = true;
  let statusMsg = `Generating ${lastEvents.length} card(s)…`;
  if (aiCount > 0) {
    statusMsg += ` AI backgrounds take ~15–30 seconds each (${aiCount} card${aiCount === 1 ? "" : "s"}) — please wait.`;
  }
  setStatus(generateStatus, statusMsg);

  try {
    const form = new FormData();
    form.append("text_color", textColor);
    form.append("days_ahead", daysAhead);
    form.append("birthday_mode", birthdayMode);
    form.append("anniversary_mode", anniversaryMode);
    if (birthdayMode === "template" && birthdayTemplateFile) {
      form.append("template_birthday", birthdayTemplateFile);
    }
    if (anniversaryMode === "template" && anniversaryTemplateFile) {
      form.append("template_anniversary", anniversaryTemplateFile);
    }

    const controller = new AbortController();
    const timeoutMs = Math.max(120000, lastEvents.length * 45000);
    const timer = setTimeout(() => controller.abort(), timeoutMs);

    const res = await fetch(`${API_BASE}/api/generate-all`, {
      method: "POST",
      body: form,
      signal: controller.signal,
    });
    clearTimeout(timer);

    const data = await res.json();
    if (!res.ok) throw new Error(parseErrorDetail(data));

    lastResults = data.results || [];
    renderGallery(lastResults);
    let doneMsg = `${data.count} card(s) ready below.`;
    if (data.errors && data.errors.length) {
      doneMsg += ` ${data.errors.length} failed: ${data.errors.map((e) => e.name).join(", ")}.`;
    }
    if (data.message && data.count === 0) doneMsg = data.message;

    setStatus(generateStatus, doneMsg, data.count > 0 ? "success" : "error");
    if (data.count > 0) {
      show(document.getElementById("panel-gallery"));
      document.getElementById("panel-gallery").scrollIntoView({ behavior: "smooth", block: "start" });
      
      if (!excelHasEmail) {
        show(document.getElementById("emailExcelSection"));
      }
      
      show(document.getElementById("queueStatusSection"));
      refreshQueue();
    }
  } catch (err) {
    const msg = err.name === "AbortError"
      ? "Generation timed out. Try fewer people, use templates instead of AI, or wait and retry."
      : (err.message || "Generation failed. Is the backend running?");
    setStatus(generateStatus, msg, "error");
  } finally {
    generateBtn.disabled = false;
    updateGenerateButton();
  }
});

function renderGallery(results) {
  gallery.innerHTML = "";
  for (const r of results) {
    const card = document.createElement("div");
    card.className = "gallery-card";
    const fullUrl = `${API_BASE}${r.image_url}`;
    const eventDate = r.event_date ? new Date(r.event_date).toLocaleDateString(undefined, { month: "short", day: "numeric" }) : "";
    
    card.innerHTML = `
      <img src="${fullUrl}" alt="${escapeHtml(r.name)} card" loading="lazy" />
      <div class="gallery-card-foot">
        <span class="gallery-card-name">${escapeHtml(r.name)}</span>
        <div class="gallery-card-actions">
          <a href="${fullUrl}" download="${escapeHtml(r.name)}-${r.event_type}.png">Download</a>
          ${!r.queued ? `<button class="btn btn-small btn-queue-email" data-name="${escapeHtml(r.name)}" data-event-type="${r.event_type}" data-event-date="${r.event_date}" data-image-url="${r.image_url}" data-years="${r.years || ''}">📧 Queue Email</button>` : '<span class="queued-badge">✓ Queued</span>'}
        </div>
      </div>
      ${eventDate ? `<div class="gallery-card-meta">${r.event_type === 'birthday' ? 'Birthday' : 'Anniversary'} on ${eventDate}</div>` : ''}
    `;
    gallery.appendChild(card);
  }
  
  document.querySelectorAll('.btn-queue-email').forEach(btn => {
    btn.addEventListener('click', handleQueueEmail);
  });
}

async function handleQueueEmail(e) {
  const btn = e.target;
  const name = btn.dataset.name;
  const eventType = btn.dataset.eventType;
  const eventDate = btn.dataset.eventDate;
  const imageUrl = btn.dataset.imageUrl;
  const years = btn.dataset.years || null;
  
  btn.disabled = true;
  btn.textContent = "⏳ Queuing...";
  
  try {
    const form = new FormData();
    form.append("employee_name", name);
    form.append("event_type", eventType);
    form.append("event_date", eventDate);
    form.append("image_url", imageUrl);
    if (years) form.append("years", years);
    
    const res = await fetch(`${API_BASE}/api/queue-email`, {
      method: "POST",
      body: form,
    });
    const data = await res.json();
    
    if (!res.ok) throw new Error(parseErrorDetail(data));
    
    btn.textContent = "✓ Queued";
    btn.classList.remove("btn-queue-email");
    btn.classList.add("queued-badge");
    btn.disabled = false;
    
    refreshQueue();
  } catch (err) {
    btn.textContent = "❌ Failed";
    btn.disabled = false;
    alert(`Failed to queue email: ${err.message}`);
  }
}

const emailExcelFile = document.getElementById("emailExcelFile");
const emailExcelText = document.getElementById("emailExcelText");
const emailExcelStatus = document.getElementById("emailExcelStatus");

emailExcelFile.addEventListener("change", async () => {
  const file = emailExcelFile.files[0];
  if (!file) return;
  
  emailExcelText.textContent = file.name;
  setStatus(emailExcelStatus, "Uploading email sheet…");
  
  try {
    const form = new FormData();
    form.append("file", file);
    
    const res = await fetch(`${API_BASE}/api/upload-email-excel`, {
      method: "POST",
      body: form,
    });
    const data = await res.json();
    
    if (!res.ok) throw new Error(parseErrorDetail(data));
    
    setStatus(emailExcelStatus, data.message, "success");
    excelHasEmail = true;
    hide(document.getElementById("emailExcelSection"));
  } catch (err) {
    setStatus(emailExcelStatus, err.message, "error");
  }
});

async function refreshQueue() {
  const queueList = document.getElementById("queueList");
  queueList.innerHTML = "<p>Loading queue…</p>";
  
  try {
    const res = await fetch(`${API_BASE}/api/queue`);
    const data = await res.json();
    
    if (!res.ok) throw new Error(parseErrorDetail(data));
    
    if (data.items.length === 0) {
      queueList.innerHTML = "<p>No emails queued yet.</p>";
      return;
    }
    
    queueList.innerHTML = "";
    data.items.forEach(item => {
      const div = document.createElement("div");
      div.className = `queue-item queue-item-${item.status}`;
      const statusIcon = item.status === "sent" ? "✓" : item.status === "failed" ? "❌" : "⏳";
      const statusText = item.status === "sent" ? "Sent" : item.status === "failed" ? "Failed" : "Pending";
      
      const sendDate = new Date(item.send_date);
      const formattedDate = sendDate.toLocaleDateString('en-GB', { day: '2-digit', month: '2-digit', year: 'numeric' });
      const formattedTime = sendDate.toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' });
      
      div.innerHTML = `
        <span class="queue-item-icon">${statusIcon}</span>
        <span class="queue-item-info">
          <strong>${escapeHtml(item.employee_name)}</strong> (${item.event_type})
          <br>
          <small>${escapeHtml(item.email)} · ${formattedDate} ${formattedTime} · ${statusText}</small>
        </span>
      `;
      queueList.appendChild(div);
    });
  } catch (err) {
    queueList.innerHTML = `<p>Error loading queue: ${err.message}</p>`;
  }
}

document.getElementById("refreshQueueBtn").addEventListener("click", refreshQueue);
