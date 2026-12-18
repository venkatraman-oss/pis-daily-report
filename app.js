(() => {
  const STORAGE_KEY = "pis_github_config_v1";
  const schema = window.PIS_FORM_SCHEMA || [];

  const formEl = document.getElementById("pisForm");
  const fieldsContainer = document.getElementById("formFields");
  const formAlert = document.getElementById("formAlert");
  const submitBtn = document.getElementById("submitBtn");
  const clearBtn = document.getElementById("clearBtn");

  const setupBanner = document.getElementById("setupBanner");
  const bannerConfigBtn = document.getElementById("bannerConfigBtn");
  const settingsBtn = document.getElementById("settingsBtn");
  const downloadExcelBtn = document.getElementById("downloadExcelBtn");
  const connDot = document.getElementById("connDot");
  const connLabel = document.getElementById("connLabel");

  const settingsModal = document.getElementById("settingsModal");
  const modalBackdrop = document.getElementById("modalBackdrop");
  const closeModalBtn = document.getElementById("closeModalBtn");
  const settingsForm = document.getElementById("settingsForm");
  const testConnBtn = document.getElementById("testConnBtn");
  const settingsAlert = document.getElementById("settingsAlert");

  const cfgOwner = document.getElementById("cfgOwner");
  const cfgRepo = document.getElementById("cfgRepo");
  const cfgBranch = document.getElementById("cfgBranch");
  const cfgToken = document.getElementById("cfgToken");

  const recentSection = document.getElementById("recentSection");
  const recentTableBody = document.querySelector("#recentTable tbody");
  const recentCount = document.getElementById("recentCount");

  const recentEntries = [];

  function slugify(title) {
    return title
      .trim()
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, "_")
      .replace(/^_|_$/g, "");
  }

  function detectRepoFromUrl() {
    const host = window.location.hostname;
    if (host.endsWith(".github.io")) {
      const owner = host.split(".")[0];
      const parts = window.location.pathname.split("/").filter(Boolean);
      const repo = parts.length > 0 ? parts[0] : `${owner}.github.io`;
      return { owner, repo };
    }
    return { owner: "", repo: "" };
  }

  function loadConfig() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) return JSON.parse(raw);
    } catch (_) {}
    const detected = detectRepoFromUrl();
    return {
      owner: detected.owner,
      repo: detected.repo,
      branch: "main",
      token: ""
    };
  }

  function saveConfig(cfg) {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(cfg));
    updateConnectionUI();
  }

  function isConfigured(cfg = loadConfig()) {
    return Boolean(cfg.owner && cfg.repo && cfg.token);
  }

  function updateConnectionUI() {
    const cfg = loadConfig();
    const ok = isConfigured(cfg);
    connDot.className = `dot ${ok ? "dot-on" : "dot-off"}`;
    connLabel.textContent = ok ? `${cfg.owner}/${cfg.repo}` : "Configure GitHub";
    setupBanner.classList.toggle("hidden", ok);
  }

  function showAlert(el, msg, type) {
    el.textContent = msg;
    el.className = `alert alert-${type}`;
    el.classList.remove("hidden");
  }

  function hideAlert(el) {
    el.classList.add("hidden");
  }

  // Searchable combobox for large dropdowns (609+ items)
  function createSearchableCombobox(field, key) {
    const wrap = document.createElement("div");
    wrap.className = "combobox";

    const input = document.createElement("input");
    input.type = "text";
    input.id = `field_${key}`;
    input.name = key;
    input.className = "combobox-input";
    input.autocomplete = "off";
    input.placeholder = `Search ${field.title.trim()} (${field.options.length} options)...`;
    input.dataset.validOptions = "true";

    const list = document.createElement("ul");
    list.className = "combobox-list hidden";

    let activeIndex = -1;
    let filtered = [];

    function renderList(query) {
      const q = query.trim().toLowerCase();
      filtered = q
        ? field.options.filter((o) => o.toLowerCase().includes(q)).slice(0, 80)
        : field.options.slice(0, 80);

      list.innerHTML = "";
      activeIndex = -1;

      if (filtered.length === 0) {
        const empty = document.createElement("li");
        empty.className = "combobox-empty";
        empty.textContent = "No matching option";
        list.appendChild(empty);
      } else {
        filtered.forEach((opt, idx) => {
          const li = document.createElement("li");
          li.className = "combobox-item";
          li.textContent = opt;
          li.addEventListener("mousedown", (e) => {
            e.preventDefault();
            input.value = opt;
            list.classList.add("hidden");
          });
          list.appendChild(li);
        });
      }
      list.classList.remove("hidden");
    }

    input.addEventListener("focus", () => renderList(input.value));
    input.addEventListener("input", () => renderList(input.value));
    input.addEventListener("blur", () => {
      setTimeout(() => list.classList.add("hidden"), 150);
    });
    input.addEventListener("keydown", (e) => {
      const items = list.querySelectorAll(".combobox-item");
      if (!items.length) return;
      if (e.key === "ArrowDown") {
        e.preventDefault();
        activeIndex = Math.min(activeIndex + 1, items.length - 1);
      } else if (e.key === "ArrowUp") {
        e.preventDefault();
        activeIndex = Math.max(activeIndex - 1, 0);
      } else if (e.key === "Enter" && !list.classList.contains("hidden") && activeIndex >= 0) {
        e.preventDefault();
        input.value = items[activeIndex].textContent;
        list.classList.add("hidden");
        return;
      } else {
        return;
      }
      items.forEach((el, i) => el.classList.toggle("active", i === activeIndex));
      if (items[activeIndex]) items[activeIndex].scrollIntoView({ block: "nearest" });
    });

    wrap.appendChild(input);
    wrap.appendChild(list);
    return wrap;
  }

  function renderForm() {
    fieldsContainer.innerHTML = "";
    const today = new Date().toISOString().slice(0, 10);

    schema.forEach((field) => {
      const key = slugify(field.title);
      const wrapper = document.createElement("div");
      wrapper.className = "field";
      wrapper.dataset.fieldKey = key;

      // Full width for choice groups and large searchable dropdowns
      if (field.type === 2 || field.type === 4 || field.options.length > 20) {
        wrapper.classList.add("full");
      }

      const label = document.createElement(field.type === 2 || field.type === 4 ? "span" : "label");
      label.className = "field-label";
      if (label.tagName === "LABEL") label.htmlFor = `field_${key}`;
      label.innerHTML = `${field.title.trim()}${field.required ? ' <span class="req">*</span>' : ""}`;
      wrapper.appendChild(label);

      if (field.type === 9) {
        const input = document.createElement("input");
        input.type = "date";
        input.id = `field_${key}`;
        input.name = key;
        input.value = today;
        wrapper.appendChild(input);
      } else if (field.type === 10) {
        const input = document.createElement("input");
        input.type = "time";
        input.id = `field_${key}`;
        input.name = key;
        wrapper.appendChild(input);
      } else if (field.type === 0) {
        const input = document.createElement("input");
        input.type = "text";
        input.id = `field_${key}`;
        input.name = key;
        input.placeholder = `Enter ${field.title.trim()}`;
        wrapper.appendChild(input);
      } else if (field.type === 3) {
        if (field.options.length > 20) {
          wrapper.appendChild(createSearchableCombobox(field, key));
        } else {
          const select = document.createElement("select");
          select.id = `field_${key}`;
          select.name = key;
          const def = document.createElement("option");
          def.value = "";
          def.textContent = `-- Select ${field.title.trim()} --`;
          select.appendChild(def);
          field.options.forEach((opt) => {
            const o = document.createElement("option");
            o.value = opt;
            o.textContent = opt;
            select.appendChild(o);
          });
          wrapper.appendChild(select);
        }
      } else if (field.type === 2 || field.type === 4) {
        const group = document.createElement("div");
        group.className = "choice-group";
        const inputType = field.type === 2 ? "radio" : "checkbox";
        field.options.forEach((opt, idx) => {
          const lbl = document.createElement("label");
          lbl.className = "choice-item";
          const inp = document.createElement("input");
          inp.type = inputType;
          inp.name = key;
          inp.value = opt;
          inp.id = `field_${key}_${idx}`;
          lbl.appendChild(inp);
          lbl.appendChild(document.createTextNode(opt));
          group.appendChild(lbl);
        });
        wrapper.appendChild(group);
      }

      const err = document.createElement("span");
      err.className = "error-msg";
      wrapper.appendChild(err);
      fieldsContainer.appendChild(wrapper);
    });
  }

  function collectAndValidate() {
    let valid = true;
    const data = {};

    schema.forEach((field) => {
      const key = slugify(field.title);
      const wrapper = fieldsContainer.querySelector(`[data-field-key="${key}"]`);
      const errEl = wrapper.querySelector(".error-msg");
      wrapper.classList.remove("invalid");
      errEl.textContent = "";

      let value = "";

      if (field.type === 2) {
        const checked = wrapper.querySelector(`input[name="${key}"]:checked`);
        value = checked ? checked.value : "";
      } else if (field.type === 4) {
        const checked = Array.from(wrapper.querySelectorAll(`input[name="${key}"]:checked`)).map((el) => el.value);
        value = checked.join(", ");
      } else {
        const el = wrapper.querySelector(`[name="${key}"]`);
        value = el ? el.value.trim() : "";
      }

      if (field.required && !value) {
        valid = false;
        wrapper.classList.add("invalid");
        errEl.textContent = `${field.title.trim()} is required.`;
      } else if (field.type === 3 && field.options.length > 20 && value && !field.options.includes(value)) {
        valid = false;
        wrapper.classList.add("invalid");
        errEl.textContent = `Please select a valid option from the list.`;
      }

      data[field.title.trim()] = value;
    });

    return { valid, data };
  }

  async function dispatchToGitHub(entry) {
    const cfg = loadConfig();
    const url = `https://api.github.com/repos/${encodeURIComponent(cfg.owner)}/${encodeURIComponent(cfg.repo)}/actions/workflows/save-entry.yml/dispatches`;

    const res = await fetch(url, {
      method: "POST",
      headers: {
        Authorization: `Bearer ${cfg.token}`,
        Accept: "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "Content-Type": "application/json"
      },
      body: JSON.stringify({
        ref: cfg.branch || "main",
        inputs: {
          payload: JSON.stringify(entry)
        }
      })
    });

    if (!res.ok) {
      let msg = `GitHub API error (${res.status})`;
      try {
        const body = await res.json();
        if (body.message) msg += `: ${body.message}`;
      } catch (_) {}
      throw new Error(msg);
    }
  }

  function addRecentRow(entry, statusText) {
    recentEntries.unshift({ entry, statusText, time: new Date().toLocaleTimeString() });
    recentSection.classList.remove("hidden");
    recentCount.textContent = String(recentEntries.length);

    recentTableBody.innerHTML = "";
    recentEntries.forEach((item) => {
      const tr = document.createElement("tr");
      tr.innerHTML = `
        <td>${item.time}</td>
        <td>${escapeHtml(item.entry["Date"] || "")}</td>
        <td>${escapeHtml(item.entry["PIS MAC ID"] || "")}</td>
        <td>${escapeHtml(item.entry["PIS Location name"] || "-")}</td>
        <td>${escapeHtml(item.entry["Action Taken"] || "")}</td>
        <td>${escapeHtml(item.statusText)}</td>
      `;
      recentTableBody.appendChild(tr);
    });
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  formEl.addEventListener("submit", async (e) => {
    e.preventDefault();
    hideAlert(formAlert);

    const { valid, data } = collectAndValidate();
    if (!valid) {
      showAlert(formAlert, "Please fill in all required fields correctly.", "error");
      return;
    }

    if (!isConfigured()) {
      showAlert(formAlert, "Please configure your GitHub repository & token first.", "error");
      openSettings();
      return;
    }

    submitBtn.disabled = true;
    submitBtn.querySelector(".btn-text").textContent = "Submitting to GitHub...";

    try {
      await dispatchToGitHub(data);
      showAlert(
        formAlert,
        "Report submitted! GitHub Actions is now appending this entry to data/pis_daily_report.xlsx.",
        "success"
      );
      addRecentRow(data, "Queued in GitHub Actions");
      formEl.reset();
      const dateInput = document.getElementById("field_date");
      if (dateInput) dateInput.value = new Date().toISOString().slice(0, 10);
    } catch (err) {
      showAlert(formAlert, err.message || "Failed to submit report.", "error");
    } finally {
      submitBtn.disabled = false;
      submitBtn.querySelector(".btn-text").textContent = "Submit Report";
    }
  });

  clearBtn.addEventListener("click", () => {
    formEl.reset();
    hideAlert(formAlert);
    fieldsContainer.querySelectorAll(".field").forEach((w) => {
      w.classList.remove("invalid");
      w.querySelector(".error-msg").textContent = "";
    });
    const dateInput = document.getElementById("field_date");
    if (dateInput) dateInput.value = new Date().toISOString().slice(0, 10);
  });

  downloadExcelBtn.addEventListener("click", async () => {
    const cfg = loadConfig();
    if (!cfg.owner || !cfg.repo) {
      openSettings();
      return;
    }
    const branch = cfg.branch || "main";
    const rawUrl = `https://api.github.com/repos/${encodeURIComponent(cfg.owner)}/${encodeURIComponent(cfg.repo)}/contents/data/pis_daily_report.xlsx?ref=${encodeURIComponent(branch)}`;

    try {
      const headers = { Accept: "application/vnd.github.raw+json" };
      if (cfg.token) headers.Authorization = `Bearer ${cfg.token}`;
      const res = await fetch(rawUrl, { headers });
      if (!res.ok) {
        throw new Error(res.status === 404 ? "Excel file not created yet (submit at least one entry first)." : `Download failed (${res.status})`);
      }
      const blob = await res.blob();
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = "pis_daily_report.xlsx";
      a.click();
      URL.revokeObjectURL(a.href);
    } catch (err) {
      showAlert(formAlert, err.message, "error");
    }
  });

  // Settings modal handlers
  function openSettings() {
    const cfg = loadConfig();
    cfgOwner.value = cfg.owner || "";
    cfgRepo.value = cfg.repo || "";
    cfgBranch.value = cfg.branch || "main";
    cfgToken.value = cfg.token || "";
    hideAlert(settingsAlert);
    settingsModal.classList.remove("hidden");
  }

  function closeSettings() {
    settingsModal.classList.add("hidden");
  }

  settingsBtn.addEventListener("click", openSettings);
  bannerConfigBtn.addEventListener("click", openSettings);
  closeModalBtn.addEventListener("click", closeSettings);
  modalBackdrop.addEventListener("click", closeSettings);

  settingsForm.addEventListener("submit", (e) => {
    e.preventDefault();
    saveConfig({
      owner: cfgOwner.value.trim(),
      repo: cfgRepo.value.trim(),
      branch: cfgBranch.value.trim() || "main",
      token: cfgToken.value.trim()
    });
    closeSettings();
  });

  testConnBtn.addEventListener("click", async () => {
    hideAlert(settingsAlert);
    const owner = cfgOwner.value.trim();
    const repo = cfgRepo.value.trim();
    const token = cfgToken.value.trim();
    if (!owner || !repo || !token) {
      showAlert(settingsAlert, "Enter Owner, Repository, and Token first.", "error");
      return;
    }
    try {
      const res = await fetch(`https://api.github.com/repos/${encodeURIComponent(owner)}/${encodeURIComponent(repo)}`, {
        headers: {
          Authorization: `Bearer ${token}`,
          Accept: "application/vnd.github+json"
        }
      });
      if (!res.ok) throw new Error(`Connection failed (${res.status}). Check repo name & token.`);
      const data = await res.json();
      showAlert(settingsAlert, `Connected to ${data.full_name} (${data.private ? "Private" : "Public"}).`, "success");
    } catch (err) {
      showAlert(settingsAlert, err.message, "error");
    }
  });

  renderForm();
  updateConnectionUI();
})();
