(() => {
  const TOKEN_KEY = "pis_github_token_v1";
  // Optional: set your Google Apps Script Web App URL here for 100% open-access (no token needed on phones)
  const RELAY_URL = "";
  const DEFAULT_OWNER = "venkatraman-oss";
  const DEFAULT_REPO = "pis-daily-report";
  const DEFAULT_BRANCH = "main";

  const schema = window.PIS_FORM_SCHEMA || [];

  const formEl = document.getElementById("pisForm");
  const fieldsContainer = document.getElementById("formFields");
  const formAlert = document.getElementById("formAlert");
  const submitBtn = document.getElementById("submitBtn");
  const clearBtn = document.getElementById("clearBtn");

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

  function getRepoInfo() {
    const host = window.location.hostname;
    if (host.endsWith(".github.io")) {
      const owner = host.split(".")[0];
      const parts = window.location.pathname.split("/").filter(Boolean);
      const repo = parts.length > 0 ? parts[0] : `${owner}.github.io`;
      return { owner, repo, branch: DEFAULT_BRANCH };
    }
    return { owner: DEFAULT_OWNER, repo: DEFAULT_REPO, branch: DEFAULT_BRANCH };
  }

  function captureTokenFromHash() {
    const hash = window.location.hash || "";
    const match = hash.match(/token=([^&]+)/);
    if (match && match[1]) {
      localStorage.setItem(TOKEN_KEY, decodeURIComponent(match[1]));
      history.replaceState(null, "", window.location.pathname + window.location.search);
    }
  }

  function getToken() {
    return localStorage.getItem(TOKEN_KEY) || "";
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
    input.placeholder = `Tap to search ${field.title.trim()}...`;

    const list = document.createElement("ul");
    list.className = "combobox-list hidden";

    let activeIndex = -1;
    let filtered = [];

    function selectOption(val) {
      input.value = val;
      list.classList.add("hidden");
      if (key === "pis_mac_id" && window.PIS_MAC_TO_LOCATION) {
        const loc = window.PIS_MAC_TO_LOCATION[val.trim()];
        const locInput = document.getElementById("field_pis_location_name");
        if (loc && locInput) {
          locInput.value = loc;
        }
      }
    }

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
        filtered.forEach((opt) => {
          const li = document.createElement("li");
          li.className = "combobox-item";
          li.textContent = opt;
          li.addEventListener("mousedown", (e) => {
            e.preventDefault();
            selectOption(opt);
          });
          li.addEventListener("touchend", (e) => {
            e.preventDefault();
            selectOption(opt);
          });
          list.appendChild(li);
        });
      }
      list.classList.remove("hidden");
    }

    input.addEventListener("focus", () => renderList(input.value));
    input.addEventListener("input", () => {
      renderList(input.value);
      if (key === "pis_mac_id" && window.PIS_MAC_TO_LOCATION) {
        const loc = window.PIS_MAC_TO_LOCATION[input.value.trim()];
        const locInput = document.getElementById("field_pis_location_name");
        if (loc && locInput) locInput.value = loc;
      }
    });
    input.addEventListener("blur", () => {
      setTimeout(() => list.classList.add("hidden"), 180);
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
        selectOption(items[activeIndex].textContent);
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

      if (field.type === 1 || field.type === 2 || field.type === 4 || field.options.length > 20) {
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
      } else if (field.type === 1) {
        const textarea = document.createElement("textarea");
        textarea.id = `field_${key}`;
        textarea.name = key;
        textarea.rows = 3;
        textarea.placeholder = `Enter ${field.title.trim()} (optional)`;
        wrapper.appendChild(textarea);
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
        const inputType = "radio";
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

      if (field.type === 2 || field.type === 4) {
        const checked = wrapper.querySelector(`input[name="${key}"]:checked`);
        value = checked ? checked.value : "";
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
        errEl.textContent = "Please select a valid option from the list.";
      }

      data[field.title.trim()] = value;
    });

    const inTime = data["In Time"] || "";
    const outTime = data["Out Time"] || "";
    if (outTime && !inTime) {
      valid = false;
      const inWrap = fieldsContainer.querySelector('[data-field-key="in_time"]');
      if (inWrap) {
        inWrap.classList.add("invalid");
        inWrap.querySelector(".error-msg").textContent = "Please enter In Time.";
      }
    } else if (inTime && outTime && outTime <= inTime) {
      valid = false;
      const outWrap = fieldsContainer.querySelector('[data-field-key="out_time"]');
      if (outWrap) {
        outWrap.classList.add("invalid");
        outWrap.querySelector(".error-msg").textContent = "Out Time must be greater than In Time.";
      }
    }

    return { valid, data };
  }

  async function dispatchToRelay(entry) {
    const res = await fetch(RELAY_URL, {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify(entry)
    });
    const text = await res.text();
    let parsed = null;
    try { parsed = JSON.parse(text); } catch (_) {}
    if (!res.ok || (parsed && parsed.ok === false)) {
      throw new Error((parsed && parsed.error) || `Submission failed (${res.status})`);
    }
  }

  async function dispatchToGitHub(entry, token) {
    const { owner, repo, branch } = getRepoInfo();
    const url = `https://api.github.com/repos/${encodeURIComponent(owner)}/${encodeURIComponent(repo)}/actions/workflows/save-entry.yml/dispatches`;

    const res = await fetch(url, {
      method: "POST",
      headers: {
        Authorization: `Bearer ${token}`,
        Accept: "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "Content-Type": "application/json"
      },
      body: JSON.stringify({
        ref: branch,
        inputs: {
          payload: JSON.stringify(entry)
        }
      })
    });

    if (!res.ok) {
      if (res.status === 401 || res.status === 403) {
        localStorage.removeItem(TOKEN_KEY);
      }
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
      const firstInvalid = fieldsContainer.querySelector(".field.invalid");
      if (firstInvalid) firstInvalid.scrollIntoView({ behavior: "smooth", block: "center" });
      return;
    }

    let token = "";
    if (!RELAY_URL) {
      token = getToken();
      const tokenBox = document.getElementById("tokenBox");
      const inlineToken = document.getElementById("inlineToken");
      if (!token) {
        const typed = inlineToken ? inlineToken.value.trim() : "";
        if (!typed) {
          if (tokenBox) tokenBox.classList.remove("hidden");
          showAlert(formAlert, "Paste your GitHub access token above once, then tap Submit Report again.", "error");
          if (inlineToken) inlineToken.focus();
          return;
        }
        token = typed;
        localStorage.setItem(TOKEN_KEY, token);
        if (tokenBox) tokenBox.classList.add("hidden");
      }
    }

    submitBtn.disabled = true;
    submitBtn.querySelector(".btn-text").textContent = "Submitting...";

    try {
      if (RELAY_URL) {
        await dispatchToRelay(data);
      } else {
        await dispatchToGitHub(data, token);
      }
      showAlert(formAlert, "Report submitted successfully.", "success");
      addRecentRow(data, "Saved");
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

  captureTokenFromHash();
  renderForm();
})();
