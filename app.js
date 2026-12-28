(() => {
  const RELAY_URL = "https://script.google.com/macros/s/AKfycbyW78aTG0QhuFRPwHHw8cdmQ3cFwdVlvmZeMMYFm7f3SR548InGB0Ep7AQ6YAkxWreG7w/exec";
  const DEFAULT_OWNER = "venkatraman-oss";
  const DEFAULT_REPO = "pis-daily-report";
  const DEFAULT_BRANCH = "main";

  const schema = window.PIS_FORM_SCHEMA || [];

  // Reverse lookup map: PIS Location name (normalized) -> PIS MAC ID
  const LOCATION_TO_MAC = {};
  if (window.PIS_MAC_TO_LOCATION) {
    Object.entries(window.PIS_MAC_TO_LOCATION).forEach(([mac, loc]) => {
      const locKey = String(loc || "").trim().toLowerCase();
      if (locKey && !LOCATION_TO_MAC[locKey]) {
        LOCATION_TO_MAC[locKey] = mac.trim();
      }
    });
  }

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

    function syncLinkedField(val) {
      const trimmed = val.trim();
      if (key === "pis_mac_id" && window.PIS_MAC_TO_LOCATION) {
        const loc = window.PIS_MAC_TO_LOCATION[trimmed];
        const locInput = document.getElementById("field_pis_location_name");
        if (loc && locInput) locInput.value = loc;
      } else if (key === "pis_location_name") {
        const mac = LOCATION_TO_MAC[trimmed.toLowerCase()];
        const macInput = document.getElementById("field_pis_mac_id");
        if (mac && macInput) macInput.value = mac;
      }
    }

    function selectOption(val) {
      input.value = val;
      list.classList.add("hidden");
      syncLinkedField(val);
    }

    function renderList(query) {
      const q = query.trim().toLowerCase();
      filtered = q
        ? field.options.filter((o) => o.toLowerCase().includes(q))
        : field.options.slice();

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
          let touchStartY = 0;
          let touchMoved = false;
          li.addEventListener("mousedown", (e) => {
            e.preventDefault();
            selectOption(opt);
          });
          li.addEventListener("touchstart", (e) => {
            touchStartY = e.touches && e.touches[0] ? e.touches[0].clientY : 0;
            touchMoved = false;
          }, { passive: true });
          li.addEventListener("touchmove", (e) => {
            const y = e.touches && e.touches[0] ? e.touches[0].clientY : touchStartY;
            if (Math.abs(y - touchStartY) > 6) touchMoved = true;
          }, { passive: true });
          li.addEventListener("touchend", (e) => {
            if (touchMoved) return;
            e.preventDefault();
            selectOption(opt);
          });
          list.appendChild(li);
        });
      }
      list.classList.remove("hidden");
    }

    // Keep list open while dragging the scrollbar on desktop
    list.addEventListener("mousedown", (e) => {
      if (e.target === list) e.preventDefault();
    });

    input.addEventListener("focus", () => renderList(input.value));
    input.addEventListener("input", () => {
      renderList(input.value);
      syncLinkedField(input.value);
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
        const inputType = field.type === 4 ? "checkbox" : "radio";
        field.options.forEach((opt, idx) => {
          const lbl = document.createElement("label");
          lbl.className = "choice-item";
          const inp = document.createElement("input");
          inp.type = inputType;
          inp.name = key;
          inp.value = opt;
          inp.id = `field_${key}_${idx}`;
          if (key === "check_in") {
            inp.addEventListener("change", () => {
              const inInput = document.getElementById("field_in_time");
              if (inInput && inp.checked) {
                const now = new Date();
                const hh = String(now.getHours()).padStart(2, "0");
                const mm = String(now.getMinutes()).padStart(2, "0");
                inInput.value = `${hh}:${mm}`;
                const inWrap = inInput.closest(".field");
                if (inWrap) {
                  inWrap.classList.remove("invalid");
                  const inErr = inWrap.querySelector(".error-msg");
                  if (inErr) inErr.textContent = "";
                }
              }
            });
          }
          if (key === "pis_call_status") {
            inp.addEventListener("change", () => {
              const outInput = document.getElementById("field_out_time");
              if (outInput && inp.checked) {
                const now = new Date();
                const hh = String(now.getHours()).padStart(2, "0");
                const mm = String(now.getMinutes()).padStart(2, "0");
                outInput.value = `${hh}:${mm}`;
                const outWrap = outInput.closest(".field");
                if (outWrap) {
                  outWrap.classList.remove("invalid");
                  const outErr = outWrap.querySelector(".error-msg");
                  if (outErr) outErr.textContent = "";
                }
              }
            });
          }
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
        const checked = Array.from(wrapper.querySelectorAll(`input[name="${key}"]:checked`));
        value = checked.map((el) => el.value).join(", ");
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

    submitBtn.disabled = true;
    submitBtn.querySelector(".btn-text").textContent = "Submitting...";

    try {
      await dispatchToRelay(data);
      showAlert(formAlert, "Report submitted successfully.", "success");
      addRecentRow(data, "Saved");
      formEl.reset();
      const dateInput = document.getElementById("field_date");
      if (dateInput) dateInput.value = new Date().toISOString().slice(0, 10);
    } catch (err) {
      showAlert(formAlert, err.message || "Failed to submit report.", "error");
    } finally {
      submitBtn.disabled = false;
      submitBtn.querySelector(".btn-text").textContent = "SUBMIT REPORT";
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

  function getTodayIST() {
    const now = new Date();
    const istMs = now.getTime() + (now.getTimezoneOffset() + 330) * 60000;
    return new Date(istMs).toISOString().slice(0, 10);
  }

  function csvEscape(val) {
    const s = String(val ?? "");
    if (/[",\r\n]/.test(s)) {
      return `"${s.replace(/"/g, '""')}"`;
    }
    return s;
  }

  function initExportBar() {
    const exportDate = document.getElementById("exportDate");
    const exportEngineer = document.getElementById("exportEngineer");
    const exportBtn = document.getElementById("exportCsvBtn");
    const exportAlert = document.getElementById("exportAlert");
    if (!exportDate || !exportEngineer || !exportBtn || !exportAlert) return;

    exportDate.value = getTodayIST();

    const engField = schema.find((f) => slugify(f.title) === "engineer_names" || slugify(f.title) === "team");
    if (engField && Array.isArray(engField.options)) {
      engField.options.forEach((name) => {
        const opt = document.createElement("option");
        opt.value = name;
        opt.textContent = name;
        exportEngineer.appendChild(opt);
      });
    }

    exportBtn.addEventListener("click", async () => {
      hideAlert(exportAlert);
      const dateStr = (exportDate.value || "").trim();
      const selectedEng = exportEngineer.value || "__ALL__";

      if (!window.XLSX) {
        showAlert(exportAlert, "Excel reader failed to load. Please refresh the page and try again.", "error");
        return;
      }

      const { owner, repo, branch } = getRepoInfo();
      const fileUrl = `https://raw.githubusercontent.com/${encodeURIComponent(owner)}/${encodeURIComponent(repo)}/${encodeURIComponent(branch)}/data/pis_daily_report.xlsx?t=${Date.now()}`;

      exportBtn.disabled = true;
      exportBtn.querySelector("span").textContent = "EXPORTING...";

      try {
        const res = await fetch(fileUrl, { cache: "no-store" });
        if (res.status === 404) {
          throw new Error("Master report file (data/pis_daily_report.xlsx) not generated yet. Submit one entry and try again.");
        }
        if (!res.ok) {
          throw new Error(`Failed to fetch report (HTTP ${res.status}).`);
        }

        const buf = await res.arrayBuffer();
        const wb = window.XLSX.read(buf, { type: "array" });
        const sheetName = wb.SheetNames[0];
        if (!sheetName) throw new Error("Master report file is empty.");

        const rows = window.XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: "" });
        if (rows.length < 2) {
          throw new Error("No entries recorded yet.");
        }

        const headers = rows[0].map((h) => String(h || "").trim());
        const dataRows = rows.slice(1).filter((r) => r.some((cell) => String(cell ?? "").trim() !== ""));

        let filtered = dataRows;
        if (dateStr) {
          const dateColIdx = headers.findIndex((h) => h.toLowerCase() === "date");
          if (dateColIdx !== -1) {
            filtered = filtered.filter((r) => String(r[dateColIdx] || "").trim() === dateStr);
          }
        }
        if (selectedEng !== "__ALL__") {
          const engColIdx = headers.findIndex((h) => {
            const low = h.toLowerCase();
            return low === "engineer names" || low === "team";
          });
          if (engColIdx === -1) {
            throw new Error("Could not find 'Engineer Names' column in the report.");
          }
          const target = selectedEng.trim().toLowerCase();
          filtered = filtered.filter((r) => {
            const cell = String(r[engColIdx] || "").toLowerCase();
            const names = cell.split(",").map((s) => s.trim()).filter(Boolean);
            return names.includes(target);
          });
        }

        if (filtered.length === 0) {
          const who = selectedEng === "__ALL__" ? "any engineer" : selectedEng;
          throw new Error(dateStr ? `No entries found for ${who} on ${dateStr}.` : `No entries found for ${who}.`);
        }

        const csvLines = [headers.map(csvEscape).join(",")];
        filtered.forEach((r) => {
          const padded = headers.map((_, idx) => csvEscape(r[idx] ?? ""));
          csvLines.push(padded.join(","));
        });

        const blob = new Blob(["\uFEFF" + csvLines.join("\r\n")], { type: "text/csv;charset=utf-8;" });
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        const safeName = selectedEng === "__ALL__" ? "All_Engineers" : selectedEng.replace(/[^a-zA-Z0-9]+/g, "_").replace(/^_|_$/g, "");
        const dateSuffix = dateStr || "All_Dates";
        a.href = url;
        a.download = `PIS_Report_${safeName}_${dateSuffix}.csv`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);

        const whoLabel = selectedEng === "__ALL__" ? "All Engineers" : selectedEng;
        const whenLabel = dateStr || "All Dates";
        showAlert(exportAlert, `Downloaded ${filtered.length} entr${filtered.length === 1 ? "y" : "ies"} for ${whoLabel} (${whenLabel}).`, "success");
      } catch (err) {
        showAlert(exportAlert, err.message || "Failed to export CSV.", "error");
      } finally {
        exportBtn.disabled = false;
        exportBtn.querySelector("span").textContent = "EXPORT CSV";
      }
    });
  }

  initExportBar();
  renderForm();
})();
