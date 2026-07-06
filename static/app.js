const state = {
  v1: null,
  v2: null,
  reference: null,
};

const qs = (selector) => document.querySelector(selector);

async function requestJson(url, payload) {
  const response = await fetch(url, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  const data = await response.json();
  if (!response.ok || data.error) {
    throw new Error(data.error || `Request failed with status ${response.status}`);
  }
  return data;
}

function coursePayload() {
  return {
    courseName: qs("#course-name").value.trim(),
    level: qs("#study-level").value,
    information: qs("#course-info").value.trim(),
  };
}

function renderReference(reference) {
  qs("#guidance-list").innerHTML = reference.guidance
    .slice(0, 4)
    .map((item) => `<li>${escapeHtml(item)}</li>`)
    .join("");

  qs("#descriptor-list").innerHTML = reference.descriptors
    .map(
      (item) => `
        <div class="descriptor-item">
          <strong>${escapeHtml(item.name)}</strong>
          <span>${escapeHtml(item.text)}</span>
        </div>
      `,
    )
    .join("");

  qs("#resource-list").innerHTML = reference.resources
    .map(
      (item) => `
        <div class="resource-item">
          <strong>${escapeHtml(item.name)}</strong>
          <span>${escapeHtml(item.detail)}</span>
        </div>
      `,
    )
    .join("");
}

function renderStandards(target, standards) {
  const container = qs(target);
  container.classList.remove("empty-state");
  container.innerHTML = standards
    .map(
      (item) => `
        <section class="standard-item">
          <h4>${escapeHtml(item.id)}. ${escapeHtml(item.title)}</h4>
          <p>${escapeHtml(item.statement)}</p>
          <div class="standard-meta">
            <strong>${escapeHtml(item.descriptor)}:</strong> ${escapeHtml(item.rationale)}
          </div>
        </section>
      `,
    )
    .join("");
}

function setBusy(button, label) {
  button.dataset.originalLabel = button.textContent.trim();
  button.textContent = label;
  button.disabled = true;
}

function clearBusy(button) {
  if (button.dataset.originalLabel) {
    button.textContent = button.dataset.originalLabel;
  }
  button.disabled = false;
}

function appendUploadedText(filename, text) {
  const textarea = qs("#course-info");
  const prefix = textarea.value.trim() ? "\n\n" : "";
  textarea.value = `${textarea.value}${prefix}[Uploaded: ${filename}]\n${text}`.trim();
}

async function handleUpload(event) {
  const file = event.target.files[0];
  if (!file) return;

  const status = qs("#upload-status");
  status.textContent = `Reading ${file.name}...`;

  try {
    const formData = new FormData();
    formData.append("file", file);
    const response = await fetch("/api/extract-upload", {
      method: "POST",
      body: formData,
    });
    const data = await response.json();
    if (!response.ok || data.error) {
      throw new Error(data.error || "Upload failed");
    }
    appendUploadedText(data.filename, data.text);
    status.textContent = `${data.filename} added to the information box.`;
  } catch (error) {
    status.textContent = error.message;
  }
}

async function generateV1(event) {
  event.preventDefault();
  const payload = coursePayload();
  const button = event.submitter || qs(".primary-action");
  setBusy(button, "Generating...");

  try {
    state.v1 = await requestJson("/api/generate-v1", payload);
    renderStandards("#v1-output", state.v1.standards);
    qs("#generate-v2").disabled = false;
    qs("#download-v1").disabled = false;
  } catch (error) {
    qs("#v1-output").textContent = error.message;
    qs("#v1-output").classList.add("empty-state");
  } finally {
    clearBusy(button);
  }
}

async function generateV2() {
  if (!state.v1) return;
  const button = qs("#generate-v2");
  setBusy(button, "Refining...");

  const payload = {
    ...coursePayload(),
    v1Standards: state.v1.standards,
    metaKnowledge: qs("#meta-knowledge").value.trim(),
    academicSkill: qs("#academic-skill").value.trim(),
    disciplinaryApplication: qs("#disciplinary-application").value.trim(),
  };

  try {
    state.v2 = await requestJson("/api/generate-v2", payload);
    renderStandards("#v2-output", state.v2.standards);
    qs("#download-v2").disabled = false;
  } catch (error) {
    qs("#v2-output").textContent = error.message;
    qs("#v2-output").classList.add("empty-state");
  } finally {
    clearBusy(button);
  }
}

async function downloadDoc(version) {
  const result = version === "v2" ? state.v2 : state.v1;
  if (!result) return;

  const payload = {
    version,
    courseName: qs("#course-name").value.trim(),
    level: qs("#study-level").value,
    standards: result.standards,
    answers: result.answers || null,
    includeResources: version === "v2",
  };

  const response = await fetch("/api/download", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  if (!response.ok) {
    const data = await response.json().catch(() => ({}));
    throw new Error(data.error || "Download failed");
  }

  const blob = await response.blob();
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  const safeName = (payload.courseName || "competence-standards")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-|-$/g, "");
  anchor.href = url;
  anchor.download = `${safeName || "competence-standards"}-${version}.docx`;
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
  URL.revokeObjectURL(url);
}

function escapeHtml(value) {
  return String(value ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

async function init() {
  const response = await fetch("/api/reference");
  state.reference = await response.json();
  renderReference(state.reference);

  qs("#course-form").addEventListener("submit", generateV1);
  qs("#upload-file").addEventListener("change", handleUpload);
  qs("#generate-v2").addEventListener("click", generateV2);
  qs("#download-v1").addEventListener("click", () => downloadDoc("v1"));
  qs("#download-v2").addEventListener("click", () => downloadDoc("v2"));
}

init();
