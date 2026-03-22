const form = document.getElementById("generator-form");
const statusText = document.getElementById("status-text");
const resultBox = document.getElementById("result-box");
const submitButton = document.getElementById("submit-button");
const templateSelect = document.getElementById("template");

function setStatus(kind, text) {
  statusText.className = `status ${kind}`;
  statusText.textContent = text;
}

function setResult(text) {
  resultBox.textContent = text;
}

function renderTemplates(templates) {
  templateSelect.innerHTML = "";

  if (!templates.length) {
    const option = document.createElement("option");
    option.value = "";
    option.textContent = "テンプレートがありません";
    templateSelect.append(option);
    templateSelect.disabled = true;
    submitButton.disabled = true;
    setStatus("error", "テンプレート未検出");
    setResult("templates フォルダに .pptx テンプレートを追加してください。");
    return;
  }

  for (const template of templates) {
    const option = document.createElement("option");
    option.value = template.id;
    option.textContent = template.name;
    templateSelect.append(option);
  }

  templateSelect.disabled = false;
  submitButton.disabled = false;
}

async function loadTemplates() {
  try {
    const response = await fetch("/api/templates");
    const data = await response.json();

    if (!response.ok) {
      throw new Error(data.error || "テンプレート一覧の取得に失敗しました。");
    }

    renderTemplates(data.templates || []);
  } catch (error) {
    templateSelect.innerHTML = "";
    const option = document.createElement("option");
    option.value = "";
    option.textContent = "読み込み失敗";
    templateSelect.append(option);
    templateSelect.disabled = true;
    submitButton.disabled = true;
    setStatus("error", "テンプレート取得失敗");
    setResult(error.message || "テンプレート一覧を取得できませんでした。");
  }
}

form.addEventListener("submit", async (event) => {
  event.preventDefault();

  const payload = {
    sheet: document.getElementById("sheet").value.trim(),
    category: document.getElementById("category").value.trim(),
    output_name: document.getElementById("output_name").value.trim(),
    template: templateSelect.value.trim(),
  };

  submitButton.disabled = true;
  setStatus("working", "生成中");
  setResult("PowerPoint を生成しています...");

  try {
    const response = await fetch("/api/generate", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify(payload),
    });

    const data = await response.json();

    if (!response.ok) {
      throw new Error(data.error || "生成に失敗しました。");
    }

    setStatus("success", "生成完了");
    setResult(
      [
        data.message,
        "",
        `出力先: ${data.output_path}`,
        "",
        data.stdout || "",
      ].join("\n").trim()
    );
  } catch (error) {
    setStatus("error", "生成失敗");
    setResult(error.message || "予期しないエラーが発生しました。");
  } finally {
    submitButton.disabled = false;
  }
});

loadTemplates();
