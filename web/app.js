const form = document.getElementById("generator-form");
const statusText = document.getElementById("status-text");
const resultBox = document.getElementById("result-box");
const submitButton = document.getElementById("submit-button");

function setStatus(kind, text) {
  statusText.className = `status ${kind}`;
  statusText.textContent = text;
}

function setResult(text) {
  resultBox.textContent = text;
}

form.addEventListener("submit", async (event) => {
  event.preventDefault();

  const payload = {
    sheet: document.getElementById("sheet").value.trim(),
    category: document.getElementById("category").value.trim(),
    output_name: document.getElementById("output_name").value.trim(),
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
        `保存先: ${data.output_path}`,
        "",
        data.stdout || "",
      ].join("\n").trim()
    );
  } catch (error) {
    setStatus("error", "生成失敗");
    setResult(error.message || "不明なエラーが発生しました。");
  } finally {
    submitButton.disabled = false;
  }
});
