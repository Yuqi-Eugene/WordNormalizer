const form = document.getElementById("form");
const submit = document.getElementById("submit");
const result = document.getElementById("result");
const download = document.getElementById("download");
const logBox = document.getElementById("log");

form.addEventListener("submit", async (e) => {
  e.preventDefault();

  const fileInput = document.getElementById("file");
  if (!fileInput.files.length) {
    alert("请先选择文件。");
    return;
  }

  const formData = new FormData();
  formData.append("file", fileInput.files[0]);
  formData.append("replaceEnglishPunctuation", String(document.getElementById("replaceEnglishPunctuation").checked));
  formData.append("officialDocumentFormat", String(document.getElementById("officialDocumentFormat").checked));
  formData.append("punctuationFont", document.getElementById("punctuationFont").value || "auto");
  formData.append("numberFont", document.getElementById("numberFont").value || "Times New Roman");
  formData.append("englishFont", document.getElementById("englishFont").value || "Times New Roman");

  submit.disabled = true;
  submit.textContent = "处理中...";
  result.classList.add("hidden");

  try {
    const res = await fetch("/api/normalize", {
      method: "POST",
      body: formData
    });

    const contentType = res.headers.get("content-type") || "";
    const isJson = contentType.includes("application/json");
    const data = isJson ? await res.json() : null;
    if (!res.ok) {
      const raw = isJson ? "" : await res.text();
      throw new Error((data && data.error) || raw || "处理失败");
    }

    download.href = data.downloadUrl;
    download.download = data.outputFileName || "normalized.docx";
    logBox.textContent = data.log || "";
    result.classList.remove("hidden");
  } catch (err) {
    alert(err.message || "处理失败，请稍后重试。");
  } finally {
    submit.disabled = false;
    submit.textContent = "开始处理";
  }
});
