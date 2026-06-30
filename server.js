/**
 * Coze 插件 — Word 文档生成 API
 * 端口 3000，POST /api/generate-docx 接收 JSON 返回 base64
 */
const express = require("express");
const { Packer } = require("docx");
const { buildDocument } = require("./lib/builder");

const app = express();
app.use(express.json({ limit: "10mb" }));

// === 健康检查 ===
app.get("/health", (_req, res) => res.json({ status: "ok" }));

// === OpenAPI 规范（供 Coze 读取） ===
app.get("/openapi.yaml", (_req, res) => {
  res.setHeader("Content-Type", "text/yaml; charset=utf-8");
  res.sendFile(require("path").join(__dirname, "coze-docx-plugin.yaml"));
});

// === 核心接口：生成 .docx ===
app.post("/api/generate-docx", async (req, res) => {
  try {
    const doc = await buildDocument(req.body);
    const buffer = await Packer.toBuffer(doc);
    const base64 = buffer.toString("base64");
    const filename = (req.body.filename || req.body.title || "document").replace(/[\\/:*?"<>|]/g, "_");
    res.json({
      success: true,
      file_base64: base64,
      filename: `${filename}.docx`,
      size_bytes: buffer.length,
    });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// === 可选：直接返回 .docx 文件下载 ===
app.post("/api/download-docx", async (req, res) => {
  try {
    const doc = await buildDocument(req.body);
    const buffer = await Packer.toBuffer(doc);
    const filename = (req.body.filename || req.body.title || "document").replace(/[\\/:*?"<>|]/g, "_");
    res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    res.setHeader("Content-Disposition", `attachment; filename*=UTF-8''${encodeURIComponent(filename)}.docx`);
    res.send(buffer);
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`docx-api running on port ${PORT}`));
