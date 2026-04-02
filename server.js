const http = require("http");
const JSZip = require("jszip");
const { parseStringPromise } = require("xml2js");

const PORT = process.env.PORT || 3000;

function extractTextFromXml(xmlObj) {
  const texts = [];

  function walk(node) {
    if (Array.isArray(node)) {
      node.forEach(walk);
    } else if (node && typeof node === "object") {
      if (node["w:t"]) {
        const wt = node["w:t"];
        if (Array.isArray(wt)) {
          wt.forEach((t) => {
            if (typeof t === "string") texts.push(t);
            else if (t && typeof t === "object" && t._) texts.push(t._);
          });
        } else if (typeof wt === "string") {
          texts.push(wt);
        } else if (wt && typeof wt === "object" && wt._) {
          texts.push(wt._);
        }
      }
      Object.values(node).forEach(walk);
    }
  }

  walk(xmlObj);
  return texts.join(" ").replace(/\s+/g, " ").trim();
}

const server = http.createServer(async (req, res) => {
  res.setHeader("Content-Type", "application/json");

  if (req.method === "GET" && req.url === "/health") {
    res.writeHead(200);
    res.end(JSON.stringify({ status: "ok" }));
    return;
  }

  if (req.method !== "POST" || req.url !== "/extract") {
    res.writeHead(404);
    res.end(JSON.stringify({ error: "POST /extract required" }));
    return;
  }

  try {
    const chunks = [];
    for await (const chunk of req) chunks.push(chunk);
    const body = JSON.parse(Buffer.concat(chunks).toString());

    if (!body.file) {
      res.writeHead(400);
      res.end(JSON.stringify({ error: "Missing 'file' field (base64-encoded .docx)" }));
      return;
    }

    const docxBuffer = Buffer.from(body.file, "base64");
    const zip = await JSZip.loadAsync(docxBuffer);

    const xmlEntry = zip.file("word/document.xml");
    if (!xmlEntry) {
      res.writeHead(422);
      res.end(JSON.stringify({ error: "word/document.xml not found in archive" }));
      return;
    }

    const xmlString = await xmlEntry.async("string");
    const parsed = await parseStringPromise(xmlString, { explicitArray: true });
    const text = extractTextFromXml(parsed);

    res.writeHead(200);
    res.end(JSON.stringify({ text }));
  } catch (err) {
    res.writeHead(500);
    res.end(JSON.stringify({ error: err.message }));
  }
});

server.listen(PORT, () => {
  console.log(`docx-extractor listening on port ${PORT}`);
});
