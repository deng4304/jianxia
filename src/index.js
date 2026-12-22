const http = require("node:http");
const { readFile } = require("node:fs/promises");
const path = require("node:path");
let sharp;
try {
  sharp = require("sharp");
  sharp.cache(false);
} catch {
  console.warn("sharp unavailable");
}
const server = http.createServer(async (req, res) => {
  const end = (status, data, type = "text/plain") => {
    res.writeHead(status, {
      "Content-Type": type,
      "Cache-Control": "no-store",
      "X-Content-Type-Options": "nosniff",
    });
    res.end(data);
  };
  try {
    const { pathname, searchParams: s } = new URL(req.url, "http://localhost");
    const token = process.env.IMAGE_TOKEN || "";
    if (["/", "/index.html", "/ui.css", "/app.js"].includes(pathname)) {
      const file = pathname === "/" ? "index.html" : pathname.slice(1);
      return end(
        200,
        await readFile(path.join(__dirname, "../public", file)),
        file.endsWith("js")
          ? "application/javascript"
          : file.endsWith("css")
            ? "text/css"
            : "text/html; charset=utf-8",
      );
    }
    if (pathname === "/api/status")
      return end(
        200,
        JSON.stringify({
          sharp: !!sharp,
          enabled: !!sharp && token.length >= 20,
        }),
        "application/json",
      );
    if (pathname !== "/api/image") return end(404, "Not found");
    if (req.method !== "POST") return end(405, "POST required");
    if (!sharp || token.length < 20) return end(503, "Disabled");
    if (req.headers.authorization !== "Bearer " + token)
      return end(401, "Unauthorized");
    const fmt = s.get("fmt"),
      w = Number(s.get("w")),
      q = Number(s.get("q"));
    if (
      !["jpeg", "webp", "png"].includes(fmt) ||
      !Number.isInteger(w) ||
      w < 1 ||
      w > 8192 ||
      !Number.isInteger(q) ||
      q < 1 ||
      q > 100
    )
      return end(400, "Invalid parameters");
    let size = 0,
      chunks = [];
    for await (let chunk of req) {
      size += chunk.length;
      if (size > 8388608) return end(413, "Too large");
      chunks.push(chunk);
    }
    let bytes = Buffer.concat(chunks);
    if (!(
      (bytes[0] === 255 && bytes[1] === 216) ||
      bytes.readUInt32BE(0) === 0x89504e47 ||
      (bytes.toString("ascii", 0, 4) === "RIFF" &&
        bytes.toString("ascii", 8, 12) === "WEBP")
    ))
      return end(415, "Unsupported image");
    let img = sharp(bytes, { limitInputPixels: 24000000 })
      .rotate()
      .resize({ width: w, withoutEnlargement: true });
    if (fmt === "jpeg") img = img.flatten({ background: "white" });
    return end(
      200,
      await img
        .toFormat(fmt, fmt === "png" ? { compressionLevel: 9 } : { quality: q })
        .toBuffer(),
      "image/" + fmt,
    );
  } catch {
    end(400, "Invalid input");
  }
});
module.exports = server;
if (require.main === module) server.listen(Number(process.env.PORT) || 3000);
