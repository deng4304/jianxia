const assert = require("node:assert/strict");
const sharp = require("sharp");
process.env.IMAGE_TOKEN = require("node:crypto").randomUUID();
const server = require("./src/index.js");
server.listen(0, "127.0.0.1", async () => {
  try {
    let base = "http://127.0.0.1:" + server.address().port;
    assert.equal((await fetch(base)).status, 200);
    assert.equal(
      (await (await fetch(base + "/api/status")).json()).enabled,
      true,
    );
    let body = await sharp({
      create: { width: 100, height: 50, channels: 3, background: "blue" },
    })
      .png()
      .toBuffer();
    for (let fmt of ["jpeg", "png", "webp"]) {
      const url = base + "/api/image?fmt=" + fmt + "&w=50&q=80";
      assert.equal((await fetch(url, { method: "POST", body })).status, 401);
      let res = await fetch(url, {
        method: "POST",
        body,
        headers: { Authorization: "Bearer " + process.env.IMAGE_TOKEN },
      });
      assert.equal(res.status, 200);
      let meta = await sharp(Buffer.from(await res.arrayBuffer())).metadata();
      assert.deepEqual([meta.format, meta.width, meta.height], [fmt, 50, 25]);
      console.log(process.version, fmt, "ok");
    }
  } finally {
    server.close();
  }
});
