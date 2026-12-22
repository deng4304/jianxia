const fs = require("fs");
for (const dir of ["public", "dist"]) {
  fs.mkdirSync(dir, { recursive: true });
  for (const f of ["index.html", "ui.css"])
    fs.copyFileSync("web/" + f, dir + "/" + f);
  require("esbuild").buildSync({
    entryPoints: ["web/app.js"],
    bundle: true,
    minify: true,
    inject: ["./web/poly.js"],
    define: { STATIC: String(dir === "dist") },
    outfile: dir + "/app.js",
    legalComments: "eof",
  });
}
