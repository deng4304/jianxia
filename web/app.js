import Excel from "exceljs/dist/exceljs.min.js";
import mammoth from "mammoth/mammoth.browser.min.js";
import { Document, Packer, Paragraph, HeadingLevel } from "docx";
import { PDFDocument, degrees } from "pdf-lib";
import proj from "proj4";
import {
  area,
  length,
  lineString,
  polygon,
  booleanValid,
  kinks,
} from "@turf/turf";
import Zip from "jszip";
import { load } from "cheerio";
import {
  createIcons,
  FileSpreadsheet,
  FileText,
  Files,
  TextSearch,
  Image,
  MapPin,
  Route,
  Archive,
  CodeXml,
  ShieldCheck,
  ArrowRight,
  UploadCloud,
  Download,
  Inbox,
  RotateCcw,
  Layers,
  FolderOpen,
  ChevronRight,
} from "lucide";
const icons = {
  FileSpreadsheet,
  FileText,
  Files,
  TextSearch,
  Image,
  MapPin,
  Route,
  Archive,
  CodeXml,
  ShieldCheck,
  ArrowRight,
  UploadCloud,
  Download,
  Inbox,
  RotateCcw,
  Layers,
  FolderOpen,
  ChevronRight,
};
const $ = (q) => document.querySelector(q),
  v = (id) => $("#" + id).value,
  icon = (id) => '<i data-lucide="' + id + '"></i>',
  paint = () => createIcons({ icons });
const tools = [
  [
    "Excel 表格",
    "file-spreadsheet",
    "读取工作表内容，或将从 Excel 复制的数据生成新表格。",
    "解析表格",
    "生成表格",
  ],
  [
    "Word 生成",
    "file-text",
    "输入标题和正文，按段落排版并导出 DOCX。",
    "生成文档",
  ],
  [
    "PDF 处理",
    "files",
    "按列表顺序合并，提取指定页面，或旋转页面并添加页码。",
    "合并",
    "提取页面",
    "逐页拆分",
    "编辑页面",
  ],
  [
    "Word 提取",
    "text-search",
    "提取 DOCX 中的纯文本，保留段落分隔。",
    "提取文本",
  ],
  [
    "图片转换",
    "image",
    "调整图片尺寸、格式和有损压缩质量。动画仅取静态帧。",
    "压缩与转换",
  ],
  [
    "坐标转换",
    "map-pin",
    "批量转换十进制度或投影平面坐标，输入顺序为经度、纬度或东坐标、北坐标。",
    "批量转换",
  ],
  [
    "空间测量",
    "route",
    "根据 WGS 84 经纬度计算球面距离、周长和面积。仅供估算。",
    "折线测距",
    "多边形面积",
  ],
  [
    "ZIP 压缩包",
    "archive",
    "将多个文件打包，或逐个下载压缩包中的文件。",
    "压缩文件",
    "解压文件",
  ],
  [
    "网页解析",
    "code-xml",
    "粘贴 HTML 源码，按 CSS 选择器提取文字或属性。不会执行网页脚本。",
    "提取内容",
  ],
];
const groups = { 0: "文档工具", 4: "图像与地理", 7: "文件与网页" };
let t = 0,
  m = 0,
  files = [],
  urls = [],
  busy = false;
const field = (id, title, x = "", type = "text") =>
  "<label>" +
  title +
  '<input id="' +
  id +
  '" type="' +
  type +
  '" value="' +
  x +
  '"></label>';
const sel = (id, title, opts) =>
  "<label>" +
  title +
  '<select id="' +
  id +
  '">' +
  opts.map((o) => "<option>" + o + "</option>").join("") +
  "</select></label>";
const box = (title, hint) =>
  "<label>" +
  title +
  '<textarea id="data" placeholder="' +
  hint +
  '"></textarea></label>';
const drop = (ext, multi = false) =>
  '<label class="drop">' +
  icon("upload-cloud") +
  "点击选择或拖入文件<small>" +
  (ext || "任意文件") +
  (multi ? " · 可多选" : " · 单个文件") +
  ' · 合计 ≤ 40 MiB</small><input type="file" hidden id="pick" accept="' +
  ext +
  '" ' +
  (multi ? "multiple" : "") +
  '></label><div id="list"></div>';
const crs = [
  "4326 · WGS 84",
  "4490 · CGCS2000",
  "3857 · Web Mercator",
  "4547 · 中央经线 114°",
  "4546 · 中央经线 111°",
  "4548 · 中央经线 117°",
];
proj.defs("EPSG:4490", "+proj=longlat +ellps=GRS80 +no_defs");
for (let i = 0; i < 3; i++)
  proj.defs(
    "EPSG:" + (4546 + i),
    "+proj=tmerc +lat_0=0 +lon_0=" +
      (111 + 3 * i) +
      " +k=1 +x_0=500000 +y_0=0 +ellps=GRS80 +units=m +no_defs",
  );
const example =
  "112.965844582,27.105420448\n112.965757410,27.106219746\n112.966580000,27.106200000";
function form() {
  switch (t) {
    case 0:
      return m
        ? box(
            "表格数据 · 每行一条，列用制表符分隔",
            "从 Excel 复制单元格后在这里粘贴",
          ) + "<small>首行作为表头，所有值以文本保存，保留前导零。</small>"
        : drop(".xlsx") +
            field("sheet", "工作表序号（从 1 开始）", 1, "number");
    case 1:
      return (
        field("title", "文档标题") + box("正文", "输入正文，换行生成新段落")
      );
    case 2:
      return (
        drop(".pdf", !m) +
        (m === 1 || m === 3
          ? field("pages", "页码范围（如 1,3-5，留空为全部）")
          : "") +
        (m === 3
          ? sel("rotation", "顺时针旋转", ["0°", "90°", "180°", "270°"]) +
            sel("numbering", "添加页码", ["是", "否"])
          : "")
      );
    case 3:
      return drop(".docx");
    case 4:
      return (
        drop(".jpg,.jpeg,.png,.webp") +
        '<div class="row">' +
        sel("fmt", "输出格式", ["webp", "jpeg", "png"]) +
        field("q", "有损质量 1–100", 82, "number") +
        field("w", "最大宽度 px", 1920, "number") +
        "</div>" +
        sel(
          "engine",
          "处理位置",
          STATIC ? ["浏览器本地"] : ["浏览器本地", "上传本站云函数 · sharp"],
        ) +
        '<div id="auth"></div>'
      );
    case 5:
      return (
        sel("from", "源坐标系", crs) +
        sel("to", "目标坐标系", [crs[3], ...crs.filter((x) => x !== crs[3])]) +
        box("坐标对 · 每行一组，逗号或空格分隔", example) +
        "<small>CGCS2000 投影采用三度带，不含带号。未做地方基准改正，不适合测绘放样。</small>"
      );
    case 6:
      return (
        box("经度, 纬度 · 每行一个点，按边界顺序输入", example) +
        "<small>面积计算会自动闭合边界。请勿输入自交多边形。</small>"
      );
    case 7:
      return m ? drop(".zip") : drop("", true);
    case 8:
      return (
        box(
          "HTML 源码",
          "粘贴网页源代码，如 &lt;a href=&quot;/about&quot;&gt;关于&lt;/a&gt;",
        ) +
        field("selector", "CSS 选择器", "a") +
        field("attr", "属性名（留空提取节点文本）", "href")
      );
  }
}
function render() {
  let [title, id, sub, ...modes] = tools[t];
  $("nav").innerHTML = tools
    .map(
      ([name, i], j) =>
        (groups[j] ? "<h4>" + groups[j] + "</h4>" : "") +
        '<button class="' +
        (t === j ? "on" : "") +
        '">' +
        icon(i) +
        name +
        "</button>",
    )
    .join("");
  $("header").innerHTML =
    icon("layers") +
    "工具箱 " +
    icon("chevron-right") +
    title +
    "<span>" +
    icon("shield-check") +
    "默认本地处理</span>";
  $("section").innerHTML =
    "<h1>" +
    title +
    "</h1><p>" +
    sub +
    '</p><div class="grid"><article><div class="tabs">' +
    modes
      .map(
        (n, j) =>
          '<button class="' + (j === m ? "on" : "") + '">' + n + "</button>",
      )
      .join("") +
    "</div>" +
    form() +
    ([5, 6, 8].includes(t) ? '<button id="demo">填入示例</button>' : "") +
    '<div class="action"><button id="reset">' +
    icon("rotate-ccw") +
    '重置</button><button class="go">' +
    modes[m] +
    icon("arrow-right") +
    "</button></div></article><article><h3>" +
    icon("folder-open") +
    '处理结果</h3><output aria-live="polite"></output></article></div><details><summary>数据处理与使用限制</summary>默认在当前浏览器处理。' +
    (STATIC
      ? "本站版本不上传文件。"
      : "仅选择 sharp 时向本站发送图片和访问令牌。") +
    "请只打开可信文件，处理敏感材料前确认站点来源。切换工具会清空本次结果，请及时下载。</details>";
  document.querySelectorAll("nav button").forEach(
    (b, i) =>
      (b.onclick = () => {
        if (!busy && i !== t) {
          t = i;
          m = 0;
          render();
        }
      }),
  );
  document.querySelectorAll(".tabs button").forEach(
    (b, i) =>
      (b.onclick = () => {
        if (!busy && i !== m) {
          m = i;
          render();
        }
      }),
  );
  $("#reset").onclick = () => {
    if (!busy) render();
  };
  if ($("#demo"))
    $("#demo").onclick = () =>
      ($("#data").value =
        t === 8
          ? '<a href="/files">资料</a><a href="/help">帮助</a>'
          : example);
  if ($("#engine"))
    $("#engine").onchange = () =>
      ($("#auth").innerHTML = $("#engine").selectedIndex
        ? field("key", "云函数访问令牌（仅增强版可用）", "", "password") +
          "<small>点击转换即同意上传此图片。静态版请使用本地处理。</small>"
        : "");
  files = [];
  if ($("#pick")) {
    const d = $(".drop");
    $("#pick").onchange = (e) => {
      add([...e.target.files]);
      e.target.value = "";
    };
    d.ondragover = (e) => {
      e.preventDefault();
      d.classList.add("over");
    };
    d.ondragleave = () => d.classList.remove("over");
    d.ondrop = (e) => {
      e.preventDefault();
      d.ondragleave();
      add([...e.dataTransfer.files]);
    };
  }
  clearResult();
  $("output").innerHTML =
    '<div class="empty">' +
    icon("inbox") +
    '等待处理<small style="display:block;margin-top:7px">完成后可在这里预览或下载</small></div>';
  $(".go").onclick = async () => {
    if (busy) return;
    busy = true;
    clearResult();
    $("output").textContent = "正在处理…";
    $(".go").disabled = true;
    try {
      if ($("#pick") && !files.length) throw Error("请先选择文件");
      await run([...files]);
    } catch (e) {
      error(e.message);
    } finally {
      busy = false;
      $(".go").disabled = false;
      paint();
    }
  };
  paint();
}
function clearResult() {
  urls.forEach((x) => URL.revokeObjectURL(x));
  urls = [];
  $("output").replaceChildren();
}
function error(s) {
  clearResult();
  let p = document.createElement("p");
  p.className = "err";
  p.textContent = s;
  $("output").append(p);
}
function add(arr) {
  if (busy) return;
  let next = $("#pick").multiple ? [...files, ...arr] : arr;
  if (
    next.length > 200 ||
    (next.length > 1 && !$("#pick").multiple) ||
    next.reduce((s, f) => s + f.size, 0) > 40 * 1024 ** 2
  )
    return error(
      "文件数量或大小超限，单选限 1 个，多选限 200 个，总计 40 MiB。",
    );
  files = next;
  clearResult();
  $("#list").replaceChildren();
  files.forEach((f, i) => {
    let d = document.createElement("div");
    d.className = "file";
    let s = document.createElement("span");
    s.textContent = f.name + " · " + Math.ceil(f.size / 1024) + " KiB";
    d.append(s);
    for (let [txt, j] of [
      ["↑", i - 1],
      ["↓", i + 1],
      ["×", -1],
    ]) {
      if (txt !== "×" && (j < 0 || j >= files.length)) continue;
      let b = document.createElement("button");
      b.textContent = txt;
      b.onclick = () => {
        if (busy) return;
        let a = [...files];
        a.splice(i, 1);
        if (j >= 0) a.splice(j, 0, f);
        files = [];
        add(a);
      };
      d.append(b);
    }
    $("#list").append(d);
  });
}
function show(msg, preview) {
  clearResult();
  let p = document.createElement("p");
  p.textContent = msg;
  $("output").append(p);
  if (preview != null) {
    let pre = document.createElement("pre");
    pre.textContent =
      preview.slice(0, 6000) + (preview.length > 6000 ? "\n… 预览已截断" : "");
    $("output").append(pre);
  }
}
function save(name, bytes, pic = false) {
  let blob = bytes instanceof Blob ? bytes : new Blob([bytes]);
  let a = document.createElement("a");
  a.download = name;
  a.href = URL.createObjectURL(blob);
  urls.push(a.href);
  a.innerHTML = icon("download");
  a.append(name);
  if (pic) {
    let im = document.createElement("img");
    im.src = a.href;
    $("output").append(im);
  }
  $("output").append(a, document.createElement("br"));
}
function check(ok, msg) {
  if (!ok) throw Error(msg);
}
function integer(id, max) {
  let n = Number(v(id));
  check(
    Number.isInteger(n) && n >= 1 && n <= max,
    "请输入 1 至 " + max + " 的整数",
  );
  return n;
}
async function archive(buf) {
  const z = await Zip.loadAsync(buf),
    entries = Object.values(z.files).filter((x) => !x.dir);
  check(
    entries.length &&
      entries.length <= 500 &&
      entries.reduce((n, x) => n + x._data.uncompressedSize, 0) <=
        80 * 1024 ** 2,
    "压缩内容为空、超过 500 项或解压后超过 80 MiB",
  );
  return entries;
}
async function run(fs) {
  const f = fs[0],
    buf = () => f.arrayBuffer(),
    data = $("#data")?.value || "",
    stem = f?.name.replace(/\.[^.]*$/, "");
  if ($("#data")) check(data.trim(), "请填写内容");
  switch (t) {
    case 0: {
      let wb = new Excel.Workbook();
      if (m) {
        let ws = wb.addWorksheet("数据"),
          rows = data
            .replace(/\n$/, "")
            .split("\n")
            .map((x) => x.split("\t"));
        check(
          rows.length <= 50000 && rows.every((x) => x.length <= 500),
          "最多 50000 行，500 列",
        );
        ws.addRows(rows);
        ws.views = [{ state: "frozen", ySplit: 1 }];
        ws.columns.forEach((c) => (c.width = 20));
        ws.getRow(1).eachCell((c) => {
          c.font = { bold: true, color: { argb: "FFFFFFFF" } };
          c.fill = {
            type: "pattern",
            pattern: "solid",
            fgColor: { argb: "FF137762" },
          };
        });
        let out = await wb.xlsx.writeBuffer();
        show(rows.length + " 行已生成", data);
        save("表格.xlsx", out);
      } else {
        let b = await buf();
        await archive(b);
        await wb.xlsx.load(b);
        let ws = wb.worksheets[integer("sheet", wb.worksheets.length) - 1],
          rows = [];
        check(
          ws.rowCount * ws.columnCount <= 1000000,
          "工作表范围超过 100 万格",
        );
        ws.eachRow((r, i) => {
          rows[i - 1] = Array.from(
            { length: r.cellCount },
            (_, j) => r.getCell(j + 1).text,
          );
        });
        let txt = rows.map((row) => row.join("\t")).join("\n");
        show(
          ws.name +
            " · " +
            ws.rowCount +
            " 行 × " +
            ws.columnCount +
            " 列\n工作表：" +
            wb.worksheets.map((x) => x.name).join("、"),
          txt,
        );
        save(stem + ".json", JSON.stringify(rows, null, 2));
        save(stem + ".txt", "\ufeff" + txt);
      }
      break;
    }
    case 1: {
      let title = v("title").trim(),
        children = data
          .split("\n")
          .map(
            (text) =>
              new Paragraph({ text, spacing: { after: 140, line: 360 } }),
          );
      if (title)
        children.unshift(
          new Paragraph({ text: title, heading: HeadingLevel.TITLE }),
        );
      let out = await Packer.toBlob(new Document({ sections: [{ children }] }));
      show("文档已生成", title + "\n" + data);
      save("文档.docx", out);
      break;
    }
    case 2: {
      let out = await PDFDocument.create();
      if (!m) {
        check(fs.length > 1, "请至少选择两个 PDF");
        for (let file of fs) {
          let pdf = await PDFDocument.load(await file.arrayBuffer());
          for (let p of await out.copyPages(pdf, pdf.getPageIndices()))
            out.addPage(p);
        }
      } else {
        let pdf = await PDFDocument.load(await buf()),
          n = pdf.getPageCount(),
          ids = pdf.getPageIndices();
        if (m === 2) {
          check(n <= 200, "逐页拆分最多 200 页");
          let zip = new Zip();
          for (let id of ids) {
            let part = await PDFDocument.create();
            part.addPage((await part.copyPages(pdf, [id]))[0]);
            zip.file(
              "page-" + String(id + 1).padStart(3, "0") + ".pdf",
              await part.save(),
            );
          }
          let z = await zip.generateAsync({ type: "blob" });
          show(n + " 页已拆分");
          save(stem + ".zip", z);
          return;
        }
        if (v("pages").trim()) {
          ids = [];
          for (let r of v("pages").replaceAll("，", ",").split(",")) {
            check(/^\s*\d+\s*(-\s*\d+)?\s*$/.test(r), "页码格式错误");
            let [a, b = a] = r.split("-").map(Number);
            check(
              a > 0 && a <= b && b <= n && ids.length + b - a < n,
              "页码超出范围或重复，文档共 " + n + " 页",
            );
            for (let i = a; i <= b; i++) ids.push(i - 1);
          }
          check(new Set(ids).size === ids.length, "请勿输入重复页码");
        }
        if (m === 1) {
          for (let p of await out.copyPages(pdf, ids)) out.addPage(p);
        } else {
          out = pdf;
          for (let id of ids) {
            let p = pdf.getPage(id),
              angle =
                (p.getRotation().angle + parseInt(v("rotation")) + 360) % 360;
            p.setRotation(degrees(angle));
            if (v("numbering") === "是") {
              let { width: w, height: h } = p.getSize(),
                [x, y] = {
                  0: [w / 2 - 10, 15],
                  90: [w - 15, h / 2 - 10],
                  180: [w / 2 + 10, h - 15],
                  270: [15, h / 2 + 10],
                }[angle];
              p.drawText(id + 1 + " / " + n, {
                x,
                y,
                size: 10,
                rotate: degrees(angle),
              });
            }
          }
        }
      }
      let bytes = await out.save();
      show("输出共 " + out.getPageCount() + " 页");
      save(["合并", "提取", "", "编辑"][m] + ".pdf", bytes);
      break;
    }
    case 3: {
      let arrayBuffer = await buf();
      await archive(arrayBuffer);
      let { value } = await mammoth.extractRawText({ arrayBuffer });
      show("共 " + value.length + " 个字符", value);
      save(stem + ".txt", "\ufeff" + value);
      break;
    }
    case 4: {
      let fmt = v("fmt"),
        q = integer("q", 100),
        w = integer("w", 8192),
        blob;
      check(
        ["image/png", "image/jpeg", "image/webp"].includes(f.type),
        "仅支持 JPEG、PNG、WebP",
      );
      if ($("#engine").selectedIndex) {
        check(v("key").length >= 20, "请输入至少 20 位的本站令牌");
        check(f.size <= 8 * 1024 ** 2, "云端图片上限 8 MiB");
        let r = await fetch("/api/image?fmt=" + fmt + "&w=" + w + "&q=" + q, {
          method: "POST",
          headers: { Authorization: "Bearer " + v("key") },
          body: f,
          redirect: "error",
        });
        check(
          r.ok && r.headers.get("content-type") === "image/" + fmt,
          "云端转换失败（" + r.status + "），请检查部署、令牌或改用本地处理",
        );
        blob = await r.blob();
      } else {
        let im = await createImageBitmap(f),
          c = document.createElement("canvas");
        c.width = Math.min(im.width, w);
        c.height = Math.max(1, Math.round((im.height * c.width) / im.width));
        check(
          c.width * c.height <= 24000000,
          "输出超过 2400 万像素，请减小宽度",
        );
        let ctx = c.getContext("2d");
        if (fmt === "jpeg") {
          ctx.fillStyle = "white";
          ctx.fillRect(0, 0, c.width, c.height);
        }
        ctx.drawImage(im, 0, 0, c.width, c.height);
        im.close();
        blob = await new Promise((r) => c.toBlob(r, "image/" + fmt, q / 100));
        check(blob?.type === "image/" + fmt, "浏览器不支持该格式或尺寸");
      }
      show(
        (f.size / 1024).toFixed(1) +
          " KiB → " +
          (blob.size / 1024).toFixed(1) +
          " KiB",
      );
      save(stem + "." + fmt, blob, true);
      break;
    }
    case 5:
    case 6: {
      let pts = data
        .trim()
        .split(/\n/)
        .map((row, i) => {
          let p = row
            .trim()
            .split(/\s*[,，]\s*|\s+/)
            .map(Number);
          check(
            !/^[,，]|[,，]$/.test(row.trim()) &&
              p.length === 2 &&
              p.every(Number.isFinite),
            "第 " + (i + 1) + " 行需要两个有效数字",
          );
          return p;
        });
      let src = t === 5 ? v("from").slice(0, 4) : "4326";
      if (["4326", "4490"].includes(src))
        check(
          pts.every(([x, y]) => Math.abs(x) <= 180 && Math.abs(y) <= 90),
          "经纬度超出范围，请核对经纬顺序",
        );
      if (t === 5) {
        let dest = v("to").slice(0, 4),
          digits = ["4326", "4490"].includes(dest) ? 9 : 3;
        let txt = pts
          .map((p) => {
            let r = proj("EPSG:" + src, "EPSG:" + dest, p);
            check(r.every(Number.isFinite), "无效投影，请核对坐标系和范围");
            return r.map((x) => x.toFixed(digits)).join(",");
          })
          .join("\n");
        show(pts.length + " 个点 · EPSG:" + dest, txt);
        save("坐标.csv", "\ufeff" + txt);
      } else {
        check(
          pts.length >= (m ? 3 : 2) && pts.length <= 2000,
          "测距至少 2 点，面积至少 3 点，最多 2000 点",
        );
        if (m && String(pts[0]) !== String(pts.at(-1))) pts.push(pts[0]);
        let geo = m ? polygon([pts]) : lineString(pts),
          meters = length(geo, { units: "meters" }),
          txt = (m ? "周长" : "距离") + " " + meters.toFixed(2) + " m";
        if (m) {
          check(
            booleanValid(geo) && !kinks(geo).features.length && area(geo) > 0,
            "边界自交或面积为零",
          );
          txt +=
            "\n面积 " +
            area(geo).toFixed(2) +
            " m²\n约 " +
            (area(geo) / 10000).toFixed(4) +
            " 公顷 · " +
            (area(geo) * 0.0015).toFixed(3) +
            " 亩";
        }
        show("测量完成", txt);
        geo.properties = {
          length_m: meters,
          ...(m ? { area_m2: area(geo) } : {}),
        };
        save("测量.geojson", JSON.stringify(geo));
      }
      break;
    }
    case 7: {
      if (m) {
        let entries = await archive(await buf());
        show(entries.length + " 个文件 · 点击单独下载");
        for (let e of entries) {
          check(
            !e.unsafeOriginalName?.split(/[\\/]/).includes(".."),
            "路径不安全",
          );
          save(e.name.split(/[\\/]/).pop(), await e.async("blob"));
        }
      } else {
        let z = new Zip();
        check(
          new Set(fs.map((x) => x.name)).size === fs.length,
          "存在同名文件，请重命名后再添加",
        );
        fs.forEach((x) => z.file(x.name, x));
        let b = await z.generateAsync({ type: "blob", compression: "DEFLATE" });
        show(fs.length + " 个文件已打包");
        save("归档.zip", b);
      }
      break;
    }
    case 8: {
      let dom = load(data);
      dom("script,style,template").remove();
      let key = v("attr").trim(),
        items = dom(v("selector"))
          .toArray()
          .map((x) => (key ? dom(x).attr(key) : dom(x).text().trim()))
          .filter((x) => x != null);
      show("提取到 " + items.length + " 条记录", items.join("\n"));
      save("提取.json", JSON.stringify(items, null, 2));
      break;
    }
  }
}
render();
