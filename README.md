# 简匣 · ESA 文件工具箱

## 直接使用
解压后用 Chrome 或 Edge 打开 dist/index.html。保持同目录的 app.js、ui.css 和许可文件。无需账号、外部 CDN 或后端。静态包只包含 dist 的内容。

## 方案一　ESA 静态站点
将 dist 里的内容放到 Git 仓库根目录（index.html 在根目录）。在阿里云 ESA 的「函数和 Pages」中创建 Pages 项目，导入该仓库，选择静态站点或无框架，安装及构建命令留空，发布目录为仓库根目录（./）。如直接导入完整源码仓库，选择静态模式并将发布目录填为 dist。预览首页，选择「坐标转换」，输入 114,0，默认转换结果应为 500000.000,0.000。不要把完整源码目录作为静态资源发布。

## 方案二　Node 云函数与静态资源
1. 将本源码包解压后的内容提交到私有 Git 仓库，包括 public 和 src，勿提交 node_modules。ESA 函数和 Pages 导入项目，在支持 Region 计算的地域选择 Node 原生应用，Node 20.x，入口 src/index.js，静态目录 public。服务导出 http.Server。前端已构建，安装命令 npm ci --omit=dev --include=optional，构建命令留空。若要重新构建前端，改为 npm ci --include=dev --include=optional 和 npm run build。
2. 使用环境变量 IMAGE_TOKEN 设置随机令牌，建议 32 字节随机值转十六进制。不要写入仓库或前端。使用 HTTPS，确保 /api/* 由云函数处理并绕过缓存、静态回退，建议配置 ESA 访问控制和频率限制。仅将令牌提供给可信使用者。未配置或不足 20 字符时接口关闭。
3. 访问 /api/status。sharp 表示原生模块加载成功，enabled 表示配置生效。两项均为 true 后，选择图片转换 → 上传本站云函数，输入令牌，转换小图并下载检查。若返回 HTML 请核对路由。若 sharp 为 false，请检查构建平台是否安装匹配架构与 libc 的 @img 原生可选依赖，以及打包器是否保留 .node 和 libvips。若平台无法构建该依赖，请用静态版。不能将 Windows 的 node_modules 复制到 Linux 云端。
4. 本地验证可用 npm ci --include=optional、npm test、npm start，访问 http://localhost:3000 。npm test 使用临时令牌，不会为 npm start 设置令牌。可先在 PowerShell 用 $env:IMAGE_TOKEN = [guid]::NewGuid().ToString("N") 设置本地令牌。仅在自己的设备测试，不要对公网直接暴露开发服务。

## 使用范围
- ExcelJS 处理 XLSX，工作表序号从 1 开始。读取单元格文本，导出 JSON、制表符文本，不重新计算公式。粘贴制表符分列数据生成新表，列值保留为字符串。单元格内嵌换行不适合此方式。
- docx 生成标题和段落，Mammoth 提取 DOCX 纯文本，不含 OCR、旧版 DOC 或原版式还原。
- pdf-lib 合并、按页码提取、拆分成 ZIP、旋转和添加页码。请使用未加密 PDF，修改会影响已有电子签名。无法改写原文段落。
- Canvas 或 sharp 处理 JPEG、PNG、WebP，按最大宽度等比缩小，PNG 无损，质量选项仅对有损格式生效。云端上限 8 MiB、输入 2400 万像素，前端默认本地。云端只在内存处理，平台自身的日志与保留策略需另行核对。
- Proj4 预设 EPSG 4326、4490、3857、4546、4547、4548。始终使用经度在前、东坐标在前的顺序。三度带不带带号，请根据实际中央经线选择。WGS84 与 CGCS2000 间未应用地方实测转换参数。Turf 使用球面近似计算简单折线和无孔多边形，不得直接作为法定测绘成果。
- JSZip 支持多文件压缩、按条目下载，解压下载采用文件名，目录层级不保留。Cheerio 接受粘贴的 HTML 与 CSS 选择器，不主动抓取 URL。相对链接保持原值。
- 文件总计不超过 40 MiB，最多 200 个输入文件。ZIP、DOCX、XLSX 按归档声明大小预检，最多 500 个文件、80 MiB 展开容量。预检不能保证抵御恶意压缩包。仅处理可信文件，复杂文档可能耗尽内存。请保留原件。

## 验证
本地 Linux x64 Node 20.20.2 + sharp 0.34.5 测试通过，包含未授权请求拒绝及三种格式输出尺寸检查。两个前端均用 Chromium 进行九类操作测试，覆盖 Excel 和 Word 生成回读、四种 PDF 操作、图片输出、坐标基准点、测距测面、中文名 ZIP 回读和 HTML 提取。未在 ESA 账号中实测。可安装 Python playwright、pymupdf、pillow，运行 python -m playwright install chromium 后运行 python smoke.py。APP_DIR=dist 可改测静态版，CHROME 可指定浏览器路径。

## 参考
https://help.aliyun.com/en/edge-security-acceleration/esa/user-guide/node
https://help.aliyun.com/zh/edge-security-acceleration/esa/user-guide/cloud-function
https://help.aliyun.com/zh/edge-security-acceleration/esa/user-guide/function-usage
