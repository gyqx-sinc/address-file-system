# 校平台助手 · 移动版 v3.0

把桌面版「集成处理系统 V2.0」（Tkinter）重构成的**手机端离线应用**：导入校平台导出的 Excel → 按年级筛选 → 逐条填写感悟 → 一键生成 Word 文档。

- **零依赖**：不加载任何 CDN / 第三方库，ZIP、XLSX、DOCX 全部在本地用原生 JS 实现。
- **离线可用**：无后端、无网络请求，学生信息不出手机。
- **为手机设计**：390px 起的大触控布局、底部标签栏、自动保存草稿、深色模式、安全区适配。
- **适合打包 APK**：已提供构建好的安装包与可直接编译的 Android WebView 壳工程。

## 直接安装 APK

安装包：[`dist/校平台助手-v3.0.apk`](dist/校平台助手-v3.0.apk)（173.8 KB，Android 7.0+）

- 包名 `com.sinc.xiaopingtai` · 版本 3.0 · targetSdk 34 · v2/v3 签名
- SHA-256：`AF1F69D9199AAAD4B187488C96C9BC28131ED741C8303A325BF6221083CE5FA9`
- 生成的 Word / zip 保存在 **下载/校平台助手/**
- 已在 Android 11 模拟器上验证：安装 → 启动 → 导入 16 条 → 填写 3 条 → 生成 3 份 Word → 保存到下载目录

| Android 11 实机运行 | 生成完成 |
| --- | --- |
| ![Android 导入](docs/screenshots/android-import.png) | ![Android 生成](docs/screenshots/android-result.png) |

安装：把 APK 传到手机 → 点击安装 → 允许「未知来源」。签名密钥在 `dist/signing/`，升级需使用同一密钥（详见 [APK 打包指南](docs/APK打包指南.md)）。

![导入页](docs/screenshots/import.png)

| 填写 | 统计 |
| --- | --- |
| ![填写页](docs/screenshots/fill.png) | ![统计页](docs/screenshots/stats.png) |

| 我的 | 深色模式 |
| --- | --- |
| ![我的](docs/screenshots/me.png) | ![深色](docs/screenshots/dark.png) |

## 功能对照

| 桌面版 V2.0 | 移动版 v3.0 |
| --- | --- |
| 弹窗输入文件名读取 Excel | 系统文件选择器，支持 `.xlsx` / `.csv`，可拖拽 |
| 高一 / 高二 / 高三 三个窗口 | 顶部年级切换，切换后立即按新年级重算（保留已填内容） |
| 生成「需要的材料.xlsx」 | 应用内清单 + 一键导出材料表 |
| 在 Excel 里手填 content 列 | 应用内逐条填写，自动保存；也可再导入材料表继续填 |
| 依赖模板 `材料.docx` 占位符 | 内置 OOXML 生成，无需模板；可选「带标签 / 纯内容」 |
| 逐个生成 docx 到程序目录 | 生成 docx 并打包 zip 下载 / 系统分享 / 单个下载 |
| 弹窗统计课时 | 独立统计页，分类条形图 + 总时长 |
| 设置背景色、透明度 | 跟随系统深色模式；字号、间距为移动端优化 |
| 打开校平台 / 省平台 / DeepSeek | 「我的」页快捷入口 |
| 读取 machine_id 作为 uuid | 已移除（移动端无此需求） |
| 启动时的免责声明窗口 | 「我的 → 隐私与免责声明」 |

## 快速开始

### 方式一：手机浏览器直接打开（最快，零安装）

1. 把整个 `www` 文件夹（或 `dist/校平台助手-单文件版.html`）传到手机：微信「文件传输助手」、数据线、网盘均可。
2. 用 Chrome / Edge / 夸克等浏览器打开 `index.html`（单文件版直接打开那个 `.html`）。
3. 微信里打不开时，点右上角「…」→「在浏览器打开」。

> 单文件版把所有 CSS/JS 内联进一个 HTML，只有一个文件，最适合发到手机；功能与文件夹版完全一致。

### 方式二：本地预览（电脑）

```powershell
cd www
python -m http.server 8765
# 浏览器打开 http://127.0.0.1:8765
```

Service Worker 只在 `http(s)` 下注册，因此本地/线上访问可离线缓存；`file://` 打开会自动跳过，功能不受影响。

### 方式三：安装成 PWA

需要 HTTPS 托管（GitHub Pages、Netlify Drop、任意静态服务器），手机 Chrome 打开后菜单里会出现「安装应用」。详见 [APK 打包指南](docs/APK打包指南.md)。

## 生成 APK

| 方案 | 说明 |
| --- | --- |
| **已构建 APK** | `dist/校平台助手-v3.0.apk`，可直接安装。 |
| **脚本构建（无需 Gradle）** | `python tools/build_apk.py --sdk C:\AndroidSdk --java-home <JDK>`，使用 aapt2 / javac / d8 / apksigner。 |
| **Android Studio 壳工程** | 源码在 [`android/`](android/README.md)，WebView 加载 `assets/www`，已实现「保存到 下载/校平台助手」与文件选择器。 |
| **HBuilderX 云打包** | 图形界面，无需 Android SDK；需自行处理下载保存（见指南注意事项）。 |
| **PWA** | 不生成 APK，但可安装到桌面、全屏、离线，体验接近原生。 |

完整步骤、签名与常见问题：[docs/APK打包指南.md](docs/APK打包指南.md)

## 目录结构

```
校平台助手/
├─ www/                     # 应用本体（静态站点，可直接托管）
│  ├─ index.html
│  ├─ css/app.css
│  ├─ js/zip.js             # ZIP 读写 + DEFLATE 解压（自研，无依赖）
│  ├─ js/xlsx.js            # XLSX 读取/写入（inlineStr、共享字符串、日期、合并单元格）
│  ├─ js/docx.js            # DOCX 生成（OOXML）
│  ├─ js/data.js            # 年级筛选、课时统计、命名、CSV
│  ├─ js/app.js             # 界面与交互
│  ├─ manifest.webmanifest  # PWA 清单
│  ├─ sw.js                 # 离线缓存
│  └─ icons/
├─ dist/                    # 单文件版等分发产物
├─ android/                 # Android Studio WebView 壳工程（可选）
├─ docs/APK打包指南.md
├─ tools/                   # 图标与单文件构建脚本
└─ tests/                   # 基线、往返测试、CDP 端到端与截图
```

## 开发与测试

```bash
# 1. 与桌面版逐条对比（需要 Node 18+）
node tests/node-test.js

# 2. 用 openpyxl / python-docx 校验生成文件
python tests/validate_outputs.py

# 3. 重新生成 Python 基线
python tests/baseline.py

# 4. 端到端 + 截图（需要本机 Edge，通过 CDP 驱动）
node tests/capture.js
```

测试覆盖：

- 三份真实样例 × 三个年级，共 9 组，与 Python 基线逐条比对（条数、需填校平台数、课时、时间/项目/主题/年段）；
- 生成 xlsx 后可被 openpyxl 打开、可被自身回读；
- 生成 docx 后可被 python-docx 打开，含换行与 `& < >` 转义；
- zip 通过 Python `zipfile.testzip()`，中文文件名正常；
- 浏览器端真实导入 → 填写 → 生成 → 下载全流程（CDP），校验 DOM 计数、下载产物与零控制台错误；
- **Android 真机（模拟器）验证**：APK 安装启动 → 通过 WebView CDP 导入真实 Excel → 填写 → 生成 → 文件落到设备「下载/校平台助手」，再用 python-docx 重新打开校验；`tests/android-e2e.js` 可复现。

## 数据与隐私

- 所有解析、计算、文件生成均在浏览器 / WebView 本地完成，无任何网络请求。
- 草稿保存在 `localStorage`（键 `xptApp.v1`），原始表格矩阵存在 `sessionStorage`（键 `xptMatrix.v1`，仅用于切换年级）。
- 清除方式：「我的 → 清除本机数据」，或清除浏览器站点数据。
- 换手机：先「我的 → 导出材料表」，在新设备导入该 xlsx 即可继续（已填内容会带回）。

## 已知限制

- 不支持旧版 `.xls`，请先另存为 `.xlsx`（与桌面版一致）。
- 课时统计严格解析数字，`每次1` 这类文字不计入（与桌面版一致）。
- 文件下载依赖浏览器的下载能力；微信内置浏览器请先「在浏览器打开」。
- 分享 Word 依赖 Web Share API，桌面浏览器一般不支持，会退化为下载 zip。

## 版本

- v3.0 移动版：由 `集成处理系统.py`（V2.0，1629 行 Tkinter）重构。
- 开发者：By-Sinc_33 · 联系邮箱：gyqx-33@qq.com
- 本工具免费、非商业用途，仅辅助完成校平台填写。
