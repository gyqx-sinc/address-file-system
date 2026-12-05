# 打包与安装指南

本项目是**纯静态离线应用**，本身不依赖服务器。你可以按下面的方式让它跑在手机上，从「浏览器书签」一直到「真正的 .apk」。

| 方案 | 难度 | 需要电脑 | 产物 | 推荐场景 |
| --- | --- | --- | --- | --- |
| 0. 直接安装已构建 APK | ☆ | 否 | `.apk` | 立刻装上用 |
| A. 浏览器直接打开 | ★ | 否 | 网页 | 不想安装 |
| B. 安装 PWA | ★★ | 否（需网址） | 桌面图标 + 全屏 + 离线 | 有静态托管 |
| C. Android Studio / 脚本构建 | ★★★ | 是 | `.apk` | 自己改、自己发 |
| D. HBuilderX 云打包 | ★★ | 是 | `.apk` | 不想装 SDK |

---

## 0. 直接安装已构建的 APK（推荐）

安装包：[`dist/校平台助手-v3.0.apk`](../dist/校平台助手-v3.0.apk)（173.8 KB）

| 项目 | 内容 |
| --- | --- |
| 包名 | `com.sinc.xiaopingtai` |
| 版本 | 3.0（versionCode 1） |
| 系统要求 | Android 7.0（API 24）及以上，targetSdk 34 |
| 签名 | APK Signature Scheme v2 + v3，证书 `CN=XiaoPingTai` |
| SHA-256 | `AF1F69D9199AAAD4B187488C96C9BC28131ED741C8303A325BF6221083CE5FA9` |
| 生成文件位置 | **下载/校平台助手/** |
| 实测 | Android 11（API 30）模拟器：安装、启动、导入 16 条、填写 3 条、生成 3 份 Word、保存到下载目录，全部通过 |

安装步骤：

1. 把 APK 传到手机（微信「文件传输助手」、数据线、网盘均可）。
2. 在文件管理器中点击 APK → 允许「安装未知来源应用」。
3. 打开「校平台助手」；Android 9 及以下首次会请求存储权限，请允许。
4. 生成后到 **下载/校平台助手/** 查看 Word 与 zip。

> 签名密钥在 `dist/signing/xiaopingtai-release.jks`（别名 `xiaopingtai`，密码 `xpt2026`）。**升级必须用同一密钥**，请务必备份；若要上架应用商店，建议换成你自己的密钥重新签名。

如果你想自己编译，见下面的方案 C（脚本或 Android Studio 均可）。

---

## A. 手机浏览器直接打开（0 安装）

1. 把 `www` 整个文件夹，或 `dist/校平台助手-单文件版.html`，传到手机：
   - 微信「文件传输助手」发送给自已 → 在手机上保存；
   - 或用数据线复制到 `Download` 目录。
2. 安卓：打开「文件管理」→ 找到 `index.html`（单文件版则是那个 html）→ 长按 →「打开方式」→ Chrome / Edge。
   - 部分文件管理器会直接用内置预览打开，导致脚本不执行；请务必选浏览器。
3. iPhone：保存到「文件」App → 长按 →「共享」→ 用 Safari 打开。
4. 如果是从微信里点开的，请点右上角「…」→「在浏览器打开」。

**能不能加到桌面？** 可以。Chrome 菜单 →「添加到主屏幕」。`file://` 下通常是一个快捷方式，点击后用浏览器打开，功能与直接打开一致（数据、下载都正常）。

**数据在哪？** 存在当前浏览器的本地存储里；换浏览器或清理站点数据会丢失。重要数据请用「我的 → 导出材料表」备份。

---

## B. 安装为 PWA（有网址时体验最好）

PWA 需要 **HTTPS**（或 localhost）才能注册 Service Worker、出现「安装应用」。三种零成本托管方式：

### B1. GitHub Pages

1. 注册 GitHub，新建仓库（Public）。
2. 把 `www` **里面的内容**（不是 www 文件夹本身）上传到仓库根目录，保证 `index.html` 在根。
3. 仓库 Settings → Pages → Source 选 `Deploy from a branch` → `main` / `(root)` → Save。
4. 等 1~2 分钟，访问 `https://<用户名>.github.io/<仓库名>/`。
5. 手机 Chrome 打开该网址 → 菜单 →「安装应用」/「添加到主屏幕」。

### B2. Netlify Drop

1. 打开 <https://app.netlify.com/drop>。
2. 把 `www` 文件夹拖进去，得到 `https://xxxx.netlify.app`。
3. 手机打开 → Chrome 菜单 →「安装应用」。

### B3. 自有服务器

把 `www` 放到任意静态站点（Nginx / 宝塔 / 对象存储），确保：

- 通过 **HTTPS** 访问；
- `manifest.webmanifest` 返回 `application/manifest+json`；
- `sw.js` 在站点根路径或与 `index.html` 同级（本项目使用相对路径，子目录部署也可）。

安装后可全屏运行、断网可用，图标与启动画面来自 `manifest.webmanifest` 与 `icons/`。

> iOS：Safari 打开 → 分享 →「添加到主屏幕」，同样可全屏离线使用，但没有安装弹窗。

---

## C. Android Studio WebView 壳工程（生成 .apk）

工程在 [`android/`](../android/README.md)，已实现：

- 用 `https://appassets.local` 拦截加载 `assets/www`（保证 `localStorage` 可用）；
- 系统文件选择器导入 Excel；
- `AndroidSaver` JS 接口把生成的 `.xlsx` / `.docx` / `.zip` 保存到 **下载/校平台助手/**；
- 返回键处理、外链跳系统浏览器、竖屏与输入法适配。

### C0. 脚本构建（无需 Gradle / Android Studio）

仓库自带 [`tools/build_apk.py`](../tools/build_apk.py)，用 `aapt2 + javac + d8 + apksigner` 手工打包，已在本机实际验证：

```powershell
python tools/build_apk.py `
  --sdk C:\AndroidSdk `
  --java-home "C:\Program Files\Android\Android Studio\jbr"
```

- `--sdk`：SDK 根目录（需含 `build-tools/34.0.0` 与 `platforms/android-34`，可用 `sdkmanager` 安装）；
- `--java-home`：JDK 17（Android Studio 自带，或独立 JDK）；
- 输出 `dist/校平台助手-v<版本>.apk`；签名缺省用 `dist/signing/xiaopingtai-release.jks`；
- 加 `--debug` 可生成可 WebView 远程调试的测试包（`tests/android-e2e.js` 可复现真机端到端测试）；
- 首次运行会自动生成 RSA 2048 签名密钥（别名 `xiaopingtai`，密码 `xpt2026`）。

### C1. 环境

- Android Studio（Koala 或更新版本，自带 JDK 17）；
- 首次构建需要联网下载 Gradle 与 Android Gradle Plugin；
- SDK：Android 14 (API 34) Platform + Build-Tools。

### C2. 打开工程

**方式一（推荐，最省事）：新建工程再覆盖源码**

1. Android Studio → **New Project** → **Empty Views Activity** → Next：
   - Name：`校平台助手`
   - Package name：`com.sinc.xiaopingtai`
   - Language：`Java`
   - Minimum SDK：`API 24`
2. 等待首次 Gradle 同步完成（会自动生成 Gradle wrapper）。
3. 用本仓库的文件覆盖新工程对应文件：
   | 本仓库 | 覆盖到新工程 |
   | --- | --- |
   | `android/app/src/main/java/com/sinc/xiaopingtai/MainActivity.java` | 同路径，覆盖自动生成的 MainActivity |
   | `android/app/src/main/AndroidManifest.xml` | 同路径 |
   | `android/app/src/main/res/values/themes.xml`、`strings.xml` | 同路径 |
   | `android/app/src/main/res/mipmap-*/ic_launcher.png` | 同路径（5 个 dpi） |
   | `android/app/build.gradle` | 同路径，覆盖后 Sync |
4. 删除新工程模板自带的 `res/layout/activity_main.xml`（本项目不用布局文件）。

**方式二：直接打开 `android/` 目录**

1. Android Studio → Open → 选择 `android/` 目录。
2. 若提示缺少 Gradle wrapper：在项目根目录执行
   `gradle wrapper --gradle-version 8.7`（需本机安装 Gradle），
   或在 Android Studio 的 Gradle 设置中改用本地 Gradle 发行版。
3. 在 `android/local.properties` 写入 SDK 路径（Studio 通常会自动生成）：

   ```properties
   sdk.dir=C\:\\Users\\<你的用户名>\\AppData\\Local\\Android\\Sdk
   ```

### C3. 构建

- 构建前 Gradle 会自动把 `../www` 复制到 `app/src/main/assets/www`（见 `app/build.gradle` 的 `copyWebAssets` 任务），无需手动复制。
- 菜单 **Build → Build Bundle(s) / APK(s) → Build APK(s)**。
- 产物：`android/app/build/outputs/apk/debug/app-debug.apk`。
- 调试版可直接安装（手机需允许「安装未知来源应用」）。

正式发布：

1. **Build → Generate Signed Bundle / APK → APK**；
2. 新建 keystore（保存好，后续升级必须用同一个）；
3. 选择 `release`，构建完成后得到签名 APK；
4. 也可以 `Build → Build APK(s)` 后用 `apksigner` 手动签名。

### C4. 自定义

- 应用名：`app/src/main/res/values/strings.xml` 的 `app_name`；
- 包名：`app/build.gradle` 的 `applicationId` 与 `namespace`、`MainActivity.java` 的 `package`、目录结构；
- 图标：替换 `res/mipmap-*/ic_launcher.png`，或改用自适应图标（`mipmap-anydpi-v26`）；
- 版本号：`versionCode` / `versionName`。

### C5. 注意事项

- 首次运行如提示存储权限（Android 9 及以下），请允许；Android 10+ 使用 MediaStore，无需权限。
- 生成的文件在 **下载/校平台助手/**，可在文件管理器的「下载」里找到。
- 分享按钮在 WebView 中不可用（没有 Web Share API），请用「下载全部（.zip）」，文件会通过壳工程的保存接口落盘。
- 若你修改了 `www`，重新构建即可，无需再复制一遍。

---

## D. HBuilderX 云打包（不装 Android SDK）

适合只想点几下出一个 APK 的情况。

1. 下载 **HBuilderX（App 开发版）**：<https://www.dcloud.io/hbuilderx.html>。
2. 文件 → 新建 → 项目 → 选择 **5+App**（不要选 uni-app），名称随意，创建。
3. 把 `www` 里的 `index.html`、`css/`、`js/`、`icons/`、`manifest.webmanifest` 复制到项目根目录（覆盖模板文件）。
4. 双击项目里的 `manifest.json`：
   - 基础配置：应用名称「校平台助手」、版本 `3.0.0`；
   - 图标配置：选择 `icons/icon-512.png`，自动生成各尺寸；
   - 模块配置：勾选 `Downloader`（下载模块）。
5. 发行 → **原生 App-云打包** → 选择 Android → 使用公共测试证书（或自有证书）→ 打包。
6. 云端构建完成后下载 `.apk`，传到手机安装。

**注意**：5+App 的 WebView 对浏览器 `blob:` 下载的支持不一致，可能出现「点了生成但没有文件」。如果遇到这种情况，请改用 **方案 C**（壳工程已实现原生保存），或在 HBuilderX 中自行接入 `plus.io` / `plus.downloader` 保存文件。功能本身（解析、填写、生成）不受影响。

---

## 签名与安装

- **调试证书**（debug）可直接安装，适合自已用和小范围测试；有效期与设备限制较宽松，但不建议公开分发。
- **正式证书**（release keystore）：一旦丢失无法升级已发布应用，请备份 `.jks` 与密码。
- 安装时提示「未知来源」：在系统设置里允许当前文件管理器 / 浏览器安装应用。
- 卸载应用会删除应用私有数据；如果草稿还没导出材料表，请先备份。

---

## 常见问题

**Q：APK 安装失败 / 提示“解析软件包时出现问题”？**
A：请确认手机是 Android 7.0 及以上，并且 APK 是从文件管理器、Chrome 或数据线正常拷贝的（微信可能改后缀）。当前包使用 v2/v3 签名、targetSdk 34，已在 Android 11 上实测安装并运行。

**Q：生成的 Word 打不开 / 提示损坏？**
A：本项目生成的是标准 OOXML，已通过 python-docx / openpyxl 打开验证，并在 Android 11 上实际导出、重新解析成功。若手机预览器打不开，请用 WPS / Word 打开。

**Q：数据会上传吗？**
A：不会。应用没有任何网络请求，`sw.js` 只缓存本地文件；Excel 解析与 Word 生成全部在本地完成。

**Q：能处理 `.xls` 吗？**
A：不能（与桌面版一致），请先另存为 `.xlsx`。也支持 `.csv`。

**Q：换手机怎么继续填？**
A：「我的 → 导出材料表（备份）」得到 xlsx，在新手机导入这个文件即可，已填感悟会保留。

**Q：可以改学校 / 平台地址吗？**
A：可以，修改 `www/index.html` 中「快捷入口」的链接，以及 `www/js/data.js` 里的年级筛选规则。

---

## 版本

- 应用版本：v3.0（移动版）
- minSdk：24（Android 7.0）· targetSdk：34
- 开发者：By-Sinc_33 · gyqx-33@qq.com
