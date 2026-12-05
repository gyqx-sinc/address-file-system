# Android WebView 壳工程

把 `../www` 直接打包成 APK 的最小工程（无 AndroidX 依赖、无第三方库）。

- 已构建好的安装包：`../dist/校平台助手-v3.0.apk`
- 不装 Gradle 也能构建：`python tools/build_apk.py --sdk C:\AndroidSdk --java-home <JDK>`

## 特性

- 通过 `https://appassets.local` 拦截加载 `assets/www`，`localStorage`、`sessionStorage` 正常工作；
- 系统文件选择器导入 `.xlsx` / `.csv`；
- `AndroidSaver` JS 桥：把 App 生成的 `.xlsx` / `.docx` / `.zip` 保存到 **下载/校平台助手/**（Android 10+ 用 MediaStore，Android 9- 用公共 Downloads 目录）；
- 返回键：先回退网页历史（可切回上一个标签页），再退出；
- 外链（校平台、省平台、DeepSeek）用系统浏览器打开；
- 竖屏、`adjustResize` 处理键盘。

## 目录

```
android/
├─ settings.gradle
├─ build.gradle
├─ gradle.properties
├─ app/
│  ├─ build.gradle              # copyWebAssets 构建前复制 ../www
│  ├─ proguard-rules.pro
│  └─ src/main/
│     ├─ AndroidManifest.xml
│     ├─ java/com/sinc/xiaopingtai/MainActivity.java
│     └─ res/values/{strings,themes}.xml
│        res/mipmap-*/ic_launcher.png
```

## 构建（最短路径）

> 若 `android/` 中没有 Gradle wrapper，推荐用 Android Studio 新建一个空工程，再把本目录的源码覆盖进去（详见 [打包指南](../docs/APK打包指南.md) 的 C2 方案一）。

1. Android Studio 打开本项目（或新建 Empty Views Activity 后覆盖文件）；
2. 等待 Gradle Sync（首次需联网下载 AGP）；
3. Build → Build APK(s)；
4. 产物：`app/build/outputs/apk/debug/app-debug.apk`。

## 版本

- applicationId：`com.sinc.xiaopingtai`
- minSdk 24 / targetSdk 34 / compileSdk 34
- AGP 8.5.2，Java 17

## 修改前端

改 `../www` 即可；构建时自动复制到 `assets/www`。若只想临时验证，也可手动把 `www` 复制到 `app/src/main/assets/www`。
