#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_apk.py —— 不依赖 Gradle / Android Studio 的 APK 构建脚本

流程：aapt2 编译资源 -> aapt2 link -> javac -> d8 -> 加 classes.dex
      -> zipalign -> keytool 生成密钥 -> apksigner 签名与校验

依赖：
  * JDK 17（javac / keytool / java）
  * Android build-tools（aapt2、zipalign、lib/d8.jar、lib/apksigner.jar）
  * Android platform android.jar（API 34）

示例：
  python tools/build_apk.py --sdk .build/sdk --java-home "D:/python tool/PyCharm 2023.3.5/jbr"
  python tools/build_apk.py --version-name 3.0.1 --version-code 2
"""
import argparse
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
MAIN = ROOT / "android" / "app" / "src" / "main"
WWW = ROOT / "www"
DIST = ROOT / "dist"
DEFAULT_PKG = "com.sinc.xiaopingtai"

JAVA_HOME_CANDIDATES = [
    r"C:\Program Files\Android\Android Studio\jbr",
    r"D:\Program Files\Android\Android Studio\jbr",
    r"D:\python tool\PyCharm 2023.3.5\jbr",
    r"C:\Program Files\Java\jdk-17",
    r"D:\Java\jdk-17",
]


def log(message):
    print(message, flush=True)


def run(cmd, cwd=None, env=None, allow_fail=False):
    log("> " + " ".join(str(part) for part in cmd))
    result = subprocess.run(
        [str(part) for part in cmd], cwd=str(cwd) if cwd else None, env=env,
        stdout=subprocess.PIPE, stderr=subprocess.STDOUT
    )
    output = result.stdout.decode("utf-8", "replace").strip()
    if output:
        print(output[-4000:], flush=True)
    if result.returncode != 0 and not allow_fail:
        raise SystemExit("命令失败（%d）：%s" % (result.returncode, cmd[0]))
    return result.returncode


def find_java_home(explicit):
    candidates = []
    if explicit:
        candidates.append(explicit)
    if os.environ.get("JAVA_HOME"):
        candidates.append(os.environ["JAVA_HOME"])
    candidates.extend(JAVA_HOME_CANDIDATES)
    for candidate in candidates:
        path = Path(candidate)
        if (path / "bin" / "javac.exe").exists() or (path / "bin" / "javac").exists():
            return path
    javac = shutil.which("javac")
    if javac:
        return Path(javac).resolve().parent.parent
    raise SystemExit("没有找到 JDK。请用 --java-home 指定包含 bin/javac 的目录。")


def find_android_sdk(explicit):
    roots = []
    if explicit:
        roots.append(explicit)
    for name in ("ANDROID_HOME", "ANDROID_SDK_ROOT"):
        if os.environ.get(name):
            roots.append(os.environ[name])
    roots.append(str(ROOT / ".build" / "sdk"))

    for root in roots:
        root_path = Path(root)
        if not root_path.exists():
            continue
        build_tools_dir = root_path / "build-tools"
        build_tools = None
        if build_tools_dir.exists():
            for candidate in sorted(build_tools_dir.iterdir(), reverse=True):
                if (candidate / "aapt2.exe").exists() or (candidate / "aapt2").exists():
                    build_tools = candidate
                    break
        platform = None
        for pattern in ("platforms/android-3*", "platform/android-34", "platform/android-3*"):
            matches = sorted(root_path.glob(pattern), reverse=True)
            for candidate in matches:
                if (candidate / "android.jar").exists():
                    platform = candidate
                    break
            if platform:
                break
        if build_tools and platform:
            return build_tools, platform
    raise SystemExit(
        "没有找到 Android SDK（build-tools + platform）。\n"
        "请用 --sdk 指定 SDK 根目录，或用 --build-tools/--platform 单独指定。"
    )


def ensure_package(manifest_text, package_name):
    if re.search(r'\bpackage\s*=', manifest_text):
        return manifest_text
    return re.sub(
        r"<manifest\b",
        '<manifest package="%s"' % package_name,
        manifest_text,
        count=1,
    )


def mark_debuggable(manifest_text):
    if re.search(r'android:debuggable\s*=', manifest_text):
        return manifest_text
    return re.sub(r"<application\b", '<application android:debuggable="true"', manifest_text, count=1)


def add_dex(apk_path, dex_path, output_path):
    with zipfile.ZipFile(apk_path) as source:
        with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as target:
            for item in source.infolist():
                target.writestr(item, source.read(item.filename))
            target.write(dex_path, "classes.dex")


def make_keystore(keytool, path, alias, store_pass, key_pass):
    path.parent.mkdir(parents=True, exist_ok=True)
    run([
        keytool, "-genkeypair", "-keystore", path, "-storetype", "PKCS12",
        "-alias", alias, "-keyalg", "RSA", "-keysize", "2048", "-validity", "10000",
        "-storepass", store_pass, "-keypass", key_pass,
        "-dname", "CN=XiaoPingTai, OU=Mobile, O=Sinc, L=Fuzhou, ST=Fujian, C=CN",
    ])


def main():
    parser = argparse.ArgumentParser(description="构建校平台助手 APK（无需 Gradle）")
    parser.add_argument("--sdk", help="Android SDK 根目录")
    parser.add_argument("--build-tools", help="build-tools 目录（含 aapt2）")
    parser.add_argument("--platform", help="platform 目录（含 android.jar）")
    parser.add_argument("--java-home", help="JDK 目录")
    parser.add_argument("--package", default=DEFAULT_PKG)
    parser.add_argument("--version-name", default="3.0")
    parser.add_argument("--version-code", default="1")
    parser.add_argument("--min-sdk", default="24")
    parser.add_argument("--target-sdk", default="34")
    parser.add_argument("--output", default=None, help="输出 APK 路径")
    parser.add_argument("--keystore", default=None, help="已有签名密钥；缺省自动创建")
    parser.add_argument("--alias", default="xiaopingtai")
    parser.add_argument("--store-pass", default="xpt2026")
    parser.add_argument("--key-pass", default="xpt2026")
    parser.add_argument("--debug", action="store_true", help="生成 debuggable 包（可 WebView 远程调试）")
    parser.add_argument("--keep-temp", action="store_true")
    args = parser.parse_args()

    java_home = find_java_home(args.java_home)
    if args.build_tools and args.platform:
        build_tools = Path(args.build_tools)
        platform = Path(args.platform)
    else:
        build_tools, platform = find_android_sdk(args.sdk)
    android_jar = platform / "android.jar"
    java = java_home / "bin" / ("java.exe" if os.name == "nt" else "java")
    javac = java_home / "bin" / ("javac.exe" if os.name == "nt" else "javac")
    keytool = java_home / "bin" / ("keytool.exe" if os.name == "nt" else "keytool")

    log("JDK      : %s" % java_home)
    log("build-tools: %s" % build_tools)
    log("platform : %s" % platform)

    output = Path(args.output) if args.output else (
        DIST / ("校平台助手-v%s%s.apk" % (args.version_name, "-debug" if args.debug else ""))
    )
    keystore = Path(args.keystore) if args.keystore else (DIST / "signing" / "xiaopingtai-release.jks")

    temp = Path(tempfile.mkdtemp(prefix="xpt-apk-"))
    tools = temp / "tools"
    app = temp / "app"
    out = temp / "out"
    classes = temp / "classes"
    dex_dir = temp / "dex"
    for folder in (tools, out, classes, dex_dir):
        folder.mkdir(parents=True, exist_ok=True)

    try:
        # SDK 工具复制到纯英文临时目录：aapt2 无法从含中文的路径启动
        for name in ("aapt2.exe", "aapt2", "zipalign.exe", "zipalign"):
            source = build_tools / name
            if source.exists():
                shutil.copy2(source, tools / name)
        for name in ("d8.jar", "apksigner.jar"):
            shutil.copy2(build_tools / "lib" / name, tools / name)
        shutil.copy2(android_jar, temp / "android.jar")

        # 源码与资源
        shutil.copytree(MAIN / "res", app / "res")
        shutil.copytree(MAIN / "java", app / "java")
        shutil.copytree(WWW, app / "assets" / "www")
        manifest = ensure_package((MAIN / "AndroidManifest.xml").read_text(encoding="utf-8"), args.package)
        if args.debug:
            manifest = mark_debuggable(manifest)
        (app / "AndroidManifest.xml").write_text(manifest, encoding="utf-8")

        aapt2 = tools / ("aapt2.exe" if os.name == "nt" else "aapt2")
        zipalign = tools / ("zipalign.exe" if os.name == "nt" else "zipalign")

        log("\n[1/6] 编译资源")
        run([aapt2, "compile", "--dir", app / "res", "-o", out / "res.zip"])

        log("\n[2/6] 链接资源与 assets")
        run([
            aapt2, "link", "-o", out / "app-unsigned.apk", "-I", temp / "android.jar",
            "--manifest", app / "AndroidManifest.xml", "-R", out / "res.zip",
            "-A", app / "assets", "--min-sdk-version", args.min_sdk,
            "--target-sdk-version", args.target_sdk, "--version-code", args.version_code,
            "--version-name", args.version_name, "--auto-add-overlay",
        ])

        log("\n[3/6] 编译 Java")
        sources = sorted(str(p) for p in (app / "java").rglob("*.java"))
        run([
            javac, "-encoding", "UTF-8", "-source", "8", "-target", "8", "-Xlint:-options",
            "-cp", temp / "android.jar", "-d", classes, *sources,
        ])

        log("\n[4/6] 转换为 classes.dex")
        class_files = sorted(str(p) for p in classes.rglob("*.class"))
        run([
            java, "-cp", tools / "d8.jar", "com.android.tools.r8.D8",
            "--min-api", args.min_sdk, "--lib", temp / "android.jar",
            "--output", dex_dir, *class_files,
        ])
        add_dex(out / "app-unsigned.apk", dex_dir / "classes.dex", out / "app-with-dex.apk")

        log("\n[5/6] 对齐")
        run([zipalign, "-p", "-f", "4", out / "app-with-dex.apk", out / "app-aligned.apk"])

        log("\n[6/6] 签名")
        if not keystore.exists():
            log("创建签名密钥：%s" % keystore)
            make_keystore(keytool, keystore, args.alias, args.store_pass, args.key_pass)
        output.parent.mkdir(parents=True, exist_ok=True)
        run([
            java, "-jar", tools / "apksigner.jar", "sign",
            "--ks", keystore, "--ks-key-alias", args.alias,
            "--ks-pass", "pass:" + args.store_pass, "--key-pass", "pass:" + args.key_pass,
            "--v1-signing-enabled", "true", "--v2-signing-enabled", "true", "--v3-signing-enabled", "true",
            "--out", output, out / "app-aligned.apk",
        ])
        run([java, "-jar", tools / "apksigner.jar", "verify", "--verbose", "--print-certs", output])

        # 备份密钥到 dist/signing
        if keystore.parent != (DIST / "signing"):
            (DIST / "signing").mkdir(parents=True, exist_ok=True)
            shutil.copy2(keystore, DIST / "signing" / "xiaopingtai-release.jks")
            keystore = DIST / "signing" / "xiaopingtai-release.jks"

        size = output.stat().st_size
        log("\n构建完成：%s（%.1f KB）" % (output, size / 1024))
        log("签名密钥：%s  别名：%s  密码：%s" % (keystore, args.alias, args.store_pass))
        log("安装：把 APK 传到手机，允许「安装未知来源应用」即可。")
    finally:
        if args.keep_temp:
            log("临时目录保留：%s" % temp)
        else:
            shutil.rmtree(temp, ignore_errors=True)


if __name__ == "__main__":
    main()
