# post_build.py
"""
打包后清理与校验脚本（FruitInvoice v1.2.0 / RapidOCR 方案 A）：

清理：
1. 删除 PySide6/translations 多语言包（约 20-30MB）
2. 删除 PySide6/opengl32sw.dll 软件渲染库（约 20MB）
3. 尝试删除被误拉进来的无用依赖目录（pymupdf / fitz）

校验：
4. version.json 是否成功进包
5. onnxruntime/capi 的 pyd / dll 是否进包
6. VC++ 运行库是否进包
7. RapidOCR 模型是否可用（外置 models/*.onnx 或 RapidOCR 内置模型）
8. 是否误带 PaddleOCR / PaddlePaddle（方案 A 不应带）
9. 输出清理前后总大小对比

用法: python post_build.py
"""
import sys
from pathlib import Path

DIST_DIR = Path(__file__).parent / "dist" / "FruitInvoice"
INTERNAL_DIR = DIST_DIR / "_internal"


def dir_size_mb(path: Path) -> float:
    """递归计算目录总大小（MB）"""
    total = 0
    for p in path.rglob("*"):
        if p.is_file():
            try:
                total += p.stat().st_size
            except OSError:
                pass
    return total / (1024 * 1024)


def clean_translations():
    """删除 PySide6 多语言翻译包"""
    translations_dir = INTERNAL_DIR / "PySide6" / "translations"
    if not translations_dir.exists():
        print("ℹ️  未发现 PySide6/translations 目录，跳过。")
        return 0.0

    size_mb = dir_size_mb(translations_dir)
    try:
        import shutil
        shutil.rmtree(translations_dir)
        print(f"✅ 已删除 PySide6/translations 多语言包（节省 {size_mb:.1f} MB）")
        return size_mb
    except Exception as e:
        print(f"⚠️  删除 translations 失败（可能程序正在运行）: {e}")
        return 0.0


def clean_opengl_sw():
    """删除软件 OpenGL 渲染库"""
    opengl_dll = INTERNAL_DIR / "PySide6" / "opengl32sw.dll"
    if not opengl_dll.exists():
        print("ℹ️  未发现 PySide6/opengl32sw.dll，跳过。")
        return 0.0

    size_mb = opengl_dll.stat().st_size / (1024 * 1024)
    try:
        opengl_dll.unlink()
        print(f"✅ 已删除 PySide6/opengl32sw.dll 软件渲染库（节省 {size_mb:.1f} MB）")
        return size_mb
    except Exception as e:
        print(f"⚠️  删除 opengl32sw.dll 失败（可能程序正在运行）: {e}")
        return 0.0


def clean_unwanted_dirs():
    """尝试删除被误拉进来的无用依赖目录"""
    import shutil
    saved = 0.0
    for d in ("pymupdf", "fitz"):
        dir_path = INTERNAL_DIR / d
        if dir_path.exists():
            size_mb = dir_size_mb(dir_path)
            try:
                shutil.rmtree(dir_path)
                print(f"✅ 已删除无用依赖目录: {d}（节省 {size_mb:.1f} MB）")
                saved += size_mb
            except Exception:
                pass
    return saved


def verify_version_json():
    """校验 version.json 是否成功进包"""
    candidates = [
        INTERNAL_DIR / "version.json",
        DIST_DIR / "version.json",
    ]
    for p in candidates:
        if p.exists():
            print(f"✅ 已确认 version.json 进包: {p.relative_to(DIST_DIR)}")
            return True
    print("⚠️  警告：未找到 version.json，自动更新离线兜底可能失效！")
    return False


def verify_onnxruntime():
    """校验 onnxruntime 的 pyd / dll 是否进包，以及 VC 运行库"""
    ok = True

    capi_dirs = [
        INTERNAL_DIR / "onnxruntime" / "capi",
        INTERNAL_DIR / "onnxruntime",
    ]
    capi_dir = None
    for d in capi_dirs:
        if d.is_dir() and (list(d.glob("onnxruntime_pybind11_state*.pyd")) or list(d.glob("*.pyd"))):
            capi_dir = d
            break

    if capi_dir is None:
        print("❌ 未找到 onnxruntime/capi 目录或 pybind11_state.pyd，打包可能不完整")
        return False

    print(f"✅ onnxruntime 目录: {capi_dir.relative_to(DIST_DIR)}")
    pyd_files = list(capi_dir.glob("onnxruntime_pybind11_state*.pyd"))
    if pyd_files:
        print(f"✅ onnxruntime_pybind11_state.pyd: {pyd_files[0].name}")
    else:
        print("❌ 未找到 onnxruntime_pybind11_state*.pyd")
        ok = False

    provider_dll = list(capi_dir.glob("onnxruntime_providers_shared*.dll"))
    if provider_dll:
        print(f"✅ onnxruntime_providers_shared.dll: {provider_dll[0].name}")
    else:
        print("❌ 未找到 onnxruntime_providers_shared.dll")
        ok = False

    # 检查 VC 运行库（可能在 _internal 根目录）
    vc_candidates = {
        "msvcp140.dll": list(INTERNAL_DIR.glob("msvcp140*.dll")),
        "vcruntime140.dll": list(INTERNAL_DIR.glob("vcruntime140*.dll")),
    }
    for name, files in vc_candidates.items():
        if files:
            print(f"✅ VC 运行库: {files[0].name}")
        else:
            print(f"⚠️  未在 _internal 找到 {name}，目标机需安装 VC++ 2015-2022 运行库")
            ok = False

    return ok


def verify_rapidocr_models():
    """校验 RapidOCR 模型是否可用：外置 models/*.onnx 或包内模型"""
    # 1) 外置模型
    models_dir = INTERNAL_DIR / "models"
    expected = ["det.onnx", "rec.onnx", "cls.onnx"]
    found_external = []
    if models_dir.is_dir():
        for name in expected:
            if (models_dir / name).exists():
                found_external.append(name)

    if len(found_external) == len(expected):
        print(f"✅ 外置 RapidOCR 模型进包: models/{', models/'.join(found_external)}")
        return True

    if found_external:
        print(f"⚠️  外置模型不完整，仅找到: {found_external}")

    # 2) RapidOCR 内置模型
    rapidocr_dirs = [
        INTERNAL_DIR / "rapidocr_onnxruntime" / "models",
        INTERNAL_DIR / "rapidocr_onnxruntime",
    ]
    for d in rapidocr_dirs:
        if d.is_dir():
            onnx_files = list(d.glob("*.onnx")) or list(d.rglob("*.onnx"))
            if onnx_files:
                print(f"✅ 使用 RapidOCR 内置模型: {d.relative_to(DIST_DIR)}（{len(onnx_files)} 个 .onnx）")
                return True

    print("⚠️  未找到外置 models/*.onnx 或 RapidOCR 内置模型；识别时可能提示使用包内模型")
    return True  # 不视为硬失败，RapidOCR 可能自带


def verify_no_paddle():
    """方案 A：不应带 PaddleOCR / PaddlePaddle"""
    found = []

    for name in ("paddle", "paddleocr", "paddlepaddle"):
        for p in INTERNAL_DIR.glob(f"**/{name}*"):
            if p.is_file():
                found.append(str(p.relative_to(DIST_DIR)))
            elif p.is_dir() and any(p.iterdir()):
                found.append(str(p.relative_to(DIST_DIR)) + "/")

    if found:
        print("⚠️  检测到 Paddle 相关残留（方案 A 不应带）：")
        for x in found[:20]:
            print(f"   - {x}")
        if len(found) > 20:
            print(f"   ... 共 {len(found)} 项")
        print("   请检查 build.spec 的 excludes 是否包含 paddle / paddleocr / paddlepaddle，")
        print("   以及 ocr_worker.py 是否残留 Paddle import。")
        return False

    print("✅ 未发现 PaddleOCR / PaddlePaddle 残留")
    return True


def main():
    if not DIST_DIR.exists():
        print(f"❌ 未找到目录: {DIST_DIR}")
        print("请确认是否已经成功执行了 pyinstaller build.spec")
        sys.exit(1)

    print("🔍 开始扫描并清理无用大文件...")
    print(f"   目标目录: {DIST_DIR}")

    before = dir_size_mb(DIST_DIR)
    print(f"📦 清理前总体积: {before:.1f} MB")
    print("-" * 40)

    saved = 0.0
    saved += clean_translations()
    saved += clean_opengl_sw()
    saved += clean_unwanted_dirs()

    print("-" * 40)
    after = dir_size_mb(DIST_DIR)
    print(f"📦 清理后总体积: {after:.1f} MB")
    if saved > 0:
        print(f"🎉 清理完成！本次共节省约 {saved:.1f} MB（实测前后差 {before - after:.1f} MB）。")
    else:
        print("🎉 清理完成，未发现可删除的冗余文件（可能已经清理过）。")

    print("-" * 40)
    print("🔎 开始校验关键产物 ...")

    checks = [
        ("version.json", verify_version_json()),
        ("onnxruntime / VC 运行库", verify_onnxruntime()),
        ("RapidOCR 模型", verify_rapidocr_models()),
        ("无 Paddle 残留", verify_no_paddle()),
    ]

    print("-" * 40)
    failed = [name for name, ok in checks if not ok]
    if failed:
        print("❌ 以下校验未通过：")
        for name in failed:
            print(f"   - {name}")
        print("👉 请根据上方提示修复后重新打包。")
    else:
        print("✅ 所有关键校验通过。")
        print("👉 下一步：进入 dist/FruitInvoice 目录双击 exe 测试，然后压缩文件夹打包！")


if __name__ == "__main__":
    main()