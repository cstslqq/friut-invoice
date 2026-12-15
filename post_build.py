# post_build.py
"""
打包后清理脚本：
1. 删除 PySide6/translations 多语言包（约 20-30MB）
2. 删除 PySide6/opengl32sw.dll 软件渲染库（约 20MB）
3. 尝试删除被误拉进来的无用依赖目录（pymupdf / fitz）
4. 校验 version.json 是否成功进包（v1.1.1 新增）
5. 输出清理前后总大小对比

用法: python post_build.py
"""
import os
import shutil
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
    """校验 version.json 是否成功进包（v1.1.1 新增）"""
    # PyInstaller 6.x: 位于 _internal/version.json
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
    verify_version_json()
    print("👉 下一步：进入 dist/FruitInvoice 目录双击 exe 测试，然后压缩文件夹打包！")


if __name__ == "__main__":
    main()