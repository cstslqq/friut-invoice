# post_build.py
import os
import shutil

def clean_build_output():
    # 目标目录：PyInstaller 生成的核心依赖都在这个文件夹里
    base_dir = os.path.join(os.getcwd(), "dist", "FruitInvoice", "_internal")
    
    if not os.path.exists(base_dir):
        print(f"❌ 未找到目录: {base_dir}")
        print("请确认是否已经成功执行了 pyinstaller build.spec")
        return

    print("🔍 开始扫描并清理无用大文件...")
    saved_size_mb = 0

    # 1. 删除 PySide6 翻译包 (约 20-30MB)
    translations_dir = os.path.join(base_dir, "PySide6", "translations")
    if os.path.exists(translations_dir):
        try:
            # 估算大小
            size = sum(os.path.getsize(os.path.join(translations_dir, f)) for f in os.listdir(translations_dir) if os.path.isfile(os.path.join(translations_dir, f)))
            saved_size_mb += size / (1024 * 1024)
            
            shutil.rmtree(translations_dir)
            print("✅ 已删除 PySide6/translations 多语言包")
        except Exception as e:
            print(f"⚠️ 删除 translations 失败 (可能程序正在运行): {e}")
    else:
        print("ℹ️ 未发现 translations 目录，跳过。")

    # 2. 删除软件 OpenGL 渲染库 (约 20MB)
    opengl_dll = os.path.join(base_dir, "PySide6", "opengl32sw.dll")
    if os.path.exists(opengl_dll):
        try:
            size = os.path.getsize(opengl_dll)
            saved_size_mb += size / (1024 * 1024)
            
            os.remove(opengl_dll)
            print("✅ 已删除 PySide6/opengl32sw.dll 软件渲染库")
        except Exception as e:
            print(f"⚠️ 删除 opengl32sw.dll 失败 (可能程序正在运行): {e}")
    else:
        print("ℹ️ 未发现 opengl32sw.dll，跳过。")

    # 3. 尝试删除某些可能被拉进来的无用依赖 (可选，视打包情况而定)
    # 例如 pymupdf 等
    unwanted_dirs = ["pymupdf", "fitz"]
    for d in unwanted_dirs:
        dir_path = os.path.join(base_dir, d)
        if os.path.exists(dir_path):
            try:
                shutil.rmtree(dir_path)
                print(f"✅ 已删除无用依赖目录: {d}")
            except Exception:
                pass

    print("-" * 40)
    if saved_size_mb > 0:
        print(f"🎉 清理完成！本次共节省了约 {saved_size_mb:.1f} MB 空间。")
    else:
        print("🎉 清理完成，未发现可删除的冗余文件 (可能已经清理过)。")
    print("👉 下一步：进入 dist/FruitInvoice 目录双击 exe 测试，然后压缩文件夹打包！")

if __name__ == "__main__":
    clean_build_output()