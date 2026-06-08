#!/usr/bin/env python3
"""
MarkItDown Converter 打包脚本
使用 uv 环境进行打包
"""

import os
import sys
import shutil
import subprocess
from pathlib import Path

def get_uv_python():
    """获取 uv 虚拟环境中的 Python 路径"""
    # 尝试几种可能的路径
    possible_paths = [
        Path(".venv") / "bin" / "python",
        Path(".venv") / "Scripts" / "python.exe",
        Path("venv") / "bin" / "python",
        Path("venv") / "Scripts" / "python.exe",
    ]
    
    for path in possible_paths:
        if path.exists():
            return str(path)
    
    # 如果没找到，使用当前 Python
    return sys.executable

def main():
    """主函数"""
    print("=" * 50)
    print("使用 uv 环境打包 MarkItDown Converter")
    print("=" * 50)
    
    # 获取 uv 环境中的 Python
    uv_python = get_uv_python()
    print(f"使用 Python: {uv_python}")
    
    # 确保在虚拟环境中安装了 PyInstaller
    print("\n检查 PyInstaller...")
    try:
        subprocess.run([uv_python, "-c", "import PyInstaller"], check=True)
        print("OK PyInstaller 已安装")
    except:
        print("正在安装 PyInstaller...")
        # 使用 uv pip 安装，因为 uv 虚拟环境可能没有 pip 模块
        subprocess.run(["uv", "pip", "install", "pyinstaller"], check=True)
    
    # 获取 magika 模型文件路径
    magika_path = None
    # 直接使用虚拟环境的 site-packages 路径
    venv_site_packages = Path(".venv") / "Lib" / "site-packages"
    magika_dir = venv_site_packages / "magika"

    if magika_dir.exists():
        magika_path = str(magika_dir)
        print(f"找到 magika 目录: {magika_path}")
    else:
        # 备用方案：尝试导入 magika 获取路径
        try:
            import sys
            sys.path.insert(0, str(venv_site_packages))
            import magika
            import os
            magika_path = os.path.dirname(magika.__file__)
            sys.path.remove(str(venv_site_packages))
            print(f"通过导入找到 magika 目录: {magika_path}")
        except ImportError:
            print("WARNING: 无法找到 magika 路径，模型文件可能不会被包含")
            magika_path = None

    # 构建命令
    cmd = [
        uv_python, "-m", "PyInstaller",
        "--onefile",
        "--name=MarkItDownConverter",
        "--clean",
        "--noconfirm",
        "converter.py"
    ]

    # 添加 magika 模型文件和配置文件
    if magika_path and Path(magika_path).exists():
        models_path = str(Path(magika_path) / "models")
        config_path = str(Path(magika_path) / "config")
        # Windows 格式：source;destination
        cmd.append(f"--add-data={models_path};magika/models")
        cmd.append(f"--add-data={config_path};magika/config")
        print(f"添加 magika 模型文件: {models_path} -> magika/models")
        print(f"添加 magika 配置文件: {config_path} -> magika/config")

    # 添加本地插件
    plugins_path = str(Path("plugins").resolve())
    cmd.append(f"--add-data={plugins_path};plugins")
    print(f"添加本地插件: {plugins_path} -> plugins")

    # 添加图标（如果有）
    if Path("icon.ico").exists():
        cmd.append("--icon=icon.ico")
    
    print(f"\n执行命令: {' '.join(cmd)}")
    
    try:
        # 清理旧的构建文件
        for dir_name in ['build', 'dist']:
            if Path(dir_name).exists():
                shutil.rmtree(dir_name)
        
        # 执行构建
        subprocess.run(cmd, check=True)
        
        # 检查结果
        exe_path = Path("dist") / "MarkItDownConverter.exe"
        if exe_path.exists():
            size_mb = exe_path.stat().st_size / (1024 * 1024)
            print(f"\nOK 构建成功！")
            print(f"文件: {exe_path}")
            print(f"大小: {size_mb:.1f} MB")

            # 复制到项目根目录
            shutil.copy2(exe_path, "MarkItDownConverter.exe")
            print("OK 已复制到项目根目录")
        else:
            print("\nERROR 构建失败：未生成 EXE 文件")

    except subprocess.CalledProcessError as e:
        print(f"\nERROR 构建过程出错: {e}")
    except Exception as e:
        print(f"\nERROR 未知错误: {e}")

if __name__ == "__main__":
    main()
