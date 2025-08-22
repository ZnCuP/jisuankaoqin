#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
打包脚本 - 将考勤计算工具打包成Windows可执行文件
使用PyInstaller进行打包
"""

import os
import sys
import subprocess
from pathlib import Path

def build_executable():
    """构建可执行文件"""
    print("开始打包考勤计算工具...")
    
    # 获取当前脚本所在目录
    current_dir = Path(__file__).parent
    
    # 主程序文件
    main_script = current_dir / "attendance_gui.py"
    
    if not main_script.exists():
        print(f"错误：找不到主程序文件 {main_script}")
        return False
    
    # PyInstaller命令参数
    cmd = [
        "pyinstaller",
        "--onefile",                    # 打包成单个文件
        "--windowed",                   # Windows下不显示控制台窗口
        "--name=考勤计算工具",           # 可执行文件名称
        "--icon=attendance.ico",        # 图标文件（如果存在）
        "--add-data=requirements.txt;.", # 包含依赖文件
        "--hidden-import=tkinterdnd2",   # 确保包含拖拽库
        "--hidden-import=pandas",       # 确保包含pandas
        "--hidden-import=openpyxl",     # 确保包含openpyxl
        "--clean",                      # 清理临时文件
        str(main_script)
    ]
    
    # 如果没有图标文件，移除图标参数
    icon_file = current_dir / "attendance.ico"
    if not icon_file.exists():
        cmd = [arg for arg in cmd if not arg.startswith("--icon")]
        print("提示：未找到图标文件，将使用默认图标")
    
    try:
        print("执行打包命令...")
        print(" ".join(cmd))
        
        # 执行打包命令
        result = subprocess.run(cmd, cwd=current_dir, capture_output=True, text=True)
        
        if result.returncode == 0:
            print("\n打包成功！")
            
            # 查找生成的可执行文件
            dist_dir = current_dir / "dist"
            if dist_dir.exists():
                exe_files = list(dist_dir.glob("*.exe"))
                if exe_files:
                    print(f"可执行文件位置: {exe_files[0]}")
                    print(f"文件大小: {exe_files[0].stat().st_size / (1024*1024):.1f} MB")
                else:
                    print("警告：在dist目录中未找到.exe文件")
            
            print("\n使用说明:")
            print("1. 将生成的.exe文件复制到目标Windows机器")
            print("2. 双击运行程序")
            print("3. 拖拽Excel文件到程序窗口或点击选择文件")
            print("4. 点击'开始处理'按钮")
            print("5. 处理完成后会在同目录生成结果文件")
            
            return True
        else:
            print(f"\n打包失败！错误代码: {result.returncode}")
            print("错误输出:")
            print(result.stderr)
            return False
            
    except FileNotFoundError:
        print("错误：未找到pyinstaller，请先安装：pip install pyinstaller")
        return False
    except Exception as e:
        print(f"打包过程中出现错误: {e}")
        return False

def install_dependencies():
    """安装依赖包"""
    print("检查并安装依赖包...")
    
    try:
        # 安装requirements.txt中的依赖
        result = subprocess.run([
            sys.executable, "-m", "pip", "install", "-r", "requirements.txt"
        ], capture_output=True, text=True)
        
        if result.returncode == 0:
            print("依赖包安装成功")
            return True
        else:
            print(f"依赖包安装失败: {result.stderr}")
            return False
            
    except Exception as e:
        print(f"安装依赖包时出错: {e}")
        return False

def main():
    """主函数"""
    print("=" * 50)
    print("考勤计算工具打包脚本")
    print("=" * 50)
    
    # 检查Python版本
    if sys.version_info < (3, 7):
        print("错误：需要Python 3.7或更高版本")
        return
    
    print(f"Python版本: {sys.version}")
    print(f"当前工作目录: {os.getcwd()}")
    
    # 安装依赖
    if not install_dependencies():
        print("依赖安装失败，请手动安装后重试")
        return
    
    # 构建可执行文件
    if build_executable():
        print("\n打包完成！")
    else:
        print("\n打包失败！")

if __name__ == "__main__":
    main()