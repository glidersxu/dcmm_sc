#!/usr/bin/env python3
"""
简单的打包脚本
"""
import subprocess
import sys
import os

def build_exe():
    """构建exe文件"""
    print("开始构建DCMM获证企业数据抓取工具...")
    
    # 检查必要文件
    if not os.path.exists("dcmm_gui.py"):
        print("错误: 未找到dcmm_gui.py文件")
        return False
    
    if not os.path.exists("put.ini"):
        print("错误: 未找到put.ini文件")
        return False
    
    # PyInstaller命令
    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--onefile",
        "--windowed",
        "--name=DCMM获证企业数据抓取工具",
        "--add-data=put.ini;.",
        "dcmm_gui.py"
    ]
    
    print(f"执行命令: {' '.join(cmd)}")
    
    try:
        # 执行命令
        result = subprocess.run(cmd, check=True, capture_output=True, text=True)
        print("打包成功！")
        print(f"输出: {result.stdout}")
        
        # 检查生成的文件
        if os.path.exists("dist/DCMM获证企业数据抓取工具.exe"):
            print("exe文件已生成: dist/DCMM获证企业数据抓取工具.exe")
            return True
        else:
            print("错误: exe文件未生成")
            return False
            
    except subprocess.CalledProcessError as e:
        print(f"打包失败: {e}")
        print(f"错误输出: {e.stderr}")
        return False
    except Exception as e:
        print(f"其他错误: {e}")
        return False

if __name__ == "__main__":
    success = build_exe()
    if success:
        print("\n构建完成！")
    else:
        print("\n构建失败！")
        sys.exit(1)
