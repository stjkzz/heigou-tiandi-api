# -*- coding: utf-8 -*-
"""
转换工作进程 - 被 main.py 调用执行实际转换
在工作目录中运行，使用相对路径
"""
import os
import sys

# 获取命令行参数
if len(sys.argv) < 3:
    print("用法: python convert_worker.py <word文件路径> <工作目录>")
    sys.exit(1)

word_file = sys.argv[1]  # 完整路径，如 /app/outputs/abc/xxx.docx
work_dir = sys.argv[2]   # 工作目录，如 /app/outputs/abc

# 获取文件名
word_basename = os.path.basename(word_file)

# 切换到工作目录
os.chdir(work_dir)

# 把脚本所在目录加到路径，以便导入 word2ppt_linux
script_dir = os.path.dirname(os.path.abspath(__file__))
if script_dir not in sys.path:
    sys.path.insert(0, script_dir)

try:
    # 先修改 sys.argv，让 word2ppt_linux 以为是从命令行传入的文件
    # 这样 word2ppt_linux 在导入时会正确设置 WORK_DIR
    sys.argv = ['convert_worker.py', word_basename]
    
    import word2ppt_linux as w2p
    
    # 验证文件存在
    if not os.path.isfile(word_basename):
        print(f"[错误] 找不到文件: {word_basename}")
        print(f"[调试] 当前目录: {os.getcwd()}")
        print(f"[调试] 目录内容: {os.listdir('.')}")
        sys.exit(1)
    
    # 运行主流程
    w2p.main()
    
except Exception as e:
    print(f"[错误] 转换失败: {e}")
    import traceback
    traceback.print_exc()
    sys.exit(1)
