# -*- coding: utf-8 -*-
"""
转换工作进程 - 被 main.py 调用执行实际转换
"""
import os
import sys

# 把脚本所在目录加到路径
script_dir = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, script_dir)

def main():
    if len(sys.argv) < 3:
        print("用法: python convert_worker.py <word文件路径> <工作目录>")
        sys.exit(1)
    
    word_file = sys.argv[1]
    work_dir = sys.argv[2]
    
    # 切换到工作目录
    os.chdir(work_dir)
    
    try:
        import word2ppt_linux as w2p
        
        # 设置全局变量
        w2p.WORD_FILE = os.path.abspath(word_file)
        w2p.WORK_DIR = work_dir
        w2p.COVER_IMAGE = 'cover-bg.jpg'
        
        # 运行主流程
        w2p.main()
        
    except Exception as e:
        print(f"[错误] 转换失败: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)

if __name__ == "__main__":
    main()
