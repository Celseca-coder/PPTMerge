import os
import win32com.client as win32
from pathlib import Path

# ==================== 请修改为你的实际路径 ====================
folder_path = r"L:\DataSafety\Lab\Labs_PPT"
output_path = r"L:\DataSafety\Labs.pptx"
# ===========================================================

# 确保输出目录存在，这步很重要
os.makedirs(os.path.dirname(output_path), exist_ok=True)

# 启动 PowerPoint
print("启动 PowerPoint...")
powerpoint = win32.gencache.EnsureDispatch('PowerPoint.Application')
powerpoint.Visible = True  # 显示窗口，便于观察过程

# 获取并排序所有PPT文件
print(f"扫描文件夹: {folder_path}")
ppt_files = [
    f for f in os.listdir(folder_path) 
    if f.lower().endswith(('.ppt', '.pptx')) and not f.startswith('~$')
]
ppt_files.sort()
print(f"找到 {len(ppt_files)} 个PPT文件。")

if not ppt_files:
    print("文件夹中没有PowerPoint文件。")
    powerpoint.Quit()
    exit()

# --- 1. 打开第一个文件作为合并的基础 ---
first_file_path = os.path.join(folder_path, ppt_files[0])
print(f"1. 打开并作为基础: {ppt_files[0]}")
merged = powerpoint.Presentations.Open(first_file_path)

# --- 2. 依次插入其余文件 ---
for ppt_file in ppt_files[1:]:
    print(f"\n2. 正在合并: {ppt_file}")
    source_path = os.path.join(folder_path, ppt_file)
    
    # 临时打开源文件以获取总页数
    source_ppt = None
    try:
        print(f"   -> 打开源文件以获取页数...")
        source_ppt = powerpoint.Presentations.Open(source_path)
        slide_count = source_ppt.Slides.Count
        print(f"   -> 共有 {slide_count} 页。准备插入...")

        if slide_count == 0:
            print(f"   -> 警告: 文件 {ppt_file} 没有幻灯片，跳过。")
            continue

        # 在合并文件的末尾插入所有新幻灯片
        target_index = merged.Slides.Count
        print(f"   -> 插入位置: 第 {target_index} 页之后...")

        # 🔥🔥🔥 关键修改在这里 🔥🔥🔥
        # 我们将分两步进行：先处理第一页，再处理剩余的页数
        # 插入第 1 页
        merged.Slides.InsertFromFile(source_path, target_index, 1, 1)
        # 如果总页数大于1，再插入剩余的页数（从第2页到最后一页）
        if slide_count > 1:
            merged.Slides.InsertFromFile(source_path, merged.Slides.Count, 2, slide_count)

        print(f"   -> 插入完成。")

    except Exception as e:
        print(f"   -> 合并文件 '{ppt_file}' 时出错: {e}")
        print("   -> 请检查该文件是否可以正常打开。")
        # 如果某个文件损坏，跳过它，继续处理后面的文件
        continue
    finally:
        if source_ppt:
            source_ppt.Close()
            print(f"   -> 已关闭源文件。")

# --- 3. 保存并退出 ---
print(f"\n3. 正在保存最终文件至: {output_path}")
merged.SaveAs(output_path)
pdf_path = output_path.replace('.pptx', '.pdf')   # 生成同名的 PDF 路径
print(f"正在转换为 PDF: {pdf_path}")
merged.SaveAs(pdf_path, 32)   # 32 是 PowerPoint 中 ppSaveAsPDF 的常量值
print("PDF 转换完成")
merged.Close()
powerpoint.Quit()
print("✅ 所有操作完成！")