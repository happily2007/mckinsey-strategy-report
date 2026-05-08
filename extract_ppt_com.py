import win32com.client
import os

ppt_path = r'd:\study\consulting\麦肯锡之战略制定流程.ppt'
output_path = r'd:\study\ppt_content.txt'

# 启动 PowerPoint 应用
ppt_app = win32com.client.Dispatch("PowerPoint.Application")

# 打开PPT文件
presentation = ppt_app.Presentations.Open(ppt_path, ReadOnly=True)

with open(output_path, 'w', encoding='utf-8') as f:
    f.write(f"文件名: {os.path.basename(ppt_path)}\n")
    f.write(f"总页数: {presentation.Slides.Count}\n")
    f.write("="*60 + "\n\n")
    
    for i in range(1, presentation.Slides.Count + 1):
        slide = presentation.Slides(i)
        f.write(f"--- 第 {i} 页 ---\n")
        
        for shape in slide.Shapes:
            if shape.HasTextFrame:
                text_frame = shape.TextFrame
                if text_frame.HasText:
                    text = text_frame.TextRange.Text.strip()
                    if text:
                        f.write(text + "\n")
            
            # 尝试读取表格内容
            if shape.HasTable:
                table = shape.Table
                for row in range(1, table.Rows.Count + 1):
                    row_texts = []
                    for col in range(1, table.Columns.Count + 1):
                        cell_text = table.Cell(row, col).Shape.TextFrame.TextRange.Text.strip()
                        row_texts.append(cell_text)
                    if any(row_texts):
                        f.write(" | ".join(row_texts) + "\n")
        
        f.write("\n")

# 关闭并退出
presentation.Close()
ppt_app.Quit()

print(f"PPT 内容已提取到: {output_path}")
