import win32com.client
import os

ppt_path = r'd:\study\consulting\麦肯锡之战略制定流程.ppt'
output_dir = r'd:\study\ppt_images'

# 创建输出目录
os.makedirs(output_dir, exist_ok=True)

# 启动 PowerPoint
ppt_app = win32com.client.Dispatch("PowerPoint.Application")

# 打开PPT文件
presentation = ppt_app.Presentations.Open(ppt_path, ReadOnly=True)

# 导出每张幻灯片为图片
for i in range(1, presentation.Slides.Count + 1):
    slide = presentation.Slides(i)
    img_path = os.path.join(output_dir, f'slide_{i:02d}.png')
    # 导出为PNG，宽度1200像素
    slide.Export(img_path, 'PNG', 1200)
    print(f"已导出: {img_path}")

# 关闭并退出
presentation.Close()
ppt_app.Quit()

print(f"\n全部完成！共导出 {presentation.Slides.Count} 张图片到: {output_dir}")
