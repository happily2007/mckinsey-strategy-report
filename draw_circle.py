import matplotlib.pyplot as plt
import matplotlib.patches as patches
import os

# 设置中文字体（如果有 SimHei 字体）
plt.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'Arial Unicode MS']
plt.rcParams['axes.unicode_minus'] = False

# 创建一个图形，设置物理尺寸
fig, ax = plt.subplots(figsize=(6, 6), dpi=100)

# 画圆：圆心在 (0, 0)，半径 2.5cm（直径5cm）
circle = patches.Circle((0, 0), radius=2.5, fill=False, edgecolor='blue', linewidth=2)
ax.add_patch(circle)

# 设置坐标轴范围，确保圆完整显示
ax.set_xlim(-4, 4)
ax.set_ylim(-4, 4)

# 设置坐标轴等比例（x和y方向缩放一致）
ax.set_aspect('equal')

# 添加网格和标签
ax.grid(True, linestyle='--', alpha=0.5)
ax.set_xlabel('x (cm)')
ax.set_ylabel('y (cm)')
ax.set_title('Circle with Diameter 5 cm')

# 标注直径
ax.annotate('', xy=(2.5, 0), xytext=(-2.5, 0),
            arrowprops=dict(arrowstyle='<->', color='red'))
ax.text(0, 0.3, '5 cm', ha='center', color='red', fontsize=12)

plt.tight_layout()

# 保存为图片文件
output_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'circle_5cm.png')
plt.savefig(output_path, dpi=100)
print(f"图片已保存到: {output_path}")

plt.show()
