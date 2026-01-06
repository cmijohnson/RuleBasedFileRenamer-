import pandas as pd
import os

# 获取当前脚本所在目录
script_dir = os.path.dirname(os.path.abspath(__file__))

# 使用相对路径
excel_file = "test.xlsx"  # Excel文件名
photo_folder = "target"           # 照片文件夹名

# 构建完整路径
file_path = os.path.join(script_dir, excel_file)
photo_folder_path = os.path.join(script_dir, photo_folder)

# 读取Excel文件
df = pd.read_excel(file_path)

# 假设学号在第一列，身份证号在第二列
student_ids = df.iloc[:, 0].tolist()  # 学号列表
id_numbers = df.iloc[:, 1].tolist()    # 身份证号列表

# 遍历文件夹中的文件
for student_id, id_number in zip(student_ids, id_numbers):
    # 构造旧文件名和新文件名
    old_file_name = f"{student_id}.png"  # 假设照片格式为jpg
    new_file_name = f"{id_number}.png" #根据实际情况可修改为png或者其他任何格式

    old_file_path = os.path.join(photo_folder_path, old_file_name)
    new_file_path = os.path.join(photo_folder_path, new_file_name)

    # 重命名文件
    if os.path.exists(old_file_path):
        os.rename(old_file_path, new_file_path)
        print(f'✅ Renamed: {old_file_name} to {new_file_name}')
    else:
        print(f'⚠️ File not found: {old_file_name}')

print("🎉 重命名完成！")
print(f"总计处理: {len(student_ids)} 条记录")
