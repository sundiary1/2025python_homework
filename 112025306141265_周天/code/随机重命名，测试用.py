import os
import uuid

def random_rename_in_paper():
    # 当前脚本所在目录：code/
    code_dir = os.path.dirname(os.path.abspath(__file__))

    # 上一级目录
    project_root = os.path.dirname(code_dir)

    # 同级文件夹 paper/
    paper_dir = os.path.join(project_root, "paper")

    if not os.path.isdir(paper_dir):
        raise FileNotFoundError(f"未找到 paper 文件夹: {paper_dir}")

    for filename in os.listdir(paper_dir):
        old_path = os.path.join(paper_dir, filename)

        # 跳过子文件夹
        if not os.path.isfile(old_path):
            continue

        _, ext = os.path.splitext(filename)
        new_name = f"{uuid.uuid4().hex}{ext}"
        new_path = os.path.join(paper_dir, new_name)

        # 防止极小概率重名
        while os.path.exists(new_path):
            new_name = f"{uuid.uuid4().hex}{ext}"
            new_path = os.path.join(paper_dir, new_name)

        os.rename(old_path, new_path)

    print("paper 文件夹内文件已随机重命名完成")

if __name__ == "__main__":
    random_rename_in_paper()
