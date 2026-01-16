import os
import glob
import sys
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# 设置输出编码为UTF-8
if sys.platform == 'win32':
    import io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8')

def merge_country_files(input_dir='地方层面', output_file='地方政策汇总.docx'):
    """
    合并国家层面的所有Word文件，按文件名倒序排列，保留原格式
    """
    print("=" * 60)
    print("Word文件合并工具")
    print("=" * 60)
    print(f"输入目录: {os.path.abspath(input_dir)}")
    print(f"输出文件: {output_file}")
    print(f"排序方式: 文件名倒序")
    print("=" * 60)
    print()

    # 查找所有Word文件
    word_files = glob.glob(os.path.join(input_dir, '*.docx'))

    # 按文件名倒序排序
    word_files.sort(reverse=True)

    print(f"找到 {len(word_files)} 个Word文件")
    print()

    # 创建新文档
    merged_doc = Document()

    for i, file_path in enumerate(word_files, 1):
        file_name = os.path.basename(file_path)
        print(f"[{i}/{len(word_files)}] 处理: {file_name}")

        try:
            src_doc = Document(file_path)

            # 第一个文件之后添加分页符
            if i > 1:
                merged_doc.add_page_break()

            # 添加文件标题（仅添加到文档中，作为文件分隔标识）
            title_para = merged_doc.add_paragraph()
            title_run = title_para.add_run(f"━━━━━━ {file_name.replace('.docx', '')} ━━━━━━")
            title_run.bold = True
            title_run.font.size = 14
            merged_doc.add_paragraph()

            # 复制所有段落（保留原格式）
            for para in src_doc.paragraphs:
                new_para = merged_doc.add_paragraph()
                for run in para.runs:
                    new_run = new_para.add_run(run.text)
                    # 保留字体和格式
                    new_run.bold = run.bold
                    new_run.italic = run.italic
                    new_run.underline = run.underline
                    if run.font.size:
                        new_run.font.size = run.font.size
                    if run.font.name:
                        new_run.font.name = run.font.name

            # 复制表格
            for table in src_doc.tables:
                new_table = merged_doc.add_table(rows=len(table.rows), cols=len(table.columns))
                for row_idx, row in enumerate(table.rows):
                    for col_idx, cell in enumerate(row.cells):
                        new_table.rows[row_idx].cells[col_idx].text = cell.text

            print(f"  ✓ 完成")

        except Exception as e:
            print(f"  ✗ 错误: {str(e)}")

    # 保存
    merged_doc.save(output_file)
    print()
    print("=" * 60)
    print(f"✓ 合并完成！")
    print(f"输出文件: {output_file}")
    print(f"共合并: {len(word_files)} 个文件")
    print("=" * 60)


if __name__ == "__main__":
    import sys

    input_dir = sys.argv[1] if len(sys.argv) > 1 else '地方层面'
    output_file = sys.argv[2] if len(sys.argv) > 2 else '地方政策汇总.docx'

    merge_country_files(input_dir, output_file)
