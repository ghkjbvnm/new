import os
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
import glob


def merge_country_files(input_dir='.', output_file='国家层面政策汇总.docx'):
    """
    合并国家层面的所有Word文件，按文件名倒序排列

    Args:
        input_dir: 输入目录，默认为当前目录
        output_file: 输出文件名
    """
    # 创建新文档
    merged_doc = Document()

    # 设置默认字体为宋体
    merged_doc.styles['Normal'].font.name = '宋体'
    merged_doc.styles['Normal']._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    merged_doc.styles['Normal'].font.size = Pt(11)

    # 查找所有Word文件
    word_files = glob.glob(os.path.join(input_dir, '*.docx'))

    # 过滤掉输出文件本身
    word_files = [f for f in word_files if not f.endswith(output_file)]

    # 按文件名倒序排序
    word_files.sort(reverse=True)

    print(f"找到 {len(word_files)} 个Word文件")

    # 添加标题
    title = merged_doc.add_paragraph()
    title_run = title.add_run("国家层面政策文件汇总")
    title_run.font.name = '黑体'
    title_run.font.size = Pt(22)
    title_run.font.bold = True
    title_run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
    title.alignment = 1  # 居中

    merged_doc.add_paragraph()  # 空行

    # 合并每个文件
    for i, file_path in enumerate(word_files, 1):
        file_name = os.path.basename(file_path)
        print(f"[{i}/{len(word_files)}] 正在处理: {file_name}")

        try:
            # 读取源文档
            src_doc = Document(file_path)

            # 添加分节符（除了第一个文件）
            if i > 1:
                merged_doc.add_page_break()

            # 添加文件名作为二级标题
            file_title = merged_doc.add_paragraph()
            file_title_run = file_title.add_run(f"{i}. {file_name.replace('.docx', '')}")
            file_title_run.font.name = '黑体'
            file_title_run.font.size = Pt(14)
            file_title_run.font.bold = True
            file_title_run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
            merged_doc.add_paragraph()

            # 复制所有段落
            for para in src_doc.paragraphs:
                if para.text.strip():
                    new_para = merged_doc.add_paragraph()
                    # 复制段落格式
                    for run in para.runs:
                        new_run = new_para.add_run(run.text)
                        new_run.font.name = run.font.name
                        new_run.font.size = run.font.size
                        new_run.font.bold = run.font.bold
                        if hasattr(run._element.rPr.rFonts, 'set'):
                            try:
                                new_run._element.rPr.rFonts.set(qn('w:eastAsia'), run.font.name)
                            except:
                                pass

            # 复制表格（如果有的话）
            for table in src_doc.tables:
                merged_doc.add_table(rows=len(table.rows), cols=len(table.columns))

            print(f"  ✓ 成功合并: {file_name}")

        except Exception as e:
            print(f"  ✗ 处理失败: {file_name} - {str(e)}")
            error_para = merged_doc.add_paragraph()
            error_run = error_para.add_run(f"【错误】无法读取文件: {file_name}\n错误信息: {str(e)}")
            error_run.font.color.rgb = None  # 红色

    # 保存合并后的文档
    merged_doc.save(output_file)
    print(f"\n✓ 合并完成！输出文件: {output_file}")
    print(f"  共合并 {len(word_files)} 个文件")

    return output_file


if __name__ == "__main__":
    import sys

    # 获取输入目录
    input_dir = sys.argv[1] if len(sys.argv) > 1 else '.'

    # 获取输出文件名
    output_file = sys.argv[2] if len(sys.argv) > 2 else '国家层面政策汇总.docx'

    print("=" * 60)
    print("Word文件合并工具")
    print("=" * 60)
    print(f"输入目录: {os.path.abspath(input_dir)}")
    print(f"输出文件: {output_file}")
    print(f"排序方式: 文件名倒序")
    print("=" * 60)
    print()

    merge_country_files(input_dir, output_file)
