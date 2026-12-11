import pandas as pd
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os
import logging
from datetime import datetime

# 配置日志
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('生成日志.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)


def create_word_from_template(excel_path, template_path, output_dir="客户文档"):
    """
    从Excel读取数据，根据Word模板生成个性化文档

    参数:
    excel_path: Excel文件路径
    template_path: Word模板文件路径
    output_dir: 生成文档的输出目录
    """
    try:
        # 创建输出目录
        os.makedirs(output_dir, exist_ok=True)
        logging.info(f"输出目录: {os.path.abspath(output_dir)}")

        # 读取Excel文件
        logging.info(f"开始读取Excel文件: {excel_path}")
        df = pd.read_excel(excel_path)

        # 检查是否包含"客户名称"列
        if "客户名称" not in df.columns:
            raise ValueError("Excel文件中必须包含'客户名称'列作为文件名")

        # 统计成功和失败数量
        success_count = 0
        fail_count = 0

        # 遍历每行数据生成Word文档
        for index, row in df.iterrows():
            try:
                # 获取客户名称作为文件名
                customer_name = str(row["客户名称"]).strip()
                if not customer_name:
                    logging.warning(f"第{index + 1}行客户名称为空，跳过")
                    fail_count += 1
                    continue

                # 替换文件名中的非法字符
                invalid_chars = '/\\:*?"<>|'
                for char in invalid_chars:
                    customer_name = customer_name.replace(char, '_')

                # 创建文档对象
                doc = Document(template_path)

                # 替换文档中的占位符
                # 假设模板中的占位符格式为 {{列名}}
                for para in doc.paragraphs:
                    for col in df.columns:
                        placeholder = f"{{{{{col}}}}}"
                        if placeholder in para.text:
                            # 替换占位符内容
                            para.text = para.text.replace(placeholder, str(row[col]) if pd.notna(row[col]) else "")

                            # 可以在这里设置字体等格式
                            for run in para.runs:
                                run.font.name = "微软雅黑"
                                run.font.size = Pt(12)

                # 处理表格中的占位符
                for table in doc.tables:
                    for row_table in table.rows:
                        for cell in row_table.cells:
                            for col in df.columns:
                                placeholder = f"{{{{{col}}}}}"
                                if placeholder in cell.text:
                                    cell.text = cell.text.replace(placeholder,
                                                                  str(row[col]) if pd.notna(row[col]) else "")

                                    # 设置表格内容格式
                                    for para in cell.paragraphs:
                                        para.alignment = WD_ALIGN_PARAGRAPH.LEFT
                                        for run in para.runs:
                                            run.font.name = "仿宋_GB2312"
                                            run.font.size = Pt(10)

                # 保存文档
                output_path = os.path.join(output_dir, f"{customer_name}.docx")
                doc.save(output_path)
                success_count += 1
                logging.info(f"成功生成: {output_path} (第{index + 1}行)")

            except Exception as e:
                fail_count += 1
                logging.error(f"生成第{index + 1}行文档失败: {str(e)}")
                continue

        # 输出统计结果
        total = len(df)
        logging.info(f"处理完成 - 总记录: {total}, 成功: {success_count}, 失败: {fail_count}")
        logging.info(f"所有文档已保存至: {os.path.abspath(output_dir)}")

    except Exception as e:
        logging.error(f"处理过程出错: {str(e)}", exc_info=True)
        raise


if __name__ == "__main__":
    # 配置文件路径
    EXCEL_PATH = "D:/cuigao/list15.xlsx"  # Excel文件路径
    TEMPLATE_PATH = "D:/cuigao/temp.docx"  # Word模板路径
    OUTPUT_DIR = "D:/cuigao"  # 输出目录

    # 执行生成
    create_word_from_template(EXCEL_PATH, TEMPLATE_PATH, OUTPUT_DIR)
