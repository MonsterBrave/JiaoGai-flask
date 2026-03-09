from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.shared import Inches, RGBColor
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.section import CT_SectPr

import re
import numpy as np
import matplotlib
import matplotlib.pyplot as plt
from matplotlib.ticker import MultipleLocator, FormatStrFormatter
import matplotlib.ticker as mtick
import datetime

import latex2mathml.converter
import mathml2omml
import zipfile
import os
import io
import subprocess
import xml.etree.ElementTree as ET
from xml.etree.ElementTree import Element, SubElement, tostring
import shutil

from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# font needed: SimSun (宋体), SimHei (黑体)


def move_paragraph(doc, from_index, to_index):
    paragraphs = list(doc.element.body)
    if from_index >= len(paragraphs) or to_index >= len(paragraphs) or from_index < 0 or to_index < 0:
        return "Index out of range"

    paragraph_to_move = paragraphs[from_index]
    target_location = paragraphs[to_index]

    paragraph_to_move.getparent().remove(paragraph_to_move)

    if from_index > to_index:
        target_location.addprevious(paragraph_to_move)
    else:
        target_location.addnext(paragraph_to_move)

    return


def generate_title(doc, text: str, font_size: float = 14):
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run(text)
    run.font.name = 'SimHei'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), 'SimHei')
    run.bold = True
    run.font.size = Pt(font_size)

    return


def generate_centering_paragraph(doc, text: str, font_size: float = 12):
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run(text)
    run.font.name = 'SimSun'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')
    run.font.size = Pt(font_size)

    return


def generate_paragraph(doc, text: str, font_size: float):
    '''
    Use for generating paragraph
    '''
    # Add a paragraph with a specific font
    paragraph = doc.add_paragraph(text)
    run = paragraph.runs[0]
    run.font.name = 'SimSun'
    run.font.size = Pt(font_size)
    # Ensure the font is set for complex scripts and East Asian scripts as well
    run.font.element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')

    return paragraph


def generate_blank_line(doc, font_size: float):
    paragraph = doc.add_paragraph()
    # run = paragraph.runs[0]
    # run.font.name = 'SimSun'
    # run.font.size = Pt(font_size)
    # # Ensure the font is set for complex scripts and East Asian scripts as well
    # run.font.element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')

    return paragraph


def add_to_paragraph(paragraph, text: str, font_size: float, font_color):
    '''
    Add texts to the paragraph
    '''
    run = paragraph.add_run(text)
    run.font.color.rgb = RGBColor(font_color[0], font_color[1], font_color[2])
    run.font.name = 'SimSun'
    run.font.size = Pt(font_size)
    run.font.element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')

    return paragraph


def move_first_to_last(doc):
    first_paragraph = doc.paragraphs[0]._p
    first_paragraph.getparent().remove(first_paragraph)
    doc.element.body.append(first_paragraph)

    return


def generate_regular_table(doc, table_content, font_size: float = 10.5):
    '''
    Use for generating regular table (where row_num and col_num is equal)
    table_content is a 2-dim array (including the column name)
    '''
    table_content = np.array(table_content)
    row_num, col_num = table_content.shape[0], table_content.shape[1]

    # Add a table and specify font for its cells
    table = doc.add_table(rows=row_num, cols=col_num)
    for i in range(row_num):
        for j in range(col_num):
            cell = table.cell(i, j)
            cell.text = table_content[i, j]
            cell_paragraph = cell.paragraphs[0]
            cell_run = cell_paragraph.runs[0]
            cell_run.font.name = 'SimSun'
            cell_run.font.size = Pt(font_size)
            # Apply font settings for East Asian scripts
            cell_run.font.element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')

    # Add a bit of styling (optional)
    table.style = 'Table Grid'

    return


def generate_complex_table(doc, table_content, mode: str, sub_headings, font_size: float = 10.5):
    '''
    Use for generating regular table (where row_num and col_num is not equal)
    table_content is a 2-dim (pure data) array
    for mode: {
        'ASSESS_PROP': for assessment proportion,
        'ASSESS_WAY': for assessment ways,
        'DETAILED_PROP': for detailed proportion (including homework and exam),
        'OUTLINE': for the course outline,
        'ACHIEVE_DEGREE': for the achievement degree,
        }
    sub_headings contain some more heading information for the table
    '''
    assert mode in ['ASSESS_PROP', 'ASSESS_WAY', 'DETAILED_PROP', 'OUTLINE', 'ACHIEVE_DEGREE']
    sub_headings = list(sub_headings)
    table_content = np.array(table_content)
    if mode == 'DETAILED_PROP':
        heading_bias = 3
    else:
        heading_bias = 2
    row_num = table_content.shape[0] + heading_bias
    col_num = table_content.shape[1]

    table = doc.add_table(rows=row_num, cols=col_num)

    # write the structured data to the table
    for i in range(table_content.shape[0]):
        for j in range(col_num):
            cell = table.cell(i + heading_bias, j)
            cell.text = table_content[i, j]

    # manually calculate which cells to merge based on the table layout (generally headings)
    if mode == 'ASSESS_PROP':
        assert len(sub_headings) + 2 == col_num

        heading_cells_1 = table.rows[0].cells
        heading_cell_1 = heading_cells_1[1].merge(heading_cells_1[-2])
        heading_cell_1.text = "考核环节及成绩比例 (%)"

        # heading_cells_2 = table.cols[0].cells
        heading_cell_2 = table.cell(0, 0).merge(table.cell(1, 0))
        heading_cell_2.text = "课程目标"

        # heading_cells_3 = table.cols[-1].cells
        heading_cell_3 = table.cell(1, -1).merge(table.cell(2, -1))
        heading_cell_3.text = "合计 (分)"

        sub_heading_cells = table.rows[1].cells
        for i in range(1, col_num - 1):
            sub_heading_cells[i].text = sub_headings[i - 1]

    elif mode == 'ASSESS_WAY':
        assert len(sub_headings) + 2 == col_num

        heading_cells_1 = table.rows[0].cells
        heading_cell_1 = heading_cells_1[1].merge(heading_cells_1[-2])
        heading_cell_1.text = "考核环节及支撑题目"

        # heading_cells_2 = table.cols[0].cells
        heading_cell_2 = table.cell(0, 0).merge(table.cell(1, 0))
        heading_cell_2.text = "课程目标"

        # heading_cells_3 = table.cols[-1].cells
        heading_cell_3 = table.cell(1, -1).merge(table.cell(2, -1))
        heading_cell_3.text = "备注"

        sub_heading_cells = table.rows[1].cells
        for i in range(1, col_num - 1):
            sub_heading_cells[i].text = sub_headings[i - 1]

    elif mode == 'DETAILED_PROP':
        sub_head_num = []
        for item in sub_headings:
            sub_head_num.append(int(re.findall(r'\d+', item)[0]))

        assert sum(sub_head_num) + 1 == col_num

        heading_cells_1 = table.rows[0].cells
        heading_cell_1 = heading_cells_1[1].merge(heading_cells_1[-1])
        heading_cell_1.text = "考核方式及支撑题目"

        # heading_cells_2 = table.cols[0].cells
        heading_cell_2 = table.cell(0, 0).merge(table.cell(2, 0))
        heading_cell_2.text = "课程目标"

        # heading_cells_3 = table.cols[1].cells
        # heading_cell_3 = table.cell(1, 1).merge(table.cell(2, 1))
        # heading_cell_3.text = "平时成绩"

        heading_cells_4 = table.rows[1].cells
        heading_cells_5 = table.rows[2].cells
        for i, num in enumerate(sub_head_num):
            if i == 0:
                heading_cell_4 = heading_cells_4[1].merge(heading_cells_4[1 + num - 1])
                heading_cell_4.text = sub_headings[i]

                for j in range(num):
                    heading_cells_5[1 + j].text = str(j + 1)

            else:
                heading_cell_4 = heading_cells_4[1 + sum(sub_head_num[0: i])].merge(
                    heading_cells_4[1 + sum(sub_head_num[0: i]) + num - 1])
                heading_cell_4.text = sub_headings[i]

                for j in range(num):
                    heading_cells_5[1 + sum(sub_head_num[0: i]) + j].text = str(j + 1)

    elif mode == 'OUTLINE':
        assert len(sub_headings) + 2 == col_num

        heading_cells_1 = table.rows[0].cells
        heading_cell_1 = heading_cells_1[1].merge(heading_cells_1[-2])
        heading_cell_1.text = "各考核环节评分标准"

        # heading_cells_2 = table.cols[0].cells
        # heading_cell_2 = heading_cells_2[0].merge(heading_cells_2[1])
        heading_cell_2 = table.cell(0, 0).merge(table.cell(1, 0))
        heading_cell_2.text = "课程目标"

        # heading_cells_3 = table.cols[-1].cells
        # heading_cell_3 = heading_cells_3[0].merge(heading_cells_3[1])
        heading_cell_3 = table.cell(1, -1).merge(table.cell(2, -1))
        heading_cell_3.text = "备注"

        sub_heading_cells = table.rows[1].cells
        for i in range(1, col_num - 1):
            sub_heading_cells[i].text = sub_headings[i - 1]

    else:  # when mode == 'ACHIEVE_DEGREE'
        assert len(sub_headings) * 3 + 2 == col_num

        heading_cells_1_1 = table.rows[0].cells
        heading_cells_1_2 = table.rows[1].cells

        # heading_cells_2 = table.cols[0].cells
        heading_cell_2 = table.cell(0, 0).merge(table.cell(1, 0))
        heading_cell_2.text = "项目"

        # heading_cells_3 = table.cols[-1].cells
        heading_cell_3 = table.cell(1, -1).merge(table.cell(2, -1))
        heading_cell_3.text = "课程目标达成度"

        for i in range(len(sub_headings)):
            current_heading_cell = heading_cells_1_1[3 * i + 1].merge(heading_cells_1_1[3 * i + 3])
            current_heading_cell.text = sub_headings[i]

            heading_cells_1_2[3 * i + 1].text = "满分"
            heading_cells_1_2[3 * i + 2].text = "平均分"
            heading_cells_1_2[3 * i + 3].text = "本环节达成度"

        # sub_heading_cells = table.rows[0].cells
        # for i in range(1, col_num-1):
        #     sub_heading_cells[(i-1)//3].text = sub_headings[(i-1)//3]

    # set the table font format
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in paragraph.runs:
                    run.font.name = 'SimSun'
                    run.font.size = Pt(font_size)
                    # Apply font settings for East Asian scripts
                    run.font.element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')

    # Add a bit of styling (optional)
    table.style = 'Table Grid'

    return


def generate_figure(doc, data, caption: str, inche: float = 4.8, font_size: float = 10.5):
    '''
    Use for generating figure
    data: [
        [index_0, data_0],
        [index_1, data_1],
        [index_2, data_2],
        ...
    ]
    '''
    # Create a scatter plot connected with lines
    data = np.array(data)

    plt.figure(figsize=(12, 6))
    plt.scatter(data[:, 0], data[:, 1])
    # plt.plot(data[:, 0], data[:, 1])
    plt.tick_params(axis='both', which='major', labelsize=16)
    plt.grid()

    ax = plt.gca()
    ax.set_yticks([0, 0.2, 0.4, 0.6, 0.8, 1.0, 1.2])  # Set fixed ticks on the y-axis

    # Save the figure
    script_path = os.path.abspath(__file__)
    # Now, to get the directory in which the script is located
    directory = os.path.dirname(script_path)
    plt.savefig(directory + '/tmp_docx_fig.png')
    plt.close()

    paragraph_1 = doc.add_paragraph()
    run = paragraph_1.add_run()
    run.add_picture(directory + '/tmp_docx_fig.png', width=Inches(inche))  # Set the width of the image as you like
    # Center the paragraph (which contains the image)
    paragraph_1.alignment = WD_ALIGN_PARAGRAPH.CENTER

    paragraph_2 = doc.add_paragraph(caption)
    run = paragraph_2.runs[0]
    run.bold = True
    run.font.name = 'SimSun'
    run.font.size = Pt(font_size)
    # Ensure the font is set for complex scripts and East Asian scripts as well
    run.font.element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')
    paragraph_2.alignment = WD_ALIGN_PARAGRAPH.CENTER

    return


# TODO: needs some more deeper corrections (might because of the parse-then-combine operation causes the error)
def insert_equations(docx_pth: str, eq_dict: dict):
    '''
    Convert the .docx file to .xml, then insert the equations to the related place holders
    eq_dict is like:
    {
        "[EQUATION_PLACEHOLDER_1]": latex-form equation_1 (str),
        "[EQUATION_PLACEHOLDER_2]": latex-form equation_2 (str),
        ...
    }
    '''

    def register_all_namespaces(filename):
        namespaces = dict([node for _, node in ET.iterparse(filename, events=['start-ns'])])
        for ns in namespaces:
            ET.register_namespace(ns, namespaces[ns])

        return namespaces

    script_path = os.path.abspath(__file__)
    # Get the directory in which the script is located
    directory = os.path.dirname(script_path)
    extracted_folder_pth = directory + "/tmp_docx_package/docx_extracted"
    os.makedirs(extracted_folder_pth, exist_ok=True)

    with zipfile.ZipFile(docx_pth, 'r') as zip_ref:
        zip_ref.extractall(extracted_folder_pth)

    document_xml_pth = os.path.join(extracted_folder_pth, 'word/document.xml')
    namespaces = register_all_namespaces(document_xml_pth)
    tree = ET.parse(document_xml_pth)
    root = tree.getroot()

    # namespaces['m'] = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
    # ET.register_namespace('m', namespaces['m'])

    # Search for the placeholder text and replace it with MathML
    for paragraph in root.iter('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p'):
        for run in paragraph.findall('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}r'):
            texts = run.findall('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t')
            for text in texts:
                for key in eq_dict.keys():
                    if key in text.text:
                        latex_equation = eq_dict[key]
                        mathml_equation = latex2mathml.converter.convert(latex_equation)
                        omml_equation = mathml2omml.convert(mathml_equation)
                        omml_with_namespace = omml_equation.replace('<m:oMath>',
                                                                    '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">',
                                                                    1)

                        text.text = text.text.replace(key, '')  # Remove the placeholder
                        # Create a new XML element to simulate inserting an equation
                        new_element = ET.fromstring(omml_with_namespace)
                        # Insert the new element into the paragraph
                        run.append(new_element)

    # Save your changes back to document.xml
    tree.write(document_xml_pth, encoding="UTF-8", xml_declaration=True)

    # Re-zip the DOCX file using shutil.make_archive for simplicity
    shutil.make_archive(base_name=docx_pth.replace('.docx', ''), format='zip', root_dir=extracted_folder_pth)
    # Rename the .zip file back to .docx
    os.rename(docx_pth.replace('.docx', '') + '.zip', docx_pth)
    # Clean up the extracted folder if necessary
    shutil.rmtree(extracted_folder_pth)

    return


def create_doc(source_pth):
    # Create a new Document
    doc = Document(source_pth)

    return doc


def save_doc(doc, pth: str):
    # Save the document
    doc.save(pth)

    return


def clear_tmp_file():
    # Define the directory you want to clean up
    # This gives you the full path to the script no matter where you are running it from
    script_path = os.path.abspath(__file__)
    # Now, to get the directory in which the script is located
    directory = os.path.dirname(script_path)

    # Loop over the list of files and folders in the directory
    for entry in os.listdir(directory):
        if 'tmp_docx_' in entry:
            # Construct full file path
            entry_path = os.path.join(directory, entry)
            # Check if it's a file or a folder
            if os.path.isfile(entry_path):
                # Delete the file
                os.remove(entry_path)
            elif os.path.isdir(entry_path):
                # Delete the folder and all its contents
                shutil.rmtree(entry_path)

    return


def generate_docx(
        course_name: str,
        basic_info_table_content_1,
        target_and_index_table_content_2,
        assess_prop_table_content_3,
        assess_prop_sub_headings,
        assess_way_table_content_4,
        assess_way_sub_headings,
        detailed_prop_table_content_5,
        detailed_prop_sub_headings,
        outline_table_content_6,
        outline_sub_headings,
        achieve_degree_table_content_7,
        achieve_degree_sub_headings,
        figure_data,
        achieve_degree_distribution_table_content_8,
        achieve_degree_distribution_table_content_9,
        analysis_table_content_10,
        analyser_name: str,
        save_pth: str,
):
    script_path = os.path.abspath(__file__)
    # Get the directory in which the script is located
    directory = os.path.dirname(script_path)
    source_pth = directory + '/source.docx'

    doc = create_doc(source_pth=source_pth)

    generate_title(doc=doc, text="《" + course_name + "》课程目标达成情况评价报告", font_size=14)

    generate_paragraph(doc=doc, text="一、课程基本信息", font_size=12)
    generate_regular_table(doc=doc, table_content=basic_info_table_content_1, font_size=10.5)
    generate_blank_line(doc=doc, font_size=10.5)
    generate_blank_line(doc=doc, font_size=10.5)

    generate_paragraph(doc=doc, text="二、课程目标及其支撑的毕业要求指标点", font_size=12)
    generate_regular_table(doc=doc, table_content=target_and_index_table_content_2, font_size=10.5)
    generate_paragraph(doc=doc, text="备注：填写各课程目标对毕业要求指标点的支撑关系，课程目标与毕业要求指标点应为一对一关系，一门课程支撑的毕业要求指标点不超过4个。", font_size=10.5)
    generate_blank_line(doc=doc, font_size=10.5)

    generate_paragraph(doc=doc, text="三、课程目标达成情况评价方法", font_size=12)
    tmp_paragraph = generate_paragraph(doc=doc, text="1、课程各考核环节及其在总成绩中所占比例", font_size=12)
    add_to_paragraph(paragraph=tmp_paragraph, text='  备注：该表数据，参见 “课程大纲”', font_size=10.5, font_color=[255, 0, 0])
    generate_complex_table(doc=doc, table_content=assess_prop_table_content_3, mode='ASSESS_PROP',
                           sub_headings=assess_prop_sub_headings, font_size=10.5)
    generate_paragraph(doc=doc, text="备注：考核环节名称请根据课程考核实际情况填写，比如：平时表现（包括课后作业、课堂讨论等）、课程实验（包括实验报告、小组汇报等）、期中考试、期末考试等。",
                       font_size=10.5)

    # doc.add_page_break()  # new page
    tmp_paragraph = generate_paragraph(doc=doc, text="2、考核方式与评分标准", font_size=12)
    add_to_paragraph(paragraph=tmp_paragraph, text='  备注：该表数据，参见 “课程大纲”', font_size=10.5, font_color=[255, 0, 0])
    generate_complex_table(doc=doc, table_content=assess_way_table_content_4, mode='ASSESS_WAY',
                           sub_headings=assess_way_sub_headings, font_size=10.5)
    generate_paragraph(doc=doc, text="备注：请以文字方式说明各考核环节的考核方式与具体要求，说明各个课程目标分别由哪些题目或考核项支撑。作业和实验清单详见文档附1和附2。",
                       font_size=10.5)
    generate_paragraph(doc=doc, text="    平时成绩、作业、期末考试各题目的课程目标详细占比如下：", font_size=10.5)
    generate_complex_table(doc=doc, table_content=detailed_prop_table_content_5, mode='DETAILED_PROP',
                           sub_headings=detailed_prop_sub_headings, font_size=10.5)
    generate_blank_line(doc=doc, font_size=10.5)
    generate_blank_line(doc=doc, font_size=10.5)

    tmp_paragraph = generate_blank_line(doc=doc, font_size=10.5)
    add_to_paragraph(paragraph=tmp_paragraph, text='备注：下表数据，参见 “课程大纲”', font_size=10.5, font_color=[255, 0, 0])
    generate_complex_table(doc=doc, table_content=outline_table_content_6, mode='OUTLINE',
                           sub_headings=outline_sub_headings, font_size=10.5)
    generate_paragraph(doc=doc, text="备注：请结合考核方式，明确每个考核环节各课程目标的评分标准，特别是针对平时表现、大作业、实验报告和课程报告等的评分标准。", font_size=10.5)
    # index == 28

    # generate_paragraph(doc=doc, text="3、课程目标达成评价计算方法", font_size=12)
    # tmp_paragraph = generate_paragraph(doc=doc, text="（1）	把学生在考核环节k针对课程目标m的平均得分记作[EQUATION_PLACEHOLDER_1]", font_size=12)
    # tmp_paragraph = add_to_paragraph(paragraph=tmp_paragraph, text="，计算课程目标m在考核环节k的达成度[EQUATION_PLACEHOLDER_2]", font_size=12, font_color=[0, 0, 0])
    # add_to_paragraph(paragraph=tmp_paragraph, text="：", font_size=12, font_color=[0, 0, 0])
    # generate_centering_paragraph(doc=doc, text="[EQUATION_PLACEHOLDER_3]", font_size=12)
    # generate_paragraph(doc=doc, text="    式中：满分是指考核环节k在课程目标m的满分。", font_size=12)
    # tmp_paragraph = generate_paragraph(doc=doc, text="（2）	根据各考核环节在总成绩中所占权重[EQUATION_PLACEHOLDER_4]", font_size=12)
    # tmp_paragraph = add_to_paragraph(paragraph=tmp_paragraph, text="，课程目标m在每个考核环节中的占比[EQUATION_PLACEHOLDER_5]", font_size=12, font_color=[0, 0, 0])
    # tmp_paragraph = add_to_paragraph(paragraph=tmp_paragraph, text="及其达成度[EQUATION_PLACEHOLDER_2]", font_size=12, font_color=[0, 0, 0])
    # tmp_paragraph = add_to_paragraph(paragraph=tmp_paragraph, text="，计算课程目标m的达成度[EQUATION_PLACEHOLDER_6]", font_size=12, font_color=[0, 0, 0])
    # tmp_paragraph = add_to_paragraph(paragraph=tmp_paragraph, text="：", font_size=12, font_color=[0, 0, 0])
    # generate_centering_paragraph(doc=doc, text="[EQUATION_PLACEHOLDER_7]", font_size=12)

    generate_paragraph(doc=doc, text="四、课程目标达成情况评价结果", font_size=12)
    generate_paragraph(doc=doc, text="1、计算各课程目标达成度", font_size=12)
    generate_complex_table(doc=doc, table_content=achieve_degree_table_content_7, mode='ACHIEVE_DEGREE',
                           sub_headings=achieve_degree_sub_headings, font_size=10.5)
    generate_paragraph(doc=doc, text="2、班级学生课程目标达成情况", font_size=12)
    generate_paragraph(doc=doc, text="    基于本班级所有学生课程目标达成情况成绩构成，四个课程目标达成情况散点图如下图所示：", font_size=12)

    # doc.add_page_break()  # new page
    for i, data in enumerate(figure_data):
        generate_figure(doc=doc, data=data, caption="图" + str(i + 1) + "  课程目标" + str(i + 1) + "学生达成情况")
    generate_blank_line(doc=doc, font_size=10.5)

    generate_paragraph(doc=doc, text="3、各课程目标达成度区间分布情况", font_size=12)
    generate_paragraph(doc=doc, text="    本课程的四个课程目标达成度分布情况如下表所示：", font_size=12)
    generate_regular_table(doc=doc, table_content=achieve_degree_distribution_table_content_8, font_size=10.5)
    generate_blank_line(doc=doc, font_size=10.5)
    generate_regular_table(doc=doc, table_content=achieve_degree_distribution_table_content_9, font_size=10.5)
    generate_blank_line(doc=doc, font_size=10.5)

    generate_paragraph(doc=doc, text="五、课程目标达成情况分析", font_size=12)
    generate_regular_table(doc=doc, table_content=analysis_table_content_10, font_size=10.5)
    generate_blank_line(doc=doc, font_size=10.5)

    current_date = datetime.datetime.now()
    generate_paragraph(doc=doc, text="  分析人：" + analyser_name + "                 审核人：            时间：" + str(
        current_date.year) + "年" + str(current_date.month) + "月" + str(current_date.day) + "日", font_size=10.5)

    for i in range(6):
        move_paragraph(doc=doc, from_index=0, to_index=28)

    # Save the document
    save_doc(doc=doc, pth=save_pth)

    # # should be written into the database OR as a dict for easy implementation
    # eq_dict = {
    #     "[EQUATION_PLACEHOLDER_1]": "S_{m,k}",
    #     "[EQUATION_PLACEHOLDER_2]": "L_{m,k}",
    #     "[EQUATION_PLACEHOLDER_3]": "L_{m,k}=\\frac{S_{m,k}}{满分}",
    #     "[EQUATION_PLACEHOLDER_4]": "W_k",
    #     "[EQUATION_PLACEHOLDER_5]": "P_{m,k}",
    #     "[EQUATION_PLACEHOLDER_6]": "V_m",
    #     "[EQUATION_PLACEHOLDER_7]": "V_m=\\frac{\sum_k(W_k*P_{m,k}*L_{m,k})}{\sum_k(W_k*P_{m,k})}",
    # }
    # insert_equations(docx_pth=save_pth, eq_dict=eq_dict)
    clear_tmp_file()

    return


def convert_bytesio_to_string(file_stream):
    # Ensure the stream's position is at the beginning
    file_stream.seek(0)
    # Read the entire content of the BytesIO object
    byte_data = file_stream.read()

    # Decode the bytes to a string using an appropriate encoding
    try:
        # Attempt to decode as 'utf-8' or another suitable encoding
        decode = 'utf-8'
        string_data = byte_data.decode('utf-8')
    except UnicodeDecodeError:
        # If decoding fails, use 'ISO-8859-1' which maps byte values directly to Unicode
        decode = 'ISO-8859-1'
        string_data = byte_data.decode('ISO-8859-1')

    return string_data, decode


def generate_docx_from_exist(
        source_pth: str,
        basic_info_table_content_1,
        achieve_degree_table_content_7,
        achieve_degree_sub_headings,
        figure_data,
        achieve_degree_distribution_table_content_8,
        achieve_degree_distribution_table_content_9,
        analysis_table_content_10,
        analyser_name: str,
        save_pth: str,
):
    if source_pth == save_pth:
        raise ValueError(
            'Input parameter save_pth is now the same with source_pth, which will override the source file and is forbidden.')

    doc = create_doc(source_pth=source_pth)

    # delete some required contents
    content_to_find = "计算各课程目标达成度"
    found_content = False
    elements_to_delete = []
    first_table_flag = True
    for i, element in enumerate(doc.element.body):
        if found_content and not element.tag.endswith('sectPr'):
            elements_to_delete.append(element)
        elif first_table_flag and element.tag.endswith('tbl'):
            first_table_flag = False
            elements_to_delete.append(element)
            to_index = i
        elif element.tag.endswith('p'):
            if content_to_find in element.text:
                found_content = True

    for element in elements_to_delete:
        # Remove the element from the document
        doc.element.body.remove(element)

    # generate_paragraph(doc=doc, text="四、课程目标达成情况评价结果", font_size=12)
    # generate_paragraph(doc=doc, text="1、计算各课程目标达成度", font_size=12)
    generate_complex_table(doc=doc, table_content=achieve_degree_table_content_7, mode='ACHIEVE_DEGREE',
                           sub_headings=achieve_degree_sub_headings, font_size=10.5)
    generate_paragraph(doc=doc, text="2、班级学生课程目标达成情况", font_size=12)
    generate_paragraph(doc=doc, text="    基于本班级所有学生课程目标达成情况成绩构成，四个课程目标达成情况散点图如下图所示：", font_size=12)

    # doc.add_page_break()  # new page
    for i, data in enumerate(figure_data):
        generate_figure(doc=doc, data=data, caption="图" + str(i + 1) + "  课程目标" + str(i + 1) + "学生达成情况")
    generate_blank_line(doc=doc, font_size=10.5)

    generate_paragraph(doc=doc, text="3、各课程目标达成度区间分布情况", font_size=12)
    generate_paragraph(doc=doc, text="    本课程的四个课程目标达成度分布情况如下表所示：", font_size=12)
    generate_regular_table(doc=doc, table_content=achieve_degree_distribution_table_content_8, font_size=10.5)
    generate_blank_line(doc=doc, font_size=10.5)
    generate_regular_table(doc=doc, table_content=achieve_degree_distribution_table_content_9, font_size=10.5)
    generate_blank_line(doc=doc, font_size=10.5)

    generate_paragraph(doc=doc, text="五、课程目标达成情况分析", font_size=12)
    generate_regular_table(doc=doc, table_content=analysis_table_content_10, font_size=10.5)
    generate_blank_line(doc=doc, font_size=10.5)

    current_date = datetime.datetime.now()
    generate_paragraph(doc=doc, text="  分析人：" + analyser_name + "                 审核人：            时间：" + str(
        current_date.year) + "年" + str(current_date.month) + "月" + str(current_date.day) + "日", font_size=10.5)

    generate_regular_table(doc=doc, table_content=basic_info_table_content_1, font_size=10.5)

    for i, element in enumerate(doc.element.body):
        if element.tag.endswith('tbl'):
            from_index = i

    move_paragraph(doc=doc, from_index=from_index, to_index=to_index)

    # Save the document
    save_doc(doc=doc, pth=save_pth)
    # Save and return as file stream
    file_stream = io.BytesIO()
    doc.save(file_stream)

    # file_stream, decode = convert_bytesio_to_string(file_stream)
    for i, element in enumerate(doc.element.body):
        print(element)

    clear_tmp_file()

    # return file_stream, decode
    return file_stream


def generate_docx_from_exist_finegrained(
        source_pth: str,
        basic_info_table_content_1,
        # target_and_index_table_content_2,
        # assess_prop_table_content_3,
        # assess_prop_sub_headings,
        # assess_way_table_content_4,
        # assess_way_sub_headings,
        detailed_prop_table_content_5,
        detailed_prop_sub_headings,
        # outline_table_content_6,
        # outline_sub_headings,
        achieve_degree_table_content_7,
        achieve_degree_sub_headings,
        figure_data,
        achieve_degree_distribution_table_content_8,
        achieve_degree_distribution_table_content_9,
        analysis_table_content_10,
        analyser_name: str,
        save_pth: str,
):
    if source_pth == save_pth:
        raise ValueError(
            'Input parameter save_pth is now the same with source_pth, which will override the source file and is forbidden.')

    doc = create_doc(source_pth=source_pth)

    # delete some required contents
    content_to_find = "计算各课程目标达成度"
    found_content = False
    elements_to_delete = []
    to_index = []
    # first_table_flag = True
    for i, element in enumerate(doc.element.body):
        if found_content and not element.tag.endswith('sectPr'):
            elements_to_delete.append(element)
        elif not found_content and element.tag.endswith('tbl'):
            elements_to_delete.append(element)
            to_index.append(i)
        elif element.tag.endswith('p'):
            if content_to_find in element.text:
                found_content = True

    tables_resume = []
    for element in elements_to_delete:
        if element.tag.endswith('tbl'):
            tables_resume.append(element)

    if len(tables_resume) == 10:
        ele = tables_resume[5]
        tables_resume = tables_resume[1: 4]
        tables_resume.append(ele)

    else:
        tables_resume = tables_resume[1: 5]

    elements_to_delete = [element for element in elements_to_delete if element not in tables_resume]
    for element in elements_to_delete:
        # Remove the element from the document
        doc.element.body.remove(element)

    # generate_paragraph(doc=doc, text="四、课程目标达成情况评价结果", font_size=12)
    # generate_paragraph(doc=doc, text="1、计算各课程目标达成度", font_size=12)
    generate_complex_table(doc=doc, table_content=achieve_degree_table_content_7, mode='ACHIEVE_DEGREE',
                           sub_headings=achieve_degree_sub_headings, font_size=10.5)
    generate_paragraph(doc=doc, text="2、班级学生课程目标达成情况", font_size=12)
    generate_paragraph(doc=doc, text="    基于本班级所有学生课程目标达成情况成绩构成，四个课程目标达成情况散点图如下图所示：", font_size=12)

    # doc.add_page_break()  # new page
    for i, data in enumerate(figure_data):
        generate_figure(doc=doc, data=data, caption="图" + str(i + 1) + "  课程目标" + str(i + 1) + "学生达成情况")
    generate_blank_line(doc=doc, font_size=10.5)

    generate_paragraph(doc=doc, text="3、各课程目标达成度区间分布情况", font_size=12)
    generate_paragraph(doc=doc, text="    本课程的四个课程目标达成度分布情况如下表所示：", font_size=12)
    generate_regular_table(doc=doc, table_content=achieve_degree_distribution_table_content_8, font_size=10.5)
    generate_blank_line(doc=doc, font_size=10.5)
    generate_regular_table(doc=doc, table_content=achieve_degree_distribution_table_content_9, font_size=10.5)
    generate_blank_line(doc=doc, font_size=10.5)

    generate_paragraph(doc=doc, text="五、课程目标达成情况分析", font_size=12)
    generate_regular_table(doc=doc, table_content=analysis_table_content_10, font_size=10.5)
    generate_blank_line(doc=doc, font_size=10.5)

    current_date = datetime.datetime.now()
    generate_paragraph(doc=doc, text="  分析人：" + analyser_name + "                 审核人：            时间：" + str(
        current_date.year) + "年" + str(current_date.month) + "月" + str(current_date.day) + "日", font_size=10.5)

    generate_regular_table(doc=doc, table_content=basic_info_table_content_1, font_size=10.5)
    # generate_regular_table(doc=doc, table_content=target_and_index_table_content_2, font_size=10.5)
    # generate_complex_table(doc=doc, table_content=assess_prop_table_content_3, mode='ASSESS_PROP', sub_headings=assess_prop_sub_headings, font_size=10.5)
    # generate_complex_table(doc=doc, table_content=assess_way_table_content_4, mode='ASSESS_WAY', sub_headings=assess_way_sub_headings, font_size=10.5)
    generate_complex_table(doc=doc, table_content=detailed_prop_table_content_5, mode='DETAILED_PROP',
                           sub_headings=detailed_prop_sub_headings, font_size=10.5)
    if len(to_index) == 5:
        generate_paragraph(doc=doc, text="    平时成绩、作业、期末考试各题目的课程目标详细占比如下：", font_size=10.5)
        generate_blank_line(doc=doc, font_size=10.5)
        generate_blank_line(doc=doc, font_size=10.5)
        generate_blank_line(doc=doc, font_size=10.5)
    # generate_complex_table(doc=doc, table_content=outline_table_content_6, mode='OUTLINE', sub_headings=outline_sub_headings, font_size=10.5)

    from_index = []
    for i, element in enumerate(doc.element.body):
        if element.tag.endswith('tbl'):
            from_index.append(i)

    from_index = from_index[-2:]

    if len(to_index) == 6:
        to_index = [to_index[0], to_index[4]]

        for i in range(len(from_index)):
            move_paragraph(doc=doc, from_index=from_index[i], to_index=to_index[i])

    else:
        move_paragraph(doc=doc, from_index=from_index[0], to_index=to_index[0])
        move_paragraph(doc=doc, from_index=from_index[1], to_index=to_index[4])
        move_paragraph(doc=doc, from_index=from_index[1] + 1, to_index=to_index[4] - 1)
        move_paragraph(doc=doc, from_index=from_index[1] + 2, to_index=to_index[4] + 2)
        move_paragraph(doc=doc, from_index=from_index[1] + 3, to_index=to_index[4] + 3)
        move_paragraph(doc=doc, from_index=from_index[1] + 4, to_index=to_index[4] - 1)

    # Save the document
    save_doc(doc=doc, pth=save_pth)
    # Save and return as file stream
    file_stream = io.BytesIO()
    doc.save(file_stream)

    # file_stream, decode = convert_bytesio_to_string(file_stream)
    # for i, element in enumerate(doc.element.body):
    #     print(element)

    clear_tmp_file()

    # return file_stream, decode
    return file_stream


if __name__ == '__main__':
    # generate_docx(
    # course_name='人工智能导论',
    # basic_info_table_content_1=[['课程名称', '人工智能导论', '课程代码', 'B58A0010'], ['授课学时', '64', '课程学分', '3']],
    # target_and_index_table_content_2=[['课程目标', '支撑的毕业要求指标点'], ['课程目标1：掌握计算机与人工智能基础知识，能对相关问题建立形式化模型并进行推演和分析；', '毕业要求1-3：掌握人工智能基本概念和Agent体系结构。掌握命题逻辑的语法、语用与推理。']],
    # assess_prop_table_content_3=[['课程目标1', '50%', '20%', '0%', '18'], ['课程目标2', '50%', '20%', '0%', '18'], ['课程目标3', '50%', '20%', '0%', '18'], ['课程目标4', '50%', '20%', '0%', '18'], ['合计', '50%', '20%', '0%', '18']],
    # assess_prop_sub_headings=['平时20%', '作业和实验40%', '期末40%'],
    # assess_way_table_content_4=[['课程目标1', '8次考勤', '1次大作业', '', '闭卷考试'], ['课程目标2', '', '1次大作业', '', '闭卷考试'], ['课程目标3', '8次考勤', '1次大作业', '', '闭卷考试'], ['课程目标4', '8次考勤', '1次大作业', '', '闭卷考试']],
    # assess_way_sub_headings=['平时', '作业和实验', '期末'],
    # detailed_prop_table_content_5=[['课程目标1', '50%', '20%', '20%', '10%', '30%', '', '', '', '', '', ''], ['课程目标2', '50%', '20%', '20%', '10%', '30%', '', '', '', '', '', ''], ['课程目标3', '50%', '20%', '20%', '10%', '30%', '', '', '', '', '', ''], ['课程目标4', '50%', '20%', '20%', '10%', '30%', '', '', '', '', '', '']],
    # detailed_prop_sub_headings=['作业\n（共4次）', '期末考试\n（共6题）'],
    # outline_table_content_6=[['课程目标1', '依据知识点答准程度（0%~100%）进行评分。', '根据考勤评分', '', ''], ['课程目标2', '依据知识点答准程度（0%~100%）进行评分。', '', '依据知识点答准程度（0%~100%）进行评分。', '部分正确：由评阅教师酌情给分'], ['课程目标3', '依据知识点答准程度（0%~100%）进行评分。', '', '依据知识点答准程度（0%~100%）进行评分。', '部分正确：由评阅教师酌情给分'], ['课程目标4', '', '根据考勤评分', '依据知识点答准程度（0%~100%）进行评分。', '部分正确：由评阅教师酌情给分']],
    # outline_sub_headings=['作业', '平时成绩', '期末考试'],
    # achieve_degree_table_content_7=[['课程目标1', '10', '10', '10', '10', '10', '10', '10', '10', '10', '10'], ['课程目标2', '10', '10', '10', '10', '10', '10', '10', '10', '10', '10'], ['课程目标3', '10', '10', '10', '10', '10', '10', '10', '10', '10', '10'], ['课程目标4', '10', '10', '10', '10', '10', '10', '10', '10', '10', '10']],
    # achieve_degree_sub_headings=['平时成绩', '过程性评价', '考试（期末）'],
    # figure_data=[[[0, 1], [1, 1], [2, 1], [3, 1], [4, 1], [5, 1], [6, 1]], [[0, 2], [1, 2], [2, 2], [3, 2], [4, 2], [5, 2], [6, 2]], [[0, 3], [1, 3], [2, 3], [3, 3], [4, 3], [5, 3], [6, 3]], [[0, 4], [1, 4], [2, 4], [3, 4], [4, 4], [5, 4], [6, 4]]],
    # achieve_degree_distribution_table_content_8=[['课程目标\n达成情况', '达成度介于[0,0.45]', '达成度介于[0.45,0.6)', '达成度介于[0.6,0.7)', '达成度介于[0.7,0.8)', '达成度介于[0.8,0.9)', '达成度介于[0.9,1.0]'], ['课程目标1', '1', '1', '1', '1', '1', '1'], ['课程目标2', '2', '2', '2', '2', '2', '2'], ['课程目标3', '3', '3', '3', '3', '3', '3'], ['课程目标4', '4', '4', '4', '4', '4', '4']],
    # achieve_degree_distribution_table_content_9=[['课程目标\n达成情况', '达成度介于[0,0.45]', '达成度介于[0.45,0.6)', '达成度介于[0.6,0.7)', '达成度介于[0.7,0.8)', '达成度介于[0.8,0.9)', '达成度介于[0.9,1.0]'], ['课程目标1', '1', '1', '1', '1', '1', '1'], ['课程目标2', '2', '2', '2', '2', '2', '2'], ['课程目标3', '3', '3', '3', '3', '3', '3'], ['课程目标4', '4', '4', '4', '4', '4', '4']],
    # analysis_table_content_10=[['课程小结', '(结合考核方式、期望结果、学生评价等，对各课程目标的达成情况进行逐项分析，对异常情况及达成情况欠佳者做出分析和说明）'], ['持续改进', '(结合考核方式、期望结果、学生评价等，对各课程目标的达成情况进行逐项分析，对异常情况及达成情况欠佳者做出分析和说明）']],
    # analyser_name='高志强',
    # save_pth='./example.docx',
    # )

    file_stream = generate_docx_from_exist_finegrained(
        source_pth='./exist3.docx',
        basic_info_table_content_1=[['课程名称', '人工智能导论', '课程代码', 'B58A0010'], ['授课学时', '64', '课程学分', '3']],
        # target_and_index_table_content_2=[['课程目标', '支撑的毕业要求指标点'], ['课程目标1：掌握计算机与人工智能基础知识，能对相关问题建立形式化模型并进行推演和分析；', '毕业要求1-3：掌握人工智能基本概念和Agent体系结构。掌握命题逻辑的语法、语用与推理。']],
        # assess_prop_table_content_3=[['课程目标1', '50%', '20%', '0%', '18'], ['课程目标2', '50%', '20%', '0%', '18'], ['课程目标3', '50%', '20%', '0%', '18'], ['课程目标4', '50%', '20%', '0%', '18'], ['合计', '50%', '20%', '0%', '18']],
        # assess_prop_sub_headings=['平时20%', '作业和实验40%', '期末40%'],
        # assess_way_table_content_4=[['课程目标1', '8次考勤', '1次大作业', '', '闭卷考试'], ['课程目标2', '', '1次大作业', '', '闭卷考试'], ['课程目标3', '8次考勤', '1次大作业', '', '闭卷考试'], ['课程目标4', '8次考勤', '1次大作业', '', '闭卷考试']],
        # assess_way_sub_headings=['平时', '作业和实验', '期末'],
        detailed_prop_table_content_5=[['课程目标1', '50%', '20%', '20%', '10%', '30%', '', '', '', '', '', ''],
                                       ['课程目标2', '50%', '20%', '20%', '10%', '30%', '', '', '', '', '', ''],
                                       ['课程目标3', '50%', '20%', '20%', '10%', '30%', '', '', '', '', '', ''],
                                       ['课程目标4', '50%', '20%', '20%', '10%', '30%', '', '', '', '', '', '']],
        detailed_prop_sub_headings=['平时成绩\n（共1次）', '作业\n（共4次）', '期末考试\n（共6题）'],
        # outline_table_content_6=[['课程目标1', '依据知识点答准程度（0%~100%）进行评分。', '根据考勤评分', '', ''], ['课程目标2', '依据知识点答准程度（0%~100%）进行评分。', '', '依据知识点答准程度（0%~100%）进行评分。', '部分正确：由评阅教师酌情给分'], ['课程目标3', '依据知识点答准程度（0%~100%）进行评分。', '', '依据知识点答准程度（0%~100%）进行评分。', '部分正确：由评阅教师酌情给分'], ['课程目标4', '', '根据考勤评分', '依据知识点答准程度（0%~100%）进行评分。', '部分正确：由评阅教师酌情给分']],
        # outline_sub_headings=['作业', '平时成绩', '期末考试'],
        achieve_degree_table_content_7=[['课程目标1', '10', '10', '10', '10', '10', '10', '10', '10', '10', '10'],
                                        ['课程目标2', '10', '10', '10', '10', '10', '10', '10', '10', '10', '10'],
                                        ['课程目标3', '10', '10', '10', '10', '10', '10', '10', '10', '10', '10'],
                                        ['课程目标4', '10', '10', '10', '10', '10', '10', '10', '10', '10', '10']],
        achieve_degree_sub_headings=['平时成绩', '过程性评价', '考试（期末）'],
        figure_data=[[[0, 1], [1, 0.81], [2, 0.85], [3, 0.92], [4, 1], [5, 1], [6, 1]],
                     [[0, 2], [1, 2], [2, 2], [3, 2], [4, 2], [5, 2], [6, 2]],
                     [[0, 3], [1, 3], [2, 3], [3, 3], [4, 3], [5, 3], [6, 3]],
                     [[0, 4], [1, 4], [2, 4], [3, 4], [4, 4], [5, 4], [6, 4]]],
        achieve_degree_distribution_table_content_8=[
            ['课程目标\n达成情况', '达成度介于[0,0.45]', '达成度介于[0.45,0.6)', '达成度介于[0.6,0.7)', '达成度介于[0.7,0.8)', '达成度介于[0.8,0.9)',
             '达成度介于[0.9,1.0]'], ['课程目标1', '1', '1', '1', '1', '1', '1'], ['课程目标2', '2', '2', '2', '2', '2', '2'],
            ['课程目标3', '3', '3', '3', '3', '3', '3'], ['课程目标4', '4', '4', '4', '4', '4', '4']],
        achieve_degree_distribution_table_content_9=[
            ['课程目标\n达成情况', '达成度介于[0,0.45]', '达成度介于[0.45,0.6)', '达成度介于[0.6,0.7)', '达成度介于[0.7,0.8)', '达成度介于[0.8,0.9)',
             '达成度介于[0.9,1.0]'], ['课程目标1', '1', '1', '1', '1', '1', '1'], ['课程目标2', '2', '2', '2', '2', '2', '2'],
            ['课程目标3', '3', '3', '3', '3', '3', '3'], ['课程目标4', '4', '4', '4', '4', '4', '4']],
        analysis_table_content_10=[['课程小结', '(结合考核方式、期望结果、学生评价等，对各课程目标的达成情况进行逐项分析，对异常情况及达成情况欠佳者做出分析和说明）'],
                                   ['持续改进', '(结合考核方式、期望结果、学生评价等，对各课程目标的达成情况进行逐项分析，对异常情况及达成情况欠佳者做出分析和说明）']],
        analyser_name='高志强',
        save_pth='./example.docx',
    )

    file_stream.seek(0)
    with open('./file_stream.docx', 'wb') as f:
        f.write(file_stream.read())
    file_stream.close()
