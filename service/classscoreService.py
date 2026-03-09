import io

import pandas as pd
import pdfplumber
import re
import copy
import numpy as np


# def transferFile_old(file):
#     pdf_file = pdfplumber.open(file)
#     # 读取pdf内容
#     all_text = ''
#     for i, page in enumerate(pdf_file.pages):
#         text = page.extract_text()
#         all_text += text
#     all_text = all_text.split()
#     return all_text

# # 2025-03-15 ：ORIGIN
# # BUG：出现翻页后，第2页课程号会当作学号，因此对所有页的第一行都需要做额外处理
# # VERSION：1-Ver
# def transferFile(file):
#     pdf_file = pdfplumber.open(file)
#     # 读取pdf内容
#     text_list = []
#     first_page = pdf_file.pages[0]
#     first_text = first_page.extract_text()
#     first_lines = first_text.split("\n")[0]
#     text_list.append(first_lines.replace(" ",""))
#     # 获取第一页的剩余行并添加到列表
#     remaining_lines = first_text.split("\n")[1:]  # 提取剩余行
#     for line in remaining_lines:
#         text_list.extend(line.split())  # 逐行切分并添加到列表
#     for page in pdf_file.pages[1:]:
#         text = page.extract_text()
#         text_list += text.split()
#     return text_list

# # 2025-03-15: UPDATE
# # AUTHOR: JIAYI SUN
# # 更改：对每页首行都合并string
# # VERSION: 2-Ver
def transferFile(file):
    result = {
        "title":"",
        "course":"",
        "table":[]
    }
    title = []
    text_list = []
    with pdfplumber.open(file) as pdf_file:
        # 读取pdf内容
        for page_num,page in enumerate(pdf_file.pages):

            # ── 1. 按坐标提取标题（解决文字流顺序错乱问题）────────
            if page_num == 0:
                words = page.extract_words()  # 获取每个词及其坐标
                if words:
                    # 找到最小的 top 值（最靠近页面顶部）
                    min_top = min(w["top"] for w in words)
                    # 容差范围内（同一行）的词都属于标题行
                    tolerance = 5
                    title_words = [
                        w for w in words if abs(w["top"] - min_top) <= tolerance
                    ]
                    # 按 x0（水平位置）排序后拼接
                    title_words.sort(key=lambda w: w["x0"])
                    result["title"] = "".join(w["text"] for w in title_words)

            full_text = page.extract_text()
            if not full_text:
                continue
            all_lines = [line.strip() for line in full_text.split("\n") if line.strip()]
            print(all_lines)
            if page_num == 0:
                for line in all_lines:
                    if "课程名称" in line:
                        result["course"] = line
            # 获取第一页的剩余行并添加到列表
            for line in all_lines[1:]:
                result["table"].extend(line.split())
    print(result)
    return result

# def transferFile(file):
#     pdf_file=pdfplumber.open(file)
#     # 读取pdf内容
#     text_list = []
#     for page in pdf_file.pages[0:]:
#         first_text = page.extract_text()
#         first_lines = first_text.split("\n")[0]
#         text_list.append(first_lines.replace(" ",""))
#         # 获取第一页的剩余行并添加到列表
#         remaining_lines = first_text.split("\n")[1:]  # 提取剩余行
#         for line in remaining_lines:
#             text_list.extend(line.split())  # 逐行切分并添加到列表
#     print(text_list)
#     return text_list

#
# def transferFile(file):
#     result = {
#         "title": "",
#         "meta": {},
#         "headers": [],
#         "rows": []
#     }
#
#     with pdfplumber.open(file) as pdf_file:
#         for page_num, page in enumerate(pdf_file.pages):
#
#             # ── 1. 按坐标提取标题（解决文字流顺序错乱问题）────────
#             if page_num == 0:
#                 words = page.extract_words()  # 获取每个词及其坐标
#                 if words:
#                     # 找到最小的 top 值（最靠近页面顶部）
#                     min_top = min(w["top"] for w in words)
#                     # 容差范围内（同一行）的词都属于标题行
#                     tolerance = 5
#                     title_words = [
#                         w for w in words if abs(w["top"] - min_top) <= tolerance
#                     ]
#                     # 按 x0（水平位置）排序后拼接
#                     title_words.sort(key=lambda w: w["x0"])
#                     result["title"] = "".join(w["text"] for w in title_words)
#
#             # ── 2. 提取全文用于元信息 ─────────────────────────────
#             full_text = page.extract_text()
#             if not full_text:
#                 continue
#             all_lines = [line.strip() for line in full_text.split("\n") if line.strip()]
#
#             # ── 3. 提取元信息 ─────────────────────────────────────
#             for line in all_lines:
#                 if "课程名称" in line:
#                     result["meta"]["course_info"] = line
#
#             # ── 4. 提取表格 ───────────────────────────────────────
#             tables = page.extract_table()
#             if tables:
#                 if not result["headers"]:
#                     result["headers"] = tables[0]
#                 for row in tables[1:]:
#                     if any(cell and cell.strip() for cell in row):
#                         result["rows"].append(row)
#
#     print("标题:", result["title"])
#     print("元信息:", result["meta"])
#     print("表头:", result["headers"])
#     print(f"共 {len(result['rows'])} 条记录")
#
#     return result

# # 2025-09-10: INSERT
# # AUTHOR: JIAYI SUN
# # 新增了一个图片pdf处理，但是目前没有好的处理办法，后期再看
# # 使用情况：该版本未使用，保留
# from pdf2image import convert_from_path
# import pytesseract
#
# def extract_text_ocr(file):
#     # 从 FileStorage 读取字节
#     f = file.read()
#     file.seek(0)  # 回到文件开头，避免后面再读取出错
#
#     images = convert_from_path(f)
#     text_list = []
#     for img in images:
#         text = pytesseract.image_to_string(img, lang='chi_sim')  # 中文简体
#         text_list.extend(text.split("\n"))
#     return text_list


def parse_course_info(line):
    fields = {
        "course_id":      r"\((\w+)\)",                    # 课程编号
        "course_name":    r"\)\s*(\S+)",                   # 课程名称
        "teacher":        r"任课教师\s*(\S+)",              # 任课教师
        "credits":        r"学分数\s*(\d+)",                # 学分数
        "student_count":  r"人数[：:]\s*(\d+)",            # 人数
    }

    result = {}
    for key, pattern in fields.items():
        match = re.search(pattern, line)
        result[key] = match.group(1) if match else ""   # 匹配不到则置空

    return result

# # 2025-09-10: UPDATE
# # AUTHOR: JIAYI SUN
# # 更新匹配逻辑，保证不同的读取结果都可以正确匹配
def courseInfo(f):
    all_text = transferFile(f)
    print(all_text)
    header = ['courseId', 'courseCredits', 'termName', 'studentNum', 'teacherName']
    course = pd.DataFrame()
    title_pattern = r"\s*东南大学(\d{4}-\d{4})学年(.*?)学期学生成绩登记表\s*"
    title_match = re.search(title_pattern,all_text["title"])

    course_match = parse_course_info(all_text["course"])

    if title_match:
        year = title_match.group(1)
        term = title_match.group(2)
        if term == '春季':
            term = '3'
        if term == '秋季':
            term = '2'
    course[header[2]] = [year + "学年" + term + "学期"]
    if course_match:
        course[header[0]] = course_match["course_id"]
        course[header[1]] = course_match["credits"]
        course[header[3]] = course_match["student_count"]
        course[header[4]] = course_match["teacher"]


    # Year_pattern = r'\d{4}-\d{4}'
    # Term_pattern = r'(?<=学年).*?(?=学生成绩)'
    # Year = re.findall(Year_pattern, all_text["title"])
    # Term = re.findall(Term_pattern, all_text["title"])

    # if Term[0] == '春季学期' or Term[0] == '3学期':
    #     Term[0] = '3'
    # elif Term[0] == '秋季学期' or Term[0] == '2学期':
    #     Term[0] = '2'
    # else:
    #     Term[0] = '1'
    # course[header[2]] = [Year[0] + "学年"+Term[0]+"学期"]

    # for i in range(len(all_text)):
    #     if all_text[i] == '学号':
    #         break
    #     if "课程名称" in all_text[i]:
    #         course_id_pattern = r"(?<=\()[A-Z0-9]{8}"
    #         course_id = re.findall(course_id_pattern,all_text[i])
    #         if not course_id:
    #             #course_name_pattern = r"(?<=\))\D+"
    #             course_id = re.findall(course_id_pattern, all_text[i + 1])
    #         #course_name = re.findall(course_name_pattern, all_text[i + 1])
    #         course[header[0]] = [course_id[0]]
    #         #course[header[0]] = [course_name[0]]
    #     # 任课教师（两种情况）
    #     if "任课教师" in all_text[i]:
    #         # 情况1: "任课教师廖力"
    #         teacher_name = all_text[i].replace("任课教师", "").strip()
    #         if teacher_name:
    #             course["teacherName"] = [teacher_name]
    #         else:
    #             # 情况2: 下一行是老师名字
    #             if i + 1 < len(all_text):
    #                 course["teacherName"] = [all_text[i + 1].strip()]
    #     if "学分数" in all_text[i]:
    #         credit = re.findall(r"\d",all_text[i])
    #         if credit:
    #             course[header[1]] = credit
    #         else:
    #             credit = all_text[i + 1]
    #             course[header[1]] = [credit]
    #     if "人数" in all_text[i]:
    #         stu_num = re.findall(r"\d+",all_text[i])
    #         course[header[3]] = [stu_num[0]]
    print(course)
    return course



# # 2025-03-15: UPDATE
# # AUTHOR: JIAYI SUN
# # 更改：re.findall是单次匹配，使用re.compile匹配模式实现多次匹配；对字符串匹配, ^代表字符串头，$代表字符串尾，判断字符串是否完全匹配，使用一头一尾夹匹配模式
# # VERSION: 2-Ver
def handlefile(all_text):
    print(all_text)
    onedata = []
    stuscore_tb = []
    datalen = 0
    flag = 0
    id_pattern = re.compile(r'^[A-Z0-9]{8}$')
    i = 0
    n = len(all_text)
    while i < n:
        if id_pattern.match(all_text[i]):
            onedata.append(all_text[i])  # 将学号放入数据列表
            if flag == 0:
                i = i + 1
                while i<n and id_pattern.match(all_text[i]) is None:
                    datalen = datalen + 1  # 计算数据长度
                    onedata.append(all_text[i])
                    i = i+1
                onedata.pop()  # 弹出最后一个总评分数
                flag=1
            else:
                onedata = all_text[i:i + datalen]
                i = i + datalen
            stuscore_tb.append(copy.deepcopy(onedata))
            onedata.clear()
        else:
            i = i + 1
    return stuscore_tb




def getfile(f, course_id: str, term_name: str, teacher_name: str):
    all_text = transferFile(f)
    score_data = handlefile(all_text["table"])
    stu_score_pattern = pd.DataFrame()
    stu_score = pd.DataFrame()
    header = ['courseId', 'studentName', 'studentId', 'termName', 'teacherName', 'score']
    for item in score_data:
        score = item[2:]
        score = ' '.join(score)
        stu_score_pattern[header[0]] = [course_id]
        stu_score_pattern[header[1]] = [item[1]]
        stu_score_pattern[header[2]] = [item[0]]
        stu_score_pattern[header[3]] = [term_name]
        stu_score_pattern[header[4]] = [teacher_name]
        stu_score_pattern[header[5]] = [score]
        stu_score = pd.concat([stu_score, stu_score_pattern], ignore_index=True)
    print(stu_score)
    return stu_score




#
# def handlefile(all_text):
#     onedata = []
#     stuscore_tb = []
#     datalen = -1
#     id_pattern = r'[A-Z0-9]{8}'
#     i = 0
#     while i < len(all_text):
#         stu_id = re.findall(id_pattern, all_text[i])
#         if stu_id != [] and datalen == -1:
#             i = i+1
#             datalen = 0
#             course_id = re.findall(id_pattern, all_text[i])
#             continue
#         if stu_id != [] and datalen == 0:  # 第一次，需要统计数据出现次数
#             onedata.append(all_text[i])  # 将学号放入数据列表
#             i = i + 1
#             stu_id = re.findall(id_pattern, all_text[i])
#             while stu_id == []:
#                 datalen = datalen + 1  # 计算数据长度
#                 onedata.append(all_text[i])
#                 i = i + 1
#                 if i >= len(all_text):
#                     break
#                 stu_id = re.findall(id_pattern, all_text[i])  # 继续看下一个是否匹配
#             onedata.pop()  # 弹出最后一个总评分数
#             stuscore_tb.append(copy.deepcopy(onedata))
#             onedata.clear()
#         if stu_id != [] and datalen != 0:
#             onedata = all_text[i:i + datalen]
#             stuscore_tb.append(copy.deepcopy(onedata))
#             i = i + datalen
#             if i >= len(all_text):
#                 break
#             stu_id = re.findall(id_pattern, all_text[i])
#         else:
#             i = i + 1
#     return stuscore_tb
#



def getDetailScore(file,course_id: str, term_name: str, teacher_name: str):
    #path = r'D:\2024-Atan Laboratory\master1-semester2\Project-Teacher Exam Evaluate\研发文档\精细化配置\成绩单\人工智能导论-2022-详细成绩单.xlsx'
    frame=pd.read_excel(file)

    # 获取起始行与终止行
    start_row = -1;
    end_row = -1;
    for index, row in frame.iterrows():
        value = row[0]
        if pd.notnull(value) and int(value) == 1:
            start_row = index
        if pd.notnull(value) and np.issubdtype(type(value), np.number):
            end_row = index + 1

    # 令frame行数为start_row:end_row
    frame = frame.iloc[start_row:end_row, 1:]

    Id_column = frame.columns.get_loc("学号")
    Name_column = frame.columns.get_loc("姓名")

    Id = frame.iloc[:, Id_column]
    Id = Id.astype(int).astype(str).tolist()

    Name = frame.iloc[:, Name_column].tolist()

    start_col = -1
    for col in frame.columns:
        if all(frame[col].apply(lambda x: str(x).split('.')[0].isdigit() and 0.0 <= float(x) <= 100.0)):
            start_col = col
            break

    Score_column = frame.columns.get_loc(start_col)
    Score = frame.iloc[:, Score_column:-1]
    Score_float = Score.astype(float)
    Score_str = Score_float.apply(lambda x: pd.to_numeric(x).round(2).astype(str))
    score_str=[]
    for index,row in Score_str.iterrows():
        score_str.append(row.values.tolist())

    stu_score=pd.DataFrame()
    stu_score_pattern = pd.DataFrame()

    header = ['courseId', 'studentName', 'studentId', 'termName', 'teacherName', 'detailedScore']
    for i in range(len(Id)):
        score = ' '.join(score_str[i])
        stu_score_pattern[header[0]] = [course_id]
        stu_score_pattern[header[1]] = [Name[i]]
        stu_score_pattern[header[2]] = [Id[i]]
        stu_score_pattern[header[3]] = [term_name]
        stu_score_pattern[header[4]] = [teacher_name]
        stu_score_pattern[header[5]] = [score]
        stu_score = pd.concat([stu_score, stu_score_pattern], ignore_index=True)

    return stu_score