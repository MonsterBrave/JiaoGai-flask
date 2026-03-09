import ast
import json
import traceback

import pandas as pd
from gevent import pywsgi
from flask import Flask,jsonify,request
from flask_cors import CORS
from flask_restful import Api, Resource, reqparse
from werkzeug.middleware.proxy_fix import ProxyFix

from service import classscoreService
from service import DllService,generate_info_docx
from PyPDF2 import PdfReader
import os
# do this before importing pylab or pyplot
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt


app = Flask(__name__)
CORS(app)
api = Api(app)



class CourseInfoController(Resource):
    def post(self):
        file=request.files['pdf_file']
        course=classscoreService.courseInfo(f=file)
        json_records=course.to_json(orient="records")
        return json_records


class UploadFileController(Resource):
    def post(self):
        file=request.files['pdf_file']
        course_id=request.form.get('course_id')
        term_name=request.form.get('term_name')
        teacher_name=request.form.get('teacher_name')
        stuscoreTable = classscoreService.getfile(
            f=file,
            course_id=course_id,
            term_name=term_name,
            teacher_name=teacher_name
        )
        json_records=stuscoreTable.to_json(orient="records")#以记录的方式返回，因此就是一条一条的数据
        return json_records

class UploadDetailScoreController(Resource):
    def post(self):
        file = request.files['xlsx_file']
        course_id = request.form.get('course_id')
        term_name = request.form.get('term_name')
        teacher_name = request.form.get('teacher_name')
        stuscoreTable = classscoreService.getDetailScore(
            file=file,
            course_id=course_id,
            term_name=term_name,
            teacher_name=teacher_name
        )
        json_records = stuscoreTable.to_json(orient="records")  # 以记录的方式返回，因此就是一条一条的数据
        return json_records


class DllConnect(Resource):
    def post(self):
        dll_path=request.form.get("dll_path")
        course_id=request.form.get("course_id")
        semester_name=request.form.get("semester_name")
        teacher_name=request.form.get("teacher_name")
        is_fine_config=request.form.get("is_fine_config")
        result=DllService.run_dll(
            dll_pth=dll_path,
            course_id=course_id,
            semester_name=semester_name,
            teacher_name=teacher_name,
            is_fine_config=is_fine_config
        )
        return result


class UploadApi(Resource):
    def post(self):
        """
        接收一个PDF文件，返回数据中包含PDF文件的第一页内容。
        文件数据需要包含在request -> body -> form-data中。
        """
        file = request.files['pdf_file']    # 获取form-data中的文件数据
        reader = PdfReader(file)
        page = reader.pages[0]
        text = page.extract_text()          # 解析pdf文件第一页内容

        return {'pdf_content': text}


class GenerateDocx(Resource):
    def post(self):
        """
        共需19条数据
        :return:
        """
        #source_pth = (os.path.normpath(request.form.get("source_pth"))).replace("\\", "/")
        #print("this_docx:",source_pth)
        course_name=request.form.get("course_name")
        basic_info_detail_table_content_1=json.loads(request.form.get("basic_info_table_content_1"))
        target_and_index_table_content_2=json.loads(request.form.get("target_and_index_table_content_2"))
        assess_prop_table_content_3=json.loads(request.form.get("assess_prop_table_content_3"))
        assess_prop_sub_headings=json.loads(request.form.get("assess_prop_sub_headings"))
        assess_way_table_content_4 = [['课程目标1', '8次考勤', '1次大作业', '', '闭卷考试'], ['课程目标2', '', '1次大作业', '', '闭卷考试'],
                                      ['课程目标3', '8次考勤', '1次大作业', '', '闭卷考试'], ['课程目标4', '8次考勤', '1次大作业', '', '闭卷考试']]
        assess_way_sub_headings =json.loads(request.form.get("assess_way_sub_headings"))
        detailed_prop_table_content_5=json.loads(request.form.get("detailed_prop_table_content_5"))
        detailed_prop_sub_headings=json.loads(request.form.get("detailed_prop_sub_headings"))
        outline_table_content_6 = [['课程目标1', '依据知识点答准程度（0%~100%）进行评分。', '根据考勤评分', '', ''],
                                   ['课程目标2', '依据知识点答准程度（0%~100%）进行评分。', '', '依据知识点答准程度（0%~100%）进行评分。',
                                    '部分正确：由评阅教师酌情给分'],
                                   ['课程目标3', '依据知识点答准程度（0%~100%）进行评分。', '', '依据知识点答准程度（0%~100%）进行评分。',
                                    '部分正确：由评阅教师酌情给分'],
                                   ['课程目标4', '', '根据考勤评分', '依据知识点答准程度（0%~100%）进行评分。', '部分正确：由评阅教师酌情给分']]
        outline_sub_headings = ['作业', '平时成绩', '期末考试']
        achieve_degree_table_content_7=json.loads(request.form.get("achieve_degree_table_content_7"))
        achieve_degree_sub_headings = ['平时成绩', '过程性评价', '考试（期末）']
        figure_data=json.loads(request.form.get("figure_data"))
        achieve_degree_distribution_table_content_8=json.loads(request.form.get("achieve_degree_distribution_table_content_8"))
        achieve_degree_distribution_table_content_9=json.loads(request.form.get("achieve_degree_distribution_table_content_9"))
        analysis_table_content_10=json.loads(request.form.get("analysis_table_content_10"))
        analyser_name=request.form.get("analyser_name")

        save_path_file=os.path.normpath(request.form.get("save_path"))
        save_path=save_path_file.replace("\\", "/")
        #save_path='D:/2024-Atan Laboratory/master1-semester2/Project-Teacher Exam Evaluate/研发文档/人工智能导论(双语)-高志强.docx'
        result=generate_info_docx.generate_docx( #origin_pth=source_pth,
                                                 course_name=course_name,
                                                 basic_info_table_content_1=basic_info_detail_table_content_1,
                                                 target_and_index_table_content_2=target_and_index_table_content_2,
                                                 assess_prop_table_content_3=assess_prop_table_content_3,
                                                 assess_prop_sub_headings=assess_prop_sub_headings,
                                                 assess_way_table_content_4=assess_way_table_content_4,
                                                 assess_way_sub_headings=assess_way_sub_headings,
                                                 detailed_prop_table_content_5=detailed_prop_table_content_5,
                                                 detailed_prop_sub_headings=detailed_prop_sub_headings,
                                                 outline_table_content_6=outline_table_content_6,
                                                 outline_sub_headings=outline_sub_headings,
                                                 achieve_degree_table_content_7=achieve_degree_table_content_7,
                                                 achieve_degree_sub_headings=achieve_degree_sub_headings,
                                                 figure_data=figure_data,
                                                 achieve_degree_distribution_table_content_8=achieve_degree_distribution_table_content_8,
                                                 achieve_degree_distribution_table_content_9=achieve_degree_distribution_table_content_9,
                                                 analysis_table_content_10=analysis_table_content_10,
                                                 analyser_name=analyser_name,
                                                 save_pth=save_path)
        return {'result': result}


class GenerateDocxByExist(Resource):
    def post(self):
        """
        共需10条数据
        :return:
        """
        #print("exist")
        source_pth=(os.path.normpath(request.form.get("source_pth"))).replace("\\","/")
        basic_info_detail_table_content_1=json.loads(request.form.get("basic_info_table_content_1"))
        #print(basic_info_detail_table_content_1)
        #target_and_index_table_content_2=json.loads(request.form.get("target_and_index_table_content_2"))
        #assess_prop_table_content_3=json.loads(request.form.get("assess_prop_table_content_3"))
        #assess_prop_sub_headings=json.loads(request.form.get("assess_prop_sub_headings"))
        #assess_way_table_content_4 = [['课程目标1', '8次考勤', '1次大作业', '', '闭卷考试'], ['课程目标2', '', '1次大作业', '', '闭卷考试'],
        #                              ['课程目标3', '8次考勤', '1次大作业', '', '闭卷考试'], ['课程目标4', '8次考勤', '1次大作业', '', '闭卷考试']]
        #assess_way_sub_headings = ['平时', '作业和实验', '期末']
        #detailed_prop_table_content_5=json.loads(request.form.get("detailed_prop_table_content_5"))
        #detailed_prop_sub_headings=json.loads(request.form.get("detailed_prop_sub_headings"))
        #outline_table_content_6 = [['课程目标1', '依据知识点答准程度（0%~100%）进行评分。', '根据考勤评分', '', ''],
        #                           ['课程目标2', '依据知识点答准程度（0%~100%）进行评分。', '', '依据知识点答准程度（0%~100%）进行评分。',
        #                            '部分正确：由评阅教师酌情给分'],
        #                           ['课程目标3', '依据知识点答准程度（0%~100%）进行评分。', '', '依据知识点答准程度（0%~100%）进行评分。',
        #                            '部分正确：由评阅教师酌情给分'],
        #                           ['课程目标4', '', '根据考勤评分', '依据知识点答准程度（0%~100%）进行评分。', '部分正确：由评阅教师酌情给分']]
        #outline_sub_headings = ['作业', '平时成绩', '期末考试']
        achieve_degree_table_content_7=json.loads(request.form.get("achieve_degree_table_content_7"))
        achieve_degree_sub_headings = json.loads(request.form.get("achieve_degree_sub_headings"))
        #print(achieve_degree_sub_headings)
        figure_data=json.loads(request.form.get("figure_data"))
        achieve_degree_distribution_table_content_8=json.loads(request.form.get("achieve_degree_distribution_table_content_8"))
        achieve_degree_distribution_table_content_9=json.loads(request.form.get("achieve_degree_distribution_table_content_9"))
        analysis_table_content_10=json.loads(request.form.get("analysis_table_content_10"))
        analyser_name=request.form.get("analyser_name")

        save_path_file=os.path.normpath(request.form.get("save_path"))
        save_path=save_path_file.replace("\\", "/")
        #save_path='D:/2024-Atan Laboratory/master1-semester2/Project-Teacher Exam Evaluate/研发文档/人工智能导论(双语)-高志强.docx'
        file_stream=generate_info_docx.generate_docx_from_exist(source_pth=source_pth,
                                                           basic_info_table_content_1=basic_info_detail_table_content_1,
                                                           achieve_degree_table_content_7=achieve_degree_table_content_7,
                                                           achieve_degree_sub_headings=achieve_degree_sub_headings,
                                                           figure_data=figure_data,
                                                           achieve_degree_distribution_table_content_8=achieve_degree_distribution_table_content_8,
                                                           achieve_degree_distribution_table_content_9=achieve_degree_distribution_table_content_9,
                                                           analysis_table_content_10=analysis_table_content_10,
                                                           analyser_name=analyser_name,
                                                           save_pth=save_path
                                                           )
        file_stream.seek(0)
        file_content = file_stream.read().decode('ISO-8859-1')
        #file_str=(file_stream.getvalue()).decode('utf-8')
        #print(file_content)
        return {'file_stream': file_content}


class GenerateDetailedDocxByExist(Resource):
    def post(self):
        """
        共需10条数据
        :return:
        """
        #print("exist")
        source_pth=(os.path.normpath(request.form.get("source_pth"))).replace("\\","/")
        basic_info_detail_table_content_1=json.loads(request.form.get("basic_info_table_content_1"))
        #target_and_index_table_content_2=json.loads(request.form.get("target_and_index_table_content_2"))
        #assess_prop_table_content_3=json.loads(request.form.get("assess_prop_table_content_3"))
        #assess_prop_sub_headings=json.loads(request.form.get("assess_prop_sub_headings"))
        #assess_way_table_content_4 = [['课程目标1', '8次考勤', '1次大作业', '', '闭卷考试'], ['课程目标2', '', '1次大作业', '', '闭卷考试'],
        #                              ['课程目标3', '8次考勤', '1次大作业', '', '闭卷考试'], ['课程目标4', '8次考勤', '1次大作业', '', '闭卷考试']]
        #assess_way_sub_headings = ['平时', '作业和实验', '期末']
        detailed_prop_table_content_5=json.loads(request.form.get("detailed_prop_table_content_5"))
        detailed_prop_sub_headings=json.loads(request.form.get("detailed_prop_sub_headings"))
        #outline_table_content_6 = [['课程目标1', '依据知识点答准程度（0%~100%）进行评分。', '根据考勤评分', '', ''],
        #                           ['课程目标2', '依据知识点答准程度（0%~100%）进行评分。', '', '依据知识点答准程度（0%~100%）进行评分。',
        #                            '部分正确：由评阅教师酌情给分'],
        #                           ['课程目标3', '依据知识点答准程度（0%~100%）进行评分。', '', '依据知识点答准程度（0%~100%）进行评分。',
        #                            '部分正确：由评阅教师酌情给分'],
        #                           ['课程目标4', '', '根据考勤评分', '依据知识点答准程度（0%~100%）进行评分。', '部分正确：由评阅教师酌情给分']]
        #outline_sub_headings = ['作业', '平时成绩', '期末考试']
        achieve_degree_table_content_7=json.loads(request.form.get("achieve_degree_table_content_7"))
        achieve_degree_sub_headings = json.loads(request.form.get("achieve_degree_sub_headings"))
        #print(achieve_degree_sub_headings)
        figure_data=json.loads(request.form.get("figure_data"))
        achieve_degree_distribution_table_content_8=json.loads(request.form.get("achieve_degree_distribution_table_content_8"))
        achieve_degree_distribution_table_content_9=json.loads(request.form.get("achieve_degree_distribution_table_content_9"))
        analysis_table_content_10=json.loads(request.form.get("analysis_table_content_10"))
        analyser_name=request.form.get("analyser_name")

        save_path_file=os.path.normpath(request.form.get("save_path"))
        save_path=save_path_file.replace("\\", "/")
        #save_path='D:/2024-Atan Laboratory/master1-semester2/Project-Teacher Exam Evaluate/研发文档/人工智能导论(双语)-高志强.docx'
        file_stream=generate_info_docx.generate_docx_from_exist_finegrained(source_pth=source_pth,
                                                                            basic_info_table_content_1=basic_info_detail_table_content_1,
                                                                            detailed_prop_table_content_5=detailed_prop_table_content_5,
                                                                            detailed_prop_sub_headings=detailed_prop_sub_headings,
                                                                            achieve_degree_table_content_7=achieve_degree_table_content_7,
                                                                            achieve_degree_sub_headings=achieve_degree_sub_headings,
                                                                            figure_data=figure_data,
                                                                            achieve_degree_distribution_table_content_8=achieve_degree_distribution_table_content_8,
                                                                            achieve_degree_distribution_table_content_9=achieve_degree_distribution_table_content_9,
                                                                            analysis_table_content_10=analysis_table_content_10,
                                                                            analyser_name=analyser_name,
                                                                            save_pth=save_path
                                                                            )
        file_stream.seek(0)
        file_content = file_stream.read().decode('ISO-8859-1')
        #file_str=(file_stream.getvalue()).decode('utf-8')
        #print(file_content)
        return {'file_stream': file_content}



api.add_resource(UploadApi, '/upload')
api.add_resource(UploadFileController,"/handlefile")
api.add_resource(UploadDetailScoreController,"/handleDetailFile")

api.add_resource(CourseInfoController,"/getcourse")
api.add_resource(GenerateDocx,"/generateDocx")
api.add_resource(GenerateDocxByExist,"/generateDocxByExist")
api.add_resource(GenerateDetailedDocxByExist,"/generateDetailedDocxByExist")


if __name__ == '__main__':
    server=pywsgi.WSGIServer(("127.0.0.1",5000),app)
    server.serve_forever()
    #app.run(host='127.0.0.1',port=5000)
    # try:
    #     print("服务启动")
    #     app.wsgi_app = ProxyFix(app.wsgi_app)
    #     #app.wsgi_app = ProxyFix(app.wsgi_app)
    #     app.config["JSON_SORT_KEYS"] = False
    #     app.config["JSON_AS_ASCII"] = False  # json中文处理
    #     server = pywsgi.WSGIServer(("127.0.0.1", 5000), app)  # 本机IP
    #     server.serve_forever()
    # except:
    #     print("服务启动失败" + traceback.format_exc())

