import pandas as pd

def getDetailScore(file):
    #path = r'D:\2024-Atan Laboratory\master1-semester2\Project-Teacher Exam Evaluate\研发文档\精细化配置\成绩单\人工智能导论-2022-详细成绩单.xlsx'
    frame=pd.read_excel(file)

    Id_column=frame.columns.get_loc("学号")
    Name_column=frame.columns.get_loc("姓名")
    Score_column=frame.columns.get_loc("考核项目")

    Id=frame.iloc[2:-2,Id_column]
    Id=Id.astype(int).astype(str).tolist()
    Name=frame.iloc[2:-2,Name_column].tolist()
    Score=frame.iloc[2:-2,Score_column:-1]
    Score_str=Score.apply(lambda x: pd.to_numeric(x)).round(2).astype(str)
    score_str=[]
    for index,row in Score_str.iterrows():
        score_str.append(row.values.tolist())

    stu_score=pd.DataFrame()
    stu_score_pattern = pd.DataFrame()

    header = ['courseId', 'studentName', 'studentId', 'termName', 'teacherName', 'score']
    for i in range(len(Id)):
        score = ' '.join(score_str[i])
        stu_score_pattern[header[0]] = ["B5842001"]
        stu_score_pattern[header[1]] = [Name[i]]
        stu_score_pattern[header[2]] = [Id[i]]
        stu_score_pattern[header[3]] = ["32544"]
        stu_score_pattern[header[4]] = ["我"]
        stu_score_pattern[header[5]] = [score]
        stu_score = pd.concat([stu_score, stu_score_pattern], ignore_index=True)

    return stu_score