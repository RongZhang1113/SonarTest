# coding:utf-8
# 专委会
from docx import Document

from DataGeneration.ConferenceMaterialsGeneration.communal import docx_tpl_render, c2d, col_not_empty, date_handler, rm_dir
from DataGeneration.ConferenceMaterialsGeneration.communal import (
    jrxfz_result_dir, tmxc_result_dir, gljy_result_dir,
    snjr_result_dir, zlfz_result_dir, fxgl_result_dir, sj_result_dir, communal_template_dir
)
from DataGeneration.ConferenceMaterialsGeneration.communal import dsh_proposal_df, dsh_basis_factor_df, dsh_member_df, proposal_content_df
from DataGeneration.both_communal import logging

priority = {'独立董事': 4, '执行董事': 3, '职工董事': 2, '股权董事': 1}


def all_proposals(column, tp, res_dir):
    # 会议所有议案
    jie = dsh_basis_factor_df.query("项目 == '届'")[column].values[0]
    ci = dsh_basis_factor_df.query("项目 == '次'")[column].values[0]
    meeting_date = dsh_basis_factor_df.query("项目 == '会议日期'")[column].values[0]
    proposals = dsh_proposal_df[dsh_proposal_df[column] == '审议'][['议案名称', '附件', '董事会']].values.tolist()
    proposals_content = proposal_content_df[proposal_content_df[column] == '审议'][
        ['议案名称', '专门委员会议案内容']].values.tolist()
    n = 1
    for proposal in proposals:
        proposal_id = str(n).zfill(2)
        proposal_content = [content[1] for content in proposals_content if content[0] == proposal[0]][0]
        contents = {
            '届': jie,
            '序号': n,
            '会议日期': meeting_date,
            '议案名称': proposal[0],
            '附件': proposal[1],
            '议案类型': proposal[2],
            '正文': proposal_content,
        }
        n += 1
        proposal_dir = res_dir / f'{jie}董事会{column}{ci}会议议案'
        proposal_dir.mkdir(parents=True, exist_ok=True)
        docx_tpl_render(contents, "关于的议案.docx", proposal_dir / f"{proposal_id}关于{proposal[0]}的议案.docx", tp)


def conference_resolution(column, tp):
    # 会议决议
    jie = dsh_basis_factor_df.query("项目 == '届'")[column].values[0]
    ci = dsh_basis_factor_df.query("项目 == '次'")[column].values[0]
    meeting_date = c2d(dsh_basis_factor_df.query("项目 == '会议日期'")[column].values[0])
    meeting_method = dsh_basis_factor_df.query("项目 == '召开方式'")[column].values[0]
    notice_date = dsh_basis_factor_df.query("项目 == '通知日期'")[column].values[0]
    if isinstance(notice_date, int):
        notice_date = date_handler(notice_date)
    name = dsh_member_df[dsh_member_df[column] == '主任委员']['姓名'].values[0].replace(' ', '')
    name_nums = dsh_member_df[dsh_member_df[column].isin(['主任委员', '委员'])]['姓名'].count()
    proposals = dsh_proposal_df[dsh_proposal_df[column] == '审议']['议案名称'].values.tolist()
    text1 = f"    %s、关于%s的议案\n"
    text2 = f"    表决情况：同意{name_nums}票    反对0票    弃权0票\n"
    text3 = f"    审议结果：通过，提请董事会审议。"
    proposal_list = [
        [text1 % (x, name), text2, text3] if x == len(proposals) else [text1 % (x, name), text2, f"{text3}\n"]
        for x, name in enumerate(proposals, 1)
    ]
    contents = {
        '届': jie,
        '次': ci,
        '会议日期': meeting_date,
        '主任委员': name,
        '委员人数': name_nums,
        '召开方式': meeting_method,
        '通知日期': notice_date,
        'proposals': proposal_list,
        'nm': column
    }
    docx_tpl_render(contents, communal_template_dir / "董事会会议决议.docx",
                    f"{jie}董事会{column}{ci}会议决议.docx", tp=tp)


def meeting_signature(column, tp):
    # 会议签字页
    jie = dsh_basis_factor_df.query("项目 == '届'")[column].values[0]
    ci = dsh_basis_factor_df.query("项目 == '次'")[column].values[0]
    meeting_date = c2d(dsh_basis_factor_df.query("项目 == '会议日期'")[column].values[0])
    names = dsh_member_df[dsh_member_df[column] == '主任委员']['姓名'].values.tolist()
    wy_names = dsh_member_df[dsh_member_df[column] == '委员'][['姓名', '小类']].values.tolist()
    sort_names = sorted(wy_names, key=lambda x: priority[x[1]], reverse=True)
    extend_names = [i[0] for i in sort_names]
    names.extend(extend_names)
    contents = {
        '届': jie,
        '次': ci,
        '会议日期': meeting_date,
        'names': names,
        'nm': column
    }
    docx_tpl_render(contents, communal_template_dir / "董事会会议签字页.docx",
                    f"{jie}董事会{column}{ci}会议签字页.docx", tp=tp)


def conference_notice_agenda(column, tp):
    # 会议通知、会议议程
    jie = dsh_basis_factor_df.query("项目 == '届'")[column].values[0]
    ci = dsh_basis_factor_df.query("项目 == '次'")[column].values[0]
    yearly = dsh_basis_factor_df.query("项目 == '年度'")[column].values[0]
    meeting_date = dsh_basis_factor_df.query("项目 == '会议时间'")[column].values[0]
    addr = dsh_basis_factor_df.query("项目 == '会议地点'")[column].values[0]
    meeting_method = dsh_basis_factor_df.query("项目 == '召开方式'")[column].values[0]
    notice_date = dsh_basis_factor_df.query("项目 == '通知日期'")[column].values[0]
    if isinstance(notice_date, int):
        notice_date = date_handler(notice_date)
    proposals = dsh_proposal_df[dsh_proposal_df[column] == '审议']['议案名称'].values.tolist()
    bao_gao = dsh_proposal_df[dsh_proposal_df[column] == '报告']['议案名称'].values.tolist()
    proposal_list = [f"    {x}.关于{name}的议案。" if x == len(proposals) else f"    {x}.关于{name}的议案；\n"
                     for x, name in enumerate(proposals, 1)]
    bao_gao_list = [f"    {x}.{name}。" if x == len(bao_gao) else f"    {x}.{name}；\n"
                    for x, name in enumerate(bao_gao, 1)]
    # 会议议程相关
    name = dsh_member_df[dsh_member_df[column] == '主任委员'][['姓名', '职位']].values[0]
    if len(name) == 2 and name[1] == '董事长':
        name = f"{name[1]}{name[0].replace(' ', '')}"
    else:
        name = name[0].replace(' ', '')
    proposal_list1 = [f"{x}.关于{name}的议案。" if x == len(proposals) else f"{x}.关于{name}的议案；\n"
                      for x, name in enumerate(proposals, 1)]
    bao_gao_list1 = [f"{x}.{name}。" if x == len(bao_gao) else f"{x}.{name}；\n"
                     for x, name in enumerate(bao_gao, 1)]
    names = dsh_member_df[dsh_member_df[column] == '主任委员']['姓名'].values.tolist()
    wy_names = dsh_member_df[dsh_member_df[column] == '委员'][['姓名', '小类']].values.tolist()
    sort_names = sorted(wy_names, key=lambda x: priority[x[1]], reverse=True)
    extend_names = [i[0] for i in sort_names]
    names.extend(extend_names)
    names = '、'.join([i.replace(' ', '') for i in names])
    contents = {
        '届': jie,
        '次': ci,
        '年度': yearly,
        '会议时间': meeting_date,
        '地点': addr,
        '出席委员': names,
        '主任委员': name,
        '召开方式': meeting_method,
        'proposals': proposal_list,
        'bao_gao': bao_gao_list,
        'bao_gao1': bao_gao_list1,
        'proposals1': proposal_list1,
        '通知日期': notice_date,
        'nm': column
    }
    docx_tpl_render(contents, f"董事会{column}会议通知.docx",
                    f"{jie}董事会{column}{ci}会议通知.docx", tp)
    docx_tpl_render(contents, communal_template_dir / "董事会会议议程.docx",
                    f"{jie}董事会{column}{ci}会议议程.docx", tp)


def meeting_voting(column, tp, res_dir):
    # 会议表决票
    jie = dsh_basis_factor_df.query("项目 == '届'")[column].values[0]
    ci = dsh_basis_factor_df.query("项目 == '次'")[column].values[0]
    meeting_date = c2d(dsh_basis_factor_df.query("项目 == '会议日期'")[column].values[0])
    proposals = dsh_proposal_df[dsh_proposal_df[column] == '审议']['议案名称'].values.tolist()

    proposals = [[i, f"关于{j}的议案"] for i, j in enumerate(proposals, 1)]
    # if column in ['战略发展委员会', '风险管理委员会', '审计委员会']:
    #     proposals = [[i, f"关于{j}的议案"] for i, j in enumerate(proposals, 1)]
    # else:
    #     proposals = [f"{num2words(i)}、关于{j}的议案" for i, j in enumerate(proposals, 1)]
    names = dsh_member_df[dsh_member_df[column] == '主任委员']['姓名'].values.tolist()
    wy_names = dsh_member_df[dsh_member_df[column] == '委员'][['姓名', '小类']].values.tolist()
    sort_names = sorted(wy_names, key=lambda x: priority[x[1]], reverse=True)
    extend_names = [i[0] for i in sort_names]
    names.extend(extend_names)
    names = [i.replace(' ', '') for i in names]
    contents = {
        'pages': []
    }
    for name in names:
        contents.get('pages').append(
            {'届': jie, '次': ci, 'proposals': proposals, 'nm': column,
             '委员': name, '会议日期': meeting_date}
        )
    wy = ''
    if column in ['战略发展委员会', '风险管理委员会', '关联交易控制委员会', '三农金融服务委员会']:
        wy = '委员'
    docx_tpl_render(contents, communal_template_dir / "董事会会议表决票.docx",
                    f"{jie}董事会{column}{ci}会议{wy}表决票.docx", tp, break_text='会议日期')
    # 调整每页第一行的格式，居中显示
    doc = Document(res_dir / f"{jie}董事会{column}{ci}会议{wy}表决票.docx")
    for paragraph in doc.paragraphs:
        if paragraph.text.startswith(jie):
            paragraph.alignment = 1  # 居中
    doc.save(res_dir / f"{jie}董事会{column}{ci}会议{wy}表决票.docx")


def preside_over(column, tp):
    # 会议主持词
    jie = dsh_basis_factor_df.query("项目 == '届'")[column].values[0]
    ci = dsh_basis_factor_df.query("项目 == '次'")[column].values[0]
    meeting_method = dsh_basis_factor_df.query("项目 == '召开方式'")[column].values[0]
    name = dsh_member_df[dsh_member_df[column] == '主任委员'][['姓名', '职位']].values[0]
    if len(name) == 2 and name[1] == '董事长':
        name = f"{name[1]}{name[0].replace(' ', '')}"
    else:
        name = name[0].replace(' ', '')
    name_nums = dsh_member_df[dsh_member_df[column].isin(['主任委员', '委员'])]['姓名'].count()
    proposals = dsh_proposal_df[dsh_proposal_df[column] == '审议']['议案名称'].values.tolist()
    bao_gao = dsh_proposal_df[dsh_proposal_df[column] == '报告']['议案名称'].values.tolist()
    proposal_list = [
        f"    （议案{x}）：关于{name}的议案。\n" if x == len(proposals) else f"    （议案{x}）：关于{name}的议案；\n"
        for x, name in enumerate(proposals, 1)]
    bao_gao_list = [f"    {x}.{name}。\n" if x == len(bao_gao) else f"    {x}.{name}；\n"
                    for x, name in enumerate(bao_gao, 1)]
    contents = {
        '届': jie,
        '次': ci,
        '委员人数': name_nums,
        '主任委员': name,
        '召开方式': meeting_method,
        'nm': column,
        'proposals': proposal_list,
        'bao_gao': bao_gao_list,
    }
    docx_tpl_render(contents, communal_template_dir / "董事会会议主持词.docx",
                    f"{jie}董事会{column}{ci}会议主持词.docx", tp)


def meeting_minutes(column, tp):
    # 会议记录
    jie = dsh_basis_factor_df.query("项目 == '届'")[column].values[0]
    ci = dsh_basis_factor_df.query("项目 == '次'")[column].values[0]
    meeting_date = dsh_basis_factor_df.query("项目 == '会议时间'")[column].values[0]
    meeting_address = dsh_basis_factor_df.query("项目 == '会议地点'")[column].values[0]
    zrwy_name = dsh_member_df[dsh_member_df[column] == '主任委员']['姓名'].values[0].replace(' ', '')
    wy_name = dsh_member_df[dsh_member_df[column] == '委员']['姓名'].values.tolist()
    wy_name.insert(0, zrwy_name)
    wy_name = [i.replace(' ', '') for i in wy_name]
    chuxi_renyuan = '、'.join([f"委员{name}" if x else f"主任委员{name}" for x, name in enumerate(wy_name)])
    name_nums = len(wy_name)
    proposals = dsh_proposal_df[dsh_proposal_df[column] == '审议']['议案名称'].values.tolist()
    proposals_list = [
        f"    {x}.关于{name}的议案。" if x == len(proposals) else f"    {x}.关于{name}的议案；\n"
        for x, name in enumerate(proposals, 1)
    ]
    biaojue_jg = [
        f"    {x}.关于{name}的议案\n    {name_nums}票同意  0票反对  0票弃权" if x == len(
            proposals) else f"    {x}.关于{name}的议案\n    {name_nums}票同意  0票反对  0票弃权\n\n"
        for x, name in enumerate(proposals, 1)
    ]

    contents = {
        '届': jie,
        '次': ci,
        'nm': column,
        '会议时间': meeting_date,
        '会议地点': meeting_address,
        '出席人员': chuxi_renyuan,
        '主任委员': zrwy_name,
        'proposals': proposals_list,
        '委员人数': name_nums,
        'names': wy_name,
        'biaojue': biaojue_jg,
    }
    docx_tpl_render(contents, communal_template_dir / "董事会会议记录.docx",
                    f"{jie}董事会{column}{ci}会议会议记录.docx", tp)


def running():
    # 调用
    columns = [
        {'name': '战略发展委员会', 'tp': 3, 'f_dir': zlfz_result_dir},
        {'name': '风险管理委员会', 'tp': 4, 'f_dir': fxgl_result_dir},
        {'name': '审计委员会', 'tp': 5, 'f_dir': sj_result_dir},
        {'name': '关联交易控制委员会', 'tp': 6, 'f_dir': gljy_result_dir},
        {'name': '提名及薪酬委员会', 'tp': 7, 'f_dir': tmxc_result_dir},
        {'name': '三农金融服务委员会', 'tp': 8, 'f_dir': snjr_result_dir},
        {'name': '金融消费者权益保护委员会', 'tp': 9, 'f_dir': jrxfz_result_dir},
    ]
    for column in columns:
        rm_dir(column['f_dir'])
        if col_not_empty(dsh_basis_factor_df, column['name']):
            print(f'正在处理【{column["name"]}】的资料。。。')
            all_proposals(column['name'], column['tp'], column['f_dir'])
            conference_resolution(column['name'], column['tp'])
            meeting_signature(column['name'], column['tp'])
            conference_notice_agenda(column['name'], column['tp'])
            meeting_voting(column['name'], column['tp'], column['f_dir'])
            preside_over(column['name'], column['tp'])
            meeting_minutes(column['name'], column['tp'])
        else:
            print(f'基础要素表中【{column["name"]}】列为空，跳过。。。')
    print('处理完成！')


if __name__ == '__main__':
    running()
