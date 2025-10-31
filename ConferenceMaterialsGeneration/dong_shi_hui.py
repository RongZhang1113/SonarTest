# coding:utf-8
# 董事会办公室：董事会辅助资料生成
import re

from docxtpl import RichText

from DataGeneration.ConferenceMaterialsGeneration.communal import (
    num2words, date_compute, docx_tpl_render, c2d, table_settings, df_check,
    col_not_empty, date_handler, dsh_result_dir, dsh_tpl_dir, rm_dir
)
from DataGeneration.ConferenceMaterialsGeneration.communal import (
    dsh_proposal_df, dsh_basis_factor_df, dsh_member_df, dsh_related_parties_df, proposal_content_df
)
from DataGeneration.both_communal import change_app, kill_excel, win_tip, copy_file, root_tpl_path, logging


def report_signature():
    # 独立董事述职报告签字页
    nian_du = dsh_basis_factor_df.query("项目 == '年度'")['董事会'].values[0]
    year_str = re.findall(r'\d+', nian_du)[0]
    yearly = f"{int(year_str) - 1}年度"
    # 会议时间
    meeting_time = c2d(dsh_basis_factor_df.query("项目 == '会议日期'")['董事会'].values[0])
    # 独立董事
    names = dsh_member_df.query("小类.isin(['独立董事', '离任独立董事'])")['姓名'].values.tolist()
    contents = {
        'pages': []
    }
    for name in names:
        contents.get('pages').append(
            {'独立董事': name, '年度': yearly, '会议时间': meeting_time}
        )
    docx_tpl_render(
        contents, "独立董事述职报告签字页.docx", f"{yearly}独立董事述职报告签字页.docx", break_text='会议时间')


def meeting_signature():
    # 董事会会议签到页、董事会会议决议签字页
    jie = dsh_basis_factor_df.query("项目 == '届'")['董事会'].values[0]
    ci = dsh_basis_factor_df.query("项目 == '次'")['董事会'].values[0]
    meeting_date = dsh_basis_factor_df.query("项目 == '会议日期'")['董事会'].values[0]
    # 出席董事
    names = dsh_member_df.query("大类 == '董事'")['姓名'].values.tolist()
    # 按照每行2人分组，最后一行不足两人时用空值补齐
    grouped_names = [
        names[i:i + 2] if len(names[i:i + 2]) == 2 else names[i:i + 2] + [''] for i in range(0, len(names), 2)
    ]
    # 两个文件的会议日期格式不一样，故设置两个变量分别替换
    contents = {
        '届': jie,
        '次': ci,
        '会议日期': meeting_date,
        '会议日期1': c2d(meeting_date),
        'name_list': grouped_names,
    }
    docx_tpl_render(contents, "董事会会议签到页.docx", f"{jie}董事会{ci}会议签到页.docx")
    docx_tpl_render(contents, "董事会会议决议签字页.docx", f"{jie}董事会{ci}会议决议签字页.docx")


def conference_invitation():
    # 董事会会议邀请函
    jie = dsh_basis_factor_df.query("项目 == '届'")['董事会'].values[0]
    ci = dsh_basis_factor_df.query("项目 == '次'")['董事会'].values[0]
    meeting_time = dsh_basis_factor_df.query("项目 == '会议时间'")['董事会'].values[0]
    # 通知日期根据会议日期往前推8天
    meeting_date = c2d(dsh_basis_factor_df.query("项目 == '会议日期'")['董事会'].values[0])
    notice_date = date_compute(meeting_date, 8)
    contents = {
        '届': jie,
        '次': ci,
        '会议时间': meeting_time,
        '会议日期': notice_date,
    }
    docx_tpl_render(contents, "董事会会议邀请函.docx", f"{jie}董事会{ci}会议邀请函.docx")


def reporting_commitment():
    # 内幕信息知情人报备承诺-董事长、董秘
    report_type = dsh_basis_factor_df.query("项目 == '定期报告类型'")['董事会'].values[0]
    names = dsh_member_df.query("职位.isin(['董事长', '董事会秘书'])")['姓名'].values.tolist()
    contents = {
        '报告类型': report_type,
        '董事长': names[0].replace(' ', ''),
        '董秘': names[1].replace(' ', ''),
    }
    docx_tpl_render(contents, "内幕信息知情人报备承诺-董事长、董秘.docx", "内幕信息知情人报备承诺-董事长、董秘.docx")


def signature():
    # 定期报告签字页
    report_type = dsh_basis_factor_df.query("项目 == '定期报告类型'")['董事会'].values[0]
    meeting_date = dsh_basis_factor_df.query("项目 == '会议时间'")['董事会'].values[0]
    name = dsh_member_df.query("职位 == '董事长'")['姓名'].values[0]
    contents = {
        '报告类型': report_type,
        '董事长': name.replace(' ', ''),
        '会议日期': meeting_date.split('(')[0]
    }
    docx_tpl_render(contents, "定期报告签字页.docx", f"{report_type}签字页.docx")


def all_proposals():
    # 董事会所有议案
    jie = dsh_basis_factor_df.query("项目 == '届'")['董事会'].values[0]
    ci = dsh_basis_factor_df.query("项目 == '次'")['董事会'].values[0]
    meeting_date = dsh_basis_factor_df.query("项目 == '会议日期'")['董事会'].values[0]
    proposals = dsh_proposal_df.query("董事会 == '审议'")[['序号', '议案名称', '附件']].values.tolist()
    proposals_content = proposal_content_df.query("董事会 == '审议'")[['议案名称', '议案内容']].values.tolist()
    proposals_a = dsh_proposal_df.query("股东会 == '是'")['议案名称'].values.tolist()
    n = 1  # 自动编号
    for proposal in proposals:
        flag = False
        if proposal[1] in proposals_a:
            flag = True
        proposal_content = [content[1] for content in proposals_content if content[0] == proposal[1]][0]
        proposal_id = str(n).zfill(2)
        contents = {
            '届': jie,
            '次': ci,
            # '序号': proposal[0],
            '序号': n,
            '会议日期': meeting_date,
            '议案名称': proposal[1],
            '附件': proposal[2],
            '正文': proposal_content,
            'flag': flag
        }
        n += 1
        docx_tpl_render(contents, "关于的议案.docx", f"{proposal_id}关于{proposal[1]}的议案.docx")


def confirm_advice():
    # 董事、高管的书面确认意见
    report_type = dsh_basis_factor_df.query("项目 == '定期报告类型'")['董事会'].values[0]
    meeting_date = dsh_basis_factor_df.query("项目 == '会议时间'")['董事会'].values[0]
    ds_names = dsh_member_df.query("大类 == '董事'")['姓名'].values.tolist()
    # js_names = member_df.query("大类 == '监事'")['姓名'].values.tolist()
    gg_names = dsh_member_df.query("大类 == '高管'")['姓名'].values.tolist()
    ds_names_grouped = [ds_names[i:i + 2] for i in range(0, len(ds_names), 2)]
    # js_names_grouped = [js_names[i:i + 2] for i in range(0, len(js_names), 2)]
    gg_names_grouped = [gg_names[i:i + 2] for i in range(0, len(gg_names), 2)]
    contents = {
        '报告类型': report_type,
        'ds_names': ds_names_grouped,
        # 'js_names': js_names_grouped,
        'gg_names': gg_names_grouped,
        '会议日期': meeting_date.split('(')[0]
    }
    docx_tpl_render(contents, "董事、高管的书面确认意见.docx", f"{report_type}董事、高管的书面确认意见.docx")


def conference_notice():
    # 董事会会议通知
    jie = dsh_basis_factor_df.query("项目 == '届'")['董事会'].values[0]
    ci = dsh_basis_factor_df.query("项目 == '次'")['董事会'].values[0]
    hui_qi = dsh_basis_factor_df.query("项目 == '会期'")['董事会'].values[0]
    notice_date = dsh_basis_factor_df.query("项目 == '通知日期'")['董事会'].values[0]
    if isinstance(notice_date, int):
        notice_date = date_handler(notice_date)
    meeting_method = dsh_basis_factor_df.query("项目 == '召开方式'")['董事会'].values[0]
    name = dsh_member_df.query("职位 == '董事长'")['姓名'].values[0]
    contacts = dsh_member_df.query("小类 == '联系人'")['姓名'].values.tolist()
    contacts = '、'.join(contacts)
    meeting_datetime = dsh_basis_factor_df.query("项目 == '会议时间'")['董事会'].values[0]
    addr = dsh_basis_factor_df.query("项目 == '会议地点'")['董事会'].values[0]
    deliberation_proposal = dsh_proposal_df.query("董事会 == '审议'")['议案名称'].values.tolist()
    deliberation_proposal_list = [f"    {i}.关于{row}的议案；\n" if i != len(
        deliberation_proposal) else f"    {i}.关于{row}的议案。" for i, row in enumerate(deliberation_proposal, 1)]
    report_proposal = dsh_proposal_df.query("董事会 == '报告'")['议案名称'].values.tolist()
    # report_proposal = proposal_df.query("董事会 == '报告'")[['序号', '议案名称']].values.tolist()
    report_proposal_list = [
        f"    {i}.{row}；\n" if i != len(report_proposal) else f"    {i}.{row}。"
        for i, row in enumerate(report_proposal, 1)
    ]
    # 反馈日期
    dt = dsh_basis_factor_df.query("项目 == '反馈日期'")['董事会'].values[0]
    if isinstance(dt, int):
        dt = date_handler(dt)

    contents = {
        '届': jie,
        '次': ci,
        '董事长': name.replace(' ', ''),
        '会议时间': meeting_datetime,
        '会议地点': addr,
        '会期': hui_qi,
        '召开方式': meeting_method,
        'sysx': deliberation_proposal_list,
        'bgsx': report_proposal_list,
        '联系人': contacts,
        '反馈日期': dt,
        '通知日期': notice_date,
    }
    docx_tpl_render(contents, "董事会会议会议通知.docx", f"{jie}董事会{ci}会议会议通知.docx")


def conference_resolution():
    # 董事会会议决议
    jie = dsh_basis_factor_df.query("项目 == '届'")['董事会'].values[0]
    ci = dsh_basis_factor_df.query("项目 == '次'")['董事会'].values[0]
    addr = dsh_basis_factor_df.query("项目 == '会议地点'")['董事会'].values[0]
    meeting_datetime = c2d(dsh_basis_factor_df.query("项目 == '会议日期'")['董事会'].values[0])
    notice_date = dsh_basis_factor_df.query("项目 == '通知日期'")['董事会'].values[0]
    if isinstance(notice_date, int):
        notice_date = date_handler(notice_date)
    meeting_method = dsh_basis_factor_df.query("项目 == '召开方式'")['董事会'].values[0]
    name = dsh_member_df.query("职位 == '董事长'")['姓名'].values[0]
    names_num = dsh_member_df.query("大类 == '董事'")['大类'].count()
    dt = dsh_basis_factor_df.query("项目 == '定期报告披露时间'")['董事会'].values[0]
    if isinstance(dt, int):
        dt = date_handler(dt)
    proposal = dsh_proposal_df.query("董事会 == '审议'")[['序号', '议案名称', '回避表决人']].values.tolist()
    gddh_proposal = dsh_proposal_df.query("董事会 == '审议' and 股东会 == '是'")[
        ['序号', '议案名称', '回避表决人']].values.tolist()
    dldh_proposal = dsh_proposal_df.query("董事会 == '审议' and 独立董事专门会议 == '审议'")[
        ['序号', '议案名称', '回避表决人']].values.tolist()
    proposal_list = []
    for x, row in enumerate(proposal):
        proposal_list.append([])
        proposal_list[x].append(f"    {num2words(x + 1)}、关于{row[1]}的议案\n")
        num = names_num
        if row[2]:
            num = names_num - int(row[2])
        if x == len(proposal) - 1:
            proposal_list[x].append(f"    本议案同意票{num}票，反对票0票，弃权票0票。")
        else:
            proposal_list[x].append(f"    本议案同意票{num}票，反对票0票，弃权票0票。\n")
        if row in gddh_proposal:
            if x == len(proposal) - 1:
                proposal_list[x].append(f"    本议案需提交股东会审议。")
            else:
                proposal_list[x].append(f"    本议案需提交股东会审议。\n")
        else:
            proposal_list[x].append("")
        if row in dldh_proposal:
            if x == len(proposal) - 1:
                proposal_list[x].append(f"    独立董事对此事项召开了独立董事专门会议并发表了同意的审核意见。")
            else:
                proposal_list[x].append(f"    独立董事对此事项召开了独立董事专门会议并发表了同意的审核意见。\n")
        else:
            proposal_list[x].append("")
    contents = {
        '届': jie,
        '次': ci,
        '董事长': name.replace(' ', ''),
        '会议日期': meeting_datetime,
        '会议地点': addr,
        '董事人数': names_num,
        '召开方式': meeting_method,
        '通知日期': notice_date,
        '披露日期': dt,
        'proposal_list': proposal_list
    }
    docx_tpl_render(contents, "董事会会议决议.docx", f"{jie}董事会{ci}会议决议.docx")


def conference_agenda():
    # 董事会会议议程
    jie = dsh_basis_factor_df.query("项目 == '届'")['董事会'].values[0]
    ci = dsh_basis_factor_df.query("项目 == '次'")['董事会'].values[0]
    meeting_datetime = dsh_basis_factor_df.query("项目 == '会议时间'")['董事会'].values[0]
    addr = dsh_basis_factor_df.query("项目 == '会议地点'")['董事会'].values[0]
    report_type = dsh_basis_factor_df.query("项目 == '定期报告类型'")['董事会'].values[0]
    name = dsh_member_df.query("职位 == '董事长'")['姓名'].values[0]
    spokesman = df_check(dsh_member_df.query("小类 == '发言'")['姓名'])
    hang_zhang = dsh_member_df.query("职位 == '行长'")['姓名'].values[0]
    names_num = dsh_member_df.query("大类 == '董事'")['大类'].count()
    first_proposal = dsh_proposal_df.query(
        "董事会 == '审议' and 序号 == 1")['议案名称'].values[0].replace('《', '').replace('》', '')
    other_proposals = dsh_proposal_df.query("董事会 == '审议' and 序号 != 1")[['序号', '议案名称']].values.tolist()
    cg_yi_an = dsh_proposal_df.query(
        "董事会 == '审议' and 序号 != 1 and 类型 == '常规'")[['序号', '议案名称']].values.tolist()
    other_proposal_type_revision = dsh_proposal_df.query(
        "董事会 == '审议' and 序号 != 1 and 类型 == '修订'")[['序号', '议案名称']].values.tolist()
    other_proposal_general_meeting = dsh_proposal_df.query(
        "董事会 == '审议' and 序号 != 1 and 股东会 == '是'")[['序号', '议案名称']].values.tolist()
    sy_number = dsh_proposal_df.query("董事会 == '审议'")['议案名称'].count()
    bg_number = dsh_proposal_df.query("董事会 == '报告'")['议案名称'].count()
    sy_bg_text = ''
    if sy_number and bg_number:
        sy_bg_text = f"审议议案{sy_number}项，听取报告{bg_number}项。"
    elif sy_number:
        sy_bg_text = f"审议议案{sy_number}项。"
    elif bg_number:
        sy_bg_text = f"听取报告{bg_number}项。"
    other_proposal_list = []
    n = 1
    yellow_text = RichText(f"本次会议修订了{num2words(len(other_proposal_type_revision))}个制度。\n", highlight='yellow')
    for i, row in enumerate(other_proposals):
        other_proposal_list.append([])
        if row in other_proposal_type_revision and n == 1:  # 在第一个修订议案前增加提示文字
            other_proposal_list[i].append(f"    {yellow_text}")
            n += 1
        else:
            other_proposal_list[i].append('')
        if i == len(other_proposals) - 1:  # 最后一个议案后不加换行
            other_proposal_list[i].append(f"    （议案{i + 2}）关于{row[1]}的议案。")
        else:
            other_proposal_list[i].append(f"    （议案{i + 2}）关于{row[1]}的议案；\n")
        if row in other_proposal_general_meeting:  # 是否要股东会审议
            if i == len(other_proposals) - 1:
                other_proposal_list[i].append('    该议案需提交股东会审议。')
            else:
                other_proposal_list[i].append('    该议案需提交股东会审议。\n')
        else:
            other_proposal_list[i].append('')
        if i == len(cg_yi_an) - 1:  # 最后一个常规议案后增加说明文字
            other_proposal_list[i].append(
                # f'    以上议案{cg_yi_an[0][0]}至议案{cg_yi_an[-1][0]}为常规议案，议案材料已提前发给各位董事，请大家审议。\n')
                f'    以上议案{2}至议案{len(cg_yi_an) + 1}为常规议案，议案材料已提前发给各位董事，请大家审议。\n')
        else:
            other_proposal_list[i].append('')

    report_proposal = dsh_proposal_df.query("董事会 == '报告'")['议案名称'].values.tolist()
    # report_proposal = proposal_df.query("董事会 == '报告'")[['序号', '议案名称']].values.tolist()
    report_proposal_list = [f"    {i}.{row}；\n" if i != len(report_proposal) else f"    {i}.{row}。"
                            for i, row in enumerate(report_proposal, 1)]
    contents = {
        '届': jie,
        '次': ci,
        '董事长': name.replace(' ', ''),
        '会议时间': meeting_datetime,
        '议案报告': sy_bg_text,
        '会议地点': addr,
        '董事人数': names_num,
        '报告类型': report_type,
        '报告数量': len(report_proposal),
        '发言人': spokesman,
        '行长': hang_zhang,
        '议案1': first_proposal,
        'other_proposals': other_proposal_list,
        'baogao_list': report_proposal_list,
    }
    docx_tpl_render(contents, "董事会会议会议议程.docx", f"{jie}董事会{ci}会议会议议程.docx")


def conference_agenda_xlsx():
    # 会议议程（打印）
    jie = dsh_basis_factor_df.query("项目 == '届'")['董事会'].values[0]
    ci = dsh_basis_factor_df.query("项目 == '次'")['董事会'].values[0]
    meeting_datetime = dsh_basis_factor_df.query("项目 == '会议时间'")['董事会'].values[0]
    meeting_datetime = re.sub(r'[（(].*[)）]', ' ', meeting_datetime)
    chairman = dsh_member_df.query("职位 == '董事长'")['姓名'].values[0].replace(' ', '')
    president = dsh_member_df.query("职位 == '行长'")['姓名'].values[0].replace(' ', '')
    proposals = dsh_proposal_df.query("董事会 == '审议'")['议案名称'].values.tolist()
    other_proposals = [[i, f"关于{proposal}的议案——议案{i + 1}"] for i, proposal in enumerate(proposals, 1)]
    fp = copy_file(dsh_tpl_dir, '会议议程（打印）.xlsx', dsh_result_dir, f'{jie}董事会{ci}会议议程（打印）.xlsx')
    if not fp:
        return '董事会【会议议程】资料生成失败！文件拷贝异常。'
    try:
        app = change_app()
        wb = app.books.open(fp)
        ws = wb.sheets[0]
        ws.range('A1').value = f"江阴银行{jie}董事会{ci}会议议程"
        ws.range('A1').font.bold = True
        ws.range('A2').value = f"（{meeting_datetime}）"
        ws.range('A5').value = f"议程一：{president}行长作{proposals[0].replace('《', '').replace('》', '')}"
        ws.range('A6').value = f"议程二：{chairman}董事长解释各项议案"
        ws.range('A5:A6').font.bold = True
        insert_num = 7 + len(proposals) - 2  # 7-是前7行；2-是除议案1及原有的第7行之外的其他所需行
        ws.range("7:7").copy()  # 复制第7行的样式，执行插入时会被带入
        ws.range(f"7:{insert_num}").insert(shift="down")
        ws.range("A7").options(transpose=False).value = other_proposals
        wb.save()
        wb.close()
        app.quit()
    except Exception as e:
        print(f"生成董事会【会议议程】文件时发生错误: {e}")
        kill_excel()


def conference_voting(step_num1, step_num2):
    # 表决票
    jie = dsh_basis_factor_df.query("项目 == '届'")['董事会'].values[0]
    ci = dsh_basis_factor_df.query("项目 == '次'")['董事会'].values[0]
    meeting_date = c2d(dsh_basis_factor_df.query("项目 == '会议日期'")['董事会'].values[0])
    proposals = dsh_proposal_df.query("董事会 == '审议'")[['序号', '议案名称']].values.tolist()
    proposals = [[i, f"关于{proposal[1]}的议案"] for i, proposal in enumerate(proposals, 1)]
    x_df = dsh_proposal_df.query("议案名称.str.contains('日常关联交易预计额度')")
    names = dsh_member_df.query("大类 == '董事'")['姓名'].values.tolist()
    names = [i.replace(' ', '') for i in names]
    related_parties = dsh_related_parties_df.columns[0]
    related_parties_proposal = dsh_related_parties_df.iloc[0:, 0:5].values.tolist()
    has_related_parties = True
    if x_df.empty or len(related_parties_proposal) == 1:
        has_related_parties = False
    contents = {
        'pages': [],
        'pages2': [],
    }
    # 议案表决票
    for name in names:
        for i in range(0, len(proposals), step_num1):
            contents.get('pages').append(
                {'届': jie,
                 '次': ci,
                 '会议日期': meeting_date,
                 '委员': name,
                 'proposals': proposals[i: i + step_num1],
                 }
            )
    # 关联交易表决票
    if has_related_parties:
        for n in names:
            for i in range(0, len(related_parties_proposal), step_num2):
                contents.get('pages2').append(
                    {'届': jie,
                     '次': ci,
                     '会议日期': meeting_date,
                     '董事': n,
                     'glf_list': related_parties_proposal[i: i + step_num2],
                     '关联方': related_parties
                     }
                )
    docx_tpl_render(contents, "董事会会议表决票.docx", f"{jie}董事会{ci}会议表决票.docx", break_text='会议日期')


def power_of_attorney():
    # 授权委托书
    jie = dsh_basis_factor_df.query("项目 == '届'")['董事会'].values[0]
    ci = dsh_basis_factor_df.query("项目 == '次'")['董事会'].values[0]
    meeting_date = c2d(dsh_basis_factor_df.query("项目 == '会议日期'")['董事会'].values[0])
    proposals = dsh_proposal_df.query("董事会 == '审议'")['议案名称'].values.tolist()
    proposals = [[x, f"关于{proposal}的议案"] for x, proposal in enumerate(proposals, 1)]
    contents = {
        '届': jie,
        '次': ci,
        '会议日期': meeting_date,
        'proposals': proposals,
    }
    docx_tpl_render(contents, "董事会会议授权书.docx", f"{jie}董事会{ci}会议授权书.docx")


def front_cover():
    # 封面
    jie = dsh_basis_factor_df.query("项目 == '届'")['董事会'].values[0]
    ci = dsh_basis_factor_df.query("项目 == '次'")['董事会'].values[0]
    meeting_date = dsh_basis_factor_df.query("项目 == '会议日期'")['董事会'].values[0]
    meeting_date1 = date_compute(c2d(meeting_date), 1)
    str_date = [num2words(int(i)) for i in re.findall(r'\d+', meeting_date1)]
    meeting_date1 = f"{str_date[0]}年{str_date[1]}月{str_date[2]}日"
    wyh_list = [
        '战略发展委员会', '风险管理委员会', '审计委员会', '关联交易控制委员会',
        '提名及薪酬委员会', '三农金融服务委员会', '金融消费者权益保护委员会'
    ]
    contents = {
        '届': jie,
        '次': ci,
        '会议日期': meeting_date,
        '会议日期1': meeting_date1,
    }
    for x, i in enumerate(wyh_list, 1):
        other_jie = dsh_basis_factor_df.query("项目 == '届'")[i].values[0]
        other_meeting_date = dsh_basis_factor_df.query("项目 == '会议日期'")[i].values[0]
        contents[f'jie{x}'] = other_jie
        contents[f'date{x}'] = other_meeting_date
    docx_tpl_render(contents, "封面模板.docx", "会议封面.docx")


def training_signin():
    # 培训签到
    meeting_date = dsh_basis_factor_df.query("项目 == '会议日期'")['董事会'].values[0]
    # 按照每行2人分组，最后一行不足两人时用空值补齐
    names = dsh_member_df.query("大类 == '董事'")['姓名'].values.tolist()
    ds_grouped_names = [
        names[i:i + 2] if len(names[i:i + 2]) == 2 else names[i:i + 2] + [''] for i in range(0, len(names), 2)
    ]
    # names = member_df.query("大类 == '监事'")['姓名'].values.tolist()
    # js_grouped_names = [
    #     names[i:i + 2] if len(names[i:i + 2]) == 2 else names[i:i + 2] + [''] for i in range(0, len(names), 2)
    # ]
    names = dsh_member_df.query("大类 == '高管'")['姓名'].values.tolist()
    gg_grouped_names = [
        names[i:i + 2] if len(names[i:i + 2]) == 2 else names[i:i + 2] + [''] for i in range(0, len(names), 2)
    ]

    contents = {
        '会议日期': meeting_date,
        'name_list1': ds_grouped_names,
        # 'name_list2': js_grouped_names,
        'name_list3': gg_grouped_names,
    }
    docx_tpl_render(contents, "培训签到页.docx", "培训签到页.docx")


def report_memorandum():
    # 报告备忘录
    dq_bg = dsh_basis_factor_df.query("项目 == '定期报告类型'")['董事会'].values[0]
    bg_date = df_check(dsh_basis_factor_df.query("项目 == '定期报告披露时间'")['董事会'])
    if isinstance(bg_date, int):
        bg_date = date_handler(bg_date)
    dsh_date = df_check(dsh_basis_factor_df.query("项目 == '会议时间'")['董事会']).split('(')[0]
    sj_date = df_check(dsh_basis_factor_df.query("项目 == '会议时间'")['审计委员会']).split('(')[0]
    contents = {
        '报告类型': dq_bg,
        '审计会议时间': sj_date,
        '董事会会议时间': dsh_date,
        '报告披露时间': bg_date,
    }
    docx_tpl_render(contents, "报告备忘录.docx", "报告备忘录.docx")


def dsh_data_backend():
    # 数据补录
    column_value_list = dsh_basis_factor_df.columns.values.tolist()[1:]
    dsh_member_query_df = dsh_member_df.query("大类.isin(['董事', '监事', '高管'])")
    sheet1_all_rows = []
    sheet2_all_rows = []
    first_ele = ''
    for column_value in column_value_list:
        if not col_not_empty(dsh_basis_factor_df, column_value):
            continue
        year = dsh_basis_factor_df.query("项目 == '年度'")[column_value].values[0]
        year_digit = re.findall(r'\d+', year)[0]
        jie = dsh_basis_factor_df.query("项目 == '届'")[column_value].values[0]
        jie_digit = re.findall(r'\d+', c2d(jie))[0]
        ci = dsh_basis_factor_df.query("项目 == '次'")[column_value].values[0]
        meeting_date = dsh_basis_factor_df.query("项目 == '会议日期'")[column_value].values[0]
        meeting_address = dsh_basis_factor_df.query("项目 == '会议地点'")[column_value].values[0]
        meeting_method = dsh_basis_factor_df.query("项目 == '召开方式'")[column_value].values[0]
        if column_value == '董事会':
            first_ele = f"{year}{jie}董事会{ci}会议"
        row_data = [
            first_ele, column_value, year_digit, jie_digit, ci, c2d(meeting_date), meeting_address, meeting_method
        ]
        proposals = dsh_proposal_df.query(f"{column_value}.isin(['审议', '报告'])")[
            ['议案名称', column_value, '附件']].values.tolist()
        proposal_content = proposal_content_df.query(f"{column_value}.isin(['审议', '报告'])")[
            '议案内容'].values.tolist()
        zip_var = list(zip(proposals, proposal_content))
        proposals_list = [[*i[0], i[1]] for i in zip_var]
        for i in proposals_list:
            tmp = []
            tmp.extend(row_data)
            tmp.extend(i)
            sheet1_all_rows.append(tmp)

    dsh_columns = dsh_member_query_df.columns.values.tolist()
    for i, r in dsh_member_query_df.iterrows():
        l_a = r.values.tolist()
        x = [i for i in l_a[5:] if i]
        if len(x) >= 1:
            for n, j in enumerate(l_a[5:]):
                if j:
                    row_data = [first_ele, r[1], r[2], r[3], '', dsh_columns[n + 5], j, '']
                    sheet2_all_rows.append(row_data)
        else:
            row_data = [first_ele, r[1], r[2], r[3], '', '', '', '']
            sheet2_all_rows.append(row_data)

    # 文件拷贝、生成
    fp = copy_file(root_tpl_path, '数据补录.xlsx', dsh_result_dir, f'数据补录.xlsx')
    if not fp:
        return '【数据补录】资料生成失败！文件拷贝异常。'
    try:
        app = change_app()
        wb = app.books.open(fp)
        ws1 = wb.sheets[0]
        ws1.range("A2").options(transpose=False).value = sheet1_all_rows
        ws2 = wb.sheets[1]
        ws2.range("A2").options(transpose=False).value = sheet2_all_rows
        wb.save()
        wb.close()
        app.quit()
    except Exception as e:
        print(f"【数据补录】文件时发生错误: {e}")
        kill_excel()


def proposals_summary():
    # 议案汇总
    dsh_proposal_query_df = dsh_proposal_df.query("议案名称.notnull()")
    dsh_meeting_date = dsh_basis_factor_df.query("项目 == '会议时间'")['董事会'].values[0]
    dsh_meeting_date = re.split('[( （]', dsh_meeting_date)[0].strip()
    all_wyh = [
        '战略发展委员会', '风险管理委员会', '审计委员会', '关联交易控制委员会', '提名及薪酬委员会',
        '三农金融服务委员会', '金融消费者权益保护委员会', '独立董事专门会议'
    ]
    write_data = []  # 所有待写入数据行
    sheet2_data = []  # 第二个sheet待写入数据行
    for i, r in dsh_proposal_query_df.iterrows():
        row_data = [f"关于{r['议案名称']}的议案", r['董事会']]
        flag = True
        for x in all_wyh:
            tmp_data = row_data.copy()
            if r[x]:  # 对应的委员会是否有值
                meeting_dates = dsh_basis_factor_df.query("项目 == '会议时间'")[x].values
                if len(meeting_dates) > 0:
                    meeting_date = meeting_dates[0]
                else:
                    meeting_date = ''
                meeting_date = re.split('[( （]', meeting_date)[0].strip()
                tmp_data.extend([x, r[x], r['股东会'], r['责任部门'], dsh_meeting_date])
                write_data.append(tmp_data)
                sheet2_data.append([x, f"关于{r['议案名称']}的议案", meeting_date, r['责任部门']])
                flag = False
        if flag:
            row_data.extend(['', '', r['股东会'], r['责任部门'], dsh_meeting_date])
            write_data.append(row_data)
    # 按照all_wyh的顺序排序
    sheet2_data = sorted(sheet2_data, key=lambda n: all_wyh.index(n[0]))
    fp = copy_file(dsh_tpl_dir, '议案汇总.xlsx', dsh_result_dir, f'议案汇总.xlsx')
    if not fp:
        return '【议案汇总】资料生成失败！文件拷贝异常。'
    try:
        app = change_app()
        wb = app.books.open(fp)
        ws1 = wb.sheets[0]
        ws1.range("2:2").copy()  # 复制第2行的样式，执行插入时会被带入
        ws1.range(f"2:{len(write_data)}").insert(shift="down")
        ws1.range("A2").options(transpose=True).value = [i for i in range(1, len(write_data) + 1)]
        ws1.range("B2").options(transpose=False).value = write_data

        ws2 = wb.sheets[1]
        ws2.range("2:2").copy()  # 复制第2行的样式，执行插入时会被带入
        ws2.range(f"2:{len(sheet2_data)}").insert(shift="down")
        ws2.range("A2").options(transpose=False).value = sheet2_data

        wb.save()
        wb.close()
        app.quit()
    except Exception as e:
        print(f"写入【议案汇总】文件时发生错误: {e}")
        kill_excel()


def running():
    # 调用
    res = win_tip('RPA运行提示', '流程运行时会关闭所有Excel表格，请确保所有数据已保存！')
    if res != 1:
        return
    rm_dir(dsh_result_dir)
    num1, num2 = table_settings()
    if col_not_empty(dsh_basis_factor_df, '董事会'):
        report_signature()  # 独立董事述职报告签字页
        meeting_signature()  # 董事会会议签到页、董事会会议决议签字页
        reporting_commitment()  # 内幕信息知情人报备承诺-董事长、董秘
        signature()  # 定期报告签字页
        confirm_advice()  # 董事、高管的书面确认意见
        conference_invitation()  # 董事会会议邀请函
        all_proposals()  # 董事会所有议案
        conference_notice()  # 董事会会议通知
        conference_resolution()  # 董事会会议决议
        conference_agenda()  # 董事会会议议程
        conference_agenda_xlsx()  # 董事会会议议程（打印）
        conference_voting(step_num1=num1, step_num2=num2)  # 表决票
        power_of_attorney()  # 授权委托书
        front_cover()  # 封面
        training_signin()  # 培训签到页
        report_memorandum()  # 报告备忘录
        dsh_data_backend()  # 数据补录
        proposals_summary()  # 议案汇总
    else:
        print("基础要素表中【董事会】列为空，跳过。。。")


if __name__ == '__main__':
    running()
