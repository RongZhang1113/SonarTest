# coding:utf-8
# 股东会
import re

from DataGeneration.AnnualGeneralMeeting.communal import (
    basis_factor_df, proposal_df, member_df, shareholders_df, resolution_factor_df,
    voting_statistics_df, voting_statistics_min_df, related_parties_df
)
from DataGeneration.AnnualGeneralMeeting.communal import gddh_result_dir, gddh_tpl_dir
from DataGeneration.AnnualGeneralMeeting.communal import (
    num2words, docx_tpl_render, rm_dir, c2d, d_round, table_settings, df_check,
    date_handler, compile_data, split_proposals_list, compile_data_end
)
from DataGeneration.both_communal import change_app, kill_excel, win_tip, copy_file, root_tpl_path, logging


def _some_communal_element():
    yearly = basis_factor_df.query("项目 == '年度'")['股东会'].values[0]
    jie = basis_factor_df.query("项目 == '届'")['股东会'].values[0]
    ci = basis_factor_df.query("项目 == '次'")['股东会'].values[0]
    meeting_date = basis_factor_df.query("项目 == '会议日期'")['股东会'].values[0]
    return yearly, jie, ci, meeting_date


def all_proposals():
    # 股东大会议案
    _, _, _, meeting_date = _some_communal_element()
    proposals = proposal_df.query("议案数.str.startswith('议案')")[['议案名称', '附件', '正文']].values.tolist()
    n = 1  # 自动编号
    for proposal in proposals:
        att = proposal[1]
        if '\n' in proposal[1]:
            att = '\n          '.join(proposal[1].split('\n'))
        contents = {
            'x': num2words(n),
            '会议日期': meeting_date,
            '议案名称': proposal[0],
            '附件': att,
            '正文': proposal[2],
        }
        docx_tpl_render(contents, '关于的议案.docx',
                        gddh_result_dir / '议案' / f'{str(n).zfill(2)}关于{proposal[0]}的议案.docx')
        n += 1


def road_sign():
    # 引导语设置
    yearly, _, _, _ = _some_communal_element()
    contents = {
        '年度': yearly,
    }
    docx_tpl_render(contents, '参会人员引导语放一楼.docx', '参会人员引导语放一楼.docx')
    docx_tpl_render(contents, '参会人员引导语放三楼.docx', '参会人员引导语放三楼.docx')


def notice_commitment():
    # 会议登记须知 & 独立董事候选人承诺书
    yearly, jie, ci, meeting_date = _some_communal_element()
    contents = {
        '标题': f"{yearly}{jie}{ci}",
        '会议日期': c2d(meeting_date),

    }
    docx_tpl_render(contents, '现场会议登记须知.docx', '现场会议登记须知.docx')
    docx_tpl_render(contents, '独立董事候选人承诺书（宣读版）.docx', '独立董事候选人承诺书（宣读版）.docx')


def meeting_resolution_signature():
    # 决议签字页
    yearly, jie, ci, meeting_date = _some_communal_element()
    # 出席董事
    names = member_df.query("大类 == '董事'")['姓名'].values.tolist()
    # 按照每行2人分组，最后一行不足两人时用空值补齐
    grouped_names = [
        names[i:i + 2] if len(names[i:i + 2]) == 2 else names[i:i + 2] + [''] for i in range(0, len(names), 2)
    ]
    contents = {
        '标题': f"{yearly}{jie}{ci}",
        '会议日期': meeting_date,
        'name_list': grouped_names,
    }
    docx_tpl_render(contents, '股东会出席董事决议签字页.docx', f'{yearly}{jie}{ci}股东会出席董事决议签字页.docx')


def conference_agenda():
    # 股东大会会议议程
    yearly, jie, ci, _ = _some_communal_element()
    meeting_datetime = basis_factor_df.query("项目 == '会议时间'")['股东会'].values[0]
    meeting_datetime = re.sub(r'（.*）', ' ', meeting_datetime)  # 去掉时间中的星期部分
    chairman = member_df.query("职位 == '董事长'")['姓名'].values[0].replace(' ', '')
    chief_supervisor = df_check(member_df.query("职位 == '监事长'")['姓名']).replace(' ', '')
    president = member_df.query("职位 == '行长'")['姓名'].values[0].replace(' ', '')
    secretary = member_df.query("职位 == '董事会秘书'")['姓名'].values[0].replace(' ', '')
    proposals = proposal_df.query("股东会宣读人员 == '行长'")[['议案名称', '议案数']].values
    proposals = [f"{n}.关于{proposal[0]}的议案——{proposal[1]}" for n, proposal in enumerate(proposals, 1)]
    jsz_proposals = proposal_df.query("股东会宣读人员 == '监事长'")[['议案名称', '议案数']].values
    jsz_proposals = [f"{n}.关于{proposal[0]}的议案——{proposal[1]}" for n, proposal in enumerate(
        jsz_proposals, len(proposals) + 1)]
    secretary_proposals = proposal_df.query("股东会宣读人员 == '董事会秘书'")[['议案名称', '议案数']].values
    secretary_proposals = [f"{n}.关于{proposal[0]}的议案——{proposal[1]}" for n, proposal in enumerate(
        secretary_proposals, len(jsz_proposals) + len(proposals) + 1)]
    chairman_proposals = proposal_df.query("股东会宣读人员 == '董事长'")[['议案名称', '议案数']].values
    chairman_proposals = [f"{n}.关于{proposal[0]}的议案——{proposal[1]}" for n, proposal in enumerate(
        chairman_proposals, len(jsz_proposals) + len(proposals) + len(secretary_proposals) + 1)]

    fp = copy_file(gddh_tpl_dir, '股东会议程.xlsx', gddh_result_dir, f'{yearly}{jie}{ci}股东会议程.xlsx')
    if not fp:
        return '股东会【会议议程】资料生成失败！文件拷贝异常。'
    try:
        app = change_app()
        wb = app.books.open(fp)
        ws = wb.sheets[0]
        # 7-是前7行；2-是除议案之外的其他所需行
        insert_num = 7 + len(proposals) + len(secretary_proposals) + len(chairman_proposals) + 2
        ws.range("7:7").copy()  # 复制第7行的样式，执行插入时会被带入
        ws.range(f"7:{insert_num}").insert(shift="down")

        ws.range('A1').value = f"江阴银行{yearly}{jie}{ci}股东会议程"
        ws.range('A2').value = f"（{meeting_datetime}）"
        ws.range('B4').value = f"二、董事长{chairman}作《{yearly}度董事会工作报告》"
        # ws.range('B5').value = f"三、监事长{chief_supervisor}作《{yearly}度监事会工作报告》"
        ws.range('B6').value = f"(一)董事、行长{president}宣读以下议案："
        ws.range('B6').font.bold = True
        ws.range('B7').options(transpose=True).value = proposals
        nn = len(proposals) + 7
        # ws.range(f'B{nn}').value = f"(二)监事长{chief_supervisor}宣读以下议案："
        # ws.range(f'B{nn}').font.bold = True
        # ws.range(f'B{nn + 1}').options(transpose=True).value = jsz_proposals
        # nn += len(jsz_proposals) + 1
        ws.range(f'B{nn}').value = f"(二)董事会秘书{secretary}宣读以下议案："
        ws.range(f'B{nn}').font.bold = True
        ws.range(f'B{nn + 1}').options(transpose=True).value = secretary_proposals
        nn += len(secretary_proposals) + 1
        ws.range(f'B{nn}').value = f"(三)董事长{chairman}宣读以下议案："
        ws.range(f'B{nn}').font.bold = True
        ws.range(f'B{nn + 1}').options(transpose=True).value = chairman_proposals
        nn += len(chairman_proposals) + 1
        ws.range(f'B{nn}').value = f"(四)独立董事{yearly}度述职报告（书面）"
        ws.range(f'B{nn}').font.bold = True

        wb.save()
        wb.close()
        app.quit()
    except Exception as e:
        print(f"生成股东会【会议议程】文件时发生错误: {e}")
        kill_excel()


def registration_book():
    # 股东大会签到册
    yearly, jie, ci, _ = _some_communal_element()
    dic = {'行内': 0, '行外': 1}
    fp = copy_file(
        gddh_tpl_dir, '股东会签到册（用来统计票）.xlsx', gddh_result_dir, f'{yearly}{jie}{ci}股东会签到册.xlsx'
    )
    if not fp:
        return '股东会【统计票签到册】资料生成失败！文件拷贝异常。'
    try:
        app = change_app()
        wb = app.books.open(fp)
        for k, v in dic.items():
            df = shareholders_df.copy()
            df.query("标志 == @k", inplace=True)
            df['编号'] = range(1, df.shape[0] + 1)
            df = df[['编号', '证券账号', '出席人', '股东', '股份数(股)', '证件代码', '住所', '联系电话']]
            if k == '行内':
                df.insert(3, '本人持股数（股）', '')
            ws = wb.sheets[v]
            insert_num = 1 + df.shape[0]
            if k == '行内':
                insert_num = 2 + df.shape[0]
            ws.range("3:3").copy()  # 复制第3行的样式，执行插入时会被带入
            ws.range(f"3:{insert_num}").insert(shift="down")
            ws.range("A1").value = f"江阴银行{yearly}{jie}{ci}股东会签到册"
            ws.range("A3").options(header=False, index=False).value = df
            if k == '行内':
                ws.range(f"F{insert_num + 1}").value = f"=SUM(F3:F{insert_num})"
            else:
                ws.range(f"D{insert_num + 2}").value = f"=SUM(E3:E{insert_num + 1})"

        wb.save()
        wb.close()
        app.quit()
    except Exception as e:
        print(f"生成股东会【签到册】文件时发生错误: {e}")
        kill_excel()


def meeting_sign():
    # 董事、监事、高管会议签到册
    yearly, jie, ci, _ = _some_communal_element()
    dic = {
        '董事': 0,
        # '监事': 1,
        '高管': 1,
        '其他': 2
    }
    fp = copy_file(gddh_tpl_dir, '董事、高管会议签到册.xlsx', gddh_result_dir, '董事、高管会议签到册.xlsx')
    if not fp:
        return '股东会【董事、高管会议签到册】资料生成失败！文件拷贝异常。'
    try:
        app = change_app()
        wb = app.books.open(fp)
        for k, v in dic.items():
            df = member_df.query("大类 == @k")['姓名']
            ws = wb.sheets[v]
            ws.range("A1").value = f"江阴银行{yearly}{jie}{ci}股东会"
            if k != '其他':
                if k == '董事':
                    insert_num = 3 + df.shape[0]
                    x = 5
                else:
                    insert_num = 2 + df.shape[0]
                    x = 4
                ws.range(f"{x}:{x}").copy()  # 复制样式，执行插入时会被带入
                ws.range(f"{x}:{insert_num}").insert(shift="down")
                ws.range(f"A{x}").options(header=False, index=False).value = df
        wb.save()
        wb.close()
        app.quit()
    except Exception as e:
        print(f"生成股东会【董事、高管会议签到册】文件时发生错误: {e}")
        kill_excel()


def meeting_notice():
    # 股东大会通知
    yearly, jie, ci, meeting_date = _some_communal_element()
    meeting_datetime = basis_factor_df.query("项目 == '会议时间'")['股东会'].values[0]
    meeting_datetime1 = re.sub(r'（.*）', '', meeting_datetime)  # 去掉时间中的星期部分
    notice_date = basis_factor_df.query("项目 == '通知日期'")['股东会'].values[0]
    notice_date = date_handler(notice_date)
    meeting_address = basis_factor_df.query("项目 == '会议地点'")['股东会'].values[0]
    sign_date = basis_factor_df.query("项目 == '股权登记日'")['股东会'].values[0]
    meeting_sign_time = basis_factor_df.query("项目 == '会议登记时间'")['股东会'].values[0]
    meeting_sign_time = date_handler(meeting_sign_time)
    contacts_names = member_df.query("小类 == '联系人'")['姓名'].values
    contacts_names = '、'.join(contacts_names)
    proposals = proposal_df[['议案名称', '议案数']].values.tolist()
    proposals_list = []
    x, y, z = 1, 1, 1
    for n, proposal in enumerate(proposals, 1):
        if '日常关联交易预计额度' in proposal[0]:
            z = n
        if proposal[1]:
            row = [f"{y}.00", f"关于{proposal[0]}的议案"]
            y += 1
        else:  # 关联交易相关
            clean_proposal = compile_data(proposal[0])
            row = [f"{z}.{str(x).zfill(2)}", clean_proposal]
            x += 1
        proposals_list.append(row)
    contents = {
        '届次': f"{yearly}{jie}{ci}",
        '会议时间': meeting_datetime,
        '会议时间1': meeting_datetime1,
        '会议日期': c2d(meeting_date),
        '登记日': sign_date,
        '会议地点': meeting_address,
        '登记时间': meeting_sign_time,
        '联系人': contacts_names,
        '通知日期': notice_date,
        'sub_num': x - 1,
        'proposals': proposals_list
    }

    docx_tpl_render(contents, '关于召开股东会的通知.docx', f'{yearly}{jie}{ci}股东会通知.docx')


def preside_over():
    # 主持词
    yearly, jie, ci, meeting_date = _some_communal_element()
    preside = member_df.query("职位 == '董事长'")['姓名'].values[0].replace(' ', '')
    president = member_df.query("职位 == '行长'")['姓名'].values[0]
    chief_supervisor = df_check(member_df.query("职位 == '监事长'")['姓名'])
    secretary = member_df.query("职位 == '董事会秘书'")['姓名'].values[0]
    lawyers = member_df.query("大类 == '见证律师'")['姓名'].values
    shareholders_representative = member_df.query("大类 == '股东代表'")['姓名'].values
    supervisors_representative = member_df.query("大类 == '监事代表'")['姓名'].values
    people_count = shareholders_df['出席人'].count()
    share_count = shareholders_df['股份数(股)'].sum()
    proposals = proposal_df.query("股东会宣读人员 == '行长'")[['议案名称', '议案数']].values
    hz_yi_an = [proposal[1] for proposal in proposals]
    proposals = [
        f"    {n}.关于{proposal[0]}的议案（{proposal[1]}）。" if n == len(
            proposals) else f"    {n}.关于{proposal[0]}的议案（{proposal[1]}）；\n" for n, proposal in
        enumerate(proposals, 1)
    ]
    jsz_proposals = proposal_df.query("股东会宣读人员 == '监事长'")[['议案名称', '议案数']].values
    jsz_yi_an = [proposal[1] for proposal in jsz_proposals]
    jsz_proposals = [
        f"    {n}.关于{proposal[0]}的议案（{proposal[1]}）。" if n == len(
            jsz_proposals) else f"    {n}.关于{proposal[0]}的议案（{proposal[1]}）；\n" for n, proposal in
        enumerate(jsz_proposals, 1)
    ]
    secretary_proposals = proposal_df.query("股东会宣读人员 == '董事会秘书'")[['议案名称', '议案数']].values
    dm_yi_an = [proposal[1] for proposal in secretary_proposals]
    secretary_proposals = [
        f"    {n}.关于{proposal[0]}的议案（{proposal[1]}）。" if n == len(
            secretary_proposals) else f"    {n}.关于{proposal[0]}的议案（{proposal[1]}）；\n" for n, proposal in
        enumerate(secretary_proposals, 1)
    ]
    chairman_proposals = proposal_df.query("股东会宣读人员 == '董事长'")[['议案名称', '议案数']].values
    dsz_yi_an = [proposal[1] for proposal in chairman_proposals]
    chairman_proposals = [
        f"    {n}.关于{proposal[0]}的议案（{proposal[1]}）。" if n == len(
            chairman_proposals) else f"    {n}.关于{proposal[0]}的议案（{proposal[1]}）；\n" for n, proposal in
        enumerate(chairman_proposals, 1)
    ]
    contents = {
        '届次': f"{yearly}{jie}{ci}",
        '主持人': preside,
        '会议日期': c2d(meeting_date),
        '参会人数': people_count,
        '股数': "{:,}".format(int(share_count)),
        '年度': yearly,
        '行长': president,
        '监事长': chief_supervisor,
        '董秘': secretary,
        '行长议案': '、'.join(hz_yi_an),
        '监事长议案': '、'.join(jsz_yi_an),
        '董秘议案': '、'.join(dm_yi_an),
        '董事长议案': '、'.join(dsz_yi_an),
        'proposals': proposals,
        'jsz_proposals': jsz_proposals,
        'secretary_proposals': secretary_proposals,
        'chairman_proposals': chairman_proposals,
        '见证律师': '、'.join(lawyers),
        '监事代表': '、'.join(supervisors_representative),
        '股东代表': '、'.join(shareholders_representative),
    }

    docx_tpl_render(contents, '股东会主持词.docx', f'{yearly}{jie}{ci}股东会主持词.docx')


def conference_voting(step1, step2):
    # 表决票
    yearly, jie, ci, meeting_date = _some_communal_element()
    proposals = proposal_df[['议案名称', '议案数']].values
    proposals_list = []
    y = 1
    for n, proposal in enumerate(proposals, 1):
        if proposal[1]:
            row = f"{y}.关于{proposal[0]}的议案"
            y += 1
        else:  # 关联交易相关
            row = proposal[0]
        proposals_list.append(row)
    contents = {
        'pages': []
    }
    # 按预设值切分议案列表
    proposals_list = split_proposals_list(proposals_list, step1, step2)
    for x in shareholders_df.iterrows():
        num = x[1]['编号']
        account = x[1]['证券账号']
        shareholder_name = x[1]['股东']
        number_of_shares = int(x[1]['股份数(股)']) / 10000
        hb_glf = x[1]['回避关联方']
        contents['pages'].append(
            {
                '序号': num,
                '届次': f"{yearly}{jie}{ci}",
                '会议日期': c2d(meeting_date),
                'proposals': proposals_list[0],
                'proposals1': proposals_list[1],
                'proposals2': proposals_list[2],
                '证券账号': account,
                '股东': shareholder_name,
                '股数': number_of_shares,
                'length1': len(proposals_list[1]),
                'length2': len(proposals_list[2]),
                'glf': hb_glf.split('、')
            }
        )
    docx_tpl_render(contents, '股东会表决票.docx', f'{yearly}{jie}{ci}股东会表决票.docx', break_text='会议日期')


def conference_resolution():
    # 股东大会决议
    yearly, jie, ci, meeting_date = _some_communal_element()
    meeting_datetime = basis_factor_df.query("项目 == '会议时间'")['股东会'].values[0]
    meeting_address = basis_factor_df.query("项目 == '会议地点'")['股东会'].values[0]
    sign_date = basis_factor_df.query("项目 == '股权登记日'")['股东会'].values[0]
    jie_shu = basis_factor_df.query("项目 == '当时董事会届数'")['股东会'].values[0]
    chairman = member_df.query("职位 == '董事长'")['姓名'].values[0].replace(' ', '')
    sign_date = re.sub(r'（.*）', '', sign_date).strip()  # 去掉时间中的星期部分
    # people_count = shareholders_df['出席人'].count()
    # share_count = shareholders_df['股份数(股)'].sum()
    shareholders_and_delegate = resolution_factor_df.query("`Unnamed: 1` == '股东及股东授权代表'")['Unnamed: 2'].values
    delegate_share = resolution_factor_df.query("`Unnamed: 1` == '代表有表决权股份'")['Unnamed: 2'].values
    total_share = resolution_factor_df.query("`Unnamed: 1` == '本行股权登记日股份总数'")['Unnamed: 2'].values[0]
    account_for_delegate_share = \
        resolution_factor_df.query("`Unnamed: 1` == '代表有表决权股份占比'")['Unnamed: 2'].values[0]
    vote_percent_of_share = resolution_factor_df.query("`Unnamed: 1` == '占本行股份总数'")['Unnamed: 2'].values
    attend_shareholders = resolution_factor_df.query("`Unnamed: 1` == '出席会议的股东'")['Unnamed: 2'].values[0]
    lawyers_office = resolution_factor_df.query("`Unnamed: 0` == '律师事务所'")['Unnamed: 1'].values[0]
    lawyer = resolution_factor_df.query("`Unnamed: 0` == '律师'")['Unnamed: 1'].values[0]
    special_item = resolution_factor_df.query("`Unnamed: 0` == '特别决议事项'")['Unnamed: 1'].values[0]
    proposals = proposal_df[['议案名称', '议案数']].values
    proposals_list = []
    y, z = 1, 1
    percent = 100
    for n, proposal in enumerate(proposals, 1):
        if proposal[1]:
            if '日常关联交易预计额度' in proposal[0]:
                row = f"    ({num2words(y)})逐项审议通过了关于{proposal[0]}的议案\n"
            else:
                res_df = voting_statistics_df.query(f"议案 == '关于{proposal[0]}的议案'")
                if res_df.empty:
                    continue
                ty = res_df.query("投票方式 == '同意'")
                fd = res_df.query("投票方式 == '反对'")
                qq = res_df.query("投票方式 == '弃权'")
                ty_gs = "{:,}".format(int(ty['合计'].values[0]))
                fd_gs = "{:,}".format(int(fd['合计'].values[0]))
                qq_gs = "{:,}".format(int(qq['合计'].values[0]))
                ty_zb = d_round(ty['比例'].values[0] * percent)
                fd_zb = d_round(fd['比例'].values[0] * percent)
                qq_zb = d_round(qq['比例'].values[0] * percent)
                res_min_df = voting_statistics_min_df.query(f"议案 == '关于{proposal[0]}的议案'")
                if res_min_df.empty:
                    continue
                min_ty = res_min_df.query("投票方式 == '同意'")
                min_fd = res_min_df.query("投票方式 == '反对'")
                min_qq = res_min_df.query("投票方式 == '弃权'")
                min_ty_gs = "{:,}".format(int(min_ty['合计'].values[0]))
                min_fd_gs = "{:,}".format(int(min_fd['合计'].values[0]))
                min_qq_gs = "{:,}".format(int(min_qq['合计'].values[0]))
                min_ty_zb = d_round(min_ty['比例'].values[0] * percent)
                min_fd_zb = d_round(min_fd['比例'].values[0] * percent)
                min_qq_zb = d_round(min_qq['比例'].values[0] * percent)
                row = (f"    ({num2words(y)})关于{proposal[0]}的议案\n"
                       f"    同意{ty_gs}股，占出席会议所有股东所持股份的{ty_zb}%;"
                       f"反对{fd_gs}股，占出席会议所有股东所持股份的{fd_zb}%;"
                       f"弃权{qq_gs}股，占出席会议所有股东所持股份的{qq_zb}%。\n")
                if res_df['标志'].values[0] == '中小':
                    row += (
                        f"    中小股东总表决情况：\n    同意{min_ty_gs}股，占出席会议的中小股东所持股份的{min_ty_zb}%;"
                        f"反对{min_fd_gs}股，占出席会议的中小股东所持股份的{min_fd_zb}%;"
                        f"弃权{min_qq_gs}股，占出席会议的中小股东所持股份的{min_qq_zb}%。\n")
            proposals_list.append(row)
            y += 1
        else:  # 关联交易相关
            res_glf_df = voting_statistics_df.query(f"议案 == '{proposal[0]}'")
            if res_glf_df.empty:
                continue
            ty = res_glf_df.query("投票方式 == '同意'")
            fd = res_glf_df.query("投票方式 == '反对'")
            qq = res_glf_df.query("投票方式 == '弃权'")
            ty_gs = "{:,}".format(int(ty['合计'].values[0]))
            fd_gs = "{:,}".format(int(fd['合计'].values[0]))
            qq_gs = "{:,}".format(int(qq['合计'].values[0]))
            ty_zb = d_round(ty['比例'].values[0] * percent)
            fd_zb = d_round(fd['比例'].values[0] * percent)
            qq_zb = d_round(qq['比例'].values[0] * percent)
            res_glf_min_df = voting_statistics_min_df.query(f"议案 == '{proposal[0]}'")
            if res_glf_min_df.empty:
                continue
            min_ty = res_glf_min_df.query("投票方式 == '同意'")
            min_fd = res_glf_min_df.query("投票方式 == '反对'")
            min_qq = res_glf_min_df.query("投票方式 == '弃权'")
            min_ty_gs = "{:,}".format(int(min_ty['合计'].values[0]))
            min_fd_gs = "{:,}".format(int(min_fd['合计'].values[0]))
            min_qq_gs = "{:,}".format(int(min_qq['合计'].values[0]))
            min_ty_zb = d_round(min_ty['比例'].values[0] * percent)
            min_fd_zb = d_round(min_fd['比例'].values[0] * percent)
            min_qq_zb = d_round(min_qq['比例'].values[0] * percent)
            # 匹配关联方额度表格信息
            related_parties = related_parties_df[related_parties_df['关联方'] == compile_data(proposal[0])]
            if related_parties.empty:
                continue
            e_du = "{:,}".format(int(related_parties['关联交易预计额度（万元）'].values[0]))
            jy_nr = compile_data_end(related_parties['关联交易内容'].values[0])
            yi_an = compile_data(proposal[0])
            yi_an_re = yi_an.replace('（', '(').replace('）', ')')
            txt = (f"    同意{ty_gs}股，占出席会议所有股东所持股份的{ty_zb}%;"
                   f"反对{fd_gs}股，占出席会议所有股东所持股份的{fd_zb}%;"
                   f"弃权{qq_gs}股，占出席会议所有股东所持股份的{qq_zb}%。\n")
            txt_min = (f"    中小股东总表决情况：\n    同意{min_ty_gs}股，占出席会议的中小股东所持股份的{min_ty_zb}%;"
                       f"反对{min_fd_gs}股，占出席会议的中小股东所持股份的{min_fd_zb}%;"
                       f"弃权{min_qq_gs}股，占出席会议的中小股东所持股份的{min_qq_zb}%。\n")
            hb_bj = related_parties['回避表决（股东会）'].values[0]
            if hb_bj:
                gs = shareholders_df.query(f"股东 == '{hb_bj}'")['股份数(股)'].values[0]
                gu_shu = '{:,}'.format(int(gs))
                row = f"    {z}.{yi_an_re}，{e_du}万元，关联股东{hb_bj}回避表决，回避股数{gu_shu}股。\n{txt}"
                if res_glf_df['标志'].values[0] == '中小':
                    row += txt_min
            else:
                if yi_an.startswith('关联法人') or yi_an.startswith('关联自然人'):
                    row = f"    {z}.{yi_an_re}，{e_du}万元\n{txt}"
                else:
                    row = f"    {z}.{yi_an}，{jy_nr}，{e_du}万元\n{txt}"
                if res_glf_df['标志'].values[0] == '中小':
                    row += txt_min
            proposals_list.append(row)
            z += 1
    contents = {
        '届次': f"{yearly}{jie}{ci}",
        '会议时间': meeting_datetime,
        '会议日期': c2d(meeting_date),
        '会议地点': meeting_address,
        # '出席人数': people_count,
        # '股数': "{:,}".format(int(share_count)),
        '出席人数1': shareholders_and_delegate[0],
        '出席人数2': shareholders_and_delegate[1],
        '出席人数3': attend_shareholders,
        '表决权股份1': "{:,}".format(int(delegate_share[0])),
        '表决权股份2': "{:,}".format(int(delegate_share[1])),
        '表决权股份3': "{:,}".format(int(delegate_share[2])),
        '占比1': d_round(float(account_for_delegate_share) * percent),
        '占比2': d_round(float(vote_percent_of_share[0]) * percent),
        '占比3': d_round(float(vote_percent_of_share[1]) * percent),
        '股份总数': "{:,}".format(int(total_share)),
        '当时届数': jie_shu,
        '董事长': chairman,
        '登记日': sign_date,
        'proposals': proposals_list,
        '特别决议事项': special_item,
        '律师事务所': lawyers_office,
        '律师': lawyer,
    }
    docx_tpl_render(contents, '股东会决议.docx', f'{yearly}{jie}{ci}股东会决议.docx')


def general_proposal_sum():
    # 股东会汇总
    proposal_all = proposal_df['议案名称'].values.tolist()
    proposals_glf = proposal_df.query("~ 议案数.str.startswith('议案')")['议案名称'].values.tolist()
    # 判断是否有日常关联交易相关议案
    proposals_1 = [i + 1 for i, j in enumerate(proposal_all) if '日常关联交易' in j]
    fp = copy_file(gddh_tpl_dir, '股东会汇总.xlsx', gddh_result_dir, '股东会汇总.xlsx')
    if not fp:
        return '股东会【股东会汇总】资料生成失败！文件拷贝异常。'
    try:
        app = change_app()
        wb = app.books.open(fp)
        ws = wb.sheets[0]
        insert_num = len(proposal_all) * 3 - 5
        ws.range("2:4").copy()  # 复制第2:4行的样式，执行插入时会被带入
        ws.range(f"2:{insert_num}").insert(shift="down")
        if proposals_1:
            # 复制包含对角线边框的行
            ws.range(f"{insert_num + 4}:{insert_num + 6}").copy()
            num = proposals_1[0] * 3 - 1  # 日常关联交易开始行号
            ws.range(f"{num}:{num}").insert(shift="down")
            # 删除多余行
            ws.range(f"{insert_num + 7}:{insert_num + 9}").delete()
        else:
            ws.range(f"2:4").copy()  # 复制第2:4行的样式，执行插入时会被带入
            ws.range(f"{insert_num + 4}:{insert_num + 6}").insert(shift="down")
            # 删除包含对角线边框的行
            ws.range(f"{insert_num + 7}:{insert_num + 9}").delete()
        cell, x, y = 2, 1, 1
        for i in proposal_all:
            if i in proposals_glf:
                ws.range(f"A{cell}").value = f"（{x}）"
                ws.range(f"B{cell}").value = i
                x += 1
            else:
                ws.range(f"A{cell}").value = y
                ws.range(f"B{cell}").value = f"关于{i}的议案"
                y += 1
            cell += 3

        wb.save()
        wb.close()
        app.quit()
    except Exception as e:
        print(f"生成股东会【股东会汇总】文件时发生错误: {e}")
        kill_excel()


def gddh_data_backend(res_dir):
    # 数据补录
    member_query_df = member_df.query("大类.isin(['董事', '监事', '高管'])")
    sheet1_all_rows = []
    sheet2_all_rows = []
    year = basis_factor_df.query("项目 == '年度'")['股东会'].values[0]
    year_digit = re.findall(r'\d+', year)[0]
    jie_df = basis_factor_df.query("项目 == '届'")['股东会']
    jie = jie_df.values[0] if not jie_df.empty else ''
    ci_df = basis_factor_df.query("项目 == '次'")['股东会']
    ci = ci_df.values[0] if not ci_df.empty else ''
    meeting_date = basis_factor_df.query("项目 == '会议日期'")['股东会'].values[0]
    meeting_address = basis_factor_df.query("项目 == '会议地点'")['股东会'].values[0]
    row_data = [f"{year}{jie}{ci}股东会", '股东会', year_digit, '', '', c2d(meeting_date), meeting_address, '']
    proposals = proposal_df.query("议案数.str.startswith('议案')")[['议案名称', '附件', '正文']].values.tolist()
    for i in proposals:
        i.insert(1, '')  # 补充审议或报告列
        tmp = []
        tmp.extend(row_data)
        tmp.extend(i)
        sheet1_all_rows.append(tmp)

    columns = member_query_df.columns.values.tolist()
    for i, r in member_query_df.iterrows():
        l_a = r.values.tolist()
        x = [i for i in l_a[5:] if i]
        if len(x) >= 1:
            for n, j in enumerate(l_a[5:]):
                if j:
                    row_data = [f"{year}{jie}{ci}股东会", r[1], r[2], r[3], '', columns[n + 5], j, '']
                    sheet2_all_rows.append(row_data)
        else:
            row_data = [f"{year}{jie}{ci}股东会", r[1], r[2], r[3], '', '', '', '']
            sheet2_all_rows.append(row_data)

    # 文件拷贝、生成
    fp = copy_file(root_tpl_path, '数据补录.xlsx', res_dir, f'数据补录.xlsx')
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


def running():
    res = win_tip('RPA运行提示', '流程运行时会关闭所有Excel表格，请确保所有数据已保存！')
    if res != 1:
        return
    rm_dir(gddh_result_dir)
    num1, num2 = table_settings()
    all_proposals()  # 议案
    road_sign()  # 引导语
    registration_book()  # 签到册
    notice_commitment()  # 会议登记须知 & 独立董事候选人承诺书
    meeting_resolution_signature()  # 决议签字页
    conference_agenda()  # 议程
    meeting_notice()  # 通知
    preside_over()  # 主持词
    meeting_sign()  # 董事、监事、高管会议签到册
    conference_voting(step1=num1, step2=num2)  # 表决票
    conference_resolution()  # 决议
    general_proposal_sum()  # 股东会汇总
    gddh_data_backend(gddh_result_dir)  # 数据补录


if __name__ == '__main__':
    running()
