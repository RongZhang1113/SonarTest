# coding:utf-8
# 董事会办公室：独立董事专门委员会会议资料生成
from docx import Document

from DataGeneration.ConferenceMaterialsGeneration.communal import dlds_result_dir, rm_dir
from DataGeneration.ConferenceMaterialsGeneration.communal import (
    num2words, docx_tpl_render, col_not_empty, date_handler, c2d
)
from DataGeneration.ConferenceMaterialsGeneration.communal import (
    dsh_proposal_df, dsh_basis_factor_df, dsh_member_df, proposal_content_df
)
from DataGeneration.both_communal import logging


class BaseInfo(object):
    def __init__(self):
        self.jie = dsh_basis_factor_df.query("项目 == '届'")['独立董事专门会议'].values[0]
        self.ci = dsh_basis_factor_df.query("项目 == '次'")['独立董事专门会议'].values[0]
        self.yearly = dsh_basis_factor_df.query("项目 == '年度'")['独立董事专门会议'].values[0]
        self.meeting_date = dsh_basis_factor_df.query("项目 == '会议日期'")['独立董事专门会议'].values[0]
        self.meeting_datetime = dsh_basis_factor_df.query("项目 == '会议时间'")['独立董事专门会议'].values[0]
        self.names = dsh_member_df.query("独立董事专门会议 == '主任委员'")['姓名'].values.tolist()
        wy = dsh_member_df.query("独立董事专门会议 == '委员'")['姓名'].values.tolist()
        self.names.extend(wy)
        self.notice_date = dsh_basis_factor_df.query("项目 == '通知日期'")['独立董事专门会议'].values[0]
        if isinstance(self.notice_date, int):
            self.notice_date = date_handler(self.notice_date)
        self.proposals = dsh_proposal_df.query("独立董事专门会议 == '审议'")['议案名称'].values.tolist()
        self.meeting_method = dsh_basis_factor_df.query("项目 == '召开方式'")['独立董事专门会议'].values[0]


class ProposalData(BaseInfo):
    # 会议议案
    def __init__(self):
        super().__init__()
        self.proposals = dsh_proposal_df.query("独立董事专门会议 == '审议'")[['议案名称', '附件']].values.tolist()
        self.proposals_content = proposal_content_df.query("独立董事专门会议 == '审议'")[
            ['议案名称', '独董议案内容']].values.tolist()

    def run(self):
        n = 1
        for proposal in self.proposals:
            proposal_id = str(n).zfill(2)
            proposal_content = [content[1] for content in self.proposals_content if content[0] == proposal[0]][0]
            contents = {
                '届': self.jie,
                '次': self.ci,
                '年度': self.yearly,
                '序号': n,
                '会议日期': self.meeting_date,
                '议案名称': proposal[0],
                '附件': proposal[1],
                '正文': proposal_content,
            }
            n += 1
            docx_tpl_render(contents, "关于的议案.docx", f"{proposal_id}关于{proposal[0]}的议案.docx", 2)


class MeetingVoting(BaseInfo):
    # 会议表决票
    def __init__(self):
        super().__init__()
        self.proposals = [f"{num2words(i)}、关于{j}的议案" for i, j in enumerate(self.proposals, 1)]
        self.contents = {'pages': []}

    def run(self):
        for name in self.names:
            self.contents.get('pages').append(
                {'届': self.jie, '次': self.ci, '年度': self.yearly, 'proposals': self.proposals,
                 '董事': name.replace(' ', ''), '会议日期': self.meeting_datetime.split('(')[0]}
            )
        docx_tpl_render(self.contents, "董事会独立董事专门会议会议表决票.docx",
                        f"{self.jie}董事会独立董事专门会议{self.yearly}{self.ci}会议表决票.docx", 2,
                        break_text='会议日期')
        # 调整每页第一行的格式，居中显示
        doc = Document(dlds_result_dir / f"{self.jie}董事会独立董事专门会议{self.yearly}{self.ci}会议表决票.docx")
        for paragraph in doc.paragraphs:
            if self.jie in paragraph.text:
                paragraph.alignment = 1  # 居中
        doc.save(dlds_result_dir / f"{self.jie}董事会独立董事专门会议{self.yearly}{self.ci}会议表决票.docx")


class MeetingSignature(BaseInfo):
    # 会议决议签字页
    def __init__(self):
        super().__init__()
        # 按照每行2人分组，最后一行不足两人时用空值补齐
        self.grouped_names = [
            self.names[i:i + 2] if len(self.names[i:i + 2]) == 2 else self.names[i:i + 2] + [''] for i in
            range(0, len(self.names), 2)
        ]
        self.contents = {
            '届': self.jie,
            '次': self.ci,
            '年度': self.yearly,
            '会议日期': c2d(self.meeting_date),
            'name_list': self.grouped_names,
        }

    def run(self):
        docx_tpl_render(self.contents, "董事会独立董事专门会议会议决议签字页.docx",
                        f"{self.jie}董事会独立董事专门会议{self.yearly}{self.ci}会议决议签字页.docx", tp=2)


class ConferenceNotice(BaseInfo):
    # 会议通知
    def __init__(self):
        super().__init__()
        self.addr = dsh_basis_factor_df.query("项目 == '会议地点'")['独立董事专门会议'].values[0]
        self.proposal_list = [
            f"    {x}. 关于{name}的议案" if x == len(self.proposals) else f"    {x}. 关于{name}的议案\n"
            for x, name in enumerate(self.proposals, 1)]
        self.contents = {
            '届': self.jie,
            '次': self.ci,
            '年度': self.yearly,
            '会议时间': self.meeting_datetime,
            '地点': self.addr,
            '召开方式': self.meeting_method,
            'proposal_list': self.proposal_list,
            '通知日期': self.notice_date,
        }

    def run(self):
        docx_tpl_render(self.contents, "董事会独立董事专门会议会议通知.docx",
                        f"{self.jie}董事会独立董事专门会议{self.yearly}{self.ci}会议通知.docx", tp=2)


class ConferenceResolution(BaseInfo):
    # 会议决议
    def __init__(self):
        super().__init__()
        self.zr_wy = dsh_member_df.query("独立董事专门会议 == '主任委员'")['姓名'].values[0]
        nums = len(self.names)
        text1 = f"    %s. 关于%s的议案\n"
        text2 = f"    表决情况：同意{nums}票   反对0票    弃权0票\n    审议结果：通过。提交{self.jie}董事会{self.ci}会议审议。"
        self.proposal_list = [
            [text1 % (x, name), text2] if x == len(self.proposals) else [text1 % (x, name), f"{text2}\n"]
            for x, name in enumerate(self.proposals, 1)
        ]
        self.contents = {
            '届': self.jie,
            '次': self.ci,
            '年度': self.yearly,
            '会议日期': c2d(self.meeting_date),
            '主任委员': self.zr_wy,
            '委员人数': nums,
            '召开方式': self.meeting_method,
            '通知日期': self.notice_date,
            'proposal_list': self.proposal_list,
        }

    def run(self):
        docx_tpl_render(self.contents, "董事会独立董事专门会议会议决议.docx",
                        f"{self.jie}董事会独立董事专门会议{self.yearly}{self.ci}会议决议.docx", tp=2)


def running():
    # 调用
    rm_dir(dlds_result_dir)
    if col_not_empty(dsh_basis_factor_df, '独立董事专门会议'):
        ProposalData().run()
        ConferenceResolution().run()
        MeetingSignature().run()
        ConferenceNotice().run()
        MeetingVoting().run()
    else:
        print("基础要素表中【独立董事专门会议】列为空，跳过。。。")


if __name__ == '__main__':
    running()
