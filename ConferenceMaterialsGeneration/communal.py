# coding:utf-8
import datetime
import os
import re
import shutil
import time
from pathlib import Path

import chinese2digits
import pandas as pd
import xlrd
from docx.enum.text import WD_BREAK
from docxtpl import DocxTemplate
from DataGeneration.both_communal import kill_excel, root_tpl_path

# 总目录
base_path = Path(r'D:\董事会及专委会会议资料')
base_tpl_path = root_tpl_path / '_董事会及专委会会议资料模板文件'

# 董事会
dsh_tpl_dir = base_tpl_path / '董事会材料模板文件'
dsh_result_dir = base_path / '董事会辅助材料'
# 独立董事专门会议
dlds_tpl_dir = base_tpl_path / '独立董事专门会议模板文件'
dlds_result_dir = base_path / '独立董事专门会议'
# 专门委员会 - 01战略发展委员会
zlfz_tpl_dir = base_tpl_path / '专门委员会模板文件' / '01战略发展委员会'
zlfz_result_dir = base_path / '专门委员会' / '01战略发展委员会'
# 专门委员会 - 02风险管理委员会
fxgl_tpl_dir = base_tpl_path / '专门委员会模板文件' / '02风险管理委员会'
fxgl_result_dir = base_path / '专门委员会' / '02风险管理委员会'
# 专门委员会 - 03审计委员会
sj_tpl_dir = base_tpl_path / '专门委员会模板文件' / '03审计委员会'
sj_result_dir = base_path / '专门委员会' / '03审计委员会'
# 专门委员会 - 04关联交易控制委员会
gljy_tpl_dir = base_tpl_path / '专门委员会模板文件' / '04关联交易控制委员会'
gljy_result_dir = base_path / '专门委员会' / '04关联交易控制委员会'
# 专门委员会 - 05提名及薪酬委员会
tmxc_tpl_dir = base_tpl_path / '专门委员会模板文件' / '05提名及薪酬委员会'
tmxc_result_dir = base_path / '专门委员会' / '05提名及薪酬委员会'
# 专门委员会 - 06三农金融服务委员会
snjr_tpl_dir = base_tpl_path / '专门委员会模板文件' / '06三农金融服务委员会'
snjr_result_dir = base_path / '专门委员会' / '06三农金融服务委员会'
# 专门委员会 - 07金融消费者权益保护委员会
jrxfz_tpl_dir = base_tpl_path / '专门委员会模板文件' / '07金融消费者权益保护委员会'
jrxfz_result_dir = base_path / '专门委员会' / '07金融消费者权益保护委员会'

# 公共模板
communal_template_dir = base_tpl_path / '专门委员会模板文件' / '_公共模板'

# 读取会议要素表
basis_factor_excel_glob = base_tpl_path.glob("董事会及各专委会的会议要素.xlsx")
try:
    basis_factor_excel = next(basis_factor_excel_glob)
except StopIteration:
    raise FileNotFoundError('未找到要素表，请确保要素表Excel文件名中必须包含且以以下连续字符开头【董事会及各专委会的会议要素】')
df = pd.read_excel(basis_factor_excel, sheet_name=None)
dsh_basis_factor_df = df.get('基础要素')
dsh_basis_factor_df.fillna('', inplace=True)
dsh_member_df = df.get('成员')
dsh_member_df.fillna('', inplace=True)
dsh_proposal_df = df.get('议案')
dsh_proposal_df.fillna('', inplace=True)
proposal_content_df = df.get('议案具体内容')
proposal_content_df.fillna('', inplace=True)
dsh_related_parties_df = df.get('关联方额度')
try:
    # 去除回避人员姓名中的空格
    dsh_related_parties_df['Unnamed: 4'] = dsh_related_parties_df['Unnamed: 4'].str.replace(' ', '')
    dsh_related_parties_df.fillna('', inplace=True)
except (KeyError, Exception):
    raise KeyError('请勿删除要素表中【关联方额度】sheet表的前两行（表头）')


def copy_file(result_dir, tpl_name, res_name):
    # 文件复制
    result_dir.mkdir(parents=True, exist_ok=True)
    tpl_fp = dsh_tpl_dir / tpl_name
    fp = result_dir / res_name
    try:
        shutil.copy(str(tpl_fp), str(fp))
    except PermissionError:
        print('目标文件未正常关闭，文件复制失败！请尝试重新发布一次任务')
        kill_excel()
        return None
    except Exception as e:
        print('文件复制失败！原因：%s' % e)
        kill_excel()
        return None
    return fp


def table_settings():
    """
    读取表决票表格行数设置配置文件
    :return:
    """
    try:
        with open(base_tpl_path / '董事会表决票表格行数设置.ini', 'r', encoding='utf-8') as f:
            res = f.read()
        nums = re.findall(r'\d+', res)
        nums = [int(i) for i in nums]
        return nums
    except Exception as e:
        print(f"获取表格配置失败，返回默认配置：{e}")
        return [25, 17]


def df_check(dataframe):
    # 判断df是否为空
    if not dataframe.empty:
        return dataframe.values[0]
    return ""


def date_handler(date):
    """
    日期格式转换
    :param date: Excel读取到的整数日期
    :return: 字符串格式日期
    """
    return datetime.datetime(
        *xlrd.xldate_as_tuple(date, 0)
    ).strftime('%Y{}%#m{}%#d{}').format('年', '月', '日')


def col_not_empty(obj, col):
    """
    判断列是否为空
    :param obj: df数据
    :param col: 列名
    :return: True or False
    """
    return obj[col].any()


def c2d(str_date):
    """
    中文数字转阿拉伯数字
    :param str_date: 汉字格式日期
    :return: 阿拉伯数字格式日期
    """
    return chinese2digits.takeChineseNumberFromString(str_date).get('replacedText')


def num2words(num):
    """
    100以内、年份阿拉伯数字转汉字
    :param num: 数字
    :return: 汉字
    """
    units = ["〇", "一", "二", "三", "四", "五", "六", "七", "八", "九", "〇"]
    tens = ["", "十", "二十", "三十", "四十", "五十", "六十", "七十", "八十", "九十"]
    if num < 10:
        return units[num]
    elif num < 100:
        return tens[num // 10] + (units[num % 10] if num % 10 != 0 else "")
    elif num > 2000:
        return ''.join([units[int(i)] for i in str(num)])


def date_compute(str_date, days):
    """
    日期计算
    :param str_date: 待计算日期
    :param days: 间隔日期
    :return:
    """
    try:
        format_val = time.strftime("%Y-%m-%d", time.strptime(str_date, '%Y年%m月%d日'))
        new_date = datetime.datetime.strptime(format_val, "%Y-%m-%d") - datetime.timedelta(days=days)
        final_date = new_date.strftime('%Y{}%#m{}%d{}').format('年', '月', '日')
        return final_date
    except Exception as e:
        print(f'日期计算失败！原因：{e}')
        return 'XXXXXXXX'


def _mkdir(t_dir, r_dir):
    # 创建结果文件存放目录
    r_dir.mkdir(parents=True, exist_ok=True)
    # 返回模板文件目录、结果文件目录
    return t_dir, r_dir


def rm_dir(r_dir):
    # 删除历史结果文件夹
    if r_dir.exists():
        try:
            shutil.rmtree(r_dir)
        except (PermissionError, Exception) as e:
            print('删除目录失败：%s' % e)
            kill_excel()


def docx_tpl_render(contents, f_name, res_name, tp=1, break_text=None):
    """
    模板渲染
    :param contents: 字典内容
    :param f_name: 模板文件名
    :param res_name: 结果文件名
    :param tp: 会议类型，1：董事会；2：独立董事专门会议；3、专门委员会-战略发展委员会；4、风险管理部委员会。。。
    :param break_text: 是否插入分页符、在哪个字段后面插入分页符
    :return:
    """
    if tp == 1:
        tpl_dir, result_dir = _mkdir(dsh_tpl_dir, dsh_result_dir)
    elif tp == 2:
        tpl_dir, result_dir = _mkdir(dlds_tpl_dir, dlds_result_dir)
    elif tp == 3:
        tpl_dir, result_dir = _mkdir(zlfz_tpl_dir, zlfz_result_dir)
    elif tp == 4:
        tpl_dir, result_dir = _mkdir(fxgl_tpl_dir, fxgl_result_dir)
    elif tp == 5:
        tpl_dir, result_dir = _mkdir(sj_tpl_dir, sj_result_dir)
    elif tp == 6:
        tpl_dir, result_dir = _mkdir(gljy_tpl_dir, gljy_result_dir)
    elif tp == 7:
        tpl_dir, result_dir = _mkdir(tmxc_tpl_dir, tmxc_result_dir)
    elif tp == 8:
        tpl_dir, result_dir = _mkdir(snjr_tpl_dir, snjr_result_dir)
    else:
        tpl_dir, result_dir = _mkdir(jrxfz_tpl_dir, jrxfz_result_dir)

    if isinstance(f_name, str):
        fp = tpl_dir / f_name
    else:
        fp = f_name

    try:
        docx = DocxTemplate(fp)
        docx.render(contents, autoescape=True)
        # 根据总页数插入分页符
        if break_text:
            pages_length = len(contents.get('pages'))
            if contents.get('pages2'):
                pages_length += len(contents.get('pages2'))
            paragraphs = docx.docx.paragraphs
            x = 1  # 计数，最后一页不加分页符
            for paragraph in paragraphs:
                # 插入分页符
                if contents.get('pages')[0].get(break_text) in paragraph.text:
                    if x != pages_length:
                        paragraph.add_run().add_break(WD_BREAK.PAGE)
                    x += 1
        docx.save(result_dir / res_name)
    except Exception as e:
        print('文档转换失败！原因：%s' % e)
        return str(e)
