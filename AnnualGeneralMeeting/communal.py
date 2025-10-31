# coding:utf-8
# 公用的
import datetime
import re
import shutil
import time
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import chinese2digits
import jinja2
import pandas as pd
import xlrd
from docx.enum.text import WD_BREAK
from docxtpl import DocxTemplate

from DataGeneration.both_communal import kill_excel, root_tpl_path

# 总目录
gddh_result_dir = Path(r'D:\股东会会议资料')
base_tpl_path = root_tpl_path / '_股东会会议资料模板文件'

# 股东大会
gddh_tpl_dir = base_tpl_path / '股东会材料模板文件'

# 读取会议要素表
basis_factor_excel_glob = base_tpl_path.glob("股东会会议要素.xlsx")
# print(list(basis_factor_excel_glob))
try:
    basis_factor_excel = next(basis_factor_excel_glob)
except StopIteration:
    raise FileNotFoundError('未找到要素表，请确保要素表Excel文件名中必须包含且以以下连续字符开头【股东会会议要素】')
df = pd.read_excel(
    basis_factor_excel,
    sheet_name=None,
    converters={'证件代码': str, '证券账号': str, '联系电话': str, '编号': str, 'Unnamed: 2': str}
)
basis_factor_df = df.get('基础要素')
basis_factor_df.fillna('', inplace=True)
member_df = df.get('成员')
member_df.fillna('', inplace=True)
proposal_df = df.get('议案（股东会)')
proposal_df.fillna('', inplace=True)
shareholders_df = df.get('参会股东')
shareholders_df.fillna('', inplace=True)
shareholders_df.query("证券账号 != ''", inplace=True)
voting_statistics_df = df.get('投票结果统计表（全部）')
voting_statistics_df.ffill(inplace=True, limit=2)  # 填充被合并单元格数据,为避免标志列被错误填充，设置limit参数
voting_statistics_df.fillna('', inplace=True)
voting_statistics_min_df = df.get('投票结果统计表（中小股东）')
voting_statistics_min_df.ffill(inplace=True, limit=2)
voting_statistics_min_df.fillna('', inplace=True)
related_parties_df = df.get('关联方额度')
# 去除回避人员姓名中的空格
related_parties_df['Unnamed: 4'] = related_parties_df['Unnamed: 4'].str.replace(' ', '')
related_parties_df.columns = related_parties_df.iloc[0].values
related_parties_df.drop(0, inplace=True)
related_parties_df.fillna('', inplace=True)
resolution_factor_df = df.get('决议要素')


def table_settings():
    """
    读取表决票表格设置配置
    :return:
    """
    try:
        with open(base_tpl_path / '表决票表格行数设置.ini', 'r', encoding='utf-8') as f:
            res = f.read()
        nums = re.findall(r'\d+', res)
        return [int(i) for i in nums]
    except Exception as e:
        print(f'获取行数设置失败，返回默认设置行：{e}')
        return [10, 20]


def d_round(obj):
    """
    返回四舍五入后的值
    :param obj:
    :return:
    """
    return str(Decimal(str(obj)).quantize(Decimal('0.0000'), rounding=ROUND_HALF_UP))


def compile_data(obj):
    """
    正则匹配替换议案序号为空
    :param obj: 议案名称
    :return: 不带序号的议案名称
    """
    pattern = re.compile(r'^\s*[（(]\d+[)）]\s*')  # 匹配行首的序号及可能存在的空格
    return pattern.sub('', obj).rstrip()


def compile_data_end(obj):
    """
    正则匹配替换议案序号、后缀（XXXX）为空
    :param obj: 议案名称
    :return: 不带序号及后缀的议案名称
    """
    pattern = re.compile(r'^\s*[（(]\d+[)）]\s*')  # 匹配行首的序号及可能存在的空格
    xx = pattern.sub('', obj).rstrip()
    pattern = re.compile(r'[（(].*[)）]$')  # 匹配行首的序号及可能存在的空格
    return pattern.sub('', xx).rstrip()


def date_handler(date):
    """
    日期格式转换
    :param date: Excel读取到的整数日期
    :return: 字符串格式日期
    """
    if isinstance(date, int):
        return datetime.datetime(
            *xlrd.xldate_as_tuple(date, 0)
        ).strftime('%Y{}%#m{}%#d{}').format('年', '月', '日')
    return date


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


def df_check(dataframe):
    # 判断df是否为空
    if not dataframe.empty:
        return dataframe.values[0]
    return ""


def _mkdir(t_dir, r_dir):
    # 创建结果文件存放目录
    r_dir.mkdir(parents=True, exist_ok=True)
    # 返回模板文件目录、结果文件目录
    return t_dir, r_dir


def rm_dir(r_dir):
    # 删除历史结果文件存放目录
    if r_dir.exists():
        try:
            shutil.rmtree(r_dir)
        except (PermissionError, Exception) as e:
            print('删除目录失败：%s' % e)


def copy_file(result_dir, tpl_name, res_name):
    # 文件复制
    result_dir.mkdir(parents=True, exist_ok=True)
    tpl_fp = gddh_tpl_dir / tpl_name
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


def split_proposals_list(proposals_list, step1, step2):
    """
    根据议案数量自动切分为3个子列表
    :param proposals_list: 议案名称列表
    :param step1: 第一页的切分步长
    :param step2: 第二页以后的切分步长
    :return: [[], [], []]
    """
    # 第一个子列表长度为step1
    first_part = proposals_list[:step1]

    # 剩余部分
    remaining = proposals_list[step1:]
    # 中间部分每step2个元素切分为一个子列表
    middle_parts = [remaining[i:i + step2] for i in range(0, len(remaining), step2)]

    # 最后一个子列表为剩余不足的元素
    last_part = middle_parts.pop() if middle_parts and len(middle_parts[-1]) < step2 else []

    return [first_part, middle_parts, last_part]


def docx_tpl_render(contents, f_name, res_name, break_text=None):
    """
    模板渲染
    :param contents: 字典内容
    :param f_name: 模板文件名
    :param res_name: 结果文件名
    :param break_text: 是否插入分页符、在哪个字段后面插入分页符
    :return:
    """
    if isinstance(res_name, Path):
        tpl_dir, result_dir = _mkdir(gddh_tpl_dir, res_name.parent)
    else:
        tpl_dir, result_dir = _mkdir(gddh_tpl_dir, gddh_result_dir)

    if isinstance(f_name, str):
        fp = tpl_dir / f_name
    else:
        fp = f_name

    try:
        docx = DocxTemplate(fp)
        jinja_env = jinja2.Environment()
        # 自定义jinja2过滤器，处理议案前的序号
        jinja_env.filters['compile_data'] = compile_data
        docx.render(contents, jinja_env, autoescape=True)  # autoescape=True 自动转义特殊字符，jinja2模版中应增加过滤器(| e)
        # 根据总页数插入分页符
        if break_text:
            paragraphs = docx.docx.paragraphs
            paragraphs_length = len(paragraphs) - 1
            x = 1  # 计数，最后一页不加分页符
            for paragraph in paragraphs:
                # 插入分页符
                if contents.get('pages')[0].get(break_text) in paragraph.text:
                    if x != paragraphs_length:
                        paragraph.add_run().add_break(WD_BREAK.PAGE)
                x += 1
        docx.save(result_dir / res_name)
    except Exception as e:
        print('文档转换失败！原因：%s' % e)
        return str(e)
