# coding:utf-8
import ctypes
import os
import shutil
import time
from pathlib import Path

import pywintypes
import win32con
import win32gui
import xlwings as xw
from win32com.client import Dispatch

root_tpl_path = Path(r'D:\董办会议资料模板目录')


def kill_excel():
    # 杀死进程
    os.system('taskkill /im EXCEL.EXE')
    os.system('taskkill /im et.exe')


def change_app():
    try:
        xl = xw._xlwindows.COMRetryObjectWrapper(Dispatch('Ket.Application'))
    except pywintypes.com_error:
        xl = xw._xlwindows.COMRetryObjectWrapper(Dispatch('Excel.Application'))
    impl = xw._xlwindows.App(visible=False, add_book=False, xl=xl)
    app = xw.App(visible=False, add_book=False, impl=impl)
    app.display_alerts = False
    return app


def win_tip(title, msg, wait=0):
    # 带超时时间的弹框
    # hwnd = win32gui.GetDesktopWindow()
    hwnd = win32gui.GetForegroundWindow()

    res = ctypes.windll.user32.MessageBoxTimeoutW(
        hwnd, msg, title, win32con.MB_OKCANCEL | win32con.MB_ICONWARNING, 0, wait
    )
    return res


def copy_file(tpl_dir, tpl_name, result_dir, res_name):
    # 文件复制
    result_dir.mkdir(parents=True, exist_ok=True)
    tpl_fp = tpl_dir / tpl_name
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


def logging(log):
    """
    日志记录
    :param log: 日志内容
    :return:
    """
    log_dir = r"D:\RPA Projects\DataGeneration\logs"
    if not os.path.exists(log_dir):
        os.makedirs(log_dir)
    fp = os.path.join(log_dir, f'log{time.strftime("%Y%m%d")}.txt')
    with open(fp, 'a+', encoding='utf-8') as f:
        f.write(f'[{time.strftime("%Y-%m-%d %H:%M:%S")}] {str(log)}\n')
