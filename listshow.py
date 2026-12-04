"""
file: listshow.py
description: 列表显示模块
author: IYATT-yx
repository: https://github.com/IYATT-yx/NX-batch-PDF-exporter
copyright:  Copyright (c) 2026 IYATT-yx.
            Licensed under the MIT License. See LICENSE file in the project root for full license information.
"""
import tkinter as tk
from tkinter import ttk
import subprocess

import os

class ListShow(tk.Frame):
    def __init__(self, master, heading1: str = _('序号'), heading2: str = _('导出'), heading3: str = _('NX 图纸'), defaultStatus = _('是')):
        super().__init__(master)
        self.master = master
        self.number = 1
        self.heading1 = heading1
        self.heading2 = heading2
        self.heading3 = heading3
        self.defaultStatus = defaultStatus
        self.createWidgets()

    def createWidgets(self):
        self.tree = ttk.Treeview(self, columns=('number', 'status', 'filePath'), show='headings')
        self.tree.heading('number', text=self.heading1)
        self.tree.heading('status', text=self.heading2)
        self.tree.heading('filePath', text=self.heading3)
        self.tree.column('number', anchor=tk.CENTER, width=50, stretch=False)
        self.tree.column('status', anchor=tk.CENTER, width=50, stretch=False)
        self.tree.column('filePath', anchor=tk.W, width=200, stretch=True)

        vsb = ttk.Scrollbar(self, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)

        self.tree.grid(row=0, column=0, sticky=tk.NSEW)
        vsb.grid(row=0, column=1, sticky=tk.NS)

        self.rowconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)

        self.tree.bind('<Button-3>', self.toggleCheck) # 右键切换选中状态
        self.tree.bind('<Double-1>', self.openFileLocation) # 双击打开文件所在目录并选中文件

    def openFileLocation(self, event):
        """
        双击打开文件所在目录并选中文件（Windows）
        """
        rowId = self.tree.identify_row(event.y)
        if rowId == '':
            return
        filePath = os.path.normpath(self.tree.set(rowId)['filePath'])
        if not os.path.exists(filePath):
            return
        subprocess.Popen(['explorer', '/select,', filePath])

    def insertPrtList(self, prtList: list[str]):
        """
        插入图纸列表

        Args:
            prtList (list[str]): 图纸列表
        """
        prtList = [os.path.normpath(prt) for prt in prtList if os.path.exists(prt)]
        prtList = list(set(prtList)) # 去重
        prtList = sorted(prtList)
        for prt in prtList:
            try:
                self.tree.insert('', tk.END, iid=prt, values=(f'{self.number}', self.defaultStatus, prt))
                self.number += 1
            except tk.TclError as e:
                if 'already exists' in str(e): # 跳过重复文件
                    continue
                raise

    def clear(self):
        """
        清空图纸列表显示
        """
        self.tree.delete(*self.tree.get_children())
        self.number = 1

    def toggleCheck(self, event):
        rowId = self.tree.identify_row(event.y)
        # 点击空白处时忽略
        if rowId == '':
            return
        status = self.tree.set(rowId)['status']
        if status == _('是'):
            self.tree.set(rowId, 'status', _('否'))
        else:
            self.tree.set(rowId, 'status', _('是'))

    def setAllStatus(self, status: bool = True):
        """
        设置所有图纸的导出状态

        Args:
            status (bool, optional): 导出状态. Defaults to True.
        """
        for rowId in self.tree.get_children():
            self.tree.set(rowId, 'status', _('是') if status else _('否'))

    def setSelectedStatus(self, status: bool = True):
        """
        设置选中图纸的导出状态

        Args:
            status (bool, optional): 导出状态. Defaults to True.
        """
        for rowId in self.tree.selection():
            self.tree.set(rowId, 'status', _('是') if status else _('否'))

    def getPrtList(self) -> list[str]:
        """
        获取需要导出的图纸列表

        Returns:
            list[str]: 需要导出的图纸列表
        """
        return [self.tree.set(rowId)['filePath'] for rowId in self.tree.get_children() if self.tree.set(rowId)['status'] == _('是')]
        


