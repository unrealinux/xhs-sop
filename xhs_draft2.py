# -*- coding: utf-8 -*-
"""子账号（第二个号）用的 draft 工具：独立浏览器配置 .xhs-profile2。"""
import os
import sys
import runpy

HERE = os.path.dirname(os.path.abspath(__file__))
import xhs_draft as D

D.PROFILE = os.path.join(HERE, '.xhs-profile2')
sys.argv = [os.path.join(HERE, 'xhs_draft.py')] + sys.argv[1:]
runpy.run_path(os.path.join(HERE, 'xhs_draft.py'), run_name='__main__')
