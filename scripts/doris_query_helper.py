#!/usr/bin/env python3
# --*-- conding:utf-8 --*--
# Doris 查询辅助模块 - 供 check_report 脚本使用
# 复用 doris_to_nebula.py 中的 Doris 连接配置

import sys
import os

# 导入 doris_to_nebula 的连接配置
from doris_to_nebula import doris_DB, mysql_conn

_doris_conn = None

def init_doris_pool():
    """初始化 Doris 连接（复用 doris_to_nebula 的配置）"""
    global _doris_conn
    if _doris_conn is None:
        _doris_conn = mysql_conn(doris_DB)
        if not _doris_conn:
            print("❌ Doris 数据库连接失败")
            sys.exit(1)
    return _doris_conn

def query_doris(sql):
    """执行 Doris 查询，返回字典列表"""
    import pandas as pd
    conn = init_doris_pool()
    # 重新获取连接（防止超时断开）
    if not conn.open:
        conn = mysql_conn(doris_DB)
        if not conn:
            print("❌ Doris 重新连接失败")
            return []
        global _doris_conn
        _doris_conn = conn
    try:
        df = pd.read_sql_query(sql, conn, coerce_float=False)
        df = df.fillna('')
        return df.to_dict(orient='records')
    except Exception as e:
        # 重试一次
        try:
            conn = mysql_conn(doris_DB)
            if conn:
                global _doris_conn
                _doris_conn = conn
                df = pd.read_sql_query(sql, conn, coerce_float=False)
                df = df.fillna('')
                return df.to_dict(orient='records')
        except:
            pass
        print(f"❌ 查询失败: {e}")
        return []

def close_doris_pool():
    """关闭 Doris 连接"""
    global _doris_conn
    if _doris_conn:
        try:
            _doris_conn.close()
        except:
            pass
        _doris_conn = None
