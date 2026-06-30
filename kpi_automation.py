#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""KPI考核自动化工具 v2
从结案清单、立案清单、报案清单、总清单自动计算KPI指标，
写入顺丰作业考核指标文件。
"""

import sys, os, shutil, re
from datetime import datetime, timedelta
from collections import defaultdict, Counter
import pandas as pd
import openpyxl

# ===== 配置 =====
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

def prt(msg, level="INFO"):
    t = datetime.now().strftime('%H:%M:%S')
    print(f"[{t}] {msg}")

# 代码→姓名映射
CODE_MAP = {
    '5':'孙霞','6':'黄俊健','7':'陈佳鹏','10':'洪琬莜','11':'辛晋熙',
    '12':'李科锐','15':'冯紫华','16':'陈艳兰','17':'傅爱娟','19':'王权义',
    '23':'邹倩文',
}
# 姓名标准化（别名→标准名）
NAME_ALIAS = {
    '黄俊键':'黄俊健', '冯紫兰':'冯紫华', '洪筱莜':'洪琬莜',
}

def nh(val):
    """标准化人名"""
    if pd.isna(val) or val is None:
        return None
    s = str(val).strip()
    # 如果是纯数字代码
    if s.isdigit():
        return CODE_MAP.get(s, s)
    # 如果有小数点(Excel浮点数)
    if '.' in s:
        try: s = str(int(float(s)))
        except: pass
        if s.isdigit():
            return CODE_MAP.get(s, s)
    # 中文名，先查别名再查代码
    return NAME_ALIAS.get(s, CODE_MAP.get(s, s))

# 分组
KUAI_PEI = {'李科锐','冯紫华','洪琬莜','孙霞'}
ZHONG_AN = {'王权义','陈艳兰','辛晋熙'}
ALL_EMPS = ['李科锐','冯紫华','洪琬莜','孙霞','王权义','陈艳兰','辛晋熙','傅爱娟','黄俊健','陈佳鹏']

# 岗位
ROLES = {
    '李科锐':'快赔','冯紫华':'快赔','洪琬莜':'快赔','孙霞':'快赔',
    '王权义':'大案','陈艳兰':'大案','辛晋熙':'大案',
    '傅爱娟':'理算','黄俊健':'调度',
    '陈佳鹏':'运营组长',
}

# 分数表模板行号
SCORE_ROW = {
    '孙霞':4,'洪琬莜':5,'李科锐':6,'冯紫华':7,
    '辛晋熙':8,'陈艳兰':9,'王权义':10,
    '傅爱娟':11,'黄俊健':12,'陈佳鹏':13,
    '团队':14,
}

# ===== 评分标准 =====
def score_tier(val, tier_type):
    """根据达成值返回 100/80/50/0"""
    if tier_type == 'jiansun':        # 伤残减损率
        if val >= 0.40: return 100
        if val >= 0.35: return 80
        if val >= 0.30: return 50
        return 0
    elif tier_type == 'jiean_daan':   # 大案结案率
        if val >= 0.90: return 100
        if val >= 0.80: return 80
        if val >= 0.70: return 50
        return 0
    elif tier_type == 'tracking':     # 有效跟踪率
        if val >= 0.95: return 100
        if val >= 0.90: return 80
        if val >= 0.85: return 50
        return 0
    elif tier_type == 'day30':        # 30天结案率
        if val >= 0.30: return 100
        if val >= 0.25: return 80
        if val >= 0.20: return 50
        return 0
    elif tier_type == 'jiean_kp':     # 快赔结案率
        if val >= 1.00: return 100
        if val >= 0.90: return 80
        if val >= 0.80: return 50
        return 0
    elif tier_type == 'lisuan':       # 理算及时率
        if val >= 0.95: return 100
        if val >= 0.90: return 80
        if val >= 0.85: return 50
        return 0
    elif tier_type == 'dispatch':     # 调度及时率
        if val >= 0.95: return 100
        if val >= 0.90: return 80
        if val >= 0.85: return 50
        return 0
    elif tier_type == 'quality':      # 质检差错率 (越低越好)
        if val < 0.05: return 100
        if val <= 0.08: return 80
        if val <= 0.12: return 50
        return 0
    elif tier_type == 'complaint':    # 有效投诉率 (越低越好)
        if val < 0.03: return 100
        if val < 0.05: return 80
        if val < 0.08: return 50
        return 0
    elif tier_type == 'weijue_qingli':  # 未决清理率
        if val >= 0.40: return 100
        if val >= 0.30: return 80
        if val >= 0.20: return 50
        return 0
    elif tier_type == 'system_jiean':   # 系统结案率
        if val >= 0.40: return 100
        if val >= 0.30: return 80
        if val >= 0.20: return 50
        return 0
    elif tier_type == 'team_jiansun':   # 团队减损率
        if val >= 0.20: return 100
        if val >= 0.15: return 80
        if val >= 0.10: return 50
        return 0
    elif tier_type == 'team_jiean':     # 团队当期立案结案率
        if val >= 0.50: return 100
        if val >= 0.30: return 80
        if val >= 0.20: return 50
        return 0
    elif tier_type == 'team_tracking':  # 团队跟踪率
        if val >= 0.90: return 100
        if val >= 0.80: return 80
        if val >= 0.50: return 50
        return 0
    elif tier_type == 'team_complaint': # 团队投诉率 (越低越好)
        if val <= 0: return 100
        if val <= 0.02: return 80
        if val <= 0.05: return 50
        return 0
    elif tier_type == 'team_pci':       # 团队PCI扣分
        if val == 0: return 100
        if val <= -10: return 80
        if val <= -25: return 50
        return 0
    return 0


# ===== 主流程 =====
def main():
    prt("=== KPI考核自动化 v2 ===")
    
    # ---- 确定数据文件夹和月份 ----
    data_folder = SCRIPT_DIR
    # 扫描子文件夹找 X月 格式
    month_keyword = None
    for item in os.listdir(SCRIPT_DIR):
        item_path = os.path.join(SCRIPT_DIR, item)
        if os.path.isdir(item_path):
            m = re.match(r'(\d+)月', item)
            if m:
                data_folder = item_path
                month_keyword = item
                break
    
    if not month_keyword:
        # 尝试从当前目录文件名提取
        bn = os.path.basename(SCRIPT_DIR)
        m = re.search(r'(\d+)月', bn)
        if m:
            month_keyword = m.group()
    
    prt(f"数据文件夹: {data_folder}")
    prt(f"识别月份: {month_keyword or '未知'}")
    
    # ---- 文件路径 ----
    jiean_path = os.path.join(data_folder, f'{month_keyword}已核赔通过清单清单.xlsx')
    lian_path = os.path.join(data_folder, '立案.xlsx')
    baoan_path = os.path.join(data_folder, '报案.xlsx')
    template_path = os.path.join(data_folder, f'顺丰作业考核指标{month_keyword}.xlsx')
    zong_path = os.path.join(data_folder, '总清单.xlsx')
    # 期初/期末清单: 优先精确匹配, 否则模糊匹配
    qichu_path = None
    qimo_path = None
    for fname in os.listdir(data_folder) if os.path.exists(data_folder) else []:
        fl = fname.lower()
        if '期初' in fl and fname.endswith('.xlsx'):
            qichu_path = os.path.join(data_folder, fname)
        if '期末' in fl and fname.endswith('.xlsx'):
            qimo_path = os.path.join(data_folder, fname)
    # 期末清单fallback: 没有期末清单就用总清单
    if not qimo_path and os.path.exists(zong_path):
        qimo_path = zong_path
    
    # 检查必要文件
    required = {
        '结案清单': jiean_path,
        '立案清单': lian_path,
        '报案清单': baoan_path,
        'KPI模板': template_path,
    }
    missing = [k for k, v in required.items() if not os.path.exists(v)]
    if missing:
        prt(f"错误: 缺少文件 {missing}", "ERROR")
        return
    
    has_zong = os.path.exists(zong_path)
    has_qichu = qichu_path and os.path.exists(qichu_path)
    has_qimo = qimo_path and os.path.exists(qimo_path)
    prt(f"总清单: {'有' if has_zong else '无'}, 期初: {'有' if has_qichu else '无'}, 期末: {'有' if has_qimo else '无'}")
    
    # ---- 1. 读取结案清单 ----
    prt("\n[1] 读取结案清单...")
    df = pd.read_excel(jiean_path)
    
    def find_col(dff, *keywords):
        """优先精确匹配，再子串匹配"""
        for kw in keywords:
            if kw in dff.columns:
                return kw
        for cn in dff.columns:
            for kw in keywords:
                if cn and kw in str(cn):
                    return cn
        return None
    
    # 映射责任人
    df['_h'] = df['责任人'].apply(nh)
    df = df[df['_h'].isin(ALL_EMPS)].copy()
    
    # 列定位
    col_payment = find_col(df, '总赔付金额', '总赔款金额', '赔付金额')
    col_loss = find_col(df, '减损金额', '减损')
    col_tracking = find_col(df, '是否有效')
    col_day30 = find_col(df, '是否30天结案', '30天')
    col_submit = find_col(df, '提交19号时间', '提核赔时间')
    col_report_time = find_col(df, '报案时间')
    col_complaint = find_col(df, '投诉', '有效投诉')
    
    prt(f"  支付列: {col_payment}, 减损列: {col_loss}, 跟踪列: {col_tracking}, 30天列: {col_day30}")
    
    # 总结案量
    total_cases_all = df['报案号'].nunique()
    
    # ---- 按人统计基础数据 ----
    prt("\n[1a] 按人统计...")
    stats = {}
    for name in ALL_EMPS:
        pdf = df[df['_h'] == name].copy()
        cc = len(pdf)  # 总结案件数
        
        # 撤案: 总赔付金额==0
        pay_series = pd.to_numeric(pdf[col_payment], errors='coerce').fillna(0) if col_payment else pd.Series([0]*cc)
        cancel = int((pay_series == 0).sum())
        nc = cc - cancel  # 非撤案
        
        # 已决赔款 (非撤案的总赔付)
        pay = pay_series[pay_series > 0].sum()
        
        # 减损金额
        loss_series = pd.to_numeric(pdf[col_loss], errors='coerce').fillna(0) if col_loss else pd.Series([0]*cc)
        loss = loss_series.sum()
        jiansun_cases = int((loss_series > 0).sum())  # 减损案数
        
        # 有效跟踪数
        tracking = 0
        if col_tracking:
            for v in pdf[col_tracking]:
                if v is not None and '是' in str(v):
                    tracking += 1
        
        # 30天内结案数
        inner30 = 0
        if col_day30:
            for v in pdf[col_day30]:
                if v is not None and '是' in str(v):
                    inner30 += 1
        
        # 理算及时数 (提交19号时间或提核赔时间≤报案时间的下个工作日)
        timely_lisuan = 0
        if col_submit and col_report_time:
            for _, row in pdf.iterrows():
                submit = row.get(col_submit)
                rt = row.get(col_report_time)
                if pd.notna(submit) and pd.notna(rt):
                    try:
                        s = pd.Timestamp(submit)
                        r = pd.Timestamp(rt)
                        if s.date() <= r.date() + timedelta(days=1):
                            timely_lisuan += 1
                    except:
                        pass
        
        # 投诉数 (考核期内)
        complaint_cnt = 0
        if col_complaint:
            for v in pdf[col_complaint]:
                if v is not None and str(v).strip() not in ('', '0', '否', '无'):
                    complaint_cnt += 1
        
        stats[name] = {
            'cases': cc,
            'cancel': cancel,
            'non_cancel': nc,
            'pay': pay,
            'loss': loss,
            'jiansun_cases': jiansun_cases,
            'tracking': tracking,
            'inner30': inner30,
            'timely_lisuan': timely_lisuan,
            'complaint_cnt': complaint_cnt,
            'dispatch_cases': 0,
        }
    
    # ---- 2. 立案清单 (调度案件量) ----
    prt("\n[2] 读取立案清单...")
    try:
        df_lian = pd.read_excel(lian_path)
        # 找责任人列和立案号列
        col_lian_handler = find_col(df_lian, '责任人')
        col_lian_id = find_col(df_lian, '立案号')
        total_lian = 0
        if col_lian_handler and col_lian_id:
            total_lian = df_lian[col_lian_id].nunique()
            for _, row in df_lian.iterrows():
                h = nh(row[col_lian_handler])
                if h in stats:
                    stats[h]['dispatch_cases'] += 1
        prt(f"  立案量: {total_lian}")
        for nm in ALL_EMPS:
            prt(f"  {nm} 调度量: {stats[nm]['dispatch_cases']}")
    except Exception as e:
        prt(f"  立案读取失败: {e}", "ERROR")
    
    # ---- 3. 报案清单 (调度及时率) ----
    prt("\n[3] 读取报案清单...")
    df_baoan = None
    total_baoan = 0
    timely_dispatched = 0
    try:
        df_baoan = pd.read_excel(baoan_path)
        col_baoan_time = find_col(df_baoan, '报案时间')
        col_dispatch_time = find_col(df_baoan, '下发时间', '调度时间', '组长下发时间')
        if col_baoan_time and col_dispatch_time:
            total_baoan = len(df_baoan)
            for _, row in df_baoan.iterrows():
                bt = row.get(col_baoan_time)
                dt = row.get(col_dispatch_time)
                if pd.notna(bt) and pd.notna(dt):
                    try:
                        if (pd.Timestamp(dt) - pd.Timestamp(bt)).days <= 2:
                            timely_dispatched += 1
                    except:
                        pass
            prt(f"  报案量: {total_baoan}, 及时下发(≤2天): {timely_dispatched}")
    except Exception as e:
        prt(f"  报案读取失败: {e}", "ERROR")
    
    # ---- 4. KPI模板 (质检差错/投诉判定/监管投诉) ----
    prt("\n[4] 读取KPI模板...")
    quality_map = {}
    complaint_ok_map = {}
    reg_complaint_map = {}
    try:
        wb_tpl = openpyxl.load_workbook(template_path, data_only=True)
        # 找分数表: 优先用名字含"分数"或"分数表"的sheet
        tpl_sheet_name = None
        for sn in wb_tpl.sheetnames:
            if '分数' in sn or 'KPI' in sn:
                tpl_sheet_name = sn
                break
        if not tpl_sheet_name:
            tpl_sheet_name = wb_tpl.sheetnames[0]
        ws_tpl = wb_tpl[tpl_sheet_name]
        # 找底部数据区: 读表头行确定列位置
        bottom_header_row = None
        for r in range(15, min(ws_tpl.max_row + 1, 50)):
            row_vals = [ws_tpl.cell(r, c).value for c in range(1, 20)]
            if any(v is not None for v in row_vals):
                prt(f"    R{r}: {[v for v in row_vals if v is not None][:5]}...")
            if any(v and ('结案量' in str(v) or '差错' in str(v) or '跟踪' in str(v)) for v in row_vals):
                bottom_header_row = r
                break
        
        if bottom_header_row:
            headers_bottom = [str(ws_tpl.cell(bottom_header_row, c).value or '') for c in range(1, 20)]
            col_b_name = None
            col_b_quality = None
            col_b_complaint = None
            col_b_reg = None
            for i, h in enumerate(headers_bottom):
                if '差错' in h: col_b_quality = i + 1
                if '有效投诉' in h: col_b_complaint = i + 1
                if '监管' in h and '投诉' not in h: col_b_reg = i + 1
                if '姓名' in h or '人员' in h: col_b_name = i + 1
            
            if not col_b_name:
                col_b_name = 1  # default A列
            
            for r in range(bottom_header_row + 1, ws_tpl.max_row + 1):
                name_cell = ws_tpl.cell(r, col_b_name).value
                if not name_cell:
                    continue
                nm = nh(name_cell)
                if nm not in ALL_EMPS:
                    continue
                if col_b_quality:
                    quality_map[nm] = ws_tpl.cell(r, col_b_quality).value or 0
                if col_b_complaint:
                    complaint_ok_map[nm] = ws_tpl.cell(r, col_b_complaint).value or 0
                if col_b_reg:
                    reg_complaint_map[nm] = ws_tpl.cell(r, col_b_reg).value or 0
        wb_tpl.close()
        prt(f"  质检数据: {quality_map}")
        prt(f"  有效投诉: {complaint_ok_map}")
        prt(f"  监管投诉: {reg_complaint_map}")
    except Exception as e:
        prt(f"  KPI模板读取失败: {e}", "ERROR")
    
    # ---- 5. 陈佳鹏指标: 未决清理率(期初+期末), 系统结案率(总清单) ----
    prt("\n[5] 读取陈佳鹏数据...")
    weijue_qingli_rate = 0
    system_jiean_rate = 0
    denom_w = 0; nume_w = 0       # 未决清理率 分母/分子
    closed = 0; total_zong = 0    # 系统结案率 分子/分母
    
    if has_zong:
        try:
            df_zong = pd.read_excel(zong_path)
            col_zong_status = find_col(df_zong, '案件核赔状态')
            total_zong = len(df_zong)
            if col_zong_status:
                closed = (df_zong[col_zong_status].astype(str).str.contains('已结案')).sum()
            system_jiean_rate = closed / total_zong if total_zong > 0 else 0
            prt(f"  系统结案率: {closed}/{total_zong}={system_jiean_rate:.4f}")
        except Exception as e:
            prt(f"  总清单读取失败: {e}", "ERROR")
    else:
        prt("  总清单: 无(系统结案率跳过)")
    
    if has_qichu and has_qimo and month_keyword:
        try:
            df_qichu = pd.read_excel(qichu_path)
            df_qimo = pd.read_excel(qimo_path)
            
            month_num = int(re.search(r'(\d+)', month_keyword).group(1))
            year = datetime.now().year
            try:
                month_start = datetime(year, month_num, 1)
                # 考核月下月1日
                if month_num == 12:
                    month_end = datetime(year + 1, 1, 1)
                else:
                    month_end = datetime(year, month_num + 1, 1)
            except:
                month_start = datetime.now().replace(day=1)
                month_end = (month_start.replace(day=28) + timedelta(days=7)).replace(day=1)
            
            # === 未决清理率 ===
            # 分母: 期初清单中 待理算/未决(非已结案/已核赔) 且 报案时间 < 当月1日
            col_qichu_status = find_col(df_qichu, '案件核赔状态')
            col_qichu_baoan = find_col(df_qichu, '报案时间')
            if col_qichu_status and col_qichu_baoan:
                status_ok = ~df_qichu[col_qichu_status].astype(str).str.contains('已结案|已核赔', na=False)
                baoan_dt = pd.to_datetime(df_qichu[col_qichu_baoan], errors='coerce')
                baoan_ok = baoan_dt.notna() & (baoan_dt < month_start)
                denom_w = (status_ok & baoan_ok).sum()
            
            # 分子: 期末清单中, 
            #   1) 剔除待理算(保留已核赔通过/已结案) 
            #   2) 核赔完成日期在考核月内 [month_start, month_end)
            #   3) 报案时间 < month_start (剔除考核月报案)
            col_qimo_status = find_col(df_qimo, '案件核赔状态')
            col_qimo_baoan = find_col(df_qimo, '报案时间')
            col_qimo_done = find_col(df_qimo, '核赔完成日期')
            
            if col_qimo_status and col_qimo_baoan and col_qimo_done:
                status_ok = ~df_qimo[col_qimo_status].astype(str).str.contains('待理算', na=False)
                baoan_dt = pd.to_datetime(df_qimo[col_qimo_baoan], errors='coerce')
                baoan_ok = baoan_dt.notna() & (baoan_dt < month_start)
                done_dt = pd.to_datetime(df_qimo[col_qimo_done], errors='coerce')
                done_ok = done_dt.notna() & (done_dt >= month_start) & (done_dt < month_end)
                nume_w = (status_ok & baoan_ok & done_ok).sum()
            weijue_qingli_rate = nume_w / denom_w if denom_w > 0 else 0
            prt(f"  未决清理率: {nume_w}/{denom_w}={weijue_qingli_rate:.4f}")
        except Exception as e:
            prt(f"  期初/期末清单读取失败: {e}", "ERROR")
    else:
        prt(f"  期初清单/期末清单: 缺少({'期初清单.xlsx' if not has_qichu else ''}{' ' if not has_qichu and not has_qimo else ''}{'期末清单.xlsx' if not has_qimo else ''}), 未决清理率跳过")
    
    # ---- 6. 计算KPI指标 ----
    prt("\n[6] 计算KPI指标...")
    
    # 汇总全队投诉数 (模板底部)
    total_complaints_ok = sum(complaint_ok_map.values())
    total_reg_complaints = sum(reg_complaint_map.values())
    
    # 读模板底部理算/调度专用数据 (R25子表头区域)
    ls_dispatch_data = {}  # name -> {提案量, 及时理算, 及时下发, ...}
    total_cases_template = total_cases_all  # 默认用结案清单的, 后续可能被模板覆盖
    for r in range(26, ws_tpl.max_row + 1):
        name_cell = ws_tpl.cell(r, 1).value
        if not name_cell: continue
        nm = nh(name_cell)
        if nm not in ALL_EMPS: continue
        ls_dispatch_data[nm] = {
            '提案量': ws_tpl.cell(r, 2).value or 0,
            '当月总结案量': ws_tpl.cell(r, 4).value or 0,
            '及时下发': ws_tpl.cell(r, 6).value or 0,
            '及时理算': ws_tpl.cell(r, 7).value or 0,
            '非撤案': ws_tpl.cell(r, 8).value or 0,
        }
        # 用模板总结案量覆盖 (模板值可能比结案清单大)
        tpl_total = ws_tpl.cell(r, 4).value
        if tpl_total and int(tpl_total) > total_cases_template:
            total_cases_template = int(tpl_total)
    
    for name in ALL_EMPS:
        s = stats.get(name, {})
        role = ROLES.get(name, '未知')
        cc = s.get('cases', 0)
        nc = s.get('non_cancel', 0)
        loss = s.get('loss', 0)
        pay = s.get('pay', 0)
        tracking = s.get('tracking', 0)
        inner30 = s.get('inner30', 0)
        timely_lisuan = s.get('timely_lisuan', 0)
        dispatch_cases = s.get('dispatch_cases', 0)
        complaint_cnt = s.get('complaint_cnt', 0)
        
        indicators = {}
        
        # 1. 伤残减损率 (大案 25%)
        if role == '大案':
            denom = pay + loss
            rate = loss / denom if denom > 0 else 0
            indicators['jiansun_rate'] = round(rate, 4)
            indicators['jiansun_score'] = score_tier(rate, 'jiansun')
        
        # 2. 当期结案率 (大案 25%)
        if role == '大案':
            rate = cc / dispatch_cases if dispatch_cases > 0 else 0
            indicators['jiean_daan_rate'] = min(round(rate, 4), 9.9999)
            indicators['jiean_daan_score'] = score_tier(rate, 'jiean_daan')
        
        # 3. 有效跟踪率 (大案/快赔 20%)
        if role in ('大案', '快赔'):
            rate = tracking / nc if nc > 0 else 0
            indicators['tracking_rate'] = round(rate, 4)
            indicators['tracking_score'] = score_tier(rate, 'tracking')
        
        # 4. 30天结案率 (快赔 25%)
        if role == '快赔':
            rate = inner30 / nc if nc > 0 else 0
            indicators['day30_rate'] = round(rate, 4)
            indicators['day30_score'] = score_tier(rate, 'day30')
        
        # 5. 当期结案率 (快赔 25%)
        if role == '快赔':
            rate = cc / dispatch_cases if dispatch_cases > 0 else 0
            indicators['jiean_kp_rate'] = min(round(rate, 4), 9.9999)
            indicators['jiean_kp_score'] = score_tier(rate, 'jiean_kp')
        
        # 6. 理算及时率 (理算 40%) - 及时理算/非撤案件数
        if role == '理算':
            lsd = ls_dispatch_data.get(name, {})
            timely_ls = lsd.get('及时理算', 0)
            non_cancel_tpl = lsd.get('非撤案', 0)
            denom = non_cancel_tpl if non_cancel_tpl > 0 else cc
            rate = timely_ls / denom if denom > 0 else 0
            indicators['lisuan_rate'] = round(rate, 4)
            indicators['lisuan_score'] = score_tier(rate, 'lisuan')
        
        # 7. 当期结案率 (理算/调度 30%) - 当月总结案量/当月立案量
        if role in ('理算', '调度'):
            # 优先用模板的当月总结案量
            denom_cases = total_cases_template if total_cases_template > total_cases_all else total_cases_all
            rate = denom_cases / total_lian if total_lian > 0 else 0
            indicators['jiean_ls_rate'] = min(round(rate, 4), 9.9999)
            indicators['jiean_ls_score'] = score_tier(rate, 'jiean_daan')
        
        # 8. 调度及时率 (调度 40%) - 使用模板及时下发数
        if role == '调度':
            lsd = ls_dispatch_data.get(name, {})
            timely_dp = lsd.get('及时下发', 0)
            rate = timely_dp / total_baoan if total_baoan > 0 else 0
            indicators['dispatch_rate'] = round(rate, 4)
            indicators['dispatch_score'] = score_tier(rate, 'dispatch')
        
        # 9. 质检差错率 (全体 15%)
        qc = quality_map.get(name, 0)
        rate = qc / cc if cc > 0 else 0
        indicators['quality_rate'] = round(rate, 4)
        indicators['quality_score'] = score_tier(rate, 'quality')
        
        # 10. 有效投诉率 (全体 15%)
        rate = complaint_cnt / cc if cc > 0 else 0
        indicators['complaint_rate'] = round(rate, 4)
        indicators['complaint_score'] = score_tier(rate, 'complaint')
        
        # ---- 计算加权总分 ----
        scores = []
        weights = []
        
        if role == '大案':
            for k, w in [('jiansun_score', 25), ('jiean_daan_score', 25),
                          ('tracking_score', 20), ('quality_score', 15), ('complaint_score', 15)]:
                if k in indicators:
                    scores.append(indicators[k] * w / 100)
                    weights.append(w)
        elif role == '快赔':
            for k, w in [('tracking_score', 20), ('day30_score', 25),
                          ('jiean_kp_score', 25), ('quality_score', 15), ('complaint_score', 15)]:
                if k in indicators:
                    scores.append(indicators[k] * w / 100)
                    weights.append(w)
        elif role == '理算':
            for k, w in [('lisuan_score', 40), ('jiean_ls_score', 30),
                          ('quality_score', 15), ('complaint_score', 15)]:
                if k in indicators:
                    scores.append(indicators[k] * w / 100)
                    weights.append(w)
        elif role == '调度':
            for k, w in [('dispatch_score', 40), ('jiean_ls_score', 30),
                          ('quality_score', 15), ('complaint_score', 15)]:
                if k in indicators:
                    scores.append(indicators[k] * w / 100)
                    weights.append(w)
        elif role == '运营组长':
            # 未决清理率 35%, 系统结案率 35%, 质检 15%, 投诉 15%
            ws35 = weijue_qingli_rate
            wj_score = score_tier(ws35, 'weijue_qingli')
            sj35 = system_jiean_rate
            sj_score = score_tier(sj35, 'system_jiean')
            indicators['weijue_qingli_rate'] = round(ws35, 4)
            indicators['weijue_qingli_score'] = wj_score
            indicators['system_jiean_rate'] = round(sj35, 4)
            indicators['system_jiean_score'] = sj_score
            
            for k, w in [('weijue_qingli_score', 35), ('system_jiean_score', 35),
                          ('quality_score', 15), ('complaint_score', 15)]:
                if k in indicators:
                    scores.append(indicators[k] * w / 100)
                    weights.append(w)
        
        total_weight = sum(weights)
        kpi_score = sum(scores) / (total_weight / 100) if total_weight > 0 else 0
        kpi_score = min(round(kpi_score, 1), 100)
        
        # PCI: 监管投诉扣分
        pci = reg_complaint_map.get(name, 0) * (-5)
        
        indicators['kpi_score'] = kpi_score
        indicators['pci'] = pci
        indicators['final_score'] = kpi_score + pci
        s['indicators'] = indicators
        s['role'] = role
    
    # ---- 6b. 团队聚合指标 ----
    prt("\n[6b] 计算团队指标...")
    team_stats = {'indicators': {}, 'role': '团队'}
    
    # 汇总全队基础数据
    total_cc = sum(stats[nm]['cases'] for nm in ALL_EMPS)
    total_tracking = sum(stats[nm]['tracking'] for nm in ALL_EMPS)
    total_loss = sum(stats[nm]['loss'] for nm in ALL_EMPS if ROLES.get(nm) == '大案')
    total_pay = sum(stats[nm]['pay'] for nm in ALL_EMPS if ROLES.get(nm) == '大案')
    total_non_cancel = sum(stats[nm]['non_cancel'] for nm in ALL_EMPS)
    total_complaint_cnt = sum(stats[nm]['complaint_cnt'] for nm in ALL_EMPS)
    total_complaints_ok_team = sum(complaint_ok_map.values())
    total_quality_team = sum(quality_map.values())
    total_reg_team = sum(reg_complaint_map.values())
    
    # 减损率 = total_loss / (total_loss + total_pay)
    denom_jiansun = total_loss + total_pay
    team_jiansun_rate = total_loss / denom_jiansun if denom_jiansun > 0 else 0
    
    # 当期立案结案率 = total_closed / total_lian
    team_jiean_rate = total_cases_all / total_lian if total_lian > 0 else 0
    
    # 跟踪率 = total_tracking / total_cc
    team_tracking_rate = total_tracking / total_cc if total_cc > 0 else 0
    
    # 系统结案率 = same as 陈佳鹏
    team_system_rate = system_jiean_rate
    
    # 未决清理率 = same as 陈佳鹏
    team_weijue_rate = weijue_qingli_rate
    
    # 投诉率 = total_complaints_ok_team / total_cc
    team_complaint_rate = total_complaints_ok_team / total_cc if total_cc > 0 else 0
    
    # PCI = 总监管投诉扣分
    team_pci = total_reg_team * (-5)
    
    # 评分
    team_jiansun_score = score_tier(team_jiansun_rate, 'team_jiansun')
    team_jiean_score = score_tier(team_jiean_rate, 'team_jiean')
    team_tracking_score = score_tier(team_tracking_rate, 'team_tracking')
    team_system_score = score_tier(team_system_rate, 'system_jiean')
    team_weijue_score = score_tier(team_weijue_rate, 'weijue_qingli')
    team_complaint_score = score_tier(team_complaint_rate, 'team_complaint')
    team_pci_score = score_tier(team_pci, 'team_pci')
    
    # 加权 KPI: 减损15% + 结案20% + 跟踪10% + 未决15% + 系统15% + 投诉15% + PCI10%
    team_kpi = (team_jiansun_score * 0.15 + team_jiean_score * 0.20 +
                team_tracking_score * 0.10 + team_weijue_score * 0.15 +
                team_system_score * 0.15 + team_complaint_score * 0.15 +
                team_pci_score * 0.10)
    team_kpi = min(round(team_kpi, 1), 100)
    
    team_stats['indicators'] = {
        'team_jiansun_rate': round(team_jiansun_rate, 4),
        'team_jiansun_score': team_jiansun_score,
        'team_jiean_rate': min(round(team_jiean_rate, 4), 9.9999),
        'team_jiean_score': team_jiean_score,
        'team_tracking_rate': round(team_tracking_rate, 4),
        'team_tracking_score': team_tracking_score,
        'team_system_rate': round(team_system_rate, 4),
        'team_system_score': team_system_score,
        'team_weijue_rate': round(team_weijue_rate, 4),
        'team_weijue_score': team_weijue_score,
        'team_complaint_rate': round(team_complaint_rate, 4),
        'team_complaint_score': team_complaint_score,
        'team_pci': team_pci,
        'kpi_score': team_kpi,
        'pci': team_pci,
        'final_score': team_kpi + team_pci,
    }
    team_stats['role'] = '团队'
    stats['团队'] = team_stats
    
    prt(f"  团队: 减损率={team_jiansun_rate:.4f}({team_jiansun_score})")
    prt(f"        结案率={team_jiean_rate:.4f}({team_jiean_score})")
    prt(f"        跟踪率={team_tracking_rate:.4f}({team_tracking_score})")
    prt(f"        未决清理率={team_weijue_rate:.4f}({team_weijue_score})")
    prt(f"        系统结案率={team_system_rate:.4f}({team_system_score})")
    prt(f"        投诉率={team_complaint_rate:.4f}({team_complaint_score})")
    prt(f"        PCI={team_pci}({team_pci_score})")
    prt(f"        KPI总分={team_kpi}, 最终={team_kpi+team_pci}")
    
    # ---- 7. 排名 ----
    # 排除陈佳鹏（运营组长单独排名或全部参与? 按之前逻辑全部参与排名）
    ranking = sorted(
        [(name, stats[name]['indicators']['final_score']) for name in ALL_EMPS],
        key=lambda x: x[1], reverse=True
    )
    rank_map = {}
    for idx, (nm, score) in enumerate(ranking):
        if idx > 0 and score == ranking[idx-1][1]:
            rank_map[nm] = rank_map[ranking[idx-1][0]]
        else:
            rank_map[nm] = idx + 1
    
    prt("排名:", ranking)
    
    # ---- 8. 写入输出文件 ----
    prt("\n[7] 写入输出文件...")
    month_str = month_keyword or 'X月'
    out_path = os.path.join(SCRIPT_DIR, f'顺丰作业考核指标{month_str}.xlsx')
    
    # 先备份
    if os.path.exists(out_path):
        backup = out_path.replace('.xlsx', f'_backup_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
        shutil.copy2(out_path, backup)
        prt(f"  备份: {backup}")
    
    # 基于模板写
    if os.path.exists(template_path):
        shutil.copy2(template_path, out_path)
    
    wb_out = openpyxl.load_workbook(out_path)
    # 找分数表sheet
    out_sheet_name = None
    for sn in wb_out.sheetnames:
        if '分数' in sn or 'KPI' in sn:
            out_sheet_name = sn
            break
    if not out_sheet_name:
        out_sheet_name = wb_out.sheetnames[0]
    ws_out = wb_out[out_sheet_name]
    
    # 保存所有合并单元格范围 (用于后续恢复)
    saved_merges = [str(m) for m in ws_out.merged_cells.ranges]
    
    # 解除全部合并单元格 (避免 MergedCell 写入报错)
    for merged in list(ws_out.merged_cells.ranges):
        ws_out.unmerge_cells(str(merged))
    
    # ---- 写入头部KPI分数 ----
    # 构建 bottom_row 映射: name -> R18-R29 数据行
    _kp_dalan = [n for n in ALL_EMPS if n not in ('傅爱娟', '黄俊健', '陈佳鹏')]
    bottom_row = {}
    for idx, name in enumerate(_kp_dalan):
        bottom_row[name] = 18 + idx
    bottom_row['傅爱娟'] = 26
    bottom_row['黄俊健'] = 27
    bottom_row['陈佳鹏'] = 29
    bottom_row['团队'] = 31
    
    for name in list(ALL_EMPS) + ['团队']:
        if name not in SCORE_ROW:
            continue
        r = SCORE_ROW[name]
        br = bottom_row.get(name, 0)
        s = stats.get(name, {})
        ind = s.get('indicators', {})
        role = s.get('role', '')
        
        # A: 姓名, B: 岗位
        ws_out.cell(r, 1, name)
        display_role = '未决' if name == '陈佳鹏' else ('全体' if name == '团队' else role)
        ws_out.cell(r, 2, display_role)
        
        # 达成公式和得分公式的辅助函数
        def fm_rate(col, formula):
            """写达成公式, 如不可用则写'/'"""
            ws_out.cell(r, col, formula)
        def fm_score(col, formula):
            """写得分配方"""
            ws_out.cell(r, col, formula)
        def fm_na(col):
            ws_out.cell(r, col, '/')
        
        # === 团队专属指标 (所有列一次写完) ===
        if role == '团队':
            br = bottom_row.get('团队', 31)
            # G-H: 减损率 (15%)
            fm_rate(7, f'=IF(J{br}=0,0,I{br}/J{br})')
            fm_score(8, f'=IF(G{r}>=0.4,100,IF(G{r}>=0.35,80,IF(G{r}>=0.3,50,0)))')
            # I-J: 当期立案结案率 (20%)
            fm_rate(9, f'=IF(E{br}=0,0,D{br}/E{br})')
            fm_score(10, f'=IF(I{r}>=1,100,IF(I{r}>=0.9,80,IF(I{r}>=0.8,50,0)))')
            # K-L: 跟踪率 (10%)
            fm_rate(11, f'=IF(B{br}=0,0,F{br}/B{br})')
            fm_score(12, f'=IF(K{r}>=0.95,100,IF(K{r}>=0.9,80,IF(K{r}>=0.85,50,0)))')
            # M-V: '/'
            for c in range(13, 23): fm_na(c)
            # W-X: 未决清理率 (15%) — 引陈佳鹏 R29
            fm_rate(23, '=IF(B29=0,0,C29/B29)')
            fm_score(24, f'=IF(W{r}>=0.5,100,IF(W{r}>=0.3,80,IF(W{r}>=0.2,50,0)))')
            # Y-Z: 系统结案率 (15%) — 引陈佳鹏 R29
            fm_rate(25, '=IF(E29=0,0,D29/E29)')
            fm_score(26, f'=IF(Y{r}>=0.4,100,IF(Y{r}>=0.3,80,IF(Y{r}>=0.2,50,0)))')
            # AA-AB: '/'
            fm_na(27); fm_na(28)
            # AC-AD: 投诉率 (15%)
            fm_rate(29, f'=IF(B{br}=0,0,N{br}/B{br})')
            fm_score(30, f'=IF(AC{r}<=0.03,100,IF(AC{r}<=0.05,80,IF(AC{r}<=0.08,50,0)))')
            # AE-AF: 监管投诉 (10%)
            ws_out.cell(r, 31).value = f'=O{br}'
            fm_score(32, f'=AE{r}*(-5)')
        else:
            # === 个人指标 (原有逻辑) ===
            # G-H (7-8): 减损 (大案)
            if role == '大案':
                fm_rate(7, f'=IF(J{br}=0,0,MIN(I{br}/J{br},1))')
                fm_score(8, f'=IF(G{r}>=0.4,100,IF(G{r}>=0.35,80,IF(G{r}>=0.3,50,0)))')
            else:
                fm_na(7); fm_na(8)
            
            # I-J (9-10): 大案结案率 (大案)
            if role == '大案':
                fm_rate(9, f'=IF(D{br}=0,0,B{br}/D{br})')
                fm_score(10, f'=IF(I{r}>=0.9,100,IF(I{r}>=0.8,80,IF(I{r}>=0.7,50,0)))')
            else:
                fm_na(9); fm_na(10)
            
            # K-L (11-12): 跟踪率 (大案+快赔)
            if role in ('大案', '快赔'):
                fm_rate(11, f'=IF(B{br}-K{br}=0,0,F{br}/(B{br}-K{br}))')
                fm_score(12, f'=IF(K{r}>=0.95,100,IF(K{r}>=0.9,80,IF(K{r}>=0.85,50,0)))')
            else:
                fm_na(11); fm_na(12)
            
            # M-N (13-14): 30天结案率 (快赔)
            if role == '快赔':
                fm_rate(13, f'=IF(B{br}-K{br}=0,0,G{br}/(B{br}-K{br}))')
                fm_score(14, f'=IF(M{r}>=0.3,100,IF(M{r}>=0.25,80,IF(M{r}>=0.2,50,0)))')
            else:
                fm_na(13); fm_na(14)
            
            # O-P (15-16): 快赔结案率 (快赔)
            if role == '快赔':
                fm_rate(15, f'=IF(D{br}=0,0,B{br}/D{br})')
                fm_score(16, f'=IF(O{r}>=1,100,IF(O{r}>=0.9,80,IF(O{r}>=0.8,50,0)))')
            else:
                fm_na(15); fm_na(16)
            
            # Q-R (17-18): 理算及时率 (理算)
            if role == '理算':
                fm_rate(17, f'=IF(H{br}=0,0,G{br}/H{br})')
                fm_score(18, f'=IF(Q{r}>=0.95,100,IF(Q{r}>=0.9,80,IF(Q{r}>=0.85,50,0)))')
            else:
                fm_na(17); fm_na(18)
            
            # S-T (19-20): 当期结案率 (理算+调度)
            if role in ('理算', '调度'):
                fm_rate(19, f'=IF(C{br}=0,0,D{br}/C{br})')
                fm_score(20, f'=IF(S{r}>=1,100,IF(S{r}>=0.9,80,IF(S{r}>=0.8,50,0)))')
            else:
                fm_na(19); fm_na(20)
            
            # U-V (21-22): 调度及时率 (调度)
            if role == '调度':
                fm_rate(21, f'=IF(E{br}=0,0,F{br}/E{br})')
                fm_score(22, f'=IF(U{r}>=0.95,100,IF(U{r}>=0.9,80,IF(U{r}>=0.85,50,0)))')
            else:
                fm_na(21); fm_na(22)
            
            # === W-Z (23-26): 陈佳鹏专属 或 '/' ===
            if role == '运营组长':
                fm_rate(23, f'=IF(B{br}=0,0,C{br}/B{br})')   # 未决清理率
                fm_score(24, f'=IF(W{r}>=0.5,100,IF(W{r}>=0.3,80,IF(W{r}>=0.2,50,0)))')
                fm_rate(25, f'=IF(E{br}=0,0,D{br}/E{br})')   # 系统结案率
                fm_score(26, f'=IF(Y{r}>=0.4,100,IF(Y{r}>=0.3,80,IF(Y{r}>=0.2,50,0)))')
            else:
                for c in [23, 24, 25, 26]:
                    fm_na(c)
            
            # === AA-AF (27-32): 质检, 投诉, 监管 ===
            # AA-AB (27-28): 质检差错率
            if role in ('理算', '调度'):
                fm_rate(27, f'=IF(D{br}=0,0,P{br}/D{br})')
            else:
                fm_rate(27, f'=IF(B{br}=0,0,P{br}/B{br})')
            fm_score(28, f'=IF(AA{r}<=0.05,100,IF(AA{r}<=0.08,80,IF(AA{r}<=0.12,50,0)))')
        
            # AC-AD (29-30): 有效投诉率
            if role in ('理算', '调度'):
                fm_rate(29, f'=IF(D{br}=0,0,N{br}/D{br})')
            else:
                fm_rate(29, f'=IF(B{br}=0,0,N{br}/B{br})')
            fm_score(30, f'=IF(AC{r}<=0.03,100,IF(AC{r}<=0.05,80,IF(AC{r}<=0.08,50,0)))')
            
            # AE-AF (31-32): 监管投诉
            ws_out.cell(r, 31, reg_complaint_map.get(name, 0))
            fm_score(32, f'=AE{r}*(-5)')
        
        # === KPI(E), PCI(F), 总分(C), 排名(D) ===
        if role == '快赔':
            kpi_formula = f'=L{r}*0.2+N{r}*0.25+P{r}*0.25+AB{r}*0.15+AD{r}*0.15'
        elif role == '大案':
            kpi_formula = f'=H{r}*0.25+J{r}*0.25+L{r}*0.2+AB{r}*0.15+AD{r}*0.15'
        elif role == '理算':
            kpi_formula = f'=R{r}*0.4+T{r}*0.3+AB{r}*0.15+AD{r}*0.15'
        elif role == '调度':
            kpi_formula = f'=T{r}*0.3+V{r}*0.4+AB{r}*0.15+AD{r}*0.15'
        elif role == '运营组长':
            kpi_formula = f'=X{r}*0.35+Z{r}*0.35+AB{r}*0.15+AD{r}*0.15'
        elif role == '团队':
            # 团队公式: 减损G-H + 结案I-J + 跟踪K-L + 未决W-X + 系统Y-Z + 投诉AC-AD + 监管AE-AF
            # 已在上面的循环中写入，这里跳过(团队没走上面的role分支)
            pass
        else:
            kpi_formula = ''
        
        if role == '团队':
            # 团队公式全部自己写
            ws_out.cell(r, 5).value = '=H14*0.15+J14*0.2+L14*0.1+X14*0.15+Z14*0.15+AD14*0.15+AF14*0.1'
            ws_out.cell(r, 6).value = '=AF14'
            ws_out.cell(r, 3).value = '=E14+F14'
            ws_out.cell(r, 4).value = '=RANK(C14,C$4:C$14)'
        else:
            ws_out.cell(r, 5).value = kpi_formula           # E: KPI
            ws_out.cell(r, 6).value = f'=AF{r}'              # F: PCI
            ws_out.cell(r, 3).value = f'=E{r}+F{r}'          # C: 总分
            ws_out.cell(r, 4).value = f'=RANK(C{r},C$4:C$14)'  # D: 排名
    
    # ---- 写入底部数据区 ----
    prt("  写入底部数据...")
    # 快赔/大案 (R18-R24): 排除理算/调度/运营组长
    bottom_kp_dalan = [n for n in ALL_EMPS if n not in ('傅爱娟', '黄俊健', '陈佳鹏')]
    for idx, name in enumerate(bottom_kp_dalan):
        r = 18 + idx
        s = stats.get(name, {})
        ws_out.cell(r, 1, name)                             # A: 姓名
        ws_out.cell(r, 2, s.get('cases', 0))                # B: 当月结案量
        # C: 及时理算数 (快赔/大案不需要, 留空)
        ws_out.cell(r, 4, s.get('dispatch_cases', 0))       # D: 调度案件量
        # E: 当天提交 (快赔/大案不需要)
        ws_out.cell(r, 6, s.get('tracking', 0))             # F: 有效跟踪
        ws_out.cell(r, 7, s.get('inner30', 0))              # G: 30天内
        # H: 有效减损案数 + I: 系统减损金额 + J: 已决赔款+减损金额 (大案统计)
        jiansun_cases = s.get('jiansun_cases', 0)
        if jiansun_cases > 0:
            ws_out.cell(r, 8, jiansun_cases)                  # H: 减损案件数
            ws_out.cell(r, 9, round(s.get('loss', 0), 2))    # I: 系统减损金额
            ws_out.cell(r, 10, round(s.get('pay', 0) + s.get('loss', 0), 2))  # J: 已决赔款+减损金额
        # K: 撤案件数 (公式 B-K = 非撤案数, 作跟踪率/30天率分母)
        ws_out.cell(r, 11, s.get('cancel', 0))
        # N: 有效投诉
        ws_out.cell(r, 14, complaint_ok_map.get(name, 0))
        # O: 监管投诉
        ws_out.cell(r, 15, reg_complaint_map.get(name, 0))
        # P: 差错
        ws_out.cell(r, 16, quality_map.get(name, 0))
    
    # 理算/调度子表头 R25 保持模板原有值 (不覆盖), 数据写 R26-R27
    ls_dispatch_rows = [('傅爱娟', 26), ('黄俊健', 27)]
    for name, r in ls_dispatch_rows:
        if name not in ALL_EMPS: continue
        lsd = ls_dispatch_data.get(name, {})
        s = stats.get(name, {})
        ws_out.cell(r, 1, name)                             # A: 姓名
        ws_out.cell(r, 2, lsd.get('提案量', 0))              # B: 当月提案量
        ws_out.cell(r, 3, total_lian)                       # C: 当月立案量
        ws_out.cell(r, 4, lsd.get('当月总结案量', total_cases_template))  # D: 当月总结案量
        ws_out.cell(r, 5, total_baoan)                      # E: 当月报案件数
        ws_out.cell(r, 6, lsd.get('及时下发', 0))            # F: 及时下发件数
        ws_out.cell(r, 7, lsd.get('及时理算', 0))            # G: 当天提交/当天提案量
        ws_out.cell(r, 8, lsd.get('非撤案', 0))              # H: 非撤案件数
        ws_out.cell(r, 14, complaint_ok_map.get(name, 0))   # N: 投诉
        ws_out.cell(r, 15, reg_complaint_map.get(name, 0))  # O: 监管
        ws_out.cell(r, 16, quality_map.get(name, 0))        # P: 差错
    
    # 陈佳鹏底部数据: R28=子表头(模板保留), R29=数据
    ws_out.cell(29, 1, '陈佳鹏')
    ws_out.cell(29, 2, denom_w)                             # B: 期初未决数
    ws_out.cell(29, 3, nume_w)                              # C: 期末未决清理数
    ws_out.cell(29, 4, closed)                              # D: 当月结案量
    ws_out.cell(29, 5, total_zong)                          # E: 总案件量
    # N=投诉, O=监管, P=差错
    ws_out.cell(29, 14, complaint_ok_map.get('陈佳鹏', 0))  # N: 投诉
    ws_out.cell(29, 15, reg_complaint_map.get('陈佳鹏', 0)) # O: 监管
    ws_out.cell(29, 16, quality_map.get('陈佳鹏', 0))       # P: 差错
    
    # === 团队底部数据: R30=子表头(模板保留), R31=数据 ===
    team_s = stats.get('团队', {})
    team_i = team_s.get('indicators', {}) if team_s else {}
    
    # 汇总团队底层数据用于公式引用
    total_cc_team = sum(stats[nm]['cases'] for nm in ALL_EMPS)
    total_tracking_team = sum(stats[nm]['tracking'] for nm in ALL_EMPS)
    total_loss_team = sum(stats[nm]['loss'] for nm in ALL_EMPS if ROLES.get(nm) == '大案')
    total_pay_team = sum(stats[nm]['pay'] for nm in ALL_EMPS if ROLES.get(nm) == '大案')
    total_c_ok_team = sum(complaint_ok_map.values())
    total_r_team = sum(reg_complaint_map.values())
    total_q_team = sum(quality_map.values())
    
    ws_out.cell(31, 1, '团队')
    ws_out.cell(31, 2, total_cc_team)                       # B: 总当月结案量
    ws_out.cell(31, 4, total_cc_team)                       # D: 总结案量(用于结案率)
    ws_out.cell(31, 5, total_lian)                          # E: 总立案量(用于结案率分母)
    ws_out.cell(31, 6, total_tracking_team)                 # F: 总跟踪数
    ws_out.cell(31, 9, round(total_loss_team, 2))           # I: 总减损金额
    ws_out.cell(31, 10, round(total_loss_team + total_pay_team, 2))  # J: 总减损+赔付
    ws_out.cell(31, 11, sum(stats[nm]['cancel'] for nm in ALL_EMPS))  # K: 总撤案数
    ws_out.cell(31, 14, total_c_ok_team)                    # N: 总投诉
    ws_out.cell(31, 15, total_r_team)                       # O: 总监管投诉
    ws_out.cell(31, 16, total_q_team)                       # P: 总差错
    prt(f"  团队底部: B={total_cc_team} D={total_cc_team} E={total_lian} F={total_tracking_team} I={round(total_loss_team,2)} J={round(total_loss_team+total_pay_team,2)}")
    
    # 恢复合并单元格 (保留模板的R1-R3标题布局 + B4:B7/B8:B10岗位分组)
    for merge_range in saved_merges:
        ws_out.merge_cells(merge_range)
    
    wb_out.save(out_path)
    prt(f"\n  输出文件: {out_path}")
    prt("=== 完成 ===")

if __name__ == '__main__':
    try:
        main()
    except Exception as e:
        prt(f"执行失败: {e}", "ERROR")
        import traceback
        traceback.print_exc()
