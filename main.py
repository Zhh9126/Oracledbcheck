#!/usr/bin/env python3
# -*- coding:utf-8 -*-
from __future__ import unicode_literals
# 修复 exceptions 模块缺失问题
import sys
import os
import types

try:
    import exceptions
except ImportError:
    # 创建一个虚拟的 exceptions 模块
    exceptions = types.ModuleType('exceptions')
    
    # 添加一些常见的异常类
    class StandardError(Exception):
        pass
    
    class ImportError(Exception):
        pass
    
    class RuntimeError(Exception):
        pass
    
    class SystemError(Exception):
        pass
    
    class ValueError(Exception):
        pass
    
    class TypeError(Exception):
        pass
    
    # 将这些类添加到虚拟模块中
    exceptions.StandardError = StandardError
    exceptions.ImportError = ImportError
    exceptions.RuntimeError = RuntimeError
    exceptions.SystemError = SystemError
    exceptions.ValueError = ValueError
    exceptions.TypeError = TypeError
    
    # 将虚拟模块添加到 sys.modules
    sys.modules['exceptions'] = exceptions

import itertools
import math
import datetime
import argparse
import subprocess
import logging
import logging.handlers
import socket
import re
import time
from pathlib import Path
import cx_Oracle
from cx_Oracle import OperationalError, DatabaseError, ProgrammingError
import docx
from docx.shared import Cm, Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docxtpl import DocxTemplate
import configparser
import importlib
import json
import hashlib
import base64
from datetime import datetime, timedelta
import platform
import io
import timeit  # 用于计时

# 新增：Excel报告生成支持
try:
    import openpyxl
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    HAS_EXCEL = True
except ImportError:
    HAS_EXCEL = False

# 彻底修复docx打包后模板缺失问题
def fix_docx_template_path():
    """彻底修复docx库打包后模板文件路径问题（适配移动目录）"""
    try:
        # 核心修复：以程序所在目录为基准创建模板目录
        if getattr(sys, 'frozen', False):
            base_path = os.path.dirname(sys.executable)
        else:
            base_path = os.path.dirname(os.path.abspath(__file__))
        
        # 定义必需的模板文件内容
        TEMPLATE_CONTENTS = {
            'document.xml': '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p/>
  </w:body>
</w:document>''',
            'default-header.xml': '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>''',
            'default-footer.xml': '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>'''
        }
        
        # 在程序所在目录创建docx模板目录
        docx_template_dir = os.path.join(base_path, 'docx_templates')
        os.makedirs(docx_template_dir, exist_ok=True)
        
        # 检查并补全缺失的模板文件
        missing_templates = []
        for tpl_name, tpl_content in TEMPLATE_CONTENTS.items():
            tpl_path = os.path.join(docx_template_dir, tpl_name)
            # 如果文件不存在或为空，写入应急模板
            if not os.path.exists(tpl_path) or os.path.getsize(tpl_path) == 0:
                with open(tpl_path, 'w', encoding='utf-8') as f:
                    f.write(tpl_content)
                missing_templates.append(tpl_name)
        
        # 强制指定docx库的模板目录
        if hasattr(docx, 'templates'):
            docx.templates.__path__ = [docx_template_dir]
        
        # 方案2: 如果docx有parts模块，也设置其路径
        if hasattr(docx, 'parts'):
            try:
                docx.parts.template_path = docx_template_dir
            except:
                pass
        
        # 方案3: 环境变量设置
        os.environ['DOCX_TEMPLATE_PATH'] = docx_template_dir
        
        # 验证模板是否可用
        try:
            test_doc_path = os.path.join(base_path, 'test_docx_template_valid.docx')
            test_doc = docx.Document()
            test_doc.add_paragraph("测试文档 - 模板验证成功")
            test_doc.save(test_doc_path)
            if os.path.exists(test_doc_path):
                os.remove(test_doc_path)
            return True
        except Exception as e:
            # 备用方案: 使用内存创建文档
            try:
                from io import BytesIO
                buffer = BytesIO()
                test_doc = docx.Document()
                test_doc.add_paragraph("内存测试文档")
                test_doc.save(buffer)
                return True
            except Exception as e2:
                return False
    
    except Exception as e:
        return False

# 初始化执行docx路径修复（程序启动时执行）
fix_docx_template_path()

importlib.reload(sys)

# 核心修复：获取资源路径函数（以程序所在目录为基准，兼容打包后移动）
def get_resource_path(relative_path):
    """获取资源的绝对路径（优先程序所在目录，兼容打包后移动）"""
    if getattr(sys, 'frozen', False):
        # 打包后：可执行文件所在目录
        base_path = os.path.dirname(sys.executable)
    else:
        # 未打包：脚本所在目录
        base_path = os.path.dirname(os.path.abspath(__file__))
    
    # 拼接绝对路径
    abs_path = os.path.join(base_path, relative_path)
    return abs_path

# 修复SQL模板文件路径问题（适配移动目录+权限适配+INI格式修复）
def fix_sql_template_path(template_path):
    """修复SQL模板文件路径，确保文件存在+兼容低权限用户+INI格式正确"""
    # 使用您提供的可以正常执行的SQL语句
    default_sql_content = '''[version]
query = SELECT * FROM v$version

[createtime]
query = SELECT created FROM v$database

[database_overview]
query = SELECT name, dbid, db_unique_name, created, platform_name, log_mode, open_mode FROM v$database

[instance_info]
query = SELECT instance_number, instance_name, host_name, version, startup_time, ROUND((SYSDATE - startup_time), 2) as days_running, status FROM v$instance

[memory_usage]
query = SELECT 'SGA' as memory_area, ROUND(SUM(bytes)/1024/1024/1024, 2) as total_gb, ROUND(SUM(bytes - free_memory)/1024/1024/1024, 2) as used_gb, ROUND((SUM(bytes - free_memory)/SUM(bytes))*100, 2) as usage_percent FROM (SELECT bytes, 0 as free_memory FROM v$sgastat UNION ALL SELECT bytes, bytes as free_memory FROM v$sgastat WHERE name = 'free memory')

[cpu_usage]
query = SELECT (SELECT value FROM v$parameter WHERE name = 'cpu_count') as cpu_cores, ROUND((SELECT value FROM v$sysstat WHERE name = 'CPU used by this session') / (SELECT value FROM v$sysstat WHERE name = 'CPU used by this session' AND ROWNUM = 1) * 100, 2) as db_cpu_usage, ROUND((SELECT busy_time / (busy_time + idle_time) * 100 FROM (SELECT SUM(CASE WHEN stat_name = 'BUSY_TIME' THEN value ELSE 0 END) as busy_time, SUM(CASE WHEN stat_name = 'IDLE_TIME' THEN value ELSE 0 END) as idle_time FROM v$osstat WHERE stat_name IN ('BUSY_TIME', 'IDLE_TIME'))), 2) as system_cpu_usage FROM dual

[db_size]
query = SELECT tablespace_name, ROUND(SUM(bytes) / 1024 / 1024 / 1024, 2) AS total_gb, ROUND(SUM(bytes - free_bytes) / 1024 / 1024 / 1024, 2) AS used_gb, ROUND(SUM(free_bytes) / 1024 / 1024 / 1024, 2) AS free_gb, ROUND((SUM(bytes - free_bytes) / SUM(bytes)) * 100, 2) AS pct_used FROM ( SELECT tablespace_name, bytes, (SELECT SUM(bytes) FROM dba_free_space WHERE tablespace_name = a.tablespace_name) AS free_bytes FROM dba_data_files a UNION ALL SELECT tablespace_name, bytes, (SELECT SUM(bytes) FROM dba_free_space WHERE tablespace_name = a.tablespace_name) AS free_bytes FROM dba_temp_files a ) GROUP BY tablespace_name

[lock_info]
query = SELECT s.sid, s.serial#, s.username, s.status, s.machine, s.program, s.sql_id, l.type lock_type, DECODE(l.lmode, 0, 'None', 1, 'Null', 2, 'Row-S (SS)', 3, 'Row-X (SX)', 4, 'Share', 5, 'S/Row-X (SSX)', 6, 'Exclusive', TO_CHAR(l.lmode) ) lock_mode, l.ctime time_held FROM v$session s, v$lock l WHERE s.sid = l.sid AND l.block > 0

[tbtop10]
query = SELECT * FROM ( SELECT owner, segment_name AS table_name, tablespace_name, ROUND(bytes / 1024 / 1024 / 1024, 2) AS size_gb FROM dba_segments WHERE segment_type = 'TABLE' ORDER BY bytes DESC ) WHERE ROWNUM <= 10
'''
    
    actual_path = get_resource_path(template_path)
    
    # 确保目录存在
    template_dir = os.path.dirname(actual_path)
    if not os.path.exists(template_dir):
        os.makedirs(template_dir, exist_ok=True)
    
    try:
        # 强制删除旧文件（如果存在）
        if os.path.exists(actual_path):
            os.remove(actual_path)
        
        # 写入新的SQL模板内容
        with open(actual_path, 'w', encoding='utf-8') as f:
            f.write(default_sql_content)
        
        # 验证模板文件是否能被ConfigParser正常解析
        config_test = configparser.ConfigParser()
        config_test.read(actual_path, encoding='utf-8')
        if config_test.sections():
            return actual_path
        else:
            return None
            
    except Exception as e:
        return None
    
    return actual_path

# 从配置文件中安全地获取SQL语句
def get_sql_from_config(config, section):
    """从配置文件中安全地获取SQL语句"""
    try:
        sql = config.get(section, 'query').strip()
        return sql
    except Exception as e:
        return None

# 许可证明理类
class SimpleCrypto:
    """简单的加密解密类，兼容Python 3.6以上"""
    
    def __init__(self, secret="ODB_SECRET_2024"):
        self.secret = secret.encode('utf-8')
    
    def _xor_encrypt_decrypt(self, data, key):
        key_len = len(key)
        result = bytearray()
        for i, byte in enumerate(data):
            result.append(byte ^ key[i % key_len])
        return bytes(result)
    
    def encrypt(self, text):
        data = text.encode('utf-8')
        key = hashlib.sha256(self.secret).digest()[:32]
        encrypted = self._xor_encrypt_decrypt(data, key)
        return base64.b64encode(encrypted).decode('utf-8')
    
    def decrypt(self, token):
        try:
            encrypted = base64.b64decode(token.encode('utf-8'))
            key = hashlib.sha256(self.secret).digest()[:32]
            decrypted = self._xor_encrypt_decrypt(encrypted, key)
            return decrypted.decode('utf-8')
        except Exception as e:
            raise ValueError(f"解密失败: {e}")

class LicenseValidator:
    """许可证验证类（适配Oracle）"""

    def __init__(self, license_file="oracle_inspector.lic"):
        self.license_file = get_resource_path(license_file)  # 修复：许可证文件路径
        self.trial_days = 366
        self.crypto = SimpleCrypto()
        self._init_license_system()

    def _parse_datetime(self, date_string):
        try:
            return datetime.fromisoformat(date_string)
        except AttributeError:
            try:
                if 'T' in date_string:
                    date_part, time_part = date_string.split('T')
                    year, month, day = map(int, date_part.split('-'))
                    time_parts = time_part.split(':')
                    hour, minute = int(time_parts[0]), int(time_parts[1])
                    second = int(time_parts[2].split('.')[0]) if len(time_parts) > 2 else 0
                    return datetime(year, month, day, hour, minute, second)
                else:
                    date_part, time_part = date_string.split(' ')
                    year, month, day = map(int, date_part.split('-'))
                    hour, minute, second = map(int, time_part.split(':'))
                    return datetime(year, month, day, hour, minute, second)
            except Exception as e:
                return datetime.now()

    def _format_datetime(self, dt):
        return dt.strftime('%Y-%m-%dT%H:%M:%S')

    def _init_license_system(self):
        if not os.path.exists(self.license_file):
            self._create_trial_license()

    def _create_trial_license(self):
        create_time = datetime.now()
        expire_time = create_time + timedelta(days=self.trial_days)
        
        license_data = {
            "type": "TRIAL",
            "create_time": self._format_datetime(create_time),
            "expire_time": self._format_datetime(expire_time),
            "machine_id": self._get_machine_id(),
            "signature": self._generate_signature("TRIAL", create_time)
        }
        encrypted_data = self.crypto.encrypt(json.dumps(license_data))
        with open(self.license_file, 'w') as f:
            f.write(encrypted_data)

    def _get_machine_id(self):
        try:
            machine_info = f"{platform.node()}-{platform.system()}-{platform.release()}"
            return hashlib.md5(machine_info.encode()).hexdigest()[:16]
        except:
            return "unknown_machine"

    def _generate_signature(self, license_type, create_time):
        """基于创建时间生成签名（固定不变）"""
        key = "ODB2024TRL"
        signature_data = f"{license_type}-{create_time.strftime('%Y%m%d')}-{key}"
        return hashlib.sha256(signature_data.encode()).hexdigest()

    def _verify_signature(self, license_data):
        try:
            create_time = self._parse_datetime(license_data["create_time"])
            expected_signature = self._generate_signature(license_data["type"], create_time)
            return license_data["signature"] == expected_signature
        except:
            return False

    def validate_license(self):
        try:
            if not os.path.exists(self.license_file):
                return False, "许可证文件不存在", 0

            with open(self.license_file, 'r') as f:
                encrypted_data = f.read().strip()
            
            decrypted_data = self.crypto.decrypt(encrypted_data)
            license_data = json.loads(decrypted_data)

            if not self._verify_signature(license_data):
                return False, "许可证签名无效", 0

            expire_time = self._parse_datetime(license_data["expire_time"])
            remaining_days = (expire_time - datetime.now()).days

            if remaining_days < 0:
                return False, "许可证已过期", 0

            license_type = license_data.get("type", "TRIAL")
            
            if license_type == "TRIAL":
                return True, f"试用版许可证有效，剩余 {remaining_days} 天", remaining_days
            else:
                return True, f"{license_type}版许可证有效", remaining_days

        except Exception as e:
            return False, f"许可证验证失败: {str(e)}", 0

# 日志配置（调整日志输出，避免与美化输出冲突）
def getlogger():
    logger = logging.getLogger('oracle_check')
    logger.setLevel(logging.WARNING)  # 只输出警告和错误
    if not logger.handlers:
        handler = logging.StreamHandler()
        formatter = logging.Formatter('⚠️  %(asctime)s - %(levelname)s - %(message)s')
        handler.setFormatter(formatter)
        logger.addHandler(handler)
    return logger

logger = getlogger()

# 控制台输出美化工具类
class ConsolePrinter:
    @staticmethod
    def print_separator():
        print("=" * 60)
    
    @staticmethod
    def print_title(title):
        ConsolePrinter.print_separator()
        print(f"{title}")
        ConsolePrinter.print_separator()
    
    @staticmethod
    def print_success(msg):
        print(f"✓ {msg}")
    
    @staticmethod
    def print_info(msg):
        print(f"ℹ️  {msg}")
    
    @staticmethod
    def print_warning(msg):
        print(f"⚠️  {msg}")
    
    @staticmethod
    def print_error(msg):
        print(f"❌ {msg}")
    
    @staticmethod
    def print_progress(current, total, prefix="", suffix="", length=40):
        """打印进度条"""
        percent = 100 * (current / float(total))
        filled_length = int(length * current // total)
        bar = "█" * filled_length + "-" * (length - filled_length)
        print(f"\r{prefix} {current}/{total} |{bar}| {percent:.1f}% {suffix}", end="", flush=True)
        if current >= total:
            print()  # 完成后换行

# 命令行参数解析
class passArgu(object):
    def get_argus(self):
        all_info = argparse.ArgumentParser(
            description="--example: python3 main.py -C templates/sqltemplates.ini -L '标签名称'")
        all_info.add_argument('-C', '--sqltemplates', required=False, default='templates/sqltemplates.ini',
                              help='SQL模板文件路径')
        all_info.add_argument('-L', '--label', required=False, help='数据库检查标签')
        return all_info.parse_args()

# 交互式输入Oracle数据库连接信息（增加权限提示）
def input_db_info():
    """交互式输入Oracle数据库连接信息（增加权限提示）"""
    print("\n请输入Oracle数据库连接信息")
    print("⚠️  提示：获取完整数据需SYSDBA权限，普通用户可能部分数据无法获取")
    
    host = input("主机地址 [localhost]: ").strip() or "localhost"
    
    port_input = input("端口 [1521]: ").strip()
    port = int(port_input) if port_input and port_input.isdigit() else 1521
    
    service_name = input("服务名 [orcl]: ").strip() or "orcl"
    
    user = input("用户名 [system]: ").strip() or "system"
    
    import getpass
    password = getpass.getpass("密码: ").strip()
    
    mode = input("连接模式 [sysdba]: ").strip().lower() or "sysdba"  # 默认sysdba，提高权限
    print(f"ℹ️  连接模式：{mode}（推荐sysdba以获取完整数据）")
    
    db_name = input("数据库名称(用于报告标识) [Oracle_Server]: ").strip() or "Oracle_Server"
    
    # 验证连接
    print(f"\n🔄 正在验证连接 {host}:{port}/{service_name}...")
    try:
        dsn = cx_Oracle.makedsn(host, port, service_name=service_name)
        mode_map = {
            "normal": cx_Oracle.DEFAULT_AUTH,
            "sysdba": cx_Oracle.SYSDBA,
            "sysoper": cx_Oracle.SYSOPER
        }
        connection_mode = mode_map.get(mode, cx_Oracle.DEFAULT_AUTH)
        
        conn = cx_Oracle.connect(
            user=user,
            password=password,
            dsn=dsn,
            mode=connection_mode
        )
        conn.close()
        ConsolePrinter.print_success(f"成功连接到 Oracle 数据库 {host}:{port}/{service_name}")
        return {
            'name': db_name,
            'ip': host,
            'port': port,
            'service_name': service_name,
            'user': user,
            'password': password,
            'mode': mode
        }
    except OperationalError as e:
        ConsolePrinter.print_error(f"连接失败: 无法建立连接 - {e}")
    except DatabaseError as e:
        ConsolePrinter.print_error(f"数据库错误: {e}")
        if "ORA-01031" in str(e):
            ConsolePrinter.print_warning("⚠️  权限不足！请使用SYSDBA模式或拥有DBA权限的用户")
    except Exception as e:
        ConsolePrinter.print_error(f"发生错误: {e}")
        
    retry = input("是否重新输入? (y/n) [n]: ").strip().lower()
    if retry == 'y':
        return input_db_info()
    return None

# 执行SQL查询（增强错误处理+权限提示）
def execute_query(db_info, sql):
    """执行Oracle SQL查询并返回结果（增强错误处理+权限提示）"""
    try:
        dsn = cx_Oracle.makedsn(db_info['ip'], db_info['port'], service_name=db_info['service_name'])
        mode_map = {
            "normal": cx_Oracle.DEFAULT_AUTH,
            "sysdba": cx_Oracle.SYSDBA,
            "sysoper": cx_Oracle.SYSOPER
        }
        connection_mode = mode_map.get(db_info['mode'], cx_Oracle.DEFAULT_AUTH)
        
        conn = cx_Oracle.connect(
            user=db_info['user'],
            password=db_info['password'],
            dsn=dsn,
            mode=connection_mode
        )
        cursor = conn.cursor()
        cursor.execute(sql)
        columns = [col[0] for col in cursor.description] if cursor.description else []
        data = cursor.fetchall()
        conn.close()
        
        return {"columns": columns, "data": data}
    except ProgrammingError as e:
        # 权限不足或表不存在错误
        error_msg = str(e)
        logger.error(f"SQL执行失败（权限/语法错误）: {error_msg} | SQL: {sql[:200]}...")
        
        # 根据错误类型提供更友好的提示
        if "ORA-00904" in error_msg:
            ConsolePrinter.print_error(f"SQL执行失败: 字段不存在 - 可能是Oracle版本不兼容")
            ConsolePrinter.print_warning("⚠️  建议使用SYSDBA权限连接，或联系DBA检查SQL兼容性")
        elif "ORA-00942" in error_msg:
            ConsolePrinter.print_error(f"SQL执行失败: 表或视图不存在")
            ConsolePrinter.print_warning("⚠️  权限不足，请使用SYSDBA模式或授权相关权限")
        elif "ORA-01031" in error_msg:
            ConsolePrinter.print_error(f"SQL执行失败: 权限不足")
            ConsolePrinter.print_warning("⚠️  权限不足，请切换到SYSDBA模式或授权相关权限")
        else:
            ConsolePrinter.print_error(f"SQL执行失败: {error_msg}")
        
        return {"columns": [], "data": []}  # 返回空结果，让程序继续运行
    except OperationalError as e:
        logger.error(f"数据库连接错误: {str(e)} | SQL: {sql[:200]}...")
        ConsolePrinter.print_error(f"数据库连接错误: {str(e)}")
        return {"columns": [], "data": []}
    except Exception as e:
        logger.error(f"执行SQL失败: {str(e)} | SQL: {sql[:200]}...")
        ConsolePrinter.print_error(f"SQL执行失败: {str(e)}")
        return {"columns": [], "data": []}

# 使用系统命令获取主机磁盘使用率
def get_host_disk_usage():
    """使用系统命令获取磁盘使用率"""
    try:
        disk_data = []
        if platform.system() == "Windows":
            # Windows 系统
            result = subprocess.Popen(["wmic", "logicaldisk", "get", "deviceid,size,freespace", "/format:csv"], 
                                    stdout=subprocess.PIPE, stderr=subprocess.PIPE)
            stdout, stderr = result.communicate(timeout=10)
            output = stdout.decode('utf-8', errors='ignore')
            lines = output.strip().split('\n')[1:]  # 跳过标题行
            for line in lines:
                if line.strip():
                    parts = line.split(',')
                    if len(parts) >= 4:
                        device = parts[1]
                        total_bytes = int(parts[2]) if parts[2] else 0
                        free_bytes = int(parts[3]) if parts[3] else 0
                        used_bytes = total_bytes - free_bytes
                        total_gb = round(total_bytes / (1024**3), 2)
                        used_gb = round(used_bytes / (1024**3), 2)
                        free_gb = round(free_bytes / (1024**3), 2)
                        usage_percent = round((used_bytes / total_bytes) * 100, 2) if total_bytes > 0 else 0
                        
                        disk_data.append([
                            device,
                            device + "\\",
                            "NTFS",  # 假设文件系统
                            total_gb,
                            used_gb,
                            free_gb,
                            usage_percent
                        ])
        else:
            # Linux/Unix 系统
            result = subprocess.Popen(["df", "-h"], stdout=subprocess.PIPE, stderr=subprocess.PIPE)
            stdout, stderr = result.communicate(timeout=10)
            output = stdout.decode('utf-8', errors='ignore')
            lines = output.strip().split('\n')[1:]  # 跳过标题行
            for line in lines:
                parts = line.split()
                if len(parts) >= 6:
                    device = parts[0]
                    mountpoint = parts[5]
                    fstype = "ext4"  # 假设文件系统（实际可通过df -T获取，但简化处理）
                    
                    # 解析大小（可能包含 G、M 等单位）
                    size_str = parts[1]
                    used_str = parts[2]
                    avail_str = parts[3]
                    usage_percent_str = parts[4].rstrip('%')
                    
                    # 转换为GB的辅助函数
                    def to_gb(size_str):
                        if not size_str:
                            return 0.0
                        size_str = size_str.strip().upper()
                        if size_str.endswith('G'):
                            return round(float(size_str[:-1]), 2)
                        elif size_str.endswith('M'):
                            return round(float(size_str[:-1]) / 1024, 2)
                        elif size_str.endswith('T'):
                            return round(float(size_str[:-1]) * 1024, 2)
                        elif size_str.endswith('K'):
                            return round(float(size_str[:-1]) / (1024**2), 2)
                        else:
                            try:
                                return round(float(size_str), 2)
                            except:
                                return 0.0
                    
                    total_gb = to_gb(size_str)
                    used_gb = to_gb(used_str)
                    free_gb = to_gb(avail_str)
                    
                    try:
                        usage_percent = float(usage_percent_str)
                    except:
                        usage_percent = 0.0
                    
                    disk_data.append([
                        device,
                        mountpoint,
                        fstype,
                        total_gb,
                        used_gb,
                        free_gb,
                        usage_percent
                    ])
        
        return {"columns": ["设备", "挂载点", "文件系统", "总大小(GB)", "已用(GB)", "可用(GB)", "使用率(%)"], "data": disk_data}
    except Exception as e:
        ConsolePrinter.print_warning(f"获取磁盘使用率失败: {str(e)}")
        return {"columns": ["设备", "挂载点", "文件系统", "总大小(GB)", "已用(GB)", "可用(GB)", "使用率(%)"], "data": []}

# 使用系统命令获取主机内存使用率
def get_host_memory_usage():
    """使用系统命令获取内存使用率"""
    try:
        memory_data = []
        if platform.system() == "Windows":
            # Windows 系统
            result = subprocess.Popen(["wmic", "OS", "get", "TotalVisibleMemorySize,FreePhysicalMemory", "/format:value"], 
                                    stdout=subprocess.PIPE, stderr=subprocess.PIPE)
            stdout, stderr = result.communicate(timeout=10)
            output = stdout.decode('utf-8', errors='ignore')
            lines = output.strip().split('\n')
            total_mem_kb = 0
            free_mem_kb = 0
            
            for line in lines:
                if "TotalVisibleMemorySize" in line:
                    total_mem_kb = int(line.split('=')[1].strip()) if '=' in line else 0
                elif "FreePhysicalMemory" in line:
                    free_mem_kb = int(line.split('=')[1].strip()) if '=' in line else 0
            
            if total_mem_kb > 0:
                total_gb = round(total_mem_kb / (1024**2), 2)  # KB -> GB
                free_gb = round(free_mem_kb / (1024**2), 2)
                used_gb = round(total_gb - free_gb, 2)
                usage_percent = round((used_gb / total_gb) * 100, 2)
                
                memory_data = [
                    ["物理内存", total_gb, used_gb, free_gb, usage_percent],
                    ["交换分区", 0.0, 0.0, 0.0, 0.0]  # Windows交换分区简化处理
                ]
        else:
            # Linux/Unix 系统（读取/proc/meminfo更准确）
            with open('/proc/meminfo', 'r') as f:
                mem_info = f.readlines()
            
            mem_stats = {}
            for line in mem_info:
                parts = line.strip().split(':')
                if len(parts) == 2:
                    key = parts[0].strip()
                    value = parts[1].strip().split()[0]  # 取数值部分（单位KB）
                    mem_stats[key] = int(value)
            
            # 计算物理内存
            total_mem_kb = mem_stats.get('MemTotal', 0)
            free_mem_kb = mem_stats.get('MemFree', 0) + mem_stats.get('Buffers', 0) + mem_stats.get('Cached', 0)
            used_mem_kb = total_mem_kb - free_mem_kb
            
            total_gb = round(total_mem_kb / (1024**2), 2)
            used_gb = round(used_mem_kb / (1024**2), 2)
            free_gb = round(free_mem_kb / (1024**2), 2)
            usage_percent = round((used_gb / total_gb) * 100, 2) if total_gb > 0 else 0.0
            
            # 计算交换分区
            swap_total_kb = mem_stats.get('SwapTotal', 0)
            swap_free_kb = mem_stats.get('SwapFree', 0)
            swap_used_kb = swap_total_kb - swap_free_kb
            
            swap_total_gb = round(swap_total_kb / (1024**2), 2)
            swap_used_gb = round(swap_used_kb / (1024**2), 2)
            swap_free_gb = round(swap_free_kb / (1024**2), 2)
            swap_usage_percent = round((swap_used_gb / swap_total_gb) * 100, 2) if swap_total_gb > 0 else 0.0
            
            memory_data = [
                ["物理内存", total_gb, used_gb, free_gb, usage_percent],
                ["交换分区", swap_total_gb, swap_used_gb, swap_free_gb, swap_usage_percent]
            ]
        
        return {"columns": ["内存类型", "总大小(GB)", "已用(GB)", "可用(GB)", "使用率(%)"], "data": memory_data}
    except Exception as e:
        ConsolePrinter.print_warning(f"获取内存使用率失败: {str(e)}")
        return {"columns": ["内存类型", "总大小(GB)", "已用(GB)", "可用(GB)", "使用率(%)"], "data": []}

# 使用系统命令获取主机CPU使用率
def get_host_cpu_usage():
    """使用系统命令获取CPU使用率"""
    try:
        cpu_data = []
        if platform.system() == "Windows":
            # Windows 系统
            # 获取CPU核心数
            cores_result = subprocess.Popen(["wmic", "cpu", "get", "NumberOfCores", "/format:value"], 
                                          stdout=subprocess.PIPE, stderr=subprocess.PIPE)
            stdout, stderr = cores_result.communicate(timeout=10)
            cores_output = stdout.decode('utf-8', errors='ignore').strip()
            cores = int(cores_output.split('=')[1]) if '=' in cores_output else 1
            
            # 获取CPU频率
            freq_result = subprocess.Popen(["wmic", "cpu", "get", "MaxClockSpeed", "/format:value"], 
                                         stdout=subprocess.PIPE, stderr=subprocess.PIPE)
            stdout, stderr = freq_result.communicate(timeout=10)
            freq_output = stdout.decode('utf-8', errors='ignore').strip()
            max_speed = int(freq_output.split('=')[1]) if '=' in freq_output else 2000
            
            # 获取CPU使用率
            cpu_percent_result = subprocess.Popen(["wmic", "cpu", "get", "LoadPercentage", "/format:value"], 
                                                stdout=subprocess.PIPE, stderr=subprocess.PIPE)
            stdout, stderr = cpu_percent_result.communicate(timeout=10)
            cpu_percent_output = stdout.decode('utf-8', errors='ignore').strip()
            cpu_percent = int(cpu_percent_output.split('=')[1]) if '=' in cpu_percent_output else 0
            
            cpu_data = [[
                cores,
                f"{max_speed} MHz",
                f"{max_speed} MHz",
                f"{cpu_percent}%"
            ]]
        else:
            # Linux/Unix 系统
            # 获取CPU核心数（逻辑核心）
            cores_result = subprocess.Popen(["nproc"], stdout=subprocess.PIPE, stderr=subprocess.PIPE)
            stdout, stderr = cores_result.communicate(timeout=10)
            cores = int(stdout.decode('utf-8').strip()) if stdout else 1
            
            # 获取CPU频率（当前频率）
            try:
                with open('/proc/cpuinfo', 'r') as f:
                    cpuinfo = f.read()
                import re
                freq_matches = re.findall(r'cpu MHz\s+:\s+(\d+\.\d+)', cpuinfo)
                current_freq = round(float(freq_matches[0]), 1) if freq_matches else 2000.0
            except:
                current_freq = 2000.0
            
            # 获取CPU最大频率
            max_freq = current_freq  # 简化处理，实际可通过lscpu获取
            try:
                lscpu_result = subprocess.Popen(["lscpu"], stdout=subprocess.PIPE, stderr=subprocess.PIPE)
                stdout, stderr = lscpu_result.communicate(timeout=10)
                lscpu_output = stdout.decode('utf-8')
                max_freq_match = re.search(r'Max MHz:\s+(\d+\.\d+)', lscpu_output)
                if max_freq_match:
                    max_freq = round(float(max_freq_match.group(1)), 1)
            except:
                pass
            
            # 获取CPU使用率（通过top命令）
            top_result = subprocess.Popen(["top", "-bn1", "-i", "-c"], stdout=subprocess.PIPE, stderr=subprocess.PIPE)
            stdout, stderr = top_result.communicate(timeout=10)
            top_output = stdout.decode('utf-8')
            cpu_percent = 0.0
            # 匹配%us（用户态使用率）
            cpu_match = re.search(r'%Cpu\(s\):\s+(\d+\.\d+)\s+us', top_output)
            if cpu_match:
                cpu_percent = round(float(cpu_match.group(1)), 1)
            
            cpu_data = [[
                cores,
                f"{current_freq} MHz",
                f"{max_freq} MHz",
                f"{cpu_percent}%"
            ]]
        
        return {"columns": ["CPU核心数", "当前频率", "最大频率", "使用率(%)"], "data": cpu_data}
    except Exception as e:
        ConsolePrinter.print_warning(f"获取CPU使用率失败: {str(e)}")
        return {"columns": ["CPU核心数", "当前频率", "最大频率", "使用率(%)"], "data": []}

# 设置中文字体 - 简化和优化版本
def set_chinese_font(paragraph, font_size=Pt(10)):
    """
    设置中文字体（优化版，避免过多操作）
    :param paragraph: 段落对象
    :param font_size: 字体大小，默认10号字
    """
    try:
        # 优化：只设置段落的第一个run
        if paragraph.runs:
            run = paragraph.runs[0]
            run.font.name = '宋体'
            run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            run.font.size = font_size
    except Exception as e:
        pass  # 静默处理字体设置错误

# 优化的表格样式设置函数 - 避免CPU占用过高
def set_table_style_fast(table):
    """快速设置表格样式，避免过多循环操作"""
    try:
        # 1. 设置表格整体样式（使用预定义样式，避免逐个单元格设置）
        table.style = 'Table Grid'
        
        # 2. 只设置表头样式（第一行）
        if len(table.rows) > 0:
            # 获取第一行的所有单元格
            header_cells = table.rows[0].cells
            for cell in header_cells:
                # 只设置对齐方式，不设置其他复杂样式
                if cell.paragraphs:
                    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    # 表头加粗
                    if cell.paragraphs[0].runs:
                        run = cell.paragraphs[0].runs[0]
                        run.font.bold = True
        
        # 3. 数据行只设置基本对齐，不设置颜色和背景
        if len(table.rows) > 1:
            for row in table.rows[1:]:
                for cell in row.cells:
                    if cell.paragraphs:
                        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    except Exception as e:
        # 静默处理，不影响报告生成
        pass

# 快速设置列宽
def set_column_widths_fast(table, default_width=Inches(1.5)):
    """快速设置表格列宽（统一宽度）"""
    try:
        # 为所有列设置统一宽度
        for col in table.columns:
            col.width = default_width
    except Exception as e:
        pass

# 创建优化版的Oracle健康检查报告
def create_oracle_health_report_fast(db_info, sql_results):
    """
    创建Oracle数据库健康检查报告（优化版，避免CPU占用过高）
    
    Args:
        db_info: 数据库连接信息
        sql_results: SQL查询结果字典
    
    Returns:
        docx.Document: 生成的Word文档对象
    """
    try:
        # 核心修复：以程序所在目录为基准创建文档
        base_path = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else os.path.dirname(os.path.abspath(__file__))
        
        # 方案1: 尝试在程序目录创建文档
        try:
            doc = docx.Document()
        except Exception as e:
            # 方案2: 使用内存方式创建文档
            try:
                from io import BytesIO
                buffer = BytesIO()
                doc = docx.Document()
                doc.save(buffer)
                buffer.seek(0)
                doc = docx.Document(buffer)
            except Exception as e2:
                raise RuntimeError("无法创建Word文档，请检查docx库安装")
        
        # 设置文档属性
        doc.core_properties.title = f"Oracle数据库健康检查报告 - {db_info.get('name', '未命名')}"
        doc.core_properties.author = "数据库管理员"
        
        # 添加标题
        title_text = "Oracle数据库健康检查报告"
        title = doc.add_heading('', 0)
        title_run = title.add_run(title_text)
        title_run.font.name = '宋体'
        title_run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        title_run.font.size = Pt(18)
        title_run.font.bold = True
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # 1. 报告基本信息
        doc.add_heading('一、报告基本信息', level=1)
        basic_info = [
            ('检查对象', db_info.get('name', '未知')),
            ('数据库地址', f"{db_info.get('ip', '未知')}:{db_info.get('port', '1521')}/{db_info.get('service_name', '未知')}"),
            ('检查时间', datetime.now().strftime('%Y-%m-%d %H:%M:%S')),
            ('连接用户', db_info.get('user', '未知')),
            ('连接模式', db_info.get('mode', 'normal').upper()),
            ('备注', '部分数据为空可能是权限不足，建议使用SYSDBA模式')
        ]
        
        # 创建基本信息表格
        basic_table = doc.add_table(rows=len(basic_info), cols=2)
        
        # 填充基本信息数据
        for i, (label, value) in enumerate(basic_info):
            if i < len(basic_table.rows):
                if len(basic_table.rows[i].cells) >= 2:
                    basic_table.rows[i].cells[0].text = str(label)
                    basic_table.rows[i].cells[1].text = str(value)
        
        # 2. 数据库概览（核心信息）
        doc.add_heading('二、数据库核心信息', level=1)
        
        # 数据库版本
        version_data = sql_results.get('version', {}).get('data', [])
        if version_data:
            doc.add_heading('数据库版本', level=2)
            for row in version_data[:1]:  # 只显示第一行
                doc.add_paragraph(str(row[0] if row else '未知'))
        
        # 数据库创建时间
        createtime_data = sql_results.get('createtime', {}).get('data', [])
        if createtime_data:
            doc.add_heading('数据库创建时间', level=2)
            for row in createtime_data[:1]:
                doc.add_paragraph(str(row[0] if row else '未知'))
        
        # 3. 表空间使用情况（只显示前20个）
        doc.add_heading('三、表空间使用情况（前20个）', level=1)
        tablespace_data = sql_results.get('db_size', {}).get('data', [])
        if tablespace_data and len(tablespace_data) > 0:
            # 只显示前20个表空间
            display_data = tablespace_data[:20]
            
            # 创建表格
            table = doc.add_table(rows=1, cols=5)
            
            # 设置表头
            headers = ['表空间名', '总大小(GB)', '已使用(GB)', '空闲(GB)', '使用率(%)']
            for i, header in enumerate(headers):
                table.cell(0, i).text = header
            
            # 填充数据
            for row_data in display_data:
                row_cells = table.add_row().cells
                for i in range(min(5, len(row_data))):
                    cell_text = str(row_data[i]) if row_data[i] is not None else ''
                    row_cells[i].text = cell_text
            
            # 应用快速样式
            set_table_style_fast(table)
        else:
            doc.add_paragraph("未获取到表空间使用数据（可能是权限不足，需DBA权限）")
        
        # 4. 主机资源使用情况（简化版）
        doc.add_heading('四、主机资源使用情况', level=1)
        
        # 磁盘使用率（只显示前10个）
        doc.add_heading('磁盘使用率（前10个分区）', level=2)
        disk_data = sql_results.get('host_disk_usage', {}).get('data', [])
        if disk_data and len(disk_data) > 0:
            display_data = disk_data[:10]
            
            table = doc.add_table(rows=1, cols=4)
            headers = ['挂载点', '总大小(GB)', '可用(GB)', '使用率(%)']
            for i, header in enumerate(headers):
                table.cell(0, i).text = header
            
            for row_data in display_data:
                if len(row_data) >= 7:
                    row_cells = table.add_row().cells
                    row_cells[0].text = str(row_data[1]) if row_data[1] else ''
                    row_cells[1].text = str(row_data[3]) if row_data[3] else ''
                    row_cells[2].text = str(row_data[5]) if row_data[5] else ''
                    row_cells[3].text = str(row_data[6]) if row_data[6] else ''
            
            set_table_style_fast(table)
        else:
            doc.add_paragraph("未获取到磁盘使用率数据")
        
        # 内存使用率
        doc.add_heading('内存使用率', level=2)
        memory_data = sql_results.get('host_memory_usage', {}).get('data', [])
        if memory_data and len(memory_data) > 0:
            table = doc.add_table(rows=1, cols=5)
            headers = ['内存类型', '总大小(GB)', '已用(GB)', '可用(GB)', '使用率(%)']
            for i, header in enumerate(headers):
                table.cell(0, i).text = header
            
            for row_data in memory_data:
                row_cells = table.add_row().cells
                for i in range(min(5, len(row_data))):
                    row_cells[i].text = str(row_data[i]) if row_data[i] is not None else ''
            
            set_table_style_fast(table)
        else:
            doc.add_paragraph("未获取到内存使用率数据")
        
        # 5. 大表TOP10
        doc.add_heading('五、大表TOP10', level=1)
        big_table_data = sql_results.get('tbtop10', {}).get('data', [])
        if big_table_data and len(big_table_data) > 0:
            table = doc.add_table(rows=1, cols=4)
            headers = ['所有者', '表名', '表空间', '大小(GB)']
            for i, header in enumerate(headers):
                table.cell(0, i).text = header
            
            for row_data in big_table_data:
                row_cells = table.add_row().cells
                for i in range(min(4, len(row_data))):
                    row_cells[i].text = str(row_data[i]) if row_data[i] is not None else ''
            
            set_table_style_fast(table)
        else:
            doc.add_paragraph("未获取到大表TOP10数据")
        
        # 6. 锁等待信息（只显示前10个）
        doc.add_heading('六、锁等待信息（前10个）', level=1)
        lock_data = sql_results.get('lock_info', {}).get('data', [])
        if lock_data and len(lock_data) > 0:
            display_data = lock_data[:10]
            
            table = doc.add_table(rows=1, cols=5)
            headers = ['用户名', '机器名', '程序', '锁类型', '等待时间']
            for i, header in enumerate(headers):
                table.cell(0, i).text = header
            
            for row_data in display_data:
                if len(row_data) >= 9:
                    row_cells = table.add_row().cells
                    # 用户名
                    row_cells[0].text = str(row_data[2]) if row_data[2] else ''
                    # 机器名
                    row_cells[1].text = str(row_data[4]) if row_data[4] else ''
                    # 程序
                    row_cells[2].text = str(row_data[5]) if row_data[5] else ''
                    # 锁类型
                    row_cells[3].text = str(row_data[7]) if row_data[7] else ''
                    # 等待时间
                    row_cells[4].text = str(row_data[8]) if row_data[8] else ''
            
            set_table_style_fast(table)
        else:
            doc.add_paragraph("当前数据库无锁等待情况")
        
        # 7. 健康状态汇总
        doc.add_heading('七、健康状态汇总', level=1)
        
        # 分析巡检结果
        stats = analyze_inspection_results(sql_results)
        
        summary_info = [
            ('整体健康状态', stats['health_status']),
            ('告警总数', f"{stats['alarm_count']}（严重：{stats['critical_alarm']}）"),
            ('表空间状态', f"共{stats['tablespace_count']}个，紧急扩容：{stats['urgent_expansion']}个，需关注：{stats['need_attention']}个"),
            ('数据库内存使用率', f"{stats['memory_usage_rate']}%"),
            ('数据库CPU使用率', f"{stats['cpu_usage_rate']}%"),
            ('主机内存使用率', f"{stats['host_memory_usage']}%"),
            ('主机CPU使用率', f"{stats['host_cpu_usage']}%"),
            ('磁盘最大使用率', f"{stats['disk_usage_rate']}%"),
            ('状态描述', stats['health_desc'])
        ]
        
        for label, value in summary_info:
            p = doc.add_paragraph()
            p.add_run(f"{label}: ").bold = True
            p.add_run(str(value))
        
        # 添加页脚
        try:
            section = doc.sections[0]
            footer = section.footer
            footer_para = footer.add_paragraph()
            footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            footer_run = footer_para.add_run(f"生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
            footer_run.font.size = Pt(9)
        except Exception as e:
            pass
        
        return doc
    except Exception as e:
        logger.error(f"创建Word报告失败: {str(e)}")
        ConsolePrinter.print_error(f"创建报告文档失败: {str(e)}")
        raise

# 保存文档到文件
def save_document_to_file(doc, output_path):
    """
    将文档保存到文件
    
    Args:
        doc: docx.Document对象
        output_path: 输出文件路径
    
    Returns:
        bool: 保存成功返回True，失败返回False
    """
    try:
        # 确保输出目录存在
        output_dir = os.path.dirname(output_path)
        if not os.path.exists(output_dir):
            os.makedirs(output_dir, exist_ok=True)
        
        doc.save(output_path)
        return True
    except Exception as e:
        logger.error(f"保存文档失败: {str(e)} | 路径: {output_path}")
        ConsolePrinter.print_error(f"保存文档失败: {str(e)}")
        return False

# 生成Excel导入模板
def generate_excel_template():
    """生成Excel导入模板文件"""
    if not HAS_EXCEL:
        ConsolePrinter.print_error("❌ 未安装openpyxl，无法生成Excel模板")
        return None
    
    try:
        # 创建工作簿
        wb = Workbook()
        ws = wb.active
        ws.title = "数据库连接信息"
        
        # 设置表头
        headers = ['数据库名称', 'IP地址', '端口', '服务名', '用户名', '密码', '连接模式']
        for col, header in enumerate(headers, 1):
            ws.cell(row=1, column=col, value=header)
        
        # 添加示例数据
        example_data = [
            ['生产数据库1', '192.168.1.100', '1521', 'orcl', 'system', 'your_password', 'sysdba'],
            ['测试数据库1', '192.168.1.101', '1521', 'orcl', 'system', 'your_password', 'normal'],
            ['开发数据库1', '192.168.1.102', '1521', 'orcl', 'system', 'your_password', 'sysdba']
        ]
        
        for row_idx, row_data in enumerate(example_data, 2):
            for col_idx, value in enumerate(row_data, 1):
                ws.cell(row=row_idx, column=col_idx, value=value)
        
        # 设置样式
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="2E5A62", end_color="2E5A62", fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # 自动调整列宽
        for column in ws.columns:
            max_length = 0
            column_letter = get_column_letter(column[0].column)
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = (max_length + 2) * 1.2
            ws.column_dimensions[column_letter].width = adjusted_width
        
        # 生成输出路径
        base_path = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else os.path.dirname(os.path.abspath(__file__))
        template_dir = os.path.join(base_path, 'templates')
        if not os.path.exists(template_dir):
            os.makedirs(template_dir, exist_ok=True)
        
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        template_path = os.path.join(template_dir, f"Oracle数据库批量导入模板_{timestamp}.xlsx")
        
        # 保存模板文件
        wb.save(template_path)
        ConsolePrinter.print_success(f"✅ Excel导入模板生成成功: {template_path}")
        
        # 添加说明
        print("\n📋 Excel模板使用说明:")
        print("1. 第一行为表头，请勿修改")
        print("2. 从第二行开始填写数据库连接信息")
        print("3. 连接模式支持: normal, sysdba, sysoper")
        print("4. 使用批量模式时可通过 -I 参数指定此文件")
        print("5. 密码列在导入后会被安全处理")
        
        return template_path
        
    except Exception as e:
        ConsolePrinter.print_error(f"❌ 生成Excel模板失败: {str(e)}")
        return None

# 从Excel导入数据库连接信息
def import_db_info_from_excel(excel_file):
    """从Excel文件导入数据库连接信息"""
    if not HAS_EXCEL:
        ConsolePrinter.print_error("❌ 未安装openpyxl，无法导入Excel文件")
        return []
    
    try:
        if not os.path.exists(excel_file):
            ConsolePrinter.print_error(f"❌ Excel文件不存在: {excel_file}")
            return []
        
        wb = openpyxl.load_workbook(excel_file)
        ws = wb.active
        
        db_list = []
        headers = []
        
        # 读取表头
        for cell in ws[1]:
            headers.append(cell.value)
        
        # 验证表头
        expected_headers = ['数据库名称', 'IP地址', '端口', '服务名', '用户名', '密码', '连接模式']
        if headers != expected_headers:
            ConsolePrinter.print_error("❌ Excel文件格式不正确，请使用生成的模板文件")
            return []
        
        # 读取数据行
        for row in ws.iter_rows(min_row=2, values_only=True):
            # 跳过空行
            if not row[0] or not row[1]:
                continue
                
            db_info = {
                'name': str(row[0]).strip(),
                'ip': str(row[1]).strip(),
                'port': int(row[2]) if row[2] else 1521,
                'service_name': str(row[3]).strip() if row[3] else 'orcl',
                'user': str(row[4]).strip() if row[4] else 'system',
                'password': str(row[5]).strip() if row[5] else '',
                'mode': str(row[6]).strip().lower() if row[6] else 'sysdba'
            }
            
            db_list.append(db_info)
        
        ConsolePrinter.print_success(f"✅ 从Excel文件导入 {len(db_list)} 个数据库配置")
        return db_list
        
    except Exception as e:
        ConsolePrinter.print_error(f"❌ 导入Excel文件失败: {str(e)}")
        return []

# 新增：Excel报告生成功能
def generate_excel_report(db_results_list, output_path=None):
    """
    生成Excel批量巡检报告
    
    Args:
        db_results_list: 数据库结果列表，每个元素为(db_info, sql_results, stats)
        output_path: 输出Excel文件路径
    
    Returns:
        str: 成功返回报告路径，失败返回None
    """
    if not HAS_EXCEL:
        ConsolePrinter.print_error("❌ 未安装openpyxl，无法生成Excel报告")
        return None
    
    try:
        # 创建工作簿
        wb = Workbook()
        
        # 删除默认的工作表
        wb.remove(wb.active)
        
        # 1. 创建概览工作表
        overview_ws = wb.create_sheet("数据库概览", 0)
        
        # 设置概览表头
        overview_headers = [
            '数据库名称', 'IP地址', '端口', '服务名', '健康状态', 
            '总告警数', '严重告警', '表空间数', '紧急扩容', '需关注',
            '数据库内存使用率%', '数据库CPU使用率%', '主机内存使用率%', '主机CPU使用率%', '磁盘最大使用率%',
            '检查时间'
        ]
        
        for col, header in enumerate(overview_headers, 1):
            overview_ws.cell(row=1, column=col, value=header)
        
        # 填充概览数据
        for row_idx, (db_info, sql_results, stats) in enumerate(db_results_list, 2):
            overview_ws.cell(row=row_idx, column=1, value=db_info.get('name', '未知'))
            overview_ws.cell(row=row_idx, column=2, value=db_info.get('ip', '未知'))
            overview_ws.cell(row=row_idx, column=3, value=db_info.get('port', '未知'))
            overview_ws.cell(row=row_idx, column=4, value=db_info.get('service_name', '未知'))
            overview_ws.cell(row=row_idx, column=5, value=stats.get('health_status', '未知'))
            overview_ws.cell(row=row_idx, column=6, value=stats.get('alarm_count', 0))
            overview_ws.cell(row=row_idx, column=7, value=stats.get('critical_alarm', 0))
            overview_ws.cell(row=row_idx, column=8, value=stats.get('tablespace_count', 0))
            overview_ws.cell(row=row_idx, column=9, value=stats.get('urgent_expansion', 0))
            overview_ws.cell(row=row_idx, column=10, value=stats.get('need_attention', 0))
            overview_ws.cell(row=row_idx, column=11, value=stats.get('memory_usage_rate', 0))
            overview_ws.cell(row=row_idx, column=12, value=stats.get('cpu_usage_rate', 0))
            overview_ws.cell(row=row_idx, column=13, value=stats.get('host_memory_usage', 0))
            overview_ws.cell(row=row_idx, column=14, value=stats.get('host_cpu_usage', 0))
            overview_ws.cell(row=row_idx, column=15, value=stats.get('disk_usage_rate', 0))
            overview_ws.cell(row=row_idx, column=16, value=datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
        
        # 2. 创建表空间详情工作表
        tablespace_ws = wb.create_sheet("表空间详情", 1)
        tablespace_headers = ['数据库名称', '表空间名', '总大小(GB)', '已使用(GB)', '空闲(GB)', '使用率(%)', '状态']
        for col, header in enumerate(tablespace_headers, 1):
            tablespace_ws.cell(row=1, column=col, value=header)
        
        row_idx = 2
        for db_info, sql_results, stats in db_results_list:
            tablespace_data = sql_results.get('db_size', {}).get('data', [])
            # 限制表空间数据为前100条
            for ts_data in tablespace_data[:100]:
                if len(ts_data) >= 5:
                    usage_pct = float(str(ts_data[4]).replace('%', '')) if ts_data[4] else 0
                    status = "正常"
                    if usage_pct >= 95:
                        status = "紧急"
                    elif usage_pct >= 85:
                        status = "警告"
                    
                    tablespace_ws.cell(row=row_idx, column=1, value=db_info.get('name', '未知'))
                    tablespace_ws.cell(row=row_idx, column=2, value=ts_data[0] if ts_data[0] else '')
                    tablespace_ws.cell(row=row_idx, column=3, value=ts_data[1] if ts_data[1] else 0)
                    tablespace_ws.cell(row=row_idx, column=4, value=ts_data[2] if ts_data[2] else 0)
                    tablespace_ws.cell(row=row_idx, column=5, value=ts_data[3] if ts_data[3] else 0)
                    tablespace_ws.cell(row=row_idx, column=6, value=usage_pct)
                    tablespace_ws.cell(row=row_idx, column=7, value=status)
                    row_idx += 1
        
        # 3. 创建主机资源工作表
        host_resource_ws = wb.create_sheet("主机资源", 2)
        host_headers = ['数据库名称', '资源类型', '总大小(GB)', '已用(GB)', '可用(GB)', '使用率(%)']
        for col, header in enumerate(host_headers, 1):
            host_resource_ws.cell(row=1, column=col, value=header)
        
        row_idx = 2
        for db_info, sql_results, stats in db_results_list:
            # 磁盘信息 - 限制为前50条
            disk_data = sql_results.get('host_disk_usage', {}).get('data', [])
            for disk in disk_data[:50]:
                if len(disk) >= 7:
                    host_resource_ws.cell(row=row_idx, column=1, value=db_info.get('name', '未知'))
                    host_resource_ws.cell(row=row_idx, column=2, value=f"磁盘-{disk[0]}")
                    host_resource_ws.cell(row=row_idx, column=3, value=disk[3] if disk[3] else 0)
                    host_resource_ws.cell(row=row_idx, column=4, value=disk[4] if disk[4] else 0)
                    host_resource_ws.cell(row=row_idx, column=5, value=disk[5] if disk[5] else 0)
                    host_resource_ws.cell(row=row_idx, column=6, value=disk[6] if disk[6] else 0)
                    row_idx += 1
            
            # 内存信息
            memory_data = sql_results.get('host_memory_usage', {}).get('data', [])
            for mem in memory_data:
                if len(mem) >= 5:
                    host_resource_ws.cell(row=row_idx, column=1, value=db_info.get('name', '未知'))
                    host_resource_ws.cell(row=row_idx, column=2, value=mem[0])
                    host_resource_ws.cell(row=row_idx, column=3, value=mem[1] if mem[1] else 0)
                    host_resource_ws.cell(row=row_idx, column=4, value=mem[2] if mem[2] else 0)
                    host_resource_ws.cell(row=row_idx, column=5, value=mem[3] if mem[3] else 0)
                    host_resource_ws.cell(row=row_idx, column=6, value=mem[4] if mem[4] else 0)
                    row_idx += 1
        
        # 设置样式
        for ws in wb.worksheets:
            # 设置表头样式
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(start_color="2E5A62", end_color="2E5A62", fill_type="solid")
                cell.alignment = Alignment(horizontal="center", vertical="center")
            
            # 自动调整列宽
            for column in ws.columns:
                max_length = 0
                column_letter = get_column_letter(column[0].column)
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = (max_length + 2) * 1.2
                ws.column_dimensions[column_letter].width = adjusted_width
        
        # 生成输出路径
        if not output_path:
            base_path = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else os.path.dirname(os.path.abspath(__file__))
            reports_dir = os.path.join(base_path, 'reports')
            if not os.path.exists(reports_dir):
                os.makedirs(reports_dir, exist_ok=True)
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            output_path = os.path.join(reports_dir, f"Oracle_批量巡检报告_{timestamp}.xlsx")
        
        # 保存Excel文件
        wb.save(output_path)
        ConsolePrinter.print_success(f"✅ Excel报告生成成功: {output_path}")
        return output_path
        
    except Exception as e:
        ConsolePrinter.print_error(f"❌ 生成Excel报告失败: {str(e)}")
        return None

# 生成报告（增强版，避免临时目录问题）
def generate_report(db_info, sql_results, template_path=None, output_path=None, report_type="word"):
    """
    生成Oracle检查报告（增加错误处理）
    
    Args:
        db_info: 数据库连接信息
        sql_results: SQL查询结果字典
        template_path: 报告模板路径（可选）
        output_path: 输出路径（可选）
        report_type: 报告类型，word或excel
    
    Returns:
        str: 成功返回报告路径，失败返回None
    """
    try:
        # 核心修复：报告目录改为程序所在目录下的reports
        if getattr(sys, 'frozen', False):
            base_path = os.path.dirname(sys.executable)
        else:
            base_path = os.path.dirname(os.path.abspath(__file__))
        
        reports_dir = os.path.join(base_path, 'reports')
        if not os.path.exists(reports_dir):
            os.makedirs(reports_dir, exist_ok=True)
        
        # 生成唯一文件名（避免覆盖）
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        db_name = db_info.get('name', 'UnknownDB').replace(' ', '_').replace('/', '_').replace('\\', '_')
        
        if report_type.lower() == "excel":
            default_filename = f"Oracle_健康检查报告_{db_name}_{timestamp}.xlsx"
        else:
            default_filename = f"Oracle_健康检查报告_{db_name}_{timestamp}.docx"
        
        # 处理输出路径
        if not output_path:
            output_path = os.path.join(reports_dir, default_filename)
        else:
            # 如果指定了输出路径，添加时间戳避免覆盖
            output_dir = os.path.dirname(output_path)
            if output_dir and not os.path.exists(output_dir):
                os.makedirs(output_dir, exist_ok=True)
            
            output_filename = os.path.basename(output_path)
            filename_without_ext, ext = os.path.splitext(output_filename)
            output_filename = f"{filename_without_ext}_{timestamp}{ext}"
            output_path = os.path.join(output_dir if output_dir else reports_dir, output_filename)
        
        ConsolePrinter.print_info(f"正在生成{report_type.upper()}报告: {os.path.basename(output_path)}")
        
        # Excel报告生成
        if report_type.lower() == "excel":
            if not HAS_EXCEL:
                ConsolePrinter.print_error("❌ 未安装openpyxl，无法生成Excel报告")
                return None
            
            # 分析巡检结果
            stats = analyze_inspection_results(sql_results)
            
            # 单个数据库的Excel报告
            db_results_list = [(db_info, sql_results, stats)]
            excel_path = generate_excel_report(db_results_list, output_path)
            return excel_path
        
        # Word报告生成
        else:
            try:
                # 使用优化版的快速报告生成函数
                doc = create_oracle_health_report_fast(db_info, sql_results)
                if save_document_to_file(doc, output_path):
                    ConsolePrinter.print_success(f"✅ Word报告生成成功: {output_path}")
                    return output_path
                else:
                    ConsolePrinter.print_error("❌ Word报告保存失败")
                    return None
                    
            except Exception as e:
                logger.error(f"生成报告失败: {str(e)}")
                ConsolePrinter.print_error(f"❌ 生成报告失败: {str(e)}")
                
                # 生成一个简单的错误报告
                try:
                    error_doc = docx.Document()
                    error_doc.add_heading('Oracle数据库健康检查报告生成失败', 0)
                    error_doc.add_paragraph(f"数据库: {db_info.get('name', '未知')}")
                    error_doc.add_paragraph(f"错误时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
                    error_doc.add_paragraph(f"错误信息: {str(e)}")
                    error_doc.add_paragraph("建议: 请检查数据库连接权限和SQL查询结果")
                    
                    error_output = output_path.replace('.docx', '_ERROR.docx')
                    if save_document_to_file(error_doc, error_output):
                        ConsolePrinter.print_success(f"✅ 已生成错误报告: {error_output}")
                    
                except Exception as e2:
                    pass
                
                return None
                
    except Exception as e:
        logger.error(f"生成报告主流程失败: {str(e)}")
        ConsolePrinter.print_error(f"❌ 生成报告失败: {str(e)}")
        return None

# 分析巡检结果，提取统计信息和告警
def analyze_inspection_results(sql_results):
    """
    分析巡检结果，提取统计信息和告警
    
    Returns:
        dict: 统计信息字典
    """
    stats = {
        'tablespace_count': 0,
        'urgent_expansion': 0,  # 使用率≥95%
        'need_attention': 0,    # 使用率85%-94%
        'alarm_count': 0,       # 总告警数
        'critical_alarm': 0,    # 严重告警（锁等待+紧急扩容）
        'memory_usage_rate': 0.0,
        'cpu_usage_rate': 0.0,
        'disk_usage_rate': 0.0,
        'host_memory_usage': 0.0,
        'host_cpu_usage': 0.0,
        'health_status': "正常",
        'health_desc': "数据库运行状态良好，无明显异常"
    }
    
    # 1. 分析表空间统计
    tablespace_data = sql_results.get('db_size', {}).get('data', [])
    stats['tablespace_count'] = len(tablespace_data)
    for ts in tablespace_data:
        if len(ts) >= 5 and ts[4] and str(ts[4]).replace('%', '').replace('.', '').isdigit():
            usage_pct = float(str(ts[4]).replace('%', ''))
            if usage_pct >= 95:
                stats['urgent_expansion'] += 1
                stats['critical_alarm'] += 1
                stats['alarm_count'] += 1
            elif usage_pct >= 85:
                stats['need_attention'] += 1
                stats['alarm_count'] += 1
    
    # 2. 分析数据库内存使用率（取SGA使用率）
    memory_data = sql_results.get('memory_usage', {}).get('data', [])
    for mem in memory_data:
        if len(mem) >= 4 and mem[0] == 'SGA' and str(mem[3]).replace('%', '').replace('.', '').isdigit():
            stats['memory_usage_rate'] = float(str(mem[3]).replace('%', ''))
            break
    
    # 3. 分析数据库CPU使用率
    cpu_data = sql_results.get('cpu_usage', {}).get('data', [])
    if cpu_data and len(cpu_data[0]) >= 2 and str(cpu_data[0][1]).replace('%', '').replace('.', '').isdigit():
        stats['cpu_usage_rate'] = float(str(cpu_data[0][1]).replace('%', ''))
    
    # 4. 分析磁盘最大使用率（取所有磁盘的最高使用率）
    disk_data = sql_results.get('host_disk_usage', {}).get('data', [])
    max_disk_usage = 0.0
    for disk in disk_data:
        if len(disk) >= 7 and str(disk[6]).replace('%', '').replace('.', '').isdigit():
            disk_usage = float(str(disk[6]).replace('%', ''))
            if disk_usage > max_disk_usage:
                max_disk_usage = disk_usage
    stats['disk_usage_rate'] = max_disk_usage
    
    # 5. 分析主机内存使用率（取物理内存使用率）
    host_memory_data = sql_results.get('host_memory_usage', {}).get('data', [])
    for mem in host_memory_data:
        if len(mem) >= 5 and mem[0] == '物理内存' and str(mem[4]).replace('%', '').replace('.', '').isdigit():
            stats['host_memory_usage'] = float(str(mem[4]).replace('%', ''))
            break
    
    # 6. 分析主机CPU使用率
    host_cpu_data = sql_results.get('host_cpu_usage', {}).get('data', [])
    if host_cpu_data and len(host_cpu_data[0]) >= 4 and str(host_cpu_data[0][3]).replace('%', '').replace('.', '').isdigit():
        stats['host_cpu_usage'] = float(str(host_cpu_data[0][3]).replace('%', ''))
    
    # 7. 分析锁等待告警（锁等待属于严重告警）
    lock_data = sql_results.get('lock_info', {}).get('data', [])
    if len(lock_data) > 0:
        stats['critical_alarm'] += min(len(lock_data), 5)  # 最多统计5个锁等待
        stats['alarm_count'] += min(len(lock_data), 5)
    
    # 8. 判断整体健康状态
    if stats['critical_alarm'] > 0:
        stats['health_status'] = "严重"
        stats['health_desc'] = f"发现{stats['critical_alarm']}个严重告警（表空间紧急扩容/锁等待），请立即处理"
    elif stats['alarm_count'] > 0:
        stats['health_status'] = "警告"
        stats['health_desc'] = f"发现{stats['alarm_count']}个告警（紧急扩容：{stats['urgent_expansion']}个，需关注：{stats['need_attention']}个），建议及时排查"
    elif stats['memory_usage_rate'] > 90 or stats['cpu_usage_rate'] > 90 or stats['disk_usage_rate'] > 90:
        stats['health_status'] = "警告"
        stats['health_desc'] = "资源使用率过高（内存/CPU/磁盘≥90%），建议监控资源变化"
    elif stats['host_memory_usage'] > 90 or stats['host_cpu_usage'] > 90:
        stats['health_status'] = "警告"
        stats['health_desc'] = "主机资源使用率过高（物理内存/CPU≥90%），可能影响数据库性能"
    else:
        stats['health_status'] = "正常"
        stats['health_desc'] = "数据库运行状态良好，表空间、资源使用率均在合理范围，无锁等待"
    
    return stats

# 批量处理多数据库（增强交互体验）
def batch_process_interactive(sql_template_path):
    """批量处理多个数据库检查（交互式）"""
    ConsolePrinter.print_title("📊 Oracle数据库批量健康检查")
    print("说明：支持一次性检查多个Oracle数据库，将依次生成独立报告")
    print("=" * 60)
    
    db_list = []
    
    # 询问是否从Excel导入
    use_excel = input("是否从Excel文件导入数据库配置？(y/n) [n]: ").strip().lower()
    if use_excel == 'y':
        excel_file = input("请输入Excel文件路径: ").strip()
        if excel_file and os.path.exists(excel_file):
            db_list = import_db_info_from_excel(excel_file)
        else:
            ConsolePrinter.print_error("❌ Excel文件不存在，将使用交互式输入")
    
    # 如果没有从Excel导入或导入失败，使用交互式输入
    if not db_list:
        while True:
            ConsolePrinter.print_separator()
            print(f"\n当前已添加 {len(db_list)} 个数据库，继续添加...")
            
            db_info = input_db_info()
            if db_info:
                db_list.append(db_info)
                ConsolePrinter.print_success(f"✅ 已添加数据库：{db_info['name']} ({db_info['ip']}:{db_info['port']})")
            else:
                ConsolePrinter.print_warning("⚠️  数据库信息输入失败，跳过该数据库")
            
            # 询问是否继续添加
            continue_add = input("\n是否继续添加其他数据库？(y/n) [n]: ").strip().lower()
            if continue_add != 'y':
                break
    
    if not db_list:
        ConsolePrinter.print_error("❌ 未添加任何数据库，批量处理终止")
        return
    
    ConsolePrinter.print_title(f"开始批量检查（共 {len(db_list)} 个数据库）")
    
    config = configparser.ConfigParser()
    try:
        config.read(sql_template_path, encoding='utf-8')
    except Exception as e:
        ConsolePrinter.print_error(f"❌ 读取SQL模板失败: {str(e)}")
        return
    
    # 询问报告类型
    report_type = input("生成报告类型 (1=Word详细报告, 2=Excel汇总报告, 3=两者都生成) [1]: ").strip()
    if report_type == "2":
        generate_word = False
        generate_excel = True
    elif report_type == "3":
        generate_word = True
        generate_excel = True
    else:
        generate_word = True
        generate_excel = False
    
    # 遍历每个数据库执行检查
    db_results_list = []  # 存储所有数据库的结果
    report_paths = []
    for idx, db_info in enumerate(db_list, start=1):
        ConsolePrinter.print_title(f"正在处理第 {idx}/{len(db_list)} 个数据库：{db_info['name']}")
        
        # 执行所有SQL查询
        sql_results = {}
        sql_sections = ['version', 'createtime', 'database_overview', 'instance_info', 
                       'memory_usage', 'cpu_usage', 'db_size', 'lock_info', 'tbtop10']
        
        ConsolePrinter.print_info("开始执行SQL查询...")
        for i, section in enumerate(sql_sections):
            ConsolePrinter.print_progress(i + 1, len(sql_sections), prefix="查询进度", suffix=section)
            if section in config.sections():
                sql = get_sql_from_config(config, section)
                if sql:
                    result = execute_query(db_info, sql)
                    sql_results[section] = result if result else {"columns": [], "data": []}
                else:
                    sql_results[section] = {"columns": [], "data": []}
            else:
                sql_results[section] = {"columns": [], "data": []}
        
        # 获取主机资源信息
        ConsolePrinter.print_info("开始获取主机资源信息...")
        sql_results['host_disk_usage'] = get_host_disk_usage()
        sql_results['host_memory_usage'] = get_host_memory_usage()
        sql_results['host_cpu_usage'] = get_host_cpu_usage()
        
        # 分析巡检结果
        ConsolePrinter.print_info("分析巡检结果...")
        stats = analyze_inspection_results(sql_results)
        print(f"\n📋 健康状态汇总：")
        print(f"   健康状态：{stats['health_status']}")
        print(f"   告警总数：{stats['alarm_count']}（严重：{stats['critical_alarm']}）")
        print(f"   表空间数：{stats['tablespace_count']}（紧急扩容：{stats['urgent_expansion']}，需关注：{stats['need_attention']}）")
        
        # 存储结果
        db_results_list.append((db_info, sql_results, stats))
        
        # 生成Word报告
        if generate_word:
            ConsolePrinter.print_info("生成Word健康检查报告...")
            report_path = generate_report(db_info, sql_results, sql_template_path, report_type="word")
            if report_path:
                report_paths.append(report_path)
                ConsolePrinter.print_success(f"✅ 第 {idx} 个数据库Word报告生成完成")
            else:
                ConsolePrinter.print_error(f"❌ 第 {idx} 个数据库Word报告生成失败")
        
        ConsolePrinter.print_separator()
    
    # 生成Excel汇总报告
    if generate_excel and HAS_EXCEL:
        ConsolePrinter.print_info("生成Excel批量巡检报告...")
        excel_report_path = generate_excel_report(db_results_list)
        if excel_report_path:
            ConsolePrinter.print_success(f"✅ Excel批量巡检报告生成完成: {excel_report_path}")
            report_paths.append(excel_report_path)
        else:
            ConsolePrinter.print_error("❌ Excel批量巡检报告生成失败")
    elif generate_excel and not HAS_EXCEL:
        ConsolePrinter.print_warning("⚠️  未安装openpyxl，跳过Excel报告生成")
    
    # 批量处理完成汇总
    ConsolePrinter.print_title("📊 批量检查完成")
    print(f"总处理数据库数：{len(db_list)}")
    print(f"成功生成报告数：{len(report_paths)}")
    if report_paths:
        print("\n生成的报告路径：")
        for path in report_paths:
            print(f"  - {path}")
    else:
        print("\n❌ 未生成任何报告，请检查数据库连接和权限配置")

# 单个数据库处理流程
def single_db_process_interactive(sql_template_path):
    """单个数据库检查流程（交互式）"""
    ConsolePrinter.print_title("📊 Oracle数据库单点健康检查")
    
    # 输入数据库信息
    db_info = input_db_info()
    if not db_info:
        ConsolePrinter.print_error("❌ 数据库连接信息获取失败，程序终止")
        return
    
    config = configparser.ConfigParser()
    try:
        config.read(sql_template_path, encoding='utf-8')
        ConsolePrinter.print_success(f"✅ 成功加载SQL模板")
    except Exception as e:
        ConsolePrinter.print_error(f"❌ 读取SQL模板失败: {str(e)}")
        return
    
    # 执行SQL查询
    ConsolePrinter.print_title("🔍 开始执行SQL查询")
    sql_results = {}
    sql_sections = ['version', 'createtime', 'database_overview', 'instance_info', 
                   'memory_usage', 'cpu_usage', 'db_size', 'lock_info', 'tbtop10']
    
    for i, section in enumerate(sql_sections):
        ConsolePrinter.print_progress(i + 1, len(sql_sections), prefix="查询进度", suffix=section)
        if section in config.sections():
            sql = get_sql_from_config(config, section)
            if sql:
                result = execute_query(db_info, sql)
                sql_results[section] = result if result else {"columns": [], "data": []}
            else:
                sql_results[section] = {"columns": [], "data": []}
        else:
            sql_results[section] = {"columns": [], "data": []}
    
    # 获取主机资源信息
    ConsolePrinter.print_title("💻 开始获取主机资源信息")
    sql_results['host_disk_usage'] = get_host_disk_usage()
    sql_results['host_memory_usage'] = get_host_memory_usage()
    sql_results['host_cpu_usage'] = get_host_cpu_usage()
    
    # 分析巡检结果
    ConsolePrinter.print_title("📈 巡检结果分析")
    stats = analyze_inspection_results(sql_results)
    print(f"健康状态：{stats['health_status']}")
    print(f"告警总数：{stats['alarm_count']}（严重：{stats['critical_alarm']}）")
    print(f"表空间状态：共{stats['tablespace_count']}个 | 紧急扩容：{stats['urgent_expansion']}个 | 需关注：{stats['need_attention']}个")
    print(f"资源使用率：")
    print(f"  - 数据库内存：{stats['memory_usage_rate']}%")
    print(f"  - 数据库CPU：{stats['cpu_usage_rate']}%")
    print(f"  - 主机物理内存：{stats['host_memory_usage']}%")
    print(f"  - 主机CPU：{stats['host_cpu_usage']}%")
    print(f"  - 磁盘最大使用率：{stats['disk_usage_rate']}%")
    print(f"状态描述：{stats['health_desc']}")
    
    # 询问报告类型
    report_type = input("\n生成报告类型 (1=Word报告, 2=Excel报告) [1]: ").strip()
    if report_type == "2":
        report_type_str = "excel"
    else:
        report_type_str = "word"
    
    # 生成报告
    ConsolePrinter.print_title("📄 生成健康检查报告")
    report_path = generate_report(db_info, sql_results, sql_template_path, report_type=report_type_str)
    
    if report_path:
        ConsolePrinter.print_success(f"✅ {report_type_str.upper()}报告生成成功！")
        ConsolePrinter.print_success(f"📁 报告路径：{report_path}")
        
        # 询问是否打开报告
        open_report = input("\n是否立即打开报告？(y/n) [n]: ").strip().lower()
        if open_report == 'y':
            try:
                if platform.system() == 'Windows':
                    os.startfile(report_path)
                elif platform.system() == 'Darwin':
                    subprocess.run(['open', report_path])
                else:
                    subprocess.run(['xdg-open', report_path])
                ConsolePrinter.print_success("正在打开报告文件...")
            except Exception as e:
                ConsolePrinter.print_warning(f"⚠️  打开报告失败，请手动访问路径：{report_path}")
    else:
        ConsolePrinter.print_error("❌ 报告生成失败，请检查日志信息")

# 显示主菜单
def show_main_menu():
    """显示主菜单"""
    ConsolePrinter.print_title("🎉 Oracle数据库健康检查工具 v2.7")
    print("功能说明：自动检查Oracle数据库状态、资源使用率、表空间、大表等信息")
    print("报告格式：支持Word详细报告和Excel批量巡检报告")
    print("适配环境：Python 3.6+ | Oracle 11g/12c/19c | Windows/Linux/macOS")
    print("权限要求：推荐SYSDBA权限（普通用户可能部分数据无法获取）")
    print("优化特性：大幅优化了报告生成性能，避免CPU占用过高")
    print("=" * 60)
    
    while True:
        print("\n请选择巡检模式:")
        print("1、单机巡检")
        print("2、批量巡检(从Excel导入)")
        print("3、创建Excel配置模板")
        print("4、退出")
        
        choice = input("\n请输入选择 (1-4): ").strip()
        
        if choice == "1":
            return "single"
        elif choice == "2":
            return "batch"
        elif choice == "3":
            return "template"
        elif choice == "4":
            return "exit"
        else:
            ConsolePrinter.print_error("❌ 无效选择，请重新输入")

# 程序主入口
def main():
    """程序主入口"""
    try:
        # 许可证验证
        ConsolePrinter.print_info("正在验证许可证...")
        license_validator = LicenseValidator()
        is_valid, license_msg, remaining_days = license_validator.validate_license()
        print(f"📜 许可证状态：{license_msg}")
        if not is_valid:
            ConsolePrinter.print_error("❌ 许可证无效，程序无法继续运行")
            return
        
        # 解析命令行参数（仅用于SQL模板路径）
        args = passArgu().get_argus()
        
        # 加载SQL模板
        sql_template_path = fix_sql_template_path(args.sqltemplates)
        if not sql_template_path:
            ConsolePrinter.print_error("❌ SQL模板加载失败，程序终止")
            return
        
        # 主菜单循环
        while True:
            choice = show_main_menu()
            
            if choice == "single":
                # 单机巡检
                single_db_process_interactive(sql_template_path)
                
            elif choice == "batch":
                # 批量巡检
                batch_process_interactive(sql_template_path)
                
            elif choice == "template":
                # 创建Excel模板
                generate_excel_template()
                
            elif choice == "exit":
                # 退出程序
                ConsolePrinter.print_title("🎊 程序执行完成！")
                print("感谢使用Oracle数据库健康检查工具")
                print("如有问题，请检查：1.数据库连接 2.用户权限 3.网络连通性 4.依赖库安装")
                break
            
            # 询问是否继续
            if choice != "exit":
                continue_choice = input("\n是否返回主菜单？(y/n) [y]: ").strip().lower()
                if continue_choice == 'n':
                    ConsolePrinter.print_title("🎊 程序执行完成！")
                    print("感谢使用Oracle数据库健康检查工具")
                    break
        
    except KeyboardInterrupt:
        ConsolePrinter.print_error("\n❌ 程序被用户中断")
    except Exception as e:
        ConsolePrinter.print_error(f"\n❌ 程序运行异常：{str(e)}")
        logger.error(f"程序主流程异常: {str(e)}", exc_info=True)
    finally:
        input("\n按回车键退出...")

# 程序启动入口
if __name__ == "__main__":
    # 修复Python 3.6+ 兼容性问题
    if sys.version_info < (3, 6):
        print("❌ 本程序需要Python 3.6及以上版本，请升级Python后再试")
        sys.exit(1)
    
    # 启动主程序
    main()
