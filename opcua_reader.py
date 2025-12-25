import pandas as pd
from opcua import Client, ua
from flask import Flask, render_template, jsonify, request
import logging
from datetime import datetime, timezone
import os
import atexit
import signal
import sys
import webbrowser
import time
import ctypes
from ctypes import wintypes
import threading
from concurrent.futures import ThreadPoolExecutor
import queue

app = Flask(__name__)

# OPC UA服务器地址
server_url = "opc.tcp://192.168.2.10:4840"

# 配置日志记录
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# 创建线程池用于处理OPC UA写入操作
thread_pool = ThreadPoolExecutor(max_workers=5)

# 用于存储最新的开关请求
switch_request_queue = queue.Queue()

# 用于去重的字典，只保留每个开关的最新请求
latest_switch_requests = {}

# 用于保护latest_switch_requests的锁
request_lock = threading.Lock()

# 从文本文件读取产品规格
def load_product_specs(file_path):
    product_specs = {}
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            for line in f:
                line = line.strip()
                if line:  # 跳过空行
                    key, value = line.split(',')
                    product_specs[int(key)] = value
    except FileNotFoundError:
        logger.error(f"Product specs file not found: {file_path}")
    except Exception as e:
        logger.error(f"Error reading product specs file: {e}")
    return product_specs

# 加载产品规格
product_specs_file = 'product_specs.txt'
product_specs = load_product_specs(product_specs_file)

# 从文本文件读取排废名称字典
def load_reject_names(file_path):
    reject_names = {}
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            for line in f:
                line = line.strip()
                if line:  # 跳过空行
                    key, value = line.split(',')
                    reject_names[int(key)] = value
    except FileNotFoundError:
        logger.error(f"Reject names file not found: {file_path}")
    except Exception as e:
        logger.error(f"Error reading reject names file: {e}")
    return reject_names

# 加载排废名称字典
reject_names_file ='reject_names.txt'
reject_names = load_reject_names(reject_names_file)

# 定义变量数量配置字典
variable_config = {
    'WordToWINCC': 64,
    'testlreal': 5,
    'testSystemCurrentTimeDT': 2,
    'testRejectINT': 63,
    'testAlarmDispaly': 499,
    'testTimeHour': 2,
    'testTimeMinute': 2,
    'testTimeSecond': 2,
    'Switches': 21
}

# 读取报警列表
def read_alarm_names_from_excel(file_path):
    df = pd.read_excel(file_path)
    data_start_index = 0
    alarm_names = {}
    for index, row in df[data_start_index:].iterrows():
        # 第一列
        alarm_id = row[df.columns[0]]
        # 第三列
        alarm_name = row[df.columns[2]]
        # 报警信号和报警列表错一位
        adjusted_alarm_id = alarm_id - 1
        # 拼接编号和报警信息
        full_alarm_message = f"{adjusted_alarm_id + 1} {alarm_name}"
        alarm_names[adjusted_alarm_id] = full_alarm_message
    return alarm_names

# 读取 Excel 文件生成报警信息字典
alarm_names = read_alarm_names_from_excel('HMIAlarms.xlsx')


class OpcUaClient:
    def __init__(self, url):
        self.url = url
        self.client = Client(url)
        self.connected = False
        self.node_cache = {}  # 预缓存节点对象，提高写入速度

    def connect(self, max_retries=3):
        """
        连接到OPC UA服务器
        :param max_retries: 最大重试次数
        """
        retry_count = 0
        while not self.connected and retry_count < max_retries:
            try:
                self.client.connect()
                self.connected = True
                logger.info("Connected to OPC UA server")
                # 预缓存所有开关节点 (0-20)
                for i in range(21):
                    node_id = f'ns=2;s=unit/SCADA_VAR.buttonbool[{i}]'
                    self.node_cache[i] = self.client.get_node(node_id)
                logger.info("Pre-cached all switch nodes for faster access")
                break
            except Exception as e:
                retry_count += 1
                logger.error(f"Failed to connect to OPC UA server (attempt {retry_count}/{max_retries}): {e}")
                if retry_count < max_retries:
                    time.sleep(2)  # 等待2秒后重试，减少等待时间
        
        if not self.connected:
            logger.error(f"Could not connect to OPC UA server after {max_retries} attempts")

    def disconnect(self):
        try:
            self.client.disconnect()
            self.connected = False
            logger.info("Disconnected from OPC UA server")
        except Exception as e:
            logger.error(f"Failed to disconnect from OPC UA server: {e}")
    
    def write_switch(self, index, value):
        """
        写入开关状态
        :param index: 开关索引 (0-20)
        :param value: 开关状态 (True/False)
        :return: 是否成功
        """
        try:
            # 直接使用缓存节点，不检查连接状态（假设连接已经建立并维护）
            # 从缓存获取节点，避免重复创建
            if index not in self.node_cache:
                node_id = f'ns=2;s=unit/SCADA_VAR.buttonbool[{index}]'
                self.node_cache[index] = self.client.get_node(node_id)
            
            # 快速写入布尔值
            self.node_cache[index].set_value(ua.Variant(value, ua.VariantType.Boolean))
            return True
        except Exception as e:
            node_id = f'ns=2;s=unit/SCADA_VAR.buttonbool[{index}]'
            logger.error(f"Failed to write to {node_id}: {e}")
            # 如果写入失败，尝试重新连接
            try:
                self.connect()
                # 重新尝试写入
                if index in self.node_cache:
                    self.node_cache[index].set_value(ua.Variant(value, ua.VariantType.Boolean))
                    logger.info(f"Successfully wrote {value} to {node_id} after reconnection")
                    return True
            except Exception as re_conn_e:
                logger.error(f"Failed to reconnect and write to {node_id}: {re_conn_e}")
            return False

    def read_values(self,
                    read_word_to_wincc=True,
                    read_testlreal=True,
                    read_testSystemCurrentTimeDT=True,
                    read_testRejectINT=True,
                    read_testAlarmDispaly=True,
                    read_testTimeHour=True,
                    read_testTimeMinute=True,
                    read_testTimeSecond=True,
                    read_switches=True):
        if not self.connected:
            self.connect()
        try:
            nodes = []
            # 根据参数决定是否读取相应节点
            if read_word_to_wincc:
                nodes.extend([self.client.get_node(f'ns=2;s=unit/SCADA_VAR.WordToWINCC[{j}]') for j in
                              range(variable_config['WordToWINCC'])])
            if read_testlreal:
                nodes.extend([self.client.get_node(f'ns=2;s=unit/SCADA_VAR.testlreal[{i}]') for i in
                              range(variable_config['testlreal'])])
            if read_testSystemCurrentTimeDT:
                nodes.extend([self.client.get_node(f'ns=2;s=unit/SCADA_VAR.testSystemCurrentTimeDT[{k}]') for k in
                              range(variable_config['testSystemCurrentTimeDT'])])
            if read_testRejectINT:
                nodes.extend([self.client.get_node(f'ns=2;s=unit/SCADA_VAR.testRejectINT[{m}]') for m in
                              range(variable_config['testRejectINT'])])
            if read_testAlarmDispaly:
                nodes.extend([self.client.get_node(f'ns=2;s=unit/SCADA_VAR.testAlarmDispaly[{n}]') for n in
                              range(variable_config['testAlarmDispaly'])])
            if read_testTimeHour:
                nodes.extend([self.client.get_node(f'ns=2;s=unit/SCADA_VAR.testTimeHour[{o}]') for o in
                              range(variable_config['testTimeHour'])])
            if read_testTimeMinute:
                nodes.extend([self.client.get_node(f'ns=2;s=unit/SCADA_VAR.testTimeMinute[{p}]') for p in
                              range(variable_config['testTimeMinute'])])
            if read_testTimeSecond:
                nodes.extend([self.client.get_node(f'ns=2;s=unit/SCADA_VAR.testTimeSecond[{q}]') for q in
                              range(variable_config['testTimeSecond'])])
            
            # 读取通用开关变量
            if read_switches:
                # 读取21个通用开关变量 (0-20)
                nodes.extend([self.client.get_node(f'ns=2;s=unit/SCADA_VAR.buttonbool[{r}]') for r in
                              range(21)])

            values = self.client.get_values(nodes)

            # 检查读取结果，并记录错误的节点
            for i, value in enumerate(values):
                if value is None:
                    logger.warning(f"Failed to read value for node {nodes[i].nodeid}")

            # 解析报警信息
            alarms = []
            current_time = datetime.now(timezone.utc)  # 使用推荐的方法获取当前 UTC 时间
            if read_word_to_wincc:
                word_to_wincc_values = values[:variable_config['WordToWINCC']]
                for j, value in enumerate(word_to_wincc_values):
                    for i in range(16):
                        if (value >> i) & 1:
                            alarm_index = j * 16 + i
                            if alarm_index in alarm_names:
                                alarms.append({
                                    'message': alarm_names[alarm_index],
                                    'timestamp': current_time.isoformat()
                                })
                # 按时间倒序排列
                alarms.sort(key=lambda x: x['timestamp'], reverse=True)

            # 解析其他数据
            index = 0
            if read_word_to_wincc:
                index += variable_config['WordToWINCC']
            product_count, defective_count, pass_rate, machine_speed, product_spec = values[index:index + variable_config['testlreal']]
            index += variable_config['testlreal']
            if read_testSystemCurrentTimeDT:
                current_time, downtime = values[index:index + variable_config['testSystemCurrentTimeDT']]
                index += variable_config['testSystemCurrentTimeDT']
            if read_testRejectINT:
                reject_int = values[index:index + variable_config['testRejectINT']]
                index += variable_config['testRejectINT']
            if read_testAlarmDispaly:
                alarm_display = values[index:index + variable_config['testAlarmDispaly']]
                index += variable_config['testAlarmDispaly']
            if read_testTimeHour:
                time_hour = values[index:index + variable_config['testTimeHour']]
                index += variable_config['testTimeHour']
            if read_testTimeMinute:
                time_minute = values[index:index + variable_config['testTimeMinute']]
                index += variable_config['testTimeMinute']
            if read_testTimeSecond:
                time_second = values[index:index + variable_config['testTimeSecond']]
                index += variable_config['testTimeSecond']
            
            # 读取通用开关数据
            switches = []
            if read_switches:
                switches = values[index:index + 21]

            # 判断 AlarmDispaly 报警组是否触发
            alarm_display_triggered = any(alarm_display) if read_testAlarmDispaly else False

            return {
                'product_count': product_count,
                'defective_count': defective_count,
                'pass_rate': pass_rate,
                'machine_speed': machine_speed,
                'product_spec': product_specs.get(int(product_spec), '未知'),
                'current_time': current_time if read_testSystemCurrentTimeDT else None,
                'downtime': downtime if read_testSystemCurrentTimeDT else None,
                'alarms': alarms,
                'reject_int': reject_int if read_testRejectINT else None,
                'alarm_display': alarm_display if read_testAlarmDispaly else None,
                'alarm_display_triggered': alarm_display_triggered,
                'reject_names': reject_names,
                'time_hour': time_hour if read_testTimeHour else None,
                'time_minute': time_minute if read_testTimeMinute else None,
                'time_second': time_second if read_testTimeSecond else None,
                'switches': switches if read_switches else None
            }
        except Exception as e:
            logger.error(f"Failed to read values from OPC UA server: {e}")
            self.connected = False
            raise
    
    def read_db_block_parameter(self, db_name, parameter_name, namespace=2, path_format="default"):
        """
        读取博途DB块中的参数值
        :param db_name: DB块名称，如 "数据块1" 或 "SCADA_VAR"
        :param parameter_name: 参数名称，如 "变量1" 或 "WordToWINCC[0]"
        :param namespace: OPC UA命名空间索引，默认为2
        :param path_format: 节点路径格式，可选值：
                           - "default": 默认格式，如 ns=2;s="DB块名称"."参数名称"
                           - "scada": SCADA格式，如 ns=2;s=unit/SCADA_VAR.变量名[索引]
                           - "custom": 自定义格式，需要在函数内修改
        :return: 参数值
        """
        if not self.connected:
            self.connect()
        
        try:
            # 根据不同格式构建节点路径
            if path_format == "scada":
                # SCADA格式：ns=2;s=unit/SCADA_VAR.变量名[索引]
                node_path = f'ns={namespace};s=unit/{db_name}.{parameter_name}'
            elif path_format == "default":
                # 默认格式：ns=2;s="DB块名称"."参数名称"
                node_path = f'ns={namespace};s="{db_name}"."{parameter_name}"'
            else:
                # 自定义格式，可根据实际情况修改
                node_path = f'ns={namespace};s="{db_name}"."{parameter_name}"'
            
            logger.info(f"尝试读取节点: {node_path}")
            node = self.client.get_node(node_path)
            value = node.get_value()
            logger.info(f"读取 {db_name}.{parameter_name} 成功: {value}")
            return value
        except Exception as e:
            logger.error(f"读取 {db_name}.{parameter_name} 失败: {e}")
            logger.error(f"节点路径: {node_path}")
            self.connected = False
            raise
    
    def write_db_block_parameter(self, db_name, parameter_name, value, data_type=None, namespace=2, path_format="default"):
        """
        写入值到博途DB块中的参数
        :param db_name: DB块名称，如 "数据块1" 或 "SCADA_VAR"
        :param parameter_name: 参数名称，如 "变量1" 或 "WordToWINCC[0]"
        :param value: 要写入的值
        :param data_type: 数据类型，如 ua.VariantType.Int32, ua.VariantType.Float 等
                         如果为None，将自动推断类型
        :param namespace: OPC UA命名空间索引，默认为2
        :param path_format: 节点路径格式，可选值：
                           - "default": 默认格式，如 ns=2;s="DB块名称"."参数名称"
                           - "scada": SCADA格式，如 ns=2;s=unit/SCADA_VAR.变量名[索引]
                           - "custom": 自定义格式，需要在函数内修改
        """
        if not self.connected:
            self.connect()
        
        try:
            # 根据不同格式构建节点路径
            if path_format == "scada":
                # SCADA格式：ns=2;s=unit/SCADA_VAR.变量名[索引]
                node_path = f'ns={namespace};s=unit/{db_name}.{parameter_name}'
            elif path_format == "default":
                # 默认格式：ns=2;s="DB块名称"."参数名称"
                node_path = f'ns={namespace};s="{db_name}"."{parameter_name}"'
            else:
                # 自定义格式，可根据实际情况修改
                node_path = f'ns={namespace};s="{db_name}"."{parameter_name}"'
            
            logger.info(f"尝试写入节点: {node_path}")
            node = self.client.get_node(node_path)
            
            # 如果未指定数据类型，自动推断
            if data_type is None:
                # 根据Python类型映射到OPC UA类型
                if isinstance(value, int):
                    data_type = ua.VariantType.Int32
                elif isinstance(value, float):
                    data_type = ua.VariantType.Float
                elif isinstance(value, bool):
                    data_type = ua.VariantType.Boolean
                elif isinstance(value, str):
                    data_type = ua.VariantType.String
                else:
                    raise ValueError(f"无法自动推断数据类型: {type(value)}")
            
            # 创建变体值
            variant = ua.Variant(value, data_type)
            # 写入值
            node.set_value(variant)
            logger.info(f"写入 {db_name}.{parameter_name} 成功: {value} (类型: {data_type})")
        except Exception as e:
            logger.error(f"写入 {db_name}.{parameter_name} 失败: {e}")
            logger.error(f"节点路径: {node_path}")
            self.connected = False
            raise
    
    def read_multiple_parameters(self, db_name, parameter_names, namespace=2, path_format="default"):
        """
        批量读取DB块中的多个参数值
        :param db_name: DB块名称
        :param parameter_names: 参数名称列表
        :param namespace: OPC UA命名空间索引，默认为2
        :param path_format: 节点路径格式，默认为"default"
        :return: 字典，键为参数名称，值为参数值
        """
        results = {}
        for param_name in parameter_names:
            try:
                results[param_name] = self.read_db_block_parameter(db_name, param_name, namespace, path_format)
            except Exception as e:
                logger.error(f"批量读取 {db_name}.{param_name} 失败: {e}")
                results[param_name] = None
        return results


# 创建 OPC UA 客户端实例
# 初始化OPC UA客户端
opcua_client = OpcUaClient(server_url)


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/alarms')
def alarms():
    return render_template('alarm.html')


@app.route('/new_alarm_page')
def new_alarm_page():
    return render_template('new_alarm_page.html')


@app.route('/alarms_data')
def alarms_data():
    try:
        if not opcua_client.connected:
            opcua_client.connect()
        data = opcua_client.read_values()
        return jsonify(data)
    except Exception as e:
        logger.error(f"Error reading values: {e}")
        return jsonify({'error': str(e)})


@app.route('/save_alarm_positions', methods=['POST'])
def save_alarm_positions():
    data = request.get_json()
    save_positions_to_file(data)
    return jsonify({'status': 'success'})


@app.route('/load_alarm_positions', methods=['GET'])
def load_alarm_positions():
    positions = load_positions_from_file()
    return jsonify(positions)


@app.route('/control')
def control_page():
    """
    控制页面路由
    """
    return render_template('control.html')


def process_switch_requests():
    """
    处理开关请求队列的后台线程函数
    从队列中获取请求并执行OPC UA写入操作
    """
    while True:
        try:
            # 从队列获取请求，如果队列为空则阻塞等待
            # 设置超时以允许线程定期检查终止条件
            index, value = switch_request_queue.get(timeout=1)
            
            # 执行OPC UA写入操作
            try:
                opcua_client.write_switch(index, value)
                logger.debug(f"Processed switch {index} to {value}")
            except Exception as e:
                logger.error(f"Error processing switch {index}: {e}")
            finally:
                # 标记任务完成
                switch_request_queue.task_done()
        except queue.Empty:
            # 队列空，继续循环
            continue
        except Exception as e:
            logger.error(f"Error in request processing thread: {e}")
            time.sleep(1)  # 避免错误时无限循环


def process_switch_requests():
    """
    处理开关请求队列的后台线程函数
    从队列中获取请求并执行OPC UA写入操作
    """
    while True:
        try:
            # 从队列获取请求，如果队列为空则阻塞等待
            # 设置超时以允许线程定期检查终止条件
            index, value = switch_request_queue.get(timeout=1)
            
            # 执行OPC UA写入操作
            try:
                opcua_client.write_switch(index, value)
                logger.debug(f"Processed switch {index} to {value}")
            except Exception as e:
                logger.error(f"Error processing switch {index}: {e}")
            finally:
                # 标记任务完成
                switch_request_queue.task_done()
        except queue.Empty:
            # 队列空，继续循环
            continue
        except Exception as e:
            logger.error(f"Error in request processing thread: {e}")
            time.sleep(1)  # 避免错误时无限循环


# 启动请求处理线程
request_thread = threading.Thread(target=process_switch_requests, daemon=True)
request_thread.start()


@app.route('/set_switch', methods=['POST'])
def set_switch():
    """
    设置开关状态 - 使用异步处理提高响应速度
    """
    try:
        data = request.get_json()
        index = int(data.get('index'))
        value = data.get('value', False)
        
        # 验证索引范围
        if index < 0 or index > 20:
            return jsonify({"message": "Invalid index range. Index must be between 0 and 20.", "success": False}), 400
        
        # 使用线程池异步处理写入操作，不阻塞主线程
        thread_pool.submit(opcua_client.write_switch, index, value)
        
        # 立即返回成功响应
        return jsonify({"message": f"Switch {index} set to {value}", "success": True})
    except Exception as e:
        logger.error(f"Error setting switch: {e}")
        return jsonify({"message": f"Error: {str(e)}", "success": False}), 500


@app.route('/db_block')
def db_block():
    """
    显示DB块数据管理页面
    """
    return render_template('db_block.html')


@app.route('/db_data')
def db_data():
    """
    读取DB块参数值的API
    """
    try:
        # 获取请求参数
        db_name = request.args.get('db_name', '数据块1')
        params_str = request.args.get('params', '[]')
        
        # 解析参数列表
        import json
        parameter_names = json.loads(params_str)
        
        if not parameter_names:
            return jsonify({'error': '参数列表不能为空'}), 400
        
        # 读取参数值
        data = opcua_client.read_multiple_parameters(db_name, parameter_names)
        return jsonify(data)
    except Exception as e:
        logger.error(f"读取DB块数据失败: {e}")
        return jsonify({'error': str(e)}), 500


@app.route('/write_db_data', methods=['POST'])
def write_db_data():
    """
    写入DB块参数值的API
    """
    try:
        # 获取请求数据
        data = request.get_json()
        if not data:
            return jsonify({'success': False, 'error': '请求数据不能为空'}), 400
        
        # 提取参数
        db_name = data.get('db_name', '数据块1')
        param_name = data.get('param_name')
        param_value = data.get('param_value')
        data_type_str = data.get('data_type', 'Int32')
        
        if not param_name or param_value is None:
            return jsonify({'success': False, 'error': '参数名称和值不能为空'}), 400
        
        # 映射数据类型字符串到ua.VariantType
        data_type_map = {
            'Int32': ua.VariantType.Int32,
            'Float': ua.VariantType.Float,
            'Boolean': ua.VariantType.Boolean,
            'String': ua.VariantType.String
        }
        
        data_type = data_type_map.get(data_type_str, ua.VariantType.Int32)
        
        # 根据数据类型转换参数值
        if data_type == ua.VariantType.Int32:
            param_value = int(param_value)
        elif data_type == ua.VariantType.Float:
            param_value = float(param_value)
        elif data_type == ua.VariantType.Boolean:
            param_value = str(param_value).lower() in ['true', '1', 'yes', 'on']
        # 字符串类型不需要转换
        
        # 写入参数值
        opcua_client.write_db_block_parameter(db_name, param_name, param_value, data_type)
        return jsonify({'success': True})
    except Exception as e:
        logger.error(f"写入DB块数据失败: {e}")
        return jsonify({'success': False, 'error': str(e)}), 500


def save_positions_to_file(data):
    with open(os.path.join(app.root_path, 'alarm_positions.txt'), 'w') as f:
        for item in data:
            f.write(f"{item['id']},{item['left']},{item['top']},{item['annotation']}\n")


def load_positions_from_file():
    positions = []
    try:
        with open(os.path.join(app.root_path, 'alarm_positions.txt'), 'r') as f:
            for line in f:
                id, left, top, annotation = line.strip().split(',')
                positions.append({
                    'id': int(id),
                    'left': left,
                    'top': top,
                    'annotation': annotation
                })
    except FileNotFoundError:
        pass

    # 确保每个报警灯都有一个默认注释
    for i in range(500):
        if i >= len(positions):
            positions.append({
                'id': i,
                'left': '0px',
                'top': '0px',
                'annotation': f'默认注释{i + 1}'
            })
        elif not positions[i].get('annotation'):
            positions[i]['annotation'] = f'默认注释{i + 1}'

    return positions


def close_client():
    opcua_client.disconnect()


class RECT(ctypes.Structure):
    _fields_ = [
        ("left", wintypes.LONG),
        ("top", wintypes.LONG),
        ("right", wintypes.LONG),
        ("bottom", wintypes.LONG),
    ]


def get_display_info():
    """获取所有显示器的信息"""
    user32 = ctypes.windll.user32
    monitors = []

    def monitor_enum_proc(hMonitor, hdcMonitor, lprcMonitor, dwData):
        rect = ctypes.cast(lprcMonitor, ctypes.POINTER(RECT)).contents
        monitors.append((rect.left, rect.top, rect.right, rect.bottom))
        return True

    MonitorEnumProc = ctypes.WINFUNCTYPE(
        wintypes.BOOL, wintypes.HMONITOR, wintypes.HDC, wintypes.LPVOID, wintypes.LPARAM
    )
    user32.EnumDisplayMonitors(0, 0, MonitorEnumProc(monitor_enum_proc), 0)

    # 打印所有显示器的信息
    for i, monitor in enumerate(monitors):
        print(f"显示器 {i + 1}: 左上角({monitor[0]}, {monitor[1]}), 右下角({monitor[2]}, {monitor[3]})")

    return monitors


def monitor_display_changes(hwnd):
    """监控显示器配置变化"""
    while True:
        time.sleep(5)  # 每5秒检查一次
        displays = get_display_info()
        if len(displays) > 1:  # 检测到副屏
            second_screen = displays[1]
            x, y = second_screen[0], second_screen[1]
            width = second_screen[2] - second_screen[0]
            height = second_screen[3] - second_screen[1]
            
            # 移动窗口到副屏
            ctypes.windll.user32.SetWindowPos(
                hwnd, 0,
                x, y, width, height,
                0x0040  # SWP_SHOWWINDOW
            )
            ctypes.windll.user32.ShowWindow(hwnd, 3)  # 最大化
            print("检测到副屏连接，已移动窗口")

def open_browser():
    """打开浏览器并将其移动到副屏"""
    try:
        # 获取显示器信息
        displays = get_display_info()
        print(f"检测到的显示器数量: {len(displays)}")
        for i, display in enumerate(displays):
            print(f"显示器{i+1}: 左={display[0]}, 上={display[1]}, 右={display[2]}, 下={display[3]}")

        if len(displays) > 1:
            # 获取副屏信息
            second_screen = displays[1]
            second_screen_x = second_screen[0]
            second_screen_y = second_screen[1]
            screen_width = second_screen[2] - second_screen[0]
            screen_height = second_screen[3] - second_screen[1]
            print(f"副屏信息: X={second_screen_x}, Y={second_screen_y}, 宽度={screen_width}, 高度={screen_height}")

            # 只使用系统命令打开一次浏览器
            os.system(f'start "" "http://127.0.0.1:5000/"')
            time.sleep(3)  # 等待浏览器完全打开

            # 尝试查找浏览器窗口
            window_titles = ["127.0.0.1:5000", "Localhost:5000", "OPC UA Monitor"]
            found_window = False
            for title in window_titles:
                hwnd = ctypes.windll.user32.FindWindowW(None, title)
                if hwnd:
                    print(f"找到窗口: {title}")
                    # 移动窗口到副屏
                    result = ctypes.windll.user32.SetWindowPos(
                        hwnd, 0,
                        second_screen_x, second_screen_y,
                        screen_width, screen_height,
                        0x0040  # SWP_SHOWWINDOW
                    )
                    if result:
                        print("窗口移动成功")
                        # 最大化窗口
                        ctypes.windll.user32.ShowWindow(hwnd, 3)  # SW_MAXIMIZE
                        
                        # 启动显示器监控线程
                        import threading
                        threading.Thread(
                            target=monitor_display_changes,
                            args=(hwnd,),
                            daemon=True
                        ).start()
                        
                        found_window = True
                        break
                    else:
                        print("窗口移动失败")
            
            if not found_window:
                print("警告: 未能定位浏览器窗口")
            time.sleep(3)
            # 再次尝试查找和移动窗口
            hwnd = ctypes.windll.user32.GetForegroundWindow()
            if hwnd:
                ctypes.windll.user32.SetWindowPos(
                    hwnd, 0,
                    second_screen_x, second_screen_y,
                    screen_width, screen_height,
                    0x0040
                )
                ctypes.windll.user32.ShowWindow(hwnd, 3)
        else:
            print("未检测到副屏，浏览器将在主屏显示。")
            # 在主屏打开并定位窗口
            os.system(f'start "" "http://127.0.0.1:5000/"')
            time.sleep(3)  # 等待浏览器完全加载
            
            # 尝试多种窗口标题查找
            window_titles = ["127.0.0.1:5000", "Localhost:5000", "OPC UA Monitor"]
            for title in window_titles:
                hwnd = ctypes.windll.user32.FindWindowW(None, title)
                if hwnd:
                    print(f"找到主屏窗口: {title}")
                    # 确保窗口可见并最大化
                    try:
                        # 优先尝试浏览器原生全屏API
                        js_fullscreen = """
                        if (document.documentElement.requestFullscreen) {
                            document.documentElement.requestFullscreen();
                        } else if (document.documentElement.webkitRequestFullscreen) {
                            document.documentElement.webkitRequestFullscreen();
                        } else if (document.documentElement.msRequestFullscreen) {
                            document.documentElement.msRequestFullscreen();
                        }
                        """
                        os.system(f'start "" "http://127.0.0.1:5000/#{js_fullscreen}"')
                        time.sleep(3)
                        
                        # 后备方案：Windows API全屏
                        style = ctypes.windll.user32.GetWindowLongW(hwnd, -16)  # GWL_STYLE
                        new_style = style & ~0x00C00000 & ~0x00040000  # 移除标题栏和边框
                        ctypes.windll.user32.SetWindowLongW(hwnd, -16, new_style)
                        
                        monitor = ctypes.windll.user32.MonitorFromWindow(hwnd, 2)
                        monitor_info = ctypes.create_string_buffer(40)
                        ctypes.windll.user32.GetMonitorInfoW(monitor, monitor_info)
                        mi = ctypes.cast(monitor_info, ctypes.POINTER(RECT)).contents
                        
                        ctypes.windll.user32.SetWindowPos(
                            hwnd, 0,
                            mi.left, mi.top,
                            mi.right - mi.left,
                            mi.bottom - mi.top,
                            0x0040  # SWP_SHOWWINDOW
                        )
                        print("全屏模式已激活")
                    except Exception as e:
                        print(f"全屏设置失败: {e}")
                        # 回退到最大化窗口
                        ctypes.windll.user32.ShowWindow(hwnd, 3)  # SW_MAXIMIZE
                    break
            else:
                print("警告: 未能定位主屏窗口")
            
    except Exception as e:
        print(f"副屏显示设置失败: {e}")
        import traceback
        traceback.print_exc()
        # 回退到默认浏览器打开方式
        webbrowser.open('http://127.0.0.1:5000/')


def save_positions_on_exit():
    """程序退出时保存报警灯位置"""
    positions = load_positions_from_file()
    save_positions_to_file(positions)


def signal_handler(sig, frame):
    """处理程序退出信号"""
    print('Exiting gracefully')
    save_positions_on_exit()
    close_client()
    sys.exit(0)


# 注册程序退出时的回调函数
atexit.register(save_positions_on_exit)
atexit.register(close_client)
signal.signal(signal.SIGINT, signal_handler)
signal.signal(signal.SIGTERM, signal_handler)

def start_opcua_connection():
    """在单独的线程中启动OPC UA连接"""
    logger.info("Initializing OPC UA connection...")
    opcua_client.connect()

if __name__ == '__main__':
    try:
        # 在单独的线程中启动OPC UA连接
        import threading
        opcua_thread = threading.Thread(target=start_opcua_connection, daemon=True)
        opcua_thread.start()
        
        if os.environ.get('WERKZEUG_RUN_MAIN') == 'true':
            pass
        else:
            open_browser()
        
        # 启动Flask服务器，允许来自任何网络接口的连接
        logger.info("Starting Flask server...")
        app.run(debug=False, host='0.0.0.0')
    except KeyboardInterrupt:
        print('Received KeyboardInterrupt, exiting...')
        save_positions_on_exit()
        close_client()