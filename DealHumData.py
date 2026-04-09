import os
import sys
import pandas as pd

def parse_log_to_excel(input_txt_path, output_excel_path):
    """
    解析日志文件，提取腔体检测温度、湿度传感器数据、PWM气阀，
    计算工作总时间（预热时间+探针工作时间），添加标签列，保存为 Excel。
    数字列以数字格式存储，不设为文本。
    """
    with open(input_txt_path, 'r', encoding='utf-8') as f:
        lines = f.readlines()

    if not lines:
        print(f"警告：文件 {input_txt_path} 为空，跳过。")
        return False

    # 解析标题行
    header_parts = lines[0].strip().split('\t')
    if header_parts[0].startswith("INFO") and len(header_parts) > 1:
        column_names = header_parts[2:]   # 跳过 "INFO" 和 "时间戳"
    else:
        column_names = header_parts

    # 需要提取的原始列（预热时间和探针工作时间用于计算，不单独导出）
    needed_cols = ["腔体检测温度", "预热时间", "探针工作时间", "湿度传感器数据", "PWM气阀"]
    col_indices = {}
    missing = []
    for col in needed_cols:
        if col in column_names:
            col_indices[col] = column_names.index(col)
        else:
            missing.append(col)
    if missing:
        print(f"警告：文件 {os.path.basename(input_txt_path)} 缺少列: {missing}，对应单元格将留空或按0处理。")

    data_rows = []

    for line in lines[1:]:
        line = line.strip()
        if not line:
            continue
        parts = line.split('\t')
        if len(parts) < 2:
            continue

        # 提取数据部分（跳过可能的 INFO 和时间戳）
        if parts[0].startswith("INFO") and len(parts) >= 2:
            values = parts[2:]
        else:
            values = parts[1:]  # 假设第一个字段是时间戳，跳过

        # 补齐 values 长度
        if len(values) < len(column_names):
            values += [''] * (len(column_names) - len(values))

        # 安全转换为数字，失败返回 NaN
        def to_num(s):
            try:
                return float(s) if s != '' else float('nan')
            except ValueError:
                return float('nan')

        row = {}

        # 腔体检测温度
        if "腔体检测温度" in col_indices:
            row["腔体检测温度"] = to_num(values[col_indices["腔体检测温度"]])
        else:
            row["腔体检测温度"] = float('nan')

        # 湿度传感器数据（尝试转数字，失败则保留原字符串）
        if "湿度传感器数据" in col_indices:
            val = values[col_indices["湿度传感器数据"]]
            try:
                row["湿度传感器数据"] = float(val)
            except ValueError:
                row["湿度传感器数据"] = val
        else:
            row["湿度传感器数据"] = ""

        # PWM气阀
        if "PWM气阀" in col_indices:
            row["PWM气阀"] = to_num(values[col_indices["PWM气阀"]])
        else:
            row["PWM气阀"] = float('nan')

        # 计算工作总时间 = 预热时间 + 探针工作时间
        preheat = to_num(values[col_indices["预热时间"]]) if "预热时间" in col_indices else float('nan')
        probe = to_num(values[col_indices["探针工作时间"]]) if "探针工作时间" in col_indices else float('nan')
        if pd.isna(preheat) and pd.isna(probe):
            total_time = float('nan')
        else:
            total_time = (preheat if not pd.isna(preheat) else 0) + (probe if not pd.isna(probe) else 0)
        row["工作总时间"] = total_time

        # 标签列（留空）
        row["标签"] = ""

        data_rows.append(row)

    if not data_rows:
        print(f"警告：文件 {input_txt_path} 无有效数据行，跳过。")
        return False

    df = pd.DataFrame(data_rows)

    # 强制将数值列转为数字类型（Excel 中不会以文本存储）
    for col in ["腔体检测温度", "PWM气阀", "工作总时间"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce')

    # 设定列顺序
    ordered_cols = ["腔体检测温度", "湿度传感器数据", "PWM气阀", "工作总时间", "标签"]
    df = df[ordered_cols]

    # 导出 Excel
    df.to_excel(output_excel_path, index=False, engine='openpyxl')
    print(f"✓ 已导出: {output_excel_path} (共 {len(df)} 行)")
    return True

def process_all_txt_in_script_dir():
    """在脚本所在目录下，批量处理所有 .txt 文件"""
    script_dir = os.path.dirname(os.path.abspath(__file__))
    os.chdir(script_dir)
    txt_files = [f for f in os.listdir(script_dir) if f.lower().endswith('.txt')]

    if not txt_files:
        print(f"在脚本目录 {script_dir} 下没有找到 .txt 文件。")
        return

    print(f"脚本目录: {script_dir}")
    print(f"找到 {len(txt_files)} 个 txt 文件，开始处理...\n")
    success = 0
    for txt_file in txt_files:
        input_path = os.path.join(script_dir, txt_file)
        base_name = os.path.splitext(txt_file)[0]
        output_path = os.path.join(script_dir, base_name + ".xlsx")
        if parse_log_to_excel(input_path, output_path):
            success += 1

    print(f"\n处理完成：成功 {success}/{len(txt_files)} 个文件。")

if __name__ == "__main__":
    if len(sys.argv) > 1:
        target_dir = sys.argv[1]
        if os.path.isdir(target_dir):
            # 处理指定目录
            txt_files = [f for f in os.listdir(target_dir) if f.lower().endswith('.txt')]
            if not txt_files:
                print(f"在目录 {target_dir} 下没有找到 .txt 文件。")
                sys.exit(0)
            print(f"目标目录: {target_dir}")
            success = 0
            for txt_file in txt_files:
                input_path = os.path.join(target_dir, txt_file)
                base_name = os.path.splitext(txt_file)[0]
                output_path = os.path.join(target_dir, base_name + ".xlsx")
                if parse_log_to_excel(input_path, output_path):
                    success += 1
            print(f"\n处理完成：成功 {success}/{len(txt_files)} 个文件。")
        else:
            print(f"错误：参数 {target_dir} 不是有效目录，将使用脚本所在目录。")
            process_all_txt_in_script_dir()
    else:
        process_all_txt_in_script_dir()