import os
import re
import pandas as pd

# ---- 规则参数（按你要求固定） ----
_ALLOWED_TYPES = {6, 7, 8}                # 仅 6/7/8 三类
_TYPE_SORT_KEY = {6: 0, 7: 1, 8: 2}       # 排序优先级：6 < 7 < 8 < Unknown

def _find_device_id_from_name(file_name: str):
    """
    从文件名中提取形如 A-(6|7|8)-C 的三段数字作为 Device ID（例如 1-6-2887）。
    - 忽略一切前缀（如 810_200_...）
    - 如同一文件名中出现多个匹配，取“最后一个匹配”
    - 若没有匹配，返回 None（该文件将被跳过）
    """
    stem = os.path.splitext(os.path.basename(file_name))[0]
    # 只匹配中间段为 6/7/8 的三段数字
    matches = list(re.finditer(r"(\d+)-(6|7|8)-(\d+)", stem))
    if not matches:
        return None
    m = matches[-1]  # 取最后一个匹配
    return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"

def _device_type_from_id(device_id: str):
    """
    由 Device ID 中的中段数字得到 Device Type（6/7/8）。
    若无法解析或不在 {6,7,8}，返回 ('Unknown', 9999) 以便排序到最后。
    """
    m = re.fullmatch(r"(\d+)-(\d+)-(\d+)", device_id)
    if not m:
        return "Unknown", 9999
    mid = int(m.group(2))
    if mid in _ALLOWED_TYPES:
        return mid, _TYPE_SORT_KEY[mid]
    return "Unknown", 9999

def _read_second_column_max_int(xlsx_path: str):
    """
    读取 Excel 第一张表，取得第 2 列的最大值，并返回整数（int(round(max))）。
    兼容前导说明行：若列数不足，尝试 skiprows=1..5 重读。
    失败则返回 None。
    """
    def get_max_int(df_):
        if df_.shape[1] < 2:
            return None
        y = pd.to_numeric(df_.iloc[:, 1], errors="coerce").dropna()
        if y.empty:
            return None
        return int(round(float(y.max())))

    # 首次尝试
    try:
        df = pd.read_excel(xlsx_path, sheet_name=0, header=0)
        val = get_max_int(df)
        if val is not None:
            return val
    except Exception:
        pass

    # 跳过前导行的多次尝试
    for skip in range(1, 6):
        try:
            df_try = pd.read_excel(xlsx_path, sheet_name=0, header=0, skiprows=skip)
            val = get_max_int(df_try)
            if val is not None:
                return val
        except Exception:
            continue

    return None

def run_osa_mapping(folder_path: str):
    """
    OSA Mapping 分析：
    - 仅处理 .xlsx
    - Device ID 仅接受形如 A-(6|7|8)-C 的三段数字（例如 1-6-2887），否则跳过
    - Peak Number = 第 2 列最大值（整数）
    - 同一 Device ID 仅保留修改时间最新的一条
    - 输出列：Device Type, Peak Number, Device ID
    - 排序：Device Type 6 → 7 → 8 → Unknown
    - 写出文件：osa_mapping_summary.csv
    - 返回中文概述字符串（供 Web 显示）
    """
    try:
        # 按修改时间从旧到新，后面的覆盖前面的（等价只保留最新）
        xlsx_files = sorted(
            (f for f in os.listdir(folder_path) if f.lower().endswith(".xlsx")),
            key=lambda f: os.path.getmtime(os.path.join(folder_path, f))
        )
        if not xlsx_files:
            return "未找到有效数据，可能格式不符合要求。"

        latest_by_id = {}  # device_id -> (Device Type, Peak Number, Device ID, sortkey)

        for fname in xlsx_files:
            fpath = os.path.join(folder_path, fname)

            # 只提取中段为 6/7/8 的 ID；否则跳过该文件
            device_id = _find_device_id_from_name(fname)
            if device_id is None:
                continue

            # 读取峰值（整数）
            peak_number = _read_second_column_max_int(fpath)
            if peak_number is None:
                continue

            # 由 Device ID 得到 Device Type（6/7/8/Unknown）
            device_type_display, sortkey = _device_type_from_id(device_id)

            # 只保留最新（因为 xlsx_files 是旧→新，后者覆盖前者）
            latest_by_id[device_id] = (device_type_display, peak_number, device_id, sortkey)

        if not latest_by_id:
            return "未找到有效数据，可能格式不符合要求。"

        # 组装结果并排序
        df = pd.DataFrame(
            list(latest_by_id.values()),
            columns=["Device Type", "Peak Number", "Device ID", "__sortkey__"]
        )
        df = df.sort_values(by="__sortkey__", kind="mergesort").drop(columns="__sortkey__")

        # 写出 CSV（与 web 契约保持一致）
        out_path = os.path.join(folder_path, "osa_mapping_summary.csv")
        df.to_csv(out_path, index=False, encoding="utf-8-sig")

        return f"OSA Mapping 分析完成，共分析 {len(df)} 个器件，结果已保存至 osa_mapping_summary.csv"

    except Exception as e:
        return f"程序运行失败：{e}"

# 可选：本地调试
if __name__ == "__main__":
    folder = os.path.dirname(os.path.abspath(__file__))
    print(run_osa_mapping(folder))