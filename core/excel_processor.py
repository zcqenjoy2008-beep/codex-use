from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Iterable

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string


LogFunc = Callable[[str], None]


@dataclass
class ProcessConfig:
    folder1: Path
    folder2: Path
    template_file: Path
    output_file: Path


class ProcessingError(Exception):
    """Business-friendly processing error."""


def _excel_files(folder: Path) -> list[Path]:
    return sorted([p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in {".xls", ".xlsx"}])


def _validate_required_columns(df: pd.DataFrame, required: Iterable[str], where: str) -> None:
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ProcessingError(f"{where} 缺少必要列: {', '.join(missing)}")


def _read_folder(folder: Path, mapping: dict[str, str], log: LogFunc) -> pd.DataFrame:
    files = _excel_files(folder)
    if not files:
        log(f"目录为空: {folder}")
        return pd.DataFrame(columns=list(mapping.values()))

    frames: list[pd.DataFrame] = []
    log(f"开始读取目录: {folder} (文件数: {len(files)})")

    for file in files:
        try:
            xls = pd.ExcelFile(file)
        except Exception as exc:
            raise ProcessingError(f"无法打开 Excel 文件 {file.name}: {exc}") from exc

        log(f"读取文件: {file.name} (sheet 数: {len(xls.sheet_names)})")
        for sheet_name in xls.sheet_names:
            try:
                sheet_df = pd.read_excel(file, sheet_name=sheet_name)
                _validate_required_columns(sheet_df, mapping.keys(), f"文件 {file.name} / Sheet {sheet_name}")
                filtered_df = sheet_df.loc[:, list(mapping.keys())].copy()
                filtered_df.columns = [mapping[col] for col in filtered_df.columns]
                frames.append(filtered_df)
            except ProcessingError:
                raise
            except Exception as exc:
                raise ProcessingError(f"读取 {file.name} 的 Sheet {sheet_name} 失败: {exc}") from exc

    if not frames:
        return pd.DataFrame(columns=list(mapping.values()))
    return pd.concat(frames, ignore_index=True)


def _apply_folder1_rules(df: pd.DataFrame, log: LogFunc) -> pd.DataFrame:
    if df.empty:
        log("成交信息数据为空，跳过规则处理。")
        return df

    df = df.copy()
    df.replace("固定收益平台", "上交所固定收益平台", inplace=True)

    mask_e = df["证券名称"].astype(str).str.contains("E", na=False) & (df["交易市场"] == "深交所A")
    df.loc[mask_e, "业务分类"] = "固收收益平台"

    mask_jj = (df["交易市场"] == "深交所A") & (df["证券类别"] != "可转债")
    df.loc[mask_jj, "业务分类"] = "固收收益平台"

    df = df.drop(columns=["证券名称", "证券类别"], errors="ignore")
    log(f"成交信息规则处理完成，行数: {len(df)}")
    return df


def _apply_folder2_rules(df: pd.DataFrame, log: LogFunc) -> pd.DataFrame:
    if df.empty:
        log("协议回购数据为空，跳过规则处理。")
        return df
    df = df.copy()
    df.replace({"正回购续做": "正回购", "逆回购续做": "逆回购"}, inplace=True)
    log(f"协议回购规则处理完成，行数: {len(df)}")
    return df


def _clear_sheet_area(sheet, min_row: int, max_col: int) -> None:
    for row in sheet.iter_rows(min_row=min_row, max_col=max_col, max_row=sheet.max_row):
        for cell in row:
            cell.value = None


def _write_table(sheet, df: pd.DataFrame, start_row: int = 4) -> None:
    for row_num, row_data in enumerate(df.itertuples(index=False), start_row):
        for col_num, cell_value in enumerate(row_data, 1):
            sheet.cell(row=row_num, column=col_num, value=cell_value)


def process_excels(config: ProcessConfig, log: LogFunc = print) -> None:
    if not config.folder1.exists() or not config.folder1.is_dir():
        raise ProcessingError("成交信息 pb 文件夹不存在或不可访问")
    if not config.folder2.exists() or not config.folder2.is_dir():
        raise ProcessingError("协议回购成交信息 pb 文件夹不存在或不可访问")
    if not config.template_file.exists():
        raise ProcessingError("Excel 模板文件不存在")

    if config.output_file.resolve() != config.template_file.resolve():
        config.output_file.write_bytes(config.template_file.read_bytes())
        log(f"已复制模板到输出文件: {config.output_file}")

    mapping1 = {
        "成交序号": "成交序号",
        "成交编号": "成交编号",
        "业务日期": "业务日期",
        "股东代码": "股东代码",
        "委托方向": "委托方向",
        "证券代码": "证券代码",
        "交易市场": "交易市场",
        "成交数量": "成交数量",
        "成交均价": "成交均价",
        "成交金额": "成交金额",
        "业务分类": "业务分类",
        "证券类别": "证券类别",
        "证券名称": "证券名称",
    }

    mapping2 = {
        "成交序号": "成交序号",
        "成交编号": "成交编号",
        "业务日期": "业务日期",
        "股东代码": "股东代码",
        "委托方向": "委托方向",
        "交易市场": "交易市场",
        "质押数量(张/份)": "质押数量(张/份)",
        "成交最低价": "成交最低价",
        "成交金额": "成交金额",
        "质押券代码": "质押券代码",
        "回购天数": "回购天数",
    }

    merged_data1 = _apply_folder1_rules(_read_folder(config.folder1, mapping1, log), log)
    merged_data2 = _apply_folder2_rules(_read_folder(config.folder2, mapping2, log), log)

    try:
        wb = load_workbook(config.output_file)
    except Exception as exc:
        raise ProcessingError(f"打开输出文件失败: {exc}") from exc

    required_sheets = ["现券买卖", "质押式回购", "协议回购"]
    for s in required_sheets:
        if s not in wb.sheetnames:
            raise ProcessingError(f"模板缺少工作表: {s}")

    spot_sheet = wb["现券买卖"]
    _clear_sheet_area(spot_sheet, min_row=4, max_col=11)
    _write_table(spot_sheet, merged_data1, start_row=4)
    log(f"已写入 [现券买卖] 行数: {len(merged_data1)}")

    pledge_sheet = wb["质押式回购"]
    _clear_sheet_area(pledge_sheet, min_row=4, max_col=11)
    _write_table(pledge_sheet, merged_data2, start_row=4)
    log(f"已写入 [质押式回购] 行数: {len(merged_data2)}")

    agreement_sheet = wb["协议回购"]
    _clear_sheet_area(agreement_sheet, min_row=4, max_col=12)
    for row_num, row_data in enumerate(merged_data2.itertuples(index=False), 4):
        for col_letter, cell_value in zip(["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "L"], row_data):
            col_idx = column_index_from_string(col_letter)
            agreement_sheet.cell(row=row_num, column=col_idx, value=cell_value)
    log(f"已写入 [协议回购] 行数: {len(merged_data2)}")

    try:
        wb.save(config.output_file)
    except Exception as exc:
        raise ProcessingError(f"保存文件失败: {exc}") from exc

    log("数据处理并写入完成。")
