import pandas as pd
import numpy as np
import re
from openpyxl.styles import PatternFill
from typing import Tuple, Optional, List, Dict
from pathlib import Path


def robust_date_parser(date_str):
    if pd.isna(date_str):
        return None
    s = str(date_str)
    digits = re.sub(r'\D', '', s)
    # Keep full timestamp digits first (e.g. YYYYMMDDHHMMSS),
    # fallback to date-only parse when needed.
    if len(digits) >= 14:
        try:
            return pd.to_datetime(digits[:14], format='%Y%m%d%H%M%S')
        except (ValueError, TypeError):
            pass
    if len(digits) >= 12:
        try:
            return pd.to_datetime(digits[:12], format='%Y%m%d%H%M')
        except (ValueError, TypeError):
            pass
    if len(digits) >= 10:
        try:
            return pd.to_datetime(digits[:10], format='%Y%m%d%H')
        except (ValueError, TypeError):
            pass
    if len(digits) >= 8:
        try:
            return pd.to_datetime(digits[:8], format='%Y%m%d')
        except (ValueError, TypeError):
            pass
    try:
        return pd.to_datetime(s)
    except (ValueError, TypeError):
        return None


class DataProcessor:
    def __init__(self, file_path: str, output_dir: Path, time_keywords: List[str],
                 column_configs: List[Dict], change_threshold: float = 1000000,
                 spike_std_dev: float = 3.0):
        self.file_path = Path(file_path)
        self.output_dir = output_dir
        self.df = pd.read_excel(file_path, parse_dates=False)
        self.time_col = self._find_col(time_keywords, is_time_col=True)
        self.column_configs = column_configs
        self.repaired_col_suffix = '修复后'
        self.change_threshold = change_threshold
        self.spike_std_dev = spike_std_dev
        self.anomalies_report = []

    def _find_col(self, keywords: List[str], is_time_col: bool = False) -> Optional[str]:
        for col in self.df.columns:
            col_lower = str(col).lower()
            for keyword in keywords:
                if keyword.lower() in col_lower:
                    return col
        if is_time_col:
            for col in self.df.columns:
                if pd.api.types.is_datetime64_any_dtype(self.df[col]):
                    return col
        return None

    def _detect_anomalies(self, series: pd.Series, config_name: str, col_name: str,
                          original_indices: pd.Series):
        anomalies = []
        marked_indices = set()
        n = len(series)

        for i in range(1, n):
            current_val = series.iloc[i]
            prev_val = series.iloc[i - 1]

            if pd.isna(current_val) or pd.isna(prev_val):
                continue

            orig_idx = original_indices.iloc[i]

            # 1) 换表/跳变(蓝色):
            # 当前值相比前值激增超过阈值，或跌落超过50%，并且后续点保持不回落。
            is_large_jump = current_val > prev_val + self.change_threshold
            is_large_drop = current_val < prev_val * 0.5
            if is_large_jump or is_large_drop:
                if i + 2 < n:
                    next_val = series.iloc[i + 1]
                    if pd.notna(next_val) and next_val >= current_val:
                        if i not in marked_indices:
                            anomalies.append({'index': i, 'type': 'change', 'color': '0070C0'})
                            marked_indices.add(i)
                        self.anomalies_report.append({
                            '文件': f"{self.file_path.name}（{config_name}）",
                            '检测项': config_name,
                            '列名': col_name,
                            '时间': self.time_series_sorted.iloc[i],
                            '原始值': self.df.iloc[orig_idx][col_name],
                            '异常类型': '换电表'
                        })
                        continue

            # 2) 毛刺(红色):
            # 当前值明显偏离局部中位数，或出现不递增。
            start_idx = max(0, i - 2)
            end_idx = min(n, i + 3)
            local_window = series.iloc[start_idx:end_idx]
            local_median = local_window.median()
            if (current_val > local_median + 50) or (current_val < prev_val):
                if i not in marked_indices:
                    anomalies.append({'index': i, 'type': 'spike', 'color': 'FF0000'})
                    marked_indices.add(i)
                self.anomalies_report.append({
                    '文件': f"{self.file_path.name}（{config_name}）",
                    '检测项': config_name,
                    '列名': col_name,
                    '时间': self.time_series_sorted.iloc[i],
                    '原始值': self.df.iloc[orig_idx][col_name],
                    '异常类型': '毛刺'
                })

        return anomalies

    def _enforce_strict_increasing(self, repaired_series: pd.Series, anomalies: List[Dict],
                                   config_name: str, col_name: str, original_indices: pd.Series) -> pd.Series:
        # Blue points are reset boundaries. A new monotonic segment starts at each blue index.
        blue_indices = sorted({an['index'] for an in anomalies if an['type'] == 'change'})
        segment_starts = [0] + blue_indices
        segment_starts = sorted(set(idx for idx in segment_starts if 0 <= idx < len(repaired_series)))
        segment_bounds = []
        for i, start in enumerate(segment_starts):
            end = segment_starts[i + 1] if i + 1 < len(segment_starts) else len(repaired_series)
            if end - start >= 2:
                segment_bounds.append((start, end))

        # First pass: mark every non-increasing point as an additional spike candidate.
        extra_spike_indices = set()
        blue_set = set(blue_indices)
        for start, end in segment_bounds:
            for idx in range(start + 1, end):
                prev_val = repaired_series.iloc[idx - 1]
                curr_val = repaired_series.iloc[idx]
                if pd.notna(prev_val) and pd.notna(curr_val) and curr_val < prev_val:
                    if idx not in blue_set:
                        extra_spike_indices.add(idx)

        if extra_spike_indices:
            repaired_series.iloc[list(extra_spike_indices)] = np.nan

            existing = {(an['index'], an['type']) for an in anomalies}
            for idx in sorted(extra_spike_indices):
                if (idx, 'spike') not in existing:
                    anomalies.append({'index': idx, 'type': 'spike', 'color': 'FF0000'})
                    orig_idx = original_indices.iloc[idx]
                    self.anomalies_report.append({
                        '文件': f"{self.file_path.name}（{config_name}）",
                        '检测项': config_name,
                        '列名': col_name,
                        '时间': self.time_series_sorted.iloc[idx],
                        '原始值': self.df.iloc[orig_idx][col_name],
                        '异常类型': '毛刺(递增修正)'
                    })

        # Final guard: force strict increase in each segment.
        # Use tiny epsilon to avoid visible distortion while guaranteeing monotonicity.
        eps = 1e-6
        for start, end in segment_bounds:
            for idx in range(start + 1, end):
                prev_val = repaired_series.iloc[idx - 1]
                curr_val = repaired_series.iloc[idx]
                if pd.notna(prev_val) and pd.notna(curr_val) and curr_val < prev_val:
                    repaired_series.iloc[idx] = prev_val + eps

        return repaired_series

    def process(self) -> Tuple[pd.DataFrame, pd.DataFrame]:
        if not self.time_col:
            raise ValueError("错误：在文件中找不到与您提供的【时间列】关键词匹配的列。")

        df_work = self.df.copy()

        # Parse time column for sorting
        df_work[self.time_col] = df_work[self.time_col].apply(robust_date_parser)
        if df_work[self.time_col].isnull().all():
            raise ValueError(f"错误: 使用多种方法后，依然无法将列 '{self.time_col}' 解析为有效日期。")
        df_work[self.time_col] = pd.to_datetime(df_work[self.time_col], errors='coerce')

        # Remember original index before sorting
        df_work['_original_index'] = df_work.index
        # Stable sort keeps original order for identical timestamps.
        # This avoids creating fake "drops" that look like glitches.
        df_work.sort_values(by=self.time_col, inplace=True, kind='mergesort')
        df_work.reset_index(drop=True, inplace=True)

        self.time_series_sorted = df_work[self.time_col]
        original_indices = df_work['_original_index']

        # Output dataframe starts as original data (unsorted, unchanged)
        output_df = self.df.copy()

        all_anomalies = {}

        for config in self.column_configs:
            col_name = self._find_col(config['keywords'])
            if not col_name:
                raise ValueError(
                    f"错误：检测配置 '{config['name']}' 在文件中找不到匹配的关键词 {config['keywords']}。"
                )

            repaired_col = f"{config['name']}_{self.repaired_col_suffix}"

            # Work on sorted raw data for anomaly detection (keep NaN as-is)
            raw_series = pd.to_numeric(df_work[col_name], errors='coerce')

            anomalies = self._detect_anomalies(raw_series, config['name'], col_name, original_indices)
            all_anomalies[config['name']] = {
                'anomalies': anomalies,
                'repaired_col': repaired_col,
                'original_col': col_name
            }

            # 红点直接删除（置空，不做插值）；蓝点保留原值
            repaired_series = raw_series.copy()
            spike_indices = [an['index'] for an in anomalies if an['type'] == 'spike']
            if spike_indices:
                repaired_series.iloc[spike_indices] = np.nan
            repaired_series = self._enforce_strict_increasing(
                repaired_series, anomalies, config['name'], col_name, original_indices
            )

            # Map repaired values back to original row order
            # Create a mapping from original_index to repaired_value
            repaired_values = pd.Series(index=df_work['_original_index'], data=repaired_series.values)
            # Align to output_df index
            output_df[repaired_col] = repaired_values.reindex(output_df.index).values

        # Drop helper column if it somehow ended up in output
        if '_original_index' in output_df.columns:
            output_df.drop(columns=['_original_index'], inplace=True)

        self._save_colored_excel(output_df, all_anomalies, original_indices)

        report_df = pd.DataFrame(self.anomalies_report)
        return output_df, report_df

    def _save_colored_excel(self, df: pd.DataFrame, all_anomalies: Dict, original_indices: pd.Series):
        output_filename = self.output_dir / f"已修复_{self.file_path.name}"

        with pd.ExcelWriter(output_filename, engine='openpyxl', datetime_format='YYYY-MM-DD HH:MM:SS') as writer:
            df.to_excel(writer, index=False, sheet_name='Sheet1')

            workbook = writer.book
            worksheet = writer.sheets['Sheet1']

            header = list(df.columns)
            red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
            blue_fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")

            # Build mapping from sorted index to original row number (1-based for Excel)
            # original_indices[sorted_idx] = original_df_index
            # Excel row = original_df_index + 2 (header is row 1)
            sorted_to_excel_row = {}
            for sorted_idx, orig_idx in enumerate(original_indices):
                sorted_to_excel_row[sorted_idx] = orig_idx + 2

            for config_name, info in all_anomalies.items():
                original_col = info['original_col']
                try:
                    col_idx = header.index(original_col) + 1
                except ValueError:
                    continue

                for anomaly in info['anomalies']:
                    sorted_idx = anomaly['index']
                    if sorted_idx in sorted_to_excel_row:
                        row_idx = sorted_to_excel_row[sorted_idx]
                        fill = red_fill if anomaly['color'] == 'FF0000' else blue_fill
                        worksheet.cell(row=row_idx, column=col_idx).fill = fill
