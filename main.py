from __future__ import annotations

import csv
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pandas as pd
from charset_normalizer import from_path
from pandas.errors import EmptyDataError, ParserError


PREVIEW_ROW_COUNT = 50
WINDOW_TITLE = "CSV整理ツール"
DEFAULT_SAVE_SUFFIX = "_cleaned"


def detect_encoding(file_path: Path) -> str:
    """Return the most likely encoding with sane fallbacks."""
    result = from_path(str(file_path)).best()
    if result and result.encoding:
        return result.encoding
    return "utf-8"


def detect_delimiter(file_path: Path, encoding: str) -> str:
    """Detect a likely delimiter from the file sample."""
    with file_path.open("r", encoding=encoding, errors="replace", newline="") as file:
        sample = file.read(8192)

    if not sample.strip():
        return ","

    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=[",", "\t", ";", "|"])
        return dialect.delimiter
    except csv.Error:
        return ","


def load_csv_file(file_path: Path, encoding: str) -> pd.DataFrame:
    """Load CSV while preserving blank lines and handling empty files."""
    if file_path.stat().st_size == 0:
        return pd.DataFrame()

    delimiter = detect_delimiter(file_path, encoding)

    try:
        return pd.read_csv(
            file_path,
            encoding=encoding,
            sep=delimiter,
            skip_blank_lines=False,
        )
    except EmptyDataError:
        return pd.DataFrame()
    except ParserError as error:
        raise RuntimeError(
            f"CSVの構造を正しく解析できませんでした。区切り文字は '{delimiter}' と判定しましたが、"
            " ファイル形式が崩れている可能性があります。"
        ) from error


def strip_cell(value):
    if isinstance(value, str):
        return value.strip()
    return value


def has_meaningful_value(value) -> bool:
    if pd.isna(value):
        return False
    if isinstance(value, str):
        return value.strip() != ""
    return True


def make_unique_columns(columns: list[str]) -> tuple[list[str], dict[str, str]]:
    counts: dict[str, int] = {}
    renamed: dict[str, str] = {}
    unique_columns: list[str] = []

    for original in columns:
        base_name = original
        counts.setdefault(base_name, 0)
        counts[base_name] += 1

        if counts[base_name] == 1:
            unique_name = base_name
        else:
            unique_name = f"{base_name}_{counts[base_name]}"
            renamed[original] = unique_name

        unique_columns.append(unique_name)

    return unique_columns, renamed


class CsvCleanerApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(WINDOW_TITLE)
        self.geometry("1280x820")
        self.minsize(980, 680)

        self.selected_file: Path | None = None
        self.detected_encoding: str = "-"
        self.original_df: pd.DataFrame | None = None
        self.processed_df: pd.DataFrame | None = None

        self.remove_duplicates_var = tk.BooleanVar(value=False)
        self.remove_empty_rows_var = tk.BooleanVar(value=False)
        self.trim_cells_var = tk.BooleanVar(value=False)
        self.trim_headers_var = tk.BooleanVar(value=False)
        self.sort_column_var = tk.StringVar(value="")
        self.sort_order_var = tk.StringVar(value="asc")

        self.file_var = tk.StringVar(value="未選択")
        self.encoding_var = tk.StringVar(value="-")
        self.original_shape_var = tk.StringVar(value="元データ: -")
        self.current_shape_var = tk.StringVar(value="現在データ: -")
        self.status_var = tk.StringVar(value="CSVを選択してください。")

        self.column_selector: ttk.Combobox | None = None
        self.preview_tree: ttk.Treeview | None = None
        self.log_text: tk.Text | None = None

        self._build_ui()
        self.log("アプリを起動しました。")

    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(4, weight=1)

        button_frame = ttk.Frame(self, padding=(12, 12, 12, 6))
        button_frame.grid(row=0, column=0, sticky="ew")

        ttk.Button(button_frame, text="CSV選択", command=self.select_csv).pack(side="left", padx=(0, 8))
        ttk.Button(button_frame, text="プレビュー更新", command=self.refresh_preview).pack(side="left", padx=(0, 8))
        ttk.Button(button_frame, text="CSV保存", command=self.save_csv).pack(side="left", padx=(0, 8))
        ttk.Button(button_frame, text="Excel保存", command=self.save_excel).pack(side="left", padx=(0, 8))
        ttk.Button(button_frame, text="リセット", command=self.reset_processing).pack(side="left")

        info_frame = ttk.LabelFrame(self, text="ファイル情報", padding=12)
        info_frame.grid(row=1, column=0, sticky="ew", padx=12, pady=6)
        info_frame.columnconfigure(1, weight=1)

        ttk.Label(info_frame, text="選択ファイル").grid(row=0, column=0, sticky="w")
        ttk.Label(info_frame, textvariable=self.file_var).grid(row=0, column=1, sticky="w")
        ttk.Label(info_frame, text="文字コード").grid(row=1, column=0, sticky="w", pady=(6, 0))
        ttk.Label(info_frame, textvariable=self.encoding_var).grid(row=1, column=1, sticky="w", pady=(6, 0))
        ttk.Label(info_frame, textvariable=self.original_shape_var).grid(row=2, column=0, columnspan=2, sticky="w", pady=(6, 0))
        ttk.Label(info_frame, textvariable=self.current_shape_var).grid(row=3, column=0, columnspan=2, sticky="w", pady=(6, 0))
        ttk.Label(info_frame, textvariable=self.status_var, foreground="#1f4e79").grid(
            row=4, column=0, columnspan=2, sticky="w", pady=(6, 0)
        )

        option_frame = ttk.LabelFrame(self, text="処理オプション", padding=12)
        option_frame.grid(row=2, column=0, sticky="ew", padx=12, pady=6)
        option_frame.columnconfigure(2, weight=1)

        ttk.Checkbutton(option_frame, text="重複行を削除", variable=self.remove_duplicates_var).grid(
            row=0, column=0, sticky="w", padx=(0, 16)
        )
        ttk.Checkbutton(option_frame, text="完全に空の行を削除", variable=self.remove_empty_rows_var).grid(
            row=0, column=1, sticky="w", padx=(0, 16)
        )
        ttk.Checkbutton(option_frame, text="文字列セルの前後空白を削除", variable=self.trim_cells_var).grid(
            row=1, column=0, sticky="w", padx=(0, 16), pady=(8, 0)
        )
        ttk.Checkbutton(option_frame, text="列名の前後空白を削除", variable=self.trim_headers_var).grid(
            row=1, column=1, sticky="w", padx=(0, 16), pady=(8, 0)
        )

        ttk.Label(option_frame, text="並び替え列").grid(row=0, column=2, sticky="w")
        self.column_selector = ttk.Combobox(option_frame, textvariable=self.sort_column_var, state="readonly")
        self.column_selector.grid(row=0, column=3, sticky="ew", padx=(8, 0))

        sort_frame = ttk.Frame(option_frame)
        sort_frame.grid(row=1, column=2, columnspan=2, sticky="w", pady=(8, 0))
        ttk.Radiobutton(sort_frame, text="昇順", variable=self.sort_order_var, value="asc").pack(side="left")
        ttk.Radiobutton(sort_frame, text="降順", variable=self.sort_order_var, value="desc").pack(side="left", padx=(12, 0))

        preview_frame = ttk.LabelFrame(self, text=f"プレビュー（先頭{PREVIEW_ROW_COUNT}行）", padding=12)
        preview_frame.grid(row=4, column=0, sticky="nsew", padx=12, pady=6)
        preview_frame.columnconfigure(0, weight=1)
        preview_frame.rowconfigure(0, weight=1)

        tree_container = ttk.Frame(preview_frame)
        tree_container.grid(row=0, column=0, sticky="nsew")
        tree_container.columnconfigure(0, weight=1)
        tree_container.rowconfigure(0, weight=1)

        self.preview_tree = ttk.Treeview(tree_container, show="headings")
        self.preview_tree.grid(row=0, column=0, sticky="nsew")

        vertical_scrollbar = ttk.Scrollbar(tree_container, orient="vertical", command=self.preview_tree.yview)
        vertical_scrollbar.grid(row=0, column=1, sticky="ns")
        horizontal_scrollbar = ttk.Scrollbar(tree_container, orient="horizontal", command=self.preview_tree.xview)
        horizontal_scrollbar.grid(row=1, column=0, sticky="ew")
        self.preview_tree.configure(yscrollcommand=vertical_scrollbar.set, xscrollcommand=horizontal_scrollbar.set)

        log_frame = ttk.LabelFrame(self, text="処理ログ", padding=12)
        log_frame.grid(row=5, column=0, sticky="ew", padx=12, pady=(6, 12))
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)

        self.log_text = tk.Text(log_frame, height=10, wrap="word", state="disabled")
        self.log_text.grid(row=0, column=0, sticky="ew")
        log_scrollbar = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        log_scrollbar.grid(row=0, column=1, sticky="ns")
        self.log_text.configure(yscrollcommand=log_scrollbar.set)

    def log(self, message: str) -> None:
        if self.log_text is None:
            return

        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"[{timestamp}] {message}\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _friendly_error_message(self, error: Exception | str) -> str:
        if isinstance(error, RuntimeError):
            return str(error)

        if isinstance(error, PermissionError):
            return "ファイルにアクセスできません。保存先ファイルが開いたままなら閉じてから再実行してください。"

        if isinstance(error, FileNotFoundError):
            return "ファイルが見つかりません。選択したCSVや保存先フォルダが移動・削除されていないか確認してください。"

        if isinstance(error, ModuleNotFoundError) or isinstance(error, ImportError):
            return "必要ライブラリが不足しています。`pip install -r requirements.txt` を実行してください。"

        return f"処理に失敗しました。詳細: {error}"

    def show_error(self, title: str, error: Exception | str) -> None:
        message = self._friendly_error_message(error)
        self.status_var.set(f"エラー: {message}")
        self.log(f"エラー: {message}")
        messagebox.showerror(title, message)

    def select_csv(self) -> None:
        file_path = filedialog.askopenfilename(
            title="CSVファイルを選択",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")],
        )
        if not file_path:
            return

        try:
            self._load_csv(Path(file_path))
            self.refresh_preview()
        except Exception as error:
            self.show_error("CSV読み込みエラー", error)

    def _load_csv(self, file_path: Path) -> None:
        encoding = detect_encoding(file_path)
        attempted_encodings = []
        read_error: Exception | None = None

        for candidate in [encoding, "utf-8-sig", "cp932", "utf-8", "utf-16", "utf-16-le", "utf-16-be"]:
            if candidate in attempted_encodings:
                continue
            attempted_encodings.append(candidate)
            try:
                data_frame = load_csv_file(file_path, candidate)
                self.original_df = data_frame.copy()
                self.processed_df = data_frame.copy()
                self.selected_file = file_path
                self.detected_encoding = candidate
                self.file_var.set(str(file_path))
                self.encoding_var.set(candidate)
                self._update_shape_labels()
                self._update_column_selector(list(self.original_df.columns))
                self.status_var.set("CSVを読み込みました。")
                self.log(f"CSVを読み込みました: {file_path.name} / encoding={candidate}")
                return
            except Exception as error:
                read_error = error

        raise RuntimeError(
            f"CSVを読み込めませんでした。試行した文字コード: {', '.join(attempted_encodings)} / 詳細: {read_error}"
        )

    def refresh_preview(self) -> None:
        if self.original_df is None:
            self.show_error("未選択", "先にCSVファイルを選択してください。")
            return

        try:
            self.processed_df = self._build_processed_df()
            self._update_shape_labels()
            self._update_column_selector(list(self.processed_df.columns))
            self._render_preview(self.processed_df)
            self.status_var.set("プレビューを更新しました。")
            self.log("プレビューを更新しました。")
        except Exception as error:
            self.show_error("プレビュー更新エラー", error)

    def _build_processed_df(self) -> pd.DataFrame:
        if self.original_df is None:
            raise RuntimeError("元データがありません。")

        data_frame = self.original_df.copy()
        logs: list[str] = []

        if self.trim_headers_var.get():
            data_frame, rename_logs = self._trim_headers(data_frame)
            logs.extend(rename_logs)

        if self.trim_cells_var.get():
            data_frame = self._trim_cells(data_frame)
            logs.append("文字列セルの前後空白を削除しました。")

        if self.remove_empty_rows_var.get():
            before_count = len(data_frame)
            data_frame = self._remove_empty_rows(data_frame)
            logs.append(f"完全に空の行を削除しました: {before_count - len(data_frame)}行")

        if self.remove_duplicates_var.get():
            before_count = len(data_frame)
            data_frame = data_frame.drop_duplicates().reset_index(drop=True)
            logs.append(f"重複行を削除しました: {before_count - len(data_frame)}行")

        sort_column = self.sort_column_var.get().strip()
        if sort_column:
            resolved_sort_column = self._resolve_sort_column(sort_column, list(data_frame.columns))
            ascending = self.sort_order_var.get() != "desc"
            data_frame = data_frame.sort_values(by=resolved_sort_column, ascending=ascending, na_position="last").reset_index(
                drop=True
            )
            sort_label = "昇順" if ascending else "降順"
            logs.append(f"列 '{resolved_sort_column}' で{sort_label}に並び替えました。")

        if not logs:
            logs.append("処理オプションは未選択です。元データを表示しています。")

        for message in logs:
            self.log(message)

        return data_frame

    def _trim_headers(self, data_frame: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
        cleaned_columns = [column.strip() if isinstance(column, str) else column for column in data_frame.columns]
        unique_columns, renamed_duplicates = make_unique_columns([str(column) for column in cleaned_columns])

        result = data_frame.copy()
        result.columns = unique_columns

        logs = ["列名の前後空白を削除しました。"]
        if renamed_duplicates:
            logs.append("重複した列名が発生したため、自動で連番を付与しました。")
        return result, logs

    def _trim_cells(self, data_frame: pd.DataFrame) -> pd.DataFrame:
        result = data_frame.copy()
        for column in result.columns:
            result[column] = result[column].map(strip_cell)
        return result

    def _remove_empty_rows(self, data_frame: pd.DataFrame) -> pd.DataFrame:
        mask = data_frame.apply(lambda row: any(has_meaningful_value(value) for value in row), axis=1)
        return data_frame.loc[mask].reset_index(drop=True)

    def _resolve_sort_column(self, sort_column: str, columns: list[str]) -> str:
        if sort_column in columns:
            return sort_column

        stripped_target = sort_column.strip()
        for column in columns:
            if column.strip() == stripped_target:
                return column

        raise RuntimeError(f"並び替え列 '{sort_column}' が見つかりません。")

    def _update_shape_labels(self) -> None:
        if self.original_df is None:
            self.original_shape_var.set("元データ: -")
            self.current_shape_var.set("現在データ: -")
            return

        self.original_shape_var.set(f"元データ: {self.original_df.shape[0]}行 / {self.original_df.shape[1]}列")
        if self.processed_df is None:
            self.current_shape_var.set("現在データ: -")
        else:
            self.current_shape_var.set(f"現在データ: {self.processed_df.shape[0]}行 / {self.processed_df.shape[1]}列")

    def _update_column_selector(self, columns: list[str]) -> None:
        if self.column_selector is None:
            return

        column_names = [""] + [str(column) for column in columns]
        current_value = self.sort_column_var.get()
        self.column_selector["values"] = column_names

        if current_value in column_names:
            return

        stripped_value = current_value.strip()
        if stripped_value:
            for column_name in column_names:
                if column_name.strip() == stripped_value:
                    self.sort_column_var.set(column_name)
                    return

        self.sort_column_var.set("")

    def _render_preview(self, data_frame: pd.DataFrame) -> None:
        if self.preview_tree is None:
            return

        display_columns = [str(column) for column in data_frame.columns]
        columns = [f"col_{index}" for index in range(len(display_columns))]
        self.preview_tree.delete(*self.preview_tree.get_children())
        self.preview_tree["columns"] = columns

        for column_id, display_name in zip(columns, display_columns):
            self.preview_tree.heading(column_id, text=display_name)
            self.preview_tree.column(column_id, width=160, anchor="w", stretch=True)

        for _, row in data_frame.head(PREVIEW_ROW_COUNT).iterrows():
            values = ["" if pd.isna(value) else str(value) for value in row.tolist()]
            self.preview_tree.insert("", "end", values=values)

    def reset_processing(self) -> None:
        if self.original_df is None:
            self.show_error("未選択", "先にCSVファイルを選択してください。")
            return

        self.remove_duplicates_var.set(False)
        self.remove_empty_rows_var.set(False)
        self.trim_cells_var.set(False)
        self.trim_headers_var.set(False)
        self.sort_column_var.set("")
        self.sort_order_var.set("asc")
        self.processed_df = self.original_df.copy()
        self._update_shape_labels()
        self._update_column_selector(list(self.original_df.columns))
        self._render_preview(self.original_df)
        self.status_var.set("処理オプションをリセットしました。")
        self.log("処理オプションをリセットしました。")

    def _validate_save_target(self, save_path: Path) -> None:
        if self.selected_file is None:
            raise RuntimeError("元ファイルが未選択です。")

        if save_path.resolve() == self.selected_file.resolve():
            raise RuntimeError("元データの上書きは禁止です。別名で保存してください。")

    def save_csv(self) -> None:
        if self.original_df is None:
            self.show_error("未選択", "先にCSVファイルを選択してください。")
            return

        try:
            self.processed_df = self._build_processed_df()
            default_name = f"{self.selected_file.stem}{DEFAULT_SAVE_SUFFIX}.csv" if self.selected_file else "cleaned.csv"
            save_path = filedialog.asksaveasfilename(
                title="CSV保存",
                defaultextension=".csv",
                initialfile=default_name,
                filetypes=[("CSV files", "*.csv")],
            )
            if not save_path:
                return

            target_path = Path(save_path)
            self._validate_save_target(target_path)
            self.processed_df.to_csv(target_path, index=False, encoding="utf-8-sig")
            self._update_shape_labels()
            self._render_preview(self.processed_df)
            self.status_var.set("CSV保存が完了しました。")
            self.log(f"CSV保存が完了しました: {target_path}")
            messagebox.showinfo("保存完了", f"CSVを保存しました。\n{target_path}")
        except Exception as error:
            self.show_error("CSV保存エラー", error)

    def save_excel(self) -> None:
        if self.original_df is None:
            self.show_error("未選択", "先にCSVファイルを選択してください。")
            return

        try:
            self.processed_df = self._build_processed_df()
            default_name = f"{self.selected_file.stem}{DEFAULT_SAVE_SUFFIX}.xlsx" if self.selected_file else "cleaned.xlsx"
            save_path = filedialog.asksaveasfilename(
                title="Excel保存",
                defaultextension=".xlsx",
                initialfile=default_name,
                filetypes=[("Excel files", "*.xlsx")],
            )
            if not save_path:
                return

            target_path = Path(save_path)
            self._validate_save_target(target_path)
            self.processed_df.to_excel(target_path, index=False, engine="openpyxl")
            self._update_shape_labels()
            self._render_preview(self.processed_df)
            self.status_var.set("Excel保存が完了しました。")
            self.log(f"Excel保存が完了しました: {target_path}")
            messagebox.showinfo("保存完了", f"Excelファイルを保存しました。\n{target_path}")
        except Exception as error:
            self.show_error("Excel保存エラー", error)


def main() -> None:
    app = CsvCleanerApp()
    app.mainloop()


if __name__ == "__main__":
    main()
