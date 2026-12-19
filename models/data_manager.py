# models/data_manager.py
"""
データ管理クラス
家計データの読み込み、保存、検索などを担当
"""
import json
import os
import shutil
import csv
import datetime
import calendar
import collections
import uuid
import tempfile
import copy
from functools import lru_cache
from models.transactions import normalize, validate, PENDING, RECEIPT_PREFIX, describe, cash_amount
from models.productivity import ProductivityMixin
from models.master_data import MasterDataMixin
from config import DefaultColumns
from utils.app_logging import logger


CSV_COLUMNS = (
    "年", "月", "日", "列番号", "項目", "支払先", "金額", "メモ",
    "ポイント", "支払方法", "状態", "自動登録ID", "受取日",
)
CSV_REQUIRED_COLUMNS = {"年", "月", "日", "列番号", "支払先", "金額", "メモ"}
# Excel等で式として解釈される先頭文字。テキスト列だけ ' を付けて無害化する。
CSV_FORMULA_PREFIXES = ('=', '+', '-', '@', '\t', '\r')


def csv_safe(value):
    text = str(value)
    return "'" + text if text.startswith(CSV_FORMULA_PREFIXES) else text


def csv_unescape(value):
    text = value or ""
    return text[1:] if text.startswith("'") and text[1:].startswith(CSV_FORMULA_PREFIXES) else text


class DataFileError(OSError):
    """月別データファイルが読めず、書き込むと内容を失うおそれがある。"""


class DataManager(ProductivityMixin, MasterDataMixin):
    """家計データの管理を担当するクラス"""

    @staticmethod
    def _write_json(path, data):
        os.makedirs(os.path.dirname(path), exist_ok=True)
        fd, temporary = tempfile.mkstemp(dir=os.path.dirname(path), suffix='.tmp')
        try:
            with os.fdopen(fd, 'w', encoding='utf-8') as file:
                json.dump(data, file, ensure_ascii=False, indent=2)
                file.flush()
                os.fsync(file.fileno())
            os.replace(temporary, path)
        finally:
            if os.path.exists(temporary):
                os.unlink(temporary)
    
    def __init__(self, *, json_dir=None, settings_file=None, data_root_dir=None):
        """データマネージャーの初期化"""
        self.data = {}  # 詳細データを格納する辞書 {key: [[partner, amount, detail], ...]}
        self.custom_columns = []  # カスタム項目リスト
        self.subscriptions = []
        self.payment_methods = ['現金', 'クレジットカード', 'デビットカード', 'PayPay', '電子マネー', '口座振替']
        self.subscription_runs = set()
        self.last_subscription_check = None
        self.budgets = {}
        self.load_warnings = []
        self._init_master_data()
        # 読み込めなかった月 {(年, 月): パス}。上書きによる消失を防ぐため保存を拒否する。
        self.unreadable_months = {}
        self.corrupt_backups = set()  # 退避コピーを確保できた読込不能月

        # ファイルパスの設定
        from config import JSON_DIR, SETTINGS_FILE, DATA_ROOT_DIR, APP_VERSION
        
        self.JSON_DIR = os.fspath(json_dir) if json_dir is not None else JSON_DIR
        self.SETTINGS_FILE = (os.fspath(settings_file) if settings_file is not None
                              else os.path.join(self.JSON_DIR, 'settings.json')
                              if json_dir is not None else SETTINGS_FILE)
        self.DATA_ROOT_DIR = (os.fspath(data_root_dir) if data_root_dir is not None
                              else os.path.join(self.JSON_DIR, 'data')
                              if json_dir is not None else DATA_ROOT_DIR)
        self.APP_VERSION = APP_VERSION
        
        # 初期化時にデータフォルダの存在を確認・作成する
        self._ensure_data_directory()
    
    def _ensure_data_directory(self):
        """データ保存先のディレクトリが存在しない場合、作成する"""
        # 設定・バックアップ用ディレクトリ
        if self.JSON_DIR and not os.path.exists(self.JSON_DIR):
            try:
                os.makedirs(self.JSON_DIR, exist_ok=True)
            except OSError as e:
                logger.error("データフォルダ作成エラー: %s", e)

        # 新データディレクトリ
        if not os.path.exists(self.DATA_ROOT_DIR):
            try:
                os.makedirs(self.DATA_ROOT_DIR, exist_ok=True)
            except OSError as e:
                logger.error("新データフォルダ作成エラー: %s", e)
    
    def _get_data_file_path(self, year, month):
        """
        指定された年月のデータファイルパスを取得
        
        新フォーマット: data/2025/2025_01.json
        """
        year_dir = os.path.join(self.DATA_ROOT_DIR, str(year))
        
        if not os.path.exists(year_dir):
            os.makedirs(year_dir, exist_ok=True)
        
        return os.path.join(year_dir, f"{year}_{month:02d}.json")
    
    @staticmethod
    @lru_cache(maxsize=32768)
    def _parse_key(dict_key):
        """
        キー文字列を解析して年月日と列インデックスを取得
        
        Args:
            dict_key: "年-月-日-列" 形式のキー
            
        Returns:
            tuple: (year, month, day, col_index) または None
        """
        try:
            parts = dict_key.split("-")
            if len(parts) == 4:
                return int(parts[0]), int(parts[1]), int(parts[2]), int(parts[3])
        except (ValueError, IndexError):
            pass
        return None
    
    @staticmethod
    def _to_new_format_transaction(col_index, transaction):
        """内部形式の1取引を月別JSON形式に変換する。"""
        transaction = normalize(transaction)
        record = {
            "列目": str(col_index),
            "支払先": str(transaction[0]) if transaction[0] else "",
            "金額": str(transaction[1]) if transaction[1] else "",
            "詳細": transaction[2],
            "ポイント": transaction[3],
            "支払方法": transaction[4],
            "状態": transaction[5],
            "自動登録ID": transaction[6]
        }
        if transaction[7]:
            record["受取日"] = transaction[7]  # 収入だけで使うため、空欄は書かない
        return record

    @staticmethod
    def _normalize_month_days(month_data):
        """読み込みと保存時の両方で日付キーを統一し、分類不明の明細を保護する。"""
        if not isinstance(month_data, dict):
            raise ValueError("data が日付ごとの辞書ではありません。")

        days = {}
        for day_key, transactions in month_data.items():
            if not isinstance(transactions, list) or not all(isinstance(t, dict) for t in transactions):
                raise ValueError(f"{day_key}日の明細が配列ではありません。")
            try:
                day = int(day_key)
            except (TypeError, ValueError):
                raise ValueError(f"日付キー「{day_key}」が数値ではありません。") from None
            if not 0 <= day <= 31:
                raise ValueError(f"日付キー「{day_key}」が範囲外です。")

            for transaction in transactions:
                col_index = transaction.get("列目")
                if col_index in ("", None):
                    continue  # 分類の無い明細は表示しないが、保存時にファイルへ残す（_orphan_records）
                if type(col_index) not in (int, str):
                    raise ValueError(f"{day}日の列目が整数ではありません。")
                try:
                    column = int(col_index)
                except ValueError:
                    raise ValueError(f"{day}日の列目「{col_index}」が数値ではありません。") from None
                if column < 1:
                    raise ValueError(f"{day}日の列目「{col_index}」が範囲外です。")
            # 「05」と「5」が併存する場合も、どちらの明細も残す。
            days.setdefault(str(day), []).extend(transactions)
        return days

    @staticmethod
    def _is_orphan(transaction):
        """列目が無く、どの分類のセルにも置けない明細。"""
        return transaction.get("列目") in ("", None)

    def _convert_file_to_internal_format(self, year, month, month_data):
        """月別JSONの取引を日付と列ごとのセルにまとめる。列目の無い明細は月ファイルにだけ残す。"""
        internal_data = {}
        orphans = 0
        for day, transactions in self._normalize_month_days(month_data).items():
            for transaction in transactions:
                if self._is_orphan(transaction):
                    orphans += 1
                    continue
                column = int(transaction["列目"])
                internal_data.setdefault(f"{year}-{month}-{day}-{column}", []).append(normalize([
                    transaction.get("支払先", ""),
                    transaction.get("金額", ""),
                    transaction.get("詳細", ""),
                    transaction.get("ポイント", ""),
                    transaction.get("支払方法", ""),
                    transaction.get("状態", ""),
                    transaction.get("自動登録ID", ""),
                    transaction.get("受取日", "")
                ]))
        if orphans:
            # 月全体を保存禁止にはせず、該当明細だけを表示から外してファイルには残す。
            self.load_warnings.append(
                f'{year}年{month}月に列目（分類）の無い明細が{orphans}件あります。表には表示されませんが、'
                'ファイルには残しています。月別JSONで列目を指定すると表示されます。')
        return internal_data
    
    def load_data(self):
        """
        データファイルから家計データを読み込む
        月別JSONファイルから家計データを読み込む。
        """
        self.last_subscription_check = None
        self.data = {}
        self.unreadable_months = {}
        self.corrupt_backups = set()
        self._load_new_format_data()
    
    def _load_new_format_data(self):
        """月別JSONのデータを読み込む。"""
        if not os.path.exists(self.DATA_ROOT_DIR):
            return
        
        for year_name in os.listdir(self.DATA_ROOT_DIR):
            year_path = os.path.join(self.DATA_ROOT_DIR, year_name)
            if not os.path.isdir(year_path):
                continue
            
            try:
                year = int(year_name)
            except ValueError:
                continue
            
            for entry_name in os.listdir(year_path):
                entry_path = os.path.join(year_path, entry_name)
                
                # 月別ファイル: 2025_01.json
                if os.path.isfile(entry_path) and entry_name.endswith(".json"):
                    try:
                        base_name = os.path.splitext(entry_name)[0]  # "2025_01"
                        parts = base_name.split("_")
                        if len(parts) == 2:
                            month = int(parts[1])
                        else:
                            continue
                    except ValueError:
                        continue
                    
                    self._load_month_file(entry_path, year, month)

    def _load_month_file(self, data_file, year, month):
        """月別データファイルを読み込んでメモリに展開する"""
        try:
            with open(data_file, "r", encoding="utf-8") as f:
                month_data = json.load(f)
            if not isinstance(month_data, dict):
                raise ValueError("ファイルの形式が不正です。")
            internal_data = self._convert_file_to_internal_format(
                year, month, month_data.get("data", {})
            )
        except Exception as e:
            logger.error("データ読み込みエラー (%s/%s): %s", year, month, e)
            self.unreadable_months[(year, month)] = data_file
            timestamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
            backup = f'{data_file}.corrupt_{timestamp}'
            try:
                if not any(name.startswith(os.path.basename(data_file) + '.corrupt_')
                           for name in os.listdir(os.path.dirname(data_file))):
                    shutil.copy2(data_file, backup)
                self.corrupt_backups.add((year, month))
                detail = f'元のファイルは上書きせず保護しています（{data_file}）。'
            except OSError as backup_error:
                detail = f'ファイルの退避にも失敗しました: {backup_error}'
            self.load_warnings.append(
                f'{year}年{month}月の明細を読み込めませんでした: {e}\n{detail}\n'
                'この月は修復するまで保存できません。')
            return

        self.data.update(internal_data)
        invalid = 0
        for data_list in internal_data.values():
            for row in data_list:
                try:
                    validate(row)
                except ValueError:
                    invalid += 1
        if invalid:
            self.load_warnings.append(
                f'{year}年{month}月に金額・ポイント・状態・受取日のいずれかが不正な明細が{invalid}件あります。'
                '集計では0円として扱います。明細一覧から修正してください。')

    def _protected_month_error(self, year, month):
        path = self.unreadable_months[(year, month)]
        return DataFileError(
            f'{year}年{month}月のデータファイルは読み込めなかったため、'
            f'内容を失わないよう保存を停止しています。\n'
            f'ファイルを修復または退避してからアプリを再起動してください。\n{path}')

    def _save_month_data(self, year, month, month_data, replace=False):
        """
        指定された年月のデータを保存

        Args:
            year: 年
            month: 月
            month_data: 保存するデータ {day: [transactions]}
        """
        self.ensure_writable([(year, month)])
        data_file = self._get_data_file_path(year, month)

        # 通常は日単位でマージ。列削除時は月全体を完全置換する。
        existing_data = {}
        original_file_data = None
        # 退避済みの破損月を明示的に復元する場合だけ、壊れた内容を読み飛ばせる。
        restoring_corrupt = replace and (year, month) in self.corrupt_backups
        if os.path.exists(data_file) and not restoring_corrupt:
            try:
                with open(data_file, "r", encoding="utf-8") as f:
                    file_content = json.load(f)
                original_file_data = file_content.get("data", {})
                existing_data = self._normalize_month_days(original_file_data)
            except (ValueError, AttributeError) as error:
                raise DataFileError(
                    f'{year}年{month}月のデータファイルが壊れているため保存を中止しました。\n'
                    f'{data_file}\n{error}') from error

        # 列目の無い明細はメモリに無いので、日ごと置き換える前に取り出して書き戻す。
        orphans = {day: [t for t in records if self._is_orphan(t)] for day, records in existing_data.items()}

        # データをマージ
        if replace:
            existing_data = month_data.copy()
        else:
            existing_data.update(month_data)
        for day, records in orphans.items():
            current = existing_data.get(day, [])
            kept = [t for t in records if not any(t is r for r in current)]
            if kept:
                existing_data[day] = list(current) + kept

        # 保存
        save_data = {
            "version": self.APP_VERSION,
            "year": year,
            "month": month,
            "data": existing_data
        }

        # マージ後のデータがファイルの内容と同じなら書き込みをスキップ
        if original_file_data is not None and original_file_data == existing_data:
            return
        
        self._write_json(data_file, save_data)
    
    def save_data(self):
        """全データを保存"""
        self._save_all_month_data()

    def save_backup(self):
        """
        全明細と全設定を、復元ポイントと同じ形式でbackupsフォルダに保存する。
        「バックアップから復元」画面から復元できる。
        フォルダ構造: backups/2026/12/11/data_143000_123456.json
        30日以上前の日付フォルダを自動削除する。
        アプリ終了時に呼び出される。
        """
        if not self.data:
            return

        now = datetime.datetime.now()
        backup_root = os.path.join(self.JSON_DIR, "backups")
        backup_file = os.path.join(
            backup_root, now.strftime("%Y"), now.strftime("%m"), now.strftime("%d"),
            f"data_{now.strftime('%H%M%S_%f')}.json")
        try:
            self._write_json(backup_file, self._restore_state('アプリ終了時のバックアップ'))
            logger.info("バックアップ保存完了: %s", backup_file)
        except (OSError, TypeError, ValueError) as e:
            logger.error("バックアップ保存エラー: %s", e)
            return
        
        # 30日以上前の日付フォルダを自動削除
        cutoff = now - datetime.timedelta(days=30)
        self._remove_expired_backups(backup_root, cutoff)

    @staticmethod
    def _remove_expired_backups(backup_root, cutoff):
        """期限切れの日別バックアップと、空になった親フォルダを削除する。"""
        try:
            for year_name in os.listdir(backup_root):
                year_path = os.path.join(backup_root, year_name)
                if not os.path.isdir(year_path) or not year_name.isdigit():
                    continue
                for month_name in os.listdir(year_path):
                    month_path = os.path.join(year_path, month_name)
                    if not os.path.isdir(month_path) or not month_name.isdigit():
                        continue
                    for day_name in os.listdir(month_path):
                        day_path = os.path.join(month_path, day_name)
                        if not os.path.isdir(day_path) or not day_name.isdigit():
                            continue
                        try:
                            folder_date = datetime.datetime(
                                int(year_name), int(month_name), int(day_name))
                            if folder_date < cutoff:
                                shutil.rmtree(day_path)
                                logger.info("古いバックアップを削除: %s", day_path)
                        except (ValueError, OSError) as e:
                            logger.error("バックアップ削除エラー: %s: %s", day_path, e)
                    # 月フォルダが空になったら削除
                    if not os.listdir(month_path):
                        os.rmdir(month_path)
                # 年フォルダが空になったら削除
                if not os.listdir(year_path):
                    os.rmdir(year_path)
        except OSError as e:
            logger.error("古いバックアップ削除エラー: %s", e)

    def _cells_by_month(self, periods=None, changed_days=None):
        """保存対象だけを1回の走査で集める。JSONへの変換は書き込む月ごとに行う。"""
        grouped = {}
        for year, month, day, column, rows in self.iter_cells():
            period = year, month
            if periods is not None and period not in periods:
                continue
            if changed_days is not None and day not in changed_days[period]:
                continue
            grouped.setdefault(period, []).append((day, column, rows))
        return grouped

    def _month_records(self, cells):
        records = {}
        for day, column, transactions in cells:
            rows = records.setdefault(str(day), [])
            rows.extend(self._to_new_format_transaction(column, row) for row in transactions if len(row) >= 3)
        return records

    def _save_all_month_data(self):
        """全データを年月ごとにグループ化して保存する。"""
        for (year, month), cells in self._cells_by_month().items():
            self._save_month_data(year, month, self._month_records(cells))
    
    def save_transaction(self, dict_key, create_snapshot=True):
        """指定キーを含む日のデータを保存する。"""
        self.save_transactions([dict_key], create_snapshot)

    def save_transactions(self, dict_keys, create_snapshot=True, *, saved_keys=None):
        """
        複数キーに関連するデータをまとめて保存する。
        同じ年月日のデータは1回だけ保存する。

        Args:
            dict_keys: データのキーのリスト
            saved_keys: 書き込みに成功した月のキーを記録するリスト（復旧用）
        """
        # 同じ月の複数日を1回の置換で保存する。
        months = collections.defaultdict(list)
        days = collections.defaultdict(set)
        for dict_key in dict_keys:
            parsed = self._parse_key(dict_key)
            if not parsed:
                continue
            months[parsed[:2]].append(dict_key)
            days[parsed[:2]].add(parsed[2])
        if not months:
            return
        if create_snapshot:
            self.snapshot('明細変更の直前', from_disk=True)
        grouped = self._cells_by_month(months, days)
        for period, keys in months.items():
            records = self._month_records(grouped.get(period, ()))
            # 最後の明細を削除した日も空配列で置き換える。
            for day in days[period]:
                records.setdefault(str(day), [])
            self._save_month_data(*period, records)
            if saved_keys is not None:
                saved_keys.extend(keys)

    def load_settings(self):
        """設定ファイルから設定を読み込む"""
        self.last_subscription_check = None
        if os.path.exists(self.SETTINGS_FILE):
            try:
                with open(self.SETTINGS_FILE, "r", encoding="utf-8") as f:
                    settings = json.load(f)
                    self.custom_columns = settings.get("custom_columns", [])
                    self.subscriptions = settings.get("subscriptions", [])
                    self.payment_methods = settings.get('payment_methods', self.payment_methods)
                    self.subscription_runs = set(settings.get("subscription_runs", []))
                    self.budgets = settings.get('budgets', {})
                    self._load_master_data(settings)
            except Exception as e:
                logger.error("設定読み込みエラー: %s", e)
                timestamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
                backup = self.SETTINGS_FILE + f'.corrupt_{timestamp}'
                try:
                    shutil.copy2(self.SETTINGS_FILE, backup)
                    detail = f'破損した設定は {backup} に保護しました。'
                except OSError as backup_error:
                    detail = f'破損設定の保護にも失敗しました: {backup_error}'
                self.load_warnings.append(f'設定ファイルを読み込めませんでした。{detail}')
    
    def save_settings(self):
        """設定をファイルに保存する"""
        settings = {
            "custom_columns": self.custom_columns,
            "subscriptions": self.subscriptions,
            "payment_methods": self.payment_methods,
            "subscription_runs": sorted(self.subscription_runs),
            "budgets": self.budgets,
            **self._master_data_settings(),
        }
        self._write_json(self.SETTINGS_FILE, settings)
    
    def get_transaction_data(self, dict_key):
        """指定されたキーの取引データを取得"""
        return self.data.get(dict_key, [])

    def apply_transaction_changes(self, changes, *, save_settings=False, snapshot_label=None):
        """複数セルを保存する。設定も更新する場合は最後に書き込み、失敗時は明細を戻す。"""
        self.ensure_writable({parsed[:2] for key in changes if (parsed := self._parse_key(key))})
        previous = [(key, copy.deepcopy(self.data.get(key))) for key in changes]
        if snapshot_label:
            self.snapshot(snapshot_label)
        else:
            self.snapshot('明細変更の直前', from_disk=True)
        for key, rows in changes.items():
            self.set_transaction_data(key, copy.deepcopy(rows))
        saved_keys = []
        try:
            self.save_transactions(changes, create_snapshot=False, saved_keys=saved_keys)
            if save_settings:
                self.save_settings()
        except OSError as error:
            for key, rows in previous:
                self.set_transaction_data(key, rows or [])
            if not saved_keys:
                raise
            try:
                self.save_transactions(saved_keys, create_snapshot=False)
            except OSError as restore_error:
                logger.error("保存失敗後の復旧にも失敗: %s", restore_error)
                raise OSError(
                    f'保存に失敗し、保存先の復旧にも失敗しました。'
                    f'復元ポイントを保持しています。\n{error}\n{restore_error}'
                ) from error
            raise
        return previous

    def add_payment_method(self, name):
        name = name.strip()
        if name in self.archived_payment_methods:
            raise ValueError('利用停止中の支払方法です。管理画面から再開してください。')
        if not name:
            raise ValueError('支払方法の名前を入力してください。')
        if name in self.payment_methods:
            raise ValueError('同じ支払方法が登録されています。')
        previous = self.payment_methods[:]
        self.payment_methods.append(name)
        try:
            self.save_settings()
        except OSError:
            self.payment_methods = previous
            raise

    def remove_payment_method(self, name):
        previous = self.payment_methods[:]
        previous_master = (copy.deepcopy(self.partner_lists), copy.deepcopy(self.payment_method_rules),
                           copy.deepcopy(self.statement_aliases))
        self.payment_methods = [method for method in previous if method != name]
        self._remove_method_from_master(name)
        try:
            self.save_settings()
        except OSError:
            self.payment_methods = previous
            self.partner_lists, self.payment_method_rules, self.statement_aliases = previous_master
            raise
    
    def set_transaction_data(self, dict_key, data_list):
        """
        指定されたキーに取引データを設定する（メモリのみ）
        ファイル保存は呼び出し側で明示的に行う。

        Args:
            dict_key: データのキー(年-月-日-列インデックス)
            data_list: 設定する取引データのリスト
        """
        if data_list:
            self.data[dict_key] = data_list
        elif dict_key in self.data:
            del self.data[dict_key]

    def get_transaction_partners_list(self):
        """明細で使った支払先（入力候補用）。よく使う順。設定には保存せず、毎回明細から作る。"""
        counts = collections.Counter(str(row[0]).strip() for rows in self.data.values() for row in rows
                                     if row and str(row[0]).strip())
        return [name for name, _ in counts.most_common()]
    
    def add_custom_column(self, column_name):
        """カスタム項目を追加"""
        if column_name and column_name not in self.custom_columns:
            previous = self.custom_columns[:]
            self.custom_columns.append(column_name)
            try:
                self.save_settings()
            except OSError:
                self.custom_columns = previous
                raise
            return True
        return False
    
    def edit_custom_column(self, old_name, new_name):
        """カスタム項目名を編集"""
        if old_name in self.custom_columns and new_name not in self.custom_columns:
            previous_columns = self.custom_columns[:]
            previous_subscriptions = copy.deepcopy(self.subscriptions)
            index = self.custom_columns.index(old_name)
            self.custom_columns[index] = new_name
            for item in self.subscriptions:
                if item.get('category') == old_name:
                    item['category'] = new_name
            previous_master = (copy.deepcopy(self.partner_lists), copy.deepcopy(self.statement_aliases),
                               self.category_costs.copy())
            self._rename_category_in_master(old_name, new_name)
            try:
                self.save_settings()
            except OSError:
                self.custom_columns = previous_columns
                self.subscriptions = previous_subscriptions
                self.partner_lists, self.statement_aliases, self.category_costs = previous_master
                raise
            return True
        return False
    
    def remove_custom_column(self, column_name):
        """分類・関連データ・設定をまとめて削除し、失敗時は元へ戻す。"""
        if column_name not in self.custom_columns:
            return False
        column = len(DefaultColumns.ITEMS) + self.custom_columns.index(column_name)
        # 列移動では辞書だけを作り直す。元の明細リストは変更しない。
        previous_data = self.data
        previous_columns = self.custom_columns[:]
        previous_budgets = self.budgets
        previous_subscriptions = copy.deepcopy(self.subscriptions)
        previous_master = (copy.deepcopy(self.partner_lists), copy.deepcopy(self.statement_aliases),
                           self.category_costs.copy())
        affected_months = {parsed[:2] for key in self.data if (parsed := self._parse_key(key)) and parsed[3] >= column}
        # 読めない月の列番号はずらせないため、ずれを防ぐには削除自体を止める。
        self.ensure_writable(affected_months | set(self.unreadable_months))
        self.snapshot('分類削除の直前')
        try:
            self.budgets = {period: {str(int(key) - 1 if int(key) > column else int(key)): value
                            for key, value in values.items() if int(key) != column}
                            for period, values in self.budgets.items()}
            for item in self.subscriptions:
                if item.get('category') == column_name:
                    kind = item.get('kind', 'サブスクリプション')
                    item['category'] = self.RECURRING_DEFAULT_CATEGORIES.get(kind, 'サブスク')
            self.custom_columns.remove(column_name)
            self._remove_category_from_master(column_name)
            new_data = {}
            for key, transactions in self.data.items():
                parsed = self._parse_key(key)
                if not parsed:
                    new_data[key] = transactions
                    continue
                year, month, day, key_col = parsed
                if key_col == column:
                    continue
                target = f'{year}-{month}-{day}-{key_col - 1}' if key_col > column else key
                new_data[target] = transactions
            self.data = new_data
            self._save_complete_months(affected_months)
            self.save_settings()
            return True
        except Exception:
            self.data = previous_data
            self.custom_columns = previous_columns
            self.budgets = previous_budgets
            self.subscriptions = previous_subscriptions
            self.partner_lists, self.statement_aliases, self.category_costs = previous_master
            try:
                self._save_complete_months(affected_months)
                self.save_settings()
            except Exception as restore_error:
                logger.error("ロールバック保存に失敗: %s", restore_error)
            raise
    
    def search_transactions(self, search_text):
        """取引データを検索"""
        results = []
        search_text_lower = search_text.lower()
        
        for year, month, day, col_index, data_list in self.iter_cells():
            for row in data_list:
                values = normalize(row)
                partner = values[0].strip()
                detail = describe(values)
                searchable = ' '.join((partner, values[1].strip(), values[2], values[3],
                                       values[4], values[5], detail))
                if search_text_lower not in searchable.lower():
                    continue
                results.append({
                    'year': year, 'month': month, 'day': day, 'col_index': col_index,
                    'partner': partner, 'amount': str(cash_amount(values)),
                    'gross_amount': values[1], 'points': values[3],
                    'payment_method': values[4], 'status': values[5],
                    'memo': values[2], 'detail': detail,
                })
        return results

    def export_csv(self, file_path, start, end, all_columns):
        """指定年月範囲の取引をCSVへ出力する。"""
        rows = []
        for dict_key, data_list in self.data.items():
            parsed = self._parse_key(dict_key)
            if not parsed:
                continue
            year, month, day, col_index = parsed
            if not start <= (year, month) <= end:
                continue
            if day == 0:
                column_name = "収入"
            elif 0 <= col_index < len(all_columns):
                column_name = all_columns[col_index]
            else:
                column_name = f"列{col_index}"
            for transaction in data_list:
                if len(transaction) < 3:
                    continue
                values = normalize(transaction)
                text_fields = {0, 2, 4, 5, 6}  # 受取日(7)は数字なのでそのまま
                rows.append([
                    year, month, day, col_index, csv_safe(column_name),
                    *(csv_safe(v) if i in text_fields else v for i, v in enumerate(values))
                ])

        rows.sort(key=lambda row: (int(row[0]), int(row[1]), int(row[2]), int(row[3])))
        with open(file_path, "w", encoding="utf-8-sig", newline="") as file:
            writer = csv.writer(file)
            writer.writerow(CSV_COLUMNS)
            writer.writerows(rows)
        return len(rows)

    RECURRING_PAYMENT_TYPES = ('サブスクリプション', '家賃', '公共料金', '分割払い')
    RECURRING_DEFAULT_CATEGORIES = {
        'サブスクリプション': 'サブスク',
        '家賃': '家賃・宿泊',
        '公共料金': '光熱・通信',
        '分割払い': '通販',
    }

    @staticmethod
    def _add_months(value, months):
        """月初の日付を指定月数だけ進める。"""
        zero_based = value.year * 12 + value.month - 1 + months
        return datetime.date(zero_based // 12, zero_based % 12 + 1, 1)

    def recurring_payment_values(self, item):
        """旧サブスク定義にも既定値を補い、共通形式で返す。"""
        kind = item.get('kind', 'サブスクリプション')
        return {
            **item,
            'kind': kind,
            'category': item.get('category') or self.RECURRING_DEFAULT_CATEGORIES.get(kind, 'サブスク'),
            'interval_months': max(1, int(item.get('interval_months', 1))),
            'payment_count': max(0, int(item.get('payment_count') or 0)),
            'enabled': item.get('enabled', True),
            'skip_through': item.get('skip_through', ''),
        }

    def iter_recurring_payment_dates(self, item, through=None, *, since=None):
        """(回数, 支払日) を列挙。途中からの照会でも分割の回数は初回から数える。"""
        item = self.recurring_payment_values(item)
        start = datetime.date.fromisoformat(item['start'])
        interval = item['interval_months']
        month = datetime.date(start.year, start.month, 1)
        due = datetime.date(month.year, month.month,
                            min(int(item['day']), calendar.monthrange(month.year, month.month)[1]))
        if due < start:
            if month.year * 12 + month.month - 1 + interval >= 10000 * 12:
                return
            month = self._add_months(month, interval)
        number = 1
        if since and since > month:
            # 何年も前から続く契約でも、照会月より前の支払日を1件ずつ作らない。
            elapsed = (since.year - month.year) * 12 + since.month - month.month
            skipped = elapsed // interval
            if skipped:
                month = self._add_months(month, skipped * interval)
                number += skipped
        while not item['payment_count'] or number <= item['payment_count']:
            day = min(int(item['day']), calendar.monthrange(month.year, month.month)[1])
            due = datetime.date(month.year, month.month, day)
            if through is not None and due > through:
                break
            if since is None or due >= since:
                yield number, due
            number += 1
            if (item['payment_count'] and number > item['payment_count']
                    or month.year * 12 + month.month - 1 + interval >= 10000 * 12):
                break
            month = self._add_months(month, interval)

    def prepare_subscription(self, name, partner, amount, day, method, start_date,
                          subscription_id=None, enabled=True, kind='サブスクリプション',
                          category=None, interval_months=1, payment_count=None):
        """保存前に設定を検証する。プレビューだけでは設定・明細を変更しない。"""
        if not name.strip() or not partner.strip():
            raise ValueError("名前と支払先を入力してください。")
        if kind not in self.RECURRING_PAYMENT_TYPES:
            raise ValueError("種類を選択してください。")
        day = int(day)
        if not 1 <= day <= 31:
            raise ValueError("支払日は1〜31で入力してください。")
        if not str(interval_months).strip().isdecimal():
            raise ValueError('支払間隔は1〜120か月で入力してください。')
        interval_months = int(interval_months)
        if not 1 <= interval_months <= 120:
            raise ValueError("支払間隔は1〜120か月で入力してください。")
        if payment_count and not str(payment_count).strip().isdecimal():
            raise ValueError('支払回数は1〜1200回で入力してください。')
        payment_count = int(payment_count or 0)
        if payment_count < 0 or payment_count > 1200:
            raise ValueError("支払回数は1〜1200回、または空欄で入力してください。")
        if kind == '分割払い' and payment_count < 1:
            raise ValueError("分割払いは支払回数を入力してください。")
        try:
            start = datetime.date.fromisoformat(start_date)
        except ValueError:
            raise ValueError('開始日を正しく選択してください。') from None
        if not str(amount).strip():
            raise ValueError('1回の金額を入力してください。')
        amount = validate([partner, amount, ""])[1]
        if int(amount) < 0:
            raise ValueError("金額は0以上で入力してください。")
        category = (category or self.RECURRING_DEFAULT_CATEGORIES[kind]).strip()
        if category not in DefaultColumns.ITEMS + self.custom_columns or category == '日付':
            raise ValueError("登録先の分類を選択してください。")
        existing = next((item for item in self.subscriptions
                         if item.get('id') == subscription_id), {})
        record = dict(id=subscription_id or uuid.uuid4().hex, name=name.strip(),
                      partner=partner.strip(), amount=amount, day=day,
                      method=method.strip(), start=start.isoformat(), enabled=enabled,
                      kind=kind, category=category, interval_months=interval_months,
                      payment_count=payment_count,
                      skip_through=existing.get('skip_through', ''))
        return record

    def save_subscription(self, *args, **kwargs):
        record = self.prepare_subscription(*args, **kwargs)
        previous = self.subscriptions[:]
        self.subscriptions = [s for s in previous if s.get('id') != record['id']] + [record]
        try:
            self.save_settings()
        except Exception:
            self.subscriptions = previous
            raise
        self.last_subscription_check = None
        return record

    def generate_due_subscriptions(self, today=None):
        """支払日到来分を1回だけ追加。削除した自動明細は再生成しない。"""
        today = today or datetime.date.today()
        self.last_subscription_check = None
        paused = []
        due_rows = {}
        columns = DefaultColumns.ITEMS + self.custom_columns
        for raw_subscription in self.subscriptions:
            subscription = self.recurring_payment_values(raw_subscription)
            if not subscription['enabled']:
                if subscription['skip_through'] < today.isoformat():
                    paused.append((raw_subscription, subscription['skip_through']))
                continue
            category = subscription['category']
            if category not in columns:
                category = self.RECURRING_DEFAULT_CATEGORIES.get(subscription['kind'], 'サブスク')
            column = columns.index(category)
            for number, due, occurrence in self.pending_schedule(subscription, datetime.date.min, today):
                key = f"{due.year}-{due.month}-{due.day}-{column}"
                memo = subscription['name']
                if subscription['payment_count']:
                    memo += f" ({number}/{subscription['payment_count']}回)"
                row = normalize([subscription['partner'], subscription['amount'], memo,
                                 "0", subscription['method'], PENDING, occurrence])
                due_rows[occurrence] = (key, row)

        # 毎分の確認で対象がなければ、過去の家計明細には触れない。
        if not due_rows and not paused:
            self.last_subscription_check = today
            return 0

        changes = {}
        generated = 0
        if due_rows:
            # 月ファイル保存後に中断した場合や、CSVから既に取り込んだ明細も重複させない。
            existing = self.automatic_ids()
            for occurrence, (key, row) in due_rows.items():
                if occurrence in existing:
                    continue
                if key not in changes:
                    changes[key] = list(self.get_transaction_data(key))
                changes[key].append(row)
                generated += 1

        for item, _ in paused:
            item['skip_through'] = today.isoformat()
        self.subscription_runs.update(due_rows)
        try:
            if changes:
                self.apply_transaction_changes(changes, save_settings=True)
            else:
                self.save_settings()
        except Exception:
            self.subscription_runs.difference_update(due_rows)
            for item, previous in paused:
                item['skip_through'] = previous
            raise
        self.last_subscription_check = today
        return generated

    def _read_csv(self, file_path, start, end, column_count, *, columns=None):
        """CSVを検証し、指定期間内の明細を内部形式で返す。"""
        imported = {}
        row_count = 0
        with open(file_path, "r", encoding="utf-8-sig", newline="") as file:
            reader = csv.DictReader(file, strict=True)
            if not reader.fieldnames or not CSV_REQUIRED_COLUMNS.issubset(reader.fieldnames):
                missing = "、".join(sorted(
                    CSV_REQUIRED_COLUMNS - set(reader.fieldnames or [])))
                raise ValueError(f"CSVの必須列がありません: {missing}")
            if len(set(reader.fieldnames)) != len(reader.fieldnames):
                raise ValueError('CSVの列名が重複しています。')

            for line_number, row in enumerate(reader, start=2):
                try:
                    year = int(row["年"])
                    month = int(row["月"])
                    day = int(row["日"])
                    col_index = int(row["列番号"])
                except (TypeError, ValueError):
                    raise ValueError(f"{line_number}行目: 年・月・日・列番号は数値で指定してください。")

                if not start <= (year, month) <= end:
                    continue
                if None in row or None in row.values():
                    raise ValueError(f"{line_number}行目: CSVの列数が見出しと一致しません。")
                if not row['金額'].strip():
                    raise ValueError(f"{line_number}行目: 金額を指定してください。")
                if not 1 <= month <= 12:
                    raise ValueError(f"{line_number}行目: 月は1～12で指定してください。")
                if day == 0:
                    if col_index != DefaultColumns.INCOME_COLUMN_INDEX:
                        raise ValueError(
                            f"{line_number}行目: 収入データの列番号は"
                            f"{DefaultColumns.INCOME_COLUMN_INDEX}です。")
                else:
                    try:
                        datetime.date(year, month, day)
                    except ValueError:
                        raise ValueError(f"{line_number}行目: 存在しない日付です。")
                    if not 1 <= col_index < column_count:
                        raise ValueError(f"{line_number}行目: 列番号{col_index}は現在の項目に存在しません。")

                if columns is not None and row.get('項目', '').strip():
                    actual = csv_unescape(row['項目']).strip()
                    expected = '収入' if day == 0 else columns[col_index]
                    if actual != expected:
                        raise ValueError(
                            f'{line_number}行目: CSVの項目「{actual}」と列番号{col_index}の分類「{expected}」が'
                            '一致しません。誤った分類への登録を防ぐため、CSVの項目と列番号を確認してください。')
                key = f"{year}-{month}-{day}-{col_index}"
                try:
                    imported.setdefault(key, []).append(validate([
                        csv_unescape(row.get("支払先", "")), row.get("金額", ""),
                        csv_unescape(row.get("メモ", "")), row.get("ポイント", ""),
                        csv_unescape(row.get("支払方法", "")),
                        row.get("状態", "") or "", csv_unescape(row.get("自動登録ID", "")),
                        row.get("受取日", "") or ""
                    ]))
                except ValueError as error:
                    raise ValueError(f"{line_number}行目: {error}") from error
                row_count += 1
        return imported, row_count

    def import_csv(self, file_path, start, end, mode, column_count, preview_only=False):
        """
        CSVを指定期間に追加または上書きする。

        replaceは指定期間全体をCSVに含まれる取引で置き換える。
        """
        if mode not in ("append", "replace"):
            raise ValueError("インポート方式が不正です。")
        imported, row_count = self.preview_csv(file_path, start, end, column_count)
        if preview_only:
            return imported
        return self.apply_csv_import(imported, row_count, start, end, mode)

    def preview_csv(self, file_path, start, end, column_count, *, columns=None):
        """CSVを検証して (取り込み予定の明細, 件数) を返す。保存はしない。"""
        return self._read_csv(file_path, start, end, column_count, columns=columns)

    def is_closed(self, year, month):
        return f'{year:04d}-{month:02d}' in self.closed_months

    def set_month_closed(self, year, month, closed):
        """締めた月は、解除するまで自動登録を含めて書き換えない。"""
        datetime.date(year, month, 1)
        if self.is_closed(year, month) == closed:
            return
        key = f'{year:04d}-{month:02d}'
        previous = self.closed_months.copy()
        if closed:
            self.ensure_writable([(year, month)])
            self.closed_months[key] = datetime.date.today().isoformat()
        else:
            del self.closed_months[key]
        try:
            self.save_settings()
        except OSError:
            self.closed_months = previous
            raise
        if not closed:
            self.last_subscription_check = None

    def ensure_writable(self, months, *, include_closed=False):
        """複数月の処理では、保護中の月があれば何も変更する前に中止する。"""
        for year, month in sorted(months):
            if (year, month) in self.unreadable_months:
                raise self._protected_month_error(year, month)
            if not include_closed and self.is_closed(year, month):
                raise DataFileError(f'{year}年{month}月は締め済みです。変更するには対象月を表示し、'
                                    '「集計・分析」→「月締め・解除」から締めを解除してください。')

    def apply_csv_import(self, imported, row_count, start, end, mode):
        """preview_csvの結果を指定期間へ追加または上書きする。"""
        if mode not in ("append", "replace"):
            raise ValueError("インポート方式が不正です。")
        affected_months = set(self._iter_months(start, end)) if mode == "replace" else {
            self._parse_key(key)[:2] for key in imported
        }
        self.ensure_writable(affected_months)
        if not row_count or not any(imported.values()):
            if mode == "replace":
                raise ValueError('取り込み対象が0件のため、上書きできません。')
            return 0
        self.snapshot('CSV取り込みの直前')
        previous_data = self.data
        imported = copy.deepcopy(imported)
        if mode == 'append':
            # 再取込も別の買い物として照合できるよう、既存レシートと衝突するIDだけ振り直す。
            receipt_ids = {row[6] for rows in imported.values() for row in rows
                           if len(row) > 6 and str(row[6]).startswith(RECEIPT_PREFIX)}
            ids = receipt_ids & self.automatic_ids() if receipt_ids else set()
            remap = {}
            for rows in imported.values():
                for row in rows:
                    if len(row) > 6 and row[6] in ids:
                        if row[6] not in remap:
                            remap[row[6]] = RECEIPT_PREFIX + uuid.uuid4().hex
                        row[6] = remap[row[6]]
            # 既存の行を直接書き換えず、追加するセルだけ新しいリストにする。
            self.data = previous_data.copy()
        if mode == "replace":
            self.data = {
                key: value for key, value in self.data.items()
                if not ((parsed := self._parse_key(key)) and start <= parsed[:2] <= end)
            }

        for key, rows in imported.items():
            if mode == "append" and key in self.data:
                self.data[key] = self.data[key] + rows
            else:
                self.data[key] = rows

        saved = []
        try:
            self._save_complete_months(affected_months, saved=saved)
        except Exception as error:
            self.data = previous_data
            failures = []
            for year, month in saved:
                try:
                    self._save_complete_month(year, month)
                except Exception as restore_error:
                    failures.append(f'{year}年{month}月: {restore_error}')
            if failures:
                raise OSError('取り込みに失敗し、一部の月を元に戻せませんでした。'
                              '「CSV取り込みの直前」の復元ポイントを確認してください。\n'
                              + '\n'.join(failures)) from error
            raise
        return row_count

    @staticmethod
    def _iter_months(start, end):
        """開始年月から終了年月までを列挙する。"""
        year, month = start
        while (year, month) <= end:
            yield year, month
            month += 1
            if month == 13:
                year += 1
                month = 1

    def _save_complete_months(self, periods, *, saved=None):
        if not periods:
            return
        grouped = self._cells_by_month(periods)
        for period in sorted(periods):
            self._save_complete_month(*period, cells=grouped.get(period, ()))
            if saved is not None:
                saved.append(period)

    def _save_complete_month(self, year, month, *, cells=None):
        """明細がなくなった月も、空の月として書き戻す。"""
        if cells is None:
            period = year, month
            cells = self._cells_by_month({period}).get(period, ())
        self._save_month_data(year, month, self._month_records(cells), replace=True)
