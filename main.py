import sys
import os
import re
import json
import datetime
import urllib.request
import pandas as pd
from pathlib import Path

from PySide6.QtWidgets import (QApplication, QMainWindow, QVBoxLayout, QHBoxLayout, QWidget,
                             QPushButton, QLabel, QFileDialog, QFrame, QSplitter, QLineEdit,
                             QTextEdit, QGraphicsOpacityEffect, QSizePolicy, 
                             QTableWidget, QTableWidgetItem, QHeaderView,
                             QListWidget, QListWidgetItem, QCheckBox, QMenu, QStyledItemDelegate)
from PySide6.QtCore import Qt, QThread, Signal, QPropertyAnimation, QEasingCurve, QParallelAnimationGroup, QRect
from PySide6.QtGui import QFont, QDragEnterEvent, QDropEvent, QIcon, QPixmap, QPainter, QColor
from PySide6.QtSvg import QSvgRenderer

__app_name__ = "QJsonExcel"
__version__ = "1.0.1"
__author__ = "QwejayHuang"
__license__ = "Apache-2.0"
__description__ = "一款JSON数据提取与表格转换工具"

DEFAULT_ALIASES = {
    'id': 'ID',
    'name': '名称',
    'username': '用户名',
    'realname': '姓名',
    'email': '邮箱',
    'phone': '手机号',
    'mobile': '手机号',
    'address': '地址',
    'title': '标题/职位',
    'description': '描述/备注',
    'status': '状态',
    'type': '类型',
    'created_at': '创建时间',
    'updated_at': '更新时间',
    'create_time': '创建时间',
    'update_time': '更新时间'
}

def safe_str(val) -> str:
    if val is None:
        return ""
    if isinstance(val, list):
        return ", ".join(safe_str(x) for x in val if x is not None)
    if isinstance(val, dict):
        return json.dumps(val, ensure_ascii=False)
    return str(val).strip()

def format_cell_value(val) -> str:
    """自动识别 10 位/13 位 Unix 时间戳并转换为标准日期时间格式"""
    if val is None:
        return ""
    if isinstance(val, (int, float)):
        if 1000000000000 <= val <= 2500000000000:
            try:
                dt = datetime.datetime.fromtimestamp(val / 1000.0)
                return dt.strftime('%Y-%m-%d %H:%M:%S')
            except Exception:
                pass
        elif 1000000000 <= val <= 2500000000:
            try:
                dt = datetime.datetime.fromtimestamp(val)
                return dt.strftime('%Y-%m-%d %H:%M:%S')
            except Exception:
                pass
    return safe_str(val)

def is_valid_cell_value(val) -> bool:
    if val is None:
        return False
    s = safe_str(val).lower()
    if not s or s in ('null', 'none', 'undefined', 'nan', '[]', '{}', '""'):
        return False
    if s.startswith('<') and '>' in s and ('onclick=' in s or 'class=' in s):
        return False
    return True

def read_file_safely(file_path: str) -> str:
    encodings = ['utf-8-sig', 'utf-8', 'gbk', 'gb18030', 'ansi', 'latin1']
    for enc in encodings:
        try:
            with open(file_path, 'r', encoding=enc, errors='replace') as f:
                return f.read()
        except Exception:
            continue
    raise ValueError("无法识别该文件的字符编码")

def fetch_url_safely(url: str) -> str:
    req = urllib.request.Request(
        url,
        headers={'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'}
    )
    with urllib.request.urlopen(req, timeout=12) as response:
        raw = response.read()
        return raw.decode('utf-8-sig', errors='replace')

# ==========================================
# 复合数据输入组件
# ==========================================
class CompactUnifiedInputBox(QTextEdit):
    fileDropped = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setStyleSheet("""
            QTextEdit {
                border: 1.5px dashed #cbd5e1;
                border-radius: 8px;
                background-color: #f8fafc;
                font-family: Consolas, "Segoe UI", monospace;
                font-size: 11px;
                color: #0f172a;
                padding: 6px;
            }
            QTextEdit:focus {
                border: 1.5px solid #2563eb;
                background-color: #ffffff;
            }
        """)

    def paintEvent(self, event):
        super().paintEvent(event)
        if not self.toPlainText():
            painter = QPainter(self.viewport())
            painter.setRenderHint(QPainter.RenderHint.Antialiasing)
            painter.setPen(QColor("#94a3b8"))

            font = QFont(self.font())
            font.setPointSize(10)
            font.setBold(False)
            painter.setFont(font)

            text = "拖放 JSON / TXT 文件至此\n或直接粘贴 JSON 字符串 / API 链接"
            painter.drawText(self.viewport().rect(), Qt.AlignmentFlag.AlignCenter, text)
            painter.end()

    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls() or event.mimeData().hasText():
            event.acceptProposedAction()
            self.setStyleSheet("QTextEdit { border: 1.5px dashed #2563eb; background-color: #eff6ff; }")

    def dragLeaveEvent(self, event):
        self.setStyleSheet("QTextEdit { border: 1.5px dashed #cbd5e1; background-color: #f8fafc; }")

    def dropEvent(self, event: QDropEvent):
        self.dragLeaveEvent(event)
        urls = event.mimeData().urls()
        if urls:
            file_path = urls[0].toLocalFile()
            if file_path:
                self.fileDropped.emit(file_path)
        elif event.mimeData().hasText():
            text = event.mimeData().text()
            self.setText(text)

# ==========================================
# 表头原位内联编辑器
# ==========================================
class EditableHeaderView(QHeaderView):
    headerRenamed = Signal(int, str)

    def __init__(self, orientation, parent=None):
        super().__init__(orientation, parent)
        self.line_edit = QLineEdit(self.viewport())
        self.line_edit.hide()
        self.line_edit.editingFinished.connect(self.finish_editing)
        self.current_logical_index = -1
        self.sectionDoubleClicked.connect(self.start_editing)

    def start_editing(self, logicalIndex):
        self.current_logical_index = logicalIndex
        pos = self.sectionViewportPosition(logicalIndex)
        size = self.sectionSize(logicalIndex)
        height = self.height()

        current_text = self.model().headerData(logicalIndex, Qt.Orientation.Horizontal, Qt.ItemDataRole.DisplayRole)

        self.line_edit.setGeometry(pos, 0, size, height)
        self.line_edit.setText(str(current_text or ""))
        self.line_edit.setStyleSheet("""
            QLineEdit {
                background-color: #ffffff;
                color: #0f172a;
                border: 2px solid #2563eb;
                border-radius: 0px;
                padding: 0px 6px;
                margin: 0px;
                font-size: 12px;
                font-weight: bold;
            }
        """)
        self.line_edit.show()
        self.line_edit.setFocus()
        self.line_edit.selectAll()

    def finish_editing(self):
        if self.line_edit.isVisible() and self.current_logical_index != -1:
            new_text = self.line_edit.text().strip()
            self.line_edit.hide()
            if new_text:
                self.headerRenamed.emit(self.current_logical_index, new_text)
            self.current_logical_index = -1

# ==========================================
# 单元格内联编辑器 (100% 满格)
# ==========================================
class ComfortableTableItemDelegate(QStyledItemDelegate):
    def createEditor(self, parent, option, index):
        editor = QLineEdit(parent)
        editor.setStyleSheet("""
            QLineEdit {
                background-color: #ffffff;
                color: #0f172a;
                border: 2px solid #2563eb;
                border-radius: 0px;
                padding: 0px 6px;
                margin: 0px;
                font-size: 13px;
                font-family: Segoe UI, "Microsoft YaHei", sans-serif;
                selection-background-color: #2563eb;
                selection-color: #ffffff;
            }
        """)
        return editor

    def updateEditorGeometry(self, editor, option, index):
        editor.setGeometry(option.rect)

MATERIAL_ICONS = {
    'export': 'M19 9h-4V3H9v6H5l7 7 7-7zM5 18v2h14v-2H5z',
    'refresh': 'M17.65,6.35C16.2,4.9,14.21,4,12,4c-4.42,0-7.99,3.58-7.99,8s3.57,8,7.99,8c3.73,0,6.84-2.55,7.73-6h-2.08 c-0.82,2.33-3.04,4-5.65,4c-3.31,0-6-2.69-6-6s2.69-6,6-6c1.66,0,3.14,0.69,4.22,1.78L13,11h7V4L17.65,6.35z',
    'file_json': 'M14 2H6c-1.1 0-1.99.9-1.99 2L4 20c0 1.1.89 2 1.99 2H18c1.1 0 2-.9 2-2V8l-6-6zm2 16H8v-2h8v2zm0-4H8v-2h8v2zm-3-5V3.5L18.5 9H13z',
    'code': 'M9.4 16.6L4.8 12l4.6-4.6L8 6l-6 6 6 6 1.4-1.4zm5.2 0l4.6-4.6-4.6-4.6L16 6l6 6-6 6-1.4-1.4z'
}

def get_svg_icon(name, color="#5F6368", size=24):
    path_data = MATERIAL_ICONS.get(name, "")
    svg_str = f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24"><path fill="{color}" d="{path_data}"/></svg>'
    renderer = QSvgRenderer()
    renderer.load(svg_str.encode('utf-8'))
    
    render_size = max(size * 4, 128)
    pixmap = QPixmap(render_size, render_size)
    pixmap.fill(Qt.GlobalColor.transparent)
    
    painter = QPainter(pixmap)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
    renderer.render(painter)
    painter.end()
    return QIcon(pixmap)

class AnimatedButton(QPushButton):
    def __init__(self, text="", parent=None):
        super().__init__(text, parent)
        self.opacity_effect = QGraphicsOpacityEffect(self)
        self.setGraphicsEffect(self.opacity_effect)
        self.opacity_effect.setOpacity(1.0)
        
        self.animation_group = QParallelAnimationGroup()
        self.pos_anim = QPropertyAnimation(self, b"geometry")
        self.pos_anim.setDuration(150)
        self.pos_anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        
        self.op_anim = QPropertyAnimation(self.opacity_effect, b"opacity")
        self.op_anim.setDuration(200)
        self.op_anim.setEasingCurve(QEasingCurve.Type.InOutCubic)
        self.is_hovered = False

    def enterEvent(self, event):
        if not self.is_hovered and self.isEnabled():
            self.is_hovered = True
            geom = self.geometry()
            self.pos_anim.setStartValue(geom)
            self.pos_anim.setEndValue(geom.adjusted(0, -2, 0, -2))
            self.op_anim.setStartValue(1.0)
            self.op_anim.setEndValue(0.85)
            self.animation_group.start()
        super().enterEvent(event)

    def leaveEvent(self, event):
        if self.is_hovered and self.isEnabled():
            self.is_hovered = False
            geom = self.geometry()
            self.pos_anim.setStartValue(geom)
            self.pos_anim.setEndValue(geom.adjusted(0, 2, 0, 2))
            self.op_anim.setStartValue(0.85)
            self.op_anim.setEndValue(1.0)
            self.animation_group.start()
        super().leaveEvent(event)

# ==========================================
# 异步后台处理与数据导出线程
# ==========================================
class DataProcessorThread(QThread):
    parse_finished = Signal(bool, list, list, str)
    export_finished = Signal(bool, str)

    def __init__(self, mode="parse", json_content="", export_path="", records=None, selected_fields=None, column_mapping=None, deduct_dup=False, export_format="excel"):
        super().__init__()
        self.mode = mode
        self.json_content = json_content
        self.export_path = export_path
        self.records = records or []
        self.selected_fields = selected_fields or []
        self.column_mapping = column_mapping or {}
        self.deduct_dup = deduct_dup
        self.export_format = export_format

    def run(self):
        if self.mode == "parse":
            try:
                data = json.loads(self.json_content)
                records = []
                all_fields_order = []

                def traverse(curr, parent_ctx=None):
                    if parent_ctx is None:
                        parent_ctx = {}

                    if isinstance(curr, dict):
                        curr_ctx = {
                            k: v for k, v in curr.items()
                            if not isinstance(v, (dict, list)) and is_valid_cell_value(v)
                        }
                        merged_ctx = {**parent_ctx, **curr_ctx}

                        child_lists = [v for v in curr.values() if isinstance(v, list) and len(v) > 0]
                        child_dicts = [v for v in curr.values() if isinstance(v, dict)]

                        if not child_lists and not child_dicts:
                            full_record = {**merged_ctx, **curr}
                            records.append(full_record)
                            for k in full_record.keys():
                                if k not in all_fields_order:
                                    all_fields_order.append(k)
                        else:
                            for v in curr.values():
                                if isinstance(v, (dict, list)):
                                    traverse(v, merged_ctx)

                    elif isinstance(curr, list):
                        for item in curr:
                            traverse(item, parent_ctx)

                traverse(data)

                field_metas = self.analyze_fields_precision(records, all_fields_order)
                self.parse_finished.emit(True, records, field_metas, f"解析完成：提取 {len(records)} 条记录，共 {len(all_fields_order)} 个字段")
            except Exception as e:
                self.parse_finished.emit(False, [], [], f"JSON 解析失败: {str(e)}")

        elif self.mode == "export":
            try:
                export_data = []
                for rec in self.records:
                    row = {}
                    for field in self.selected_fields:
                        col_header = self.column_mapping.get(field, field)
                        row[col_header] = format_cell_value(rec.get(field))
                    export_data.append(row)

                df = pd.DataFrame(export_data)

                if self.deduct_dup:
                    df.drop_duplicates(inplace=True)

                if self.export_format == "json" or self.export_path.lower().endswith('.json'):
                    clean_json = df.to_dict(orient='records')
                    Path(self.export_path).write_text(json.dumps(clean_json, ensure_ascii=False, indent=2), encoding='utf-8')
                elif self.export_format == "csv" or self.export_path.lower().endswith('.csv'):
                    df.to_csv(self.export_path, index=False, encoding='utf-8-sig')
                else:
                    with pd.ExcelWriter(self.export_path, engine='openpyxl') as writer:
                        df.to_excel(writer, index=False, sheet_name='Sheet1')
                        worksheet = writer.sheets['Sheet1']
                        
                        for col_idx, col_name in enumerate(df.columns, 1):
                            max_len = max(
                                df[col_name].astype(str).map(len).max(),
                                len(str(col_name))
                            )
                            try:
                                from openpyxl.utils import get_column_letter
                                col_letter = get_column_letter(col_idx)
                                worksheet.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 50)
                            except Exception:
                                pass

                self.export_finished.emit(True, f"导出成功：已保存至 {self.export_path}")
            except ModuleNotFoundError:
                self.export_finished.emit(False, "导出失败：缺少 openpyxl 依赖包")
            except Exception as e:
                self.export_finished.emit(False, f"导出失败: {str(e)}")

    def analyze_fields_precision(self, records, all_fields):
        total = len(records)
        field_metas = []

        NOISE_PATTERN = re.compile(
            r'^(.*password.*|.*pwd.*|.*token.*|.*secret.*|.*hash.*|.*salt.*|'
            r'.*signature.*|.*_v$|__v|.*_nonce.*|.*session_id.*)$', re.IGNORECASE
        )

        for field in all_fields:
            valid_vals = []
            for r in records:
                v = r.get(field)
                if is_valid_cell_value(v):
                    valid_vals.append(safe_str(v))

            valid_count = len(valid_vals)
            fill_rate = (valid_count / total) if total > 0 else 0.0
            
            is_empty = (valid_count == 0)
            is_noise = bool(NOISE_PATTERN.search(field))

            field_metas.append({
                'name': field,
                'fill_rate': fill_rate,
                'valid_count': valid_count,
                'is_empty': is_empty,
                'is_noise': is_noise
            })

        return field_metas

# ==========================================
# 主界面
# ==========================================
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.all_records = []
        self.field_metas = []
        self.column_mapping = DEFAULT_ALIASES.copy()
        self.worker = None
        self.export_worker = None
        self._is_fetching_url = False
        self.init_style()
        self.init_ui()

    def init_style(self):
        self.setWindowTitle(f"{__app_name__} v{__version__} - {__description__}")
        self.setMinimumSize(1080, 720)
        self.resize(1180, 760)

        self.setStyleSheet("""
            QMainWindow { background-color: #f8fafc; }
            QLineEdit { border: 1px solid #cbd5e1; border-radius: 6px; padding: 4px 8px; font-size: 12px; background-color: #ffffff; }
            QLineEdit:focus { border-color: #2563eb; }

            QSplitter::handle { background-color: #e2e8f0; }
            QSplitter::handle:hover { background-color: #2563eb; }
            QSplitter::handle:vertical { height: 6px; }
            QSplitter::handle:horizontal { width: 6px; }

            QListWidget { 
                border: 1px solid #e2e8f0; border-radius: 8px; background-color: #ffffff; font-size: 12px; outline: none; 
                selection-background-color: #2563eb; selection-color: #ffffff;
            }
            QListWidget::item { padding: 5px 8px; border-bottom: 1px solid #f8fafc; color: #1e293b; }
            QListWidget::item:hover { background-color: #f1f5f9; color: #0f172a; }
            QListWidget::item:selected { background-color: #2563eb; color: #ffffff !important; font-weight: 600; }

            QTableWidget { 
                border: 1px solid #e2e8f0; border-radius: 8px; background-color: #ffffff; outline: none; font-size: 12px; gridline-color: #f1f5f9; 
                selection-background-color: #2563eb; selection-color: #ffffff;
            }
            QTableWidget::item { padding: 6px 12px; color: #1e293b; border-bottom: 1px solid #f1f5f9; }
            QTableWidget::item:selected { background-color: #2563eb; color: #ffffff !important; font-weight: 600; }
            
            QHeaderView::section { 
                background-color: #f1f5f9; color: #334155; font-size: 12px; font-weight: 700; padding: 8px; 
                border: none; border-bottom: 1px solid #e2e8f0; border-right: 1px solid #e2e8f0; 
            }
            QHeaderView::section:hover { background-color: #eff6ff; color: #2563eb; }
            
            QCheckBox { font-size: 12px; font-weight: 600; color: #1e293b; spacing: 6px; }
            QCheckBox::indicator { width: 15px; height: 16px; border: 1px solid #cbd5e1; border-radius: 4px; background: #ffffff; }
            QCheckBox::indicator:checked { background: #2563eb; border-color: #2563eb; }

            QStatusBar { background-color: #ffffff; color: #64748b; font-size: 12px; border-top: 1px solid #e2e8f0; }
        """)

        self.primary_btn_style = """
            QPushButton { background-color: #2563eb; color: white; border: none; border-radius: 8px; font-size: 14px; font-weight: bold; }
            QPushButton:hover { background-color: #1d4ed8; } QPushButton:pressed { background-color: #1e40af; }
            QPushButton:disabled { background-color: #cbd5e1; color: #94a3b8; }
        """
        self.sub_btn_style = """
            QPushButton { background-color: #ffffff; color: #475569; border: 1px solid #cbd5e1; border-radius: 6px; font-size: 11px; padding: 4px 8px; font-weight: 600; }
            QPushButton:hover { background-color: #f1f5f9; color: #1e293b; border-color: #94a3b8; }
        """
        self.icon_btn_style = """
            QPushButton { background-color: #ffffff; border: 1px solid #cbd5e1; border-radius: 8px; }
            QPushButton:hover { background-color: #f1f5f9; } QPushButton:pressed { background-color: #e2e8f0; }
        """

    def init_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        main_layout = QVBoxLayout(central)
        main_layout.setContentsMargins(16, 16, 16, 12)
        main_layout.setSpacing(10)

        main_vsplitter = QSplitter(Qt.Orientation.Vertical)

        # 1. 数据源输入区 (全宽)
        top_card = QWidget()
        top_card.setStyleSheet("background: #ffffff; border: 1px solid #e2e8f0; border-radius: 8px;")
        top_card_lay = QVBoxLayout(top_card)
        top_card_lay.setContentsMargins(10, 10, 10, 10)
        top_card_lay.setSpacing(6)

        input_head = QHBoxLayout()
        input_lbl = QLabel("数据源 (Data Source)")
        input_lbl.setStyleSheet("font-size: 12px; font-weight: 800; color: #1e293b; border: none;")
        input_head.addWidget(input_lbl)
        input_head.addStretch()

        btn_browse = QPushButton("打开文件...")
        btn_browse.setStyleSheet(self.sub_btn_style)
        btn_browse.clicked.connect(self.browse_local_file)
        
        btn_beautify = QPushButton("格式化 JSON")
        btn_beautify.setStyleSheet(self.sub_btn_style)
        btn_beautify.clicked.connect(self.beautify_json_text)

        btn_clear = QPushButton("清空")
        btn_clear.setStyleSheet(self.sub_btn_style)
        btn_clear.clicked.connect(self.reset_all)

        input_head.addWidget(btn_browse)
        input_head.addWidget(btn_beautify)
        input_head.addWidget(btn_clear)
        top_card_lay.addLayout(input_head)

        self.unified_box = CompactUnifiedInputBox()
        self.unified_box.fileDropped.connect(self.load_from_file)
        self.unified_box.textChanged.connect(self.on_text_input)
        top_card_lay.addWidget(self.unified_box)

        main_vsplitter.addWidget(top_card)

        # 2. 交互与预览工作区 (水平分割条)
        bottom_hsplitter = QSplitter(Qt.Orientation.Horizontal)

        # 2.1 字段管理
        schema_card = QWidget()
        schema_card.setStyleSheet("background: #ffffff; border: 1px solid #e2e8f0; border-radius: 8px;")
        schema_lay = QVBoxLayout(schema_card)
        schema_lay.setContentsMargins(10, 10, 10, 10)
        schema_lay.setSpacing(8)

        field_title_lay = QHBoxLayout()
        self.field_count_lbl = QLabel("字段配置 (Schema)")
        self.field_count_lbl.setStyleSheet("font-size: 12px; font-weight: 800; color: #1e293b; border: none;")
        field_title_lay.addWidget(self.field_count_lbl)
        field_title_lay.addStretch()

        btn_select_all = QPushButton("全选")
        btn_select_all.setStyleSheet(self.sub_btn_style)
        btn_select_all.clicked.connect(self.select_all_fields)

        btn_clear_all = QPushButton("清空")
        btn_clear_all.setStyleSheet(self.sub_btn_style)
        btn_clear_all.clicked.connect(self.clear_all_fields)

        field_title_lay.addWidget(btn_select_all)
        field_title_lay.addWidget(btn_clear_all)
        schema_lay.addLayout(field_title_lay)

        self.hide_empty_check = QCheckBox("隐藏全空列")
        self.hide_empty_check.setChecked(True)
        self.hide_empty_check.toggled.connect(self.update_field_states)
        schema_lay.addWidget(self.hide_empty_check)

        self.smart_noise_check = QCheckBox("过滤系统冗余字段")
        self.smart_noise_check.setChecked(True)
        self.smart_noise_check.toggled.connect(self.update_field_states)
        schema_lay.addWidget(self.smart_noise_check)

        self.deduct_dup_check = QCheckBox("行数据去重")
        self.deduct_dup_check.setChecked(False)
        schema_lay.addWidget(self.deduct_dup_check)

        self.field_search_edit = QLineEdit()
        self.field_search_edit.setPlaceholderText("搜索字段...")
        self.field_search_edit.textChanged.connect(self.filter_field_list_by_text)
        schema_lay.addWidget(self.field_search_edit)

        self.field_list_widget = QListWidget()
        self.field_list_widget.itemChanged.connect(self.on_field_item_changed)
        schema_lay.addWidget(self.field_list_widget)

        schema_card.setMinimumWidth(280)
        bottom_hsplitter.addWidget(schema_card)

        # 2.2 数据预览表格
        table_card = QWidget()
        table_card.setStyleSheet("background: #ffffff; border: 1px solid #e2e8f0; border-radius: 8px;")
        right_layout = QVBoxLayout(table_card)
        right_layout.setContentsMargins(10, 10, 10, 10)
        right_layout.setSpacing(8)

        table_head_lay = QHBoxLayout()
        self.table_lbl = QLabel("数据预览 (Preview)")
        self.table_lbl.setStyleSheet("font-size: 13px; font-weight: 800; color: #1e293b; border: none;")
        table_head_lay.addWidget(self.table_lbl)
        table_head_lay.addStretch()

        self.table_search_edit = QLineEdit()
        self.table_search_edit.setFixedWidth(200)
        self.table_search_edit.setPlaceholderText("搜索预览数据...")
        self.table_search_edit.textChanged.connect(self.filter_table_rows_by_text)
        table_head_lay.addWidget(self.table_search_edit)

        right_layout.addLayout(table_head_lay)

        self.table = QTableWidget()
        self.custom_header = EditableHeaderView(Qt.Orientation.Horizontal, self.table)
        self.custom_header.headerRenamed.connect(self.on_header_renamed_inline)
        self.table.setHorizontalHeader(self.custom_header)
        self.table.setItemDelegate(ComfortableTableItemDelegate(self.table))
        self.table.verticalHeader().setDefaultSectionSize(36)

        self.table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self.show_table_context_menu)
        right_layout.addWidget(self.table)

        bottom_hsplitter.addWidget(table_card)
        bottom_hsplitter.setStretchFactor(0, 0)
        bottom_hsplitter.setStretchFactor(1, 1)

        main_vsplitter.addWidget(bottom_hsplitter)

        main_vsplitter.setStretchFactor(0, 1)
        main_vsplitter.setStretchFactor(1, 3)
        main_vsplitter.setSizes([200, 500])

        main_layout.addWidget(main_vsplitter, stretch=1)

        # 3. 底部动作区
        btn_layout = QHBoxLayout()
        btn_layout.setSpacing(12)

        self.btn_reset = AnimatedButton("")
        self.btn_reset.setFixedSize(44, 44)
        self.btn_reset.setIcon(get_svg_icon('refresh', "#475569"))
        self.btn_reset.setToolTip("重置工作区")
        self.btn_reset.setStyleSheet(self.icon_btn_style)
        self.btn_reset.clicked.connect(self.reset_all)
        btn_layout.addWidget(self.btn_reset)

        self.btn_export = AnimatedButton("导出数据 (Export Excel / CSV / JSON)")
        self.btn_export.setFixedHeight(44)
        self.btn_export.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.btn_export.setIcon(get_svg_icon('export', "white"))
        self.btn_export.setStyleSheet(self.primary_btn_style)
        self.btn_export.setEnabled(False)
        self.btn_export.clicked.connect(self.export_excel)
        btn_layout.addWidget(self.btn_export)

        main_layout.addLayout(btn_layout)

        # 4. 状态栏与常驻右侧版权信息
        self.status_bar = self.statusBar()
        self.status_metrics_lbl = QLabel("就绪")
        self.status_bar.addWidget(self.status_metrics_lbl, 1)

        # 状态栏右侧灰色常驻版权标识
        self.copyright_lbl = QLabel("Copyright (C) 2026 QwejayHuang")
        self.copyright_lbl.setStyleSheet("color: #94a3b8; font-size: 11px; padding-right: 8px; background: transparent;")
        self.status_bar.addPermanentWidget(self.copyright_lbl)

    def set_status(self, msg: str):
        """统一的温和状态栏提示（无弹窗干扰）"""
        self.status_metrics_lbl.setText(f" {msg}")

    def browse_local_file(self):
        fp, _ = QFileDialog.getOpenFileName(self, "选择 JSON 文件", "", "JSON Files (*.json *.txt *.jsonl);;All Files (*)")
        if fp:
            self.load_from_file(fp)

    def filter_table_rows_by_text(self, text):
        query = text.strip().lower()
        for row in range(self.table.rowCount()):
            match = False
            if not query:
                match = True
            else:
                for col in range(self.table.columnCount()):
                    item = self.table.item(row, col)
                    if item and query in item.text().lower():
                        match = True
                        break
            self.table.setRowHidden(row, not match)

    def on_header_renamed_inline(self, logical_index, new_title):
        selected_fields = self.get_selected_fields()
        if logical_index < len(selected_fields):
            raw_field = selected_fields[logical_index]
            self.column_mapping[raw_field] = new_title
            self.update_table_display()
            self.set_status(f"列 [{raw_field}] 已重命名为: {new_title}")

    def beautify_json_text(self):
        content = self.unified_box.toPlainText().strip()
        if not content: return
        try:
            parsed = json.loads(content)
            formatted = json.dumps(parsed, ensure_ascii=False, indent=2)
            self.unified_box.blockSignals(True)
            self.unified_box.setText(formatted)
            self.unified_box.blockSignals(False)
            self.set_status("JSON 代码格式化完成")
        except Exception as e:
            self.set_status(f"格式化中断：非有效 JSON 格式 ({e})")

    def load_from_file(self, file_path):
        try:
            content = read_file_safely(file_path)
            self.unified_box.blockSignals(True)
            self.unified_box.setText(content)
            self.unified_box.blockSignals(False)
            self.process_json_content(content)
        except Exception as e:
            self.set_status(f"读取失败：无法读取文件 ({e})")

    def on_text_input(self):
        content = self.unified_box.toPlainText().strip()
        if not content:
            self.reset_table()
            return

        if content.startswith(('http://', 'https://')) and '\n' not in content and len(content) > 10:
            if not self._is_fetching_url:
                self._is_fetching_url = True
                try:
                    self.set_status(f"正在拉取 API 数据: {content}")
                    fetched = fetch_url_safely(content)
                    self.unified_box.blockSignals(True)
                    self.unified_box.setText(fetched)
                    self.unified_box.blockSignals(False)
                    self.process_json_content(fetched)
                except Exception as e:
                    self.set_status(f"API 数据拉取失败: {e}")
                finally:
                    self._is_fetching_url = False
            return

        self.process_json_content(content)

    def process_json_content(self, raw_json):
        if self.worker is not None and self.worker.isRunning():
            self.worker.parse_finished.disconnect()
            self.worker.quit()
            self.worker.wait(500)

        self.worker = DataProcessorThread(mode="parse", json_content=raw_json)
        self.worker.parse_finished.connect(self.on_parse_finished)
        self.worker.start()

    def on_parse_finished(self, success, records, field_metas, msg):
        if success and records:
            self.all_records = records
            self.field_metas = field_metas
            self.populate_field_checklist()
            self.update_table_display()
            self.table_lbl.setText(f"数据预览 ({msg})")
        else:
            self.reset_table()
            if not success and len(self.unified_box.toPlainText().strip()) > 10:
                self.table_lbl.setText("数据预览 (等待有效的 JSON 数据输入)")
                self.set_status("数据解析中断：JSON 语法错误或不完整")

    def populate_field_checklist(self):
        self.field_list_widget.blockSignals(True)
        self.field_list_widget.clear()

        for meta in self.field_metas:
            field = meta['name']
            alias = self.column_mapping.get(field, field)
            fill_str = f" · 充实率 {meta['fill_rate']*100:.0f}%"
            
            display_text = f"{field}{fill_str}"
            item = QListWidgetItem(display_text)
            item.setData(Qt.ItemDataRole.UserRole, field)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setCheckState(Qt.CheckState.Checked)

            item.setToolTip(f"字段名: {field}\n目标表头: {alias}\n数据充实率: {meta['fill_rate']*100:.1f}%")
            self.field_list_widget.addItem(item)

        self.field_list_widget.blockSignals(False)
        self.update_field_states()

    def update_field_states(self):
        if not self.field_metas: return
        
        hide_empty = self.hide_empty_check.isChecked()
        smart_noise = self.smart_noise_check.isChecked()

        self.field_list_widget.blockSignals(True)
        meta_dict = {m['name']: m for m in self.field_metas}

        for i in range(self.field_list_widget.count()):
            item = self.field_list_widget.item(i)
            field = item.data(Qt.ItemDataRole.UserRole)
            meta = meta_dict.get(field)
            if not meta: continue

            should_hide = False
            should_check = True

            if meta['is_empty']:
                if hide_empty:
                    should_hide = True
                    should_check = False

            if smart_noise and meta['is_noise']:
                should_check = False

            item.setCheckState(Qt.CheckState.Checked if should_check else Qt.CheckState.Unchecked)
            item.setHidden(should_hide)

        self.field_list_widget.blockSignals(False)
        self.update_table_display()

    def filter_field_list_by_text(self, text):
        query = text.strip().lower()
        hide_empty = self.hide_empty_check.isChecked()
        meta_dict = {m['name']: m for m in self.field_metas}

        for i in range(self.field_list_widget.count()):
            item = self.field_list_widget.item(i)
            field = item.data(Qt.ItemDataRole.UserRole)
            meta = meta_dict.get(field)

            match_text = query in item.text().lower()

            if hide_empty and meta and meta['is_empty']:
                item.setHidden(True)
            else:
                item.setHidden(not match_text)

    def select_all_fields(self):
        self.field_list_widget.blockSignals(True)
        for i in range(self.field_list_widget.count()):
            if not self.field_list_widget.item(i).isHidden():
                self.field_list_widget.item(i).setCheckState(Qt.CheckState.Checked)
        self.field_list_widget.blockSignals(False)
        self.update_table_display()

    def clear_all_fields(self):
        self.field_list_widget.blockSignals(True)
        for i in range(self.field_list_widget.count()):
            self.field_list_widget.item(i).setCheckState(Qt.CheckState.Unchecked)
        self.field_list_widget.blockSignals(False)
        self.update_table_display()

    def get_selected_fields(self):
        selected = []
        for i in range(self.field_list_widget.count()):
            item = self.field_list_widget.item(i)
            if item.checkState() == Qt.CheckState.Checked and not item.isHidden():
                selected.append(item.data(Qt.ItemDataRole.UserRole))
        return selected

    def on_field_item_changed(self, item):
        self.update_table_display()

    def update_field_count_badge(self):
        selected_len = len(self.get_selected_fields())
        total_len = len(self.field_metas)
        self.field_count_lbl.setText(f"字段配置 (已选 {selected_len}/{total_len})")

    def update_table_display(self):
        selected_fields = self.get_selected_fields()
        self.update_field_count_badge()

        self.btn_export.setEnabled(len(self.all_records) > 0 and len(selected_fields) > 0)

        self.table.setUpdatesEnabled(False)
        self.table.setRowCount(0)
        self.table.setColumnCount(len(selected_fields))
        
        headers = [self.column_mapping.get(f, f) for f in selected_fields]
        self.table.setHorizontalHeaderLabels(headers)

        if not selected_fields or not self.all_records:
            self.table.setUpdatesEnabled(True)
            self.set_status("就绪")
            return

        self.table.setRowCount(len(self.all_records))

        total_cells = len(self.all_records) * len(selected_fields)
        filled_cells = 0

        for row_idx, record in enumerate(self.all_records):
            for col_idx, field_name in enumerate(selected_fields):
                raw_val = record.get(field_name)
                if is_valid_cell_value(raw_val):
                    filled_cells += 1
                val = format_cell_value(raw_val)
                self.table.setItem(row_idx, col_idx, QTableWidgetItem(val))

        self.table.resizeColumnsToContents()
        for col in range(self.table.columnCount()):
            w = self.table.columnWidth(col)
            self.table.setColumnWidth(col, max(min(w + 35, 380), 130))

        self.table.setUpdatesEnabled(True)

        density = (filled_cells / total_cells * 100.0) if total_cells > 0 else 0.0
        self.set_status(
            f"记录数: {len(self.all_records)} 行  |  "
            f"导出列: {len(selected_fields)} 列  |  "
            f"数据充实率: {density:.1f}%"
        )

    def show_table_context_menu(self, pos):
        item = self.table.itemAt(pos)
        if not item: return

        menu = QMenu(self)
        act_copy_cell = menu.addAction("复制单元格")
        act_copy_row = menu.addAction("复制整行数据")
        menu.addSeparator()

        selected_rows = sorted(list(set(index.row() for index in self.table.selectedIndexes())))
        act_export_selected = menu.addAction(f"导出选中的 {len(selected_rows)} 行数据...")

        action = menu.exec(self.table.viewport().mapToGlobal(pos))
        
        if action == act_copy_cell:
            QApplication.clipboard().setText(item.text())
            self.set_status("已复制当前单元格到剪贴板")
        elif action == act_copy_row:
            row_data = [self.table.item(item.row(), col).text() for col in range(self.table.columnCount())]
            QApplication.clipboard().setText("\t".join(row_data))
            self.set_status("已复制整行数据到剪贴板")
        elif action == act_export_selected:
            selected_records = [self.all_records[r] for r in selected_rows]
            self.export_excel(custom_records=selected_records)

    def export_excel(self, custom_records=None):
        records = custom_records or self.all_records
        selected_fields = self.get_selected_fields()
        if not records or not selected_fields: return

        fp, selected_filter = QFileDialog.getSaveFileName(
            self, "导出数据文件", "QJsonExcel_Export.xlsx", 
            "Excel 工作表 (*.xlsx);;CSV 逗号分隔文本 (*.csv);;JSON 字符串 (*.json)"
        )
        if fp:
            export_fmt = "excel"
            if fp.lower().endswith('.csv'):
                export_fmt = "csv"
            elif fp.lower().endswith('.json'):
                export_fmt = "json"

            if self.export_worker is not None and self.export_worker.isRunning():
                self.export_worker.quit()
                self.export_worker.wait(500)

            self.export_worker = DataProcessorThread(
                mode="export", 
                export_path=fp, 
                records=records, 
                selected_fields=selected_fields,
                column_mapping=self.column_mapping,
                deduct_dup=self.deduct_dup_check.isChecked(),
                export_format=export_fmt
            )
            self.export_worker.export_finished.connect(self.on_export_finished)
            self.export_worker.start()
            self.set_status(f"正在导出数据至: {fp} ...")

    def on_export_finished(self, success, msg):
        # 纯静默状态栏提醒，无弹窗！
        self.set_status(msg)

    def reset_table(self):
        self.all_records = []
        self.field_metas = []
        self.field_list_widget.blockSignals(True)
        self.field_list_widget.clear()
        self.field_list_widget.blockSignals(False)
        self.update_table_display()

    def reset_all(self):
        self.unified_box.blockSignals(True)
        self.unified_box.clear()
        self.unified_box.blockSignals(False)
        self.column_mapping = DEFAULT_ALIASES.copy()
        self.reset_table()
        self.set_status("工作区已清空")

def main():
    try:
        QApplication.setHighDpiScaleFactorRoundingPolicy(Qt.HighDpiScaleFactorRoundingPolicy.PassThrough)
    except Exception:
        pass

    app = QApplication(sys.argv)
    app.setStyle("Fusion")

    font = QFont()
    font.setFamilies(["Segoe UI", "Microsoft YaHei", "PingFang SC", "sans-serif"])
    font.setPointSize(9)
    app.setFont(font)

    win = MainWindow()
    win.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()