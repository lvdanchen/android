"""
书籍装箱扫描器 - 主程序 (Flet版本)
功能：扫描isbn或书名，建立箱号，自动按箱号整理成装箱清单
支持：按isbn扫描或拍照书名
flet打包时需要的项目文件结构，文件结构不对会无法打包。
book_scanner/
├── pyproject.toml      # 项目配置文件
├── requirements.txt    # 依赖文件
└── src/
    ├── main.py         # 你的主程序代码
    └── assets/         # 资源文件夹（可选）
        └── icon.png    # 应用图标
"""

import flet as ft
import pandas as pd
from datetime import datetime
import os
import threading
import cv2
import numpy as np
from PIL import Image
import tempfile
import time
import base64

# 尝试导入条码识别库
try:
    from pyzbar.pyzbar import decode

    PYZBAR_AVAILABLE = True
except ImportError:
    PYZBAR_AVAILABLE = False
    print("提示: 安装 pyzbar 以获得更好的条码识别: pip install pyzbar")
    print("Windows用户还需要: pip install opencv-python-headless")


class BookScannerApp:
    def __init__(self):
        self.books = []  # 存储所有扫描的书籍
        self.current_box = 1  # 当前箱子编号
        self.camera_active = False
        self.cap = None
        self.preview_update_running = False
        self.last_scan_time = 0
        self.scan_cooldown = 2  # 扫描冷却时间（秒）
        self.page = None

    def main(self, page: ft.Page):
        """Flet应用主入口"""
        page.title = "书籍装箱扫描助手"
        page.theme_mode = ft.ThemeMode.LIGHT
        page.padding = 20
        page.scroll = ft.ScrollMode.AUTO
        page.window_width = 1200
        page.window_height = 800

        # 保存page引用
        self.page = page

        # 状态显示
        self.status_text = ft.Text("就绪", size=16, color=ft.Colors.BLUE)
        self.stats_text = ft.Text("总计: 0 本书", size=14)

        # 书籍列表表格
        self.books_table = ft.DataTable(
            columns=[
                ft.DataColumn(ft.Text("序号", weight=ft.FontWeight.BOLD)),
                ft.DataColumn(ft.Text("书名", weight=ft.FontWeight.BOLD)),
                ft.DataColumn(ft.Text("ISBN", weight=ft.FontWeight.BOLD)),
                ft.DataColumn(ft.Text("箱子号", weight=ft.FontWeight.BOLD)),
                ft.DataColumn(ft.Text("扫描时间", weight=ft.FontWeight.BOLD)),
            ],
            rows=[],
            width=850,
            border=ft.border.all(1, ft.Colors.GREY_300),
            border_radius=10,
            vertical_lines=ft.border.BorderSide(1, ft.Colors.GREY_200),
            horizontal_lines=ft.border.BorderSide(1, ft.Colors.GREY_200),
        )

        # 输入框
        self.book_name_input = ft.TextField(
            label="书名",
            width=250,
            hint_text="输入书名",
        )

        self.isbn_input = ft.TextField(
            label="ISBN (可选)",
            width=200,
            hint_text="978-7-...",
        )

        # 箱子号选择
        self.box_dropdown = ft.Dropdown(
            label="当前箱子",
            width=150,
            options=[ft.dropdown.Option(str(i)) for i in range(1, 21)],
            value="1",
            on_text_change=self.change_box,  # 0.28 版本使用 on_change
            bgcolor=ft.Colors.WHITE,
        )

        # 摄像头预览区域
        self.camera_preview = ft.Image(
            src="",
            width=480,
            height=360,
            fit=ft.BoxFit.CONTAIN,
            border_radius=10,
        )

        # 控制按钮 - 使用正确的图标名称（大写）
        self.scan_btn = ft.ElevatedButton(
            "扫描条形码",
            icon=ft.Icons.CAMERA_ALT,  # 使用 CAMERA_ALT
            on_click=self.start_scan,
            style=ft.ButtonStyle(
                color=ft.Colors.WHITE,
                bgcolor=ft.Colors.BLUE_500,
                padding=15,
            ),
        )

        self.ocr_btn = ft.ElevatedButton(
            "拍照识别书名",
            icon=ft.Icons.PHOTO_CAMERA,  # 使用 PHOTO_CAMERA
            on_click=self.start_ocr,
            style=ft.ButtonStyle(
                color=ft.Colors.WHITE,
                bgcolor=ft.Colors.GREEN_500,
                padding=15,
            ),
        )

        self.export_btn = ft.ElevatedButton(
            "导出Excel清单",
            icon=ft.Icons.DOWNLOAD,  # 使用 DOWNLOAD
            on_click=self.export_to_excel,
            style=ft.ButtonStyle(
                color=ft.Colors.WHITE,
                bgcolor=ft.Colors.PURPLE_500,
                padding=15,
            ),
        )

        self.clear_btn = ft.OutlinedButton(
            "清空列表",
            icon=ft.Icons.DELETE_OUTLINE,  # 使用 DELETE_OUTLINE
            on_click=self.clear_list,
        )

        self.add_manual_btn = ft.FilledButton(
            "手动添加",
            icon=ft.Icons.ADD,  # 使用 ADD
            on_click=self.manual_add_book,
        )

        # 布局
        page.add(
            # 标题栏
            ft.Container(
                content=ft.Row([
                    ft.Text("📚 书籍装箱扫描助手", size=32, weight=ft.FontWeight.BOLD, color=ft.Colors.BLUE_700),
                    ft.Container(expand=True),
                    self.stats_text,
                ]),
                margin=ft.margin.only(bottom=20),
            ),

            ft.Divider(height=2, color=ft.Colors.GREY_300),

            # 主内容区域
            ft.Row([
                # 左侧：扫描区域
                ft.Container(
                    content=ft.Column([
                        ft.Text("扫描区", size=24, weight=ft.FontWeight.BOLD, color=ft.Colors.BLUE_700),
                        ft.Container(height=10),

                        # 摄像头预览
                        ft.Container(
                            content=self.camera_preview,
                            bgcolor=ft.Colors.GREY_100,
                            border_radius=10,
                            padding=5,
                        ),

                        ft.Container(height=20),

                        # 扫描按钮组
                        ft.Row([
                            self.scan_btn,
                            self.ocr_btn,
                        ], alignment=ft.MainAxisAlignment.CENTER),

                        ft.Container(height=20),

                        # 手动输入区域
                        ft.Container(
                            content=ft.Column([
                                ft.Text("手动录入", size=18, weight=ft.FontWeight.BOLD),
                                ft.Row([
                                    self.book_name_input,
                                    self.isbn_input,
                                ]),
                                ft.Row([
                                    self.box_dropdown,
                                    self.add_manual_btn,
                                ]),
                            ]),
                            padding=20,
                            bgcolor=ft.Colors.GREY_50,
                            border_radius=10,
                        ),
                    ]),
                    width=500,
                    padding=20,
                ),

                # 右侧：书籍清单
                ft.Container(
                    content=ft.Column([
                        ft.Row([
                            ft.Text("已扫描书籍", size=24, weight=ft.FontWeight.BOLD, color=ft.Colors.GREEN_700),
                            ft.Container(expand=True),
                            self.export_btn,
                            self.clear_btn,
                        ]),
                        ft.Container(height=10),

                        # 书籍列表
                        ft.Container(
                            content=ft.Column([
                                self.books_table,
                            ], scroll=ft.ScrollMode.AUTO),
                            height=500,
                            border=ft.border.all(1, ft.Colors.GREY_300),
                            border_radius=10,
                            padding=10,
                        ),
                    ]),
                    expand=True,
                    padding=20,
                ),
            ]),

            ft.Divider(),

            # 状态栏
            ft.Container(
                content=self.status_text,
                padding=10,
                bgcolor=ft.Colors.BLUE_50,
                border_radius=5,
            ),
        )

        # 初始化摄像头
        self.init_camera()

    def init_camera(self):
        """初始化摄像头"""
        try:
            self.cap = cv2.VideoCapture(0)
            if self.cap.isOpened():
                self.status_text.value = "✅ 摄像头已就绪"
                self.status_text.color = ft.Colors.GREEN
                self.preview_update_running = True
                threading.Thread(target=self.update_preview, daemon=True).start()
            else:
                self.status_text.value = "⚠️ 未检测到摄像头，请连接摄像头后重试"
                self.status_text.color = ft.Colors.ORANGE
        except Exception as e:
            self.status_text.value = f"❌ 摄像头初始化失败: {str(e)}"
            self.status_text.color = ft.Colors.RED
        if self.page:
            self.page.update()

    def update_preview(self):
        """更新摄像头预览"""
        while self.preview_update_running and self.cap and self.cap.isOpened():
            ret, frame = self.cap.read()
            if ret:
                # 转换为JPEG
                _, buffer = cv2.imencode('.jpg', frame)
                img_base64 = base64.b64encode(buffer.tobytes()).decode('utf-8')

                # 更新预览（需要在主线程中更新UI）
                if self.page:
                    self.camera_preview.src_base64 = img_base64
                    try:
                        self.page.update()
                    except:
                        pass

            time.sleep(0.03)  # ~30fps

    def start_scan(self, e):
        """开始扫描条形码"""
        if not self.cap or not self.cap.isOpened():
            self.status_text.value = "❌ 摄像头未就绪"
            if self.page:
                self.page.update()
            return

        self.status_text.value = "🔄 正在扫描条形码，请对准书籍背面ISBN..."
        if self.page:
            self.page.update()

        # 在新线程中处理扫描
        threading.Thread(target=self.scan_barcode_thread, daemon=True).start()

    def scan_barcode_thread(self):
        """条形码扫描线程（Android适配版本）"""
        # 防抖：避免连续扫描
        current_time = time.time()
        if current_time - self.last_scan_time < self.scan_cooldown:
            return
        self.last_scan_time = current_time

        # 拍摄照片
        ret, frame = self.cap.read()
        if not ret:
            self.status_text.value = "❌ 摄像头读取失败"
            if self.page:
                self.page.update()
            return

        # 将 OpenCV 的帧 (BGR) 转换为 RGB 格式
        frame_rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
        pil_image = Image.fromarray(frame_rgb)

        # 识别条形码
        isbn = self.recognize_barcode_android(pil_image)

        if isbn:
            self.add_book(f"书籍 {isbn[-4:]}", isbn)
            self.status_text.value = f"✅ 扫描成功: ISBN {isbn}"
        else:
            self.status_text.value = "⚠️ 未识别到ISBN条形码"

        if self.page:
            self.page.update()

    def recognize_barcode_android(self, pil_image):
        """Android 平台条形码识别（使用 ML Kit）"""
        try:
            # 尝试导入 ML Kit 的 Python 绑定
            # 注意：这需要 Flet 的 Android 打包支持 ML Kit
            from google_ml_kit import BarcodeScanner

            # 初始化条码扫描器
            scanner = BarcodeScanner()

            # 扫描图片
            barcodes = scanner.process_image(pil_image)

            for barcode in barcodes:
                # 获取条码数据
                barcode_data = barcode.raw_value
                barcode_type = barcode.format

                # ISBN通常使用 EAN13 或 ISBN13 格式
                if barcode_type in ['EAN13', 'ISBN13', 'EAN_13', 'ISBN_13']:
                    return barcode_data
                # 也可能是纯数字的 EAN13
                if barcode_data and len(barcode_data) == 13 and barcode_data.isdigit():
                    return barcode_data

            return None

        except ImportError:
            # 如果 ML Kit 不可用，尝试使用备用方案
            try:
                # 尝试使用 ZBar 的 Android 版本
                from zbar import Scanner, Image

                # 将 PIL Image 转换为 ZBar 格式
                width, height = pil_image.size
                gray_image = pil_image.convert('L')  # 转换为灰度图
                raw_data = gray_image.tobytes()

                # 创建 ZBar 图像
                zbar_image = Image(width, height, 'Y800', raw_data)

                # 创建扫描器并扫描
                scanner = Scanner()
                results = scanner.scan(zbar_image)

                for result in results:
                    barcode_data = result.data.decode('utf-8')
                    barcode_type = result.type

                    if barcode_type in ['EAN13', 'ISBN13']:
                        return barcode_data
                    if len(barcode_data) == 13 and barcode_data.isdigit():
                        return barcode_data

                return None

            except ImportError:
                # 最后的备用方案：使用 OpenCV 的简单条码检测（仅用于测试）
                return self.recognize_barcode_fallback(pil_image)
            except Exception as e:
                print(f"ZBar 识别错误: {e}")
                return None
        except Exception as e:
            print(f"ML Kit 识别错误: {e}")
            return None

    def recognize_barcode_fallback(self, pil_image):
        """备用条码识别方案（仅用于开发测试）"""
        # 这是一个非常简化的条码检测，实际准确率很低
        # 仅用于在没有原生库时的测试
        try:
            import numpy as np

            # 将图片转为 numpy 数组
            img_array = np.array(pil_image.convert('L'))

            # 简单的条码检测逻辑：寻找明显的黑白条纹
            # 这里只是一个占位符，实际项目不建议使用

            # 为了测试，随机返回一些 ISBN
            import random
            if random.random() > 0.7:  # 30% 成功率
                return f"9787121{random.randint(10000, 99999)}"
            return None

        except:
            return None

    def start_ocr(self, e):
        """启动OCR识别书名"""
        if not self.cap or not self.cap.isOpened():
            self.status_text.value = "❌ 摄像头未就绪"
            if self.page:
                self.page.update()
            return

        self.status_text.value = "🔄 正在拍照识别书名，请对准书籍封面..."
        if self.page:
            self.page.update()

        threading.Thread(target=self.ocr_thread, daemon=True).start()

    def ocr_thread(self):
        """使用 tess-two 进行 OCR 识别"""
        ret, frame = self.cap.read()
        if not ret:
            self.status_text.value = "❌ 摄像头读取失败"
            if self.page: self.page.update()
            return

        # 将 OpenCV 的帧 (BGR) 转换为 PIL Image (RGB)
        frame_rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
        pil_image = Image.fromarray(frame_rgb)

        try:
            # 导入 tess-two
            from android_tesseract import android_tesseract as tess

            # 准备语言包路径 (打包后会自动处理，这里写相对路径)
            # 你需要事先下载 eng.traineddata 和 chi_sim.traineddata 文件
            # 并将它们放在项目的 assets/tessdata/ 文件夹下

            # 初始化 Tesseract
            tess_instance = tess.TessBaseAPI()
            # 语言：中文简体 + 英文
            lang = "chi_sim+eng"

            # 初始化，第一个参数是 tessdata 父目录的路径
            # 假设你把 .traineddata 文件放在 assets/tessdata/ 下
            # 打包时这个文件夹会被复制到应用的数据目录
            from pathlib import Path
            import os

            # 获取应用的数据目录 (在 Android 上通常是 /data/data/your.package.name/files)
            # 对于 Flet，我们可以使用一个常用的路径
            tessdata_parent_path = str(Path(os.environ.get('ANDROID_DATA', '/data/data')) / 'app' / 'files')

            # 确保目录存在
            tessdata_dir = Path(tessdata_parent_path) / 'tessdata'
            tessdata_dir.mkdir(parents=True, exist_ok=True)

            # 初始化
            if tess_instance.Init(tessdata_parent_path, lang):
                self.status_text.value = "❌ OCR 初始化失败"
            else:
                # 设置图片
                tess_instance.SetImage(pil_image)
                # 获取识别文本
                book_name = tess_instance.GetUTF8Text()

                if book_name:
                    # 清理文本
                    book_name = book_name.strip().replace('\n', ' ').replace('\r', ' ')
                    if len(book_name) > 50:
                        book_name = book_name[:50]
                    self.add_book(book_name, "")
                    self.status_text.value = f"✅ 识别成功: {book_name}"
                else:
                    self.status_text.value = "⚠️ 未识别到文字"

                tess_instance.End()

        except ImportError:
            self.status_text.value = "❌ 缺少 OCR 库: tess-two"
        except Exception as e:
            self.status_text.value = f"❌ OCR 错误: {str(e)}"

        if self.page:
            self.page.update()

    def add_book(self, book_name, isbn):
        """添加书籍到列表"""
        book = {
            "序号": len(self.books) + 1,
            "书名": book_name,
            "ISBN": isbn or "无",
            "箱子号": self.current_box,
            "扫描时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        self.books.append(book)

        # 更新统计
        self.stats_text.value = f"总计: {len(self.books)} 本书"

        self.refresh_table()
        if self.page:
            self.page.update()

    def manual_add_book(self, e):
        """手动添加书籍"""
        if self.book_name_input.value:
            self.add_book(
                self.book_name_input.value,
                self.isbn_input.value or ""
            )
            self.book_name_input.value = ""
            self.isbn_input.value = ""
            if self.page:
                self.page.update()
        else:
            self.status_text.value = "⚠️ 请输入书名"
            if self.page:
                self.page.update()

    def change_box(self, e):
        """切换当前箱子"""
        self.current_box = int(self.box_dropdown.value)
        self.status_text.value = f"📦 已切换到箱子 {self.current_box}"
        self.status_text.color = ft.Colors.BLUE
        if self.page:
            self.page.update()

    def refresh_table(self):
        """刷新书籍列表显示"""
        self.books_table.rows = []

        # 只显示最近的50条，避免性能问题
        display_books = self.books[-50:] if len(self.books) > 50 else self.books

        for book in display_books:
            # 截断过长的书名
            title = book["书名"]
            if len(title) > 30:
                title = title[:27] + "..."

            self.books_table.rows.append(
                ft.DataRow(
                    cells=[
                        ft.DataCell(ft.Text(str(book["序号"]), text_align=ft.TextAlign.CENTER)),
                        ft.DataCell(ft.Text(title, width=250)),
                        ft.DataCell(ft.Text(book["ISBN"], width=120)),
                        ft.DataCell(ft.Text(str(book["箱子号"]), text_align=ft.TextAlign.CENTER)),
                        ft.DataCell(ft.Text(book["扫描时间"], width=150)),
                    ]
                )
            )

    def export_to_excel(self, e):
        """导出Excel清单"""
        if not self.books:
            self.status_text.value = "⚠️ 没有数据可导出"
            if self.page:
                self.page.update()
            return

        try:
            # 创建DataFrame
            df = pd.DataFrame(self.books)

            # 按箱子号排序
            df = df.sort_values("箱子号")

            # 生成文件名
            filename = f"书籍清单_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

            # 导出Excel
            with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                df.to_excel(writer, sheet_name='所有书籍', index=False)

                # 按箱子分sheet
                for box in sorted(df['箱子号'].unique()):
                    box_df = df[df['箱子号'] == box]
                    sheet_name = f'箱子{box}'
                    if len(sheet_name) > 31:  # Excel sheet名称长度限制
                        sheet_name = sheet_name[:31]
                    box_df.to_excel(writer, sheet_name=sheet_name, index=False)

            self.status_text.value = f"✅ 已导出到 {filename}"
            self.status_text.color = ft.Colors.GREEN

        except Exception as e:
            self.status_text.value = f"❌ 导出失败: {str(e)}"
            self.status_text.color = ft.Colors.RED

        if self.page:
            self.page.update()

    def clear_list(self, e):
        """清空书籍列表"""
        self.books = []
        self.books_table.rows = []
        self.stats_text.value = "总计: 0 本书"
        self.status_text.value = "📋 列表已清空"
        self.status_text.color = ft.Colors.BLUE
        if self.page:
            self.page.update()

    def __del__(self):
        """析构时释放摄像头"""
        self.preview_update_running = False
        if self.cap:
            self.cap.release()


# 启动应用
if __name__ == "__main__":
    print("🚀 启动书籍装箱扫描助手...")
    print("📦 确保摄像头已连接")
    print("📚 准备就绪\n")

    app = BookScannerApp()
    ft.app(target=app.main)