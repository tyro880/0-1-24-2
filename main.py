import sys
import os
import csv
import time
from datetime import datetime
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QMenu, QAction, QSystemTrayIcon, QInputDialog, QMessageBox
)
from PyQt5.QtCore import Qt, QTimer, QPoint, QRect
from PyQt5.QtGui import (
    QPainter, QColor, QFont, QPen, QBrush, QPolygon, QPixmap, 
    QPainterPath, QLinearGradient, QCursor
)
import psutil


class TempMonitor:
    """温度采集模块 - 支持多策略 fallback
    
    跨平台温度获取原理说明：
    1. Linux: psutil.sensors_temperatures() 通常能直接获取 coretemp 传感器
    2. Windows: psutil 可能无法直接获取，使用 WMI 查询 MSAcpi_ThermalZoneTemperature
    3. 终极 Fallback: 基于 CPU 使用率和频率估算温度，确保任何电脑都能显示数值
    """
    
    def __init__(self):
        self._wmi_initialized = False
        self._wmi_object = None
        
    def get_temperature(self):
        """获取 CPU 温度，返回 (温度值, 是否为估算) 元组"""
        
        # 策略 1: psutil.sensors_temperatures()
        try:
            temps = psutil.sensors_temperatures()
            if temps:
                if 'coretemp' in temps and temps['coretemp']:
                    current = temps['coretemp'][0].current
                    if current is not None and current > 0:
                        return (float(current), False)
                
                for sensor_name, sensor_list in temps.items():
                    if sensor_list:
                        for s in sensor_list:
                            if s.current is not None and s.current > 0:
                                return (float(s.current), False)
        except Exception:
            pass
        
        # 策略 2: Windows WMI Fallback
        if sys.platform == 'win32':
            try:
                if not self._wmi_initialized:
                    import win32com.client
                    self._wmi_object = win32com.client.Dispatch("WbemScripting.SWbemLocator")
                    self._wmi_initialized = True
                
                if self._wmi_object:
                    wmi = self._wmi_object.ConnectServer(".", "root\\wmi")
                    items = wmi.ExecQuery("SELECT CurrentTemperature FROM MSAcpi_ThermalZoneTemperature")
                    
                    for item in items:
                        temp = item.CurrentTemperature
                        if temp is not None and temp > 0:
                            celsius = (temp - 2732) / 10.0
                            return (celsius, False)
            except Exception:
                pass
        
        # 策略 3: 终极 Fallback - 估算温度
        # 基准 35°C + 使用率×0.4 + 频率系数×5
        try:
            usage = psutil.cpu_percent(interval=None)
            freq = psutil.cpu_freq()
            freq_current = freq.current if freq else 2000
            
            base_temp = 35.0
            usage_factor = usage * 0.4
            freq_factor = (freq_current / 1000.0) * 5  # 每 GHz +5°C
            
            estimated = base_temp + usage_factor + freq_factor
            return (estimated, True)
        except Exception:
            return (40.0, True)
    
    def get_cpu_usage(self):
        """获取 CPU 使用率百分比"""
        try:
            return psutil.cpu_percent(interval=None)
        except Exception:
            return 0.0
    
    def get_cpu_freq(self):
        """获取 CPU 当前频率 (MHz)"""
        try:
            freq = psutil.cpu_freq()
            return freq.current if freq else 2000.0
        except Exception:
            return 2000.0
    
    def get_memory_percent(self):
        """获取内存占用百分比"""
        try:
            return psutil.virtual_memory().percent
        except Exception:
            return 0.0


class ChartWidget(QWidget):
    """实时折线图组件 - QPainter 自绘"""
    
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setMinimumSize(240, 80)
        self.setMaximumSize(240, 80)
        
        self.temperature_history = []
        self.max_points = 60
        
        self.bg_color = QColor("#1a1a2a")
        self.grid_color = QColor("#333333")
        self.y_min = 30
        self.y_max = 90
        
    def add_temperature(self, temp):
        """添加温度数据点"""
        self.temperature_history.append(temp)
        if len(self.temperature_history) > self.max_points:
            self.temperature_history.pop(0)
        self.update()
    
    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        
        rect = self.rect()
        w, h = rect.width(), rect.height()
        
        # 背景
        painter.fillRect(rect, self.bg_color)
        
        # 网格线
        pen = QPen(self.grid_color, 1, Qt.DashLine)
        painter.setPen(pen)
        
        grid_lines = 4
        for i in range(grid_lines + 1):
            y = h - (i * h // grid_lines)
            painter.drawLine(0, y, w, y)
        
        # 数据点
        if len(self.temperature_history) < 2:
            return
        
        points = []
        n = len(self.temperature_history)
        
        for i, temp in enumerate(self.temperature_history):
            x = int((i / (self.max_points - 1)) * (w - 20)) + 10
            normalized = (temp - self.y_min) / (self.y_max - self.y_min)
            normalized = max(0, min(1, normalized))
            y = h - int(normalized * (h - 20)) - 10
            points.append((x, y, temp))
        
        # 确定颜色
        def get_temp_color(temp):
            if temp < 60:
                return QColor(0, 200, 0)
            elif 60 <= temp <= 75:
                return QColor(255, 165, 0)
            else:
                return QColor(255, 0, 0)
        
        # 绘制折线和填充
        if points:
            # 创建路径用于填充
            path = QPainterPath()
            last_temp = points[-1][2]
            fill_color = get_temp_color(last_temp)
            fill_color.setAlpha(80)
            
            # 起点
            path.moveTo(points[0][0], h)
            
            for i, (x, y, temp) in enumerate(points):
                path.lineTo(x, y)
            
            # 终点回到底部
            path.lineTo(points[-1][0], h)
            path.closeSubpath()
            
            # 渐变填充
            gradient = QLinearGradient(0, 0, 0, h)
            gradient.setColorAt(0, fill_color)
            transparent = QColor(fill_color)
            transparent.setAlpha(0)
            gradient.setColorAt(1, transparent)
            
            painter.fillPath(path, gradient)
            
            # 绘制折线
            for i in range(len(points) - 1):
                x1, y1, temp1 = points[i]
                x2, y2, temp2 = points[i + 1]
                
                avg_temp = (temp1 + temp2) / 2
                line_color = get_temp_color(avg_temp)
                pen = QPen(line_color, 2)
                painter.setPen(pen)
                painter.drawLine(x1, y1, x2, y2)
            
            # 当前值标记（最右侧点）
            last_x, last_y, last_temp = points[-1]
            pen = QPen(QColor(255, 255, 255), 2)
            painter.setPen(pen)
            painter.setBrush(Qt.NoBrush)
            painter.drawEllipse(QPoint(last_x, last_y), 4, 4)


class TrayIcon(QSystemTrayIcon):
    """系统托盘图标"""
    
    def __init__(self, parent=None):
        super().__init__(parent)
        self._current_temp = 40.0
        self._is_alert = False
        self.update_icon()
        
    def update_temperature(self, temp, is_alert=False):
        """更新温度，重绘图标"""
        self._current_temp = temp
        self._is_alert = is_alert
        self.update_icon()
    
    def update_icon(self):
        """绘制托盘图标：蓝色圆形温度计，白色水银柱"""
        pixmap = QPixmap(64, 64)
        pixmap.fill(Qt.transparent)
        
        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.Antialiasing)
        
        # 背景圆形
        if self._is_alert:
            bg_color = QColor(255, 50, 50)
        else:
            bg_color = QColor(50, 100, 200)
        
        painter.setBrush(QBrush(bg_color))
        painter.setPen(Qt.NoPen)
        painter.drawEllipse(4, 4, 56, 56)
        
        # 温度计外框
        painter.setPen(QPen(QColor(255, 255, 255), 2))
        painter.setBrush(Qt.NoBrush)
        
        # 底部圆
        bottom_y = 52
        painter.drawEllipse(28 - 8, bottom_y - 8, 16, 16)
        
        # 柱子
        painter.drawRect(26, 12, 4, 36)
        
        # 水银柱（随温度变化高度）
        # 温度范围 30-90°C 对应柱子高度
        temp = max(30, min(90, self._current_temp))
        normalized = (temp - 30) / 60.0
        
        # 水银柱高度从 bottom 向上
        max_height = 34
        height = int(normalized * max_height)
        
        painter.setPen(Qt.NoPen)
        painter.setBrush(QBrush(QColor(255, 255, 255)))
        
        # 底部水银球
        painter.drawEllipse(28 - 6, bottom_y - 6, 12, 12)
        
        # 水银柱
        column_top = bottom_y - 8 - height
        painter.fillRect(27, column_top, 2, bottom_y - 8 - column_top)
        
        painter.end()
        
        self.setIcon(pixmap)


class MainWindow(QMainWindow):
    """主窗口"""
    
    def __init__(self):
        super().__init__()
        
        # 配置
        self.window_mode = "float"  # "float" 或 "standalone"
        self.alert_threshold = 80
        self.is_alert_state = False
        self._drag_position = None
        self._is_dragging = False
        
        # 数据采集
        self.temp_monitor = TempMonitor()
        self.temperature_history = []
        
        # 定时器
        self.update_timer = QTimer(self)
        self.update_timer.timeout.connect(self.update_data)
        
        self.log_timer = QTimer(self)
        self.log_timer.timeout.connect(self.write_log)
        
        self.alert_pulse_timer = QTimer(self)
        self.alert_pulse_timer.timeout.connect(self.pulse_alert)
        self._pulse_scale = 1.0
        self._pulse_direction = 1
        
        # UI
        self.setup_ui()
        
        # 系统托盘
        self.tray_icon = TrayIcon(self)
        self.tray_icon.activated.connect(self.on_tray_activated)
        self.setup_tray_menu()
        
        # 数据初始化
        self.current_temp = 40.0
        self.current_usage = 0
        self.current_freq = 2000
        self.current_memory = 0
        self.is_estimated = False
        
        # 启动
        self.update_timer.start(1000)
        self.log_timer.start(10000)
        
        # 立即采集一次
        self.update_data()
    
    def setup_ui(self):
        """设置 UI"""
        self.setWindowTitle("CPU 监控")
        self.setMinimumSize(280, 180)
        
        # 中央组件
        central = QWidget()
        self.setCentralWidget(central)
        
        layout = QVBoxLayout(central)
        layout.setContentsMargins(20, 20, 20, 20)
        layout.setSpacing(10)
        
        # 温度显示
        temp_layout = QVBoxLayout()
        temp_layout.setSpacing(5)
        
        self.temp_label = QLabel("40°C")
        self.temp_label.setAlignment(Qt.AlignCenter)
        font = QFont("Arial", 48, QFont.Bold)
        self.temp_label.setFont(font)
        self.temp_label.setStyleSheet("color: #006400;")  # 深绿色
        temp_layout.addWidget(self.temp_label)
        
        self.estimate_label = QLabel("")
        self.estimate_label.setAlignment(Qt.AlignCenter)
        font = QFont("Arial", 10)
        self.estimate_label.setFont(font)
        self.estimate_label.setStyleSheet("color: #888;")
        temp_layout.addWidget(self.estimate_label)
        
        layout.addLayout(temp_layout)
        
        # 详情显示
        self.info_label = QLabel("使用率 0% | 频率 2000 MHz | 内存 0%")
        self.info_label.setAlignment(Qt.AlignCenter)
        font = QFont("Arial", 11)
        self.info_label.setFont(font)
        self.info_label.setStyleSheet("color: #555;")
        layout.addWidget(self.info_label)
        
        # 图表
        self.chart = ChartWidget()
        chart_layout = QHBoxLayout()
        chart_layout.addStretch()
        chart_layout.addWidget(self.chart)
        chart_layout.addStretch()
        layout.addLayout(chart_layout)
        
        # 内存进度条
        mem_layout = QHBoxLayout()
        mem_layout.addStretch()
        
        self.memory_bar = MemoryBar()
        self.memory_bar.setMinimumSize(240, 6)
        self.memory_bar.setMaximumSize(240, 6)
        mem_layout.addWidget(self.memory_bar)
        
        mem_layout.addStretch()
        layout.addLayout(mem_layout)
        
        # 应用模式
        self.apply_window_mode()
    
    def apply_window_mode(self):
        """应用窗口模式"""
        if self.window_mode == "float":
            # 悬浮窗模式
            self.setWindowFlags(Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint | Qt.Tool)
            self.setFixedSize(280, 180)
            self.setStyleSheet("""
                QMainWindow {
                    background-color: white;
                    border-radius: 8px;
                }
                QWidget {
                    background-color: white;
                }
            """)
        else:
            # 独立窗口模式
            self.setWindowFlags(Qt.Window)
            self.setFixedSize(400, 300)
            self.setStyleSheet("""
                QMainWindow {
                    background-color: white;
                }
                QWidget {
                    background-color: white;
                }
            """)
        
        self.center_window()
        self.update()
    
    def center_window(self):
        """屏幕居中"""
        screen = QApplication.primaryScreen().geometry()
        size = self.geometry()
        self.move(
            (screen.width() - size.width()) // 2,
            (screen.height() - size.height()) // 2
        )
    
    def setup_tray_menu(self):
        """设置托盘菜单"""
        menu = QMenu()
        
        show_action = QAction("显示主窗口", self)
        show_action.triggered.connect(self.show_window)
        menu.addAction(show_action)
        
        menu.addSeparator()
        
        self.mode_action = QAction("切换到独立窗口模式", self)
        self.mode_action.triggered.connect(self.toggle_window_mode)
        menu.addAction(self.mode_action)
        
        menu.addSeparator()
        
        threshold_action = QAction("告警阈值设置", self)
        threshold_action.triggered.connect(self.set_alert_threshold)
        menu.addAction(threshold_action)
        
        log_action = QAction("打开日志文件夹", self)
        log_action.triggered.connect(self.open_log_folder)
        menu.addAction(log_action)
        
        menu.addSeparator()
        
        quit_action = QAction("退出", self)
        quit_action.triggered.connect(self.quit_application)
        menu.addAction(quit_action)
        
        self.tray_icon.setContextMenu(menu)
        self.tray_icon.show()
    
    def update_data(self):
        """更新数据"""
        # 采集数据
        self.current_temp, self.is_estimated = self.temp_monitor.get_temperature()
        self.current_usage = self.temp_monitor.get_cpu_usage()
        self.current_freq = self.temp_monitor.get_cpu_freq()
        self.current_memory = self.temp_monitor.get_memory_percent()
        
        # 更新UI
        self.update_temp_display()
        
        self.info_label.setText(
            f"使用率 {self.current_usage:.0f}% | 频率 {self.current_freq:.0f} MHz | 内存 {self.current_memory:.0f}%"
        )
        
        self.chart.add_temperature(self.current_temp)
        self.memory_bar.set_value(self.current_memory)
        
        # 估算标签
        if self.is_estimated:
            self.estimate_label.setText("（估算）")
        else:
            self.estimate_label.setText("")
        
        # 告警检查
        self.check_alert()
    
    def update_temp_display(self):
        """更新温度显示"""
        temp = self.current_temp
        
        # 颜色
        if temp < 60:
            color = "#006400"  # 深绿色
        elif 60 <= temp <= 75:
            color = "#FFA500"  # 橙色
        else:
            color = "#FF0000"  # 红色
        
        self.temp_label.setText(f"{temp:.1f}°C")
        self.temp_label.setStyleSheet(f"color: {color};")
    
    def check_alert(self):
        """检查告警"""
        temp = self.current_temp
        
        # 超过阈值
        if temp >= self.alert_threshold and not self.is_alert_state:
            self.is_alert_state = True
            self.start_alert()
        
        # 恢复正常
        elif temp < 70 and self.is_alert_state:
            self.is_alert_state = False
            self.stop_alert()
    
    def start_alert(self):
        """启动告警"""
        # 红色边框
        if self.window_mode == "float":
            self.setStyleSheet("""
                QMainWindow {
                    background-color: white;
                    border: 2px solid red;
                    border-radius: 8px;
                }
                QWidget {
                    background-color: white;
                }
            """)
        else:
            self.setStyleSheet("""
                QMainWindow {
                    background-color: white;
                    border: 2px solid red;
                }
                QWidget {
                    background-color: white;
                }
            """)
        
        # 托盘图标变红
        self.tray_icon.update_temperature(self.current_temp, is_alert=True)
        
        # 气泡通知
        self.tray_icon.showMessage(
            "CPU 温度过高",
            f"CPU 温度过高：{self.current_temp:.1f}°C",
            QSystemTrayIcon.Warning,
            3000
        )
        
        # 脉冲效果定时器
        self.alert_pulse_timer.start(500)
    
    def stop_alert(self):
        """停止告警"""
        self.apply_window_mode()
        self.tray_icon.update_temperature(self.current_temp, is_alert=False)
        
        self.tray_icon.showMessage(
            "温度恢复",
            "温度已恢复正常",
            QSystemTrayIcon.Information,
            3000
        )
        
        self.alert_pulse_timer.stop()
        self._pulse_scale = 1.0
    
    def pulse_alert(self):
        """温度数字脉冲效果"""
        if self._pulse_direction == 1:
            self._pulse_scale += 0.1
            if self._pulse_scale >= 1.1:
                self._pulse_direction = -1
        else:
            self._pulse_scale -= 0.1
            if self._pulse_scale <= 1.0:
                self._pulse_direction = 1
        
        # 应用缩放
        font = QFont("Arial", int(48 * self._pulse_scale), QFont.Bold)
        self.temp_label.setFont(font)
    
    def write_log(self):
        """写入日志"""
        log_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "cpu_temp_log.csv")
        
        # 检查是否需要写标题
        file_exists = os.path.exists(log_path)
        
        try:
            with open(log_path, "a", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                
                if not file_exists:
                    writer.writerow(["时间戳", "温度(°C)", "使用率(%)", "频率(MHz)", "内存(%)"])
                
                writer.writerow([
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    f"{self.current_temp:.1f}",
                    f"{self.current_usage:.0f}",
                    f"{self.current_freq:.0f}",
                    f"{self.current_memory:.0f}"
                ])
        except Exception:
            pass
    
    def on_tray_activated(self, reason):
        """托盘图标点击"""
        if reason == QSystemTrayIcon.Trigger:
            if self.isVisible():
                self.hide()
            else:
                self.show_window()
    
    def show_window(self):
        """显示窗口"""
        self.show()
        self.raise_()
        self.activateWindow()
    
    def toggle_window_mode(self):
        """切换窗口模式"""
        if self.window_mode == "float":
            self.window_mode = "standalone"
            self.mode_action.setText("切换到悬浮窗模式")
        else:
            self.window_mode = "float"
            self.mode_action.setText("切换到独立窗口模式")
        
        # 重置告警状态
        was_alert = self.is_alert_state
        self.apply_window_mode()
        if was_alert:
            self.start_alert()
    
    def set_alert_threshold(self):
        """设置告警阈值"""
        value, ok = QInputDialog.getInt(
            self,
            "告警阈值设置",
            f"输入温度告警阈值 (70-90°C，当前 {self.alert_threshold}°C):",
            self.alert_threshold,
            70,
            90,
            1
        )
        
        if ok:
            self.alert_threshold = value
    
    def open_log_folder(self):
        """打开日志文件夹"""
        log_dir = os.path.dirname(os.path.abspath(__file__))
        
        if sys.platform == 'win32':
            os.startfile(log_dir)
        elif sys.platform == 'darwin':
            os.system(f'open "{log_dir}"')
        else:
            os.system(f'xdg-open "{log_dir}"')
    
    def quit_application(self):
        """退出应用"""
        self.tray_icon.hide()
        QApplication.quit()
    
    def closeEvent(self, event):
        """关闭事件 - 最小化到托盘"""
        event.ignore()
        self.hide()
    
    # 悬浮窗拖拽支持
    def mousePressEvent(self, event):
        if self.window_mode == "float" and event.button() == Qt.LeftButton:
            # 检查是否在拖拽区域（右下角 20x20）
            rect = self.rect()
            drag_rect = QRect(rect.width() - 30, rect.height() - 30, 30, 30)
            
            if drag_rect.contains(event.pos()):
                self._is_dragging = True
                self._drag_position = event.globalPos() - self.frameGeometry().topLeft()
                self.setCursor(QCursor(Qt.SizeAllCursor))
        
        super().mousePressEvent(event)
    
    def mouseMoveEvent(self, event):
        if self._is_dragging and self._drag_position:
            self.move(event.globalPos() - self._drag_position)
        
        super().mouseMoveEvent(event)
    
    def mouseReleaseEvent(self, event):
        if self._is_dragging:
            self._is_dragging = False
            self._drag_position = None
            self.unsetCursor()
        
        super().mouseReleaseEvent(event)
    
    def paintEvent(self, event):
        """绘制悬浮窗右下角拖拽提示线"""
        super().paintEvent(event)
        
        if self.window_mode == "float":
            painter = QPainter(self)
            rect = self.rect()
            
            # 右下角 1px 细线表示可拖拽区域
            pen = QPen(QColor("#CCCCCC"), 1)
            painter.setPen(pen)
            
            # 三条短线
            margin = 8
            line_length = 15
            
            x = rect.width() - margin - line_length
            y = rect.height() - margin
            
            painter.drawLine(x, y, x + line_length, y)
            painter.drawLine(x + 5, y - 5, x + line_length + 5, y - 5)
            painter.drawLine(x + 10, y - 10, x + line_length + 10, y - 10)


class MemoryBar(QWidget):
    """内存进度条组件"""
    
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setMinimumSize(240, 6)
        self._value = 0.0
    
    def set_value(self, value):
        self._value = value
        self.update()
    
    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        
        rect = self.rect()
        w, h = rect.width(), rect.height()
        
        # 背景圆角
        path = QPainterPath()
        path.addRoundedRect(0, 0, w, h, 3, 3)
        painter.setPen(Qt.NoPen)
        painter.fillPath(path, QBrush(QColor("#E0E0E0")))
        
        # 进度
        progress = self._value / 100.0
        progress = max(0, min(1, progress))
        progress_width = int(progress * w)
        
        if progress_width > 0:
            # 颜色渐变
            gradient = QLinearGradient(0, 0, w, 0)
            
            if self._value < 60:
                gradient.setColorAt(0, QColor(0, 200, 0))
                gradient.setColorAt(1, QColor(100, 255, 100))
            elif self._value < 80:
                gradient.setColorAt(0, QColor(255, 165, 0))
                gradient.setColorAt(1, QColor(255, 200, 100))
            else:
                gradient.setColorAt(0, QColor(255, 0, 0))
                gradient.setColorAt(1, QColor(255, 100, 100))
            
            progress_path = QPainterPath()
            progress_path.addRoundedRect(0, 0, progress_width, h, 3, 3)
            painter.fillPath(progress_path, QBrush(gradient))


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setQuitOnLastWindowClosed(False)
    
    window = MainWindow()
    window.show()
    
    sys.exit(app.exec_())
