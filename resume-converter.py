import sys
from PySide6.QtWidgets import QApplication, QMainWindow, QPushButton, QTextEdit, QVBoxLayout, QHBoxLayout, QWidget, QFileDialog
from PySide6.QtCore import Qt
from pywpsrpc.rpcwpsapi import (createWpsRpcInstance, wpsapi)
from pywpsrpc import RpcIter


class ResumeConverterApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("批量简历转换工具（*.docx）")
        self.setGeometry(100, 100, 600, 400)

        # 创建主窗口部件和布局
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)

        # 创建按钮布局
        button_layout = QHBoxLayout()

        # 创建按钮
        self.load_template_btn = QPushButton("读取输出简历模板")
        self.load_resumes_btn = QPushButton("设置存储待转换简历的目录")
        self.set_output_dir_btn = QPushButton("设置输出目录")

        # 将按钮添加到按钮布局
        button_layout.addWidget(self.load_template_btn)
        button_layout.addWidget(self.load_resumes_btn)
        button_layout.addWidget(self.set_output_dir_btn)

        # 创建日志文本框
        self.log_text = QTextEdit()
        self.log_text.setReadOnly(True)

        # 将按钮布局和日志文本框添加到主布局
        main_layout.addLayout(button_layout)
        main_layout.addWidget(self.log_text)

        # 连接按钮信号到槽函数
        self.load_template_btn.clicked.connect(self.load_template)
        self.load_resumes_btn.clicked.connect(self.load_resumes)
        self.set_output_dir_btn.clicked.connect(self.set_output_dir)

        # 这里仅创建RPC实例
        hr, self.rpc = createWpsRpcInstance()

        # 注意：
        # WPS开发接口的返回值第一个总是HRESULT（无返回值的除外）
        # 通常不为0的都认为是调用失败（0 == common.S_OK）
        # 可以使用common模块里的FAILED或者SUCCEEDED去判断

        # 通过rpc实例调起WPS进程
        hr, self.app = self.rpc.getWpsApplication()
        hr, doc = app.Documents.Add()
    def load_template(self):
        file_name, _ = QFileDialog.getOpenFileName(self, "选择模板文件", "", "docx格式文件 (*.docx)")
        if file_name:
            self.log_message(f"已载入模板: {file_name}")

    def load_resumes(self):
        directory = QFileDialog.getExistingDirectory(self, "选择待处理简历目录（必须docx格式）")
        if directory:
            self.log_message(f"已加载待处理简历目录: {directory}")
        # 使用pywpsrpc创建文档的实例

    def set_output_dir(self):
        directory = QFileDialog.getExistingDirectory(self, "设置输出目录")
        if directory:
            self.log_message(f"已设置输出目录: {directory}")
        #使用pywpsrpc创建文档的实例
        doc = createWpsRpcInstance(wpsapi.WPS_CLASS_ID_DOCUMENT)
        for file in RpcIter(directory):
            doc.Open(file)
            # doc.SaveAs(directory + "\\" + file.split("\\")[-1].split(".")[0] + ".docx")
            # doc.Close()


    def log_message(self, message):
        self.log_text.append(message)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = ResumeConverterApp()
    window.show()
    sys.exit(app.exec())