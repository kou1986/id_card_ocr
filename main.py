"""
身份证信息识别工具
入口程序

功能：
- 从身份证照片中提取姓名、身份证号、性别
- 将识别结果录入Excel表格
- 支持批量处理
"""

from ui import IDCardRecognizerUI


def main():
    """主函数"""
    app = IDCardRecognizerUI()
    app.run()


if __name__ == "__main__":
    main()
