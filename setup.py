from cx_Freeze import setup, Executable

build_exe_options = {
    "packages": ["paddle", "paddleocr", "paddlex", "opencv_python", "PIL", "openpyxl"],
    "includes": ["paddle.*", "paddleocr.*", "paddlex.*"],
    "exclude_packages": [],
    "include_files": [
        ("C:/Users/kouga/.paddleocr", "paddleocr_whls"),
        ("C:/Users/kouga/.paddlex", "paddlex_models"),
    ],
}

setup(
    name="身份证识别工具",
    version="1.0",
    description="身份证信息识别Excel录入工具",
    options={"build_exe": build_exe_options},
    executables=[Executable("main.py")],
)
