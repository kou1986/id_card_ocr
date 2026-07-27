"""
身份证OCR识别引擎
使用PaddleOCR进行本地离线识别
"""

import os
import re
import tempfile
from typing import Dict, List, Optional

from PIL import Image
from paddleocr import PaddleOCR


class IDCardOCR:
    """身份证信息提取引擎"""

    def __init__(self):
        """初始化PaddleOCR引擎"""
        self.ocr = PaddleOCR(
            use_angle_cls=True,
            lang='ch',
            use_gpu=False,
            show_log=False,
        )

    def _run_ocr(self, image_path: str) -> List[str]:
        """执行OCR并返回文本列表"""
        result = self.ocr.ocr(image_path, cls=True)
        if not result or not result[0]:
            return []

        texts = []
        for line in result[0]:
            if line and len(line) >= 2:
                text = line[1][0] if isinstance(line[1], tuple) else line[1]
                texts.append(text)
        return texts

    def _auto_rotate_image(self, image_path: str) -> str:
        """自动检测并旋转图片"""
        img = Image.open(image_path)
        width, height = img.size

        if width >= height:
            return image_path

        id_pattern = re.compile(r'\d{17}[\dXx]')

        # 尝试原图
        try:
            texts = self._run_ocr(image_path)
            for text in texts:
                clean_text = text.replace(' ', '').replace('*', '')
                if id_pattern.search(clean_text):
                    return image_path
        except:
            pass

        # 尝试旋转
        temp_dir = tempfile.gettempdir()
        for angle in [90, -90, 180, 270]:
            rotated = img.rotate(angle, expand=True)
            path = os.path.join(temp_dir, f"id_card_r{angle}_{os.getpid()}.jpg")
            rotated.save(path, "JPEG", quality=95)
            try:
                texts = self._run_ocr(path)
                for text in texts:
                    clean_text = text.replace(' ', '').replace('*', '')
                    if id_pattern.search(clean_text):
                        return path
            except:
                continue

        return image_path

    def extract_info(self, image_path: str) -> Dict[str, Optional[str]]:
        """从身份证图片中提取信息"""
        rotated_path = self._auto_rotate_image(image_path)
        texts = self._run_ocr(rotated_path)

        if not texts:
            return {'name': None, 'id_number': None, 'gender': None}

        id_number = self._extract_id_number(texts)
        gender = self._extract_gender(texts)
        name = self._extract_name(texts, id_number)

        return {'name': name, 'id_number': id_number, 'gender': gender}

    def _extract_id_number(self, texts: List[str]) -> Optional[str]:
        """提取身份证号"""
        id_pattern = re.compile(r'\d{17}[\dXx]')
        for text in texts:
            clean_text = text.replace(' ', '').replace('*', '')
            match = id_pattern.search(clean_text)
            if match:
                return match.group().upper()
        return None

    def _extract_gender(self, texts: List[str]) -> Optional[str]:
        """提取性别"""
        for text in texts:
            clean = text.strip()
            if '男' in clean:
                return '男'
            elif '女' in clean:
                return '女'
        return None

    def _extract_name(self, texts: List[str], id_number: Optional[str]) -> Optional[str]:
        """提取姓名"""
        label_words = {'姓名', '性别', '民族', '出生', '住址', '公民身份号码', '签发机关', '有效期限'}

        def clean_name(text: str) -> Optional[str]:
            name_text = text.replace('*', '').strip()
            for label in label_words:
                name_text = name_text.replace(label, '').strip()
            if not name_text or len(name_text) < 2:
                return None
            name_match = re.search(r'^[一-鿿]{2,4}$', name_text)
            if name_match:
                return name_match.group()
            name_match = re.search(r'[一-鿿]{2,4}', name_text)
            if name_match:
                return name_match.group()
            return None

        for text in texts:
            if '姓名' in text:
                name = clean_name(text)
                if name:
                    return name

        for text in texts:
            if any(label in text for label in label_words):
                continue
            name = clean_name(text)
            if name:
                return name

        return None

    def extract_info_batch(self, image_paths: List[str]) -> List[Dict[str, Optional[str]]]:
        """批量提取身份证信息"""
        results = []
        for path in image_paths:
            result = self.extract_info(path)
            results.append(result)
        return results
