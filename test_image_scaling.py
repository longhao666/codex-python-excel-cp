#!/usr/bin/env python3
"""
图片缩放算法单元测试
测试新的纵横比锁定功能
"""
import unittest
from pathlib import Path
from PIL import Image
import tempfile
import os

# 导入被测试的函数
from image_excel_export import calculate_scaled_dimensions, cm_to_pixels


class TestImageScaling(unittest.TestCase):
    """测试图片缩放算法"""

    def setUp(self):
        """创建测试图片"""
        self.test_dir = tempfile.mkdtemp()
        self.dpi = 96.0

        # 创建不同纵横比的测试图片
        # 1:1 方形图片
        self.square_image = Path(self.test_dir) / "square.png"
        self.create_test_image(self.square_image, 800, 800)

        # 16:9 宽屏图片
        self.wide_image = Path(self.test_dir) / "wide.png"
        self.create_test_image(self.wide_image, 1600, 900)

        # 9:16 竖屏图片
        self.tall_image = Path(self.test_dir) / "tall.png"
        self.create_test_image(self.tall_image, 900, 1600)

        # 4:3 传统比例
        self.traditional_image = Path(self.test_dir) / "traditional.png"
        self.create_test_image(self.traditional_image, 1200, 900)

    def tearDown(self):
        """清理测试文件"""
        # 删除所有测试图片
        for filename in os.listdir(self.test_dir):
            file_path = Path(self.test_dir) / filename
            if file_path.is_file():
                os.remove(file_path)
        # 删除测试目录
        os.rmdir(self.test_dir)

    def create_test_image(self, path: Path, width: int, height: int):
        """创建测试图片"""
        image = Image.new('RGB', (width, height), color='red')
        image.save(path)

    def test_aspect_ratio_preservation(self):
        """测试纵横比保持"""
        # 测试方形图片
        width_px, height_px = calculate_scaled_dimensions(self.square_image, 10.0, 10.0, self.dpi)
        self.assertAlmostEqual(width_px / height_px, 1.0, places=1)

        # 测试宽屏图片
        width_px, height_px = calculate_scaled_dimensions(self.wide_image, 10.0, 10.0, self.dpi)
        original_ratio = 1600 / 900
        scaled_ratio = width_px / height_px
        self.assertAlmostEqual(scaled_ratio, original_ratio, places=1)

        # 测试竖屏图片
        width_px, height_px = calculate_scaled_dimensions(self.tall_image, 10.0, 10.0, self.dpi)
        original_ratio = 900 / 1600
        scaled_ratio = width_px / height_px
        self.assertAlmostEqual(scaled_ratio, original_ratio, places=1)

    def test_height_priority_both_constraints(self):
        """测试同时提供宽度和高度约束时的高度优先"""
        # 宽屏图片：宽度=16cm，高度=9cm
        width_px, height_px = calculate_scaled_dimensions(self.wide_image, 16.0, 9.0, self.dpi)

        # 应该优先适应高度约束
        expected_height_px = cm_to_pixels(9.0, self.dpi)
        self.assertAlmostEqual(height_px, expected_height_px, delta=2)

        # 宽度应该按比例计算
        original_ratio = 1600 / 900
        expected_width_px = int(round(expected_height_px * original_ratio))
        self.assertAlmostEqual(width_px, expected_width_px, delta=2)

    def test_height_only_constraint(self):
        """测试仅高度约束"""
        width_px, height_px = calculate_scaled_dimensions(self.wide_image, 0.0, 6.0, self.dpi)

        # 高度应该精确匹配约束
        expected_height_px = cm_to_pixels(6.0, self.dpi)
        self.assertAlmostEqual(height_px, expected_height_px, delta=2)

        # 宽度应该按比例计算
        original_ratio = 1600 / 900
        expected_width_px = int(round(expected_height_px * original_ratio))
        self.assertAlmostEqual(width_px, expected_width_px, delta=2)

    def test_width_only_constraint(self):
        """测试仅宽度约束"""
        width_px, height_px = calculate_scaled_dimensions(self.wide_image, 8.0, 0.0, self.dpi)

        # 宽度应该精确匹配约束
        expected_width_px = cm_to_pixels(8.0, self.dpi)
        self.assertAlmostEqual(width_px, expected_width_px, delta=2)

        # 高度应该按比例计算
        original_ratio = 1600 / 900
        expected_height_px = int(round(expected_width_px / original_ratio))
        self.assertAlmostEqual(height_px, expected_height_px, delta=2)

    def test_no_constraints(self):
        """测试无约束情况"""
        width_px, height_px = calculate_scaled_dimensions(self.wide_image, 0.0, 0.0, self.dpi)

        # 应该返回原始尺寸
        self.assertEqual(width_px, 1600)
        self.assertEqual(height_px, 900)

    def test_tolerance_handling(self):
        """测试容差处理"""
        # 使用仅高度约束来确保高度精确匹配
        target_height_cm = 6.0
        width_px, height_px = calculate_scaled_dimensions(self.wide_image, 0.0, target_height_cm, self.dpi)

        # 计算目标高度的像素值
        target_height_px = cm_to_pixels(target_height_cm, self.dpi)

        # 由于四舍五入，允许±2像素的容差
        self.assertAlmostEqual(height_px, target_height_px, delta=2)

    def test_extreme_aspect_ratios(self):
        """测试极端纵横比"""
        # 创建极端扁平的图片
        extreme_wide = Path(self.test_dir) / "extreme_wide.png"
        self.create_test_image(extreme_wide, 2000, 100)

        width_px, height_px = calculate_scaled_dimensions(extreme_wide, 10.0, 10.0, self.dpi)

        # 应该保持原始纵横比
        original_ratio = 2000 / 100
        scaled_ratio = width_px / height_px
        self.assertAlmostEqual(scaled_ratio, original_ratio, delta=0.5)  # 允许0.5的误差

        # 清理
        os.remove(extreme_wide)

    def test_small_images(self):
        """测试小图片"""
        # 创建小图片
        small_image = Path(self.test_dir) / "small.png"
        self.create_test_image(small_image, 100, 100)

        width_px, height_px = calculate_scaled_dimensions(small_image, 5.0, 5.0, self.dpi)

        # 应该按比例放大或至少保持不变
        self.assertGreaterEqual(width_px, 100)
        self.assertGreaterEqual(height_px, 100)
        self.assertAlmostEqual(width_px, height_px, delta=2)  # 保持1:1比例

        # 清理
        os.remove(small_image)

    def test_invalid_image(self):
        """测试无效图片处理"""
        non_existent = Path(self.test_dir) / "non_existent.png"

        with self.assertRaises((ValueError, FileNotFoundError)) as context:
            calculate_scaled_dimensions(non_existent, 10.0, 10.0, self.dpi)

        # 应该抛出文件未找到错误
        self.assertTrue("无法确定图片尺寸" in str(context.exception) or "No such file" in str(context.exception))

    def test_zero_dimensions(self):
        """测试零尺寸处理"""
        # 应该返回至少1x1像素
        width_px, height_px = calculate_scaled_dimensions(self.square_image, 0.001, 0.001, self.dpi)
        self.assertGreaterEqual(width_px, 1)
        self.assertGreaterEqual(height_px, 1)

    def test_priority_validation(self):
        """测试优先级验证"""
        # 同时提供宽度和高度时，高度应该优先
        # 使用足够大的宽度约束，确保高度约束起作用
        width_px1, height_px1 = calculate_scaled_dimensions(self.wide_image, 50.0, 6.0, self.dpi)
        width_px2, height_px2 = calculate_scaled_dimensions(self.wide_image, 50.0, 9.0, self.dpi)

        # 两种情况下的高度应该不同（按照各自的高度约束）
        self.assertEqual(height_px1, cm_to_pixels(6.0, self.dpi))
        self.assertEqual(height_px2, cm_to_pixels(9.0, self.dpi))

        # 宽度应该按比例不同
        original_ratio = 1600 / 900
        expected_width1 = int(round(height_px1 * original_ratio))
        expected_width2 = int(round(height_px2 * original_ratio))

        self.assertAlmostEqual(width_px1, expected_width1, delta=2)
        self.assertAlmostEqual(width_px2, expected_width2, delta=2)

    def test_width_constraint_enforcement(self):
        """测试宽度约束强制执行"""
        # 创建宽图片
        very_wide = Path(self.test_dir) / "very_wide.png"
        self.create_test_image(very_wide, 2000, 1000)

        # 设置约束使得按高度缩放会超出宽度限制
        width_px, height_px = calculate_scaled_dimensions(very_wide, 5.0, 10.0, self.dpi)

        # 检查最终宽度是否不超过约束
        max_width_px = cm_to_pixels(5.0, self.dpi)
        self.assertLessEqual(width_px, max_width_px)

        # 清理
        os.remove(very_wide)


if __name__ == '__main__':
    # 创建测试套件
    suite = unittest.TestLoader().loadTestsFromTestCase(TestImageScaling)

    # 运行测试
    runner = unittest.TextTestRunner(verbosity=2)
    result = runner.run(suite)

    # 输出测试摘要
    if result.wasSuccessful():
        print("\n[PASS] 所有测试通过！纵横比锁定功能正常工作。")
    else:
        print(f"\n[FAIL] {len(result.failures)}个测试失败，{len(result.errors)}个测试错误")

    # 显示测试覆盖率统计
    total_tests = result.testsRun
    passed_tests = total_tests - len(result.failures) - len(result.errors)
    print(f"测试覆盖率：{passed_tests}/{total_tests} ({passed_tests/total_tests*100:.1f}%)")