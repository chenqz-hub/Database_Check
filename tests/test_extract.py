import unittest
from database_check.extract import InfoExtractor

class TestInfoExtractor(unittest.TestCase):
    def test_extract(self):
        extractor = InfoExtractor()
        # TODO: 添加实际测试用例
        self.assertIsNone(extractor.extract('file1.txt'))

if __name__ == '__main__':
    unittest.main()
