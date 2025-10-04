import unittest
from database_check.compare import FileComparer

class TestFileComparer(unittest.TestCase):
    def test_compare(self):
        comparer = FileComparer()
        # TODO: 添加实际测试用例
        self.assertIsNone(comparer.compare('file1.txt', 'file2.txt'))

if __name__ == '__main__':
    unittest.main()
