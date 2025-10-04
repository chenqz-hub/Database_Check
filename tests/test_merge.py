import unittest
from database_check.merge import FileMerger

class TestFileMerger(unittest.TestCase):
    def test_merge(self):
        merger = FileMerger()
        # TODO: 添加实际测试用例
        self.assertIsNone(merger.merge(['file1.txt', 'file2.txt']))

if __name__ == '__main__':
    unittest.main()
