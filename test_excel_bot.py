import unittest
from excel_bot import calculate, parse_dataset, typed_value, parse_command, cell_coords

class BotTests(unittest.TestCase):
    def test_calculator(self):
        for exp,expected in [('25*12',300),('average(10,20,30)',20),('percent(45,60)',75),('2^8',256),('sqrt(144)',12),('sum(1,2,3)',6)]: self.assertEqual(calculate(exp),expected)
    def test_no_code(self):
        with self.assertRaises(ValueError): calculate('__import__("os")')
    def test_csv(self):
        self.assertEqual(parse_dataset('a,b\n"hello, world",2','Comma'),[['a','b'],['hello, world','2']])
        self.assertEqual(parse_dataset('a\tb\n1\t2','Auto'),[['a','b'],['1','2']])
    def test_values(self):
        for raw,expected in [('00123',"'00123"),('12',12),('=1+2',"'=1+2"),('1234567890123456',"'1234567890123456"),('',None)]: self.assertEqual(typed_value(raw),expected)
    def test_commands(self):
        self.assertEqual(parse_command('set A1 Revenue'),('set','A1',"'Revenue"))
        self.assertEqual(parse_command('formula C2 = A2*B2'),('formula','C2','=A2*B2'))
        self.assertEqual(parse_command('fill C2:C5 = A2*B2'),('fill','C2:C5','=A2*B2'))
        self.assertEqual(parse_command('clear A2:C10'),('clear','A2:C10'))
        self.assertEqual(parse_command('go C10'),('go','C10'))
    def test_bounds(self):
        self.assertEqual(cell_coords('XFD1048576'),(1048576,16384))
        with self.assertRaises(ValueError):cell_coords('XFE1')
        with self.assertRaises(ValueError):parse_command('formula A1 = WEBSERVICE("http://example.com")')

if __name__=='__main__': unittest.main()
