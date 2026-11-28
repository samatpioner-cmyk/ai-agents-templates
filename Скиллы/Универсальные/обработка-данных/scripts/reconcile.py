"""Блок сверки: ничего не потеряно и не задвоено между входом и результатом.

Использование из своего скрипта:
    from reconcile import Ledger
    led = Ledger('Поступления 46 неделя')
    led.source('Выгрузка 1С', rows=len(src), amount=sum_src)
    led.output('ПОУ', rows=..., amount=...)
    led.output('Общежития', rows=..., amount=...)
    led.output('Прочие', rows=..., amount=...)
    led.unresolved('Не найдено в базе договоров', rows=3, amount=...)   # явно отложенные
    led.report()    # печатает блок и возвращает True/False; код выхода — через led.exit()

Суммы — Decimal (копейки точно). Строки и суммы на входе должны равняться
сумме результатов + явно отложенного. Иначе — НЕ ПРОШЛО.
"""
import sys
from decimal import Decimal


def money(value):
    """'1 234,50' / 1234.5 / None -> Decimal('1234.50')."""
    if value in (None, ''):
        return Decimal('0.00')
    s = str(value).replace(' ', '').replace(' ', '').replace(',', '.')
    return Decimal(s).quantize(Decimal('0.01'))


def fmt(d):
    return f'{d:,.2f}'.replace(',', ' ').replace('.', ',')


class Ledger:
    def __init__(self, title):
        self.title = title
        self.src, self.out, self.hold = [], [], []

    def source(self, name, rows, amount):
        self.src.append((name, int(rows), money(amount)))

    def output(self, name, rows, amount):
        self.out.append((name, int(rows), money(amount)))

    def unresolved(self, name, rows, amount):
        self.hold.append((name, int(rows), money(amount)))

    def report(self):
        tot = lambda xs: (sum(x[1] for x in xs), sum((x[2] for x in xs), Decimal('0.00')))
        s_rows, s_sum = tot(self.src)
        o_rows, o_sum = tot(self.out)
        h_rows, h_sum = tot(self.hold)
        d_rows, d_sum = s_rows - o_rows - h_rows, s_sum - o_sum - h_sum
        ok = d_rows == 0 and d_sum == 0
        print(f'Сверка: {self.title}')
        for label, xs in (('Вход', self.src), ('Результат', self.out), ('Отложено', self.hold)):
            for n, r, a in xs:
                print(f'  {label:<10} {n:<40} строк {r:>7}   сумма {fmt(a):>18}')
        print(f'  ИТОГО вход {s_rows} строк / {fmt(s_sum)};  результат {o_rows} / {fmt(o_sum)};  отложено {h_rows} / {fmt(h_sum)}')
        print(f'  Расхождение: строк {d_rows}, сумма {fmt(d_sum)}')
        print('  ПРОШЛО' if ok else '  НЕ ПРОШЛО — найти потерянные/задвоенные строки до сдачи')
        self.ok = ok
        return ok

    def exit(self):
        sys.exit(0 if getattr(self, 'ok', self.report()) else 1)


if __name__ == '__main__':
    print(__doc__)
