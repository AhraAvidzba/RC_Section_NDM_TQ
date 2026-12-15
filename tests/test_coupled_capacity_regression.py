"""ДЛЯ ТЕСТОВ. Отличает максимум в материальной конечной точке от отдельного постпикового механизма."""
from copy import deepcopy
from pathlib import Path
from runpy import run_path
import unittest


EVALUATE = run_path(str(Path(__file__).resolve().parents[1]/'tools/diagnostics/Run-CoupledCapacityRegression.py'))['evaluate']


class TestCapacityClassification(unittest.TestCase):
    """ДЛЯ ТЕСТОВ. Упаковка результата не подменяет критерии материалов и равновесия."""

    def TestInputs(self):
        """Возвращает точное равновесие при достижении сжатия бетона и максимуме в последней точке."""
        case = dict(loads=[0.,0.,0.,10.,0.,0.], path=4, baseline=4., material=2, peak=False)
        record = dict(has_ultimate=True, status='OK', **{'lambda':4.}, peak=4., material_flag=False, limit_kind=0,
            material_use=.995, longitudinal_use=.2, hoop_use=.5, terminal_kind=2, prior_max_use=.9,
            terminal_equilibrium_recorded=True, terminal_lambda=4., comment='Пик ветви; предел деформации бетона при сжатии.',
            area=1., length=1., actual=[0.,0.,0.,40.,0.,0.], target=[0.,0.,0.,40.,0.,0.],
            load_point=[0.,0.,0.,40.,0.,0.])
        return record, case

    def test_terminal_maximum_preserves_material_mechanism(self):
        """ДЛЯ ТЕСТОВ. Конечный материальный максимум допустим в обеих существующих упаковках."""
        for peak in (0.,4.):
            record, case = self.TestInputs()
            record.update(peak=peak, material_flag=not peak, limit_kind=0 if peak else 2)
            self.assertEqual(EVALUATE(record,case,.02),[])

    def test_distinct_post_peak_endpoint_remains_a_mechanism_change(self):
        """ДЛЯ ТЕСТОВ. Более низкая конечная нагрузка не маскируется совпадением материалов."""
        record, case = self.TestInputs()
        record['terminal_lambda']=3.95
        self.assertIn('Изменился определяющий механизм несущей способности.',EVALUATE(record,case,.02))

    def test_invalid_material_or_equilibrium_is_never_accepted(self):
        """ДЛЯ ТЕСТОВ. Проверка упаковки не ослабляет остальные физические условия."""
        changes = [dict(material_use=.98), dict(material_use=1.001), dict(terminal_kind=1),
                   dict(terminal_equilibrium_recorded=False), dict(prior_max_use=1.001),
                   dict(actual=[0.,0.,0.,41.,0.,0.]), dict(peak=4.1),
                   dict(load_point=[0.,0.,0.,41.,0.,0.]), dict(has_ultimate=False,status='TimeOut')]
        for change in changes:
            with self.subTest(change=change):
                record, case = self.TestInputs()
                record.update(deepcopy(change))
                self.assertTrue(EVALUATE(record,case,.02))


if __name__ == '__main__':
    unittest.main()
