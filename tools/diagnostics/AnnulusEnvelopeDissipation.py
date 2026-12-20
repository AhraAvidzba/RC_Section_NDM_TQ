"""Локальная фаза продолжения по диссипации одноосных огибающих ASD."""

import numpy as np


class EnvelopeDissipation:
    """Интегрирует работу огибающих за вычетом их обратимой энергии."""

    def __init__(self, measure_witness, area_weights):
        self.witness = measure_witness
        self.model = model = measure_witness.model
        self.weights = np.tile(area_weights, 3) / (3. * area_weights.sum())
        self.branches = []
        for key in ('T', 'C'):
            strain, nominal, effective, *_ = model.laws[key]
            spacing = np.diff(strain)
            assert np.all(spacing > 0.) and strain[0] == nominal[0] == effective[0] == 0.
            derivative_s = np.diff(nominal) / spacing
            derivative_q = np.diff(effective) / spacing
            for end in (slice(1, None), slice(None, -1)):
                rate = nominal[end] - (derivative_s * effective[end] + derivative_q * nominal[end]) / (2. * model.E)
                assert min(rate) >= -1.e-10 * max(nominal), 'Диссипация одноосной огибающей убывает.'
            work = np.r_[0., np.cumsum(.5 * (nominal[:-1] + nominal[1:]) * spacing)]
            self.branches.append((strain, nominal, effective, work))

    def density(self, measures):
        """Читает обе ветви, считая координату насыщенной за последним узлом диаграммы."""
        energy = np.zeros(len(measures))
        for index, (strain, nominal, effective, work) in enumerate(self.branches):
            x = np.clip(measures[:, index], strain[0], strain[-1])
            left = np.searchsorted(strain, x, side='right').clip(1, len(strain) - 1) - 1
            s = np.interp(x, strain, nominal)
            q = np.interp(x, strain, effective)
            energy += work[left] + .5 * (nominal[left] + s) * (x - strain[left]) - s * q / (2. * self.model.E)
        return energy

    def phase(self, operators, current, forward, physical_basis, width):
        """Линеаризует координату на малой читающей пробе со стороны движения."""
        sample = operators @ (current + .125 * width * forward)
        derivative = np.empty_like(sample)
        step = 1.e-9
        for component in range(6):
            shifted = sample.copy()
            shifted[:, component] += step
            plus = self.density(self.model.evaluate_strain(shifted)[-1])
            shifted[:, component] -= 2. * step
            minus = self.density(self.model.evaluate_strain(shifted)[-1])
            derivative[:, component] = (plus - minus) / (2. * step)
        gradient = np.einsum('p,pc,pci->i', self.weights, derivative, operators, optimize=True)
        rate = float(gradient @ forward)
        norm = np.linalg.norm(gradient @ physical_basis)
        if norm <= 0. or rate <= np.sqrt(np.finfo(float).eps) * norm:
            return None, None
        return gradient / rate, dict(rate=rate, alignment=float(rate / norm))

    def increment(self, strain, audit=False):
        """Измеряет приращение к принятой истории и сверяет его по запросу с OpenSees."""
        previous = self.density(self.model.measures)
        measures = self.model.evaluate_strain(strain)[-1]
        change = float(self.weights @ (self.density(measures) - previous))
        if audit:
            # Стрессовый расчёт уже выполнил пробу в том же поле без фиксации истории.
            native = np.asarray([self.witness.native_measures(i) for i in range(len(measures))])
            np.testing.assert_allclose(measures, native, atol=1.e-10, rtol=0.)
            actual = float(self.weights @ (self.density(native) - previous))
            np.testing.assert_allclose(change, actual, atol=1.e-10, rtol=0.)
        return change
