import unittest
import torch as th
from alg_zoo.architectures import DistRNN
from helpers import prepare_analysis_model

class ScalingTests(unittest.TestCase):
    def test_hidden_and_output_equivalence_with_biases(self):
        th.manual_seed(7)
        original = DistRNN(16, 10, bias=True).double()
        before = {k: v.clone() for k, v in original.state_dict().items()}
        scaled = prepare_analysis_model(original, 'scaled')
        x = th.rand(64, 10, dtype=th.float64) * 10
        h = original.rnn(x.unsqueeze(-1))[0]
        hs = scaled.rnn(x.unsqueeze(-1))[0]
        d = original.rnn.weight_ih_l0[:, 0].abs()
        th.testing.assert_close(hs, h / d, rtol=1e-10, atol=1e-10)
        th.testing.assert_close(scaled(x), original(x), rtol=1e-10, atol=1e-10)
        th.testing.assert_close(scaled.linear.bias, original.linear.bias, rtol=0, atol=0)
        th.testing.assert_close(scaled.rnn.weight_hh_l0.diag(), original.rnn.weight_hh_l0.diag())
        for name, value in original.state_dict().items():
            th.testing.assert_close(value, before[name], rtol=0, atol=0)
            th.testing.assert_close(scaled.analysis_original_state_dict[name], before[name], rtol=0, atol=0)
        self.assertTrue(th.all(scaled.rnn.weight_ih_l0.abs() == 1))

    def test_unscaled_copy_preserves_original_factors_separately(self):
        original = DistRNN(16, 10)
        copy = prepare_analysis_model(original, 'unscaled')
        self.assertTrue(th.all(copy.analysis_scale_factors == 1))
        th.testing.assert_close(copy.analysis_original_state_dict['rnn.weight_ih_l0'], original.rnn.weight_ih_l0)
        with th.no_grad():
            copy.rnn.weight_ih_l0.add_(1)
        self.assertFalse(th.equal(copy.rnn.weight_ih_l0, original.rnn.weight_ih_l0))
        th.testing.assert_close(copy.analysis_original_state_dict['rnn.weight_ih_l0'], original.rnn.weight_ih_l0)

if __name__ == '__main__':
    unittest.main()
