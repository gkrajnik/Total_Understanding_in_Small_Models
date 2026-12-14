# Scaling in this OSRP model

## CSV export update

`export_calculation_workbook` now returns a folder of CSV tables rather than an XLSX file. Its name and arguments remain compatible with the notebook. Each input has its own folder under `saved_spreadsheets/<mode>/calculations/`, with one CSV per former worksheet and `index.csv` listing their titles and descriptions. CSV tables contain full-precision calculated values; formulas, display formatting, and embedded heatmaps are not included. Rerun the notebook to update values. `decimals` no longer rounds or formats exported numbers.

Existing XLSX exports have CSV copies in adjacent folders with the same base names. Originals remain available. `convert_saved_csvs.ps1` can repeat this conversion using saved cell values, without recalculating formulas. The workbook-specific descriptions below document the earlier Excel format.

Scaling changes the numerical units assigned to each hidden neuron while preserving the model's input-to-output function in exact arithmetic. This is a positive diagonal change of coordinates for a ReLU RNN. It does not train the network, change the input sequence, or give neurons new learned roles.

## The model being transformed

`example_2nd_argmax()` loads a pretrained, one-layer, scalar-input ReLU RNN with 16 hidden neurons and 10 output scores. In this project the example has no biases. Its equations are:

\[
z_t=W_{hi}x_t+W_{hh}h_{t-1}+b_{ih}+b_{hh},\qquad h_t=\operatorname{ReLU}(z_t)
\]

\[
y=W_{oh}h_T+b_o.
\]

Here `x_t` is one number, `h_t` is the vector of 16 activations, and `y` contains the 10 final logits. The highest logit chooses a position in the input array. `W_hi` is PyTorch's `rnn.weight_ih_l0`, `W_hh` is `rnn.weight_hh_l0`, and `W_oh` is `linear.weight`. Other writing may call the input matrix `W_ih`; the code and this guide use `W_hi` for the same object.

Every matrix row is a receiver and every matrix column is a sender. In `W_hh[j,k]`, Hk sends its previous activation to Hj. H2 means zero-based index 2, the third neuron.

## Choosing the scaling numbers

For each neuron j, the professor's normalization chooses

\[
d_j=|W_{hi}[j,0]|,\qquad D=\operatorname{diag}(d_0,\ldots,d_{15}).
\]

The scalar input means each neuron has exactly one input weight to normalize. We use its absolute value so every divisor is positive and the original weight's sign is preserved. The new hidden coordinates are

\[
h'_t=D^{-1}h_t,\qquad h'_t[j]=h_t[j]/d_j.
\]

If d is small, the corresponding activation becomes larger. If d is large, the activation becomes smaller. The input x itself is unchanged. This is a separate divisor for each neuron, not one common number for the whole network and not a normalization that forces activations into [0,1].

These factors were read from the full-precision weights in the existing unscaled exports. The table is rounded for reading; the workbook stores the underlying numbers.

| Neuron | Original input weight | Original divisor d | Normalized input weight |
|---|---:|---:|---:|
| H0 | 0.06919537 | 0.06919537 | 1 |
| H1 | -10.56479073 | 10.56479073 | -1 |
| H2 | 0.01460713 | 0.01460713 | 1 |
| H3 | -0.12265295 | 0.12265295 | -1 |
| H4 | 10.15697575 | 10.15697575 | 1 |
| H5 | -0.28130466 | 0.28130466 | -1 |
| H6 | -10.99572182 | 10.99572182 | -1 |
| H7 | -13.16869068 | 13.16869068 | -1 |
| H8 | -12.31233406 | 12.31233406 | -1 |
| H9 | -0.22756264 | 0.22756264 | -1 |
| H10 | 0.05984975 | 0.05984975 | 1 |
| H11 | 0.14799705 | 0.14799705 | 1 |
| H12 | 0.29800716 | 0.29800716 | 1 |
| H13 | -0.04701321 | 0.04701321 | -1 |
| H14 | -1.32066262 | 1.32066262 | -1 |
| H15 | -0.11910842 | 0.11910842 | -1 |

## Every parameter transformation

| Quantity | Matrix expression | Individual entry |
|---|---|---|
| Input weights | W_hi' = D^-1 W_hi | W_hi'[j,0] = W_hi[j,0] / d[j] |
| Recurrent weights | W_hh' = D^-1 W_hh D | W_hh'[j,k] = W_hh[j,k] / d[j] * d[k] |
| Input hidden bias | b_ih' = D^-1 b_ih | b_ih'[j] = b_ih[j] / d[j] |
| Recurrent hidden bias | b_hh' = D^-1 b_hh | b_hh'[j] = b_hh[j] / d[j] |
| Output weights | W_oh' = W_oh D | W_oh'[p,k] = W_oh[p,k] * d[k] |
| Output bias | b_o' = b_o | Unchanged |
| Hidden state | h_t' = D^-1 h_t | h_t'[j] = h_t[j] / d[j] |

The exact tensor expressions in `prepare_analysis_model` are:

```python
d = base_model.rnn.weight_ih_l0[:, 0].detach().abs()
W_hi_scaled = W_hi / d[:, None]
W_hh_scaled = W_hh / d[:, None] * d[None, :]
W_oh_scaled = W_oh * d[None, :]
```

`d[:, None]` is a 16-by-1 column, so division scales each receiving row. `d[None, :]` is a 1-by-16 row, so multiplication scales each sending column. These are elementwise operations with broadcasting, equivalent to the diagonal matrix expressions above.

### Why W_hh needs both factors

The sending neuron's activation has already been divided by d[k]. Multiplication by d[k] compensates for that change. Division by d[j] expresses the result in the receiving neuron's new units:

\[
W'_{hh}[j,k]h'_{t-1}[k]
=\left(W_{hh}[j,k]\frac{d_k}{d_j}\right)\frac{h_{t-1}[k]}{d_k}
=\frac{W_{hh}[j,k]h_{t-1}[k]}{d_j}.
\]

Every contribution entering Hj is therefore divided by the same d[j]. Diagonal recurrent weights stay the same mathematically because d[j]/d[j] = 1. Off-diagonal values can grow dramatically or shrink toward zero. Their signs are preserved because all factors are positive. A large normalized recurrent weight is not by itself evidence of a more important connection: its sending activation has different units.

### A worked example from these weights

For the connection **H4 sends to H2**, use row 2, column 4:

- Original recurrent weight: 1.7307186127.
- Receiving divisor d[2]: 0.0146071315.
- Sending factor d[4]: 10.1569757462.
- Multiplier d[4]/d[2]: approximately 695.3436.
- Scaled recurrent weight: approximately 1203.4442 in the float32 model.

The reverse connection **H2 sends to H4** has original weight -0.4923090339 and multiplier approximately 0.00143814, giving approximately -0.0007080083. At two decimal places that small nonzero value can display as 0.00 or -0.00.

For an output example, output 0's weight from H2 changes from approximately -0.9188736677 to -0.0134221083 by multiplication by d[2]. H2's final activation is divided by that same d[2], preserving their product mathematically.

## Why ReLU allows the transformation

For any positive a, ReLU(a z) = a ReLU(z). Equivalently, ReLU(z/d) = ReLU(z)/d for d > 0. Dividing by a positive number preserves whether z is negative, zero or positive.

Assume the previous scaled state satisfies h'_(t-1) = D^-1 h_(t-1). Substituting the transformed weights and biases gives

\[
z'_t=D^{-1}W_{hi}x_t+D^{-1}W_{hh}D(D^{-1}h_{t-1})+D^{-1}(b_{ih}+b_{hh})=D^{-1}z_t.
\]

ReLU then gives h'_t = D^-1 h_t. The notebook starts at h_0 = 0, so the relationship is true initially and remains true at every step by induction. For the output,

\[
y'=W_{oh}D(D^{-1}h_T)+b_o=W_{oh}h_T+b_o=y.
\]

Every logit is preserved, not just the winning position. Exact task accuracy is therefore unchanged. No gradients, optimizer steps or retraining are involved.

Other strictly positive diagonal choices can also preserve a ReLU network's function. Choosing abs(input weight) specifically makes the input weights +/-1 and makes the weights easier to interpret.

## What this means for activation boundaries and heatmaps

A neuron's boundary is where its preactivation equals zero. Positive scaling preserves that neuron's active/inactive status for corresponding hidden states. In a plot using scaled hidden axes, the coefficients and geometric appearance can change because the axes have changed units. It does not introduce a new decision rule for the original input sequence.

Within one neuron, the mathematical activation time course is multiplied by a constant; its timing and zeros are preserved. Comparisons of raw activation sizes between different neurons change, because they have different divisors. Heatmap colors can also change through automatic color limits. Use the numerical values, factors, and labels when comparing modes.

## How the notebook applies it

1. Choose `WEIGHT_MODE = "unscaled"` or `"scaled"` before running setup.
2. `base_model = example_2nd_argmax()` loads the pretrained model.
3. `prepare_analysis_model(base_model, ...)` deep-copies it. The original model is preserved.
4. A snapshot of the original state dictionary is saved on the analysis copy as `analysis_original_state_dict`.
5. Scaled mode applies the transformations above and records its divisors in `analysis_scale_factors`. Unscaled mode records applied divisors of 1 and retains the original parameter snapshot separately.
6. The selected model drives processing graphs, hidden-state calculations and output scores.
7. Exports use `saved_spreadsheets/<mode>/calculations/<input-array>.xlsx`. Exporting the same array replaces the workbook in that mode.

Always make a fresh analysis copy from `base_model` when switching modes. After updating helpers, reload helpers and rerun setup before exporting so the original snapshot is present. The snapshot is analysis metadata, not an extra trained parameter or an entry in the model's state dictionary.

`get_rescaled_weights` and `plot_weights_rescaled` normalize the model supplied to them for a reference plot and do not mutate it. If that supplied model is already normalized, its input magnitudes are 1 and this further normalization changes nothing mathematically. The Excel scaling section instead uses the preserved original snapshot so it can show the factors that produced the selected scaled model.

## Where the numerical evidence appears in Excel

| Tab | What to read |
|---|---|
| Scaling Guide | Mode, source of the original weights, equations and interpretation |
| Rescale Factors | All 16 original input weights and divisors, normalized input weights/biases, applied divisors and selected input weights |
| Scaling Parameters | Every recurrent/output weight with its original value, receiving divisor, sending factor, multiplier, normalized value and selected value |
| Rescaled Recurrent | Normalized matrix linked to the detailed recurrent transformations |
| Rescaled Output | Normalized matrix linked to the detailed output transformations |
| Scaling Hidden States | Original native state, divisor, predicted normalized state, native normalized state, floating-point difference and selected state at each step |
| Scaling Scores | Original native logit, normalized native logit, difference and selected logit |

The numbered tabs continue to describe the selected mode. Scaling reference tabs describe original-to-normalized values in both modes. In an unscaled trace, applied divisors are 1 even though the reference normalization divisors are also displayed. This distinction prevents the misleading appearance that the true original factors were all 1.

Blue cells contain formulas. Numeric cells retain precision; the default two-decimal format only changes display. Select a cell to inspect its formula and underlying numbers. Native PyTorch values and heatmap images are snapshots. Editing cells in Excel does not rerun the model; rerun the notebook for a new trace.

If an analysis model was not created with the updated preparation function, the workbook explicitly labels the supplied model as its reference basis and reports that original provenance is unavailable. It does not reconstruct missing original weights by assuming they were 1.

## Limits and numerical precision

- The derivation requires positive divisors. With d[j] = abs(input weight), a zero input weight makes this particular normalization undefined. The existing preparation check rejects it. This does not imply all possible positive rescalings of such a model are impossible.
- The implemented transform targets a one-layer, unidirectional ReLU RNN. It is not a general tanh, sigmoid, gated-RNN or multilayer normalization routine.
- If a caller supplies a nonzero initial hidden state, it must also supply the transformed state h'_0 = D^-1 h_0. The notebook uses zero.
- Algebraic equivalence does not mean bit-identical floating-point results. Small factors, large multipliers, subtraction and repeated recurrence can amplify rounding. A preactivation near zero or two almost-tied logits can be sensitive to those differences.
- On 128 seeded length-10 sequences drawn uniformly from [0,10), the recovered pretrained float32 weights produced a maximum absolute score difference of 0.0015106201171875 and a maximum hidden-coordinate difference of 0.01171875. No predicted positions changed in that sample. These are observed results, not universal error bounds.
- Applying the transformation in float64 to the same original float32 weights and the same inputs reduced the maximum score difference to approximately 3.78e-12. This separates algebraic correctness from float32 evaluation effects.
- The original weights used for these checks came from an existing unscaled workbook's full-precision numeric cells. Rebuilding the network from them exactly reproduced that workbook's saved native scores. The pretrained model was not retrained or changed.

Implementation: `helpers.py`, especially `prepare_analysis_model`, `_add_scaling_sheets`, and `export_calculation_workbook`. `test_scaling.py` checks hidden/output equivalence with biases, original-model preservation, and the retained source factors.
