"""Deterministic, student-held-out linear regression for complete exam histories."""
from dataclasses import dataclass, field
import math

import numpy as np
import pandas as pd

SEED = 20261219
MIN_COMPLETE = 10
RATE = "总得分率"
FORECAST_COLUMNS = ["学号", "班级", "最近前一次得分率", "最近一次得分率", "下次预测得分率", "超出范围"]


def _empty_forecast():
    return pd.DataFrame(columns=FORECAST_COLUMNS)


@dataclass(frozen=True)
class Prediction:
    ok: bool
    reason: str
    batches: tuple[str, ...]
    eligible_count: int = 0
    train_count: int = 0
    test_count: int = 0
    r2: float | None = None
    mae: float | None = None
    intercept: float | None = None
    coefficients: tuple[float, float] | None = None
    forecast: pd.DataFrame = field(default_factory=_empty_forecast)
    seed: int = SEED
    train_ids: tuple[str, ...] = ()
    test_ids: tuple[str, ...] = ()
    design_rank: int | None = None
    r2_note: str = ""


def predict(ranks: pd.DataFrame, batch_order) -> Prediction:
    """Fit on the two earlier rates and evaluate the third on held-out students.

    Extrapolate on the same fit with rates from the latest two batches. Input
    ranks must mark incomplete exams with a null total rate. Outputs are ratios
    (not percentage points). Do not clip predictions or evaluation statistics;
    show any out-of-domain prediction as flagged extrapolation instead.
    """
    batches = tuple(dict.fromkeys(batch_order))[-3:]
    if len(batches) < 3:
        return Prediction(False, f"需要至少 3 个有序批次，目前只有 {len(batches)} 个。", batches)

    cols = ["考试批次", "学号", "班级", RATE]
    present = ranks.loc[ranks["考试批次"].isin(batches), cols].copy()
    present[RATE] = pd.to_numeric(present[RATE], errors="coerce")
    complete = present[present[RATE].between(0, 1)].copy()
    if complete.duplicated(["考试批次", "学号"]).any():
        return Prediction(False, "同一学号同一批次存在多条完整排名记录，不能可靠配对。", batches)

    wide = complete.pivot(index="学号", columns="考试批次", values=RATE).reindex(columns=batches).sort_index()
    eligible = wide.dropna()
    n = len(eligible)
    if n < MIN_COMPLETE:
        return Prediction(False, f"最近 3 个批次均科目齐全的学生至少需 {MIN_COMPLETE} 人，目前 {n} 人。",
                          batches, eligible_count=n)

    permutation = np.random.default_rng(SEED).permutation(n)
    test_count = max(2, math.ceil(n * .20))
    test = eligible.iloc[permutation[:test_count]]
    train = eligible.iloc[permutation[test_count:]]
    x_train, x_test = (_design(x.iloc[:, :2]) for x in (train, test))
    y_train, y_test = (x.iloc[:, 2].to_numpy(dtype=float) for x in (train, test))
    beta, _, design_rank, _ = np.linalg.lstsq(x_train, y_train, rcond=None)
    residual = y_test - x_test @ beta
    sst = float(np.sum((y_test - y_test.mean()) ** 2))
    constant_target = np.ptp(y_test) <= 1e-12
    r2 = None if constant_target else 1 - float(np.sum(residual ** 2)) / sst
    mae = float(np.abs(residual).mean())

    latest = wide.loc[:, list(batches[-2:])].dropna()
    forecast = _design(latest) @ beta
    # Harmless machine rounding should not flag exactly 0 or 1 as extrapolation.
    forecast[np.isclose(forecast, 0, rtol=0, atol=1e-12)] = 0
    forecast[np.isclose(forecast, 1, rtol=0, atol=1e-12)] = 1
    classes = complete[complete["考试批次"] == batches[-1]].set_index("学号")["班级"]
    predicted = pd.DataFrame({
        "学号": latest.index,
        "班级": classes.reindex(latest.index).to_numpy(),
        "最近前一次得分率": latest.iloc[:, 0].to_numpy(),
        "最近一次得分率": latest.iloc[:, 1].to_numpy(),
        "下次预测得分率": forecast,
        "超出范围": (forecast < 0) | (forecast > 1),
    }, columns=FORECAST_COLUMNS)
    return Prediction(
        ok=True, reason="", batches=batches, eligible_count=n, train_count=len(train),
        test_count=len(test), r2=r2, mae=mae, intercept=float(beta[0]),
        coefficients=(float(beta[1]), float(beta[2])), forecast=predicted,
        train_ids=tuple(train.index), test_ids=tuple(test.index), design_rank=int(design_rank),
        r2_note="测试集目标得分率没有变化，R² 不定义。" if constant_target else "",
    )


def _design(two_rates):
    return np.column_stack([np.ones(len(two_rates)), two_rates.to_numpy(dtype=float)])
