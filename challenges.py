"""
DLC · Practice 1 · Security Challenges (LeetCode style)
Implement each function, then run:  python challenges.py
Each solved challenge gives bug bounty points. Pure Python, no installs needed.
"""
import math
import random
import re
from urllib.parse import urlparse


# ---------------------------------------------------------------------------
# Challenge 1 (Easy, 10 pts) · The Lazy IDS
# ---------------------------------------------------------------------------
def metrics(y_true, y_pred):
    tp = sum(t == 1 and p == 1 for t, p in zip(y_true, y_pred))
    fp = sum(t == 0 and p == 1 for t, p in zip(y_true, y_pred))
    fn = sum(t == 1 and p == 0 for t, p in zip(y_true, y_pred))
    tn = sum(t == 0 and p == 0 for t, p in zip(y_true, y_pred))

    precision = tp / (tp + fp) if tp + fp else 0.0
    recall = tp / (tp + fn) if tp + fn else 0.0
    f1 = 2 * precision * recall / (precision + recall) if precision + recall else 0.0
    fpr = fp / (fp + tn) if fp + tn else 0.0

    return {"precision": precision, "recall": recall, "f1": f1, "fpr": fpr}

def test_1():
    m = metrics([1, 0, 0, 1, 1, 0, 0, 0], [1, 0, 1, 1, 0, 0, 0, 0])
    assert math.isclose(m["precision"], 2 / 3) and math.isclose(m["recall"], 2 / 3)
    assert math.isclose(m["f1"], 2 / 3) and math.isclose(m["fpr"], 0.2)
    lazy = metrics([1] + [0] * 99, [0] * 100)  # "always benign" on 1% attacks
    assert lazy == {"precision": 0.0, "recall": 0.0, "f1": 0.0, "fpr": 0.0}

if __name__ == "__main__":
    y_true = [1, 0, 0, 1, 1, 0, 0, 0]
    y_pred = [1, 0, 1, 1, 0, 0, 0, 0]
    print("Example:", metrics(y_true, y_pred))

    lazy_true = [1] + [0] * 99
    lazy_pred = [0] * 100
    accuracy = sum(t == p for t, p in zip(lazy_true, lazy_pred)) / len(lazy_true)
    print("Lazy IDS accuracy:", accuracy)
    print("Lazy IDS metrics:", metrics(lazy_true, lazy_pred))
