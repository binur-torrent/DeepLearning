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
    """y_true, y_pred: lists of 0 (benign) / 1 (attack).
    Return dict with keys: precision, recall, f1, fpr.
    If a denominator is 0, return 0.0 for that metric."""
    raise NotImplementedError  # your code here


def test_1():
    m = metrics([1, 0, 0, 1, 1, 0, 0, 0], [1, 0, 1, 1, 0, 0, 0, 0])
    assert math.isclose(m["precision"], 2 / 3) and math.isclose(m["recall"], 2 / 3)
    assert math.isclose(m["f1"], 2 / 3) and math.isclose(m["fpr"], 0.2)
    lazy = metrics([1] + [0] * 99, [0] * 100)  # "always benign" on 1% attacks
    assert lazy == {"precision": 0.0, "recall": 0.0, "f1": 0.0, "fpr": 0.0}


# ---------------------------------------------------------------------------
# Challenge 2 (Easy, 10 pts) · Smells Phishy
# ---------------------------------------------------------------------------
def url_features(url):
    """Return dict: length (len of url), host_dots (dots in the hostname),
    has_at ('@' in url), has_ip (hostname is an IPv4 address),
    digit_ratio (digits / length, rounded to 3 decimals)."""
    raise NotImplementedError  # your code here


def test_2():
    a = url_features("http://192.168.0.1/login")
    assert a["has_ip"] and a["host_dots"] == 3 and not a["has_at"]
    b = url_features("http://paypal.com@evil.tk/")
    assert b["has_at"] and b["host_dots"] == 1 and not b["has_ip"]
    c = url_features("https://secure-paypal.example.com/login")
    assert c["host_dots"] == 2 and c["length"] == 39 and c["digit_ratio"] == 0.0


# ---------------------------------------------------------------------------
# Challenge 3 (Medium, 20 pts) · Spot the Leak
# ---------------------------------------------------------------------------
def leaked_rows(train, test):
    """train, test: lists of tuples (feature rows).
    Return how many TEST rows also appear in TRAIN."""
    raise NotImplementedError  # your code here


def test_3():
    assert leaked_rows([(1, 2), (3, 4)], [(1, 2), (5, 6), (3, 4)]) == 2
    assert leaked_rows([(1, 2)], [(9, 9)]) == 0
    big_train = [(i, i) for i in range(200000)]
    assert leaked_rows(big_train, [(5, 5), (-1, -1)]) == 1  # must be fast


# ---------------------------------------------------------------------------
# Challenge 4 (Medium, 20 pts) · Session-Safe Split
# ---------------------------------------------------------------------------
def session_split(session_ids, test_fraction, seed=0):
    """session_ids[i] is the session of row i.
    Return (train_idx, test_idx): lists of row indices so that NO session
    appears in both. About test_fraction of the SESSIONS go to test
    (at least 1 session). Use random.Random(seed) on the sorted unique sessions."""
    raise NotImplementedError  # your code here


def test_4():
    ids = ["a", "a", "b", "c", "c", "c", "d", "e", "e", "f"]
    tr, te = session_split(ids, 0.34)
    assert tr and te and sorted(tr + te) == list(range(10))
    assert not ({ids[i] for i in tr} & {ids[i] for i in te})
    assert len({ids[i] for i in te}) == 2
    assert session_split(ids, 0.34, seed=1) == session_split(ids, 0.34, seed=1)


# ---------------------------------------------------------------------------
# Challenge 5 (Medium, 20 pts) · The SOC Alert Budget
# ---------------------------------------------------------------------------
def best_threshold(scores, labels, max_fpr):
    """A sample is flagged if score >= threshold. Choose the threshold (one of
    the values in scores) that gives the highest recall while FPR <= max_fpr.
    On equal recall, prefer the higher threshold (fewer alerts)."""
    raise NotImplementedError  # your code here


def test_5():
    s = [0.95, 0.9, 0.8, 0.7, 0.6, 0.5, 0.4, 0.3, 0.2, 0.1]
    y = [1, 1, 0, 1, 0, 0, 1, 0, 0, 0]
    assert best_threshold(s, y, 0.2) == 0.7
    assert best_threshold(s, y, 0.0) == 0.9


# ---------------------------------------------------------------------------
# Challenge 6 (Hard, 30 pts) · Slip Past the Detector (toy, controlled setting)
# ---------------------------------------------------------------------------
def min_eps(w, b, x):
    """Toy linear detector: score = w.x + b, flagged malicious if score > 0.
    The attacker may change every feature by at most eps (L-infinity bound).
    Return the smallest eps that makes the score <= 0 (0.0 if already <= 0)."""
    raise NotImplementedError  # your code here


def perturb(w, b, x, eps):
    """Return x_adv: move each feature by eps in the direction that lowers the
    score the most (the sign trick behind FGSM)."""
    raise NotImplementedError  # your code here


def test_6():
    w, b, x = [1, 2, -1], -1, [2, 1, 0]  # score = 3 -> malicious
    assert math.isclose(min_eps(w, b, x), 0.75)
    xa = perturb(w, b, x, 1.0)
    assert xa == [1.0, 0.0, 1.0]
    assert sum(wi * v for wi, v in zip(w, xa)) + b <= 0
    xb = perturb(w, b, x, 0.5)
    assert sum(wi * v for wi, v in zip(w, xb)) + b > 0
    assert min_eps(w, b, [0, 0, 5]) == 0.0


# ---------------------------------------------------------------------------
CHALLENGES = [
    ("1 The Lazy IDS", 10, test_1),
    ("2 Smells Phishy", 10, test_2),
    ("3 Spot the Leak", 20, test_3),
    ("4 Session-Safe Split", 20, test_4),
    ("5 The SOC Alert Budget", 20, test_5),
    ("6 Slip Past the Detector", 30, test_6),
]

if __name__ == "__main__":
    total = 0
    for name, pts, fn in CHALLENGES:
        try:
            fn()
            total += pts
            print(f"PASS  {name}  +{pts}")
        except NotImplementedError:
            print(f"TODO  {name}")
        except AssertionError:
            print(f"FAIL  {name}  (a test did not pass)")
        except Exception as e:
            print(f"ERROR {name}: {type(e).__name__}: {e}")
    print(f"\nBug bounty: {total} / {sum(p for _, p, _ in CHALLENGES)}")
