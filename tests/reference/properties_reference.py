"""Reference values of the XLRisk self tests of version 1.4 (property functions and RiskLogNorm).

Run it outside Excel, with Python 3 alone (no third-party packages):

    python tests/reference/properties_reference.py

It prints the exact means of the truncated distributions that Source/SelfTests.bas checks, the
means that the add-in computes outside a simulation (the average of the inverse cumulative
distribution over 400 points between the limits, as ClsDraw does) and the parameters of Ln(X)
that RiskLogNorm uses with the setting @RISK.
"""
import math
from statistics import NormalDist

POINTS = 400


def midpoint_mean(inverse, p_low, p_high):
    """Mean as ClsDraw computes it: the inverse at the centers of 400 equal steps."""
    return sum(inverse(p_low + (k + 0.5) / POINTS * (p_high - p_low)) for k in range(POINTS)) / POINTS


def integrate(f, a, b, n=200000):
    h = (b - a) / n
    return h * sum(f(a + (i + 0.5) * h) for i in range(n))


def beta23_pdf(x):
    return 12.0 * x * (1.0 - x) ** 2


def beta23_cdf(x):
    return 6 * x ** 2 - 8 * x ** 3 + 3 * x ** 4


def beta23_inverse(p):
    lo, hi = 0.0, 1.0
    for _ in range(100):
        mid = (lo + hi) / 2
        if beta23_cdf(mid) < p:
            lo = mid
        else:
            hi = mid
    return (lo + hi) / 2


def main():
    std = NormalDist()
    print("RiskNormal(0, 1, RiskTruncate(0, ))")
    print("  exact mean      ", 2 * std.pdf(0))
    print("  add-in (400 pt) ", midpoint_mean(std.inv_cdf, 0.5, 1 - 1e-12))

    print("RiskExpon(10, RiskTruncate(, 10))")
    exact = 10 - 10 * math.exp(-1) / (1 - math.exp(-1))
    print("  exact mean      ", exact)
    print("  add-in (400 pt) ", midpoint_mean(lambda p: -10 * math.log(1 - p), 0.0, 1 - math.exp(-1)))

    print("RiskBeta(2, 3, RiskTruncate(0.2, 0.8))")
    mass = beta23_cdf(0.8) - beta23_cdf(0.2)
    print("  exact mean      ", integrate(lambda x: x * beta23_pdf(x), 0.2, 0.8) / mass)
    print("  add-in (400 pt) ", midpoint_mean(beta23_inverse, beta23_cdf(0.2), beta23_cdf(0.8)))

    print("RiskStudent(5, RiskTruncate(-3, 3)): 0 by symmetry")
    print("RiskUniform(0, 10, RiskTruncate(2, )): (2 + 10) / 2 =", 6.0)

    print("RiskLogNorm(100, 10) with the setting @RISK")
    ratio = (10 / 100) ** 2
    sigma = math.sqrt(math.log(1 + ratio))
    mu = math.log(100) - 0.5 * math.log(1 + ratio)
    print("  mu, sigma of Ln(X)", mu, sigma)
    print("  mean, stdev of X  ", math.exp(mu + sigma ** 2 / 2),
          math.sqrt((math.exp(sigma ** 2) - 1) * math.exp(2 * mu + sigma ** 2)))
    print("RiskLogNorm(0, 0.25) with the setting LN: mean", math.exp(0.25 ** 2 / 2))


if __name__ == "__main__":
    main()
