"""Reference values of the XLRisk self tests of version 1.3 (distributions and quantiles).

Run it outside Excel, with Python 3 alone (no third-party packages):

    python tests/reference/distributions_reference.py

It prints the cumulative probabilities and the quantiles that Source/SelfTests.bas checks for
the Poisson and the negative binomial distributions, and the exact mean and variance of the
models simulated by those tests. Like mrg32k3a_reference.py, it is the way to verify a
reference value without trusting the add-in.
"""
import math

# Cumulative probabilities are sums of probabilities computed in logarithms, so that the
# large means used by the tests (Poisson of 5,000) do not overflow or underflow.


def poisson_log_pmf(k, mean):
    return k * math.log(mean) - math.lgamma(k + 1) - mean


def poisson_cdf(k, mean):
    """P(X <= k) for X a Poisson variable of mean `mean`."""
    return sum(math.exp(poisson_log_pmf(i, mean)) for i in range(k + 1))


def negbinom_log_pmf(k, successes, p):
    """Log probability of k failures before the `successes`-th success."""
    return (math.lgamma(successes + k) - math.lgamma(successes) - math.lgamma(k + 1)
            + successes * math.log(p) + k * math.log1p(-p))


def negbinom_cdf(k, successes, p):
    return sum(math.exp(negbinom_log_pmf(i, successes, p)) for i in range(k + 1))


def quantile(cdf, probability, limit=100000):
    """Smallest k with P(X <= k) >= probability."""
    k = 0
    while cdf(k) < probability and k < limit:
        k += 1
    return k


def section(title):
    print()
    print(title)
    print("-" * len(title))


section("Poisson: P(X <= k)")
for mean, values in ((5, (3, 4, 5, 6, 15, 16)), (31, (29, 30, 31)),
                     (200, (197, 198, 199, 200, 201)), (5000, (4997, 4998, 4999, 5000))):
    print(f"mean {mean}: " + "  ".join(f"F({k}) = {poisson_cdf(k, mean):.10f}" for k in values))

section("Poisson quantiles: smallest k with P(X <= k) >= U")
for mean, u in ((5, 0.006737), (5, 0.006739), (5, 0.4404), (5, 0.4406), (5, 0.99999),
                (31, 0.5), (200, 0.001), (200, 0.49), (200, 0.5), (200, 0.999), (5000, 0.5)):
    print(f"PoissonQuantile({mean}, {u}) = {quantile(lambda k: poisson_cdf(k, mean), u)}")

section("Negative binomial, 5 successes with probability 0.4: P(X <= k)")
for k in (3, 4, 5, 6, 7, 8, 15):
    print(f"F({k}) = {negbinom_cdf(k, 5, 0.4):.8f}")
for u in (0.05, 0.5, 0.9, 0.999):
    print(f"NegBinomialQuantile(5, 0.4, {u}) = "
          f"{quantile(lambda k: negbinom_cdf(k, 5, 0.4), u)}")

section("Exact mean and variance of the simulated models")
print(f"Poisson(200):                 mean 200        variance 200")
print(f"Student t, 5 degrees of free: mean 0          variance {5 / 3:.6f}")
print(f"Logistic(100, 10):            mean 100        standard deviation {10 * math.pi / math.sqrt(3):.6f}")
print(f"Gumbel(100, 10), location 100: mean {100 + 10 * 0.5772156649015329:.6f}  standard deviation {10 * math.pi / math.sqrt(6):.6f}")
print(f"Chi-square, 8 degrees of fr:  mean 8          variance 16")
print(f"Integer uniform 1 to 6:       mean 3.5        variance {(6 * 6 - 1) / 12:.6f}")
print(f"Geometric(0.25):              mean 3          variance 12")
print(f"Negative binomial(5, 0.4):    mean 7.5        variance {5 * 0.6 / 0.4 ** 2:.6f}")
weights = (1, 2, 3, 2, 1)
bins = len(weights)
mean_hist = sum(w * (i - 0.5) * 100 / bins for i, w in enumerate(weights, 1)) / sum(weights)
var_hist = sum(w * ((i - 0.5) * 100 / bins) ** 2 for i, w in enumerate(weights, 1)) / sum(weights)
var_hist += sum(w * (100 / bins) ** 2 / 12 for w in weights) / sum(weights) - mean_hist ** 2
print(f"Histogram(0, 100, {{1,2,3,2,1}}): mean {mean_hist:.6f}   variance {var_hist:.6f}")
print(f"PERT(5, 5, 10):               mean {35 / 6:.6f}")
print(f"PERT(5, 10, 10):              mean {55 / 6:.6f}")
print(f"Triangular(5, 5, 10):         mean {20 / 3:.6f}")
