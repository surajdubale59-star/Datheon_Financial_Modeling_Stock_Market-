#!/usr/bin/env python3
"""
Modern Portfolio Theory (Markowitz) & Monte Carlo Value-at-Risk Simulator
=========================================================================
* 5 asset classes via liquid ETFs: Equities, Tech, Gold, Real-estate REITs, Government bonds
* 5 years of daily returns -> annualised mean vector and covariance matrix
* 10,000 Monte Carlo random portfolios -> efficient-frontier cloud
* scipy.optimize (SLSQP) -> exact Maximum-Sharpe and Minimum-Volatility portfolios + frontier curve
* 1-day 95% / 99% VaR and CVaR (Expected Shortfall): Historical, Parametric (normal) and Monte Carlo
* Capital allocation in currency for the hypothetical pool (default 100,000)

Run:
    pip install yfinance scipy pandas numpy matplotlib plotly openpyxl
    python portfolio_var.py                    # US ETFs, $100,000
    python portfolio_var.py --market india     # Indian ETFs, Rs 1,00,000
    python portfolio_var.py --demo             # offline test with SYNTHETIC data (not real results)
"""
import argparse
import os
import numpy as np
import pandas as pd
from scipy.optimize import minimize
from scipy.stats import norm

PRESETS = {
    "us": dict(assets={"Equities (S&P 500)": "SPY", "Tech ETF (Nasdaq-100)": "QQQ", "Gold": "GLD",
                       "Real Estate REITs": "VNQ", "Government Bonds (20Y+ UST)": "TLT"},
               rf=0.04, ccy="$"),
    "india": dict(assets={"Equities (Nifty 50)": "NIFTYBEES.NS", "Tech ETF (Nifty IT)": "ITBEES.NS",
                          "Gold": "GOLDBEES.NS", "Real Estate REIT (Embassy)": "EMBASSY.NS",
                          "Government Bonds (Gilt)": "LTGILTBEES.NS"},
                  rf=0.065, ccy="Rs "),
}
TRADING_DAYS = 252


# ----------------------------------------------------------------------------
# DATA
# ----------------------------------------------------------------------------
def download_prices(tickers, start, end):
    import yfinance as yf
    df = yf.download(list(tickers), start=start, end=end, auto_adjust=True, progress=False)["Close"]
    if isinstance(df, pd.Series):
        df = df.to_frame()
    df = df[list(tickers)].dropna()
    if df.empty:
        raise RuntimeError("No price data returned - check tickers / internet.")
    return df


def synthetic_prices(tickers, start, end, seed=11):
    """Offline correlated GBM prices. FOR TESTING THE CODE ONLY."""
    rng = np.random.default_rng(seed)
    idx = pd.bdate_range(start, end)
    mu = np.array([0.11, 0.15, 0.08, 0.06, 0.02]) / TRADING_DAYS
    vol = np.array([0.16, 0.22, 0.14, 0.19, 0.14]) / np.sqrt(TRADING_DAYS)
    corr = np.array([[1, .85, .0, .6, -.3], [.85, 1, .0, .5, -.3], [0, 0, 1, .1, .2],
                     [.6, .5, .1, 1, .2], [-.3, -.3, .2, .2, 1]])
    cov = corr * np.outer(vol, vol)
    r = rng.multivariate_normal(mu, cov, size=len(idx))
    return pd.DataFrame(100 * np.exp(np.cumsum(r, axis=0)), index=idx, columns=tickers)


# ----------------------------------------------------------------------------
# PORTFOLIO MATHS
# ----------------------------------------------------------------------------
def perf(w, mu, cov, rf):
    ret = float(w @ mu)
    vol = float(np.sqrt(w @ cov @ w))
    return ret, vol, (ret - rf) / vol


def monte_carlo_frontier(mu, cov, rf, n, rng):
    W = rng.dirichlet(np.ones(len(mu)), size=n)
    rets = W @ mu
    vols = np.sqrt(np.einsum("ij,jk,ik->i", W, cov, W))
    return W, rets, vols, (rets - rf) / vols


def optimise(mu, cov, rf, max_w=1.0):
    n = len(mu)
    x0 = np.ones(n) / n
    bounds = [(0.0, max_w)] * n
    cons = [{"type": "eq", "fun": lambda w: w.sum() - 1}]
    ms = minimize(lambda w: -perf(w, mu, cov, rf)[2], x0, method="SLSQP", bounds=bounds, constraints=cons)
    mv = minimize(lambda w: w @ cov @ w, x0, method="SLSQP", bounds=bounds, constraints=cons)
    return ms.x, mv.x


def frontier_curve(mu, cov, w_minvol, max_w=1.0, points=50):
    n = len(mu)
    lo = float(w_minvol @ mu)
    hi = float(mu.max()) if max_w >= 1 else lo * 1.5
    out = []
    for tr in np.linspace(lo, hi, points):
        cons = [{"type": "eq", "fun": lambda w: w.sum() - 1}, {"type": "eq", "fun": lambda w, tr=tr: w @ mu - tr}]
        r = minimize(lambda w: w @ cov @ w, np.ones(n) / n, method="SLSQP", bounds=[(0, max_w)] * n, constraints=cons)
        if r.success:
            out.append((float(np.sqrt(r.fun)), tr))
    return pd.DataFrame(out, columns=["Volatility", "Return"])


# ----------------------------------------------------------------------------
# VALUE-AT-RISK
# ----------------------------------------------------------------------------
def var_cvar(port_ret_hist, w, daily_mu, daily_cov, capital, n_sims, rng):
    """Return a DataFrame of 1-day VaR / CVaR (as positive loss fractions and in currency)."""
    rows = []
    m, s = port_ret_hist.mean(), port_ret_hist.std(ddof=1)
    sims = rng.multivariate_normal(daily_mu, daily_cov, size=n_sims) @ w
    for conf in (0.95, 0.99):
        a = 1 - conf
        # historical
        q = np.quantile(port_ret_hist, a)
        h_var, h_es = -q, -port_ret_hist[port_ret_hist <= q].mean()
        # parametric (normal)
        z = norm.ppf(a)
        p_var, p_es = -(m + s * z), -(m - s * norm.pdf(z) / a)
        # monte carlo
        qs = np.quantile(sims, a)
        m_var, m_es = -qs, -sims[sims <= qs].mean()
        for method, v, e in (("Historical", h_var, h_es), ("Parametric (Normal)", p_var, p_es),
                             ("Monte Carlo", m_var, m_es)):
            rows.append(dict(Confidence=f"{conf:.0%}", Method=method, VaR_pct=v, CVaR_pct=e,
                             VaR_amount=v * capital, CVaR_amount=e * capital))
    return pd.DataFrame(rows)


# ----------------------------------------------------------------------------
# REPORTING / CHARTS
# ----------------------------------------------------------------------------
def make_charts(outdir, names, mc_vol, mc_ret, mc_sharpe, frontier, pts, asset_stats, corr, weights_df,
                port_ret_ms, var_ms, title, ccy):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    fig, ax = plt.subplots(1, 2, figsize=(14, 5.5))
    sc = ax[0].scatter(mc_vol * 100, mc_ret * 100, c=mc_sharpe, cmap="viridis", s=6, alpha=.6)
    plt.colorbar(sc, ax=ax[0], label="Sharpe ratio")
    ax[0].plot(frontier.Volatility * 100, frontier.Return * 100, "r-", lw=2, label="Efficient frontier (SLSQP)")
    for lab, (v, r), mk, col in pts:
        ax[0].scatter(v * 100, r * 100, marker=mk, s=160, c=col, edgecolors="k", zorder=5, label=lab)
    ax[0].scatter(asset_stats["Volatility"] * 100, asset_stats["Return"] * 100, marker="x", c="k", s=50)
    for n_ in asset_stats.index:
        ax[0].annotate(n_.split(" (")[0], (asset_stats.loc[n_, "Volatility"] * 100, asset_stats.loc[n_, "Return"] * 100),
                       fontsize=7, xytext=(4, 4), textcoords="offset points")
    ax[0].set_xlabel("Annualised volatility (%)"); ax[0].set_ylabel("Annualised return (%)")
    ax[0].set_title("Efficient Frontier - 10,000 Monte Carlo portfolios"); ax[0].legend(fontsize=7); ax[0].grid(alpha=.3)
    weights_df.T.plot(kind="bar", stacked=True, ax=ax[1], width=.6)
    ax[1].set_title("Target asset weights"); ax[1].set_ylabel("Weight"); ax[1].legend(fontsize=7)
    plt.setp(ax[1].get_xticklabels(), rotation=20)
    plt.tight_layout(); fig.savefig(os.path.join(outdir, "efficient_frontier.png"), dpi=150); plt.close(fig)

    fig, ax = plt.subplots(figsize=(9, 5))
    ax.hist(port_ret_ms * 100, bins=60, color="#4C78A8", alpha=.8)
    for _, r in var_ms[var_ms.Method == "Historical"].iterrows():
        ax.axvline(-r.VaR_pct * 100, ls="--", c="orange" if r.Confidence == "95%" else "red",
                   label=f"{r.Confidence} hist. VaR = {r.VaR_pct:.2%}")
    ax.set_title("Max-Sharpe portfolio: distribution of daily returns"); ax.set_xlabel("Daily return (%)")
    ax.legend(); ax.grid(alpha=.3); plt.tight_layout(); fig.savefig(os.path.join(outdir, "var_histogram.png"), dpi=150)
    plt.close(fig)

    try:
        import plotly.graph_objects as go
        f1 = go.Figure()
        f1.add_trace(go.Scatter(x=mc_vol, y=mc_ret, mode="markers", name="10,000 random portfolios",
                                marker=dict(color=mc_sharpe, colorscale="Viridis", size=4, opacity=.6,
                                            colorbar=dict(title="Sharpe")),
                                hovertemplate="Vol %{x:.2%}<br>Return %{y:.2%}<extra></extra>"))
        f1.add_trace(go.Scatter(x=frontier.Volatility, y=frontier.Return, mode="lines", name="Efficient frontier",
                                line=dict(color="red", width=3)))
        symbols = {"star": "star", "diamond": "diamond", "square": "square"}
        for lab, (v, r), mk, col in pts:
            f1.add_trace(go.Scatter(x=[v], y=[r], mode="markers", name=lab,
                                    marker=dict(size=16, symbol=symbols.get(mk_p(mk), "star"), color=col,
                                                line=dict(color="black", width=1))))
        f1.add_trace(go.Scatter(x=asset_stats.Volatility, y=asset_stats.Return, mode="markers+text", name="Individual assets",
                                text=[n_.split(" (")[0] for n_ in asset_stats.index], textposition="top right",
                                marker=dict(symbol="x", size=10, color="black")))
        f1.update_layout(title="Markowitz Efficient Frontier", xaxis_title="Annualised volatility",
                         yaxis_title="Annualised return", template="plotly_white", height=600,
                         xaxis_tickformat=".0%", yaxis_tickformat=".0%")
        f2 = go.Figure()
        for p in weights_df.columns:
            f2.add_trace(go.Bar(x=weights_df.index, y=weights_df[p], name=p))
        f2.update_layout(barmode="group", title="Target asset weights by portfolio", yaxis_tickformat=".0%",
                         template="plotly_white", height=450)
        f3 = go.Figure(go.Heatmap(z=corr.values, x=list(corr.columns), y=list(corr.index), zmin=-1, zmax=1,
                                  colorscale="RdBu", text=np.round(corr.values, 2), texttemplate="%{text}"))
        f3.update_layout(title="Correlation matrix (daily returns)", height=500)
        f4 = go.Figure(go.Histogram(x=port_ret_ms, nbinsx=70, marker_color="#4C78A8"))
        for _, r in var_ms[var_ms.Method == "Historical"].iterrows():
            f4.add_vline(x=-r.VaR_pct, line_dash="dash", line_color="orange" if r.Confidence == "95%" else "red",
                         annotation_text=f"{r.Confidence} VaR {r.VaR_pct:.2%}")
        f4.update_layout(title="Max-Sharpe portfolio - daily return distribution with historical VaR",
                         xaxis_tickformat=".1%", template="plotly_white", height=450)
        parts = [f.to_html(full_html=False, include_plotlyjs=("cdn" if i == 0 else False))
                 for i, f in enumerate([f1, f2, f3, f4])]
        html = f"<html><head><meta charset='utf-8'><title>{title}</title></head><body style='font-family:Arial;max-width:1100px;margin:auto'><h1>{title}</h1>" + "".join(parts) + "</body></html>"
        open(os.path.join(outdir, "dashboard.html"), "w", encoding="utf-8").write(html)
    except ImportError:
        print("plotly not installed - skipped interactive dashboard.html (pip install plotly)")


def mk_p(m):
    return {"*": "star", "D": "diamond", "s": "square"}.get(m, "star")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--market", choices=list(PRESETS), default="us")
    ap.add_argument("--years", type=int, default=5)
    ap.add_argument("--end", default=str(pd.Timestamp.today().date()))
    ap.add_argument("--capital", type=float, default=100_000)
    ap.add_argument("--rf", type=float)
    ap.add_argument("--n-portfolios", dest="n_port", type=int, default=10_000)
    ap.add_argument("--n-sims", dest="n_sims", type=int, default=100_000, help="Monte Carlo VaR draws")
    ap.add_argument("--max-weight", dest="max_w", type=float, default=1.0, help="cap per asset (1.0 = none)")
    ap.add_argument("--seed", type=int, default=42)
    ap.add_argument("--outdir", default="results_mpt")
    ap.add_argument("--demo", action="store_true", help="SYNTHETIC data (offline code test)")
    a = ap.parse_args()

    pre = PRESETS[a.market]
    rf = pre["rf"] if a.rf is None else a.rf
    ccy = pre["ccy"]
    names, tickers = list(pre["assets"].keys()), list(pre["assets"].values())
    end = pd.Timestamp(a.end)
    start = end - pd.DateOffset(years=a.years)
    os.makedirs(a.outdir, exist_ok=True)
    rng = np.random.default_rng(a.seed)

    print(f"Loading {'SYNTHETIC' if a.demo else 'yfinance'} prices {start.date()} -> {end.date()} ...")
    prices = synthetic_prices(tickers, start, end) if a.demo else download_prices(tickers, start, end)
    prices.columns = names
    rets = prices.pct_change().dropna()
    print(f"{len(rets)} daily observations from {rets.index[0].date()} to {rets.index[-1].date()}")

    mu = (rets.mean() * TRADING_DAYS).values
    cov = (rets.cov() * TRADING_DAYS).values
    asset_stats = pd.DataFrame({"Return": mu, "Volatility": np.sqrt(np.diag(cov))}, index=names)
    asset_stats["Sharpe"] = (asset_stats.Return - rf) / asset_stats.Volatility
    corr = rets.corr()

    W, mc_ret, mc_vol, mc_sharpe = monte_carlo_frontier(mu, cov, rf, a.n_port, rng)
    w_ms, w_mv = optimise(mu, cov, rf, a.max_w)
    w_ew = np.ones(len(mu)) / len(mu)
    best_mc = W[mc_sharpe.argmax()]
    frontier = frontier_curve(mu, cov, w_mv, a.max_w)

    ports = {"Max Sharpe": w_ms, "Min Volatility": w_mv, "Equal Weight": w_ew}
    summary, weights = [], pd.DataFrame(index=names)
    for k, w in ports.items():
        r, v, s = perf(w, mu, cov, rf)
        summary.append(dict(Portfolio=k, ExpReturn=r, Volatility=v, Sharpe=s))
        weights[k] = w
    summary.append(dict(Portfolio="Best of 10,000 random (MC)", ExpReturn=float(best_mc @ mu),
                        Volatility=float(np.sqrt(best_mc @ cov @ best_mc)), Sharpe=float(mc_sharpe.max())))
    summary = pd.DataFrame(summary).set_index("Portfolio")
    alloc = weights * a.capital

    daily_mu, daily_cov = rets.mean().values, rets.cov().values
    var_tables, port_series = {}, {}
    for k, w in ports.items():
        pr = rets.values @ w
        port_series[k] = pr
        var_tables[k] = var_cvar(pr, w, daily_mu, daily_cov, a.capital, a.n_sims, rng)
    var_all = pd.concat(var_tables, names=["Portfolio", "i"]).reset_index(level=0)

    pts = [("Max Sharpe", (summary.loc["Max Sharpe", "Volatility"], summary.loc["Max Sharpe", "ExpReturn"]), "*", "red"),
           ("Min Volatility", (summary.loc["Min Volatility", "Volatility"], summary.loc["Min Volatility", "ExpReturn"]), "D", "gold"),
           ("Equal Weight", (summary.loc["Equal Weight", "Volatility"], summary.loc["Equal Weight", "ExpReturn"]), "s", "white")]
    title = "MPT Efficient Frontier & Monte Carlo VaR" + ("  [SYNTHETIC DATA]" if a.demo else "")
    make_charts(a.outdir, names, mc_vol, mc_ret, mc_sharpe, frontier, pts, asset_stats, corr, weights,
                port_series["Max Sharpe"], var_tables["Max Sharpe"], title, ccy)

    with pd.ExcelWriter(os.path.join(a.outdir, "portfolio_report.xlsx")) as xw:
        summary.to_excel(xw, sheet_name="Portfolios")
        weights.to_excel(xw, sheet_name="Weights")
        alloc.to_excel(xw, sheet_name="Allocation")
        var_all.to_excel(xw, sheet_name="VaR_CVaR", index=False)
        asset_stats.to_excel(xw, sheet_name="Asset Stats")
        corr.to_excel(xw, sheet_name="Correlation")
        pd.DataFrame(W, columns=names).assign(Return=mc_ret, Volatility=mc_vol, Sharpe=mc_sharpe).to_excel(
            xw, sheet_name="MC 10000", index=False)
        frontier.to_excel(xw, sheet_name="Frontier", index=False)
        if a.demo:
            pd.DataFrame({"WARNING": ["SYNTHETIC DATA - code test only, NOT real results"]}).to_excel(
                xw, sheet_name="WARNING", index=False)

    pd.options.display.float_format = "{:,.4f}".format
    pd.options.display.width = 150
    print("\n" + title + "\n" + "=" * len(title))
    print(f"Risk-free rate used: {rf:.2%} | capital: {ccy}{a.capital:,.0f}\n")
    print("Asset statistics (annualised):\n", asset_stats.to_string())
    print("\nCorrelation matrix:\n", corr.round(2).to_string())
    print("\nPortfolios:\n", summary.to_string())
    print("\nWeights:\n", weights.to_string())
    print(f"\nAllocation ({ccy}):\n", alloc.round(0).to_string())
    for k in ("Max Sharpe", "Min Volatility"):
        print(f"\n1-day VaR / CVaR - {k} portfolio:")
        t = var_tables[k].copy()
        print(t.to_string(index=False))
    print(f"\nSaved to ./{a.outdir}/ (dashboard.html, efficient_frontier.png, var_histogram.png, portfolio_report.xlsx)")


if __name__ == "__main__":
    main()
