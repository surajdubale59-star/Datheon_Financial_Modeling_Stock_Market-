#!/usr/bin/env python3
"""
Algorithmic Technical Indicator Screener & Quantitative Backtesting Engine
==========================================================================
Strategy (long-only, daily OHLCV, 10 liquid stocks, 3-year test window)

  Trend      : EMA(50) vs EMA(200)  -> "uptrend" when EMA50 > EMA200
  Entry      : Golden Cross (EMA50 crosses above EMA200), OR a pull-back recovery
               (RSI(14) crosses back above `rsi_reentry` while still in uptrend),
               AND RSI(14) < `rsi_overbought` (overbought filter, no chasing)
  Exit       : Death cross (EMA50 < EMA200), OR RSI(14) >= `rsi_exit` (extreme overbought),
               OR hard 2% stop-loss from entry price (checked intraday on the Low)
  Execution  : signals are computed at the CLOSE of day t and filled at the OPEN of day t+1
               (no look-ahead bias). Stops fill at the stop price (or the open if it gaps below).
  Sizing     : risk `risk_pct` of equity per trade with a `stop_pct` stop,
               capped at `max_alloc` of equity per stock (default 1% risk, 10% cap).
  Costs      : commission + slippage per side (defaults 0.05% + 0.05%).
  Benchmark  : buy-and-hold S&P 500 (^GSPC) or Nifty 50 (^NSEI); also equal-weight
               buy-and-hold of the same 10 stocks for reference.

Outputs (in --outdir): equity_curve.html (interactive), equity_curve.png,
                       backtest_report.xlsx, trades.csv, metrics.csv

Run:
    pip install yfinance pandas numpy matplotlib plotly openpyxl
    python backtest.py                      # US: 10 large caps vs S&P 500
    python backtest.py --market india       # India: 10 large caps vs Nifty 50
    python backtest.py --demo               # offline test with SYNTHETIC data (not real results)
"""
import argparse
import os
import numpy as np
import pandas as pd

PRESETS = {
    "us": dict(
        tickers=["AAPL", "MSFT", "AMZN", "GOOGL", "NVDA", "META", "JPM", "JNJ", "XOM", "V"],
        bench="^GSPC", bench_name="S&P 500", rf=0.04, ccy="$"),
    "india": dict(
        tickers=["RELIANCE.NS", "TCS.NS", "HDFCBANK.NS", "INFY.NS", "ICICIBANK.NS",
                 "ITC.NS", "SBIN.NS", "LT.NS", "BHARTIARTL.NS", "HINDUNILVR.NS"],
        bench="^NSEI", bench_name="Nifty 50", rf=0.065, ccy="Rs "),
}


# ----------------------------------------------------------------------------
# DATA
# ----------------------------------------------------------------------------
def download_data(tickers, bench, start, end):
    import yfinance as yf
    out = {}
    for t in tickers + [bench]:
        df = yf.download(t, start=start, end=end, auto_adjust=True, progress=False)
        if isinstance(df.columns, pd.MultiIndex):
            df.columns = df.columns.get_level_values(0)
        df = df[["Open", "High", "Low", "Close", "Volume"]].dropna()
        if df.empty:
            raise RuntimeError(f"No data returned for {t}")
        out[t] = df
    return out


def synthetic_data(tickers, bench, start, end, seed=7):
    """Offline GBM data with a common market factor. FOR TESTING THE CODE ONLY."""
    rng = np.random.default_rng(seed)
    idx = pd.bdate_range(start, end)
    n = len(idx)
    mkt = rng.normal(0.0004, 0.010, n)
    out = {}
    for t in tickers + [bench]:
        beta = 1.0 if t == bench else rng.uniform(0.7, 1.4)
        idio = rng.normal(0.0002, 0.012 if t != bench else 0.0, n)
        r = beta * mkt + idio
        close = 100 * np.exp(np.cumsum(r))
        open_ = close * (1 + rng.normal(0, 0.003, n))
        hi = np.maximum(open_, close) * (1 + np.abs(rng.normal(0, 0.006, n)))
        lo = np.minimum(open_, close) * (1 - np.abs(rng.normal(0, 0.006, n)))
        out[t] = pd.DataFrame({"Open": open_, "High": hi, "Low": lo, "Close": close,
                               "Volume": rng.integers(1e6, 5e6, n)}, index=idx)
    return out


# ----------------------------------------------------------------------------
# INDICATORS
# ----------------------------------------------------------------------------
def ema(s, span):
    return s.ewm(span=span, adjust=False, min_periods=span).mean()


def rsi(close, n=14):
    d = close.diff()
    up = d.clip(lower=0).ewm(alpha=1 / n, adjust=False, min_periods=n).mean()
    dn = (-d.clip(upper=0)).ewm(alpha=1 / n, adjust=False, min_periods=n).mean()
    rs = up / dn.replace(0, np.nan)
    return (100 - 100 / (1 + rs)).fillna(100.0).where(up.notna())


def atr(df, n=14):
    pc = df["Close"].shift(1)
    tr = pd.concat([df["High"] - df["Low"], (df["High"] - pc).abs(), (df["Low"] - pc).abs()], axis=1).max(axis=1)
    return tr.ewm(alpha=1 / n, adjust=False, min_periods=n).mean()


def add_signals(df, p, trade_start):
    df = df.copy()
    df["EMA_F"] = ema(df["Close"], p.fast)
    df["EMA_S"] = ema(df["Close"], p.slow)
    df["RSI"] = rsi(df["Close"], p.rsi_n)
    df["ATR"] = atr(df, 14)
    up = (df["EMA_F"] > df["EMA_S"]) & df["EMA_S"].notna()
    golden = up & ~up.shift(1, fill_value=False)
    rsi_cross = (df["RSI"] > p.rsi_reentry) & (df["RSI"].shift(1) <= p.rsi_reentry)
    df["UP"] = up
    df["ENTRY"] = (golden | (up & rsi_cross)) & (df["RSI"] < p.rsi_overbought) & (df.index >= trade_start)
    df["EXIT"] = (~up & df["EMA_S"].notna()) | (df["RSI"] >= p.rsi_exit)
    return df


# ----------------------------------------------------------------------------
# BACKTEST ENGINE
# ----------------------------------------------------------------------------
def run_backtest(data, p, trade_start):
    dates = data[p.bench].index[data[p.bench].index >= trade_start]
    px = {t: data[t].reindex(data[p.bench].index).ffill() for t in p.tickers}
    cash = p.capital
    pos = {}          # ticker -> dict
    pend_exit, pend_entry = set(), []
    equity, trades = [], []
    cost_rate = p.commission + p.slippage

    def close_pos(t, d, price, reason):
        nonlocal cash
        ps = pos.pop(t)
        proceeds = ps["shares"] * price * (1 - cost_rate)
        cash += proceeds
        pnl = proceeds - ps["cost"]
        trades.append(dict(Ticker=t, EntryDate=ps["date"], ExitDate=d, EntryPrice=ps["price"],
                           ExitPrice=price, Shares=ps["shares"], PnL=pnl,
                           ReturnPct=pnl / ps["cost"], Reason=reason,
                           BarsHeld=int((d - ps["date"]).days)))

    for d in dates:
        # 1) execute yesterday's signals at today's open
        for t in sorted(pend_exit):
            if t in pos:
                close_pos(t, d, px[t].at[d, "Open"], "Signal exit")
        pend_exit = set()
        eq_open = cash + sum(ps["shares"] * px[t].at[d, "Open"] for t, ps in pos.items())
        for t in pend_entry:
            if t in pos or len(pos) >= p.max_positions:
                continue
            price = px[t].at[d, "Open"]
            if not np.isfinite(price) or price <= 0:
                continue
            shares = min(p.risk_pct * eq_open / ((p.stop_pct if p.stop_pct < 0.5 else 0.02) * price), p.max_alloc * eq_open / price,
                         cash / (price * (1 + cost_rate)))
            shares = int(np.floor(shares))
            if shares < 1:
                continue
            cost = shares * price * (1 + cost_rate)
            cash -= cost
            pos[t] = dict(shares=shares, price=price, cost=cost, date=d, stop=price * (1 - p.stop_pct))
        pend_entry = []
        # 2) intraday stop-loss check
        for t in list(pos):
            row = px[t].loc[d]
            if row["Low"] <= pos[t]["stop"]:
                fill = min(row["Open"], pos[t]["stop"])
                close_pos(t, d, fill, "Stop-loss")
        # 3) mark to market at close
        eq = cash + sum(ps["shares"] * px[t].at[d, "Close"] for t, ps in pos.items())
        equity.append((d, eq))
        # 4) generate signals for tomorrow
        for t in p.tickers:
            row = px[t].loc[d]
            if t in pos and bool(row["EXIT"]):
                pend_exit.add(t)
            elif t not in pos and bool(row["ENTRY"]):
                pend_entry.append(t)
    last = dates[-1]
    for t in list(pos):
        close_pos(t, last, px[t].at[last, "Close"], "End of test")
    eq_s = pd.Series(dict(equity), name="Strategy")
    eq_s.iloc[-1] = cash  # reflect liquidation costs on the final day
    return eq_s, pd.DataFrame(trades)


# ----------------------------------------------------------------------------
# METRICS
# ----------------------------------------------------------------------------
def perf_metrics(eq, rf):
    r = eq.pct_change().dropna()
    yrs = (eq.index[-1] - eq.index[0]).days / 365.25
    total = eq.iloc[-1] / eq.iloc[0] - 1
    cagr = (eq.iloc[-1] / eq.iloc[0]) ** (1 / yrs) - 1
    vol = r.std() * np.sqrt(252)
    sharpe = (r.mean() - rf / 252) / r.std() * np.sqrt(252) if r.std() > 0 else np.nan
    dd = eq / eq.cummax() - 1
    mdd = dd.min()
    return {"Total Return": total, "Annualized Return (CAGR)": cagr, "Annualized Volatility": vol,
            "Sharpe Ratio": sharpe, "Max Drawdown": mdd,
            "Calmar Ratio": cagr / abs(mdd) if mdd < 0 else np.nan}


def trade_metrics(tr):
    if tr.empty:
        return {}
    w, l = tr[tr.PnL > 0], tr[tr.PnL <= 0]
    gp, gl = w.PnL.sum(), -l.PnL.sum()
    return {"Number of Trades": len(tr), "Win Rate": len(w) / len(tr),
            "Win/Loss Ratio (# wins / # losses)": len(w) / len(l) if len(l) else np.inf,
            "Avg Win / Avg Loss (payoff)": (w.ReturnPct.mean() / abs(l.ReturnPct.mean())) if len(w) and len(l) else np.nan,
            "Profit Factor": gp / gl if gl > 0 else np.inf,
            "Avg Trade Return": tr.ReturnPct.mean(), "Best Trade": tr.ReturnPct.max(),
            "Worst Trade": tr.ReturnPct.min(), "Stop-loss exits": int((tr.Reason == "Stop-loss").sum())}


# ----------------------------------------------------------------------------
# REPORTING
# ----------------------------------------------------------------------------
def make_plots(curves, outdir, title, bench_name):
    dd = curves / curves.cummax() - 1
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    fig, ax = plt.subplots(2, 1, figsize=(11, 7), sharex=True, gridspec_kw={"height_ratios": [3, 1]})
    for c in curves.columns:
        ax[0].plot(curves.index, curves[c], label=c, lw=2 if c == "Strategy" else 1.4)
        ax[1].plot(dd.index, dd[c] * 100, lw=1.2)
    ax[0].set_title(title); ax[0].set_ylabel("Portfolio value"); ax[0].legend(); ax[0].grid(alpha=.3)
    ax[1].set_ylabel("Drawdown %"); ax[1].grid(alpha=.3)
    plt.tight_layout(); fig.savefig(os.path.join(outdir, "equity_curve.png"), dpi=150); plt.close(fig)
    try:
        import plotly.graph_objects as go
        from plotly.subplots import make_subplots
        f = make_subplots(rows=2, cols=1, shared_xaxes=True, row_heights=[0.7, 0.3], vertical_spacing=0.05)
        for c in curves.columns:
            f.add_trace(go.Scatter(x=curves.index, y=curves[c], name=c, legendgroup=c), row=1, col=1)
            f.add_trace(go.Scatter(x=dd.index, y=dd[c] * 100, name=c, legendgroup=c, showlegend=False), row=2, col=1)
        f.update_layout(title=title, hovermode="x unified", template="plotly_white", height=700)
        f.update_yaxes(title_text="Portfolio value", row=1, col=1)
        f.update_yaxes(title_text="Drawdown %", row=2, col=1)
        f.write_html(os.path.join(outdir, "equity_curve.html"))
    except ImportError:
        print("plotly not installed - skipped interactive HTML (pip install plotly)")


def write_report(outdir, metrics_df, per_stock, trades, curves, params, demo):
    metrics_df.to_csv(os.path.join(outdir, "metrics.csv"))
    trades.to_csv(os.path.join(outdir, "trades.csv"), index=False)
    with pd.ExcelWriter(os.path.join(outdir, "backtest_report.xlsx")) as xw:
        metrics_df.to_excel(xw, sheet_name="Metrics")
        per_stock.to_excel(xw, sheet_name="Per-Stock")
        trades.to_excel(xw, sheet_name="Trades", index=False)
        curves.to_excel(xw, sheet_name="Equity Curves")
        pd.DataFrame({"Parameter": list(params), "Value": [str(v) for v in params.values()]}).to_excel(
            xw, sheet_name="Parameters", index=False)
        if demo:
            pd.DataFrame({"WARNING": ["SYNTHETIC DATA - code test only, NOT real market results"]}).to_excel(
                xw, sheet_name="WARNING", index=False)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--market", choices=list(PRESETS), default="us")
    ap.add_argument("--tickers", nargs="*")
    ap.add_argument("--bench")
    ap.add_argument("--years", type=int, default=3)
    ap.add_argument("--end", default=str(pd.Timestamp.today().date()))
    ap.add_argument("--capital", type=float, default=100_000)
    ap.add_argument("--fast", type=int, default=50)
    ap.add_argument("--slow", type=int, default=200)
    ap.add_argument("--rsi-n", dest="rsi_n", type=int, default=14)
    ap.add_argument("--rsi-reentry", dest="rsi_reentry", type=float, default=45)
    ap.add_argument("--rsi-overbought", dest="rsi_overbought", type=float, default=70)
    ap.add_argument("--rsi-exit", dest="rsi_exit", type=float, default=80)
    ap.add_argument("--stop-pct", dest="stop_pct", type=float, default=0.02)
    ap.add_argument("--risk-pct", dest="risk_pct", type=float, default=0.01)
    ap.add_argument("--max-alloc", dest="max_alloc", type=float, default=0.10)
    ap.add_argument("--max-positions", dest="max_positions", type=int, default=10)
    ap.add_argument("--commission", type=float, default=0.0005)
    ap.add_argument("--slippage", type=float, default=0.0005)
    ap.add_argument("--rf", type=float)
    ap.add_argument("--outdir", default="results")
    ap.add_argument("--sweep", action="store_true", help="also test stop-loss levels 2/3/5/8%% and no stop")
    ap.add_argument("--demo", action="store_true", help="use SYNTHETIC data (offline code test)")
    p = ap.parse_args()

    pre = PRESETS[p.market]
    p.tickers = p.tickers or pre["tickers"]
    p.bench = p.bench or pre["bench"]
    p.rf = pre["rf"] if p.rf is None else p.rf
    end = pd.Timestamp(p.end)
    trade_start = end - pd.DateOffset(years=p.years)
    warm_start = trade_start - pd.Timedelta(days=420)   # warm-up so EMA200 is valid on day 1
    os.makedirs(p.outdir, exist_ok=True)

    print(f"Loading {'SYNTHETIC' if p.demo else 'yfinance'} data {warm_start.date()} -> {end.date()} ...")
    raw = (synthetic_data if p.demo else download_data)(p.tickers, p.bench, warm_start, end + pd.Timedelta(days=1))
    data = {t: (add_signals(raw[t], p, trade_start) if t in p.tickers else raw[t]) for t in raw}

    eq, trades = run_backtest(data, p, trade_start)
    idx = eq.index
    bench_px = data[p.bench]["Close"].reindex(idx).ffill()
    bench_eq = (bench_px / bench_px.iloc[0] * p.capital).rename(f"Buy & Hold {pre['bench_name']}")
    ew = pd.concat([data[t]["Close"].reindex(idx).ffill() / data[t]["Close"].reindex(idx).ffill().iloc[0]
                    for t in p.tickers], axis=1).mean(axis=1) * p.capital
    ew = ew.rename("Buy & Hold 10-stock equal-weight")
    curves = pd.concat([eq, bench_eq, ew], axis=1)

    rows = {c: perf_metrics(curves[c], p.rf) for c in curves.columns}
    metrics = pd.DataFrame(rows)
    tm = pd.Series(trade_metrics(trades), name="Strategy")
    exposure = None
    metrics_df = pd.concat([metrics, pd.DataFrame({"Strategy": tm})])
    metrics_df.index.name = "Metric"

    per = (trades.groupby("Ticker").agg(Trades=("PnL", "size"), NetPnL=("PnL", "sum"),
           WinRate=("PnL", lambda s: (s > 0).mean()), AvgReturn=("ReturnPct", "mean"))
           if not trades.empty else pd.DataFrame())
    gp = trades[trades.PnL > 0].groupby("Ticker").PnL.sum() if not trades.empty else pd.Series(dtype=float)
    gl = -trades[trades.PnL <= 0].groupby("Ticker").PnL.sum() if not trades.empty else pd.Series(dtype=float)
    if not per.empty:
        per["ProfitFactor"] = (gp / gl.replace(0, np.nan)).reindex(per.index)
        bh = {t: data[t]["Close"].reindex(idx).ffill().iloc[-1] / data[t]["Close"].reindex(idx).ffill().iloc[0] - 1
              for t in p.tickers}
        per["Buy&Hold Return"] = pd.Series(bh)

    title = f"Strategy vs buy-and-hold ({idx[0].date()} to {idx[-1].date()})" + ("  [SYNTHETIC DATA]" if p.demo else "")
    make_plots(curves, p.outdir, title, pre["bench_name"])
    write_report(p.outdir, metrics_df, per, trades, curves, vars(p) | {"trade_start": trade_start}, p.demo)

    pd.options.display.float_format = "{:,.3f}".format
    pd.options.display.width = 140
    print("\n" + title + "\n" + "=" * len(title))
    print(metrics_df.to_string())
    print("\nPer-stock summary:\n", per.to_string() if not per.empty else "no trades")
    if p.sweep:
        rows = {}
        for sp in [0.02, 0.03, 0.05, 0.08, 0.99]:
            p2 = argparse.Namespace(**vars(p)); p2.stop_pct = sp
            e2, t2 = run_backtest(data, p2, trade_start)
            m = perf_metrics(e2, p.rf); tmx = trade_metrics(t2)
            rows["No stop" if sp > 0.5 else f"{sp:.0%} stop"] = {
                "CAGR": m["Annualized Return (CAGR)"], "Sharpe": m["Sharpe Ratio"], "Max DD": m["Max Drawdown"],
                "Trades": tmx.get("Number of Trades"), "Win Rate": tmx.get("Win Rate"),
                "Profit Factor": tmx.get("Profit Factor")}
        sweep = pd.DataFrame(rows).T
        sweep.to_csv(os.path.join(p.outdir, "stop_loss_sensitivity.csv"))
        print("\nStop-loss sensitivity:\n", sweep.to_string())
    print(f"\nSaved to ./{p.outdir}/  (equity_curve.html, equity_curve.png, backtest_report.xlsx, trades.csv, metrics.csv)")


if __name__ == "__main__":
    main()
