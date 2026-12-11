# Market Command Centre (NSE & RBI Policy)

An automated stock price monitoring and RBI Monetary Policy analysis suite built by Arnav Chandna.

## Features
- **Stock Watchlist & Alerts (`yfinance`):** Tracks live NSE stock prices, 90-day trajectories, and buy/sell targets with automated SMTP email alerts.
- **RBI Rate Decisions & Market Impact:** Analyses 63 official RBI MPC decisions (2016–2026, latest Repo Rate 6.00% as of Dec 4, 2026) against forward 3-month Nifty 50 returns.
- **AI Prediction Engine (`scikit-learn`):** Trains `LinearRegression` and `RandomForestRegressor` models with 5-fold cross-validation to forecast 3-month Nifty 50 return ranges with 95% confidence intervals.

*Disclaimer: The ML prediction layer is trained on historical RBI MPC observations to illustrate policy-market relationships and is not investment advice.*
