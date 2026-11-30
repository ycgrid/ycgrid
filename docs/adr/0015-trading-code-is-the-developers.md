# ADR 0015: Trading code is the developer's: no simulator, order manager, risk manager or feed handler in YCGrid

- Status: accepted
- Supersedes: point 3 of [ADR 0012](0012-pieces-not-ready-made-screens.md) ("The order manager stays and opens up")
- Related: [AGENTS.md](../../AGENTS.md) ("Building blocks only"), [examples/README.md](../../examples/README.md),
  `skill/ycgrid-python/references/screens.md`

## Context

ADR 0012 removed the ready-made screens and research libraries but kept `yc.trading` (an `OrderManager` with
`RiskLimits`, a `Gateway` interface, a `PaperGateway` and `check_gateway`), `yc.sim` (a market simulator with an
option chain and a second paper exchange), `yc.bars` (ticks to time bars) and `yc.feeds` (a feed base class with
conflation and reconnects, `CsvTailFeed`, `WebSocketFeed`), calling them pieces.

They are not pieces by the rule ADR 0012 itself states. They are pure Python: none of them reaches the C++ side,
needs its speed or gives a guarantee Python on top can't. And they can't be general. `yc.trading` traded whole lots
(`int` quantities), kept one net position per symbol, knew four order types and an average cost without fees: a
crypto venue's 0.001 BTC, odd lots, the open / close positions of Taiwanese and Chinese futures, day trading, hedging
accounts, IOC / FOK / post-only, tick tables by price and FIFO costs had no place in it. A version general enough for
every market would be a framework every user overrides. `yc.sim` defaulted to a TAIEX future and said itself that it
was for examples and tests; `yc.bars` made time bars only, which pandas does in a line and which YCGrid already makes
in C++ for a chart fed by topics (`Axes.candles_live`); no example used `yc.feeds`.

What in them needed YCGrid were four calls that are blocks already: `yc.replay.is_replaying()`,
`yc.safety.operator_mode()`, `yc.safety.log` and `yc.replay.mark`. The kill switch runs a macro the developer names
(`safety.on_kill`) and never needed the order manager.

## Decision

1. **YCGrid is the UI and its speed, not the trading system.** It ships no market data feed handler, bar builder,
   simulator or backtester, order manager, risk manager, positions or P&L. They are the developer's code.
2. **Removed from `yc`**: `yc.trading`, `yc.gateways` (the broker template), `yc.sim`, `yc.bars` and `yc.feeds`.
3. **The blocks they used stay** and are documented as what a developer's order code asks before it sends: replay
   state and markers (`yc.replay`), operator mode, the change log, alarms, heartbeats and the kill switch
   (`yc.safety`), click actions (`yc.interact`), `[[python.feeds]]` processes, topics and bound tables.
4. **The examples keep running on code of their own** in `examples/lib`, as ADR 0012 put the maths there:
   `ex_sim.py` (the simulated market), `ex_bars.py` (time bars) and `ex_orders.py` (the order code and its paper
   gateway, for one futures contract in whole lots). It is example code to read and copy, tested by
   `tests.test_example_lib`, never imported by YCGrid. `yc.sim`'s second paper exchange (`PaperExchange`), the feed
   classes and `check_gateway`, which no example used, are gone.
5. **"A trading framework in YCGrid" is not planned** ([excel-parity-backlog.md](../excel-parity-backlog.md)), and
   `scripts/check_lessons.py` (rule `trading-code`, run by check_all and `tests.test_core`) fails on a module of `yc`
   named after one and on an order manager, risk manager, gateway, exchange, feed, bar builder, simulator or
   backtester class in the package.

## Consequences

- Scripts that imported `yc.trading`, `yc.sim`, `yc.bars` or `yc.feeds` fail with ImportError: copy the module from
  `examples/lib` into the project's `lib\` (`ex_orders` takes `yc.replay`, `yc.safety` and, for its paper gateway,
  `ex_sim`), or use the project's own.
  Nothing in a `.ycg` refers to them, so workbooks open unchanged.
- A feed process (`[[python.feeds]]`) finds the project's code as the host does: the project folder, its `lib\`
  and the `[python] paths` of `ycgrid.toml` come first on its `sys.path` (`yc.env.add_project_paths`, 0.12.1), so
  `examples/txo_market_maker/feeds/market.py` imports `ex_sim` from `examples/lib` like the screen's own code.
- The examples that need numpy now reach it through their own `ex_sim`, so the package bar offers it before they run.
