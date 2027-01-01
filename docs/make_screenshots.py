#!/usr/bin/env python3
"""Remakes the README screenshots in docs/ from the sample workbook, in headless Chrome.

Builds the dashboard from NetWorthTracker.xlsx (made-up numbers), fills it with made-up
goals, a card budget, Projection settings, the demo statements in test/statements/, a
hand-added row and a recurring rent, writes that into a copy of the workbook with Save to
workbook, rebuilds from the copy, and photographs each tab. Nothing touches your own files.

    python3 docs/make_screenshots.py
"""
import base64, html, json, re, shutil, subprocess, sys, tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
WIDTH, SCALE = 1440, 2

SETUP = r"""<pre id="shotOut"></pre><script>setTimeout(async () => {
  const o = { errs: [] };
  try {
    localStorage.clear();
    const id = (name) => EDIT.accounts[DATA.accounts.findIndex((a) => a.name === name)].id;
    const upload = (account, source, format, got) => api("POST", "/api/statements", { accountId: id(account), source, format,
      endingBalance: got.endingBalance ?? null, endingDate: got.endingDate ?? null, mapping: null, rows: got.rows.map((r) => [r.date, r.description, r.cents, null]) });
    let c = parseCsv(window.__FILES.checking);
    await upload("Checking", "demo-checking-4821.csv", "csv", csvRows(c.slice(3), guessMapping(c[2]), 3));
    c = parseCsv(window.__FILES.savings);
    await upload("Savings", "demo-savings.csv", "csv", csvRows(c.slice(1), { ...guessMapping(c[0]), order: "dmy" }, 1));
    await upload("Credit card", "demo-card-3009.ofx", "ofx", parseOfx(window.__FILES.card));
    await api("POST", "/api/transactions/manual", { accountId: id("Checking"), date: "2026-10-26", description: "Farmers market", amount: -3850, category: "Groceries" });
    await api("POST", "/api/recurring", { accountId: id("Checking"), description: "Rent", amount: -185000, category: "Home & bills", every: "month", start: "2026-09-01", end: null });
    await api("POST", "/api/recurring", { accountId: id("Credit card"), description: "Gym membership", amount: -4500, category: "Health & wellbeing", every: "month", start: "2026-09-15", end: null });
    await api("GET", "/api/transactions?today=" + todayIso());
    await api("PUT", "/api/transactions/rules", { rules: [{ contains: "payroll", category: "Income" }, { contains: "whole foods", category: "Groceries" },
      { contains: "netflix", category: "Subscriptions" }, { contains: "shell", category: "Transport" }, { contains: "coffee", category: "Dining & coffee" }] });
    await api("POST", "/api/goals", { kind: "save", name: "Emergency fund", note: "Six months of expenses.", target: 30000, date: null,
      holdings: [{ accountId: id("HYSA"), amount: null }, { accountId: id("Joint HYSA"), amount: 8000 }], monthly: 400 });
    await api("POST", "/api/goals", { kind: "save", name: "Trip to Japan", note: "Spring 2027.", target: 6000, date: "2027-04-01",
      holdings: [{ accountId: id("Savings"), amount: 2500 }], monthly: 500 });
    await api("POST", "/api/goals", { kind: "debt", name: "Car paid off", date: "2028-06-01", holdings: [{ accountId: id("Car loan"), amount: null }], start: 9000, monthly: 350 });
    await api("POST", "/api/goals", { kind: "networth", name: "Net worth $250k", target: 250000, date: "2028-12-31", monthly: 0 });
    await api("PUT", "/api/spending/budget", { budgets: [[id("Credit card"), 900], [id("Credit card 2"), 600]] });
    proj.monthly.all = { Retirement: 1500, "Taxable investing": 500, Bonds: 100 };
    proj.retire.all = 2055;
    proj.alloc = { Cash: 15, Bonds: 10, Retirement: 55, "Taxable investing": 20 };
    saveProj();
    const out = await patchWorkbook(Uint8Array.from(atob(window.__BOOK), (ch) => ch.charCodeAt(0)));
    let bin = ""; for (let i = 0; i < out.length; i += 8192) bin += String.fromCharCode(...out.subarray(i, i + 8192));
    o.saved = btoa(bin);
    LOCAL.store.savedAt = Date.now() - 1000; writeLocal(LOCAL.raw, LOCAL.store);   // as Save to workbook does
  } catch (e) { o.errs.push(String(e && e.stack || e)); }
  document.getElementById("shotOut").textContent = JSON.stringify(o);
}, 900);</script>"""

# name, view, window height, extra script once the view is up
SHOTS = [
    ("overview", "dash", 1500, ""),
    ("accounts", "accounts", 1250, ""),
    ("projection", "proj", 1450, ""),
    ("update-balances", "entries", 1150, ""),
    ("spending", "spending", 1650, ""),
    ("transactions", "transactions", 2050, 'TX.range = "m:2026-10"; renderTransactions();'),
    ("goals", "goals", 1900, ""),
    ("overview-dark", "dash", 1100, ""),
]


def chrome(page, profile, *args):
    return subprocess.run([CHROME, "--headless=new", "--disable-gpu", f"--user-data-dir={profile}", "--allow-file-access-from-files",
                           "--hide-scrollbars", "--virtual-time-budget=20000", *args, page.as_uri()], capture_output=True, text=True, timeout=240)


def main():
    tmp = Path(tempfile.mkdtemp())
    for f in ("build_dashboard.py", "xlsx_reader.py", "template.html", "model.js", "NetWorthTracker.xlsx"):
        shutil.copy(ROOT / f, tmp / f)
    book, profile = tmp / "NetWorthTracker.xlsx", tmp / "profile"
    build = lambda: subprocess.run([sys.executable, str(tmp / "build_dashboard.py"), str(book)], check=True, capture_output=True)
    build()
    files = {k: (ROOT / "test/statements" / n).read_text() for k, n in
             (("checking", "demo-checking-4821.csv"), ("savings", "demo-savings.csv"), ("card", "demo-card-3009.ofx"))}
    page = (tmp / "NetWorth_Dashboard.html").read_text(encoding="utf-8")
    setup = tmp / "setup.html"
    setup.write_text(page.replace("</body>", f"<script>window.__BOOK = {json.dumps(base64.b64encode(book.read_bytes()).decode())};"
                                  f" window.__FILES = {json.dumps(files)};</script>" + SETUP + "</body>", 1), encoding="utf-8")
    m = re.search(r'<pre id="shotOut">(.*?)</pre>', chrome(setup, profile, "--dump-dom").stdout, re.S)
    out = json.loads(html.unescape(m.group(1))) if m and m.group(1).strip() else {"errs": ["no result from the setup page"]}
    if out["errs"]:
        sys.exit("setup failed: " + "; ".join(out["errs"]))
    book.write_bytes(base64.b64decode(out["saved"]))
    build()   # the filled-in workbook, as if saved and rebuilt
    page = (tmp / "NetWorth_Dashboard.html").read_text(encoding="utf-8")
    for name, view, height, extra in SHOTS:
        theme = f'<script>try {{ localStorage.setItem("nw-theme", "{"dark" if name.endswith("-dark") else "light"}"); }} catch (e) {{}}</script>'
        go = f'<script>setTimeout(async () => {{ setView("{view}"); await new Promise((r) => setTimeout(r, 600)); {extra} window.scrollTo(0, 0); }}, 900);</script>'
        shot = tmp / f"{name}.html"
        shot.write_text(page.replace("<head>", "<head>" + theme, 1).replace("</body>", go + "</body>", 1), encoding="utf-8")
        png = ROOT / "docs" / f"{name}.png"
        chrome(shot, profile, f"--window-size={WIDTH},{height}", f"--force-device-scale-factor={SCALE}", f"--screenshot={png}")
        print(f"{png.relative_to(ROOT)}: {png.stat().st_size // 1024} KB")
    shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    main()
