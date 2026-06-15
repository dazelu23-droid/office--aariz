"""Generate SpaceX stock information report (spacex.docx) with tables and figures."""

from pathlib import Path

import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor

PROJECT_DIR = Path(r"c:\Users\Oit-student\Desktop\New folder")
FIG_DIR = PROJECT_DIR / "report_figures"
FIG_DIR.mkdir(exist_ok=True)


def style_doc(doc: Document) -> None:
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)


def add_table(doc: Document, headers: list[str], rows: list[list[str]], caption: str) -> None:
    cap = doc.add_paragraph()
    run = cap.add_run(caption)
    run.bold = True
    run.font.size = Pt(10)

    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    hdr_cells = table.rows[0].cells
    for i, header in enumerate(headers):
        hdr_cells[i].text = header
        for p in hdr_cells[i].paragraphs:
            for r in p.runs:
                r.bold = True

    for r_idx, row in enumerate(rows):
        row_cells = table.rows[r_idx + 1].cells
        for c_idx, value in enumerate(row):
            row_cells[c_idx].text = value

    doc.add_paragraph()


def figure_valuation_history() -> Path:
  dates = ["Dec 2023", "Jun 2024", "Dec 2024", "Jul 2025", "Dec 2025", "Feb 2026", "Jun 2026 IPO"]
  valuations = [180, 210, 350, 400, 800, 1250, 1770]

  fig, ax = plt.subplots(figsize=(8, 4.5))
  bars = ax.bar(dates, valuations, color="#005288", edgecolor="#003366", linewidth=0.8)
  ax.set_title("SpaceX Valuation Milestones (USD Billions)", fontsize=13, fontweight="bold", pad=12)
  ax.set_ylabel("Valuation ($B)")
  ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f"${x:.0f}B"))
  ax.tick_params(axis="x", rotation=25)
  ax.grid(axis="y", alpha=0.3, linestyle="--")
  ax.set_ylim(0, 2000)

  for bar, val in zip(bars, valuations):
    ax.text(
      bar.get_x() + bar.get_width() / 2,
      bar.get_height() + 40,
      f"${val}B",
      ha="center",
      va="bottom",
      fontsize=8,
      fontweight="bold",
    )

  plt.tight_layout()
  path = FIG_DIR / "valuation_history.png"
  fig.savefig(path, dpi=150, bbox_inches="tight")
  plt.close(fig)
  return path


def figure_revenue_segments() -> Path:
  segments = ["Starlink\n(Connectivity)", "Space\n(Launch)", "AI\n(xAI/X/Grok)"]
  revenue = [11.4, 4.1, 3.2]
  colors = ["#005288", "#E03C31", "#F5A623"]

  fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9, 4.2))

  wedges, texts, autotexts = ax1.pie(
    revenue,
    labels=segments,
    autopct="%1.1f%%",
    colors=colors,
    startangle=90,
    textprops={"fontsize": 9},
  )
  for t in autotexts:
    t.set_fontweight("bold")
  ax1.set_title("2025 Revenue Mix\n($18.7B Total)", fontsize=11, fontweight="bold")

  bars = ax2.barh(segments, revenue, color=colors, edgecolor="#333333", linewidth=0.5)
  ax2.set_xlabel("Revenue ($B)")
  ax2.set_title("2025 Revenue by Segment", fontsize=11, fontweight="bold")
  ax2.xaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f"${x:.1f}B"))
  ax2.grid(axis="x", alpha=0.3, linestyle="--")
  for bar, val in zip(bars, revenue):
    ax2.text(val + 0.15, bar.get_y() + bar.get_height() / 2, f"${val}B", va="center", fontsize=9)

  plt.tight_layout()
  path = FIG_DIR / "revenue_segments.png"
  fig.savefig(path, dpi=150, bbox_inches="tight")
  plt.close(fig)
  return path


def figure_stock_performance() -> Path:
  events = ["IPO Price\n(Jun 12)", "Day-1 Open", "Day-1 High", "Day-1 Close", "Jun 15\n(Est.)"]
  prices = [135, 150, 172, 161, 169]
  colors = ["#888888", "#005288", "#E03C31", "#2E7D32", "#1565C0"]

  fig, ax = plt.subplots(figsize=(7.5, 4.5))
  bars = ax.bar(events, prices, color=colors, edgecolor="#333333", linewidth=0.6)
  ax.axhline(y=135, color="#888888", linestyle="--", linewidth=1, label="IPO price ($135)")
  ax.set_title("SPCX Share Price — IPO Week (USD)", fontsize=13, fontweight="bold", pad=12)
  ax.set_ylabel("Price per Share ($)")
  ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f"${x:.0f}"))
  ax.set_ylim(0, 200)
  ax.grid(axis="y", alpha=0.3, linestyle="--")
  ax.legend(loc="upper left", fontsize=8)

  for bar, price in zip(bars, prices):
    pct = ((price - 135) / 135) * 100
    label = f"${price}" if price == 135 else f"${price}\n(+{pct:.0f}%)"
    ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 3, label, ha="center", va="bottom", fontsize=8)

  plt.tight_layout()
  path = FIG_DIR / "stock_performance.png"
  fig.savefig(path, dpi=150, bbox_inches="tight")
  plt.close(fig)
  return path


def figure_revenue_growth() -> Path:
  years = ["2023", "2024", "2025"]
  revenue = [10.4, 14.0, 18.7]

  fig, ax = plt.subplots(figsize=(6.5, 4))
  ax.plot(years, revenue, marker="o", linewidth=2.5, color="#005288", markersize=10, markerfacecolor="#E03C31")
  ax.fill_between(years, revenue, alpha=0.15, color="#005288")
  ax.set_title("SpaceX Consolidated Revenue Growth", fontsize=13, fontweight="bold", pad=12)
  ax.set_ylabel("Revenue ($B)")
  ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f"${x:.1f}B"))
  ax.grid(alpha=0.3, linestyle="--")

  for x, y in zip(years, revenue):
    ax.annotate(f"${y}B", (x, y), textcoords="offset points", xytext=(0, 12), ha="center", fontweight="bold")

  growth = [None, 34.6, 33.6]
  for i in range(1, 3):
    ax.annotate(
      f"+{growth[i]:.0f}% YoY",
      (years[i], revenue[i]),
      textcoords="offset points",
      xytext=(30, -5),
      fontsize=8,
      color="#2E7D32",
    )

  plt.tight_layout()
  path = FIG_DIR / "revenue_growth.png"
  fig.savefig(path, dpi=150, bbox_inches="tight")
  plt.close(fig)
  return path


def build_report() -> Path:
  fig_val = figure_valuation_history()
  fig_rev = figure_revenue_segments()
  fig_stock = figure_stock_performance()
  fig_growth = figure_revenue_growth()

  doc = Document()
  style_doc(doc)

  title = doc.add_heading("SpaceX (SPCX) Stock Information Report", 0)
  title.alignment = WD_ALIGN_PARAGRAPH.CENTER

  sub = doc.add_paragraph()
  sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
  run = sub.add_run("Prepared: June 15, 2026  |  Ticker: SPCX (Nasdaq)  |  Source: Public filings & market data")
  run.font.size = Pt(10)
  run.font.color.rgb = RGBColor(80, 80, 80)

  doc.add_heading("Executive Summary", level=1)
  doc.add_paragraph(
    "Space Exploration Technologies Corp. (SpaceX) completed the largest initial public offering in history on "
    "June 12, 2026, listing Class A common stock on the Nasdaq Global Select Market under the ticker symbol SPCX. "
    "The company priced 555.6 million shares at a fixed $135.00 per share, raising approximately $75 billion and "
    "implying an initial valuation of roughly $1.77 trillion. On its first trading day, shares opened at $150 and "
    "reached intraday highs near $172, giving the company a market capitalization of approximately $2.1 trillion."
  )
  doc.add_paragraph(
    "SpaceX operates across three integrated segments: Connectivity (Starlink satellite broadband), Space (Falcon, "
    "Dragon, and Starship launch services), and AI (xAI, Grok, and X platform assets consolidated in the S-1). "
    "Starlink is the primary profit engine, generating $11.4 billion in 2025 revenue (61% of total), while the "
    "consolidated entity reported a GAAP net loss of approximately $4.9 billion due to heavy investment in Starship "
    "development and AI infrastructure."
  )

  doc.add_heading("IPO Details", level=1)
  add_table(
    doc,
    ["Parameter", "Detail"],
    [
      ["Ticker Symbol", "SPCX"],
      ["Exchange", "Nasdaq Global Select Market"],
      ["IPO Date", "June 12, 2026"],
      ["IPO Price", "$135.00 per share (fixed price)"],
      ["Shares Offered", "555,555,555 Class A common shares"],
      ["Gross Proceeds", "~$75.0 billion"],
      ["Greenshoe Option", "83,333,333 additional shares (~$11.2B)"],
      ["Implied Valuation", "~$1.77 trillion"],
      ["Lead Underwriters", "Goldman Sachs, Morgan Stanley, BofA, JPMorgan, + 17 others"],
      ["Demand Reported", "Orders exceeding $250 billion"],
      ["Record Context", "Largest IPO ever (prior record: Saudi Aramco $29.4B, 2019)"],
    ],
    "Table 1: SpaceX IPO Key Terms",
  )

  doc.add_heading("Stock Performance (IPO Week)", level=1)
  add_table(
    doc,
    ["Date / Event", "Share Price", "Market Cap (Approx.)", "Notes"],
    [
      ["Jun 11, 2026 — Pricing", "$135.00", "~$1.77T", "Fixed IPO price; roadshow completed"],
      ["Jun 12, 2026 — Open", "$150.00", "~$1.97T", "+11.1% above IPO price at open"],
      ["Jun 12, 2026 — Intraday High", "$172.00", "~$2.26T", "Highly volatile first-day trading"],
      ["Jun 12, 2026 — Close", "$160.95", "~$2.11T", "+19.2% vs. IPO price"],
      ["Jun 15, 2026 — Current (Est.)", "~$169.00", "~$2.21T", "Offering close; greenshoe decision pending"],
    ],
    "Table 2: SPCX Trading Summary",
  )

  doc.add_paragraph("Figure 1: SPCX share price milestones during IPO week.")
  doc.add_picture(str(fig_stock), width=Inches(5.8))
  last_paragraph = doc.paragraphs[-1]
  last_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

  doc.add_heading("Valuation History", level=1)
  doc.add_paragraph(
    "Before going public, SpaceX conducted a series of employee tender offers and insider secondary sales that "
    "steadily increased its private-market valuation. The February 2026 all-stock merger with xAI marked a step-change, "
    "combining the entities at a reported $1.25 trillion combined valuation before the IPO target was set at $1.77 trillion."
  )
  add_table(
    doc,
    ["Date", "Event", "Valuation", "Share Price (Private)"],
    [
      ["Dec 2023", "Employee tender offer", "~$180B", "N/A"],
      ["Jun 2024", "Internal tender offer", "~$210B", "~$112"],
      ["Dec 2024", "Secondary sale + buyback", "~$350B", "~$185"],
      ["Jul 2025", "Insider share sale", "~$400B", "~$212"],
      ["Dec 2025", "Insider share sale", "~$800B", "~$421"],
      ["Feb 2026", "xAI all-stock merger close", "~$1.25T (combined)", "N/A"],
      ["Jun 2026", "IPO (SPCX)", "~$1.77T", "$135 (public)"],
    ],
    "Table 3: SpaceX Valuation Milestones (2023–2026)",
  )

  doc.add_paragraph("Figure 2: SpaceX valuation progression through tender offers, merger, and IPO.")
  doc.add_picture(str(fig_val), width=Inches(5.8))
  doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

  doc.add_heading("Financial Performance", level=1)
  doc.add_paragraph(
    "Per the May 2026 S-1 filing (SEC Accession No. 0001628280-26-036936), SpaceX reported accelerating revenue "
    "growth with consolidated FY2025 revenue of $18.67 billion, up 33% year-over-year. Adjusted EBITDA reached "
    "$6.58 billion, though GAAP net loss was approximately $4.94 billion driven by capex, stock-based compensation, "
    "and AI segment losses."
  )
  add_table(
    doc,
    ["Metric ($B)", "2023", "2024", "2025", "YoY Change (2025)"],
    [
      ["Total Revenue", "$10.4", "$14.0", "$18.7", "+33%"],
      ["Operating Income / (Loss)", "$(3.5)", "$0.5", "$(2.6)", "—"],
      ["Adjusted EBITDA", "N/A", "N/A", "$6.6", "—"],
      ["Net Income / (Loss)", "$(4.6)", "$0.8", "$(4.9)", "—"],
      ["Total Assets", "N/A", "$57.1", "$92.1", "+61%"],
    ],
    "Table 4: SpaceX Consolidated Financial Summary",
  )

  add_table(
    doc,
    ["Segment", "2025 Revenue", "Segment Adj. EBITDA", "Key Drivers"],
    [
      ["Connectivity (Starlink)", "$11.4B", "$7.2B", "7,000+ satellites; 61% of total revenue"],
      ["Space (Launch)", "~$4.1B", "Positive", "130+ Falcon 9 missions in 2025; Starship in development"],
      ["AI (xAI / X / Grok)", "$3.2B", "$(1.2)B", "Heavy R&D; $6.4B operating loss in 2025 (xAI)"],
    ],
    "Table 5: 2025 Revenue & Profitability by Segment",
  )

  doc.add_paragraph("Figure 3: 2025 revenue breakdown by business segment.")
  doc.add_picture(str(fig_rev), width=Inches(5.8))
  doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

  doc.add_paragraph("Figure 4: Three-year consolidated revenue trend.")
  doc.add_picture(str(fig_growth), width=Inches(5.5))
  doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

  doc.add_heading("Analyst Price Targets", level=1)
  doc.add_paragraph(
    "Analyst coverage began immediately after the IPO. Valuation opinions diverge sharply, reflecting uncertainty "
    "around Starship commercialization, xAI profitability, and the premium assigned to Elon Musk's integrated "
    "space-connectivity-AI platform thesis."
  )
  add_table(
    doc,
    ["Analyst / Firm", "Rating", "Price Target", "Implied Upside vs. IPO", "Key Thesis"],
    [
      ["Oppenheimer", "Outperform", "$190", "+40.7%", "Capital access, vertical AI integration, manufacturing scale"],
      ["Morningstar", "Fair Value", "$63", "-53.3%", "DCF model; xAI poses material value-destruction risk"],
      ["Morningstar (Moonshot)", "Bull Case", "$153.50", "+13.7%", "7% probability optimistic scenario"],
      ["Morningstar (No Go)", "Bear Case", "$43.10", "-68.1%", "43% probability pessimistic scenario"],
    ],
    "Table 6: Selected Analyst Valuations (Post-IPO)",
  )

  doc.add_heading("Ownership & Governance", level=1)
  add_table(
    doc,
    ["Share Class", "Votes per Share", "Economic Rights", "Notes"],
    [
      ["Class A (Public — SPCX)", "1", "Standard", "Traded on Nasdaq; ~4.3% of post-IPO equity sold in IPO"],
      ["Class B (Insiders)", "10", "Standard", "Elon Musk retains voting control; cannot be removed without Class B consent"],
    ],
    "Table 7: Dual-Class Share Structure",
  )

  doc.add_heading("Key Risks & Considerations", level=1)
  risks = [
    "Valuation risk: SPCX trades at ~94x 2025 revenue, a multiple more typical of high-growth software than aerospace.",
    "Concentration risk: Heavy dependence on Starlink profitability to subsidize Starship and AI investments.",
    "Governance risk: Dual-class structure gives Elon Musk effective control over strategic decisions.",
    "Execution risk: Starship has not yet achieved full commercial reusability; timeline uncertainty remains.",
    "AI segment losses: xAI reported a $6.4B operating loss in 2025; path to profitability is unclear.",
    "Volatility: First-week trading showed wide intraday swings ($150–$172); IPO investors should expect continued volatility.",
    "Index inclusion: Nasdaq-100 inclusion expected within weeks; S&P 500 inclusion requires profitability criteria.",
  ]
  for risk in risks:
    doc.add_paragraph(risk, style="List Bullet")

  doc.add_heading("Sources", level=1)
  sources = [
    "SpaceX S-1 Registration Statement (SEC, filed May 20, 2026)",
    "SpaceX IPO Press Release (June 4, 2026) — content.spacex.com",
    "Sacra — SpaceX revenue, valuation & funding estimates",
    "The Motley Fool, Investing.com, TechTimes — IPO day market coverage (June 12, 2026)",
    "Investra — S-1 IPO Filing Review and Investment Considerations",
    "ECM Source — S-1 segment analysis (Starlink, Space, AI)",
  ]
  for src in sources:
    doc.add_paragraph(src, style="List Bullet")

  disclaimer = doc.add_paragraph()
  disclaimer.add_run("\nDisclaimer: ").bold = True
  disclaimer.add_run(
    "This report is for informational purposes only and does not constitute investment advice. "
    "Stock prices and valuations are subject to rapid change. Verify all figures against official SEC filings "
    "and real-time market data before making investment decisions."
  )

  output = PROJECT_DIR / "spacex.docx"
  doc.save(output)
  return output


if __name__ == "__main__":
  path = build_report()
  print(f"Report saved to: {path}")
