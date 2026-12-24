"""How fast does CareDx's revenue have to grow to be worth today's share price?

Reverse DCF: take the price, turn it into an enterprise value, and solve for the one flat growth rate
whose free cash flows are worth exactly that. No libraries needed: python expectations.py"""

PRICE = 82.67            # $ per share, close of 23 Dec 2026
SHARES = 52.543          # million, 10-Q for Q3 2026, cover page
OPTIONS, STRIKE = 1.475, 20.70   # million and average $ strike, 10-Q p.28 (treasury stock method)
STOCK_AWARDS = 3.372     # million, unvested RSUs and PSUs, 10-Q p.28-29
CASH = 250.48            # $M, 10-Q p.5; no debt
EARNOUT = 44.186         # $M, expected Naveris earnout, 10-Q p.15

REVENUE = (136 - 8) * 4  # $M, Q4 2026 guidance midpoint without revenue from older tests, times four
MARGIN_NOW = ((21 - 8) - 9.655 - 1.615) * 4 / REVENUE   # adj. EBITDA less stock pay and capital spending
MARGIN_LATER = 0.20      # free cash flow margin after tax and stock pay: judgment
RAMP_YEARS = 5           # years to get there, in a straight line: judgment
YEARS = 10               # years of fast growth: judgment
GROWTH_AFTER = 0.03      # forever after: judgment
DISCOUNT = 0.12436       # WACC: 5.03% Treasury + peer beta x 4.62% equity risk premium, no debt


def enterprise_value(price):
    diluted = SHARES + OPTIONS * max(0, 1 - STRIKE / price) + STOCK_AWARDS
    return price * diluted - CASH + EARNOUT


def value_of_growth(growth):
    """Present value of free cash flow, $M, with mid-year discounting."""
    revenue, total = REVENUE, 0.0
    for t in range(1, YEARS + 1):
        revenue *= 1 + growth
        margin = MARGIN_NOW + (MARGIN_LATER - MARGIN_NOW) * min(1, t / RAMP_YEARS)
        cash_flow = revenue * margin
        total += cash_flow / (1 + DISCOUNT) ** (t - 0.5)
    later = cash_flow * (1 + GROWTH_AFTER) / (DISCOUNT - GROWTH_AFTER)
    return total + later / (1 + DISCOUNT) ** (YEARS - 0.5)


def growth_needed(price):
    target, low, high = enterprise_value(price), -0.5, 2.0
    for _ in range(100):
        mid = (low + high) / 2
        low, high = (low, mid) if value_of_growth(mid) > target else (mid, high)
    return mid


if __name__ == "__main__":
    g = growth_needed(PRICE)
    print(f"At ${PRICE:.2f}: revenue has to grow {g:.1%} a year for {YEARS} years, "
          f"from ${REVENUE:,.0f}M to ${REVENUE * (1 + g) ** YEARS:,.0f}M")
    for p in (50, 60, 70, 80, 90, 100):
        print(f"At ${p}: {growth_needed(p):.1%} a year")
