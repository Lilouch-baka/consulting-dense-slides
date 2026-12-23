"""Eight more page types, each filled to the right density. All figures are invented. Take the reasoning and the way
the forms support each other; choose forms, proportions and words again for the user's data."""
import sys
from consulting_deck import Deck

SRC = "Demonstration data; all figures are invented."


def valuation(d):
    d.new("The 520m offer is fair: it sits inside all four valuation ranges and below the peer multiple", SRC, "accept the price level and negotiate the terms, not the value.", "Is the offer price right?")
    a, b = d.split(d.body, [58, 42], 20); up, dn = d.split(b, [46, 54], 14, down=True)
    d.football(d.heading(a, "Four methods, and the offer is inside every range"), [("Cash flow model", 470, 610, "10% rate, 2% growth"), ("Listed peers", 450, 560, "7 companies"), ("Past deals", 500, 640, "5 deals since 2022"), ("Buyer's maximum", 430, 530, "20% return needed")], (520, "Offer: 520m"), "Company value, QR m")
    d.table(d.heading(up, "Our price against peers"), ["", "Offer", "Peers"], [["Value / EBITDA", "**8.0x**", "8.4x"], ["Value / sales", "2.0x", "2.1x"], ["EBITDA margin", "25%", "23%"], ["Sales growth", "6%", "5%"]])
    d.insights(dn, "How to read it", [("scale", "Slight discount", "Margin and growth are above peers, so there is room to ask."), ("shield", "Buyer's limit", "**Above 530m the buyer misses its return.**"), ("clock", "Timing", "The offer ends on 30 June.")])


def money_flow(d):
    d.new("The State pays 83m of the 120m plan, so one approval decides if roads and schools start", SRC, "secure the State payment first; the other work can start without it.", "Where does the money go, and who pays?")
    top, low = d.split(d.body, [17, 83], 12, down=True); a, b = d.split(low, [70, 30], 18)
    d.kpis(top, [("cash", "120m", "total plan, 2027 to 2029"), ("bank", "69%", "paid by the State"), ("clock", "9 months", "to approve the State payment")], best=1)
    d.flow(d.heading(a, "Two projects take most of the money", "QR m. Ribbon thickness shows the amount."), ("120m", "for five projects"), [dict(name="Roads", value=52, show="52", note="14 km", end=0), dict(name="Schools", value=31, show="31", note="3 new schools", end=0), dict(name="Health centre", value=22, show="22", note="1 building", end=1), dict(name="Digital services", value=9, show="9", note="", end=1), dict(name="Parks", value=6, show="6", note="", end=2)], [("bank", "State", "83m"), ("buildings", "City", "31m"), ("people", "Sponsors", "6m")])
    d.insights(b, "What this means", [("warning", "One key approval", "**Without it, 83m of work stops.**"), ("check", "Ready now", "Health, digital and parks need no State money."), ("calendar", "Order of work", "Start with the 37m that is already secure.")])


def cost_drivers(d):
    d.new("Each order costs QR 18.4, which is 3.1 more than peers, and drivers are the largest single cost", SRC, "delivery is the first place to act; support comes last.", "Why are we more expensive than others?")
    a, b = d.split(d.body, [62, 38], 22); up, dn = d.split(b, [50, 50], 14, down=True)
    d.tree(d.heading(a, "Delivery is 44% of the cost of an order", "QR per order, 2026"), ("18.4", "QR per order"), [dict(icon="truck", name="Delivery", big="8.1", note="44% of cost", tone="bad", items=[("Drivers", "4.6"), ("Fuel", "1.9"), ("Returns", "1.6")]), dict(icon="package", name="Warehouse", big="6.3", note="34% of cost", items=[("Picking", "3.4"), ("Rent", "1.8"), ("Packaging", "1.1")]), dict(icon="chat", name="Support", big="4.0", note="22% of cost", items=[("Calls", "2.3"), ("Systems", "1.1"), ("Refunds", "0.6")])])
    d.bars(d.heading(up, "Every peer is cheaper"), [("We", 18.4, "18.4"), ("Peer C", 16.8, "16.8"), ("Peer B", 15.2, "15.2"), ("Peer A", 13.9, "13.9")], best=0, mark=(15.3, "Peer average 15.3"))
    d.insights(dn, "Where the gap comes from", [("map", "Short routes", "Vans leave half full, so driver cost per order is high."), ("target", "First step", "**Fuller vans could close about half of the gap.**")])


def turning_point(d):
    d.new("At 6m a year the reserve is empty in 2031; at 12m a year it stays above the 20m floor", SRC, "a higher payment now avoids an urgent request to owners in 2031.", "How long will the reserve last?")
    a, b = d.split(d.body, [68, 32], 18)
    d.story_line(d.heading(a, "The 2028 renewals are the turning point", "Reserve balance at year end"), ["2026", "2027", "2028", "2029", "2030", "2031", "2032"], [("12m a year", [40, 42, 34, 31, 28, 24, 26], "dark"), ("6m a year", [40, 36, 22, 13, 4, -6, -10], "accent")], [dict(line=1, at=2, text="Roof renewals: 20m", tone="watch", dx=-140, dy=26), dict(line=1, at=5, text="Reserve is empty", tone="bad", dx=-140, dy=8)], (20, "Safety floor: 20m"), "QR m")
    d.insights(b, "Read the two paths", [("down", "Today: 6m a year", "The balance falls below the floor in 2029 and is negative in 2031."), ("up", "Proposed: 12m a year", "The lowest point is 24m, **always above the floor.**"), ("home", "For one owner", "About QR 40 more a month."), ("calendar", "Latest date", "Decide before the 2028 renewals.")])


def before_after(d):
    d.new("One digital permit replaces 4 paper forms and cuts waiting from 10 days to the same day", SRC, "the change pays for itself through faster payment and less desk work.", "What will change for the customer?")
    top, low = d.split(d.body, [18, 82], 12, down=True)
    d.kpis(top, [("clock", "Same day", "instead of 10 days"), ("document", "1 form", "instead of 4"), ("cash", "98%", "paid on time, from 80%"), ("person", "6 people", "free for customer work")], best=0)
    d.versus(low, dict(kicker="Today", big="10 days", text="Four forms, two visits and one bank transfer", points=[("document", "The customer fills in the same data four times"), ("warning", "One payment in five arrives late"), ("people", "Staff copy data by hand between two systems")]), dict(kicker="From January 2027", big="Same day", text="One online form, with payment included", points=[("check", "Data is entered once and checked at once"), ("cash", "Payment comes before the permit is issued"), ("chat", "Staff help customers who have a question")]), "one system, one payment")


def choice_and_price(d):
    d.new("Renewing all water pipes needs a price of 5.50, which is 10% above today, and delays no work", SRC, "a lower price does not remove the work; it moves it past 2035.", "How much should we fund, and at what price?")
    a, b = d.split(d.body, [54, 46], 14, down=True); l, r = d.split(b, [64, 36], 20)
    d.coverage(d.heading(a, "Paying less moves the work to later years"), [dict(name="All pipes", note="no delay", percent=100, big="28m", unit="a year", best=True), dict(name="Main pipes", note="side streets wait", percent=75, big="21m", unit="a year"), dict(name="Leaks only", note="most old pipes stay", percent=40, big="11m", unit="a year")], "Work done by 2035", "Moved past 2035")
    d.ruler(d.heading(l, "Renewing all pipes needs 0.50 more", "QR per cubic metre"), 4.0, 6.0, [dict(at=4.3, big="4.30", text="running cost", tone="calm"), dict(at=5.0, big="5.00", text="today", tone="ink"), dict(at=5.5, big="5.50", text="all pipes", tone="bad")], [(4.3, 5.0, "for renewals today", "muted"), (5.0, 5.5, "gap", "accent")])
    d.insights(r, "For a family", [("home", "20 cubic metres a month", "All pipes cost QR 10 more a month."), ("scale", "Fair", "**Users pay for what they use now.**")])


def trend_and_mix(d):
    d.new("Services grew from 20% to 40% of sales in four years and now bring all of the growth", SRC, "invest in services first; protect product sales, but do not expect growth there.", "Where does our growth come from?")
    a, b = d.split(d.body, [56, 44], 20); up, dn = d.split(b, [48, 52], 14, down=True)
    d.chart(d.heading(a, "Product sales are flat; services more than doubled"), ["2022", "2023", "2024", "2025", "2026"], [("Products", [80, 81, 79, 80, 78]), ("Services", [20, 26, 34, 43, 52])], unit="Sales, QR m", stacked=True)
    d.table(d.heading(up, "Services also earn more"), ["2026", "Sales", "Margin", "Profit"], [["Products", "78", "15%", "11.7"], ["Services", "52", "**35%**", "**18.2**"], ["Total", "130", "23%", "29.9"]], total=True)
    d.insights(dn, "Why services grow", [("swap", "Repeat income", "Contracts run for three years, so sales are easier to plan."), ("people", "Same customers", "Two of three service customers already buy products."), ("star", "Better margin", "**Services bring 61% of profit.**")])


def coverage_and_steps(d):
    d.new("Users pay 70% of the running cost today; three steps can bring this to 100% by 2029", SRC, "start with permits, because this step needs no new law.", "How do we close the funding gap?")
    a, b = d.split(d.body, [46, 54], 24); up, dn = d.split(b, [56, 44], 14, down=True)
    d.waffle(d.heading(a, "30 of every 100 riyals have no owner", "Each square is 1% of the running cost: 18m a year"), 70, ("70%", "paid by users: 12.6m"), ("30%", "not funded: 5.4m"))
    d.stairs(d.heading(up, "Each step adds to the one before"), [("document", "Permits: +1.8m", "2027: residents pay a yearly permit. Share rises to 80%."), ("clock", "Longer hours: +1.4m", "2028: evening parking is paid. Share rises to 88%."), ("tag", "New price: +2.2m", "2029: QR 2.50 an hour. Users cover 100%.")])
    d.insights(dn, "What makes it work", [("chat", "Explain first", "Tell residents three months before permits start."), ("warning", "Main risk", "**If use falls by 10%, 1.8m is missing again.**"), ("search", "Check", "Compare paid hours with the plan every quarter.")])


PAGES = [valuation, money_flow, cost_drivers, turning_point, before_after, choice_and_price, trend_and_mix, coverage_and_steps]


def build(path="page_library.pptx", **look):
    d = Deck(**look)
    for p in PAGES:
        p(d)
    return d.save(path)


if __name__ == "__main__":
    build(*sys.argv[1:2], **(dict(template=sys.argv[2]) if len(sys.argv) > 2 else {}))   # output.pptx [reference.pptx]
