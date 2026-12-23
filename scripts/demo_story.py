"""A complete story in five condensed slides. Company and all figures are invented. Learn the reasoning and the
level of detail from it; choose your own forms for the user's data."""
import sys
from consulting_deck import Deck

SRC = "Demonstration model v1; invented company and figures. QR m unless stated."
STORY = [("Problem", "Why does profit fall while sales grow?"), ("Cause", "Where exactly is the money lost?"), ("Options", "What can we do about the two weak sites?"),
         ("Value", "What is the repair worth, and what could go wrong?"), ("Plan", "What must we approve, and when?")]
FACTS = """220 240 9% 61.6 48.0 13.6 20.0 15.2 9.8 8.6 28% 20% 33.6 25.0 74% 78 21.8 92% 41 54 15.1 90% 43 42 9.7 23% 84% 48 38 1.9 5% 61% 72
28 0.5 2% 54% 79 66 1.4 3% 39% 46% 36 17.5 2.1 14 4.0 3.5 45 6.2 7.8 65.5 22.6 10% 9.4 28.9 16.8 28.4 17.2 28.0 85% 70% 15% 12 18 16 9.0 31""".split()


def build(path="demo_story.pptx", **look):
    d = Deck(story=STORY, facts=FACTS, **look)

    # 1. Problem: the bridge proves it, the numbers frame it, the reading explains it.
    d.new("Sales grew 9% in two years, yet EBITDA fell by 13.6m because energy and empty space cost more than the new sales brought in", SRC, "this is a cost problem, not a sales problem. More volume alone will not repair it.")
    top, low = d.split(d.body, [17, 83], 12, down=True)
    d.kpis(top, [("cash", "240m", "sales in 2026, up from 220m"), ("trend", "48.0m", "EBITDA, down from 61.6m"), ("percent", "20%", "margin, down from 28%"), ("bolt", "25.0m", "extra energy and empty space")], best=3)
    a, b = d.split(low, [64, 36], 18)
    d.bridge(d.heading(a, "Higher sales paid for less than two thirds of the new costs", "EBITDA 2024 to 2026, QR m"), [("2024", 61.6), ("Sales growth", 20), ("Energy", -15.2), ("Empty space", -9.8), ("Wages", -8.6), ("2026", 48)], up_is_bad=False)
    d.insights(b, "What is behind it", [("bolt", "Energy: 15.2m", "Tariffs rose and two sites still run old cooling units."), ("package", "Empty space: 9.8m", "We cool the full building, even when racks are empty."), ("people", "Wages: 8.6m", "In line with the market, so not the first lever."), ("target", "Focus", "**Energy and empty space are 74% of the new cost.**")])

    # 2. Cause: a table for the facts, a map for the pattern.
    d.new("North and South bring 28% of sales but only 3% of EBITDA, because up to 46% of their space is empty and they use the most energy", SRC, "three sites are healthy. The effort can go to two sites only.")
    a, b = d.split(d.body, [52, 48], 20)
    up, dn = d.split(a, [60, 40], 14, down=True)
    d.table(d.heading(up, "Three sites earn almost all the profit", "2026, QR m; energy in kWh per pallet"), ["Site", "Sales", "EBITDA", "Margin", "Filled", "Energy"],
            [["Port", "78", "21.8", "28%", "92%", "41"], ["Airport", "54", "15.1", "28%", "90%", "43"], ["City", "42", "9.7", "23%", "84%", "48"], ["North", "38", "**1.9**", "**5%**", "**61%**", "**72**"], ["South", "28", "**-0.5**", "**-2%**", "**54%**", "**79**"], ["Total", "240", "48.0", "20%", "", ""]], [1.5, 1, 1.1, 1, 1, 1], total=True)
    d.insights(dn, "Why these two sites", [("snow", "Old cooling units", "Built before 2005; they run at full power day and night."), ("truck", "Far from the main road", "Customers choose Port first, so **racks stay empty while costs run on.**")])
    d.quadrant(d.heading(b, "Empty sites are also the ones that waste energy", "Bubble size = sales"), ("Space filled, %", 45, 100), ("Energy per pallet", 30, 90),
               [dict(name="Port", x=92, y=41, d=34), dict(name="Airport", x=90, y=43, d=28, side="l"), dict(name="City", x=84, y=48, d=25, side="l"), dict(name="North: 61% filled", x=61, y=72, d=24, tone="bad"), dict(name="South: 54% filled", x=54, y=79, d=21, tone="bad")],
               ("Repair first", "Save energy", "Fill the space", "Keep as they are"))

    # 3. Options: one question, three answers, then the test on criteria.
    d.new("Repairing both sites for 36m adds 17.5m a year, over four times the gain from closing", SRC, "repair is the only option that keeps the customers and pays back in about two years.")
    a, b = d.split(d.body, [54, 46], 20)
    d.fork(d.heading(a, "Three answers, and one creates real profit", "EBITDA effect a year at full run rate, QR m"), "What to do with North and South?",
           [dict(icon="wrench", name="Repair and fill", big="+17.5m", text="Costs 36m. New cooling units, then sell the space. **Pays back in 2.1 years.**", best=True), dict(icon="lock", name="Close both", big="+4.0m", text="Costs 14m to exit. Pays back in 3.5 years, and 66m of sales are lost."), dict(icon="tag", name="Sell both", big="-1.4m", text="Brings 45m once, but a competitor gets the sites and the customers.")])
    up, dn = d.split(b, [62, 38], 14, down=True)
    d.matrix(d.heading(up, "Repair is strongest on profit and customers", "Full circle = strong. Scores are the team's judgement."), ["Profit", "Customers", "Speed", "Low risk"], [("Repair and fill", "", [4, 4, 2, 3]), ("Close both", "", [2, 0, 3, 2]), ("Sell both", "", [0, 1, 3, 3])], best=0)
    d.insights(dn, "The price of the best option", [("clock", "It is slower", "The full gain arrives in 2029, two years after approval."), ("warning", "It needs new customers", "**Without them, the repair saves energy only.**")])

    # 4. Value: base case first, then what moves it.
    d.new("The repair lifts EBITDA to 65.5m by 2029 and creates 22.6m of value, and it stays positive even if the sites fill slowly", SRC, "the value stays positive in every tested case. Occupancy is the number to watch.")
    a, b = d.split(d.body, [54, 46], 20)
    d.bridge(d.heading(a, "Filling the space brings the largest gain", "EBITDA 2026 to 2029, QR m"), [("2026", 48), ("Energy refit", 6.2), ("Fill space", 7.8), ("New prices", 3.5), ("2029", 65.5)], up_is_bad=False)
    up, mid, dn = d.split(b, [17, 45, 38], 12, down=True)
    d.kpis(up, [("cash", "22.6m", "net present value to 2032, at 10%"), ("clock", "2.1 years", "to earn back the 36m")], best=0)
    d.ranges(d.heading(mid, "Occupancy moves the value most"), 22.6, [("Space filled", 9.4, 28.9, "9.4", "28.9"), ("Energy saving", 16.8, 28.4, "16.8", "28.4"), ("Repair cost, 15% up or down", 17.2, 28.0, "17.2", "28.0")], "m", "Value")
    d.insights(dn, "How to read the risk", [("search", "Base case", "Both sites reach 85% filled by 2029."), ("shield", "Weak case", "At 70% filled, **the project is still worth 9.4m.**")])

    # 5. Plan: time, risk and the decision.
    d.new("Approve 36m in January 2027: gains reach 9.0m in 2028 and 17.5m a year from 2029", SRC, "approve 36m, starting with 12m for North, and name one project owner by 31 January 2027.")
    top, low = d.split(d.body, [54, 46], 14, down=True)
    d.gantt(d.heading(top, "North first, then South, so that customers always have space"), ["H1 2027", "H2 2027", "H1 2028", "H2 2028", "2029"],
            [("Refit North", "Operations, 12m", 0, 1, "New cooling units", "bad"), ("Refit South", "Operations, 18m", 1.5, 2.5, "New cooling units", "bad"), ("Racks and systems", "IT, 6m", 1, 3, "Space sold online", "calm"), ("Sales campaign", "Commercial", 1, 4, "From 61% and 54% to 85% filled", "good"), ("Full gain", "Finance", 4, 4, "17.5m a year", "watch")])
    a, b = d.split(low, [60, 40], 18)
    d.risks(d.heading(a, "Three risks, and each has an answer"), [("Sites fill slowly", 2, 3, "Sign two anchor customers before the South refit starts"), ("Refit costs more", 2, 2, "Fixed-price contract; 15% increase already tested"), ("Service stops during work", 1, 3, "Refit one hall at a time; Port takes the overflow")])
    d.insights(b, "What we ask today", [("check", "Approve the budget", "**36m: 12m North, 18m South, 6m systems.**"), ("person", "Name one owner", "Reports filled space and energy use every month."), ("flag", "Set a stop point", "South starts only if North stays on budget.")])
    return d.save(path)


if __name__ == "__main__":
    build(*sys.argv[1:2], **(dict(template=sys.argv[2]) if len(sys.argv) > 2 else {}))   # output.pptx [reference.pptx]
