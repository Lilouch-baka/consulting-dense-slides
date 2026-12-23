"""Twenty-three more page types. All companies and figures are invented. Take the reasoning and the way the forms support
each other; choose forms, proportions and words again for the user's data."""
import sys
from consulting_deck import Deck

SRC = "Demonstration data; all figures are invented."


def executive_summary(d):
    d.new("Repairing two of five sites for 36m adds 17.5m a year and pays back in about two years", SRC, "approve the 36m now; each later quarter delays the gain.", "What is the answer in one page?")
    d.summary(d.body, [("trend", "Profit falls while sales grow", "Energy and empty space added more cost than the new sales brought in.", "-13.6m", "EBITDA in two years"), ("pin", "The problem sits in two sites", "North and South bring 28% of sales, but almost none of the profit. Up to 46% of their space is empty.", "3%", "of EBITDA from two sites"), ("wrench", "Repair is the best option", "Closing gains far less, and selling gives the customers to a competitor.", "+17.5m", "EBITDA a year from 2029"), ("shield", "The risk is limited", "The value stays positive even if the sites reach only 70% filled.", "9.4m", "value in the weak case"), ("flag", "The first step is small", "North starts first with 12m. South starts only if North stays on budget.", "12m", "needed for the first step")])


def scenario_cards(d):
    d.new("Option C repairs all 64 lifts for the lowest price, so we recommend it", SRC, "C is the cheapest option that leaves no lift unsafe.", "Which repair option should we choose?")
    d.cards(d.body, [dict(tag="A", kicker="TODAY", name="No change", big="1.2m", unit="a year", rows=[("Lifts repaired", "18"), ("Stops a month", "31"), ("Unsafe lifts in 2030", "22"), ("Extra cost", "0"), ("Ready in", "never")], note="Cheapest now, but one lift in three becomes unsafe."), dict(tag="B", kicker="SMALL STEP", name="Oldest lifts only", big="1.9m", unit="a year", rows=[("Lifts repaired", "40"), ("Stops a month", "14"), ("Unsafe lifts in 2030", "9"), ("Extra cost", "+0.7m"), ("Ready in", "2029")], note="Better, but nine lifts still wait."), dict(tag="C", kicker="RECOMMENDED", name="All lifts, in steps", big="2.6m", unit="a year", rows=[("Lifts repaired", "64"), ("Stops a month", "5"), ("Unsafe lifts in 2030", "0"), ("Extra cost", "+1.4m"), ("Ready in", "2030")], note="Every lift is safe, with one contract.", best=True), dict(tag="D", kicker="FASTEST", name="All lifts at once", big="4.1m", unit="a year", rows=[("Lifts repaired", "64"), ("Stops a month", "4"), ("Unsafe lifts in 2030", "0"), ("Extra cost", "+2.9m"), ("Ready in", "2028")], note="Two years earlier, but visitors lose half of the lifts.")])


def share_of_total(d):
    d.new("Three suppliers take 72% of our spending, so three contracts decide most of the savings", SRC, "renegotiate three contracts before looking at the other suppliers.", "Where can we save quickly?")
    a, b = d.split(d.body, [54, 46], 22); up, dn = d.split(b, [50, 50], 14, down=True)
    d.donut(d.heading(a, "Supplier A alone is a third of the total", "Share of 50m spending, 2026"), [("Supplier A", 33, "33%"), ("Supplier B", 23, "23%"), ("Supplier C", 16, "16%"), ("Suppliers D to H", 18, "18%"), ("62 others", 10, "10%")], ("50m", "a year"))
    d.table(d.heading(up, "The savings follow the size"), ["Contract", "Spend", "Saving", "Ends"], [["Supplier A", "16.5m", "**1.6m**", "Mar 2027"], ["Supplier B", "11.5m", "0.9m", "Jun 2027"], ["Supplier C", "8.0m", "0.5m", "Dec 2027"], ["Total", "36.0m", "3.0m", ""]], [1.5, 1, 1, 1.2], total=True)
    d.insights(dn, "How to use it", [("calendar", "Act before March", "**Contract A renews by itself on 31 March.**"), ("scale", "Compare first", "Two other suppliers offer the same service for 10% less."), ("people", "One team", "Buying and operations negotiate together.")])


def sales_funnel(d):
    d.new("We lose 60% of customers between offer and contract, and slow answers are the main reason", SRC, "answering faster costs less than finding new customers.", "Where do we lose customers?")
    a, b = d.split(d.body, [60, 40], 22)
    d.funnel(d.heading(a, "The largest loss comes after the offer", "Customers in 2026"), [("Asked for information", 1200, "1,200", "From the website and trade fairs"), ("Had a meeting", 720, "720", "60% go on, as in other companies"), ("Received an offer", 500, "500", "69% go on"), ("Signed a contract", 200, "200", "Only 40% go on; the market reaches 55%")])
    d.insights(b, "Why offers do not become contracts", [("clock", "We are slow", "An offer takes 12 days. **Competitors need 4 days.**"), ("tag", "Price is not the reason", "Only one lost customer in five names the price."), ("chat", "No follow-up", "Half of the offers never get a second call."), ("target", "What is possible", "At 55%, the same 500 offers would bring 275 contracts.")])


def sensitivity_grid(d):
    d.new("The project keeps a positive value in 14 of 15 cases; only low use with a 12% rate loses money", SRC, "protect the number of users first; the interest rate matters less.", "How safe is the result?")
    a, b = d.split(d.body, [64, 36], 20)
    d.heatmap(d.heading(a, "Value falls faster with fewer users than with a higher rate", "Net present value, QR m. The outlined cell is the base case."), ["70% use", "80% use", "90% use", "100% use", "110% use"], [("Rate 8%", [4.1, 12.6, 21.0, 29.5, 38.0]), ("Rate 10%", [1.2, 8.9, 16.6, 24.3, 32.0]), ("Rate 12%", [-1.4, 5.6, 12.6, 19.6, 26.6])], "{:.1f}", (1, 2), corner="Rate / use of capacity")
    d.insights(b, "How to read the table", [("search", "Base case: 16.6m", "90% use and a rate of 10%."), ("people", "Users matter most", "10 points less use costs 7.7m of value."), ("percent", "The rate matters less", "Two points more cost 4.0m in the base case."), ("shield", "Safety limit", "**Below 70% use, we stop the second phase.**")])


def priorities_pyramid(d):
    d.new("Of 48 requests, 6 are urgent for safety; they need 9m and must come before comfort work", SRC, "fund levels 1 and 2 this year, and plan levels 3 and 4 later.", "What must be done first?")
    a, b = d.split(d.body, [58, 42], 22)
    d.pyramid(d.heading(a, "Four levels, from danger to comfort"), [("Safety: 6 requests, 9m", "Fire doors, lifts and electrical panels. The law requires them."), ("Service: 11 requests, 14m", "Pumps and cooling. A failure stops the building."), ("Cost: 13 requests, 8m", "Lighting and insulation. They pay back in 3 to 5 years."), ("Comfort: 18 requests, 12m", "Lobby, garden and signs. They can wait without risk.")])
    up, dn = d.split(b, [44, 56], 14, down=True)
    d.bars(d.heading(up, "Safety and service need 23m of 43m"), [("Safety", 9, "9m"), ("Service", 14, "14m"), ("Cost", 8, "8m"), ("Comfort", 12, "12m")], best=0)
    d.insights(dn, "The rule we used", [("warning", "Danger first", "**Any risk to people goes to level 1.**"), ("bolt", "Then service", "What stops the building comes second."), ("coins", "Then money", "Work that pays for itself comes before comfort.")])


def growth_loop(d):
    d.new("More drivers shorten waiting to 4 minutes, which brings more riders and pays for more drivers", SRC, "put the first money into drivers, because they start the loop.", "How does the business grow by itself?")
    a, b = d.split(d.body, [66, 34], 20)
    d.cycle(a, "Growth feeds growth", [("car", "More drivers", "Each 100 new drivers cover one more district. In 2026 we grew from 600 to 900 drivers."), ("clock", "Shorter waiting", "The average wait fell from 9 to 4 minutes. This is the main reason to choose us."), ("people", "More riders", "Riders grew by 45% where waiting is under 5 minutes, and by 8% elsewhere."), ("cash", "Better income", "Drivers earn 20% more per hour, so new drivers come without extra advertising.")])
    d.insights(b, "What we learned", [("key", "Where to push", "**Drivers move all other numbers.**"), ("warning", "What can break it", "If waiting rises above 7 minutes, riders leave within one month."), ("pin", "Next step", "Open two districts, with 200 drivers and 5m."), ("search", "What we measure", "Waiting time by district, every week.")])


def work_process(d):
    d.new("Checking takes 9 of the 16 days, so faster checks and decisions cut the total to 8 days", SRC, "change the checking step first: it brings 6 of the 8 days.", "Why does approval take so long?")
    a, b = d.split(d.body, [66, 34], 14, down=True)
    d.process(a, [("document", "Request", ["The customer sends one form", "Missing papers are found at once"], "2 days"), ("search", "Check", ["Three teams check one after another", "Files wait between the teams", "One file in three goes back"], "9 days"), ("chat", "Decide", ["One manager decides", "Meeting twice a week"], "3 days"), ("check", "Deliver", ["Contract sent by email", "Work starts the next day"], "2 days")], best=1)
    l, r = d.split(b, [50, 50], 18)
    d.insights(l, "What we change", [("layers", "Check at the same time", "**Three teams work in parallel: 9 days become 3.**"), ("calendar", "Decide every day", "A short daily meeting saves 2 more days.")])
    d.insights(r, "What it brings", [("clock", "From 16 to 8 days", "Faster than our two main competitors."), ("person", "4 people free", "They can answer customers instead of moving files.")])


def results_against_target(d):
    d.new("We reached 4 of 6 targets; empty space and energy missed and cost us 6.1m together", SRC, "the two misses have the same source: the old sites.", "Did we do what we promised?")
    a, b = d.split(d.body, [60, 40], 22)
    d.targets(d.heading(a, "Four targets reached, two missed", "Result 2026; the black line is the target"), [("Sales, m", 240, 235, "240 / 235", True), ("Customers", 412, 400, "412 / 400", True), ("On-time delivery, %", 97, 95, "97 / 95", True), ("Staff turnover kept low, %", 91, 90, "91 / 90", True), ("Space filled, %", 78, 88, "78 / 88", False), ("Energy saved, %", 3, 12, "3 / 12", False)])
    d.insights(b, "Behind the numbers", [("star", "What went well", "New contracts in food and medicine brought 5m more than planned."), ("package", "Space: 3.9m missed", "North and South lost two large customers in spring."), ("bolt", "Energy: 2.2m missed", "The new cooling units arrived nine months late."), ("flag", "For 2027", "**Keep all six targets and add one owner for each.**")])


def gap_between_two_points(d):
    d.new("Women earn 4% to 14% less than men in the same job, and the gap is largest in sales", SRC, "correct sales first: 38 people and 0.9m close the largest gap.", "Do we pay fairly?")
    a, b = d.split(d.body, [64, 36], 20)
    d.dumbbell(d.heading(a, "A gap exists in every team", "Average monthly pay, QR thousand, same job level"), [("Sales", 21.0, 18.1, "14% less"), ("Technology", 24.5, 22.1, "10% less"), ("Finance", 20.0, 18.6, "7% less"), ("Operations", 15.5, 14.7, "5% less"), ("Human resources", 17.0, 16.3, "4% less")], ("Men", "Women"))
    d.insights(b, "What explains it", [("percent", "Bonus rules", "In sales, half of the pay is a bonus that each manager decides."), ("person", "Starting pay", "Women were hired at lower pay and never caught up."), ("cash", "Cost to correct", "**2.1m a year closes the gap in all teams.**"), ("calendar", "When", "Sales in January, the other teams by July 2027.")])


def plan_against_actual(d):
    d.new("Profit is 4.2m below plan, because energy and wages rose more than sales helped", SRC, "sales are on track; the correction must come from energy.", "Are we on budget?")
    a, b = d.split(d.body, [64, 36], 20)
    d.variance(d.heading(a, "Costs explain the whole difference"), [("Sales", 184.0, 180.0, True), ("Materials", 62.5, 61.0, False), ("Wages", 48.2, 46.0, False), ("Energy", 23.5, 19.0, False), ("Other costs", 18.0, 18.0, False), ("Profit", 31.8, 36.0, True)], ("Actual", "Plan"), "QR m, January to September 2026")
    d.insights(b, "Why it happened", [("trend", "Sales: +4.0m", "Two new customers started earlier than planned."), ("bolt", "Energy: +4.5m", "The new tariff in April was not in the plan. **This is the largest miss.**"), ("people", "Wages: +2.2m", "Extra shifts for the new customers."), ("search", "Full year", "Without action, profit ends about 5.5m below plan.")])


def sources_and_uses(d):
    d.new("The 150m purchase is fully funded: 60% from bank loans and 40% from our own money", SRC, "the funding is safe, but it leaves only 10m of free loan capacity.", "How do we pay for the purchase?")
    a, b = d.split(d.body, [64, 36], 20)
    d.stacks(d.heading(a, "Every riyal needed has a source", "QR m"), ("Needed", [("Price for the shares", 118), ("Existing loans repaid", 22), ("Fees and taxes", 6), ("Cash for daily needs", 4)]), ("Funded", [("Bank loan, 5 years", 75), ("Bank loan, 7 years", 15), ("Our own cash", 45), ("New money from owners", 15)]))
    d.insights(b, "Is it safe?", [("scale", "Loans: 3.6 times EBITDA", "The bank allows up to 4.0 times."), ("shield", "Interest is covered", "EBITDA of 25m pays the yearly interest four times."), ("warning", "Main limit", "**If EBITDA falls below 22.5m, we break the bank's rule.**"), ("calendar", "Next date", "The bank's offer is valid until 15 March.")])


def four_views(d):
    d.new("We are strong in service, but 41% of sales depend on 2 customers: the first risk to solve", SRC, "use the strong service record to win customers in a second market.", "Where do we stand today?")
    a, b = d.split(d.body, [70, 30], 18)
    d.grid4(a, [("star", "What we do well", ["97% of deliveries arrive on time", "Customers stay for 7 years on average", "Lowest accident rate in the market"]), ("warning", "What is weak", ["2 customers bring 41% of sales", "Three systems that do not share data", "Average age of the trucks is 9 years"]), ("up", "What we can gain", ["Food delivery grows by 12% a year", "Two smaller competitors are for sale", "New port opens in 2028"]), ("shield", "What can hurt us", ["Fuel prices, now 24% of cost", "A new competitor with electric trucks", "Few trained drivers in the region"])], best=1)
    d.insights(b, "What to do with it", [("target", "First", "**No customer above 15% of sales by 2029.**"), ("truck", "Second", "Replace 30 of 85 trucks."), ("swap", "Third", "Bring the three systems into one.")])


def strategy_house(d):
    d.new("One goal for 2030, to double profit to 96m, rests on 4 programmes that each have an owner", SRC, "stop projects that support none of the four programmes.", "What is our strategy?")
    a, b = d.split(d.body, [76, 24], 14, down=True)
    d.house(a, "Double profit to 96m by 2030", [("wrench", "Repair sites", "Modern cooling in North and South. Brings 17.5m a year. Owner: Operations."), ("people", "Win customers", "Food and medicine customers with long contracts. Brings 14m. Owner: Sales."), ("bolt", "Save energy", "Solar roofs and night cooling at all sites. Brings 9m. Owner: Technology."), ("globe", "Enter Oman", "One site with a local partner from 2028. Brings 7.5m. Owner: Strategy.")], "Trained people, one data system and safe work every day")
    d.kpis(b, [("cash", "48m to 96m", "profit, 2026 to 2030"), ("layers", "4 programmes", "bring 48m together"), ("calendar", "2028", "half of the gain is reached"), ("flag", "11 projects", "stopped, they fit no programme")], best=0)


def small_multiples(d):
    d.new("Only 2 of 6 branches grew every year; Lusail and Wakra bring all of the new sales", SRC, "copy the Lusail method in Doha and Rayyan before opening new branches.", "Which branches really grow?")
    a, b = d.split(d.body, [72, 28], 18); Y = ["2023", "2024", "2025", "2026"]
    d.multiples(d.heading(a, "Same scale for all, so the difference is easy to see", "Sales, QR m"), Y, [("Lusail", [12, 17, 23, 30], "+18m in three years", True), ("Wakra", [8, 11, 15, 19], "+11m in three years", True), ("Doha", [31, 32, 31, 30], "Large, but flat", False), ("Rayyan", [22, 23, 22, 22], "Flat for four years", False), ("Khor", [14, 13, 12, 11], "Falls every year", False), ("Sheehaniya", [9, 9, 8, 7], "Falls since 2024", False)])
    d.insights(b, "What Lusail does", [("clock", "Open longer", "Until 23:00, when half of the visits happen."), ("person", "Own manager", "Decides on prices and staff."), ("star", "Result", "**Customers come back 3 times a month.**")])


def maturity_levels(d):
    d.new("Data is at level 1 of 4 and holds back planning, so it must improve before new tools are bought", SRC, "buy no new planning tool before the data reaches level 3.", "Are we ready for digital planning?")
    a, b = d.split(d.body, [78, 22], 14, down=True)
    d.levels(d.heading(a, "Today against the level we need in 2028"), ["1 Basic", "2 Repeated", "3 Managed", "4 Leading"], [("Data", 1, 3, "One customer list instead of five; one owner for data"), ("Planning", 2, 4, "Monthly plan becomes a weekly plan, with one method"), ("People", 2, 3, "Train 40 planners; hire 3 data experts"), ("Systems", 3, 3, "Good enough: no investment needed now"), ("Leadership", 2, 3, "Directors use the same numbers in every meeting")])
    d.kpis(b, [("warning", "5 lists", "of customers, none complete"), ("clock", "12 days", "to prepare one plan"), ("cash", "4.5m", "cost until 2028"), ("trend", "2.8m a year", "less waste and overtime")], best=0)


def rank_change(d):
    d.new("We fell from place 1 to place 3 in customer rating, while Gulf Line rose by 1.3 points", SRC, "win back the rating through delivery information, not through price.", "How do customers see us?")
    a, b = d.split(d.body, [60, 40], 20)
    d.slope(d.heading(a, "Two competitors passed us in two years", "Customer rating, 1 to 10"), ("2024", "2026"), [("We", 8.2, 7.4, True), ("Gulf Line", 6.9, 8.2, False), ("Blue Freight", 7.6, 7.9, False), ("Desert Way", 7.1, 6.6, False), ("Coast", 6.2, 6.0, False)], "{:.1f}")
    d.insights(b, "What changed", [("globe", "Gulf Line shows every parcel", "Its app gives the exact time. Ours gives only the day."), ("chat", "Our answers are slow", "Waiting on the phone grew from 2 to 9 minutes."), ("tag", "Price is not the reason", "Customers rate our price higher than in 2024."), ("target", "What helps most", "**Live tracking explains 60% of the difference.**")])


def market_map(d):
    d.new("Food is the largest market at 400m, but we hold only 8% of it; this is our best chance to grow", SRC, "move sales people from industry to food.", "Where is the room to grow?")
    a, b = d.split(d.body, [68, 32], 20)
    d.mekko(d.heading(a, "We are strong where the market is small", "Width = market size; height = share in %"), [("Food", 400, "400m", [8, 52, 40]), ("Medicine", 220, "220m", [18, 45, 37]), ("Industry", 160, "160m", [38, 30, 32]), ("Fashion", 120, "120m", [25, 25, 50])], ["We", "Largest competitor", "All others"])
    d.insights(b, "What the map tells us", [("grid", "Size", "Food is 44% of the 900m market."), ("percent", "Our share", "38% in industry, but only 8% in food."), ("up", "What one point is worth", "**One more point in food is 4m of sales.**"), ("snow", "What we need", "Two cooled trucks and a food licence.")])


def customer_voices(d):
    d.new("3 of 4 customers ask for the same thing: tell us early when a delivery is late", SRC, "a message costs almost nothing; a surprise costs the customer.", "What do customers really want?")
    a, b = d.split(d.body, [64, 36], 20)
    d.voices(d.heading(a, "In their own words", "Invented quotes; use only real ones in your deck"), [("A late truck is fine. A late truck that nobody told me about is not.", "Kitchen manager, hotel", "Information matters more than speed"), ("I call three times to learn where my order is.", "Buyer, supermarket", "Tracking would save time on both sides"), ("The driver is excellent. The office never answers.", "Owner, pharmacy", "The problem is in the office, not on the road")])
    up, dn = d.split(b, [54, 46], 14, down=True)
    d.bars(d.heading(up, "What 120 customers ask for first"), [("Early message", 74, "74%"), ("Exact time", 58, "58%"), ("Lower price", 31, "31%"), ("Evening delivery", 22, "22%")], best=0)
    d.insights(dn, "What we do", [("chat", "From March", "**A message goes out one hour before any delay.**"), ("person", "One contact", "Each customer gets one name and one number.")])


def project_team(d):
    d.new("One decision group and 4 team leads run the project, so every question has one owner", SRC, "confirm the four leads this week; the plan depends on them.", "Who decides, and who does the work?")
    a, b = d.split(d.body, [76, 24], 14, down=True)
    d.org(a, ("Decision group: 3 directors", "Meets every 2 weeks; decides above 1m"), [("wrench", "Technical lead", "Operations", ["Chooses the cooling units", "Checks quality at the site", "Reports the date of each hall"]), ("cash", "Finance lead", "Finance", ["Follows the 36m budget", "Approves payments up to 1m", "Reports the forecast monthly"]), ("people", "Customer lead", "Sales", ["Informs 60 customers", "Moves goods between sites", "Signs new customers"]), ("shield", "Safety lead", "Quality", ["Stops the work if needed", "Trains 45 workers", "Checks the permits"])])
    d.kpis(b, [("calendar", "Every 2 weeks", "decision group meets"), ("clock", "48 hours", "longest wait for an answer"), ("coins", "1m", "limit for a team lead")], best=1)


def status_board(d):
    d.new("4 of 6 workstreams are on track; permits are 5 weeks late and now threaten the opening date", SRC, "ask the city for a shared meeting this week; without permits, June is not possible.", "Will we open on time?")
    a, b = d.split(d.body, [80, 20], 12, down=True)
    d.scorecard(d.heading(a, "Status on 20 December 2026"), [("Building", "82%", "80%", "good", "up", "Roof closed; inside work has started"), ("Permits", "3 of 7", "6 of 7", "bad", "down", "**Fire permit is missing; it blocks the kitchen**"), ("Staff hired", "41", "45", "watch", "up", "Four cooks are missing; offers are sent"), ("Suppliers", "12", "12", "good", "flat", "All contracts are signed"), ("Systems", "90%", "85%", "good", "up", "Test with real orders in January"), ("Budget used", "14.2m", "14.5m", "good", "flat", "0.3m below plan")])
    d.kpis(b, [("calendar", "1 June", "planned opening"), ("warning", "5 weeks", "delay in permits"), ("cash", "0.4m", "cost of each month of delay")], best=1)


def question_tree(d):
    d.new("Of 7 possible reasons for lower profit, 3 are confirmed, and all three are about cost", SRC, "stop the work on prices; put the team on energy and space.", "What have we tested so far?")
    a, b = d.split(d.body, [74, 26], 18)
    d.issues(a, "Why does profit fall?", [("Do we sell less?", [("Fewer customers", "No: customers grew by 6%", "no"), ("Lower prices", "No: prices rose by 2%", "no")]), ("Do we spend more?", [("Energy", "**Yes: 15.2m more**", "yes"), ("Empty space", "**Yes: 9.8m more**", "yes"), ("Wages", "Yes: 8.6m, as in the market", "yes")]), ("Did the mix change?", [("Smaller orders", "Data arrives in January", "open"), ("More express work", "No: the share is stable at 11%", "no")])])
    d.insights(b, "What is next", [("check", "Confirmed", "Costs explain all of the fall."), ("search", "Still open", "Order size; one week of work."), ("cross", "Closed", "Prices, customers and express work.")])


def key_dates(d):
    d.new("The licence ends in October 2027, so the decision must come by March to avoid a gap", SRC, "a decision after March means renting space for 0.6m a month.", "By when must we decide?")
    a, b = d.split(d.body, [46, 54], 16, down=True)
    d.milestones(d.heading(a, "Seven months of work are needed before the licence ends"), 1, 12, [dict(at=1.5, big="January", text="Compare three locations and their cost", icon="search"), dict(at=3, big="March", text="Decide on one location: the last safe date", icon="flag", tone="watch"), dict(at=7, big="July", text="Building work ends; move in two steps", icon="truck"), dict(at=10, big="October", text="The licence for the old site ends", icon="warning", tone="bad")])
    l, r = d.split(b, [58, 42], 20)
    d.table(d.heading(l, "The three locations"), ["Location", "Rent a year", "Work", "Ready", "Distance"], [["Port road", "3.1m", "4 months", "July", "6 km"], ["Old market", "2.4m", "8 months", "November", "2 km"], ["Ring road", "3.8m", "2 months", "May", "11 km"]], [1.4, 1.2, 1.1, 1.2, 1], best=0)
    d.insights(r, "Why Port road", [("check", "Ready in time", "**Three months before the licence ends.**"), ("cash", "Fair rent", "0.7m a year below Ring road."), ("cross", "Old market is too late", "It opens one month after the licence ends.")])


PAGES = [executive_summary, scenario_cards, share_of_total, sales_funnel, sensitivity_grid, priorities_pyramid, growth_loop, work_process, results_against_target,
         gap_between_two_points, plan_against_actual, sources_and_uses, four_views, strategy_house, small_multiples, maturity_levels, rank_change, market_map,
         customer_voices, project_team, status_board, question_tree, key_dates]


def build(path="page_library_2.pptx", **look):
    d = Deck(**look)
    for p in PAGES:
        p(d)
    return d.save(path)


if __name__ == "__main__":
    build(*sys.argv[1:2], **(dict(template=sys.argv[2]) if len(sys.argv) > 2 else {}))   # output.pptx [reference.pptx]
