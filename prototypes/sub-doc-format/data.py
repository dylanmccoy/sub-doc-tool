"""PROTOTYPE. Made-up article. Markup: *italic*  ^small caps^"""
TITLE = "Sidewalk Robots and the Law (made-up article)"
def E(n, old, status, who, atl, btl, full=None, old_atl=None, old_btl=None, src=(), notes="", why=""):
    return dict(n=n, old=old, status=status, who=who, atl=atl, btl=btl, full=full, old_atl=old_atl or atl,
                old_btl=old_btl or btl, src=src, notes=notes, why=why)
ENTRIES = [
 E(1, 1, "unchanged", "Person A", "Delivery robots now operate on public sidewalks in many cities.",
   "^Fictional Transit Inst.^, ^Robots on Sidewalks^ 4 (2021).",
   src=[("ROBOTS ON SIDEWALKS   p. 4", ["By the end of the survey period, delivery robots were", "operating on public sidewalks in 41 of the 60 cities", "that responded."], (0, 3))],
   notes="Matches. 41 of 60 cities."),
 E(2, None, "new", "Unassigned", "Most of these programs began as short pilots.",
   "*See* Made-Up City, Ordinance 12-B § 3 (2020) (authorizing a six-month pilot).", why="Added in draft 2"),
 E(3, 2, "renumbered", "Person A", "Some courts treat the robots as vehicles,",
   "*See, e.g.*, *Example v. Sample*, 1 Fict. Rep. 23, 25 (2019).",
   full="Some courts treat the robots as vehicles, while most states classify them as pedestrians.",
   src=[("EXAMPLE v. SAMPLE   p. 25", ["We hold that a wheeled delivery device is a", "\"vehicle\" within the meaning of the statute.", "The judgment below is affirmed."], (0, 2))],
   notes="Holding is on p. 25.", why="Number only"),
 E(4, 3, "changed", "Person A", "while most states classify them as pedestrians.",
   "*See* ^Fictional Transit Inst.^, *supra* note 1, at 9.",
   full="Some courts treat the robots as vehicles, while most states classify them as pedestrians.",
   old_atl="while several states classify them as pedestrians.",
   src=[("ROBOTS ON SIDEWALKS   p. 9", ["Twelve states classify the devices as pedestrians", "for purposes of right-of-way rules."], (0, 1))],
   notes="Source says twelve states.", why="ATL: \"several\" is now \"most\""),
 E(5, 4, "changed", "Person B", "Cities have responded with permit systems.",
   "*Placeholder v. City of Nowhere*, 2 Fict. Rep. 110, 114 (2020); *Test v. Mock*, 3 Fict. Rep. 7, 9 (2022).",
   old_btl="*Placeholder v. City of Nowhere*, 2 Fict. Rep. 110, 112 (2020).",
   src=[("PLACEHOLDER v. CITY OF NOWHERE   p. 112", ["The city requires each operator to hold a permit", "before placing a device on any sidewalk."], (0, 2))],
   why="BTL: page 112 is now 114; one source added"),
 E(6, 5, "minor", "Person B", "Permit fees vary widely.",
   "*Compare* Nowhere Code § 8, *with* Elsewhere Code § 21.",
   old_btl="Compare Nowhere Code § 8, with Elsewhere Code § 21.",
   src=[("NOWHERE CODE   § 8", ["The annual permit fee is $50 per device."], (0, 1)), ("ELSEWHERE CODE   § 21", ["Operators shall pay $900 per device each year."], (0, 1))],
   why="BTL: italics only"),
 E(7, 7, "unsure", "Person B", "Insurance requirements have proved more contentious than fees.",
   "Pat Placeholder, *Insuring the Sidewalk*, 5 Fict. L. Rev. 201, 210 (2023).",
   old_atl="Insurers have been slow to respond to these programs.",
   old_btl="Pat Placeholder, *Who Pays?*, 4 Fict. L. Rev. 88, 90 (2021).",
   src=[("WHO PAYS?   p. 90", ["Insurers have been slow to write policies for", "sidewalk devices."], (0, 2))],
   why="Could be old FN 7 rewritten, or a new footnote"),
]
DELETED = [E(None, 6, "deleted", "Person B", "Fees are usually waived for nonprofits.", "Nowhere Code § 11.",
   src=[("NOWHERE CODE   § 11", ["Fees are waived for nonprofit operators."], (0, 1))], why="Not in draft 2")]
UNSURE = ("The tool can't tell whether this is old FN 7 rewritten or a new footnote. The old sourcing is included here. "
          "Keep it if it still applies, or delete it if it doesn't. Nothing is lost: round 1 still has it.")
