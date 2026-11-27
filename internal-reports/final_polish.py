from pathlib import Path
import re
p=Path('competitive-topologies.html');s=p.read_text()
changes={
'The Decay Function of Monopolistic Institutions':'How Monopolistic Institutions Decay',
'Network Topology and Governance Design Space':'Network Structure and Governance',
'Infrastructure Determining Possibility Space':'Infrastructure and Direct Participation',
'Decentralized Autonomous Organizations as Governance Substrate':'How Decentralized Autonomous Organizations Carry Out Decisions',
'Policy Markets and Skin-in-Game Truth Seeking':'Policy Markets and Forecast Accountability',
'Dynamic Rather Than Static Governance':'Governance That Adapts',
'Without competitive pressure to improve service quality, monopolistic institutions prioritize internal convenience over service quality.':'Without competitive pressure, monopolistic institutions prioritize internal convenience over service quality.',
'They complement voice and vote with accountability between election cycles.':'Exit rights complement voice and vote with accountability between election cycles.',
'This concentration of risk makes bold experimentation too costly, producing paralysis that better deliberation cannot resolve.':'Concentrated risk makes bold experimentation too costly and causes democratic paralysis.',
'Citizens could express nuanced preferences across multiple dimensions. Citizens could vote directly on issues they care about and delegate other decisions to trusted representatives.':'Citizens could express nuanced preferences across multiple dimensions by voting directly on issues they care about and delegating other decisions to trusted representatives.'
}
for a,b in changes.items():assert a in s,a;s=s.replace(a,b)
old='<p>Democracy and human judgment remain central to these changes. The changes address the facts that institutions without competitive pressure invariably decay, that centralized systems cannot process complexity at the pace technology generates it, and that infrastructure designed for pre-digital constraints leaves enormous governance improvements unrealized.</p>\n'
assert old in s;s=s.replace(old,'')
a='Digital infrastructure makes direct participation, detailed preference expression, and transparent verification possible in ways legacy systems cannot.</p>'
b='Digital infrastructure makes direct participation, detailed preference expression, and transparent verification possible in ways legacy systems cannot. These changes retain democratic decision-making and human judgment.</p>'
assert a in s;s=s.replace(a,b);p.write_text(s)
p=Path('smart-assets.html');s=p.read_text()
changes={
'The Smart Asset Revolution':'How Smart Assets Work',
'Assets That Think':'Assets with Embedded Intelligence',
'The Paradigm Inversion':'Asset-Centered Finance',
'Decentralization in the Jurisdictional Direction':'Jurisdictional Decentralization',
'The Fundamental Distinction: Ledger vs Asset Decentralization':'Ledger and Asset Decentralization',
'The Compliance Context Revolution':'Compliance with Full Context',
'Frontier Horizons':'Frontier Applications',
'Conclusion: The Smart Asset Imperative':'Smart Assets and Jurisdictional Competition',
'In this architecture, jurisdictions form a decentralized network: DAOs, network states, special economic zones, and nations competing to harbor assets by providing superior services: arbitration, corporate registries, licensing, regulation, custody, and broker-dealer functions.':'In this architecture, DAOs, network states, special economic zones, and nations form a decentralized network. They compete to harbor assets through better arbitration, corporate registries, licensing, regulation, custody, and broker-dealer services.',
'Smart Assets provide complete compliance without surveillance through:':'Smart Assets provide complete compliance without surveillance using these safeguards:',
'The jurisdictions, institutions, and investors who recognize and act on it will define the next era of global finance.':'The jurisdictions, institutions, and investors who recognize these conditions and act on them will define the next era of global finance.',
'Jurisdictions, institutions, and investors will determine who leads that reformation.':'The remaining question is which jurisdictions, institutions, and investors will lead that reformation.'
}
for a,b in changes.items():assert a in s,a;s=s.replace(a,b)
# Adjacent legacy export spans otherwise join the end of one sentence to the next.
for a,b in [('>The same pressure affects entire jurisdictional frameworks.','> The same pressure affects entire jurisdictional frameworks.'),('>We are building the infrastructure through which value moves,','> We are building the infrastructure through which value moves,')]:
 assert a in s,a;s=s.replace(a,b,1)
p.write_text(s)
print('Final composition, headings, two spacing fixes and preservation corrections applied.')
