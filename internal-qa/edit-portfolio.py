from pathlib import Path
p=Path('programmable-institutions-portfolio.html');s=p.read_text()
r={
'<p class="article-subtitle">A comprehensive overview of all projects building the future of programmable economic infrastructure</p>':'<p class="article-subtitle">All projects building programmable economic infrastructure</p>',
'AI-powered platform providing five programmable primitives (Entities, Ownership, Financial Instruments, Identity, Consent) enabling Smart Assets to carry compliance across jurisdictions':'AI-powered platform with five programmable primitives: Entities, Ownership, Financial Instruments, Identity, Consent. Smart Assets use them to carry compliance across jurisdictions',
'Assets embedding compliance, identity, and operational intelligence, enabling autonomous cross-jurisdictional operations':'Assets that embed compliance, identity, and operational intelligence to operate autonomously across jurisdictions',
'Continuous compliance via attestation streams vs. episodic audits':'Continuous compliance through attestation streams instead of episodic audits',
'Solves whale dominance via provably fair randomness + liquidity fragmentation via dominant exchange model':'Solves whale dominance with provably fair randomness and liquidity fragmentation with a dominant exchange model',
'NASDAQ-listed Bitcoin treasury combining mining + Lombard staking yielding aggressive APY':'NASDAQ-listed Bitcoin treasury combining mining and Lombard staking to yield high APY',
'Solves construction industry ontology problem via standardized modules':'Solves the construction industry’s ontology problem through standardized modules',
'37 years manufacturing excellence: 30-story buildings in 15 days':'37 years of manufacturing experience: 30-story buildings in 15 days',
'Developing Coordination Science as unified discipline':'Developing Coordination Science as a unified discipline',
'Combines dynamical systems, network theory, mechanism design, statistical mechanics':'Combines dynamical systems, network theory, mechanism design, and statistical mechanics',
'Unlike traditional VC firms betting on individual companies, Momentum incubates <strong>entire ecosystems</strong> of interconnected companies spanning financial infrastructure, regulatory primitives, and jurisdictional services. Every portfolio company reinforces every other company, with $MASS token aligning incentives across the entire decentralized jurisdictional network.':
'Momentum incubates <strong>entire ecosystems</strong> of interconnected companies spanning financial infrastructure, regulatory primitives, and jurisdictional services. Every portfolio company reinforces every other company, with the $MASS token aligning incentives across the entire decentralized jurisdictional network.',
'<em>The flywheel:</em> Mass provides infrastructure → portfolio companies adopt and validate it → success attracts jurisdictions → jurisdictions deploy Mass → more Smart Assets flow through network → ecosystem compounds.':
'Mass provides infrastructure that portfolio companies adopt and validate. Their success attracts jurisdictions that deploy Mass, bringing more Smart Assets into the network and compounding the ecosystem’s growth.'
}
for a,b in r.items():
 assert s.count(a)==1,(a[:60],s.count(a));s=s.replace(a,b)
p.write_text(s)
# Fix existing malformed home links using the destination already used by each page's top navigation.
for n in ['programmable-institutions.html','programmable-institutions-portfolio.html']:
 p=Path(n);s=p.read_text();assert s.count('href="momentum.inc"')==1;s=s.replace('href="momentum.inc"','href="https://momentum.inc"');p.write_text(s)
print('Portfolio replacements:',len(r),'and two footer links repaired')
