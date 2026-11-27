from pathlib import Path
from html.parser import HTMLParser
import html, re, subprocess, json

ROOT = Path(__file__).parent
SOURCE = subprocess.check_output(['git', 'show', 'HEAD:momentum-monograph.html'], cwd=ROOT, text=True)

class Blocks(HTMLParser):
    def __init__(self, source):
        super().__init__()
        self.source = source
        self.starts = [0] + [i + 1 for i, c in enumerate(source) if c == '\n']
        self.cur = None
        self.blocks = []
    def sourcepos(self):
        line, col = self.getpos()
        return self.starts[line - 1] + col
    def handle_starttag(self, tag, attrs):
        if tag in ('p', 'h1', 'h2', 'h3', 'h4', 'li') and self.cur is None:
            self.cur = [tag, self.sourcepos(), []]
    def handle_data(self, data):
        if self.cur:
            self.cur[2].append(data)
    def handle_endtag(self, tag):
        if self.cur and self.cur[0] == tag:
            text = ''.join(self.cur[2]).strip()
            if text:
                end = self.sourcepos() + len(tag) + 3
                self.blocks.append({'tag': tag, 'start': self.cur[1], 'end': end,
                                    'text': text, 'raw': self.source[self.cur[1]:end]})
            self.cur = None

parsed = Blocks(SOURCE)
parsed.feed(SOURCE)
blocks = parsed.blocks
assert len(blocks) == 1431, len(blocks)
edits = {}

def change(i, old, new):
    raw = edits.get(i, blocks[i]['raw'])
    assert raw.count(old) == 1, (i, old, raw[:120])
    edits[i] = raw.replace(old, new, 1)

def rewrite(i, text):
    raw = blocks[i]['raw']
    split_markers = {
        222: [' These span ', 'the creator economy'],
        359: [' through negotiated'],
        553: [' with 25-75%'],
        554: [', ongoing operational support'],
        555: [', designs them'],
        573: [' Regulatory overreach'],
        574: [' Offices, residency'],
        556: [' through claims'],
        557: [' and create better rules'],
        680: [': Mass'],
        686: [' Broad Group'],
        695: [' Lombard'],
        1110: [' The fee'],
        1186: [' The bootstrap'],
    }
    if i in split_markers:
        cuts = [0] + [text.index(marker) for marker in split_markers[i]] + [len(text)]
        parts = [text[a:b] for a, b in zip(cuts, cuts[1:])]
        spans = list(re.finditer(r'(<span\b[^>]*>)(.*?)(</span>)', raw, re.S))
        assert len(spans) == len(parts) and all(not re.search(r'<(?!br\b)', m[2]) for m in spans), i
        for m, part in reversed(list(zip(spans, parts))):
            raw = raw[:m.start(2)] + html.escape(part, quote=False) + raw[m.end(2):]
        edits[i] = raw
        return
    match = re.fullmatch(r'(<(?:p|h[1-4]|li)\b[^>]*><span\b[^>]*>)(.*)(</span></(?:p|h[1-4]|li)>)', raw, re.S)
    assert match and not re.search(r'<(?!br\b)', match.group(2)), (i, raw[:140])
    edits[i] = match.group(1) + html.escape(text, quote=False) + match.group(3)

def remove(i):
    edits[i] = ''

# Opening: mechanism before promotional framing; retain the historical scope.
rewrite(220, 'Cryptographic primitives in finance, compliance, and regulation have converged with shifts in culture and law to create programmable institutions. They operate across networks, continents, and markets, with properties and behaviors not yet fully explored.')
rewrite(222, 'Momentum focuses on multi-trillion dollar networked opportunities in global financial, legal, compliance and regulatory infrastructure. These span the creator economy, digital assets, special economic zones, real world assets, network states, and more, extending beyond traditional private equity, venture capital and startup methodology.')
change(224, 'The conditions of Momentum’s founding bring about a novel approach to capital formation: it is a private equity firm that unlocks value via network effects rooted in the novel design and deployment of ', 'Momentum is a private equity firm built around the network effects of ')
change(224, ', explored in detail in this monograph. These novel network effects are amplified through a mix of incubation, acceleration and standard private equity methodology with the explicit goal of originating, incubating and scaling full-stack, end-to-end trillion dollar market ecosystems.', '. It combines incubation, acceleration and standard private equity methods to strengthen these effects, with the goal of originating, incubating and scaling full-stack, end-to-end trillion dollar market ecosystems.')
change(226, 'Unlike traditional private equity or venture capital, Momentum rarely concentrates the core of its investment of human or fiscal capital into external projects. Instead, Momentum leads in architecting, founding and growing constellations of companies that work in tandem to produce trillion dollar market cap outcomes: each such strategy we designate as distinct Momentum ', 'Momentum rarely concentrates its human or financial capital in external projects. It designs, founds and grows groups of companies that work together toward trillion dollar market cap outcomes. We call each coordinated strategy a Momentum ')
change(226, 'ecosystems', 'ecosystem')
change(226, ', which replace the seasonal “batches” of traditional venture incubators and accelerators.', ', replacing the seasonal “batches” of traditional venture incubators and accelerators.')
change(226, 'Contrary to the modest equity stakes (1–25%) of traditional VC allocation, Momentum partners typically cofound each core', 'Traditional VC allocations take equity stakes of 1–25%. Momentum partners typically cofound each core')
change(226, '&nbsp;company in the portfolio before hiring and incubating the founding team: in this way, Momentum partners move beyond “first check in” to assuming founding roles across product strategy, architecture, team building, technical buildout, go-to-market and eventual scaling for those businesses that constitute the foundational flywheel of each ecosystem. Additional investment supporting infrastructure, go-to-market or application layer businesses further bolster each flywheel.', '&nbsp;company before hiring and incubating its founding team. Their role extends beyond “first check in” to product strategy, architecture, team building, technical buildout, go-to-market and scaling. These businesses drive each ecosystem, supported by additional investments in infrastructure, go-to-market and application layer companies.')
change(227, 'In eschewing batches, the Momentum program instead focuses on the cadence of market ecosystems: once a market ecosystem strategy is established, Momentum partners endeavor to flesh out each ecosystem in a ', 'Once an ecosystem strategy is established, Momentum partners develop it in a ')
change(227, '&nbsp;capacity, establishing, partnering, buying and/or owning in whole or part companies spanning horizontal and vertical breadth, capturing exposure to major cross-sections of the revenue generating potential of each ecosystem: thus Momentum moves beyond intensive mentorship, weekly dinners with experienced entrepreneurs, and advice, into full-stack design, development and ownership with the mandate to architect product in a first-principles manner spanning infrastructure, utility and application layers.', '&nbsp;capacity. They establish, partner with, buy and own companies in whole or in part across its horizontal and vertical markets. This creates exposure to a broad cross-section of ecosystem revenue. Its mandate extends beyond intensive mentorship, weekly dinners with experienced entrepreneurs, and advice to designing, developing and owning products from first principles across infrastructure, utility and application layers.')
rewrite(228, 'The evidence shows that current capital markets wholly underserve ecosystem formation, from idea and prototype through execution and scaling. Momentum organizes this work by supplying capital, building market relationships, applying market insights, and recruiting the relevant people. Its core infrastructure partners provide scalable, AI-driven automation for banking, identity, custody, payments, legal, regulatory and compliance work. Peers and advisors familiar with this infrastructure help recruit founding teams with a distinct go-to-market advantage.')
rewrite(229, 'We fund multiple groups of technical founders working toward a common aim, using shared tooling and infrastructure. We support rapid iteration across these groups instead of concentrating capital in individual ideas.')
change(233, 'In achieving this goal, mass introduces the novel technology of ', 'To do this, Mass introduces ')
rewrite(234, 'Blockchain technology decentralized the ledger, distributing consensus across nodes to solve the double-spend problem. Mass decentralizes the asset itself. Blockchains ask "how do we agree on who owns what?" Mass asks "what is an asset, and where does it exist?"')
change(235, 'The answer exposes an unavoidable constraint: ', '')
change(235, 'an asset cannot', 'An asset cannot')
change(237, 'In concrete terms, Mass boosts', 'Mass boosts')
change(238, 'in particular for numerous special economic zones (SEZs) around the world who desire to digitize and modernize their supporting infrastructure.', 'particularly for special economic zones (SEZs) seeking to digitize and modernize their supporting infrastructure.')
change(240, 'A particular example of a pilot special economic zone under consideration for onboarding onto Mass is the DIFC', 'One pilot special economic zone under consideration for Mass is the DIFC')
change(240, 'for a wide spectrum of real-world assets providing a space for corporations from all around the world to set up and operate in a fully automated capacity.', 'for a wide spectrum of real-world assets. Corporations from around the world could set up and operate there with full automation.')
rewrite(248, 'These primitives are the atomic units through which jurisdictions can encode regulatory frameworks as executable infrastructure. A jurisdiction deploying Mass can offer company formation, banking, custody, and compliance as programmable services that Smart Assets can access and negotiate automatically. Jurisdictions must then earn the right to harbor assets through service quality, without relying on coercive lock-in, regulatory capture or legacy dominance.')
change(249, 'These 5 programmable primitives are sufficient to orchestrate end-to-end automations of business operations, from setup to liquidation, including key events and activities ranging from fundraising, to carrying out operating expenditures, to hiring and more.', 'These 5 programmable primitives are sufficient to automate business operations from setup to liquidation, including fundraising, operating expenditures and hiring.')
change(254, 'This is not just company-building infrastructure—it is jurisdiction-building infrastructure.', 'The infrastructure supports both company formation and jurisdiction development.')
rewrite(255, 'Each SEZ deploying Mass becomes a competitive node where Smart Assets can be harbored, managed, and transferred. Momentum brings the companies, capital, talent, and partnerships needed to put that infrastructure into use.')
rewrite(265, 'The companies and capital that turn technical primitives into functioning economies')
rewrite(270, 'Momentum’s inaugural ecosystem has three interdependent pillars: digital infrastructure, physical infrastructure, and the people and relationships that put both to work. Together, they support company formation and the design of competitive jurisdictions from first principles.')
rewrite(272, 'Momentum systematically builds parallel economic infrastructure: digital services, physical environments, and human networks that enable jurisdictional competition at software speed.')
rewrite(274, 'Mass and its infrastructure companies encode trust, compliance, and coordination in APIs that any business can access.')
rewrite(275, 'Mass provides the five primitives, Center of Mass the banking bridge, Torque the licensing architecture, and Inertia the corporate services. Automation and network effects let them reduce the marginal cost of business formation toward zero while maintaining full regulatory compliance.')
rewrite(276, 'These services also enable programmable jurisdictions, where Smart Assets execute regulatory requirements automatically in place of manual compliance departments. A jurisdiction deploying Mass can compete with established financial centers through automation, transparency, and interoperability.')
rewrite(277, 'The infrastructure gives the jurisdiction a competitive advantage.')
rewrite(279, 'Programmable finance requires physical space where people can work, live, and build companies. Traditional real estate development takes decades and involves fragmented stakeholders whose incentives rarely align.')
rewrite(283, 'The entrepreneurs, operators, advisors, and capital allocators who put infrastructure to work form the most critical and least replicable asset: the network itself.')
change(284, 'Momentum deliberately cultivates this network through unique mechanisms:', 'Momentum builds this network through')
change(284, 'systematic trust network cultivation that enables a single call to unlock doors', 'trusted relationships that enable introductions with a single call')
rewrite(285, 'The Standard of Performance Handbook codifies culture. Trusted relationships help resolve obstacles, accelerate introductions, and bring together the talent and capital required for ecosystem growth.')
rewrite(287, 'The three pillars amplify each other exponentially.')
change(290, 'This is why Momentum doesn\'t simply invest in companies but architects entire ecosystems—because value in the 21st century emerges from intersections and edge-connectivity, not merely from individual nodes.', 'Momentum therefore designs entire ecosystems: value in the 21st century emerges from the connections between participants as well as the participants themselves.')
change(293, 'This is not merely infrastructure deployment—it is the fundamental reorganization of how jurisdictions relate to the assets they harbor and the economic activity they enable.', 'This reorganizes how jurisdictions serve assets and support economic activity.')
change(295, 'grows rhizomatically', 'grows through peer connections')
change(295, 'This architecture fundamentally inverts the colonial model of financial infrastructure, where peripheral economies depend on core financial centers, creating instead a peer-to-peer network of sovereign financial nodes.', 'Its peer-to-peer network of sovereign financial nodes reverses the colonial model in which peripheral economies depend on core financial centers.')
change(297, 'This competition operates through powerful network topology dynamics.', 'Connections between jurisdictions determine how this competition works.')
change(299, 'This topology fundamentally rebalances power between jurisdictions and economic participants.', 'Asset portability changes the balance of power between jurisdictions and economic participants.')
change(300, 'The result is a Darwinian selection process where jurisdictional quality converges upward rather than downward.', 'Competitive selection raises jurisdictional quality.')
change(302, 'The Mass acts as', 'Mass acts as')
change(304, 'immediate access to world-class digital infrastructure', 'immediate access to digital infrastructure')
rewrite(310, 'Each SEZ becomes a functioning digital economy with the tools to compete globally from day one.')
change(313, 'The calculation is compelling. ', '')
change(318, 'This drastically reduces risk', 'This reduces risk')
change(320, 'Integration with Mass creates seamless tenant onboarding.', 'Integration with Mass automates tenant onboarding.')
change(324, 'Most critically, the network topology itself creates stability.', 'The network’s structure also creates stability.')
change(324, ' The system routes around damage, maintaining global operations while affected nodes recover or lose relevance.', '')
rewrite(325, 'Disruption in one node, whether from natural disaster, political instability, or regulatory change, does not cascade through the network. Operations continue through other nodes while affected jurisdictions recover or lose relevance.')
rewrite(335, 'Momentum brings economic activity onto the infrastructure Mass provides. In each SEZ, Momentum:')
rewrite(349, 'The intended result is a global financial operating system that combines decentralization with coordination, innovation with compliance, and global scale with local governance. Built from the periphery toward established financial centers, it reverses traditional concentrations of financial power and creates opportunities for emerging-market economic development.')
change(350, 'The networked SEZ model fundamentally challenges incumbent financial power structures not through direct competition in established markets, but by building a parallel system optimized for the AI-native economy.', 'This parallel system challenges incumbent financial power structures by serving the AI-native economy.')
change(350, 'This parallel system offers jurisdictions a choice:', 'It offers jurisdictions a choice:')
change(352, 'This is not merely a technological upgrade to existing systems. It is the emergence of a new category of jurisdictional service provider,', 'A new category of jurisdictional service provider emerges,')
change(355, 'The window is open. ', '')
change(355, 'Their wreckage now clears the path for approaches that work.', 'These failures create room for approaches that begin with regulatory legitimacy.')
change(356, 'The window is open now because everyone else has failed', 'Failed experiments have educated regulators')
change(356, '. The debris of these failed experiments has educated regulators about what doesn\'t work while creating space for approaches that do.', ' about what does not work, creating space for approaches that do.')
change(357, 'The window is open now because geopolitical competition demands it', 'Geopolitical competition creates further demand')
change(357, 'The UAE\'s ambitions for financial center status. Kazakhstan\'s need to diversify beyond hydrocarbons. Hong Kong\'s repositioning after political changes.', 'The UAE seeks financial center status, Kazakhstan needs to diversify beyond hydrocarbons, and Hong Kong is repositioning after political changes.')
change(358, 'The window is open now because the enabling technologies have matured', 'The enabling technologies have also matured')
change(358, 'The infrastructure prerequisites exist. The question is who will assemble them.', 'With these prerequisites in place, the opportunity lies in assembling them.')
rewrite(360, 'This transformation will occur. Investors must decide whether to lead it or face disruption.')
change(364, 'The jurisdictional network itself constitutes Mass\'s primary competitive moat—and this moat is permanent once established.', 'Mass’s jurisdictional network is its primary competitive moat.')
rewrite(365, 'The barriers to replication are:')
rewrite(373, 'Entrepreneurs need places to work, investors need places to meet, and companies need places to operate. London, New York, and Singapore succeeded through regulatory frameworks that enabled the physical concentration of talent, capital, and services.')
rewrite(374, 'Each Momentum SEZ deployment therefore requires both Mass infrastructure and HomeOS-enabled buildings. HomeOS makes physical space programmable and composable, as Mass does for finance.')
rewrite(376, 'A HomeOS-enabled building operates autonomously. It validates its compliance status against applicable regulations, executes operational actions through AI-driven optimization, and reports to regulatory authorities through continuous attestation streams. It optimizes cost and performance by learning from its own operational data and from the HomeOS building fleet.')
rewrite(382, 'HomeOS is integral to the Momentum thesis: its buildings provide the physical nodes where jurisdictional competition requires economic activity to concentrate.')
rewrite(399, 'Momentum co-founds the core companies in each ecosystem with 25-75% ownership and builds the infrastructure ensuring their success. Traditional venture capital takes small stakes in independent companies, relying on some to achieve breakout success.')
rewrite(400, 'Each company’s success amplifies its partners’: Mass makes HomeOS buildings more valuable, while HomeOS makes Mass deployments more attractive to jurisdictions. Both increase the value of the network’s people and relationships, compounding returns across the portfolio.')
rewrite(424, 'Momentum builds regulatory frameworks through coordinated deployment of digital infrastructure, physical environments, and network capital. Its portfolio companies work together in an ecosystem designed for compounding returns rather than depending on independent outcomes within existing frameworks.')

# Part I: derive the claim without repeated declarations of its importance.
change(427, 'Understanding what Momentum builds requires understanding why it must be built. The theoretical foundation is not academic—it is the strategic logic that drives every partnership, every deployment, every investment decision.<br><br>', 'Momentum’s partnerships, deployments, and investment decisions follow from the relationship between assets and sovereign authority.<br><br>')
rewrite(430, 'Under jurisdictional decentralization, jurisdictions compete to serve assets. Low switching costs counter regulatory capture and drive continuous improvement. Assets can move from hostile jurisdictions to those offering better service instead of losing value to enforcement actions.')
rewrite(431, 'Competition improves regulatory quality just as it improves product quality. The jurisdictions that emerge from this process will offer clearer rules, faster dispute resolution, and more predictable enforcement than a monopoly regulator.')
change(434, 'This was a genuine breakthrough. ', '')
change(435, 'But ledger decentralization, profound as it was, left a deeper problem untouched.', 'Ledger decentralization left asset recognition unresolved.')
change(437, 'Rather than merely distributing consensus about ownership records, asset decentralization distributes the ', 'It distributes the ')
rewrite(438, 'Asset decentralization therefore changes how economic value relates to sovereign authority.')
rewrite(451, 'Near-zero switching costs change how jurisdictions compete for assets.')
change(455, 'Consider a concrete scenario: A jurisdiction launches', 'Suppose a jurisdiction launches')
rewrite(460, 'Jurisdictions compete on quality: clear rules, efficient enforcement, and reliable services. Eliminating all regulation would create unsafe environments that sophisticated assets avoid.')
rewrite(462, 'Previous programmable asset platforms show why Mass begins with compliance.')
change(463, 'The tokens were not assets in any meaningful sense—they were pure speculation instruments dressed in community rhetoric.', 'Despite the community rhetoric, the tokens were pure speculation instruments without meaningful asset utility.')
change(468, 'The key insight: compliance is not an obstacle to route around—it is the foundation upon which durable financial infrastructure must be built.', 'Durable financial infrastructure requires regulatory legitimacy.')
change(468, 'Stripe did not achieve regulatory legitimacy by routing around compliance; it earned that legitimacy by operating within a protected environment where compliance systems could mature alongside growth.', 'Stripe earned regulatory legitimacy in a protected environment where compliance systems could mature alongside growth.')

# Part II: preserve comparative business models and technical architecture.
rewrite(471, 'Momentum designs, builds, and scales groups of interlocking companies that produce compounding returns. This ecosystem model differs from traditional venture capital and private equity.')
change(476, 'Momentum operates one meta-level higher. Rather than incubating companies within existing ecosystems, ', '')
change(476, 'The ecosystems themselves become the unit of analysis, not the individual companies within them.', 'The ecosystem itself is the unit of analysis.')
change(482, 'The Y-Combinator/Stripe relationship prototypically illustrates the power of this coordination.', 'The Y-Combinator/Stripe relationship illustrates this coordination.')
change(482, 'Mass is not merely a portfolio company—it is the infrastructure layer upon which all other ecosystem companies operate.', 'Mass supplies the infrastructure on which all other ecosystem companies operate.')
rewrite(484, 'Each pillar requires a distinct technical and operating architecture. Their integration determines whether the ecosystem can function as a whole.')
rewrite(486, 'Mass’s vertically integrated infrastructure companies provide the capabilities for comprehensive Smart Asset operations.')
rewrite(500, 'Automation, specialization, and network effects let these companies reduce the marginal cost of business formation toward zero while maintaining full regulatory compliance across jurisdictions.')
rewrite(502, 'Physical infrastructure complements digital infrastructure. HomeOS provides the operating system for programmable, autonomous buildings, just as Mass does for companies.')
change(504, 'The built environment suffers from a foundational challenge: no agreed definitions exist across the professions that must coordinate to construct and operate buildings.', 'The professions that construct and operate buildings lack agreed definitions.')
change(504, 'The architect\'s window differs from the engineer\'s window differs from the contractor\'s window differs from the facility manager\'s window.', 'Architects, engineers, contractors, and facility managers each define a window differently.')
rewrite(527, 'HomeOS-enabled buildings break even at 35-40% occupancy, compared with 70-80% for traditional buildings. AI optimization reduces energy costs by 60%, and predictive algorithms reduce maintenance costs by 80%. Automation reduces administrative overhead by 50%, while premium smart building amenities increase achievable rental rates by 30%. These advantages allow aggressive pricing that accelerates SEZ tenant acquisition, attracting businesses from established centers with premium facilities at competitive rates.')
rewrite(529, 'The third pillar supplies the people and relationships needed to turn technical capability into functioning economies.')
change(537, 'Momentum deliberately blurs the line between investors and customers.', 'Momentum brings investors into the customer base.')
change(543, 'The ultimate asset is the trust network—relationships that enable a single call to unlock doors', 'Trusted relationships enable introductions with a single call')
rewrite(544, 'The Standard of Performance Handbook codifies cultural expectations. The network brings together the talent and capital needed for ecosystem growth.')
rewrite(546, 'The three pillars reinforce one another through specific operating relationships:')
change(550, 'Not a regulatory sandbox waiting for activity, but a functioning economy', 'It is a functioning economy')
rewrite(551, 'These connections explain Momentum’s choice to design entire ecosystems: trillion-dollar outcomes depend on relationships between companies as well as the companies themselves.')
change(49, 'What Momentum Is Not', 'How Momentum Operates')
change(552, 'What Momentum Is Not', 'How Momentum Operates')
rewrite(553, 'Momentum co-founds core companies with 25-75% ownership and builds the infrastructure ensuring their success. Traditional venture funds take small stakes in many independent companies, relying on some to achieve outsized returns. Momentum instead coordinates the companies as an ecosystem.')
rewrite(554, 'Momentum provides permanent infrastructure, ongoing operational support, and the network effects of continued participation. Accelerators provide three months of mentorship and modest capital for small equity stakes. Companies remain within Momentum as they grow.')
rewrite(555, 'Momentum originates companies from first principles, designs them to interlock with ecosystem partners, and scales them through network effects unavailable to independent operators. Holding companies acquire mature businesses and optimize operations.')
rewrite(556, 'The $MASS token coordinates a functioning economy through claims on transaction fees, protocol revenue, and governance rights. Its value rests on infrastructure serving real economic activity rather than price appreciation divorced from fundamentals.')
rewrite(557, 'Momentum helps jurisdictions compete on regulatory quality and create better rules. We do not help companies evade regulation by hiding in permissive jurisdictions.')
rewrite(558, 'This combination defines Momentum’s capital formation model: design economic ecosystems, build their infrastructure, and capture value across every layer.')

# Part III and IV: connect mechanisms to named deployments and portfolio use.
change(561, 'Special Economic Zones represent the optimal insertion point for jurisdictional decentralization.', 'Special Economic Zones provide the optimal starting point for jurisdictional decentralization.')
change(562, 'This perspective fundamentally misunderstands both the opportunity and the challenge. Most SEZs fail. Across Africa, Latin America, and Southeast Asia, the landscape is littered with zones that attracted initial interest but never achieved escape velocity.', 'Yet most SEZs fail. Across Africa, Latin America, and Southeast Asia, zones have attracted initial interest without sustaining growth.')
change(563, 'world-class digital infrastructure', 'digital infrastructure')
rewrite(569, 'Each SEZ becomes a functioning digital economy with the tools to compete globally from day one.')
change(576, 'The result is a Darwinian selection process where jurisdictional quality converges upward rather than downward.', 'Competitive selection raises jurisdictional quality.')
change(576, 'As more SEZs join the network, the value proposition for each participant exponentially increases:', 'As more SEZs join, the value to each participant increases exponentially through these network effects:')
change(599, 'The China dimension addresses one of the most common questions about Mass: how do Chinese assets become Smart Assets under capital controls? The answer is that capital controls do not prevent Smart Asset infrastructure—they define the parameters within which Smart Assets operate.', 'Chinese capital controls define the parameters within which Smart Assets operate.')
change(607, 'Skeptics correctly identify a bootstrap challenge:', 'The network faces a bootstrap challenge:')
change(612, 'The critical insight is that the bootstrap period is also the period of maximum competitive moat building.', 'The bootstrap period also establishes the strongest barriers to competition.')
rewrite(615, 'Portfolio companies validate and strengthen the Mass jurisdictional nodes where they operate. Their success demonstrates the infrastructure to other jurisdictions, attracting further partnerships. The portfolio thus provides a proof-of-concept for jurisdictional competition.')
rewrite(616, 'YC’s early Stripe users tested the infrastructure while its compliance and risk systems matured. YC partners supplied visibility into founding teams, fundraising, financials, and go-to-market execution. Momentum applies that model across an ecosystem, using portfolio activity to develop Mass’s compliance capabilities alongside healthy demand.')
rewrite(617, 'Momentum’s inaugural ecosystem revolves around Mass, the AI-driven legal, compliance, financial, and operational infrastructure platform. Portfolio companies operate under unified governance and shared oversight. They span different user archetypes, so each addition expands Mass’s compliance and risk knowledge. Better compliance intelligence makes onboarding faster and cheaper, attracting more companies and accelerating venture formation across the portfolio.')
rewrite(618, 'This process develops through four phases:')
change(623, 'As companies onboard via Mass, they experience significantly reduced time-to-market due to streamlined regulatory, financial, and operational processes factored out into Mass.', 'Mass handles companies’ regulatory, financial, and operational processes during onboarding, significantly reducing their time-to-market.')
change(624, 'enhance Mass’s capability to deliver seamless infrastructure services, thereby driving adoption.', 'expand Mass’s infrastructure services and drive adoption.')
change(628, 'Companies such as Yield Basis, and Lombard Finance leverage Mass infrastructure, accelerating their growth trajectory while enriching', 'Companies such as Yield Basis and Lombard Finance use Mass infrastructure to grow while expanding')
change(631, 'allows Momentum to replicate the infrastructure ecosystem model globally, rapidly scaling success across diverse geographies.', 'lets Momentum rapidly replicate the infrastructure ecosystem across diverse geographies.')
change(636, 'HomeOS is not a peripheral portfolio company—it is the physical manifestation of the Smart Asset thesis.', 'HomeOS applies the Smart Asset thesis to physical infrastructure.')
change(639, 'world-class facilities', 'facilities')
change(640, 'The economics are compelling. ', '')
change(641, ' The building handles itself.', '')
rewrite(644, 'Every successful company operating in HomeOS space demonstrates the platform’s capabilities and validates it for the next prospective tenant.')
rewrite(660, 'This integration lets the ecosystem cross-sell services beyond the reach of a single-product company. Each building becomes both a Mass customer and a distribution channel.')
rewrite(680, 'Flywheel Logic: Mass reduces the marginal cost of company formation toward zero, drawing SEZs that want to compete for Smart Assets. Each entity adds compliance intelligence, and the resulting network effects create insurmountable competitive moats.')
rewrite(686, 'Flywheel Logic: Broad Group enables software-defined buildings, while HomeOS standardizes the ontologies AI models learn from. Building data improves the intelligence layer. Archai tokenization creates liquidity that attracts capital for more buildings, expanding the data network.')
rewrite(695, 'Flywheel Logic: Lombard’s LBTC supplies yield-bearing collateral. BTCY attracts institutional capital through a public vehicle and deploys its treasury into Lombard/Yield Basis strategies. Its research arm incubates new primitives that generate additional yield and compound returns.')
change(713, 'Abu Dbahi', 'Abu Dhabi')
change(713, 'and sundry supporting all aspects of asset origination and maintenance', 'and other services supporting asset origination and maintenance')
rewrite(718, 'White-labeled IP monetization infrastructure for premium sports brands and performance artists, including Will Smith, Global Cricket, and UEFA Cup football.')
change(743, 'producing the "Bell Labs of Bitcoin"—an innovation laboratory incubating the frontier of Bitcoin global infrastructure.', 'to create the "Bell Labs of Bitcoin"—a laboratory developing Bitcoin’s global infrastructure.')
change(753, 'intelligent platforms.', 'intelligent platforms. ')
change(758, 'Strategic Rationale:*Software businesses starting as developers—controlling every variable from prefabricated components through operations to prove the HomeOS platform before licensing to external developers.', 'Strategic Rationale: Start as a developer to control every variable, from prefabricated components through operations. Prove the HomeOS software platform before licensing it to external developers.')
rewrite(778, 'Egyptian free trade zone')
rewrite(780, 'Deep tech startup ecosystem free trade zone.')

# Part V: keep the specifications; remove repeated global conclusions.
change(795, 'The token economics reflect the fundamental insight that drives both Mass and Momentum:', 'The token economics reflect the thesis that')
change(795, 'This distinction matters profoundly for long-term value capture and ecosystem alignment.', 'This distinction matters for long-term value capture and ecosystem alignment.')
change(796, 'This is not merely a utility token appended to existing infrastructure—it\'s the economic coordination mechanism that transforms Mass from a service provider into a protocol, from a platform into an economy.', '$MASS coordinates the transition from a service provider to an economic protocol.')
change(800, 'carefully calibrated incentive mechanisms', 'incentive mechanisms')
change(801, 'a sophisticated algorithm that considers', 'an algorithm that considers')
rewrite(809, '$MASS also pays for Smart Asset operations:')
rewrite(878, 'Longer commitments earn greater influence and returns.')
rewrite(930, 'These incentives support Mass’s goal of becoming the foundational layer for programmable commerce globally: a self-sustaining protocol economy built on network activity.')
change(931, 'Most critically, ', '')
change(931, 'the $MASS token aligns', 'The $MASS token aligns')
change(938, 'This creates a virtuous cycle where Momentum\'s success drives $MASS value, which funds further ecosystem development, attracting more builders and capital, perpetuating the flywheel.', 'Momentum’s success drives $MASS value, funding further development that attracts more builders and capital.')
rewrite(940, '$MASS aligns asset originators, liquidity providers, developers, and users. These incentives support rapid network growth and long-term sustainability.')
change(941, 'from serving the economy to becoming the economy itself.', 'supporting an economy of its own.')
change(941, 'not just possible but inevitable', 'inevitable')
change(133, 'The Jurisdictional Imperative', 'From Network Incentives to Fund Governance')
change(948, 'The Jurisdictional Imperative', 'From Network Incentives to Fund Governance')
rewrite(949, 'The token incentives support Momentum’s broader ambition: to build the infrastructure for jurisdictional decentralization. The fund structure that follows sets out how investors participate, how capital is allocated, and who can authorize investments.')
for i in range(950, 956):
    remove(i)

# Part VI and VII: clarify governance without changing terms or biographies.
rewrite(976, 'Momentum’s investment governance follows Y-Combinator’s early operating model. Executive Partners can individually authorize investments within standard ranges; non-standard investments require their consensus. This structure provides speed, autonomy, and clear accountability across ecosystems. Advisors support those decisions through expertise and diligence.')
rewrite(1050, 'Momentum uses a Partner-led decision framework in place of a traditional Investment Committee (IC). It distinguishes standard investment decisions from "Executive Partner" decisions.')
rewrite(1052, 'Executive Partners are senior Momentum Partners who can unilaterally authorize investments, reducing delays.')
change(1064, 'prominent VC and industry specialists', 'VC and industry specialists')
change(1064, 'providing robust insight', 'providing insight')
rewrite(1066, 'Momentum uses three investment types, each with defined equity allocations, strategic objectives, and fixed valuation ranges:')
change(1079, 'leveraging advisor expertise', 'using advisor expertise')
rewrite(1090, 'Integrate the company into the existing portfolio to realize the benefits of coordinated operations.')
rewrite(1094, 'Executive Partner investments are formally documented and reviewed quarterly for performance and strategic fit. The findings guide future investment decisions.')
rewrite(1095, 'Regular updates to Limited Partners (LPs) and advisors support transparency, governance compliance, and strategic alignment.')
rewrite(1096, 'This process gives Momentum a competitive advantage in early-stage venture investment through rapid capital deployment, strategic flexibility, and coordinated operations.')
change(1099, 'Investment link: Investment link:', 'Investment link:')
rewrite(1102, 'The success fee is a percentage of capital raised, graduated by the total amount (2.5%-0.5%).')
rewrite(1110, 'Successful placements connect talent with portfolio companies and the broader ecosystem. The fee is a percentage of first-year cash compensation. It varies by seniority and may also vary by position type.')
change(1131, 'now holding a $90B market cap; he also holds', 'now holding a $90B market cap. He also holds')
change(1131, 'perimeter institute for theoretical physics', 'Perimeter Institute for Theoretical Physics')
change(1131, 'early stage incubation fund Momentum; he also sits', 'early stage incubation fund Momentum. He also sits')
change(1138, 'an accomplished wealth management professional with a proven track record in', 'a wealth management professional experienced in')
change(1165, 'Additionally, He has also profitably identified acquisitions and investment for Family', 'He has also profitably identified acquisitions and investments for Family')

# The imported biography used a separate paragraph for each wrapped line.
# Rejoin the seven original topics without changing their words or figures.
biography_groups = [(1138, 1144), (1145, 1151), (1152, 1153), (1154, 1155),
                    (1156, 1160), (1161, 1166), (1167, 1170)]
for first, last in biography_groups:
    texts = []
    for i in range(first, last + 1):
        piece = edits.get(i, blocks[i]['raw'])
        p = Blocks(piece)
        p.feed(piece)
        assert len(p.blocks) == 1 and '<a ' not in piece and '<img' not in piece
        texts.append(p.blocks[0]['text'])
    rewrite(first, ' '.join(texts))
    for i in range(first + 1, last + 1):
        remove(i)

# Part VIII to X: preserve risks and the historical claims; close once.
rewrite(1178, 'Investment in Momentum involves significant risks. This section sets out those risks and how we assess and mitigate them.')
change(1181, 'Regulatory uncertainty in *individual* jurisdictions is not a bug in our thesis; it is a feature. Regulatory uncertainty is precisely why assets need the ability to migrate between jurisdictions.', 'Regulatory uncertainty in *individual* jurisdictions is why assets need the ability to migrate.')
change(1182, 'The risk that matters is not that regulation changes—regulation will always change. The risk is that regulation changes *uniformly across all jurisdictions simultaneously*,', 'Regulation will always change. The material risk is change *uniformly across all jurisdictions simultaneously*,')
rewrite(1186, 'Our Response: The bootstrap period is the most vulnerable phase.')
change(1188, 'The bootstrap period is also the period of maximum competitive moat building.', 'The bootstrap period also establishes the strongest barriers to competition.')
change(1225, 'becomes more valuable, not less.', 'becomes more valuable.')
rewrite(1231, 'We treat failure as unacceptable and work until we succeed, iterating continuously and adapting to obstacles. The risks above require execution that addresses them directly.')
rewrite(1232, 'Momentum’s investors are partners in building infrastructure that will reshape how economic value relates to sovereign authority. We take that responsibility seriously.')
rewrite(1240, 'Together, these deployments form a global financial operating system that combines decentralization with coordination, innovation with compliance, and global scale with local governance.')
change(1241, 'The endgame is not built in a day. It emerges', 'This system emerges')
rewrite(1243, 'Momentum’s ambition is to build the infrastructure for jurisdictional decentralization: a fundamental reorganization of how value moves, stores, and grows, and how states relate to markets.')
rewrite(1246, 'The partnerships are signed, the infrastructure is being built, and the first Smart Assets are operating. Jurisdictional decentralization will reshape global economic architecture. Jurisdictions, institutions, and investors must decide whether to lead that change or risk becoming obsolete.')
rewrite(1247, 'As the network forms and its topology stabilizes, competitive pressure is accelerating.')
remove(1248)
remove(1249)
rewrite(1252, 'The infrastructure for the next century of global commerce is being built now. Investors have the opportunity to lead its development.')
for i in (1256, 1257, 1258):
    remove(i)

# Appendix A: advance from ontology to operating model, procurement, and capital.
change(1263, 'The core insight: the built environment suffers from the same fundamental fragmentation that Mass solves for financial infrastructure—but at an even more extreme scale.', 'The built environment faces the fragmentation that Mass solves in finance, at an even greater scale.')
rewrite(1265, 'The argument begins with incompatible definitions in construction, then develops buildings as Smart Assets. It connects this software model to prefabricated manufacturing and an investment strategy that starts with development and scales through licensing.')
change(1269, 'The architect\'s window differs from the engineer\'s window differs from the contractor\'s window differs from the facility manager\'s window.', 'Architects, engineers, contractors, and facility managers each define a window differently.')
change(1269, 'This is not a minor terminological inconvenience; it is a fundamental barrier to the digitization and automation of an industry representing 13% of global GDP.', 'This creates a fundamental barrier to digitization and automation across an industry representing 13% of global GDP.')
change(1273, 'More perniciously, information hoarding becomes profitable.', 'These incentives also make information hoarding profitable.')
change(1274, 'This is not a market waiting for incremental improvement—it is a market structurally incapable of improvement without foundational reorganization.', 'The market requires foundational reorganization before it can improve.')
rewrite(1277, 'Construction AI remains divided into narrow applications: energy optimization, space planning, maintenance, and procurement systems cannot coordinate. Each vendor trains a specialized semantic model on curated data, but these models cannot compose. The tools reproduce the industry’s fragmentation.')
rewrite(1278, 'Better AI depends on better ontological foundations. Training foundational models requires defined primitives and a translation layer between the 47 professional ontologies. Infrastructure of this scope requires resources and coordination that only sovereign-scale capital can provide.')
change(1282, 'Yet buildings today operate as the most passive of passive assets—analog structures managed through fragmented analog processes.', 'Today, fragmented analog processes govern these operations.')
rewrite(1289, 'HomeOS extends beyond conventional building automation such as smart thermostats and connected door locks. It makes the building an agent that participates in economic networks, with its own compliance context and operating decisions.')
rewrite(1312, 'Seasoned construction innovators identify a practical dependency: building the operating system for the built environment requires first becoming a developer. Development supplies a controlled environment for iterating the software stack without external dependencies. It serves that purpose rather than being the end goal.')
rewrite(1313, 'YC gave Stripe a protected group of early adopters while its compliance and risk systems matured. HomeOS needs a similarly controlled environment for experimentation.')
change(1314, 'hands-on grappling with real coordination problems', 'solving coordination problems in practice')
change(1315, 'The building is the product; the platform is the business.', 'The buildings demonstrate a platform that can earn licensing revenue across other developers’ projects.')
rewrite(1317, 'Prefabricated construction offers more than speed and cost savings. Its production methods enable software-defined buildings:')
change(1323, '37 years of experience pushing the frontier of what factory-built buildings can achieve.', '37 years of experience developing factory-built buildings.')
change(1324, 'The synthesis is powerful: prefabrication', 'Prefabrication')
change(1326, 'A critical enabling innovation comes from the contractual layer: insurance-backed alliance structures that transform adversarial procurement into collaborative partnership.', 'Insurance-backed alliance contracts align the participants in construction projects.')
rewrite(1331, 'Alliance projects consistently finish on time and on budget because their contracts permit collaboration that traditional procurement prohibits. The difference comes from incentives, rather than greater participant skill or easier projects.')
rewrite(1335, 'UAE sovereign capital could own the prefabricated manufacturing pipeline for all buildings wherever it deploys: the UAE, Africa, Latin America, Southeast Asia, and the Belt and Road corridors. Each building would use its manufacturing facilities and software, generating data for its AI models.')
rewrite(1336, 'The proposition for ADIA, Mubadala, and UAE sovereign capital is ownership of the manufacturing, software, data, and network effects across the world’s largest industry. Prefabricated construction alone is a commodity technology increasingly available from Chinese, European, and American suppliers.')
rewrite(1337, 'Emirates offers a precedent in aviation: it built the hub-and-spoke network that made Dubai a global crossroads. Etihad, flydubai, and Air Arabia created the surrounding ecosystem. The strategic investment secured the position through which traffic must flow, beyond aircraft ownership alone.')
rewrite(1344, 'The investment requirements are:')
change(1350, 'aggressive scenarios—where network effects achieve escape velocity—suggest 10-20x.', 'aggressive scenarios with self-sustaining network growth suggest 10-20x.')
rewrite(1381, 'Momentum’s thesis is that the most transformative opportunities occur where several secular trends converge. The built environment may offer the most significant such opportunity today.')
change(1384, ' The factory is ready; the operating system is missing.', '')
rewrite(1388, 'The built environment will be digitized. Momentum must choose whether to lead that work or compete in markets defined by others.')
rewrite(1389, 'The capital and partnerships are assembling around the theoretical foundation developed here and the execution framework set out in the Momentum Monograph.')

# Appendix B definitions remain verbatim. Appendix C becomes a useful recap.
change(212, 'Appendix C: The Full-Stack Play', 'Appendix C: Development and Capital Summary')
change(1411, 'Appendix C: The Full-Stack Play', 'Appendix C: Development and Capital Summary')
rewrite(1412, 'The strategy developed in Appendix A starts with Momentum as a developer. Owning the development process provides a controlled environment to iterate HomeOS without external dependencies, before scaling the software through licensing.')
rewrite(1417, 'Standardized interfaces that shrink the ontology problem')
rewrite(1418, 'HomeOS coordinates these prefabricated components and building operations. Development proves the software-defined platform, and licensing extends it to other developers.')
rewrite(1420, 'UAE sovereign capital would own the manufacturing pipeline, software, operational data, and AI models for buildings wherever it deploys, including Africa, Latin America, and Southeast Asia. HomeOS and Broad Group provide the integrated platform for that expansion.')
remove(1421)

# Dated evidence correction authorized separately from the historical prose pass.
# The record maps each changed claim to the June 12 critique and its authorized
# corridor-mechanism replacements. No current portfolio claims are imported.
prose_edits = dict(edits)
change(223, 'Those that delay will find themselves competing for relevance in a world where economic activity flows at the speed of software, not the speed of diplomacy.', 'Early participation can build operating knowledge and relationships. Cross-border access still depends on negotiated agreements, even where software accelerates the verification they authorize.')
rewrite(236, 'Mass proposes jurisdictional decentralization: multiple jurisdictions recognize an asset’s verified standing through negotiated agreements. Smart Assets carry ownership, identity, and compliance records across this network. A corridor is a bilateral agreement specifying which verifications each jurisdiction accepts, for which uses, and at what grade. Recognition can differ in each direction and remains subject to the agreement’s terms. Once a corridor exists, software can verify records at machine speed. Establishing it requires sovereign negotiation, while assets and funds continue through lawful channels under each jurisdiction’s authority.')
rewrite(239, 'Mass operates in the US, serving private equity funds, venture ecosystems, startup accelerators, and more. The geographic concepts discussed in this monograph include Zanzibar, South Africa, Mainland China, and Brazil; they do not establish operational deployments in those locations. Private clients in the Mass ecosystem include Coinbase Asset Management and Outliers Venture Fund.')
change(268, 'amplify each other exponentially', 'reinforce each other')
rewrite(272, 'Momentum systematically builds parallel economic infrastructure: digital services, physical environments, and human networks that support jurisdictional competition through negotiated recognition.')
rewrite(287, 'The three pillars reinforce one another.')
rewrite(291, 'Each geography deploying the three pillars can participate in a locally sovereign network. Interoperability depends on agreements through which jurisdictions recognize verified standing while retaining their own regulatory authority. This makes service quality easier to compare and reduces repeated verification. Part II provides the technical architecture for this model.')
rewrite(293, 'Special Economic Zones offer bounded settings for jurisdictional decentralization. Established financial centers such as London, New York, and Singapore compete through policy and institutional development. Mass and Momentum propose connecting SEZs through shared infrastructure and negotiated recognition, so companies can carry verified standing between them. The agreements determine what each jurisdiction accepts; software accelerates verification once those agreements exist.')
rewrite(298, 'A company with recognized standing in several jurisdictions has more options when service quality deteriorates. Suppose an administration launches aggressive enforcement against compliant financial innovation. Monitoring systems can alert owners, who can assess alternatives using their existing compliance records. A move still depends on the receiving jurisdiction’s rules, applicable restrictions, and the relevant recognition agreements.')
rewrite(299, 'Credible alternatives can strengthen competition between jurisdictions and economic participants. Traditional relocation requires offices, legal restructuring, and changes of residency. Portable records reduce repeated verification, but owners must still arrange lawful operations in the receiving jurisdiction. Efficient dispute resolution, predictable regulation, infrastructure, and tax treatment remain reasons to choose and retain a jurisdiction.')
rewrite(300, 'Each jurisdiction’s recognition agreements can expand the alternatives available to companies and reduce repeated verification. Early participants can benefit from established connections, but retaining activity requires continuing service improvements. The strength of competition depends on the alternatives companies can lawfully use.')
rewrite(302, 'Mass provides programmable primitives for entity formation, ownership structures, financial instruments, identity, and consent. Jurisdictions can configure them for local requirements while using shared record formats. Consider the proposed Dunia SEZ in Zanzibar and Silicon Brazil: a company’s verified standing could be recognized between them only under the relevant agreements and local law. This is "regulatory portability"—recognition of compliant activity in another jurisdiction on agreed terms.')
rewrite(306, 'Automation and shared infrastructure reduce repeated compliance work; realized savings require measurement against the previous process')
rewrite(322, 'Jurisdictional diversification can reduce dependence on a single center. Crises in New York or London illustrate how concentrated financial relationships transmit disruption. A distributed network needs both legal recognition and operating arrangements to provide continuity.')
rewrite(323, 'Geographic distribution spreads operations across continents, time zones, and climate regions. Regulatory diversity limits dependence on one sovereign framework. The portfolio concepts assign different roles to places such as Zanzibar as an African gateway, DIFC for institutional capital, and Silicon Bali for the digital nomad economy. Local data sovereignty allows each deployment to operate independently while participating in distributed verification. These arrangements support continuity where the required legal standing and operating capabilities already exist.')
rewrite(324, 'A company recognized in several jurisdictions can retain proof of its existence and standing if one jurisdiction fails. Its owners can use that continuity to assess lawful alternatives. Monitoring and portable records support this process; they do not authorize a transfer or displace a sovereign’s rules.')
rewrite(325, 'Natural disaster, political instability, or regulatory change may interrupt one deployment. Continuing elsewhere depends on existing recognition, available services, and the company’s legal obligations.')
rewrite(327, 'Each connected jurisdiction can add services and counterparties through several network effects:')
rewrite(341, 'These functions define a proposed approach to SEZ activation. Each deployment must adapt it to local requirements and establish its results through operating evidence.')
rewrite(351, 'Portable compliance records and automated reporting can reduce the work required to operate across jurisdictions. The benefit depends on the recognition agreements, the processes automated, and the services available. Competitive advantage must be demonstrated through measured cost, service quality, and lawful access.')
rewrite(352, 'Jurisdictions can compete by accepting verified records on agreed terms and improving the services companies use. The scope extends beyond finance to corporate law, intellectual property, dispute resolution, and taxation. Each remains governed by the relevant jurisdiction’s law and authority.')
rewrite(359, 'Early network development can establish an advantage through negotiated partnerships and operating knowledge. The proposed density of 15+ jurisdictions would create alternatives only where the relevant agreements and services exist. Partnerships estimated at 18-36 months each and compliance intelligence developed from transaction data require sustained work. Neither jurisdiction count nor software alone guarantees that competitors cannot catch up.')
rewrite(362, 'The approach builds its advantage through regulatory relationships and accumulated operating experience.')
rewrite(364, 'Mass’s jurisdictional network is its primary competitive moat. The monograph estimates 18-36 months per partnership for regulatory negotiation, local entity formation, banking integration, and compliance development. Transaction data supplies operating knowledge that a competitor would also need to acquire. The proposed 3-5 year catch-up period for a competitor entering in 2027 depends on Mass’s continued expansion and the quality of those relationships. At 15+ jurisdictions, the network’s advantage still depends on the services and recognition available, rather than jurisdiction count alone.')
change(368, 'Each additional jurisdiction exponentially increases the value for all existing participants', 'Additional corridors extend participants’ reach, with benefits depending on the services and recognition each agreement provides')
change(437, 'When multiple jurisdictions recognize and can harbor the same asset class, the asset itself becomes portable. When switching between jurisdictions becomes programmatic rather than requiring years of legal restructuring, the power dynamic between assets and jurisdictions fundamentally inverts.', 'When jurisdictions agree to recognize verified standing, a company can reuse that evidence across the connected jurisdictions. Legal restructuring, permissions, and asset transfers remain subject to the applicable rules. The reduction in repeated verification gives companies more credible choices.')
change(428, 'software-defined, globally portable, instantly transferable', 'software-defined, with transfers governed by the applicable legal and operating rules')
rewrite(430, 'Jurisdictional decentralization creates competition where companies have credible alternatives. Reusing verified standing can reduce repeated compliance work, while the jurisdiction’s rules continue to govern its operations and any transfer.')
change(39, 'Jurisdictional Competition at Software Speed', 'Jurisdictional Competition through Recognition')
change(452, 'Jurisdictional Competition at Software Speed', 'Jurisdictional Competition through Recognition')
rewrite(450, 'Once a recognition agreement exists, the receiving jurisdiction can verify the credential bundle electronically. Establishing lawful operations may still require permissions, restructuring, and local services. The agreement specifies which prior checks can be reused.')
rewrite(451, 'This distinction separates faster verification from the legal and operational work of entering a jurisdiction.')
rewrite(454, 'Portable verified standing reduces the work a company must repeat in a connected jurisdiction. That gives jurisdictions an incentive to compete on service quality, while accession and recognition remain sovereign decisions.')
rewrite(455, 'Suppose a jurisdiction launches aggressive enforcement against compliant financial innovation. Monitoring systems can alert owners, who can assess alternatives using records already recognized in other jurisdictions. Any relocation remains subject to the receiving jurisdiction’s requirements, the owner’s decision, and applicable restrictions. Software supports that process after the necessary agreements exist.')
change(457, 'Bad behavior is punished immediately.', 'Service quality affects the choice of jurisdiction.')
change(457, 'experience immediate capital flight. The cost of predatory behavior becomes prohibitive.', 'risk losing new formations and existing activity where lawful alternatives are available.')
change(459, 'Network effects create convergence.', 'Network effects can encourage participation.')
change(459, 'Staying outside means accepting that a growing share of global economic activity will be inaccessible.', 'Participation depends on the market access and recognition the available corridors provide.')
change(467, 'This is slower to start but impossible to disrupt once established.', 'Regulatory relationships and operating evidence take time to establish and remain central to the network’s durability.')
rewrite(565, 'Automation and shared infrastructure reduce repeated compliance work; realized savings require measurement against the previous process')
rewrite(573, 'Service quality affects where companies choose to form and operate. Regulatory overreach, confiscatory policies, or arbitrary enforcement can make alternatives more attractive. Companies can reuse recognized records where agreements permit, while relocation remains subject to law and the services available.')
rewrite(574, 'Portable standing reduces repeated verification when a company enters a connected jurisdiction. Offices, residency, restructuring, and permissions can still impose substantial costs. Competition therefore depends on credible lawful alternatives and the services jurisdictions provide.')
change(575, 'Each jurisdiction joining the Mass network increases alternatives available to every Smart Asset, further reducing switching costs and intensifying competition.', 'Each recognition agreement can expand the alternatives available to companies and reduce the verification they must repeat.')
change(576, 'As more SEZs join, the value to each participant increases exponentially through these network effects:', 'As SEZs establish recognition agreements, they can create these network effects:')
change(586, 'Each node operates under distinct sovereign frameworks, making coordinated regulatory capture practically impossible', 'Distinct sovereign frameworks reduce dependence on one jurisdiction’s decisions while leaving each authority responsible for its own rules')
rewrite(584, 'Jurisdictional diversification can support continuity through several mechanisms:')
change(585, 'preventing single points of environmental or geopolitical failure', 'reducing dependence on any one location')
change(587, 'Different nodes serve different functions—Zanzibar as African gateway, DIFC for institutional capital, Silicon Bali for digital nomad economy—ensuring the network maintains value even as individual regions experience cycles', 'The portfolio concepts assign different functions to Zanzibar as an African gateway, DIFC for institutional capital, and Silicon Bali for the digital nomad economy. Diversification depends on establishing the proposed operations')
rewrite(589, 'A company with recognized standing in several jurisdictions can preserve its institutional records if one jurisdiction fails. Continued operations elsewhere depend on the relevant agreements, services, and legal obligations.')
change(601, 'Mass deployed as corporate registry, corporate service provider, banking, compliance, and regulatory infrastructure for a special economic zone designed as first-port-of-call safe harbor for capital invested into the African continent.', 'A zone concept intended as a first-port-of-call safe harbor for capital invested into Africa. The proposed Mass functions cover corporate registry, corporate services, banking, compliance, and regulatory infrastructure. This is a design description, not evidence of an operating deployment.')
change(610, 'At this density, assets have genuine alternatives for most use cases. Jurisdictional competition becomes real rather than theoretical.', 'The number of jurisdictions must be matched by recognition agreements and services that give companies usable alternatives.')
change(611, 'At 15+ jurisdictions with demonstrated asset flows, the network becomes self-reinforcing. New jurisdictions approach Mass seeking to join rather than requiring extensive business development. Network effects compound.', 'The plan envisages 15+ jurisdictions with demonstrated asset flows. Further adoption would depend on the network’s measured service quality, useful corridors, and continuing sovereign consent.')
change(612, 'By the time the model is proven and attractive to fast-followers, the lead is insurmountable.', 'The durability of that advantage depends on continuing to offer useful services and maintaining the agreements.')
change(631, 'The model of deploying Mass within free trade zones and startup cities globally (DIFC, ADGM, Ubuntu, Dunia, Nuanu, Izumo Village, Henkaku, Gelephu) lets Momentum rapidly replicate the infrastructure ecosystem across diverse geographies.', 'The model proposes deployment in free trade zones and startup cities (DIFC, ADGM, Ubuntu, Dunia, Nuanu, Izumo Village, Henkaku, Gelephu). Replication depends on local agreements and operating capability; this list is not a record of completed deployments.')
change(633, 'Each new jurisdictional node increases fault tolerance, ensuring that regulatory hostility or political instability in any single jurisdiction cannot disrupt the broader ecosystem', 'Recognized standing in several jurisdictions supports continuity of records. Operational continuity also requires lawful access to services in those jurisdictions')
change(634, 'Switching Cost Elimination:', 'Portable Standing:')
change(634, 'Smart Assets can migrate between jurisdictions in hours, fundamentally rebalancing power between sovereigns and economic participants', 'Recognition agreements allow companies to reuse verified records. Transfers and operating permissions remain subject to each jurisdiction’s law')
change(664, 'Jurisdictional decentralization through programmable compliance infrastructure enabling Smart Assets to migrate between jurisdictions at software speed.', 'Jurisdictional decentralization through programmable compliance infrastructure and negotiated recognition of verified standing.')
rewrite(674, 'Geographic Deployment Concepts:')
change(680, 'the resulting network effects create insurmountable competitive moats.', 'the resulting knowledge and relationships strengthen the network’s competitive position.')
change(768, 'Deploying whitelabeled Mass as corporate registry, corporate service provider, banking, compliance, regulatory &nbsp;infrastructure and operations layer for a special economic zone on the island of Zanzibar off the coast of Tanzania, Africa. The particular special economic zone (', 'The Zanzibar zone concept proposes whitelabeled Mass for corporate registry, corporate services, banking, compliance, regulatory infrastructure, and operations. The proposal (')
change(768, 'Mass for SEZ &amp; Networks States v3', 'Mass for SEZ &amp; Networks States')
change(768, ') on Zanzibar is designed to be a first-port-of-call safe harbor for capital invested into the african continent. Special funds domiciled in the SEZ specialize in deploying the capital to leveraged targets across the african continent, mitigating risks inherent to the region such as corruption, jurisdiction incoherence and market immaturity.', ') envisages a first-port-of-call safe harbor for capital invested into Africa. Proposed locally domiciled funds would invest across the continent, addressing risks such as corruption, jurisdictional inconsistency, and market immaturity. These describe intended functions, not measured results or an operating pilot.')
change(941, 'The $MASS token is the economic coordination mechanism that makes this jurisdictional decentralization inevitable.', 'The $MASS token is designed to coordinate participation in this jurisdictional network.')
change(941, 'assets migrate to their optimal harbors at software speed.', 'verified standing can travel under negotiated recognition agreements. Assets and funds move through the lawful channels those jurisdictions permit.')
change(1181, 'Regulatory uncertainty in *individual* jurisdictions is why assets need the ability to migrate. Each new adverse regulatory action in one jurisdiction validates the thesis that assets need alternatives.', 'Regulatory uncertainty motivates recognized standing in several jurisdictions. That can preserve records and provide lawful alternatives, subject to the scope of each agreement.')
rewrite(1182, 'Regulatory changes can affect one jurisdiction or several at once. Their consequences depend on the company’s obligations and the jurisdictions in which it has recognized standing. The UAE or Singapore may offer alternatives in particular cases, but access depends on their rules and any applicable restrictions.')
rewrite(1183, 'Diversification reduces dependence on one jurisdiction. Even a network of 15+ jurisdictions requires usable recognition agreements, lawful payment channels, and operational continuity arrangements. Jurisdiction count alone does not establish immunity from regulatory disruption.')
change(1188, 'By the time the network must perform, we will have the density to deliver.', 'The network must establish usable alternatives before companies can rely on it for continuity.')
change(1209, 'Each additional jurisdiction exponentially increases the value for all existing participants', 'Additional corridors extend participants’ reach, with benefits depending on the services and recognition each agreement provides')
rewrite(1212, 'The proposed 3-5 year catch-up period for a well-funded competitor entering in 2027 depends on Mass’s continued expansion. Negotiated relationships and accumulated operating data can create advantages, but their durability depends on service quality and continuing sovereign consent.')
change(1224, 'The distributed architecture is specifically designed to route around geopolitical disruption. When US-China tensions increase, the network has UAE, Kazakhstan, and African nodes that maintain relationships with both powers. When sanctions target specific jurisdictions, Smart Assets can migrate to unaffected nodes.', 'The architecture seeks continuity through recognized standing in several jurisdictions. The proposed UAE, Kazakhstan, and African connections illustrate diversification across relationships with the US and China. Any alternative operation or transfer remains subject to sanctions, local law, and the relevant agreements.')
change(1235, 'Cross-border transactions settle through Mass infrastructure without dependency on correspondent banking networks controlled by any single jurisdiction. Smart Assets move value across borders in hours rather than days, with compliance verification embedded in the transaction rather than added as friction.', 'Corridors can carry recognized compliance records that support cross-border transactions. Money and assets continue through lawful payment and custody channels. The proposed advantage is reduced repeated verification, with transfer timing determined by the providers and legal requirements involved.')
change(1236, 'SEZ-to-SEZ corridors enable direct financial relationships without traditional correspondent banking. A company in Zanzibar transacts directly with a counterparty in Kazakhstan through Mass infrastructure, with both maintaining full regulatory compliance in their respective jurisdictions.', 'SEZ-to-SEZ recognition could support financial relationships across jurisdictions. For example, a company in Zanzibar and a counterparty in Kazakhstan could reuse recognized records if a corridor covered the relevant checks. Payments would still require lawful providers and compliance with both jurisdictions’ rules.')
rewrite(1244, 'Jurisdictions can recognize a company’s verified standing under bilateral agreements while retaining their own authority. Companies then have more credible options, and jurisdictions can attract and retain them through arbitration, corporate registries, predictable regulation, and infrastructure. Software accelerates verification within the scope the governments agree.')
rewrite(1250, 'Early participants can accumulate operating knowledge and useful connections. Sustaining that advantage requires service quality, continuing recognition, and sovereign relationships. The agreements grow through diplomacy; their verification processes can run at machine speed.')

# Reader-facing document versions are internal process labels. Dates and Draft
# status remain; HomeOS v1.0 is a technical product identifier and is retained.
rewrite(217, 'October 28 2025')
rewrite(1261, 'December 2025 • Draft')
change(972, 'Momentum Venture Studio General Partners, &nbsp; Limited_Partnership_Subscription_Agreement-v5.docx', 'Momentum Venture Studio General Partners — Limited Partnership Subscription Agreement')
change(719, '[WIP] Moxie', 'Moxie')
change(719, 'Whitepaper: ', 'Whitepaper in preparation: ')
change(787, '[WIP] Overview:', 'Overview in preparation:')

# Final scope review: retain unrelated dated locations and forecasts. Only the
# Dunia operating claim, its use as evidence, and the mapped mechanisms change.
rewrite(239, 'Today Mass operates in the US and has begun deployment to special economic zones in South Africa, Mainland China, and Brazil, serving private equity funds, venture ecosystems, startup accelerators, and more. Zanzibar’s Dunia appears here as a zone concept. Private clients in the Mass ecosystem include Coinbase Asset Management and Outliers Venture Fund.')
rewrite(323, 'Geographic distribution spreads operations across continents, time zones, and climate regions. Regulatory diversity limits dependence on one sovereign framework. Different nodes serve different functions: DIFC for institutional capital and Silicon Bali for the digital nomad economy, with Zanzibar proposed as an African gateway. Local data sovereignty allows each deployment to operate independently while participating in distributed verification. These arrangements support continuity where the required legal standing and operating capabilities already exist.')
rewrite(341, 'These functions create a replicable playbook for SEZ activation. Each iteration improves the model while respecting local context and requirements.')
edits[587] = prose_edits.get(587, blocks[587]['raw'])
change(587, 'Different nodes serve different functions—Zanzibar as African gateway, DIFC for institutional capital, Silicon Bali for digital nomad economy—ensuring the network maintains value even as individual regions experience cycles', 'Different nodes serve different functions—DIFC for institutional capital, Silicon Bali for the digital nomad economy, and Zanzibar proposed as an African gateway—diversifying activity across regional cycles')
edits[631] = prose_edits[631]
change(631, 'DIFC, ADGM, Ubuntu, Dunia, Nuanu', 'DIFC, ADGM, Ubuntu, the proposed Dunia zone, Nuanu')
edits[674] = blocks[674]['raw']
change(677, 'Africa (Dunia, Ubuntu, Nairobi)', 'Africa (the proposed Dunia zone, Ubuntu, Nairobi)')
edits[1224] = prose_edits.get(1224, blocks[1224]['raw'])
change(1224, 'When sanctions target specific jurisdictions, Smart Assets can migrate to unaffected nodes.', 'Any alternative operation or transfer remains subject to sanctions, local law, and the relevant recognition agreements.')
for i in (359, 362, 364, 467, 611, 612, 680, 1212):
    if i in prose_edits:
        edits[i] = prose_edits[i]
    else:
        edits.pop(i, None)
change(971, 'agreement_lpa_Document__generated.docx', 'Limited Partnership Agreement')
change(1235, 'Alternative to SWIFT:', 'Cross-border Transactions:')

correction_ids = sorted(i for i in edits if edits.get(i) != prose_edits.get(i, blocks[i]['raw']))
(ROOT / '.editorial-evidence-delta.json').write_text(json.dumps([
    {'block': i, 'before': prose_edits.get(i, blocks[i]['raw']), 'after': edits[i]}
    for i in correction_ids], ensure_ascii=False, indent=2))

result = SOURCE
for i in sorted(edits, key=lambda i: blocks[i]['start'], reverse=True):
    b = blocks[i]
    result = result[:b['start']] + edits[i] + result[b['end']:]

# Restore the imported table of contents: every label already has one matching
# heading in document order, but the Google-export heading IDs were absent.
class Anchors(HTMLParser):
    def __init__(self, source):
        super().__init__()
        self.starts = [0] + [i + 1 for i, c in enumerate(source) if c == '\n']
        self.links, self.heads = [], []
        self.link, self.head = None, None
    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        if tag == 'a' and attrs.get('href', '').startswith('#h.'):
            self.link = [attrs['href'][1:], '']
            self.links.append(self.link)
        if tag in ('h1', 'h2', 'h3', 'h4'):
            line, col = self.getpos()
            self.head = [self.starts[line - 1] + col, tag, attrs.get('id'), '']
            self.heads.append(self.head)
    def handle_data(self, data):
        if self.link is not None: self.link[1] += data
        if self.head is not None: self.head[3] += data
    def handle_endtag(self, tag):
        if tag == 'a': self.link = None
        if self.head is not None and tag == self.head[1]: self.head = None

anchors = Anchors(result)
anchors.feed(result)
heads = [h for h in anchors.heads if h[3].strip()][1:]
assert len(heads) == len(anchors.links) == 211
for (identifier, label), (start, tag, existing, heading) in reversed(list(zip(anchors.links, heads))):
    assert re.sub(r'\s+\d+$', '', label).strip() == heading.strip(), (label, heading)
    assert existing is None
    position = start + len(tag) + 1
    result = result[:position] + f' id="{identifier}"' + result[position:]

(ROOT / 'momentum-monograph.html').write_text(result)
(ROOT / '.editorial-edits.json').write_text(json.dumps([
    {'block': i, 'before': blocks[i]['raw'], 'after': edits[i]}
    for i in sorted(edits)], ensure_ascii=False, indent=2))
print(f'Changed {len(edits)} original blocks; removed 12 duplicate blocks and merged 26 biography continuation blocks into seven paragraphs.')
print('Restored 211 table-of-contents heading targets.')
