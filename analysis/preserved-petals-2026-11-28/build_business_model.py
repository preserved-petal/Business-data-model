from pathlib import Path
from html import escape as E
import csv,json,math,re
import xlsxwriter

ROOT=Path(__file__).resolve().parent
ASSUMPTIONS={'hourly_labour':180,'collection_reserve':.02,'material_waste':.05,'maker_hours':80,'fixed_cost':15000,'corporate_trial_moq':25,'deposit':.50,'target_contribution':.30}
LANES=[
 {'name':'Everyday gift bundle','price':699,'materials':180,'hours':1,'pack':60,'shipping':0,'acquisition':70},
 {'name':'Personalised keepsake','price':1499,'materials':400,'hours':2,'pack':100,'shipping':0,'acquisition':100},
 {'name':'Corporate gift unit','price':650,'materials':160,'hours':.6,'pack':70,'shipping':15,'acquisition':20},
]
for x in LANES:
 x['labour']=x['hours']*ASSUMPTIONS['hourly_labour'];x['fees']=x['price']*ASSUMPTIONS['collection_reserve'];x['waste']=x['materials']*ASSUMPTIONS['material_waste']
 x['cost']=sum(x[k] for k in ['materials','labour','pack','shipping','acquisition','fees','waste']);x['contribution']=x['price']-x['cost'];x['margin']=x['contribution']/x['price']
SCENARIOS=[('Low demand',10,6,0,80,15000),('Base planning case',20,12,40,80,15000),('Stretch at current capacity',40,20,80,80,15000),('Growth with added capacity',40,20,80,160,22000)]
scenarios=[]
for name,a,b,c,capacity,fixed in SCENARIOS:
 q=[a,b,c]; revenue=sum(n*x['price'] for n,x in zip(q,LANES));contribution=sum(n*x['contribution'] for n,x in zip(q,LANES));hours=sum(n*x['hours'] for n,x in zip(q,LANES))
 scenarios.append(dict(name=name,quantities=q,revenue=revenue,contribution=contribution,hours=hours,capacity=capacity,fixed=fixed,profit=contribution-fixed,feasible=hours<=capacity,breakeven=fixed/(contribution/revenue)))
SOURCES=[
 ('P01','Preserved Petals live storefront','https://preserved-petal.github.io/','Direct browser observation on 28 November 2026: 87 pieces, pricing guide, quote/WhatsApp journey and current payment/timeline wording.'),
 ('P02','Preserved Petals public source repository','https://github.com/preserved-petal/preserved-petal.github.io','Catalogue snapshot: 87 records in 21 categories. Only 11 product records have an explicit price string; the live guide also gives category starting prices.'),
 ('P03','Karthikaa: artisanal gifting and resin collection','https://www.karthikaa.com/','Direct brand site; keychains from ₹199 and resin coasters from ₹399 each / ₹799 for two; not a like-for-like specification.'),
 ('P04','FNP: personalised resin bookmark','https://www.fnp.com/gift/pink-personalised-bookmark','Official listing shows ₹699 and free delivery, subject to availability/terms; not evidence of Preserved Petals willingness to pay.'),
 ('P05','ASK Resin Craft Studio: personalised gifts','https://www.askresincraftstudio.com/personalised-gifts-delhi-ncr/','Handmade quote/WhatsApp competitor. Page still shows a sale ending 15 November 2026; expired sale amounts are not used as current pricing.'),
 ('P06','Shaahi Decor: bouquet preservation','https://shaahidecor.com/blogs/news/preserving-wedding-bouquet','Specialist preservation category benchmark, not proof that Preserved Petals currently accepts customer bouquets.'),
 ('P07','WhatsApp Business App','https://whatsappbusiness.com/products/business-app/','Official small-business product overview; no API subscription or paid automation is proposed.'),
 ('P08','Google Business Profile eligibility','https://support.google.com/business/answer/3038177','Official guidance: qualifying physical/customer-facing or service-area business; an online-only shop should not assume eligibility.'),
]
source_map={s[0]:s for s in SOURCES}
def cite(*ids):return ' <span class="refs">'+', '.join(f'<a href="{E(source_map[i][2])}">[{i}]</a>' for i in ids)+'</span>'
def money(v):return '₹'+f'{v:,.0f}'
def table(headers,rows):
 def cell(c):
  cls=' class="money"' if re.fullmatch(r'₹[-\d,.]+',str(c)) else ''
  return '<td'+cls+'>'+str(c)+'</td>'
 return '<div class="scroll"><table><thead><tr>'+''.join('<th>'+str(x)+'</th>' for x in headers)+'</tr></thead><tbody>'+''.join('<tr>'+''.join(cell(c) for c in row)+'</tr>' for row in rows)+'</tbody></table></div>'
sections=[]
def section(title,body):sections.append((f's{len(sections)+1}',title,body))

section('1. The recommended business model','''
<div class="callout"><strong>Preserved Petals should operate as an owner-led, made-to-order floral keepsake and gifting studio.</strong> Use the website for discovery and qualified enquiries, WhatsApp for assisted selling, and a small standardised product range for profitable fulfilment.</div>
<p>The business sells finished products and customisation. Revenue comes from gift bundles, personalised keepsakes and approved corporate batches. It is not a commission marketplace. The owner controls design, pricing, production quality and delivery promises.</p>
<p><strong>Positioning:</strong> “Real flowers, thoughtfully preserved into personal gifts and keepsakes—made by hand, with clear choices, dependable timelines and meaningful finishing.” This builds on the website’s current promise without assuming that every flower or finish lasts indefinitely.</p>'''+cite('P01')+'''
<p><strong>Commercial priorities:</strong> establish healthy contribution after maker time; make gift bundles easy to order; build a repeatable quote-to-delivery process; and add controlled corporate batches without crowding out higher-value work. Keep the wider catalogue as inspiration rather than committing to stock every design.</p>
<p><strong>Starting focus:</strong> everyday gifting bundles and personalised celebration/farewell pieces. Add corporate batches once sample quality, pricing and capacity are predictable. Customer-supplied wedding-flower preservation, workshops, retail distribution and subscription boxes are possible later experiments, not established revenue streams.</p>
<p>The model below is an owner-review draft dated <strong>28 November 2026</strong>. Location, sales history, actual costs, maker availability and investment budget have not been supplied. All proposed prices, volumes, margins and capacity numbers are planning assumptions, not actual business results.</p>
''')

section('2. What is established today',table(['Item','Observed / supplied position','Business implication'],[
 ['Ownership','You stated that the business is owned by you.','Model assumes an owner-operated business, not third-party marketplace supply.'],
 ['Offer','Real flowers preserved in resin or glass, handcrafted gifts and décor.'+cite('P01'),'Emotional meaning and craft quality are the product promise.'],
 ['Catalogue','87 displayed pieces; source snapshot has 21 categories.'+cite('P01','P02'),'Wide design library; not evidence that all are active bestsellers or in stock.'],
 ['Price guide','Bangles from ₹99; bookmarks/hair combs from ₹120; rakhi from ₹150; coaster pair from ₹400; full chess set from ₹1,500.'+cite('P01'),'Starting points only; exact specification and final quote must be confirmed.'],
 ['Sales journey','Website list and enquiry forms prepare WhatsApp messages for customer review/send.'+cite('P01'),'A quote request is a lead, not a paid order or completed checkout.'],
 ['Payments','Website says booking advance via UPI, balance on delivery.'+cite('P01'),'Advance amount and collection rules need a written operating policy.'],
 ['Timing','Website says 4–5 days after confirmation, within a one-week service window; complex work can take longer.'+cite('P01'),'Production and delivery dates must be confirmed for each accepted order.'],
 ['Corporate','Corporate enquiries collect quantity, budget, occasion and date.'+cite('P01'),'A live enquiry channel, not evidence of existing bulk revenue.'],
 ['Unknowns','City, revenue, order volume, customer mix, costs, staff, capacity, courier rates and returns.','Financial model is provisional until owner inputs replace assumptions.'],
]))

section('3. Business model canvas',table(['Canvas block','Preserved Petals model'],[
 ['Customer segments','Gift buyers celebrating birthdays, anniversaries, farewells and personal milestones; small corporate/HR/admin buyers; event/return-gift organisers. Begin in the owner’s confirmed delivery market.'],
 ['Value proposition','Personal meaning through real flowers and handcrafted design; guided customisation; suitable packaging; reliable communication and a realistic delivery commitment.'],
 ['Channels','Website and WhatsApp; owner-led social content; existing customer referrals; florists/event planners; direct, permission-based corporate relationship building.'],
 ['Customer relationships','Assisted choice, written design approval, progress updates, careful handover and responsive issue resolution. Reorder reminders only where the customer agrees.'],
 ['Revenue streams','Finished product sales; gift bundles; customisation/design charges where needed; corporate units; separately quoted packaging/delivery. Deposits are part-payment, not an extra revenue stream.'],
 ['Key activities','Design selection, sourcing, preservation/casting, finishing, quality checks, quoting, customer communication, packaging, dispatch and bookkeeping.'],
 ['Key resources','Maker skills and productive hours; moulds/tools; flowers and consumables; standard designs; usable photos; packaging; supplier and customer relationships.'],
 ['Partners','Reliable material/flower suppliers, printers/engravers when needed, packaging suppliers, couriers, local florists and event/corporate gifting contacts.'],
 ['Cost structure','Materials, direct maker time, packaging, wastage/rework, shipping subsidy, collection costs, acquisition and fixed studio/admin costs. Owner labour must not be treated as free.'],
])+'''<p><strong>Model discipline:</strong> customer deposits fund an order’s committed work; product contribution supports overhead and profit; availability is constrained by maker time, mould capacity and quality. More enquiries or a larger catalogue do not automatically improve profit.</p>''')

section('4. Customers, purchase triggers and offer design',table(['Priority customer','What they need','Starter offer to test','Buying process'],[
 ['Personal gift buyer','A thoughtful gift within a clear budget and occasion date.','A small bundle with limited colour/message choices.','Choose a set, confirm details and total, pay deposit, approve and receive.'],
 ['Milestone / farewell buyer','A distinctive piece with an emotional connection.','A personalised frame, block or floral décor piece with one approved concept.','Consultation, written brief, mock-up approval, quote and production slot.'],
 ['Corporate / HR / admin buyer','A consistent, attractive gift delivered reliably in quantity.','Two or three batch-ready designs with a sample and limited branding.','Brief, sample approval, unit specification, quantity freeze, advance and dispatch plan.'],
 ['Return-gift organiser','Consistent pieces at an agreed unit budget and date.','One standard design with controlled names/colours.','Quantity and personalisation list locked before batch production.'],
])+'''
<p><strong>Product strategy:</strong> retain the 87-piece catalogue as a portfolio, but start measuring a shortlist of roughly eight hero offers: two everyday bundles, three personalised keepsakes and three corporate/return-gift formats. This is a proposed operating focus, not a statement that those products are already bestsellers.</p>
<p>Use standard options for colour palette, message length, shape, packaging and turnaround. Quote genuinely bespoke work separately. Separate small changes from a new design so a ₹120 item does not accidentally require an hour of design conversation.</p>
<p>Do not stock 87 finished designs on the strength of a website catalogue. Hold common materials and proven components, use made-to-order production for custom pieces and batch the designs that have demonstrated demand.</p>
''')

section('5. Revenue and pricing architecture',table(['Revenue lane','Proposed offer architecture','Planning price — not current quote','Rules'],[
 ['Everyday gift bundles','A ready-to-choose collection of small floral pieces, with a gift message.','₹499–₹899; model uses ₹699 per bundle.','Define contents; charge delivery separately unless the margin supports a subsidy.'],
 ['Personalised keepsakes','Frames, blocks or décor with a controlled personalisation brief.','₹999–₹2,499; model uses ₹1,499.','Clear size/material/options; extra design iterations quoted.'],
 ['Corporate batches','Sample-approved pieces using repeatable moulds, finish and packaging.','₹450–₹1,200 per gift; model uses ₹650.','Trial MOQ of 25 is a hypothesis; setup and delivery quoted explicitly.'],
 ['Entry products / add-ons','Existing ₹99–₹150 starting-price products.','Keep current guide until actual costing is completed.','Use as add-ons, collection/pickup or economical batches where suitable.'],
 ['Later premium service','Customer-supplied memory/flower preservation, if technically and commercially viable.','Quote only after capability, acceptance and handling process are established.','Do not promise acceptance or preservation results before a controlled pilot.'],
])+'''
<p><strong>Cost-led quotation:</strong> minimum sustainable price = (materials + maker labour + packaging + wastage allowance + shipping subsidy + acquisition allocation + allocated design/setup) ÷ (1 − collection-cost reserve − target contribution margin). Contribution still has to cover fixed overhead.</p>
<p>For a corporate quote, recover one-time sample/design work either through an explicit setup charge or allocation across the approved quantity. Any discount must be matched by a real saving in labour, packaging or acquisition. A large batch with many unique names may not be cheaper to produce than several individual orders.</p>
<p><strong>Published-price distinction:</strong> the website’s ₹99/₹120/₹150 amounts are observed starting prices. The bundle, premium and corporate ranges above are proposed tests. No website price or live payment policy has been changed.</p>
''')

section('6. Competitive context and price validation',table(['Reference','Observed public offer','What it means for this business'],[
 ['Karthikaa','Real-flower resin keychains from ₹199; coasters from ₹399 each / ₹799 for two; corporate gifting is offered.'+cite('P03'),'Handcrafted personalisation and business gifting are established offers. Different specifications prevent direct price equivalence.'],
 ['FNP personalised bookmark','Official listing shows a personalised resin bookmark at ₹699 with free delivery, subject to product availability/terms.'+cite('P04'),'A useful retail packaging/distribution reference, not a reason to price every ₹120 bookmark at ₹699.'],
 ['ASK Resin Craft Studio','A handmade, assisted WhatsApp ordering model with personalisation and delivery. Its page still carries an expired 15 November sale.'+cite('P05'),'Assisted commerce is not unique; avoid treating expired sale prices as a current market quote.'],
 ['Shaahi Decor','Specialist bouquet/memory preservation is marketed as a premium, variable-scope service.'+cite('P06'),'A potential future category, requiring different capability and customer-item handling.'],
])+'''
<p><strong>Differentiate through execution:</strong> coherent flower-led designs, helpful gift selection, clear choices, attractive real product photos, reliable occasion dates and resolution when something goes wrong. “Handmade” and “personalised” alone are not sufficient to explain why someone should buy here.</p>
<p>Test willingness to pay with actual quotes for the same specification: contents, dimensions, flower type, finish, packaging, delivery and design work. Track acceptance and the reason for rejection. The price another seller publishes is not proof of demand for your offer.</p>
<p>No market-size or sales-growth estimate is inferred from these examples. They validate that the categories exist, not the volume Preserved Petals can sell profitably.</p>
''')

section('7. Illustrative unit economics', '''
<div class="note"><strong>All cost and volume figures in this section are invented planning inputs.</strong> Replace them with actual bills, timed production and courier quotes. They are not actual margins, supplier prices or a valuation of the business.</div>
<p>Assume maker time is valued at ₹180/hour; a collection-cost contingency equals 2% of selling price; and material wastage equals 5% of material cost. The 2% is a modelling reserve, not a claim that bank UPI transfers cost 2%. Delivery is assumed customer-paid for the two individual-gift lanes; the corporate lane contains a ₹15-per-unit shipping allocation.</p>
'''+table(['Per bundle / unit','Everyday bundle','Personalised keepsake','Corporate unit'],[
 ['Selling price']+[money(x['price']) for x in LANES],
 ['Materials']+[money(x['materials']) for x in LANES],
 ['Active maker hours']+[str(x['hours']) for x in LANES],
 ['Maker labour']+[money(x['labour']) for x in LANES],
 ['Packaging']+[money(x['pack']) for x in LANES],
 ['Collection contingency']+[f"₹{x['fees']:,.2f}" for x in LANES],
 ['Material wastage allowance']+[money(x['waste']) for x in LANES],
 ['Shipping subsidy / allocation']+[money(x['shipping']) for x in LANES],
 ['Acquisition allocation']+[money(x['acquisition']) for x in LANES],
 ['Total variable cost']+[f"₹{x['cost']:,.2f}" for x in LANES],
 ['Contribution before fixed cost']+[f"₹{x['contribution']:,.2f}" for x in LANES],
 ['Contribution margin']+[f"{x['margin']:.1%}" for x in LANES],
])+'''
<p>Corporate acquisition is allocated per gift for modelling convenience: ₹20 × 40 gifts is ₹800 for that batch, not 40 separate customer acquisitions. The baseline corporate unit assumes a repeatable design; a new design/sample/setup charge must be added in the quote calculator. Taxes, financing, inventory purchases and capital expenditure are not modelled as unit expenses here.</p>
<h3>Why entry prices need care</h3>
<p>For an illustrative ₹120 piece, assume ₹20 materials, 15 minutes of labour at ₹180/hour, ₹20 packaging, ₹1 wastage and ₹2.40 collection contingency. Contribution before shipping and acquisition is only ₹31.60. If the business also subsidises ₹100 shipping, contribution becomes negative ₹68.40 before acquisition. These are assumptions, but the calculation explains why bundles, pickup and separately charged delivery deserve testing.</p>
''')

section('8. Monthly economics and capacity',table(['Scenario','Bundle / premium / corporate units','Revenue','Contribution','Fixed cost','Operating surplus','Maker hours / capacity'],[
 [s['name'],' / '.join(str(q) for q in s['quantities']),money(s['revenue']),money(s['contribution']),money(s['fixed']),money(s['profit']),f"{s['hours']:g} / {s['capacity']:g} h"+(' — OVER CAPACITY' if not s['feasible'] else '')] for s in scenarios
])+'''
<p><strong>Base planning case:</strong> 20 everyday bundles, 12 personalised pieces and 40 corporate gift units generate '''+money(scenarios[1]['revenue'])+''' revenue and '''+f"₹{scenarios[1]['contribution']:,.2f}"+''' contribution. After assumed ₹15,000 fixed monthly costs, the operating surplus is '''+f"₹{scenarios[1]['profit']:,.2f}"+''', before taxes, finance, capital costs and any labour not already allowed for.</p>
<p>The 40 corporate gifts could be one buyer’s batch; they are not automatically 40 customer orders. At this mix, 68 maker hours use 85% of the assumed 80 productive hours. A second large batch cannot be accepted simply because a mould or an order form is available.</p>
<p>The stretch case needs 128 maker hours, so it is not feasible with 80 hours of capacity. The growth case adds capacity and fixed cost; it is a separate hypothesis, not free extra revenue. Maker labour is already costed per unit in both cases. Owner salary should not be counted again for the same making time, but uncosted sales/admin work still needs explicit treatment.</p>
<p><strong>Base-mix break-even revenue:</strong> '''+money(scenarios[1]['breakeven'])+''' per month, assuming the same product mix, contribution and fixed cost. This is not a prediction: a lower-margin mix, higher returns or additional acquisition work changes the result.</p>
<p>Track active labour and passive curing separately. Saleable capacity is limited by the tightest constraint among maker time, mould availability, cure/finish cycle, workspace, packing and dispatch. Do not shorten a required process to meet a marketing promise.</p>
''')

section('9. Deposits, cash flow and order terms','''
<p><strong>Current public policy:</strong> the website states booking advance and balance on delivery. It does not specify the percentage. The following are proposals for owner approval; they are not current agreed terms.</p>'''+cite('P01')+table(['Order type','Proposed collection approach','Control'],[
 ['Standard individual order','Test a 50% booking deposit, provided it covers committed non-recoverable costs.','Written quote and approval before production.'],
 ['Highly personalised order','Set the deposit against non-recoverable material, setup and committed labour, rather than an arbitrary standard percentage.','Explain cancellations and changes before the customer books.'],
 ['Corporate batch','Sample approval, approved personalisation list, written quantity/date freeze and an advance covering commitments.','Agree the balance and dispatch terms before production; do not assume corporate credit.'],
 ['Shipping and collection','Consider requesting the remaining balance before dispatch, where agreed with the buyer.','This differs from the current website wording and would require an explicit policy/site update.'],
])+'''
<p>A deposit is an advance against the order, not extra profit. Track order value, deposit, committed cost, balance due, completion, dispatch and settlement separately. Do not use one customer’s advance as evidence that another loss-making order is profitable.</p>
<p>For the ₹57,968 base scenario, a hypothetical 50% advance is ₹28,984. It does not cover every monthly cost: balances, supplier timing, labour and fixed overhead still matter. The workbook helps quote individual commitments; a reliable cash forecast requires actual payment dates and business bank balances.</p>
<p>For each booking, confirm the exact design, contents/size, names and spelling, approved colours, total, packaging, delivery charge, promised date, payment schedule, allowed changes and issue-resolution route. Do not improvise cancellation rules after the customer has paid.</p>
''')

section('10. Operating model and quality','''
<ol>
<li><strong>Qualify:</strong> capture occasion, needed-by date, delivery PIN, quantity, budget and product preference. Confirm the work is feasible before accepting money.</li>
<li><strong>Quote:</strong> cost the approved specification, maker time, packaging, expected wastage, delivery and acquisition/setup. Reserve a provisional production slot.</li>
<li><strong>Approve:</strong> retain the customer’s design and spelling approval in the order record. Agree the payment and change terms.</li>
<li><strong>Book:</strong> confirm deposit receipt and the committed slot. A WhatsApp click or enquiry is not a booked order.</li>
<li><strong>Make:</strong> follow a repeatable product process; identify the order/batch and record active time and rejected pieces.</li>
<li><strong>Check:</strong> verify appearance, finish, specification, personalisation, packaging and the agreed care instructions. Photograph the finished piece before handover.</li>
<li><strong>Deliver:</strong> settle according to agreed terms, dispatch/hand over and retain tracking or acknowledgement.</li>
<li><strong>Learn:</strong> record buyer feedback, actual cost, rework and delivery performance. Ask for reviews or reuse of photos only with permission.</li>
</ol>
<p>Use a common order ID across quote, WhatsApp, payment and packing. Suggested statuses: New enquiry, Awaiting details, Quoted, Approved/deposit due, Booked, In production, Quality check, Balance due, Dispatched, Delivered, Closed/issue.</p>
<p><strong>Corporate gate:</strong> accept a batch only after sample approval, a frozen specification, feasible capacity and payment terms. Multiple unique versions, rush handling and individual-address dispatches must be priced separately where they add work.</p>
<p><strong>Inventory:</strong> keep common inputs and packaging for proven designs. Record material usage and spoilage; do not treat an unconsumed supply purchase and the same unit’s material use as two operating expenses. Validate suppliers and product claims instead of promising food-contact, lifetime colour or environmental performance that has not been established.</p>
''')

section('11. Sales, channels and retention',table(['Channel','Initial action','Measure'],[
 ['Website → WhatsApp','Promote the hero offers with contents, indicative price, options and a clear enquiry action.','Qualified enquiries → quotes → approved deposits → delivered orders.'],
 ['Visual social content','Show real making, finished pieces, size context, packaging and occasion stories.','Relevant enquiries and contribution per acquired buyer, not followers alone.'],
 ['Existing buyers / referrals','Ask satisfied buyers for a review and an optional referral; offer appropriate repeat-gift ideas.','Repeat contribution and referral orders with consent-based follow-up.'],
 ['Florists / event partners','Test a small, clearly agreed referral relationship and quote partnership costs explicitly.','Qualified orders and margin after any partner fee.'],
 ['Corporate / admin relationships','Prepare a short three-option catalogue, lead time and a costed sample process.','Approved samples, viable paid batches, on-time delivery and reorder rate.'],
 ['Local discovery','Consider a Google Business Profile only if the actual operating model qualifies.','Relevant local enquiries; accurate location/service-area representation.'],
])+cite('P07','P08')+'''
<p>Begin with owner-led content and relationships; paid advertising, marketplace subscriptions and new software spend are not authorised or assumed by this plan. Before spending, measure current quote conversion and know the contribution available to fund acquisition.</p>
<p>For seasonal work, publish a booking cutoff based on material lead time and confirmed slots. Spread demand with birthdays, farewells, thank-you gifts and corporate milestones rather than relying only on festival peaks. Dates, not a blanket “same week” promise, should control commitments.</p>
<p>Maintain a permission-based repeat-gift calendar and a simple record of the buyer’s previous order. A reminder is a proposal, not permission to send unsolicited messages or retain unnecessary personal details.</p>
''')

section('12. Tools and website priorities','''
<p>The current website already provides catalogue browsing, saved items, an order list, personalisation enquiries and WhatsApp handoff. Use this foundation rather than building a new marketplace or custom ERP before the economics are proven.</p>'''+cite('P01','P02')+table(['Priority','Action','Why'],[
 ['Now','Use the WhatsApp Business app’s existing small-business features and a spreadsheet order/cost ledger.','Adequate starting workflow; no new paid automation or custom platform required.'],
 ['Now','Introduce a small set of hero bundles with clear contents, starting total and allowed options.','Improves comparability and reduces quote effort.'],
 ['Now','Measure actual making time and cost for ten representative paid orders.','Replaces assumed margins with evidence.'],
 ['Next','Use standard quote, approval, payment and care templates.','Consistent terms and fewer avoidable errors.'],
 ['Next','Track source, enquiry quality, quote acceptance, deposit and delivery for each order.','The existing WhatsApp link itself does not prove conversion.'],
 ['Later','Evaluate a payment/order-management integration only when manual work creates a measured bottleneck.','Avoid adding software cost before demand and workflow are understood.'],
])+cite('P07')+'''
<p>Check Google’s eligibility before creating a Business Profile: a website alone does not establish the required physical/customer-facing or service-area business. No accounts, advertisements, payment links or customer messages were created as part of preparing this model.</p>'''+cite('P08'))

section('13. Ninety-day owner action plan',table(['Period','Work','Suggested decision gate — not an industry benchmark'],[
 ['Days 1–15','Confirm city, current orders, labour capacity and cost inputs. Select eight hero offers and time/cost ten representative pieces.','Every promoted product has a complete cost sheet and feasible lead time.'],
 ['Days 16–30','Test two bundle offers and three premium options through existing relationships. Record quotes and reasons for rejection.','Aim for ten paid delivered orders with known contribution; revise the gate if starting volume is lower.'],
 ['Days 31–60','Pilot one sample-approved corporate/return-gift batch. Test packing and dispatch at realistic quantity.','Positive batch contribution after sample/setup, acceptable quality and delivery without hidden unpaid labour.'],
 ['Days 61–90','Compare profitability by lane and per maker hour. Ask suitable buyers about repeat orders.','Promote the two or three offers with proven demand, useful contribution and repeatable fulfilment.'],
])+'''
<p><strong>Starter dashboard:</strong> qualified enquiries, quote acceptance, deposit conversion, revenue, contribution after labour, contribution per maker hour, remake/wastage rate, on-time delivery, outstanding balance and repeat/referral orders. Set targets after observing the initial baseline.</p>
<p><strong>Expand only when:</strong> the current range sells at a price that pays for labour and overhead, delivery commitments are met, and additional demand cannot be handled through simpler batching. Extra staff, a larger studio or a broader catalogue should follow a costed capacity decision.</p>
<p><strong>Do not scale a loss:</strong> if an offer sells but fails to cover direct labour, shipping or acquisition, change its contents, production method, selling price or channel before increasing volume.</p>
''')

section('14. Owner decisions and information still needed','''
<p>Confirm the operating city and delivery market; current order count and average paid amount; actual materials/packaging/courier costs; active labour time; maker availability and mould capacity; monthly overhead; available working capital; existing corporate customers; and the owner’s desired income and working hours.</p>
<p>Approve a product shortlist, payment/cancellation terms, corporate sample/setup rules and delivery commitments. If changing balance-on-delivery to balance-before-dispatch, update the website and customer templates consistently after deciding the policy.</p>
<p>The workbook contains editable inputs and formulas so these assumptions can be replaced. Its capacity warning must be reviewed alongside profit: a mathematically profitable scenario that needs more time than is available is not an executable plan.</p>
<div class="callout"><strong>Recommended first decision:</strong> make a small number of meaningful, repeatable offers profitable before trying to sell every design to every buyer. Keep personalisation as the reason to buy, and costed standardisation as the way to deliver it reliably.</div>
''')

section('15. Sources and methodology',''.join(f'<p class="source"><strong>[{key}] {E(title)}</strong><br><a href="{E(url)}">{E(url)}</a><br>{E(note)}</p>' for key,title,url,note in SOURCES)+'''
<p>Reviewed on 28 November 2026. The storefront was observed in Chromium; the local catalogue mirror was used for the saved catalogue snapshot. Competitor pages are publisher claims and point-in-time listings, not purchased/tested goods or proof of market demand. Actual city, finances and capacity were not supplied before this draft.</p>
<p>This package proposes a business model; it does not change the website, publish prices, send messages, accept orders or spend funds. Figures exclude tax, finance and capital decisions not established by the supplied information.</p>
''')

style='''@page{size:A4;margin:16mm 14mm 17mm}*{box-sizing:border-box}body{font:10.5pt/1.5 Arial,sans-serif;color:#2e4438;margin:32px auto;max-width:1050px;padding:0 24px;background:#fff}h1{font:normal 36pt/1.1 Georgia,serif;letter-spacing:-1px}h2{font-size:19pt;line-height:1.2;break-after:avoid}h3{break-after:avoid}p{margin:12px 0}a{color:#476b56;text-decoration:none;overflow-wrap:anywhere}.cover{min-height:248mm;padding:25mm 0 0}.label{letter-spacing:2px;font-size:10pt;font-weight:bold;color:#728765}.subtitle{font-size:17pt;color:#62715f}.callout{background:#edf3e8;padding:18px;border-left:4px solid #6e885d;margin:22px 0}.note{background:#fff5dd;border-left:4px solid #b78e3d;padding:16px}.section{break-before:page}.contents{break-before:page}.contents li{margin:8px 0}.refs{font-size:8pt;color:#66775e}table{width:100%;border-collapse:collapse;font-size:8.3pt;line-height:1.4;margin:18px 0}th{background:#344c3c;color:white;text-align:left}td,th{padding:7px;border:1px solid #d9e2d3;vertical-align:top;overflow-wrap:anywhere}tr{break-inside:avoid}thead{display:table-header-group}tbody tr:nth-child(even){background:#f5f7f2}li{margin-bottom:12px}.source{font-size:9pt;break-inside:avoid}.small{font-size:9pt;color:#67755f}@media print{body{margin:0;padding:0;max-width:none}}@media screen and (max-width:700px){body{font-size:16px;padding:0 18px}.cover{min-height:0;padding:30px 0 60px}h1{font-size:36px}.scroll{overflow:auto}table{min-width:650px;font-size:14px}}'''
toc='<ol>'+''.join(f'<li><a href="#{key}">{E(title)}</a></li>' for key,title,_ in sections)+'</ol>'
html='<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Preserved Petals — owner business model</title><style>'+style+'</style></head><body><div class="cover"><p class="label">PRESERVED PETALS · OWNER BUSINESS PLAN</p><h1>Meaningful gifts.<br>A sustainable business.</h1><p class="subtitle">Business model, pricing architecture,<br>operating plan and editable economics.</p><div class="callout"><strong>Made-to-order floral keepsakes and gifting</strong><p>Direct customer sales · Personalised pieces · Corporate batches</p></div><p>Prepared for the business owner<br>28 November 2026<br><a href="https://preserved-petal.github.io/">preserved-petal.github.io</a></p><p class="small">Owner-review draft. Financial figures are provisional assumptions, not actual revenue, costs or forecasts. No live prices or business policies have been changed.</p></div><nav class="contents"><h2>Contents</h2>'+toc+'</nav>'+''.join(f'<section class="section" id="{key}"><h2>{E(title)}</h2>{body}</section>' for key,title,body in sections)+'</body></html>'
html=html.replace('</style>','.money{white-space:nowrap}</style>',1)
(ROOT/'preserved-petals-business-model.html').write_text(html)
(ROOT/'model-assumptions.json').write_text(json.dumps({'date':'2026-11-28','assumptions':ASSUMPTIONS,'lanes':LANES,'scenarios':scenarios,'status':'Provisional owner-review model; actual city, costs and capacity not supplied.'},indent=2))
with (ROOT/'source-register.csv').open('w',newline='') as f:
 w=csv.writer(f,lineterminator='\n');w.writerow(['ID','Source','URL','Evidence']);w.writerows(SOURCES)
with (ROOT/'scenario-summary.csv').open('w',newline='') as f:
 w=csv.writer(f,lineterminator='\n');w.writerow(['Scenario','Bundles','Premium pieces','Corporate gift units','Revenue INR','Contribution INR','Fixed cost INR','Operating surplus INR','Maker hours','Capacity hours','Feasible'])
 for s in scenarios:w.writerow([s['name']]+s['quantities']+[round(s['revenue'],2),round(s['contribution'],2),s['fixed'],round(s['profit'],2),s['hours'],s['capacity'],s['feasible']])

wb=xlsxwriter.Workbook(ROOT/'preserved-petals-financial-model.xlsx')
wb.set_properties({'title':'Preserved Petals provisional business model','subject':'Owner-review assumptions and unit economics','author':'Preserved Petals'})
title=wb.add_format({'bold':True,'font_size':18,'font_color':'#344C3C'})
head=wb.add_format({'bold':True,'bg_color':'#344C3C','font_color':'white','text_wrap':True,'border':1})
note=wb.add_format({'text_wrap':True,'font_color':'#59684F','valign':'top'})
inp=wb.add_format({'font_color':'#175CA6','bg_color':'#EDF4FC','num_format':'0.00'})
inp_money=wb.add_format({'font_color':'#175CA6','bg_color':'#EDF4FC','num_format':'₹#,##0.00'})
inp_pct=wb.add_format({'font_color':'#175CA6','bg_color':'#EDF4FC','num_format':'0.0%'})
currency=wb.add_format({'num_format':'₹#,##0.00'})
pct=wb.add_format({'num_format':'0.0%'})
num=wb.add_format({'num_format':'0.00'})
bad=wb.add_format({'bg_color':'#FCE6E5','font_color':'#9C2424'})
good=wb.add_format({'bg_color':'#E9F3E7','font_color':'#245C35'})
def setup(name,width=18):
 s=wb.add_worksheet(name);s.set_column(0,0,30);s.set_column(1,15,width);s.freeze_panes(4,1);s.set_landscape();s.fit_to_pages(1,1);s.set_paper(9);return s
readme=setup('Readme');readme.set_column('A:H',18);readme.merge_range('A1:H2','Preserved Petals — financial planning model',title)
instructions=[
 'PROVISIONAL ASSUMPTIONS ONLY. Actual costs, sales volume, operating city and maker capacity have not been supplied.',
 'Blue cells are editable assumptions. Black formula cells calculate results. Values and formulas are cached for spreadsheet preview; Excel will recalculate on open.',
 'Unit Economics is per bundle/piece/gift unit. Corporate quantities are gift units, not separate buyers or corporate orders.',
 'Maker labour is included at an assumed hourly rate. Do not count the same labour again as fixed salary. Add uncosted sales/admin work if relevant.',
 'The 2% collection-cost reserve is hypothetical. It is not a statement that UPI transfers charge 2%. Tax, finance and capex are excluded.',
 'Scenario capacity warnings are important. The stretch scenario cannot be delivered with the assumed current capacity.',
 'Quote Calculator allocates one-time setup, shipping and acquisition across the batch. Its default is a corporate example; change all inputs for each real order.',
 'Order Ledger is a blank operational template, not customer data or an accounting system.',
 'Current website says balance on delivery. Any proposal to collect before dispatch requires an owner decision and a consistent policy/site update.',
 'No orders, messages, payments, ads or policy changes have been made by creating this workbook.'
]
for i,t in enumerate(instructions,4):readme.merge_range(i,0,i,7,t,note);readme.set_row(i,42)
inputs=setup('Inputs');inputs.merge_range('A1:E2','Editable planning assumptions',title);inputs.write_row('A4',['Input','Value','Basis'],head);inputs.set_column('C:C',75)
input_rows=[('Maker hourly cost',180,'Hypothesis, not a wage benchmark.'),('Collection-cost reserve',.02,'Contingency, not a quoted UPI/payment rate.'),('Material wastage rate',.05,'Hypothesis; replace with actual rejection/wastage.'),('Current productive maker hours/month',80,'Active making capacity, not total working or curing hours.'),('Monthly fixed cost',15000,'Illustration excluding maker labour already charged per unit.'),('Trial corporate MOQ',25,'Proposed test, not an existing commitment.'),('Illustrative booking deposit',.5,'Owner decision required; should cover committed non-recoverable costs.'),('Target contribution margin',.3,'Before fixed overhead, tax and capital costs.')]
for row,(label,value,basis) in enumerate(input_rows,4):
 inputs.write(row,0,label);inputs.write_number(row,1,value,inp_pct if row in [5,6,10,11] else inp_money if row in [4,8] else inp);inputs.write(row,2,basis,note)
 inputs.write_comment(row,1,'Planning assumption. Replace with verified business data.')
inputs.data_validation('B5',{'validate':'decimal','criteria':'>=','value':0})
inputs.data_validation('B6',{'validate':'decimal','criteria':'between','minimum':0,'maximum':.2})
inputs.data_validation('B7',{'validate':'decimal','criteria':'between','minimum':0,'maximum':1})
inputs.data_validation('B8:B10',{'validate':'decimal','criteria':'>','value':0})
inputs.data_validation('B11',{'validate':'decimal','criteria':'between','minimum':0,'maximum':1})
inputs.data_validation('B12',{'validate':'decimal','criteria':'between','minimum':0,'maximum':.75})
# Inputs Excel references: B5 hourly, B6 fees, B7 waste, B8 hours, B9 fixed, B10 MOQ, B11 deposit, B12 target.
u=setup('Unit Economics',17);u.merge_range('A1:N2','Contribution per bundle / piece / gift unit',title)
u.write_row('A4',['Lane','Selling price','Materials','Maker hours','Maker labour','Packaging','Collection reserve','Wastage allowance','Shipping subsidy','Acquisition allocation','Variable cost','Contribution','Margin','Contribution / hour'],head);u.set_row(3,44)
for row,x in enumerate(LANES,4):
 e=row+1;u.write(row,0,x['name']);u.write_number(row,1,x['price'],inp_money);u.write_number(row,2,x['materials'],inp_money);u.write_number(row,3,x['hours'],inp);u.write_formula(row,4,f'=D{e}*Inputs!$B$5',currency,x['labour']);u.write_number(row,5,x['pack'],inp_money);u.write_formula(row,6,f'=B{e}*Inputs!$B$6',currency,x['fees']);u.write_formula(row,7,f'=C{e}*Inputs!$B$7',currency,x['waste']);u.write_number(row,8,x['shipping'],inp_money);u.write_number(row,9,x['acquisition'],inp_money);u.write_formula(row,10,f'=C{e}+E{e}+F{e}+G{e}+H{e}+I{e}+J{e}',currency,x['cost']);u.write_formula(row,11,f'=B{e}-K{e}',currency,x['contribution']);u.write_formula(row,12,f'=IFERROR(L{e}/B{e},0)',pct,x['margin']);u.write_formula(row,13,f'=IFERROR(L{e}/D{e},0)',currency,x['contribution']/x['hours'])
u.merge_range('A10:N12','Corporate unit costs assume a repeatable design. New sample/design setup is priced separately or allocated in Quote Calculator. Acquisition is allocated per unit; 40 gifts at ₹20/unit implies ₹800 per batch. Individual-gift shipping is assumed customer-paid.',note)
u.conditional_format('L5:M7',{'type':'cell','criteria':'<','value':0,'format':bad})
s=setup('Monthly Scenarios',18);s.merge_range('A1:M2','Demand, contribution and capacity scenarios',title);s.write_row('A4',['Scenario','Bundles','Premium pieces','Corporate units','Maker capacity h','Fixed cost','Revenue','Contribution','Maker hours','Capacity used','Operating surplus','Capacity check','Mix break-even revenue'],head);s.set_row(3,45)
for row,x in enumerate(scenarios,4):
 e=row+1;s.write(row,0,x['name']);s.write_row(row,1,x['quantities'],inp)
 if row<7:
  s.write_formula(row,4,'=Inputs!$B$8',num,x['capacity']);s.write_formula(row,5,'=Inputs!$B$9',currency,x['fixed'])
 else:
  s.write_number(row,4,x['capacity'],inp);s.write_number(row,5,x['fixed'],inp_money)
 s.write_formula(row,6,f'=B{e}*\'Unit Economics\'!B5+C{e}*\'Unit Economics\'!B6+D{e}*\'Unit Economics\'!B7',currency,x['revenue'])
 s.write_formula(row,7,f'=B{e}*\'Unit Economics\'!L5+C{e}*\'Unit Economics\'!L6+D{e}*\'Unit Economics\'!L7',currency,x['contribution'])
 s.write_formula(row,8,f'=B{e}*\'Unit Economics\'!D5+C{e}*\'Unit Economics\'!D6+D{e}*\'Unit Economics\'!D7',num,x['hours'])
 s.write_formula(row,9,f'=IFERROR(I{e}/E{e},0)',pct,x['hours']/x['capacity']);s.write_formula(row,10,f'=H{e}-F{e}',currency,x['profit']);s.write_formula(row,11,f'=IF(I{e}<=E{e},"Within capacity","OVER CAPACITY")',None,'Within capacity' if x['feasible'] else 'OVER CAPACITY');s.write_formula(row,12,f'=IFERROR(F{e}/(H{e}/G{e}),0)',currency,x['breakeven'])
s.conditional_format('L5:L8',{'type':'text','criteria':'containing','value':'OVER CAPACITY','format':bad});s.conditional_format('K5:K8',{'type':'cell','criteria':'<','value':0,'format':bad});s.merge_range('A11:M13','Operating surplus is after modelled direct maker labour and fixed cost but before tax, finance and capex. The stretch case is not executable at current capacity. These are monthly illustrations, not forecasts. Corporate gift units are not customer-order counts.',note)
q=setup('Quote Calculator');q.set_column('A:A',43);q.set_column('B:B',24);q.set_column('C:C',68);q.merge_range('A1:D2','Costed quote — corporate batch example',title);q.write_row('A4',['Input','Value','Notes'],head)
quote_inputs=[('Quantity',40,'Gift units; not customer count.'),('Materials per unit',160,'Replace with actual.'),('Maker hours per unit',.6,'Active labour time.'),('Packaging per unit',70,'Include individual gift wrap/box.'),('One-time design/sample/setup',1200,'Paid work or cost to allocate.'),('Shipping for batch',600,'Replace with actual destination/service quote.'),('Acquisition cost for batch',800,'Owner time/partner allocation if relevant.'),('Candidate selling price/unit',650,'Planning test, not a published price.')]
for row,(label,val,n) in enumerate(quote_inputs,4):q.write(row,0,label);q.write_number(row,1,val,inp if row in [4,6] else inp_money);q.write(row,2,n,note)
basecost=160+.6*180+70+160*.05+(1200+600+800)/40;pricefloor=basecost/(1-.02-.30);quote_total=40*650;quote_contribution=(650-basecost-650*.02)*40;committed=40*(160+70)+1200+600
quote_results=[
 ('Cost/unit before collection reserve','=B6+B7*Inputs!$B$5+B8+B6*Inputs!$B$7+(B9+B10+B11)/B5',basecost),
 ('Minimum price for target margin','=IFERROR(B16/(1-Inputs!$B$6-Inputs!$B$12),0)',pricefloor),
 ('Candidate quote total','=B5*B12',quote_total),
 ('Contribution at candidate price','=(B12-B16-B12*Inputs!$B$6)*B5',quote_contribution),
 ('Candidate contribution margin','=IFERROR(B19/B18,0)',quote_contribution/quote_total),
 ('Illustrative deposit','=B18*Inputs!$B$11',quote_total*.5),
 ('Material/pack/setup/shipping commitment','=B5*(B6+B8)+B9+B10',committed),
 ('Advance coverage check','=IF(B21>=B22,"Covers these commitments","Increase advance / reduce commitments")','Covers these commitments'),
 ('Trial MOQ check','=IF(B5>=Inputs!$B$10,"Meets trial MOQ","Below trial MOQ — review setup recovery")','Meets trial MOQ')
]
for row,(label,formula,cached) in enumerate(quote_results,15):q.write(row,0,label);q.write_formula(row,1,formula,pct if row==19 else None if row==22 else currency,cached)
q.data_validation('B5',{'validate':'integer','criteria':'between','minimum':1,'maximum':10000})
q.data_validation('B6:B12',{'validate':'decimal','criteria':'>=','value':0})
q.data_validation('B12',{'validate':'decimal','criteria':'>','value':0})
q.merge_range('A26:D29','Advance coverage is a limited check of listed material/pack/setup/shipping commitments. It is not a full cash-flow model and excludes other payment timing. Confirm all inputs and written terms before quoting. Current website says balance on delivery; before-dispatch collection would be a proposed policy change.',note)
ledger=setup('Order Ledger');headers=['Order ID','Enquiry date','Source','Segment','Product/brief','Buyer reference','Quantity','Quote total','Deposit received','Balance due','Needed by','Promised date','Status','Maker hours','Actual variable cost','Delivered date']
ledger.write_row('A4',headers,head);ledger.set_row(3,42);ledger.autofilter('A4:P54');ledger.freeze_panes(4,0)
for row in range(4,54):ledger.write_formula(row,9,f'=IF(H{row+1}="","",H{row+1}-I{row+1})',currency,'')
ledger.data_validation('M5:M54',{'validate':'list','source':['New enquiry','Awaiting details','Quoted','Approved/deposit due','Booked','In production','Quality check','Balance due','Dispatched','Delivered','Closed/issue']})
sources=setup('Sources');sources.set_column('A:A',10);sources.set_column('B:B',48);sources.set_column('C:C',78);sources.set_column('D:D',90);sources.write_row('A4',['ID','Source','URL','Evidence'],head)
for row,rec in enumerate(SOURCES,4):sources.write(row,0,rec[0]);sources.write(row,1,rec[1]);sources.write_url(row,2,rec[2]);sources.write(row,3,rec[3],note);sources.set_row(row,45)
wb.close()
print(json.dumps({'sections':len(sections),'sources':len(SOURCES),'lanes':LANES,'scenarios':scenarios,'excel':str(ROOT/'preserved-petals-financial-model.xlsx')},indent=2))
