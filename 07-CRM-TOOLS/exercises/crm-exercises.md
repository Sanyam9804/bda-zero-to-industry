# CRM Practice Exercises (no paid plan needed)
Datasets: `../datasets/crm_leads_50.csv`, `crm_deals_60.csv`, `crm_customers_40.csv`. All data fictional.
1. **Import:** import `crm_leads_50.csv`; map 13 columns. Expected: 50 records. (Key: datasets/ANSWER_KEY.md)
2. **Dedupe:** confirm zero duplicate emails. Add one duplicate on purpose and see how your CRM treats it.
3. **Qualify:** for leads with Status Qualified, Demo Done, Proposal Sent, Negotiation, create a deal; amount = Expected Deal Value.
4. **Stages:** create stages New→Won/Lost; move five deals forward and log a call note on each.
5. **Follow-ups:** create tasks from the Next Follow-up column; build a "my overdue tasks" view using today's real date (counts will differ from the key).
6. **Reports:** (a) leads by source, (b) deals by stage with total value, (c) won vs lost, (d) activities by owner.
7. **Hygiene audit:** find leads missing phone, duplicate companies, deals with no next task; fix and document.
8. **Customer view:** import `crm_customers_40.csv`; create a "renewals in next 60 days" view.
9. **Write-up:** one page: what the data shows and three actions.
Scoring (100): import 15, dedupe 10, deals 15, stages/notes 15, tasks 15, reports 20, hygiene 10.
