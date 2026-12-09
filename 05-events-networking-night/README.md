# "Connect Berlin": Networking Night for International Students x Startups – Full Event Plan & Evaluation

**Area:** Events & community management · **Tools:** Excel, Python (pandas); Luma (registration) and Google Forms (survey) planned for the real event · **Data:** the plan is complete; registration and survey results are simulated for practice

## Why this event
As an international student in Germany, I know how hard it is to get a first working-student job without German contacts. Meanwhile, Berlin startups need English-speaking talent but rarely meet students outside job portals.
**Connect Berlin** brings 100 students and 20 startups together for one evening, with a format built for real conversations.

| | |
|---|---|
| **When / where** | Thursday 22 April 2027, 18:00–21:30, coworking event space in Kreuzberg (capacity 150) |
| **Format** | Welcome → 3 lightning talks → startup speed-meeting (6-minute rounds) → open networking with food |
| **KPIs** | ≥110 attendees · show-up rate ≥70% · NPS ≥ +40 · ≥8 sponsors/partners · budget break-even · ≥30 interviews reported after 4 weeks |

## Deliverables
[`event_plan.xlsx`](event_plan.xlsx), a complete planning workbook:

| Sheet | Content |
|---|---|
| Overview | Goals, audience, format, KPIs, team |
| Project plan | 14 tasks over 14 weeks as a Gantt chart, with workstreams and owners |
| Budget | Income (sponsors, tickets, university) and 10 cost lines with live formulas: result, cost per attendee, break-even ticket number |
| Run sheet | Event day from 14:00 setup to teardown, with times, owners and equipment |
| Risk register | 9 risks scored likelihood × impact, colour-coded, with mitigations (no-shows, capacity, GDPR…) |
| Sponsor packages | Gold €1,000 / Silver €400 / in-kind partner, with benefits and target sponsors |
| Registration funnel | Weekly page views → registrations → check-ins |

[`feedback_survey_analysis.xlsx`](feedback_survey_analysis.xlsx): post-event survey with NPS, satisfaction per element, comment themes and raw responses.
[`build_event.py`](build_event.py) generates both workbooks and the charts.

## Key planning decisions
- **A small ticket fee (€5–8) instead of free entry.** Free events often lose 40–50% of sign-ups. A small fee plus reminders 7 days, 1 day and 3 hours before targets a show-up rate above 70%.
- **Speed-meeting instead of a panel.** Every student talks to several startups in a structured way, which matters most for shy or new-to-Germany guests.
- **Coloured badges** (student / startup) and "ask me about jobs" badges for recruiters lower the barrier to start conversations.
- **GDPR built in:** consent checkbox at registration, a "no photo" lanyard option, and the guest list deleted after 6 months.

**Budget overview:** income €4,950 (sponsors €3,600, tickets €600, university €750) against costs €4,915. Result: **+€35, break-even**. Cost per attendee: €41.

## Evaluation (simulated results)
| KPI | Target | Result | |
|---|---|---|---|
| Registrations → check-ins | ≥110 attendees | 153 → **113** | 🟢 |
| Show-up rate | ≥70% | 74% | 🟢 |
| NPS | ≥ +40 | **+27** (45% promoters, 19% detractors) | 🔴 |
| Guests with a job/interview contact | – | 64% | 🟢 |
| Survey response rate | – | 57% (64 responses) | |

![Satisfaction](charts/1_satisfaction.png)
![NPS](charts/3_nps.png)
![Comment themes](charts/2_comment_themes.png)

**What the data says**
- The **core format works:** speed-meeting (4.3/5) and check-in (4.5/5) score highest, and the top comments are "great format, please repeat" and "met a startup I will apply to".
- **NPS missed the target** because of food (3.6/5), too little open networking time (3.7/5) and talks that ran long (3.9/5).
- The most common wish is **"more time per startup"**.

**Changes for the next edition**
1. Cut the talks from 3 to 2, so open networking gets 20 more minutes.
2. Extend speed-meeting rounds to 8 minutes, with fewer rotations.
3. Use a caterer with more vegan options and a dedicated food station, so it doesn't crowd the networking area.
4. Add a "CV check corner" with volunteers from university career services.
5. Send a 4-week follow-up survey to measure the real outcome: interviews and jobs.

## What I learned
I learned that a good event is planned around what the guests really need. For international students like me, that means real conversations with startups, so I chose speed-meetings instead of a long panel. Small details also matter a lot: a small ticket fee helps against no-shows, and GDPR for photos and guest lists has to be planned early. This reminded me of leading the NSS camp for almost 100 students in India. Next time I would keep fewer talks and give people more time to network.

Built with help from Claude (AI assistant) for structure and code; event concept and decisions reviewed and explained by me.
