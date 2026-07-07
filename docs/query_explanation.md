# Query Explanation Document
### Charon Queries — Simple Language Mein

---

## Pehle Samjho: Database ki 3 Main Tables

```
┌─────────────────────────────────────────────────────────────────┐
│  TABLE 1: patient_visits                                        │
│  → Ek patient ki ek hospital visit ka record                    │
│  → visit_date = Patient physically hospital KAB aaya            │
├─────────────────────────────────────────────────────────────────┤
│  TABLE 2: visits_actions                                        │
│  → Doctor ne us visit mein KYA advise kiya                      │
│    (ip_admission, radiology, lab test, etc.)                    │
│  → workflow_status = Agent ne call karke KYA status diya        │
│  → created_at = Agent ne system mein KAB save kiya             │
├─────────────────────────────────────────────────────────────────┤
│  TABLE 3: patients                                              │
│  → Patient ka master record (naam, phone, clinical info)        │
└─────────────────────────────────────────────────────────────────┘
```

### Sabse Zaroori Baat — visits_actions Mein 4 Dates Hain

| Column | Matlab | Kab Set Hota Hai |
|--------|--------|-----------------|
| `pv.visit_date` | Patient hospital **physically kab aaya** | Visit ke time |
| `va.created_at` | Task system mein **pehli baar kab create hua** | Prescription scan hua ya doctor ne advise add kiya — **sirf ek baar** |
| `va.updated_at` | Task **kab last update hua** | Har baar koi bhi field change ho |
| `va.status_action_date` | `workflow_status` **specifically kab change hua** | Jab agent ne status set kiya ✅ |
| `va.agent_worked_at` | **Agent ne kab action liya** | Jab agent ne call karke kuch mark kiya ✅ |

> ⚠️ **Common Confusion:**
> `created_at` ≠ "Agent ne kab mark kiya"
> `created_at` = "Task system mein kab bana" (mostly prescription upload time)
>
> **Agent ne kab mark kiya** = `status_action_date` ya `agent_worked_at` use karo

> **Example:** Patient 10 May ko aaya. Agent ne 20 June ko call kiya aur "visited" mark kiya.
> - `visit_date` = 10 May (hospital visit)
> - `created_at` = 10 May (task bhi tab bana jab visit hua)
> - `status_action_date` = 20 June ← **Yeh hai "agent ne kab mark kiya"**
> - `agent_worked_at` = 20 June ← **Yeh bhi same**

---

## Status Logic (Sabhi Queries Mein Same)

Jab agent call karta hai, woh ek status set karta hai. Yeh status `workflow_status` column mein store hoti hai:

```
visited               → Patient visit/admit ho gaya ✅
booking               → Booking confirm ho gayi
cost_help             → Patient ko cost mein help chahiye
insurance_loan_pending → Insurance/loan process chal raha hai
waiting_for_doctor_reports → Doctor reports ka wait hai
fitness_awaited        → Fitness clearance chahiye
on_medications         → Medications chal rahi hain
second_opinion         → Patient second opinion le raha hai
follow_up              → Follow-up pending hai
not_interested         → Patient interested nahi ❌
not_connected          → Call nahi laga (couldnt_reach)
pending                → Kuch nahi hua abhi
```

### Priority Kyon Hai?

Ek patient/visit ke liye multiple actions ho sakte hain.
Priority decide karta hai ki **sabse important/latest status** kaun si leni hai:

```
visited = 1 (sabse important)
booking = 2
...
not_connected = 11
pending = 12 (sabse last)
```

`DISTINCT ON` + `ORDER BY priority` → sirf best status wali row rakhta hai.

---

## Patient-Level vs Visit-Level Dedup

```
┌──────────────────────────────────────────────────────────────┐
│  PATIENT-LEVEL (ip_admission, obstetrics)                    │
│                                                              │
│  Patient A → Visit 1 mein ip_admission advise hua            │
│  Patient A → Visit 2 mein bhi ip_admission advise hua        │
│  Patient A → Visit 3 mein bhi ip_admission advise hua        │
│                                                              │
│  Result → SIRF 1 ROW (best status wali)                     │
│  Kyon? → Admission patient ka hota hai, visit ka nahi        │
└──────────────────────────────────────────────────────────────┘

┌──────────────────────────────────────────────────────────────┐
│  VISIT-LEVEL (radiology, lab, followup, referral, etc.)      │
│                                                              │
│  Patient A → Visit 1 mein radiology advise hua               │
│  Patient A → Visit 2 mein radiology advise hua               │
│                                                              │
│  Result → 2 ROWS (har visit ki alag row)                    │
│  Kyon? → Har visit mein alag test ho sakta hai               │
└──────────────────────────────────────────────────────────────┘
```

---

---

# QUERY 1 — Call Task Level

## Ek Line Mein
> "Ek time window mein agent ne jo bhi actions save kiye, woh sab do — visit kab hua matter nahi, **action kab save hua** matter karta hai."

## Filter
```sql
va.created_at >= '2025-12-11'  -- Yeh date change hoti rehti hai
va.created_at <  '2026-03-08'
```

## Kya Nikalta Hai
- Woh saari tasks jo **agent ne is period mein mark kiye**
- `ip_admission` + `obstetrics` → Patient-level dedup
- Baaki sab → Visit-level dedup

## Special Feature
`source` column bhi aata hai → Pata chalta hai task kahan se aaya (manually created, system generated, etc.)

## Real Example
```
Patient Ramu → May mein aaya hospital
Task bhi May mein bana (prescription scan hua)
Agent ne December mein call kiya → "booking" mark kiya

→ created_at       = May (task kab bana)       ← Query 1 is pe filter karta hai
→ status_action_date = December (kab mark kiya) ← Yeh "agent ne kab kaam kiya" hai
→ visit_date       = May (kab aaya)
```

> ⚠️ **Important:** Query 1 `created_at` pe filter karta hai — matlab yeh actually
> "task kab create hua" pe based hai, "agent ne kab mark kiya" pe nahi.
> Agar "agent ne kab mark kiya" dekhna ho toh `status_action_date` use karo.

## Use Case
**"December se March ke beech kitne tasks create hue (system mein aaye)?"**
*(Agent ke kaam ki date dekhni ho toh `status_action_date` filter use karo)*

---

---

# QUERY 2 — Opportunities Captured

## Ek Line Mein
> "Ek time window mein jo patients **physically hospital aaye**, unke saare tasks nikalo — chahe agent ne baad mein kabhi bhi mark kiya ho."

## Filter
```sql
pv.visit_date >= '2026-01-12'  -- Patient hospital kab aaya
pv.visit_date <  '2026-02-26'
```

## Kya Nikalta Hai
- Woh saari opportunities jo **January–February mein aane wale patients** pe thi
- **Sab kuch visit-level dedup** (ip_admission bhi visit-level treat hota hai yahan)

## Real Example
```
Patient Ramu → 15 Jan ko aaya hospital
Doctor ne ip_admission advise kiya
Agent ne 20 March ko call kiya → "visited" mark kiya
→ IS QUERY MEIN AAYEGA (kyunki visit January mein tha)
→ Chahe agent ne March mein mark kiya
```

## Use Case
**"January–February mein kitne patients aaye aur unpe total kitni opportunities thi?"**

---

---

# QUERY 3 — Patient Visit Level

## Ek Line Mein
> Query 2 jaisi hi hai, bas **zyada detail** ke saath — workflow info aur first visit flag bhi milta hai.

## Filter
```sql
pv.visit_date >= '2026-02-12'
pv.visit_date <  '2026-03-23'
```

## Query 2 Se Extra Columns

| Column | Matlab |
|--------|--------|
| `workflow_type` | Kis type ka workflow hai (IP, OPD, etc.) |
| `workflow_id` | Specific workflow ka ID |
| `p.first_visit` | Patient pehli baar aaya tha? (TRUE/FALSE) |

## Real Example
```
Patient Ramu → 1 March ko aaya (pehli baar!)
→ first_visit = TRUE
→ workflow_type = 'ip_recommendation'
→ workflow_id = 'abc-123'
```

## Use Case
**"February–March mein aane wale patients mein kitne first-time patients the? Workflow-wise breakdown chahiye."**

---

---

# QUERY 4 — Opportunities Worked

## Ek Line Mein
> "Ek time window mein aaye patients ki woh opportunities jo **agent ne actually kaam ki** (status change kiya)."

## Filter
```sql
pv.visit_date >= '2026-01-12'
pv.visit_date <  '2026-02-26'
```

## Query 2 Se Difference

> **Structurally abhi same hai Query 2 ke.** 
> Conceptual difference yeh hai:
> - Opportunities Captured = **Total tasks** jo create hue
> - Opportunities Worked = Tasks **jisme agent ne action liya** (status pending se aage gayi)

> Practically differentiate karne ke liye yeh filter add karna chahiye:
> ```sql
> AND t.status != 'pending'   -- Agent ne kuch kiya
> AND t.agent_id IS NOT NULL  -- Kisi agent ko assign tha
> ```

## Use Case
**"January–February mein aane wale patients mein se agent ne actually kitni opportunities pe kaam kiya?"**

---

---

# Charon Queries Ka Side-by-Side Comparison

| Cheez | Query 1 | Query 2 | Query 3 | Query 4 |
|-------|---------|---------|---------|---------|
| **Filter kya hai** | Action save kab hua | Visit kab hua | Visit kab hua | Visit kab hua |
| **Filter column** | `va.created_at` | `pv.visit_date` | `pv.visit_date` | `pv.visit_date` |
| **IP Admission dedup** | Patient-level | Visit-level | Visit-level | Visit-level |
| **Extra columns** | `source` | — | `workflow_type`, `workflow_id`, `first_visit` | — |
| **Main question** | Agent ka kaam | Kitne aaye | Detailed view | Worked on |

---

---

# Tera Use Case — May Mein Aaye, Kab Admit Hue?

## Question
> "May mein kitne patients aaye jo:
> 1. **Same month (May) mein** visit/admit ho gaye
> 2. **Agle month (June) mein** admit hue"

## Problem — Existing Queries Se Seedha Nahi Milta

```
Existing queries ya toh:
- visit_date filter lagate hain (kab aaye)
- ya created_at filter lagate hain (kab mark kiya)

Lekin dono ko COMPARE nahi karte
```

## Solution — Yeh Query Banani Padegi

```sql
WITH may_visits AS (
    -- Step 1: May mein aaye patients ki ip_admission tasks
    SELECT DISTINCT ON (va.patient_id)
        va.patient_id,
        va.visit_id,
        va.workflow_status,
        va.created_at AS status_marked_at,       -- Kab mark kiya
        pv.visit_date AS hospital_visit_date,    -- Kab aaya

        -- IST mein convert
        (pv.visit_date AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')
            AS visit_date_ist,
        (va.created_at AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')
            AS marked_at_ist

    FROM public.visits_actions va
    INNER JOIN public.patient_visits pv ON va.visit_id = pv.id

    WHERE va.action_type = 'ip_admission'
    AND va.workflow_status <> 'not_advised'

    -- May mein aaye patients
    AND pv.visit_date >= (TIMESTAMP '2026-05-01 00:00:00' AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
    AND pv.visit_date <  (TIMESTAMP '2026-06-01 00:00:00' AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')

    ORDER BY va.patient_id, va.created_at DESC
)

SELECT
    patient_id,
    visit_id,
    visit_date_ist,
    marked_at_ist,
    workflow_status,

    -- KEY COLUMN: Kab admit hua?
    CASE
        WHEN workflow_status = 'visited'
             AND EXTRACT(MONTH FROM marked_at_ist) = 5   -- May
        THEN 'May mein admit hua (same month)'

        WHEN workflow_status = 'visited'
             AND EXTRACT(MONTH FROM marked_at_ist) = 6   -- June
        THEN 'June mein admit hua (next month)'

        WHEN workflow_status = 'visited'
        THEN 'Kisi aur month mein admit hua'

        WHEN workflow_status IN ('booking', 'cost_help', 'insurance_loan_pending')
        THEN 'Admit hone ki process mein hai'

        WHEN workflow_status = 'not_interested'
        THEN 'Interested nahi'

        ELSE 'Pending / Follow-up needed'
    END AS admission_timing,

    -- Kitne din baad admit hua?
    CASE
        WHEN workflow_status = 'visited'
        THEN EXTRACT(DAY FROM (marked_at_ist - visit_date_ist))::integer
        ELSE NULL
    END AS days_to_admission

FROM may_visits
ORDER BY visit_date_ist;
```

## Is Query Ka Output

| Patient | Visit Date (IST) | Status Marked (IST) | Admission Timing | Days to Admit |
|---------|-----------------|---------------------|------------------|---------------|
| Patient A | 5 May | 12 May | May mein admit hua | 7 days |
| Patient B | 20 May | 3 June | June mein admit hua | 14 days |
| Patient C | 28 May | — | Pending | NULL |

---

## Summary Count Query

```sql
SELECT
    admission_timing,
    COUNT(*) AS patient_count
FROM (/* upar wali query */) t
GROUP BY admission_timing
ORDER BY patient_count DESC;
```

**Output:**
```
May mein admit hua (same month)    → 45 patients
June mein admit hua (next month)   → 23 patients
Pending / Follow-up needed         → 67 patients
Interested nahi                    → 12 patients
```

---

# Quick Reference Card

```
┌─────────────────────────────────────────────────────────────────┐
│  MUJHE KAUNSI QUERY USE KARNI CHAHIYE?                         │
├─────────────────────────────────────────────────────────────────┤
│                                                                 │
│  "Agent ne is mahine kitna kaam kiya?"                         │
│  → Query 1 (created_at filter)                                 │
│                                                                 │
│  "Is mahine kitne patients aaye aur unpe kya tha?"             │
│  → Query 2 (visit_date filter)                                 │
│                                                                 │
│  "First-time patients kaun the? Workflow breakdown chahiye?"   │
│  → Query 3 (visit_date + extra columns)                        │
│                                                                 │
│  "Agent ne actually kaun si opportunities pe kaam kiya?"       │
│  → Query 4 (visit_date + worked filter)                        │
│                                                                 │
│  "May mein aaye patients mein se kab admit hue?"               │
│  → Upar wali custom query use karo                             │
│                                                                 │
└─────────────────────────────────────────────────────────────────┘
```
