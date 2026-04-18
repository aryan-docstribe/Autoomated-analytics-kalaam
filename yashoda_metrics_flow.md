# Yashoda Performance Script — Metric Flow Documentation

Ye file batati hai ki `yashoda_performance.py` ke har metric ka data **konsi table se aata hai**, **kaise process hota hai**, aur **final report me kaise dikhta hai**.

---

## 🔹 Stage 1 — Raw Data Pull

### A. Prescriptions Data (`df`)

**Source Tables:**
| Table | Purpose |
|---|---|
| `public.prescriptions` (p) | Main prescription records |
| `public.patient_visits` (pv) | Visit linked to prescription |
| `public.patients` (pt) | `is_active` flag check |
| `public.users` (u) | Uploader ka first_name |
| `public.centers` (c) | Center info |
| `public.hospitals` (h) | Hospital info |

**Joins:**
```
prescriptions p
  ← patient_visits pv    ON p.id = pv.prescription_id
  ← patients pt          ON pv.patient_id = pt.id
  ← users u              ON p.uploaded_by = u.id
  ← centers c            ON p.center_id = c.id
  ← hospitals h          ON c.hospital_id = h.id
```

**Filter (SQL level):**
- `created_at` (IST) between `START_DATE` and `end_date`

**Filter (Pandas level):**
- `is_active = TRUE`
- `status = 'COMPLETED'`
- Uploader `'Bhusha'` excluded
- Dedupe: per (`visit_date`, `visit_patient_id`) keep **last** entry

---

### B. Visits Actions (`df_actions`)

**Source Table:** `public.visits_actions`

**Filter:**
- `action_type IN ('radiology_test', 'lab_test')`
- `visit_id` must be in `df["visit_id"]`
- `workflow_status != 'not_advised'`

---

### C. Call History (`df_call_history`)

**Source Tables:**
| Table | Purpose |
|---|---|
| `public.call_history` (ch) | Call records |
| `public.users` (u) | Caller first_name |
| `public.patients` (p) | Patient → center linkage |
| `public.centers` (ct) | Center name |
| `public.visits_actions` (va) | Linked action via `meta_data.selected_actions` |

**Join Trick:** `meta_data->'selected_actions'` (jsonb array) ko `LATERAL jsonb_array_elements_text` se expand karke `visits_actions.id` se join karte hain.

**Filter:** `created_at` (IST) date in range.

---

## 🔹 Stage 2 — Doctor Mapping

Uploader `first_name` → Doctor name mapping (hardcoded):

| Uploader (users.first_name) | Doctor Name |
|---|---|
| Priyanka | Dr. Somnath Gupta |
| Suganthi | Dr. Dilip Nandamuri |
| Phani | Dr. Dilip Singaraju |
| Pooja | Dr. Sudarshan Reddy |
| Bhusha | ❌ Excluded |

---

## 🔹 Stage 3 — `final_status` Derivation (per action)

Default: `final_status = workflow_status`. Phir override rules:

| workflow_status | Logic | final_status |
|---|---|---|
| `visited` | `call_history.selected_action = action.id` par **latest `first_name`** dekho. Agar `{Sravan, Poornima, Mounica, Chary}` me hai | **Level-2 Billed** |
| `visited` | Warna (koi aur caller) | **Level-1 Billed** |
| `visited` (action match nahi mila) | Fallback: `call_history.patient_id = action.patient_id` ka latest `first_name` lo → same Level-1/2 check | Level-1 / Level-2 Billed |
| `follow_up` ya `booking` | `follow_up_date > today` | **Future Bookings and Follow Ups** |
| `follow_up` ya `booking` | `follow_up_date <= today` ya `NULL` | **Pending Bookings and Follow Ups** |
| `not_interested` | — | **Not Interested** |
| `new` | — | **Not Worked** |

---

## 🔹 Stage 4 — Metric-by-Metric Flow

| Metric (Column) | Source | Calculation | Shown In |
|---|---|---|---|
| **Doctor Name** | `users.first_name` → mapping | Hardcoded dict mapping | Both sheets |
| **Prescriptions Count** | `prescriptions` (after filter + dedupe) | `df.groupby('doctor_name')['prescription_id'].count()` | Both sheets |
| **Total Investigations Advised** | `visits_actions` | `df_actions.groupby('doctor_name').size()` | Both sheets |
| **Level-1 Billed** | `visits_actions` + `call_history` | workflow_status=`visited` AND caller ∉ Level-2 set | Both sheets |
| **Level-2 Billed** | `visits_actions` + `call_history` | workflow_status=`visited` AND caller ∈ {Sravan, Poornima, Mounica, Chary} | Both sheets |
| **Future Bookings and Follow Ups** | `visits_actions` | workflow_status ∈ {follow_up, booking} AND follow_up_date > today | Both sheets |
| **Pending Bookings and Follow Ups** | `visits_actions` | workflow_status ∈ {follow_up, booking} AND follow_up_date ≤ today / NULL | Overall sheet only |
| **Not Interested** | `visits_actions` | workflow_status = `not_interested` | Both sheets |
| **Not Worked** | `visits_actions` | workflow_status = `new` | Both sheets |
| **Follow Ups Billed Today** | `call_history` + `visits_actions` | call_reason=`visited` AND ch.created_at = today AND va.created_at ≠ today | Daily sheet only |
| **Prescriptions w/o investigations** | `prescriptions` | Rx jinka `visit_id` `df_actions` me nahi hai | Both sheets |

---

## 🔹 Stage 5 — Report Construction

### Daily Report (aaj ka data)
- Filter: `df.visit_date == today_ist`
- Actions: `df_actions[visit_id in df_today]`
- Extra column: **Follow Ups Billed Today**

### Overall Report (START_DATE → today, cumulative)
- Full `df` + full `df_actions`
- Extra column: **Pending Bookings and Follow Ups**

**Doctor sort order** (both sheets):
1. Dr. Somnath Gupta
2. Dr. Dilip Nandamuri
3. Dr. Dilip Singaraju
4. Dr. Sudarshan Reddy

Grand Total row at bottom (light blue fill).

---

## 🔹 Stage 6 — Excel Output

**File:** `Diagnostic_Report_YYYY_MM_DD.xlsx`

**Sheets:**
1. **Daily Report** — Title: `Diagnostic Report - {today_date}`
2. **Overall Report** — Title: `Diagnostic Report - {start_date} to {today_date}`

**Styling:**
- Title row: Teal (`#1B6B8A`) background, white bold text, size 18
- Header row: Bold, centered, border
- Data rows: Centered, border, Aptos Narrow font
- Grand Total row: Light blue (`#D9E8F5`) fill, bold
- Doctor Name column: auto-fit; others: width 16

---

## 🔹 Data Flow Diagram (Text)

```
prescriptions ──┐
patient_visits ─┤
patients ───────┼──► df (filtered + deduped + doctor mapped)
users ──────────┤         │
centers ────────┤         │
hospitals ──────┘         ▼
                      visit_ids
                          │
                          ▼
                   visits_actions ──► df_actions (lab/radiology, advised)
                          │                  │
                          │                  ├─ final_status logic
                          ▼                  │
                    call_history ────────────┘
                   (Level-1/2 marker + Follow Ups Billed Today)
                          │
                          ▼
                 ┌────────────────┐
                 │ Doctor-wise    │
                 │ Pivot + Rollup │
                 └───────┬────────┘
                         │
                  ┌──────┴──────┐
                  ▼             ▼
             Daily Sheet   Overall Sheet
                  │             │
                  └─────┬───────┘
                        ▼
                  Excel (xlsx)
```

---

## 🔹 Key Configurations

| Variable | Location | Purpose |
|---|---|---|
| `START_DATE` | Line 15 | Overall report start (IST) |
| `end_date` | Line 28 | User input ya today |
| `doctor_mapping` | Line 104 | Uploader → Doctor |
| `level2_names` | Line 254 | Level-2 caller set |
| `DOCTOR_ORDER` | Line 335 | Sort order |
| `output_dir` | Line 460 | Excel save path |
