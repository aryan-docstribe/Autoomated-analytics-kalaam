# Patient Engagement (Short Notes)

## 1) Headline metrics ka source
Patient Engagement sheet ke top 3 numbers isi exact SQL logic se aate hain:

```sql
SELECT
    COUNT(DISTINCT patient_id) AS patients_outreached,
    COUNT(DISTINCT CASE WHEN call_status = 'connected' THEN patient_id END) AS connected,
    COUNT(DISTINCT CASE WHEN call_reason = 'visited' THEN patient_id END) AS completed,
    COUNT(DISTINCT CASE WHEN call_reason = 'booking' THEN patient_id END) AS bookings
FROM call_history ch
WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN start_date AND end_date;
```

## 2) Sheet me kya show hota hai
- `Unique Patient Outreach` = `patients_outreached`
- `Total Patient Educated (Connected)` = `connected`
- `Not Connected` = `patients_outreached - connected`

`Total Opportunities` row hata diya gaya hai.

## 3) Actionable section ka logic (same as current script)
- `call_history.meta_data.selected_actions` se action IDs nikali jati hain.
- In IDs ko `visits_actions.id` se map kiya jata hai.
- Jo `visits_actions.action_type` milta hai us actionable bucket me patient count hota hai.
- `Unique Patients Outreached by Actionable` = us actionable me unique `patient_id`
- `Unique Patients Educated (Connected)` = us actionable me unique `patient_id` jahan `call_status = connected`
- `Not Connected` = outreach - connected
- Connected breakup:
  - `Completed` = `workflow_status = visited`
  - `Bookings` = `workflow_status = booking`
  - `Follow Up` = `workflow_status = follow_up`
  - `Not Interested` = `workflow_status = not_interested` (or secondary status not_interested)
- `Care Impact Rate` = `(Completed + Bookings) / Connected`
- `Total Pending Opportunities` pending rules se calculate hota hai.

## 4) Kaunsi sheets pe apply hota hai
- `Patient Engagement`
- `Patient Engagement Combined`
- `Patient Engagement ARF`
