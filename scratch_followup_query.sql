WITH input_ids AS (
    SELECT TRIM(x)::uuid AS patient_id
    FROM regexp_split_to_table($$
02a2efd5-2841-434f-95ee-887f96287561
fdcd4cf4-25e5-490e-9e7c-6cd2d54d1d89

$$, E'\\s+') AS x
    WHERE TRIM(x) <> ''
),
ch_latest AS (
    SELECT DISTINCT ON (ch.patient_id)
        ch.patient_id,
        ch.remarks,
        ch.created_at,
        va.action_type
    FROM public.call_history ch
    JOIN LATERAL (
        SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
    ) sa ON ch.meta_data ? 'selected_actions'
    JOIN public.visits_actions va ON va.id::text = sa.action_id
    WHERE ch.patient_id IN (SELECT patient_id FROM input_ids)
      AND va.action_type = 'follow_up'
    ORDER BY ch.patient_id, ch.created_at DESC
)
SELECT
    i.patient_id,
    p.client_uhid,
    p.name,
    p.phone,
    pv_latest.doctor_name,
    pv_latest.department,
    ch_latest.action_type,
    ch_latest.remarks
FROM input_ids i
LEFT JOIN public.patients p
    ON p.id = i.patient_id
LEFT JOIN LATERAL (
    SELECT pv.doctor_name, pv.department
    FROM public.patient_visits pv
    WHERE pv.patient_id = i.patient_id
    ORDER BY pv.created_at DESC
    LIMIT 1
) pv_latest ON TRUE
LEFT JOIN ch_latest ON ch_latest.patient_id = i.patient_id
ORDER BY i.patient_id;
