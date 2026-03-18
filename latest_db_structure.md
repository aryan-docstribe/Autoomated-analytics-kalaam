# Latest Database Structure

_Generated on: 2026-02-21 13:13:15_

## Summary
**Total Tables:** 43

### Tables Overview

| Table Name | Column Count |
|:--|--:|
| alembic_version | 1 |
| analytics_daily_summary | 18 |
| analytics_events | 14 |
| appointments | 23 |
| audit_logs | 19 |
| call_derived_analytics | 22 |
| call_history | 13 |
| centers | 13 |
| departments | 6 |
| doctors | 5 |
| escalation_configs | 9 |
| escalation_email_replies | 13 |
| escalation_history | 9 |
| escalation_matrices | 10 |
| escalation_rule_versions | 20 |
| escalation_rules | 29 |
| escalation_run_states | 12 |
| escalations | 53 |
| feature_flags | 13 |
| hospitals | 11 |
| nursing_visit_log | 15 |
| patient_schedules | 26 |
| patient_visits | 16 |
| patients | 43 |
| prescription_files | 23 |
| prescriptions | 23 |
| reminders | 12 |
| roles | 10 |
| schedule_adjustments | 13 |
| schedule_occurrences | 16 |
| scheduler_logs | 33 |
| status_transitions | 12 |
| system_config | 13 |
| system_config_versions | 15 |
| task_snapshots | 8 |
| task_types | 12 |
| user_sessions | 9 |
| users | 20 |
| visits_actions | 30 |
| workflow_buckets | 11 |
| workflow_rules | 12 |
| workflow_statuses | 13 |
| workflows | 13 |

## Detailed Structure

### Table: alembic_version

**Columns:** 1

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| version_num | character varying | NO |  |

---

### Table: analytics_daily_summary

**Columns:** 18

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| center_id | uuid | YES |  |
| user_id | character varying | YES |  |
| date | date | NO |  |
| metric_type | character varying | NO |  |
| total_count | integer | NO |  |
| completed_count | integer | NO |  |
| pending_count | integer | NO |  |
| failed_count | integer | NO |  |
| average_completion_time | integer | YES |  |
| median_completion_time | integer | YES |  |
| min_completion_time | integer | YES |  |
| max_completion_time | integer | YES |  |
| average_quality_score | double precision | YES |  |
| success_rate | double precision | YES |  |
| metrics | jsonb | NO |  |
| id | uuid | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |

---

### Table: analytics_events

**Columns:** 14

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| center_id | uuid | YES |  |
| event_type | character varying | NO |  |
| entity_type | character varying | NO |  |
| entity_id | uuid | NO |  |
| user_id | character varying | YES |  |
| event_data | jsonb | NO |  |
| session_id | character varying | YES |  |
| ip_address | inet | YES |  |
| user_agent | text | YES |  |
| occurred_at | timestamp without time zone | NO |  |
| date_partition | date | NO |  |
| id | uuid | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |

---

### Table: appointments

**Columns:** 23

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| patient_id | uuid | NO |  |
| visit_id | uuid | YES |  |
| doctor_id | uuid | YES |  |
| appointment_date | timestamp with time zone | YES |  |
| created_by_id | character varying | YES |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |
| appointment_code | character varying | YES |  |
| notes | text | YES |  |
| urgency | character varying | YES |  |
| revenue_potential | integer | YES |  |
| workflow_id | uuid | YES |  |
| status | USER-DEFINED | YES |  |
| rescheduled_from_id | uuid | YES |  |
| reschedule_count | integer | NO |  |
| completed_at | timestamp with time zone | YES |  |
| completed_by_id | character varying | YES |  |
| cancelled_at | timestamp with time zone | YES |  |
| cancelled_by_id | character varying | YES |  |
| cancellation_reason | text | YES |  |
| no_show_at | timestamp with time zone | YES |  |
| marked_by_id | character varying | YES |  |

---

### Table: audit_logs

**Columns:** 19

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| center_id | uuid | YES |  |
| action | character varying | NO |  |
| entity_type | character varying | NO |  |
| entity_id | uuid | YES |  |
| user_id | character varying | YES |  |
| user_email | character varying | YES |  |
| old_values | jsonb | NO |  |
| new_values | jsonb | NO |  |
| changes | jsonb | NO |  |
| ip_address | character varying | YES |  |
| user_agent | text | YES |  |
| request_id | character varying | YES |  |
| description | text | YES |  |
| data | jsonb | NO |  |
| status | character varying | NO |  |
| error_message | text | YES |  |
| id | uuid | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |

---

### Table: call_derived_analytics

**Columns:** 22

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO | gen_random_uuid() |
| call_history_id | uuid | NO |  |
| patient_id | uuid | NO |  |
| journey_stage | text | NO |  |
| package_interest | text | NO |  |
| payment_mode | text | NO |  |
| revenue_segment | text | NO |  |
| blocker_code | text | NO |  |
| next_action_type | text | NO |  |
| next_action_date | date | YES |  |
| next_action_window | text | NO |  |
| commitment_level | text | NO |  |
| churn_risk | text | NO |  |
| conversion_flag | boolean | NO |  |
| follow_up_required | boolean | NO |  |
| priority_score | integer | NO |  |
| is_pregnant | boolean | YES |  |
| has_scans_booked | boolean | YES |  |
| has_delivery_booked | boolean | YES |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |
| derived_payload | jsonb | NO | '{}'::jsonb |

---

### Table: call_history

**Columns:** 13

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| patient_id | uuid | NO |  |
| created_by_id | character varying | YES |  |
| call_status | character varying | YES |  |
| call_reason | character varying | YES |  |
| call_sub_reason | character varying | YES |  |
| remarks | text | YES |  |
| follow_up_date | timestamp with time zone | YES |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |
| workflow_id | uuid | NO |  |
| meta_data | jsonb | YES |  |
| entity_type | character varying | YES |  |

---

### Table: centers

**Columns:** 13

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| hospital_id | uuid | NO |  |
| name | character varying | NO |  |
| description | text | YES |  |
| email | character varying | YES |  |
| phone | character varying | YES |  |
| operating_hours | jsonb | NO |  |
| specialties | jsonb | NO |  |
| settings | jsonb | NO |  |
| is_active | boolean | NO |  |
| version | integer | NO |  |
| id | uuid | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |

---

### Table: departments

**Columns:** 6

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| name | character varying | NO |  |
| description | text | YES |  |
| is_active | boolean | NO |  |
| id | uuid | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |

---

### Table: doctors

**Columns:** 5

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| name | character varying | NO |  |
| department_id | uuid | YES |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |

---

### Table: escalation_configs

**Columns:** 9

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| created_at | timestamp without time zone | NO | now() |
| updated_at | timestamp without time zone | NO | now() |
| config_key | character varying | NO |  |
| config_value | jsonb | NO |  |
| description | text | YES |  |
| is_active | boolean | NO | true |
| version | character varying | NO | '1.0'::character varying |
| updated_by | character varying | YES |  |

---

### Table: escalation_email_replies

**Columns:** 13

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| escalation_id | character varying | NO |  |
| from_email | character varying | NO |  |
| to_emails | ARRAY | YES |  |
| subject | text | YES |  |
| body | text | NO |  |
| message_id | character varying | YES |  |
| in_reply_to | character varying | YES |  |
| references | text | YES |  |
| nlp_analysis | jsonb | YES |  |
| received_at | timestamp without time zone | NO |  |
| id | uuid | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |

---

### Table: escalation_history

**Columns:** 9

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| created_at | timestamp without time zone | NO | now() |
| updated_at | timestamp without time zone | NO | now() |
| escalation_db_id | uuid | NO |  |
| action | character varying | NO |  |
| old_value | jsonb | YES |  |
| new_value | jsonb | YES |  |
| remarks | text | YES |  |
| changed_by | character varying | YES |  |

---

### Table: escalation_matrices

**Columns:** 10

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| matrix_key | character varying | NO |  |
| version | character varying | NO |  |
| matrix | jsonb | NO |  |
| department_mapping | jsonb | NO |  |
| global_settings | jsonb | NO |  |
| is_active | boolean | NO |  |
| hospital_id | uuid | YES |  |
| id | uuid | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |

---

### Table: escalation_rule_versions

**Columns:** 20

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| rule_id | uuid | NO |  |
| center_id | uuid | YES |  |
| rule_name | character varying | NO |  |
| task_type | character varying | NO |  |
| conditions | jsonb | NO |  |
| escalate_to_role | character varying | YES |  |
| escalate_to_user | character varying | YES |  |
| notification_template | character varying | YES |  |
| is_active | boolean | NO |  |
| priority | integer | NO |  |
| max_escalation_level | integer | NO |  |
| trigger_delay_minutes | integer | NO |  |
| cooldown_minutes | integer | NO |  |
| actions | jsonb | NO |  |
| version | integer | NO |  |
| change_reason | text | YES |  |
| changed_by | character varying | YES |  |
| id | uuid | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |

---

### Table: escalation_rules

**Columns:** 29

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| center_id | uuid | YES |  |
| rule_name | character varying | NO |  |
| task_type | character varying | YES |  |
| conditions | jsonb | NO |  |
| escalate_to_role | character varying | YES |  |
| escalate_to_user | character varying | YES |  |
| notification_template | character varying | YES |  |
| is_active | boolean | NO |  |
| priority | integer | NO |  |
| max_escalation_level | integer | YES |  |
| trigger_delay_minutes | integer | YES |  |
| cooldown_minutes | integer | YES |  |
| actions | jsonb | YES |  |
| version | integer | YES |  |
| id | uuid | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |
| rule_code | character varying | YES |  |
| description | text | YES |  |
| escalation_type | character varying | YES |  |
| workflow_id | uuid | YES |  |
| department_ids | ARRAY | YES |  |
| escalation_matrix | jsonb | NO | '{}'::jsonb |
| email_config | jsonb | NO | '{}'::jsonb |
| sla_hours | integer | YES |  |
| auto_resolve_on_status_change | boolean | NO | false |
| auto_resolve_statuses | ARRAY | YES |  |
| created_by | character varying | YES |  |
| updated_by | character varying | YES |  |

---

### Table: escalation_run_states

**Columns:** 12

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| workflow_code | character varying | NO |  |
| bucket_code | character varying | NO |  |
| run_date | timestamp without time zone | NO |  |
| run_time | character varying | NO |  |
| total_tasks | integer | NO |  |
| breakdown | jsonb | NO |  |
| email_sent | boolean | NO | false |
| skipped | boolean | NO | false |
| skip_reason | text | YES |  |
| created_at | timestamp without time zone | NO | now() |
| updated_at | timestamp without time zone | NO | now() |

---

### Table: escalations

**Columns:** 53

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| escalation_id | character varying | NO |  |
| uhid | character varying | NO |  |
| patient_name | character varying | NO |  |
| patient_age | character varying | YES |  |
| patient_gender | character varying | YES |  |
| patient_number | character varying | YES |  |
| consultant_name | character varying | YES |  |
| consultant_department | character varying | YES |  |
| payor_type | character varying | YES |  |
| call_reason | character varying | YES |  |
| call_sub_reason | character varying | YES |  |
| remarks | text | YES |  |
| prescription_images | ARRAY | YES |  |
| to_emails | ARRAY | NO |  |
| cc_emails | ARRAY | YES |  |
| bcc_emails | ARRAY | YES |  |
| from_email | character varying | NO |  |
| escalation_header | character varying | NO |  |
| agent_email | character varying | YES |  |
| coordinator_name | character varying | YES |  |
| status | character varying | NO |  |
| resolved_at | timestamp without time zone | YES |  |
| resolved_by | character varying | YES |  |
| resolution_remarks | text | YES |  |
| resolution_attachment_url | text | YES |  |
| auto_resolved | boolean | NO |  |
| nlp_confidence | double precision | YES |  |
| nlp_keywords | ARRAY | YES |  |
| turnaround_time_seconds | integer | YES |  |
| turnaround_time_human | character varying | YES |  |
| payload | jsonb | NO |  |
| email_sent | boolean | NO |  |
| email_sent_at | timestamp without time zone | YES |  |
| email_error | text | YES |  |
| hospital_id | uuid | YES |  |
| created_by | character varying | YES |  |
| id | uuid | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |
| rule_id | uuid | YES |  |
| escalation_type | character varying | YES |  |
| trigger_type | character varying | YES |  |
| trigger_reason | text | YES |  |
| entity_id | uuid | YES |  |
| entity_type | character varying | YES |  |
| priority | character varying | YES |  |
| escalation_level | character varying | NO | 'L1'::character varying |
| assigned_to | character varying | YES |  |
| assigned_at | timestamp without time zone | YES |  |
| due_date | timestamp without time zone | YES |  |
| is_overdue | boolean | NO | false |
| center_id | uuid | YES |  |
| workflow_id | uuid | YES |  |

---

### Table: feature_flags

**Columns:** 13

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| flag_key | character varying | NO |  |
| flag_name | character varying | NO |  |
| description | text | YES |  |
| is_enabled | boolean | NO |  |
| is_global | boolean | NO |  |
| target_users | jsonb | NO |  |
| target_roles | jsonb | NO |  |
| config | jsonb | NO |  |
| rollout_percentage | integer | NO |  |
| environment | character varying | NO |  |
| id | uuid | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |

---

### Table: hospitals

**Columns:** 11

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| name | character varying | NO |  |
| email | character varying | YES |  |
| phone | character varying | YES |  |
| website | character varying | YES |  |
| address | jsonb | NO |  |
| settings | jsonb | NO |  |
| is_active | boolean | NO |  |
| version | integer | NO |  |
| id | uuid | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |

---

### Table: nursing_visit_log

**Columns:** 15

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| anc_number | bigint | NO | nextval('nursing_visit_log_anc_number_seq'::regclass) |
| visit_date | date | NO |  |
| uhid | text | NO |  |
| patient_name | text | NO |  |
| guardian_name | text | NO |  |
| age | smallint | YES |  |
| address | text | NO |  |
| phone_number | bigint | YES |  |
| occupation | text | YES |  |
| lmp | date | YES |  |
| edd | date | YES |  |
| doctor_name | text | NO |  |
| created_at | timestamp with time zone | YES | now() |
| updated_at | timestamp with time zone | YES | now() |
| doctor_id | uuid | NO |  |

---

### Table: patient_schedules

**Columns:** 26

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| schedule_code | character varying | NO |  |
| schedule_name | character varying | NO |  |
| patient_id | uuid | NO |  |
| workflow_id | uuid | YES |  |
| task_type_id | uuid | NO |  |
| start_date | date | NO |  |
| expected_end_date | date | YES |  |
| actual_end_date | date | YES |  |
| status | character varying | NO |  |
| notes | text | YES |  |
| created_by_id | character varying | YES |  |
| created_at | timestamp with time zone | NO | CURRENT_TIMESTAMP |
| updated_at | timestamp with time zone | NO | CURRENT_TIMESTAMP |
| start_time | time without time zone | NO |  |
| scheduling_type | character varying | NO |  |
| total_sessions | integer | NO |  |
| gap_days | integer | NO |  |
| skip_days | ARRAY | YES |  |
| completed_sessions | integer | NO |  |
| cancelled_sessions | integer | NO |  |
| skipped_sessions | integer | NO |  |
| duration_minutes | integer | YES |  |
| location | character varying | YES |  |
| visit_action_id | uuid | YES |  |
| weekly_pattern | ARRAY | YES |  |

---

### Table: patient_visits

**Columns:** 16

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| patient_id | uuid | NO |  |
| doctor_id | uuid | YES |  |
| doctor_name | character varying | YES |  |
| visit_date | timestamp with time zone | YES |  |
| status | character varying | YES |  |
| is_escalated | boolean | YES |  |
| escalation_level | character varying | YES |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |
| prescription_id | uuid | YES |  |
| clinical_summary | jsonb | YES |  |
| clinical_timeline | jsonb | YES |  |
| workflow_id | uuid | YES |  |
| department | character varying | YES |  |
| ip_progression_summary | jsonb | YES |  |

---

### Table: patients

**Columns:** 43

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| center_id | uuid | YES |  |
| agent_id | character varying | YES |  |
| uhid | character varying | NO |  |
| name | character varying | NO |  |
| phone | character varying | YES |  |
| phone_captured | character varying | YES |  |
| secondary_phone | character varying | YES |  |
| email | character varying | YES |  |
| age | character varying | YES |  |
| gender | character varying | YES |  |
| is_active | boolean | NO |  |
| bookmarked | boolean | YES |  |
| agent_worked_status | character varying | YES |  |
| clinical_summary | jsonb | YES |  |
| follow_up_date | date | YES |  |
| id | uuid | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |
| created_by_id | character varying | YES |  |
| client_uhid | character varying | YES |  |
| workflow_status | character varying | YES |  |
| workflow_sub_status | character varying | YES |  |
| clinical_timeline | jsonb | YES |  |
| clinical_timeline_by_visits | jsonb | YES |  |
| workflow_secondary_status | character varying | YES |  |
| workflow_id | uuid | YES |  |
| stage | character varying | YES |  |
| status_action_date | timestamp with time zone | YES |  |
| workflow_type | character varying | YES |  |
| workflow_secondary_sub_status | character varying | YES |  |
| agent_worked_at | timestamp with time zone | YES |  |
| risk_category | character varying | YES |  |
| last_visit_date | date | YES |  |
| last_visit | jsonb | YES |  |
| is_verified | boolean | NO | true |
| verified_by | character varying | YES |  |
| last_verified_date | timestamp with time zone | YES |  |
| ip_progression_summary | jsonb | YES |  |
| care_plan_filters | jsonb | YES |  |
| search_vector | tsvector | YES |  |
| counselling_done | boolean | YES | false |
| package_taken | boolean | YES | false |
| first_visit | boolean | YES | false |

---

### Table: prescription_files

**Columns:** 23

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| prescription_id | uuid | YES |  |
| uploaded_by | character varying | YES |  |
| filename | character varying | NO |  |
| original_filename | character varying | YES |  |
| file_type | character varying | YES |  |
| file_size | bigint | YES |  |
| mime_type | character varying | YES |  |
| storage_url | character varying | YES |  |
| bucket_name | character varying | YES |  |
| storage_path | character varying | YES |  |
| storage_provider | character varying | YES |  |
| processing_status | USER-DEFINED | NO |  |
| processing_started_at | timestamp without time zone | YES |  |
| processing_completed_at | timestamp without time zone | YES |  |
| processing_error | text | YES |  |
| extracted_data | jsonb | YES |  |
| confidence_score | numeric | YES |  |
| extraction_method | character varying | YES |  |
| checksum | character varying | YES |  |
| is_valid | boolean | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |

---

### Table: prescriptions

**Columns:** 23

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| center_id | uuid | YES |  |
| patient_id | uuid | YES |  |
| uploaded_by | character varying | YES |  |
| processed_by | character varying | YES |  |
| prescription_number | character varying | YES |  |
| status | USER-DEFINED | NO |  |
| ip_admission_advised | boolean | YES |  |
| escalation_status | character varying | YES |  |
| escalation_level | character varying | YES |  |
| escalation_notes | text | YES |  |
| form_data | jsonb | NO |  |
| extracted_data | jsonb | NO |  |
| confidence_score | numeric | YES |  |
| extraction_method | character varying | YES |  |
| quality_score | numeric | YES |  |
| id | uuid | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |
| patient_form_data | jsonb | YES |  |
| is_verified | boolean | NO |  |
| verified_by | character varying | YES |  |
| verified_at | timestamp without time zone | YES |  |
| prescription_type | character varying | YES |  |

---

### Table: reminders

**Columns:** 12

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| patient_id | uuid | NO |  |
| patient_type | character varying | NO | 'ip_recommendation_patient'::character varying |
| title | character varying | NO |  |
| reminder_date | timestamp with time zone | NO |  |
| notes | text | YES |  |
| user_id | character varying | NO |  |
| status | character varying | NO | 'pending'::character varying |
| completed_at | timestamp with time zone | YES |  |
| dismissed_at | timestamp with time zone | YES |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |

---

### Table: roles

**Columns:** 10

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| name | character varying | NO |  |
| display_name | character varying | NO |  |
| description | text | YES |  |
| role_type | character varying | NO |  |
| permissions | jsonb | NO |  |
| config | jsonb | NO |  |
| is_active | boolean | NO |  |
| id | uuid | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |

---

### Table: schedule_adjustments

**Columns:** 13

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| schedule_id | uuid | NO |  |
| occurrence_id | uuid | YES |  |
| adjustment_type | character varying | NO |  |
| reason | text | YES |  |
| adjusted_by_id | character varying | YES |  |
| created_at | timestamp with time zone | NO | CURRENT_TIMESTAMP |
| updated_at | timestamp with time zone | NO | CURRENT_TIMESTAMP |
| old_date | date | YES |  |
| new_date | date | YES |  |
| old_time | time without time zone | YES |  |
| new_time | time without time zone | YES |  |
| adjusted_at | timestamp with time zone | NO |  |

---

### Table: schedule_occurrences

**Columns:** 16

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| schedule_id | uuid | NO |  |
| scheduled_date | date | NO |  |
| original_date | date | NO |  |
| status | character varying | NO |  |
| appointment_id | uuid | YES |  |
| notes | text | YES |  |
| completed_at | timestamp with time zone | YES |  |
| completed_by_id | character varying | YES |  |
| created_at | timestamp with time zone | NO | CURRENT_TIMESTAMP |
| updated_at | timestamp with time zone | NO | CURRENT_TIMESTAMP |
| patient_id | uuid | NO |  |
| task_type_id | uuid | NO |  |
| session_number | integer | NO |  |
| scheduled_time | time without time zone | NO |  |
| original_time | time without time zone | NO |  |

---

### Table: scheduler_logs

**Columns:** 33

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO | gen_random_uuid() |
| log_type | character varying | NO |  |
| operation | character varying | NO |  |
| patient_id | uuid | YES |  |
| visit_id | uuid | YES |  |
| task_id | uuid | YES |  |
| reminder_id | uuid | YES |  |
| created_by_id | character varying | YES |  |
| previous_agent_id | character varying | YES |  |
| new_agent_id | character varying | YES |  |
| assignment_reason | text | YES |  |
| previous_workflow_id | uuid | YES |  |
| new_workflow_id | uuid | YES |  |
| workflow_change_reason | text | YES |  |
| previous_task_type_id | uuid | YES |  |
| new_task_type_id | uuid | YES |  |
| trigger_type | character varying | YES |  |
| trigger_task_title | text | YES |  |
| action_type | character varying | YES |  |
| reminder_action | character varying | YES |  |
| reminder_notes | text | YES |  |
| previous_workflow_status | character varying | YES |  |
| new_workflow_status | character varying | YES |  |
| previous_workflow_secondary_status | character varying | YES |  |
| new_workflow_secondary_status | character varying | YES |  |
| error_message | text | YES |  |
| error_stack | text | YES |  |
| error_context | jsonb | YES |  |
| batch_id | uuid | YES |  |
| execution_time_ms | integer | YES |  |
| records_affected | integer | YES |  |
| additional_data | jsonb | YES |  |
| created_at | timestamp without time zone | YES | now() |

---

### Table: status_transitions

**Columns:** 12

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| workflow_id | uuid | NO |  |
| from_status_id | uuid | YES |  |
| to_status_id | uuid | YES |  |
| transition_name | character varying | YES |  |
| conditions | jsonb | YES |  |
| required_fields | jsonb | YES |  |
| auto_actions | jsonb | YES |  |
| is_allowed | boolean | NO |  |
| display_order | integer | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |

---

### Table: system_config

**Columns:** 13

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| hospital_id | uuid | YES |  |
| config_key | character varying | NO |  |
| config_value | jsonb | NO |  |
| description | text | YES |  |
| is_active | boolean | NO |  |
| is_encrypted | boolean | NO |  |
| config_type | character varying | NO |  |
| environment | character varying | NO |  |
| version | integer | NO |  |
| id | uuid | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |
| workflow_id | uuid | YES |  |

---

### Table: system_config_versions

**Columns:** 15

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| config_id | uuid | NO |  |
| hospital_id | uuid | YES |  |
| config_key | character varying | NO |  |
| config_value | jsonb | NO |  |
| description | text | YES |  |
| is_active | boolean | NO |  |
| is_encrypted | boolean | NO |  |
| config_type | character varying | NO |  |
| environment | character varying | NO |  |
| version | integer | NO |  |
| change_reason | text | YES |  |
| changed_by | character varying | YES |  |
| id | uuid | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |

---

### Table: task_snapshots

**Columns:** 8

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| snapshot_date | timestamp without time zone | NO |  |
| workflow_code | character varying | NO |  |
| bucket_code | character varying | NO |  |
| total_tasks | integer | NO | 0 |
| task_breakdown | jsonb | NO | '{}'::jsonb |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |

---

### Table: task_types

**Columns:** 12

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| is_active | boolean | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |
| workflow_id | uuid | NO |  |
| task_type_code | character varying | NO |  |
| task_type_name | character varying | NO |  |
| description | text | YES |  |
| default_status_id | uuid | YES |  |
| default_bucket_id | uuid | YES |  |
| workflow_config | jsonb | YES |  |
| auto_create_reminder | boolean | YES | false |

---

### Table: user_sessions

**Columns:** 9

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| shadow_user_id | character varying | NO |  |
| actual_user_id | character varying | NO |  |
| session_token | character varying | YES |  |
| started_at | timestamp with time zone | NO |  |
| ended_at | timestamp with time zone | YES |  |
| is_active | boolean | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |

---

### Table: users

**Columns:** 20

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | character varying | NO |  |
| email | character varying | NO |  |
| hashed_password | character varying | YES |  |
| first_name | character varying | NO |  |
| last_name | character varying | NO |  |
| phone | character varying | YES |  |
| is_active | boolean | NO |  |
| role_id | uuid | YES |  |
| department_id | uuid | YES |  |
| center_id | uuid | NO |  |
| fcm_token | character varying | YES |  |
| user_config | jsonb | NO |  |
| data | jsonb | NO |  |
| login_count | integer | NO |  |
| last_login | timestamp without time zone | YES |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |
| is_shadow | boolean | NO | false |
| allowed_shadow_users | jsonb | YES |  |
| last_task_assignment_at | timestamp with time zone | YES |  |

---

### Table: visits_actions

**Columns:** 30

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| patient_id | uuid | NO |  |
| visit_id | uuid | YES |  |
| created_by_id | character varying | YES |  |
| acted_by_id | character varying | YES |  |
| task_type_id | uuid | YES |  |
| action_type | character varying | YES |  |
| status | character varying | NO |  |
| title | character varying | NO |  |
| description | text | YES |  |
| urgency | character varying | YES |  |
| revenue_potential | integer | YES |  |
| source | character varying | YES |  |
| evidence | text | YES |  |
| due_date | timestamp with time zone | YES |  |
| associated_appointment_id | uuid | YES |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |
| workflow_id | uuid | YES |  |
| workflow_type | character varying | YES |  |
| workflow_status | character varying | YES |  |
| workflow_sub_status | character varying | YES |  |
| workflow_secondary_status | character varying | YES |  |
| workflow_secondary_sub_status | character varying | YES |  |
| follow_up_date | date | YES |  |
| status_action_date | timestamp with time zone | YES |  |
| agent_worked_status | character varying | YES |  |
| agent_worked_at | timestamp with time zone | YES |  |
| agent_id | character varying | YES |  |
| first_level_assigned_at | timestamp without time zone | YES |  |

---

### Table: workflow_buckets

**Columns:** 11

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO | gen_random_uuid() |
| display_order | integer | NO |  |
| config | jsonb | YES |  |
| is_visible | boolean | NO |  |
| is_active | boolean | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |
| workflow_id | uuid | NO |  |
| bucket_code | character varying | NO |  |
| bucket_name | character varying | NO |  |
| bucket_type | character varying | NO |  |

---

### Table: workflow_rules

**Columns:** 12

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| workflow_id | uuid | NO |  |
| rule_code | character varying | NO |  |
| rule_name | character varying | NO |  |
| description | text | YES |  |
| rule_type | character varying | NO |  |
| trigger_conditions | jsonb | YES |  |
| actions | jsonb | YES |  |
| priority | integer | NO |  |
| is_active | boolean | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |

---

### Table: workflow_statuses

**Columns:** 13

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| is_active | boolean | NO |  |
| config | jsonb | YES |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |
| is_initial_state | boolean | NO |  |
| workflow_id | uuid | NO |  |
| bucket_id | uuid | YES |  |
| parent_status_id | uuid | YES |  |
| status_code | character varying | NO |  |
| status_name | character varying | NO |  |
| status_type | character varying | NO |  |
| is_terminal | boolean | NO |  |

---

### Table: workflows

**Columns:** 13

| column_name | data_type | is_nullable | column_default |
|:--|:--|:--|:--|
| id | uuid | NO |  |
| workflow_code | character varying | NO |  |
| workflow_name | character varying | NO |  |
| description | text | YES |  |
| has_patient_view | boolean | NO |  |
| has_task_view | boolean | NO |  |
| default_view | character varying | NO |  |
| agent_config | jsonb | YES |  |
| is_active | boolean | NO |  |
| created_at | timestamp with time zone | NO | now() |
| updated_at | timestamp with time zone | NO | now() |
| workflow_entity_type | character varying | NO |  |
| priority | integer | NO | 0 |

---
