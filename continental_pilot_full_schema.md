# Continental Pilot Database Schema

*This is a auto-generated detailed database schema documentation for the `continental-pilot` PostgreSQL database.*

## Database Summary
- **Total Tables:** 57
- **Total Enums / Custom Types:** 17

### Tables Overview
| Table Name | Columns | Primary Key | Foreign Keys | Indexes |
| :--- | :---: | :--- | :--- | :---: |
| `alembic_version` | 1 | `version_num` | - | 1 |
| `analytics_daily_summary` | 18 | `id` | center_id ➔ centers, user_id ➔ users | 5 |
| `analytics_events` | 14 | `id` | center_id ➔ centers, user_id ➔ users | 8 |
| `appointments` | 23 | `id` | cancelled_by_id ➔ users, completed_by_id ➔ users, created_by_id ➔ users, doctor_id ➔ doctors, marked_by_id ➔ users, patient_id ➔ patients, rescheduled_from_id ➔ appointments, visit_id ➔ patient_visits, workflow_id ➔ workflows | 6 |
| `audit_logs` | 19 | `id` | center_id ➔ centers, user_id ➔ users | 6 |
| `bulk_import_batches` | 14 | `id` | center_id ➔ centers, created_by_id ➔ users | 4 |
| `call_derived_analytics` | 22 | `id` | call_history_id ➔ call_history, patient_id ➔ patients | 4 |
| `call_history` | 14 | `id` | created_by_id ➔ users, escalation_id ➔ disposition_escalations, patient_id ➔ patients, workflow_id ➔ workflows | 7 |
| `centers` | 13 | `id` | hospital_id ➔ hospitals | 3 |
| `departments` | 6 | `id` | - | 2 |
| `disposition_escalation_attachments` | 10 | `id` | escalation_id ➔ disposition_escalations, uploaded_by ➔ users | 2 |
| `disposition_escalation_configs` | 9 | `id` | center_id ➔ centers, handler_user_id ➔ users | 5 |
| `disposition_escalation_events` | 8 | `id` | actor_id ➔ users, escalation_id ➔ disposition_escalations | 3 |
| `disposition_escalation_nudges` | 12 | `id` | escalation_id ➔ disposition_escalations, sent_by ➔ users, sent_to ➔ users | 3 |
| `disposition_escalations` | 24 | `id` | assigned_to ➔ users, center_id ➔ centers, config_id ➔ disposition_escalation_configs, created_by ➔ users, doctor_id ➔ doctors, encounter_id ➔ patient_visits, original_agent_id ➔ users, patient_id ➔ patients | 9 |
| `doc_map_assignment_audit` | 5 | `id` | - | 3 |
| `doctor_coordinator_mappings` | 7 | `id` | coordinator_user_id ➔ users | 3 |
| `doctors` | 5 | `id` | department_id ➔ departments | 1 |
| `escalation_configs` | 9 | `id` | updated_by ➔ users | 3 |
| `escalation_email_replies` | 13 | `id` | escalation_id ➔ escalations | 4 |
| `escalation_history` | 9 | `id` | changed_by ➔ users, escalation_db_id ➔ escalations | 4 |
| `escalation_matrices` | 10 | `id` | hospital_id ➔ hospitals | 3 |
| `escalation_rule_versions` | 20 | `id` | changed_by ➔ users, rule_id ➔ escalation_rules | 3 |
| `escalation_rules` | 29 | `id` | center_id ➔ centers, created_by ➔ users, escalate_to_user ➔ users, updated_by ➔ users, workflow_id ➔ workflows | 14 |
| `escalation_run_states` | 12 | `id` | - | 6 |
| `escalations` | 53 | `id` | assigned_to ➔ users, center_id ➔ centers, created_by ➔ users, hospital_id ➔ hospitals, rule_id ➔ escalation_rules, workflow_id ➔ workflows | 22 |
| `feature_flags` | 13 | `id` | - | 2 |
| `floor_counsellor_mappings` | 9 | `id` | center_id ➔ centers, counsellor_user_id ➔ users | 2 |
| `hospitals` | 11 | `id` | - | 2 |
| `legacy_escalation_rules` | 17 | `id` | center_id ➔ centers, escalate_to_user ➔ users | 3 |
| `ni_caller_department_mappings` | 7 | `id` | center_id ➔ centers, user_id ➔ users | 3 |
| `notifications` | 17 | `id` | action_id ➔ visits_actions, user_id ➔ users, visit_id ➔ patient_visits | 6 |
| `nursing_visit_log` | 15 | `anc_number` | doctor_id ➔ doctors | 1 |
| `patient_schedules` | 26 | `id` | created_by_id ➔ users, patient_id ➔ patients, task_type_id ➔ task_types, visit_action_id ➔ visits_actions, workflow_id ➔ workflows | 8 |
| `patient_suppression_list` | 9 | `id` | - | 4 |
| `patient_visits` | 16 | `id` | doctor_id ➔ doctors, patient_id ➔ patients, prescription_id ➔ prescriptions, workflow_id ➔ workflows | 3 |
| `patients` | 44 | `id` | agent_id ➔ users, center_id ➔ centers, created_by_id ➔ users, workflow_id ➔ workflows | 36 |
| `prescription_files` | 23 | `id` | prescription_id ➔ prescriptions, uploaded_by ➔ users | 2 |
| `prescriptions` | 23 | `id` | center_id ➔ centers, patient_id ➔ patients, processed_by ➔ users, uploaded_by ➔ users, verified_by ➔ users | 9 |
| `reminders` | 12 | `id` | patient_id ➔ patients, user_id ➔ users | 10 |
| `roles` | 10 | `id` | - | 3 |
| `schedule_adjustments` | 13 | `id` | adjusted_by_id ➔ users, occurrence_id ➔ schedule_occurrences, schedule_id ➔ patient_schedules | 3 |
| `schedule_occurrences` | 16 | `id` | appointment_id ➔ appointments, completed_by_id ➔ users, patient_id ➔ patients, schedule_id ➔ patient_schedules, task_type_id ➔ task_types | 7 |
| `scheduler_logs` | 33 | `id` | - | 8 |
| `status_transitions` | 12 | `id` | from_status_id ➔ workflow_statuses, to_status_id ➔ workflow_statuses, workflow_id ➔ workflows | 4 |
| `system_config` | 13 | `id` | hospital_id ➔ hospitals, workflow_id ➔ workflows | 4 |
| `system_config_versions` | 15 | `id` | changed_by ➔ users, config_id ➔ system_config | 3 |
| `task_snapshots` | 8 | `id` | - | 4 |
| `task_transfer_logs` | 9 | `id` | from_agent_id ➔ users, patient_id ➔ patients, to_agent_id ➔ users, transferred_by_id ➔ users, visit_action_id ➔ visits_actions | 3 |
| `task_types` | 12 | `id` | default_bucket_id ➔ workflow_buckets, default_status_id ➔ workflow_statuses, workflow_id ➔ workflows | 3 |
| `user_sessions` | 9 | `id` | actual_user_id ➔ users, shadow_user_id ➔ users | 4 |
| `users` | 20 | `id` | center_id ➔ centers, department_id ➔ departments, role_id ➔ roles | 4 |
| `visits_actions` | 34 | `id` | acted_by_id ➔ users, created_by_id ➔ users, patient_id ➔ patients, task_type_id ➔ task_types, transferred_by_id ➔ users, visit_id ➔ patient_visits, workflow_id ➔ workflows | 14 |
| `workflow_buckets` | 11 | `id` | workflow_id ➔ workflows | 3 |
| `workflow_rules` | 12 | `id` | workflow_id ➔ workflows | 4 |
| `workflow_statuses` | 13 | `id` | bucket_id ➔ workflow_buckets, parent_status_id ➔ workflow_statuses, workflow_id ➔ workflows | 5 |
| `workflows` | 13 | `id` | - | 4 |

## Enums & Custom Types
| Enum Name | Allowed Values |
| :--- | :--- |
| `appointmentstatus` | `scheduled, cancelled, rescheduled, visited, no_show, completed` |
| `callstatus` | `PENDING, COMPLETED, FAILED, BUSY, NO_ANSWER, CANCELLED` |
| `disposition_actor_role` | `agent, handler, cxo, system` |
| `disposition_escalation_status` | `open, in_progress, breached, resolved, cancelled, not_interested, follow_up, not_connected` |
| `disposition_escalation_type` | `financial_concern, waiting_doctor_report, insurance, loan, insurance_loan_pending` |
| `disposition_event_type` | `created, assigned, nudge_sent, nudge_response, breached, cxo_escalated, cxo_nudge, resolved, cancelled, extension_requested, extension_granted, warning_sent, not_interested, follow_up, not_connected, transferred` |
| `disposition_nudge_channel` | `push, email, in_app, sms` |
| `disposition_nudge_delivery_status` | `pending, delivered, read, failed` |
| `disposition_nudge_sender_role` | `agent, cxo, system` |
| `gender_enum` | `MALE, FEMALE, OTHER` |
| `occurrence_status_enum` | `PENDING, SCHEDULED, COMPLETED, SKIPPED, CANCELLED, MISSED` |
| `prescription_status_enum` | `UPLOADED, PENDING, PROCESSING, COMPLETED, FAILED, ESCALATED` |
| `processing_status_enum` | `PENDING_UPLOAD, PENDING, PROCESSING, COMPLETED, FAILED` |
| `recurrence_type_enum` | `ONE_TIME, DAILY, WEEKLY, MONTHLY, CYCLE_BASED, CUSTOM` |
| `schedule_status_enum` | `ACTIVE, COMPLETED, CANCELLED, PAUSED` |
| `scheduling_type_enum` | `SIMPLE, WEEKLY_PATTERN` |
| `workflow_type_enum` | `OPD, IPD` |

## Core Entity-Relationship Diagram
```mermaid
erDiagram
    appointments {
        uuid id PK
        uuid patient_id FK
        uuid visit_id FK
        uuid doctor_id FK
        timestamp_with_time_zone appointment_date 
        varchar created_by_id FK
        timestamp_with_time_zone created_at 
        timestamp_with_time_zone updated_at 
        varchar appointment_code 
        text notes 
        varchar urgency 
        integer revenue_potential 
        uuid workflow_id FK
        USER-DEFINED status 
        uuid rescheduled_from_id FK
        integer reschedule_count 
        timestamp_with_time_zone completed_at 
        varchar completed_by_id FK
        timestamp_with_time_zone cancelled_at 
        varchar cancelled_by_id FK
        text cancellation_reason 
        timestamp_with_time_zone no_show_at 
        varchar marked_by_id FK
    }
    call_history {
        uuid id PK
        uuid patient_id FK
        varchar created_by_id FK
        varchar call_status 
        varchar call_reason 
        varchar call_sub_reason 
        text remarks 
        timestamp_with_time_zone follow_up_date 
        timestamp_with_time_zone created_at 
        timestamp_with_time_zone updated_at 
        uuid workflow_id FK
        jsonb meta_data 
        varchar entity_type 
        uuid escalation_id FK
    }
    centers {
        uuid hospital_id FK
        varchar name 
        text description 
        varchar email 
        varchar phone 
        jsonb operating_hours 
        jsonb specialties 
        jsonb settings 
        boolean is_active 
        integer version 
        uuid id PK
        timestamp_with_time_zone created_at 
        timestamp_with_time_zone updated_at 
    }
    hospitals {
        varchar name 
        varchar email 
        varchar phone 
        varchar website 
        jsonb address 
        jsonb settings 
        boolean is_active 
        integer version 
        uuid id PK
        timestamp_with_time_zone created_at 
        timestamp_with_time_zone updated_at 
    }
    patient_schedules {
        uuid id PK
        varchar schedule_code 
        varchar schedule_name 
        uuid patient_id FK
        uuid workflow_id FK
        uuid task_type_id FK
        date start_date 
        date expected_end_date 
        date actual_end_date 
        varchar status 
        text notes 
        varchar created_by_id FK
        timestamp_with_time_zone created_at 
        timestamp_with_time_zone updated_at 
        time_without_time_zone start_time 
        varchar scheduling_type 
        integer total_sessions 
        integer gap_days 
        ARRAY skip_days 
        integer completed_sessions 
        integer cancelled_sessions 
        integer skipped_sessions 
        integer duration_minutes 
        varchar location 
        uuid visit_action_id FK
        ARRAY weekly_pattern 
    }
    patient_visits {
        uuid id PK
        uuid patient_id FK
        uuid doctor_id FK
        varchar doctor_name 
        timestamp_with_time_zone visit_date 
        varchar status 
        boolean is_escalated 
        varchar escalation_level 
        timestamp_with_time_zone created_at 
        timestamp_with_time_zone updated_at 
        uuid prescription_id FK
        jsonb clinical_summary 
        jsonb clinical_timeline 
        uuid workflow_id FK
        varchar department 
        jsonb ip_progression_summary 
    }
    patients {
        uuid center_id FK
        varchar agent_id FK
        varchar uhid 
        varchar name 
        varchar phone 
        varchar phone_captured 
        varchar secondary_phone 
        varchar email 
        varchar age 
        varchar gender 
        boolean is_active 
        boolean bookmarked 
        varchar agent_worked_status 
        jsonb clinical_summary 
        date follow_up_date 
        uuid id PK
        timestamp_with_time_zone created_at 
        timestamp_with_time_zone updated_at 
        varchar created_by_id FK
        varchar client_uhid 
        varchar workflow_status 
        varchar workflow_sub_status 
        jsonb clinical_timeline 
        jsonb clinical_timeline_by_visits 
        varchar workflow_secondary_status 
        uuid workflow_id FK
        varchar stage 
        timestamp_with_time_zone status_action_date 
        varchar workflow_type 
        varchar workflow_secondary_sub_status 
        timestamp_with_time_zone agent_worked_at 
        varchar risk_category 
        date last_visit_date 
        jsonb last_visit 
        boolean is_verified 
        varchar verified_by 
        timestamp_with_time_zone last_verified_date 
        jsonb ip_progression_summary 
        jsonb care_plan_filters 
        tsvector search_vector 
        boolean counselling_done 
        boolean package_taken 
        boolean first_visit 
        boolean previously_not_interested 
    }
    prescriptions {
        uuid center_id FK
        uuid patient_id FK
        varchar uploaded_by FK
        varchar processed_by FK
        varchar prescription_number 
        USER-DEFINED status 
        boolean ip_admission_advised 
        varchar escalation_status 
        varchar escalation_level 
        text escalation_notes 
        jsonb form_data 
        jsonb extracted_data 
        numeric confidence_score 
        varchar extraction_method 
        numeric quality_score 
        uuid id PK
        timestamp_with_time_zone created_at 
        timestamp_with_time_zone updated_at 
        jsonb patient_form_data 
        boolean is_verified 
        varchar verified_by FK
        timestamp_without_time_zone verified_at 
        varchar prescription_type 
    }
    users {
        varchar id PK
        varchar email 
        varchar hashed_password 
        varchar first_name 
        varchar last_name 
        varchar phone 
        boolean is_active 
        uuid role_id FK
        uuid department_id FK
        uuid center_id FK
        varchar fcm_token 
        jsonb user_config 
        jsonb data 
        integer login_count 
        timestamp_without_time_zone last_login 
        timestamp_with_time_zone created_at 
        timestamp_with_time_zone updated_at 
        boolean is_shadow 
        jsonb allowed_shadow_users 
        timestamp_with_time_zone last_task_assignment_at 
    }
    visits_actions {
        uuid id PK
        uuid patient_id FK
        uuid visit_id FK
        varchar created_by_id FK
        varchar acted_by_id FK
        uuid task_type_id FK
        varchar action_type 
        varchar status 
        varchar title 
        text description 
        varchar urgency 
        integer revenue_potential 
        varchar source 
        text evidence 
        timestamp_with_time_zone due_date 
        uuid associated_appointment_id 
        timestamp_with_time_zone created_at 
        timestamp_with_time_zone updated_at 
        uuid workflow_id FK
        varchar workflow_type 
        varchar workflow_status 
        varchar workflow_sub_status 
        varchar workflow_secondary_status 
        varchar workflow_secondary_sub_status 
        date follow_up_date 
        timestamp_with_time_zone status_action_date 
        varchar agent_worked_status 
        timestamp_with_time_zone agent_worked_at 
        varchar agent_id 
        timestamp_without_time_zone first_level_assigned_at 
        boolean is_fitness_case 
        varchar transfer_doctor_name 
        timestamp_with_time_zone transferred_at 
        varchar transferred_by_id FK
    }
    users ||--o{ appointments : "cancelled_by_id"
    patients ||--o{ appointments : "patient_id"
    appointments ||--o{ appointments : "rescheduled_from_id"
    patient_visits ||--o{ appointments : "visit_id"
    users ||--o{ call_history : "created_by_id"
    patients ||--o{ call_history : "patient_id"
    hospitals ||--o{ centers : "hospital_id"
    visits_actions ||--o{ patient_schedules : "visit_action_id"
    users ||--o{ patient_schedules : "created_by_id"
    patients ||--o{ patient_schedules : "patient_id"
    patients ||--o{ patient_visits : "patient_id"
    prescriptions ||--o{ patient_visits : "prescription_id"
    users ||--o{ patients : "agent_id"
    centers ||--o{ patients : "center_id"
    centers ||--o{ prescriptions : "center_id"
    patients ||--o{ prescriptions : "patient_id"
    users ||--o{ prescriptions : "processed_by"
    centers ||--o{ users : "center_id"
    users ||--o{ visits_actions : "acted_by_id"
    patients ||--o{ visits_actions : "patient_id"
    patient_visits ||--o{ visits_actions : "visit_id"
```

## Detailed Tables Structure

---
### Table: `alembic_version`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **version_num** | `character varying` | NO | `-` | `PRIMARY KEY` |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `alembic_version_pkc` | `CREATE UNIQUE INDEX alembic_version_pkc ON public.alembic_version USING btree (version_num)` |

---
### Table: `analytics_daily_summary`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **center_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ centers(id)` |
| **user_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **date** | `date` | NO | `-` | - |
| **metric_type** | `character varying` | NO | `-` | - |
| **total_count** | `integer` | NO | `-` | - |
| **completed_count** | `integer` | NO | `-` | - |
| **pending_count** | `integer` | NO | `-` | - |
| **failed_count** | `integer` | NO | `-` | - |
| **average_completion_time** | `integer` | YES | `-` | - |
| **median_completion_time** | `integer` | YES | `-` | - |
| **min_completion_time** | `integer` | YES | `-` | - |
| **max_completion_time** | `integer` | YES | `-` | - |
| **average_quality_score** | `double precision` | YES | `-` | - |
| **success_rate** | `double precision` | YES | `-` | - |
| **metrics** | `jsonb` | NO | `-` | - |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `analytics_daily_summary_pkey` | `CREATE UNIQUE INDEX analytics_daily_summary_pkey ON public.analytics_daily_summary USING btree (id)` |
| `ix_analytics_daily_summary_center_id` | `CREATE INDEX ix_analytics_daily_summary_center_id ON public.analytics_daily_summary USING btree (center_id)` |
| `ix_analytics_daily_summary_date` | `CREATE INDEX ix_analytics_daily_summary_date ON public.analytics_daily_summary USING btree (date)` |
| `ix_analytics_daily_summary_metric_type` | `CREATE INDEX ix_analytics_daily_summary_metric_type ON public.analytics_daily_summary USING btree (metric_type)` |
| `ix_analytics_daily_summary_user_id` | `CREATE INDEX ix_analytics_daily_summary_user_id ON public.analytics_daily_summary USING btree (user_id)` |

---
### Table: `analytics_events`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **center_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ centers(id)` |
| **event_type** | `character varying` | NO | `-` | - |
| **entity_type** | `character varying` | NO | `-` | - |
| **entity_id** | `uuid` | NO | `-` | - |
| **user_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **event_data** | `jsonb` | NO | `-` | - |
| **session_id** | `character varying` | YES | `-` | - |
| **ip_address** | `inet` | YES | `-` | - |
| **user_agent** | `text` | YES | `-` | - |
| **occurred_at** | `timestamp without time zone` | NO | `-` | - |
| **date_partition** | `date` | NO | `-` | - |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `analytics_events_pkey` | `CREATE UNIQUE INDEX analytics_events_pkey ON public.analytics_events USING btree (id)` |
| `ix_analytics_events_center_id` | `CREATE INDEX ix_analytics_events_center_id ON public.analytics_events USING btree (center_id)` |
| `ix_analytics_events_date_partition` | `CREATE INDEX ix_analytics_events_date_partition ON public.analytics_events USING btree (date_partition)` |
| `ix_analytics_events_entity_id` | `CREATE INDEX ix_analytics_events_entity_id ON public.analytics_events USING btree (entity_id)` |
| `ix_analytics_events_entity_type` | `CREATE INDEX ix_analytics_events_entity_type ON public.analytics_events USING btree (entity_type)` |
| `ix_analytics_events_event_type` | `CREATE INDEX ix_analytics_events_event_type ON public.analytics_events USING btree (event_type)` |
| `ix_analytics_events_occurred_at` | `CREATE INDEX ix_analytics_events_occurred_at ON public.analytics_events USING btree (occurred_at)` |
| `ix_analytics_events_user_id` | `CREATE INDEX ix_analytics_events_user_id ON public.analytics_events USING btree (user_id)` |

---
### Table: `appointments`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **patient_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ patients(id)` |
| **visit_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ patient_visits(id)` |
| **doctor_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ doctors(id)` |
| **appointment_date** | `timestamp with time zone` | YES | `-` | - |
| **created_by_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |
| **appointment_code** | `character varying` | YES | `-` | - |
| **notes** | `text` | YES | `-` | - |
| **urgency** | `character varying` | YES | `-` | - |
| **revenue_potential** | `integer` | YES | `-` | - |
| **workflow_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ workflows(id)` |
| **status** | `USER-DEFINED` | YES | `-` | - |
| **rescheduled_from_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ appointments(id)` |
| **reschedule_count** | `integer` | NO | `-` | - |
| **completed_at** | `timestamp with time zone` | YES | `-` | - |
| **completed_by_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **cancelled_at** | `timestamp with time zone` | YES | `-` | - |
| **cancelled_by_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **cancellation_reason** | `text` | YES | `-` | - |
| **no_show_at** | `timestamp with time zone` | YES | `-` | - |
| **marked_by_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `appointments_pkey` | `CREATE UNIQUE INDEX appointments_pkey ON public.appointments USING btree (id)` |
| `idx_appointments_cancelled_at` | `CREATE INDEX idx_appointments_cancelled_at ON public.appointments USING btree (cancelled_at)` |
| `idx_appointments_completed_at` | `CREATE INDEX idx_appointments_completed_at ON public.appointments USING btree (completed_at)` |
| `idx_appointments_rescheduled_from` | `CREATE INDEX idx_appointments_rescheduled_from ON public.appointments USING btree (rescheduled_from_id)` |
| `ix_appointments_appointment_code` | `CREATE UNIQUE INDEX ix_appointments_appointment_code ON public.appointments USING btree (appointment_code)` |
| `ix_appointments_workflow_id` | `CREATE INDEX ix_appointments_workflow_id ON public.appointments USING btree (workflow_id)` |

---
### Table: `audit_logs`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **center_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ centers(id)` |
| **action** | `character varying` | NO | `-` | - |
| **entity_type** | `character varying` | NO | `-` | - |
| **entity_id** | `uuid` | YES | `-` | - |
| **user_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **user_email** | `character varying` | YES | `-` | - |
| **old_values** | `jsonb` | NO | `-` | - |
| **new_values** | `jsonb` | NO | `-` | - |
| **changes** | `jsonb` | NO | `-` | - |
| **ip_address** | `character varying` | YES | `-` | - |
| **user_agent** | `text` | YES | `-` | - |
| **request_id** | `character varying` | YES | `-` | - |
| **description** | `text` | YES | `-` | - |
| **data** | `jsonb` | NO | `-` | - |
| **status** | `character varying` | NO | `-` | - |
| **error_message** | `text` | YES | `-` | - |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `audit_logs_pkey` | `CREATE UNIQUE INDEX audit_logs_pkey ON public.audit_logs USING btree (id)` |
| `ix_audit_logs_action` | `CREATE INDEX ix_audit_logs_action ON public.audit_logs USING btree (action)` |
| `ix_audit_logs_center_id` | `CREATE INDEX ix_audit_logs_center_id ON public.audit_logs USING btree (center_id)` |
| `ix_audit_logs_entity_id` | `CREATE INDEX ix_audit_logs_entity_id ON public.audit_logs USING btree (entity_id)` |
| `ix_audit_logs_entity_type` | `CREATE INDEX ix_audit_logs_entity_type ON public.audit_logs USING btree (entity_type)` |
| `ix_audit_logs_user_id` | `CREATE INDEX ix_audit_logs_user_id ON public.audit_logs USING btree (user_id)` |

---
### Table: `bulk_import_batches`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **center_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ centers(id)` |
| **created_by_id** | `character varying` | NO | `-` | `FOREIGN KEY ➔ users(id)` |
| **workflow_code** | `character varying` | NO | `'opd'::character varying` | - |
| **total_visits** | `integer` | NO | `0` | - |
| **processed_count** | `integer` | NO | `0` | - |
| **failed_count** | `integer` | NO | `0` | - |
| **status** | `character varying` | NO | `'pending'::character varying` | - |
| **errors** | `jsonb` | YES | `-` | - |
| **import_metadata** | `jsonb` | YES | `-` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |
| **skipped_count** | `integer` | NO | `0` | - |
| **skipped** | `jsonb` | YES | `-` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `bulk_import_batches_pkey` | `CREATE UNIQUE INDEX bulk_import_batches_pkey ON public.bulk_import_batches USING btree (id)` |
| `ix_bulk_import_batches_center_id` | `CREATE INDEX ix_bulk_import_batches_center_id ON public.bulk_import_batches USING btree (center_id)` |
| `ix_bulk_import_batches_created_by_id` | `CREATE INDEX ix_bulk_import_batches_created_by_id ON public.bulk_import_batches USING btree (created_by_id)` |
| `ix_bulk_import_batches_status` | `CREATE INDEX ix_bulk_import_batches_status ON public.bulk_import_batches USING btree (status)` |

---
### Table: `call_derived_analytics`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `gen_random_uuid()` | `PRIMARY KEY` |
| **call_history_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ call_history(id)` |
| **patient_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ patients(id)` |
| **journey_stage** | `text` | NO | `-` | - |
| **package_interest** | `text` | NO | `-` | - |
| **payment_mode** | `text` | NO | `-` | - |
| **revenue_segment** | `text` | NO | `-` | - |
| **blocker_code** | `text` | NO | `-` | - |
| **next_action_type** | `text` | NO | `-` | - |
| **next_action_date** | `date` | YES | `-` | - |
| **next_action_window** | `text` | NO | `-` | - |
| **commitment_level** | `text` | NO | `-` | - |
| **churn_risk** | `text` | NO | `-` | - |
| **conversion_flag** | `boolean` | NO | `-` | - |
| **follow_up_required** | `boolean` | NO | `-` | - |
| **priority_score** | `integer` | NO | `-` | - |
| **is_pregnant** | `boolean` | YES | `-` | - |
| **has_scans_booked** | `boolean` | YES | `-` | - |
| **has_delivery_booked** | `boolean` | YES | `-` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |
| **derived_payload** | `jsonb` | NO | `'{}'::jsonb` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `call_derived_analytics_call_history_id_key` | `CREATE UNIQUE INDEX call_derived_analytics_call_history_id_key ON public.call_derived_analytics USING btree (call_history_id)` |
| `call_derived_analytics_pkey` | `CREATE UNIQUE INDEX call_derived_analytics_pkey ON public.call_derived_analytics USING btree (id)` |
| `ix_call_derived_call_history` | `CREATE INDEX ix_call_derived_call_history ON public.call_derived_analytics USING btree (call_history_id)` |
| `ix_call_derived_payload_gin` | `CREATE INDEX ix_call_derived_payload_gin ON public.call_derived_analytics USING gin (derived_payload) WHERE (derived_payload IS NOT NULL)` |

---
### Table: `call_history`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **patient_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ patients(id)` |
| **created_by_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **call_status** | `character varying` | YES | `-` | - |
| **call_reason** | `character varying` | YES | `-` | - |
| **call_sub_reason** | `character varying` | YES | `-` | - |
| **remarks** | `text` | YES | `-` | - |
| **follow_up_date** | `timestamp with time zone` | YES | `-` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |
| **workflow_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ workflows(id)` |
| **meta_data** | `jsonb` | YES | `-` | - |
| **entity_type** | `character varying` | YES | `-` | - |
| **escalation_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ disposition_escalations(id)` |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `call_history_pkey` | `CREATE UNIQUE INDEX call_history_pkey ON public.call_history USING btree (id)` |
| `ix_call_history_workflow_created` | `CREATE INDEX ix_call_history_workflow_created ON public.call_history USING btree (workflow_id, created_at)` |
| `ix_call_history_patient_created` | `CREATE INDEX ix_call_history_patient_created ON public.call_history USING btree (patient_id, created_at)` |
| `ix_call_history_created_by_created` | `CREATE INDEX ix_call_history_created_by_created ON public.call_history USING btree (created_by_id, created_at) WHERE (created_by_id IS NOT NULL)` |
| `ix_call_history_meta_data_gin` | `CREATE INDEX ix_call_history_meta_data_gin ON public.call_history USING gin (meta_data) WHERE (meta_data IS NOT NULL)` |
| `ix_call_history_workflow_id` | `CREATE INDEX ix_call_history_workflow_id ON public.call_history USING btree (workflow_id)` |
| `ix_call_history_escalation_id` | `CREATE INDEX ix_call_history_escalation_id ON public.call_history USING btree (escalation_id) WHERE (escalation_id IS NOT NULL)` |

---
### Table: `centers`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **hospital_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ hospitals(id)` |
| **name** | `character varying` | NO | `-` | - |
| **description** | `text` | YES | `-` | - |
| **email** | `character varying` | YES | `-` | - |
| **phone** | `character varying` | YES | `-` | - |
| **operating_hours** | `jsonb` | NO | `-` | - |
| **specialties** | `jsonb` | NO | `-` | - |
| **settings** | `jsonb` | NO | `-` | - |
| **is_active** | `boolean` | NO | `-` | - |
| **version** | `integer` | NO | `-` | - |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `centers_pkey` | `CREATE UNIQUE INDEX centers_pkey ON public.centers USING btree (id)` |
| `ix_centers_hospital_id` | `CREATE INDEX ix_centers_hospital_id ON public.centers USING btree (hospital_id)` |
| `ix_centers_name` | `CREATE INDEX ix_centers_name ON public.centers USING btree (name)` |

---
### Table: `departments`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **name** | `character varying` | NO | `-` | - |
| **description** | `text` | YES | `-` | - |
| **is_active** | `boolean` | NO | `-` | - |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `departments_name_key` | `CREATE UNIQUE INDEX departments_name_key ON public.departments USING btree (name)` |
| `departments_pkey` | `CREATE UNIQUE INDEX departments_pkey ON public.departments USING btree (id)` |

---
### Table: `disposition_escalation_attachments`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `gen_random_uuid()` | `PRIMARY KEY` |
| **escalation_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ disposition_escalations(id)` |
| **uploaded_by** | `character varying` | NO | `-` | `FOREIGN KEY ➔ users(id)` |
| **original_filename** | `character varying` | NO | `-` | - |
| **storage_path** | `character varying` | NO | `-` | - |
| **bucket_name** | `character varying` | NO | `-` | - |
| **mime_type** | `character varying` | NO | `-` | - |
| **file_size** | `integer` | NO | `-` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `disposition_escalation_attachments_pkey` | `CREATE UNIQUE INDEX disposition_escalation_attachments_pkey ON public.disposition_escalation_attachments USING btree (id)` |
| `ix_dea_escalation_id` | `CREATE INDEX ix_dea_escalation_id ON public.disposition_escalation_attachments USING btree (escalation_id)` |

---
### Table: `disposition_escalation_configs`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `gen_random_uuid()` | `PRIMARY KEY` |
| **center_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ centers(id)` |
| **escalation_type** | `USER-DEFINED` | NO | `-` | - |
| **handler_user_id** | `character varying` | NO | `-` | `FOREIGN KEY ➔ users(id)` |
| **tat_minutes** | `integer` | NO | `120` | - |
| **is_active** | `boolean` | NO | `true` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |
| **breach_notification_user_ids** | `jsonb` | YES | `'[]'::jsonb` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `disposition_escalation_configs_pkey` | `CREATE UNIQUE INDEX disposition_escalation_configs_pkey ON public.disposition_escalation_configs USING btree (id)` |
| `ix_disposition_config_center_id` | `CREATE INDEX ix_disposition_config_center_id ON public.disposition_escalation_configs USING btree (center_id)` |
| `ix_disposition_config_handler` | `CREATE INDEX ix_disposition_config_handler ON public.disposition_escalation_configs USING btree (handler_user_id)` |
| `uq_disposition_config` | `CREATE UNIQUE INDEX uq_disposition_config ON public.disposition_escalation_configs USING btree (center_id, escalation_type)` |
| `ix_disposition_config_center_type` | `CREATE INDEX ix_disposition_config_center_type ON public.disposition_escalation_configs USING btree (center_id, escalation_type)` |

---
### Table: `disposition_escalation_events`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `gen_random_uuid()` | `PRIMARY KEY` |
| **escalation_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ disposition_escalations(id)` |
| **event_type** | `USER-DEFINED` | NO | `-` | - |
| **actor_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **actor_role** | `USER-DEFINED` | NO | `-` | - |
| **payload** | `jsonb` | YES | `-` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `disposition_escalation_events_pkey` | `CREATE UNIQUE INDEX disposition_escalation_events_pkey ON public.disposition_escalation_events USING btree (id)` |
| `ix_dee_escalation_id` | `CREATE INDEX ix_dee_escalation_id ON public.disposition_escalation_events USING btree (escalation_id)` |
| `ix_dee_escalation_created` | `CREATE INDEX ix_dee_escalation_created ON public.disposition_escalation_events USING btree (escalation_id, created_at)` |

---
### Table: `disposition_escalation_nudges`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `gen_random_uuid()` | `PRIMARY KEY` |
| **escalation_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ disposition_escalations(id)` |
| **sent_by** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **sent_by_role** | `USER-DEFINED` | NO | `-` | - |
| **sent_to** | `character varying` | NO | `-` | `FOREIGN KEY ➔ users(id)` |
| **message** | `text` | YES | `-` | - |
| **channel** | `USER-DEFINED` | NO | `'push'::disposition_nudge_channel` | - |
| **delivery_status** | `USER-DEFINED` | NO | `'pending'::disposition_nudge_delivery_status` | - |
| **response_text** | `text` | YES | `-` | - |
| **responded_at** | `timestamp with time zone` | YES | `-` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `disposition_escalation_nudges_pkey` | `CREATE UNIQUE INDEX disposition_escalation_nudges_pkey ON public.disposition_escalation_nudges USING btree (id)` |
| `ix_den_escalation_id` | `CREATE INDEX ix_den_escalation_id ON public.disposition_escalation_nudges USING btree (escalation_id)` |
| `ix_den_sent_to` | `CREATE INDEX ix_den_sent_to ON public.disposition_escalation_nudges USING btree (sent_to)` |

---
### Table: `disposition_escalations`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `gen_random_uuid()` | `PRIMARY KEY` |
| **center_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ centers(id)` |
| **patient_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ patients(id)` |
| **encounter_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ patient_visits(id)` |
| **escalation_type** | `USER-DEFINED` | NO | `-` | - |
| **doctor_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ doctors(id)` |
| **created_by** | `character varying` | NO | `-` | `FOREIGN KEY ➔ users(id)` |
| **assigned_to** | `character varying` | NO | `-` | `FOREIGN KEY ➔ users(id)` |
| **config_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ disposition_escalation_configs(id)` |
| **status** | `USER-DEFINED` | NO | `'open'::disposition_escalation_status` | - |
| **tat_deadline** | `timestamp with time zone` | NO | `-` | - |
| **breached_at** | `timestamp with time zone` | YES | `-` | - |
| **resolved_at** | `timestamp with time zone` | YES | `-` | - |
| **resolution_note** | `text` | YES | `-` | - |
| **cxo_escalated** | `boolean` | NO | `false` | - |
| **cxo_escalated_at** | `timestamp with time zone` | YES | `-` | - |
| **nudge_count** | `integer` | NO | `0` | - |
| **warning_sent** | `boolean` | NO | `false` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |
| **remarks** | `text` | YES | `-` | - |
| **follow_up_at** | `timestamp with time zone` | YES | `-` | - |
| **not_connected_at** | `timestamp with time zone` | YES | `-` | - |
| **original_agent_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `disposition_escalations_pkey` | `CREATE UNIQUE INDEX disposition_escalations_pkey ON public.disposition_escalations USING btree (id)` |
| `ix_de_center_id` | `CREATE INDEX ix_de_center_id ON public.disposition_escalations USING btree (center_id)` |
| `ix_de_patient_id` | `CREATE INDEX ix_de_patient_id ON public.disposition_escalations USING btree (patient_id)` |
| `ix_de_status` | `CREATE INDEX ix_de_status ON public.disposition_escalations USING btree (status)` |
| `ix_de_center_status_assigned` | `CREATE INDEX ix_de_center_status_assigned ON public.disposition_escalations USING btree (center_id, status, assigned_to)` |
| `ix_de_center_status_deadline` | `CREATE INDEX ix_de_center_status_deadline ON public.disposition_escalations USING btree (center_id, status, tat_deadline)` |
| `ix_de_center_status_created` | `CREATE INDEX ix_de_center_status_created ON public.disposition_escalations USING btree (center_id, status, created_at)` |
| `ix_de_original_agent_id` | `CREATE INDEX ix_de_original_agent_id ON public.disposition_escalations USING btree (original_agent_id) WHERE (original_agent_id IS NOT NULL)` |
| `uix_disp_esc_active_per_patient_type` | `CREATE UNIQUE INDEX uix_disp_esc_active_per_patient_type ON public.disposition_escalations USING btree (patient_id, escalation_type) WHERE (status <> ALL (ARRAY['resolved'::disposition_escalation_status, 'not_interested'::disposition_escalation_status]))` |

---
### Table: `doc_map_assignment_audit`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `bigint` | NO | `nextval('doc_map_assignment_audit_id_seq'::regclass)` | `PRIMARY KEY` |
| **patient_id** | `uuid` | NO | `-` | - |
| **new_agent** | `character varying` | NO | `-` | - |
| **case_used** | `character varying` | NO | `-` | - |
| **changed_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `doc_map_assignment_audit_pkey` | `CREATE UNIQUE INDEX doc_map_assignment_audit_pkey ON public.doc_map_assignment_audit USING btree (id)` |
| `idx_doc_map_audit_patient` | `CREATE INDEX idx_doc_map_audit_patient ON public.doc_map_assignment_audit USING btree (patient_id)` |
| `idx_doc_map_audit_changed_at` | `CREATE INDEX idx_doc_map_audit_changed_at ON public.doc_map_assignment_audit USING btree (changed_at)` |

---
### Table: `doctor_coordinator_mappings`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `gen_random_uuid()` | `PRIMARY KEY` |
| **doctor_name** | `character varying` | NO | `-` | - |
| **coordinator_user_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **center_id** | `uuid` | YES | `-` | - |
| **is_active** | `boolean` | YES | `true` | - |
| **created_at** | `timestamp with time zone` | YES | `now()` | - |
| **updated_at** | `timestamp with time zone` | YES | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `doctor_coordinator_mappings_pkey` | `CREATE UNIQUE INDEX doctor_coordinator_mappings_pkey ON public.doctor_coordinator_mappings USING btree (id)` |
| `idx_dcm_doctor_name` | `CREATE INDEX idx_dcm_doctor_name ON public.doctor_coordinator_mappings USING btree (lower((doctor_name)::text))` |
| `idx_dcm_center` | `CREATE INDEX idx_dcm_center ON public.doctor_coordinator_mappings USING btree (center_id)` |

---
### Table: `doctors`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **name** | `character varying` | NO | `-` | - |
| **department_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ departments(id)` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `doctors_pkey` | `CREATE UNIQUE INDEX doctors_pkey ON public.doctors USING btree (id)` |

---
### Table: `escalation_configs`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp without time zone` | NO | `now()` | - |
| **updated_at** | `timestamp without time zone` | NO | `now()` | - |
| **config_key** | `character varying` | NO | `-` | - |
| **config_value** | `jsonb` | NO | `-` | - |
| **description** | `text` | YES | `-` | - |
| **is_active** | `boolean` | NO | `true` | - |
| **version** | `character varying` | NO | `'1.0'::character varying` | - |
| **updated_by** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `escalation_configs_config_key_key` | `CREATE UNIQUE INDEX escalation_configs_config_key_key ON public.escalation_configs USING btree (config_key)` |
| `escalation_configs_pkey` | `CREATE UNIQUE INDEX escalation_configs_pkey ON public.escalation_configs USING btree (id)` |
| `ix_escalation_config_config_key` | `CREATE INDEX ix_escalation_config_config_key ON public.escalation_configs USING btree (config_key)` |

---
### Table: `escalation_email_replies`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **escalation_id** | `character varying` | NO | `-` | `FOREIGN KEY ➔ escalations(escalation_id)` |
| **from_email** | `character varying` | NO | `-` | - |
| **to_emails** | `ARRAY` | YES | `-` | - |
| **subject** | `text` | YES | `-` | - |
| **body** | `text` | NO | `-` | - |
| **message_id** | `character varying` | YES | `-` | - |
| **in_reply_to** | `character varying` | YES | `-` | - |
| **references** | `text` | YES | `-` | - |
| **nlp_analysis** | `jsonb` | YES | `-` | - |
| **received_at** | `timestamp without time zone` | NO | `-` | - |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `escalation_email_replies_message_id_key` | `CREATE UNIQUE INDEX escalation_email_replies_message_id_key ON public.escalation_email_replies USING btree (message_id)` |
| `escalation_email_replies_pkey` | `CREATE UNIQUE INDEX escalation_email_replies_pkey ON public.escalation_email_replies USING btree (id)` |
| `ix_escalation_email_replies_escalation_id` | `CREATE INDEX ix_escalation_email_replies_escalation_id ON public.escalation_email_replies USING btree (escalation_id)` |
| `ix_escalation_email_replies_received_at` | `CREATE INDEX ix_escalation_email_replies_received_at ON public.escalation_email_replies USING btree (received_at)` |

---
### Table: `escalation_history`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp without time zone` | NO | `now()` | - |
| **updated_at** | `timestamp without time zone` | NO | `now()` | - |
| **escalation_db_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ escalations(id)` |
| **action** | `character varying` | NO | `-` | - |
| **old_value** | `jsonb` | YES | `-` | - |
| **new_value** | `jsonb` | YES | `-` | - |
| **remarks** | `text` | YES | `-` | - |
| **changed_by** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `escalation_history_pkey` | `CREATE UNIQUE INDEX escalation_history_pkey ON public.escalation_history USING btree (id)` |
| `ix_escalation_history_action` | `CREATE INDEX ix_escalation_history_action ON public.escalation_history USING btree (action)` |
| `ix_escalation_history_escalation_created` | `CREATE INDEX ix_escalation_history_escalation_created ON public.escalation_history USING btree (escalation_db_id, created_at)` |
| `ix_escalation_history_escalation_db_id` | `CREATE INDEX ix_escalation_history_escalation_db_id ON public.escalation_history USING btree (escalation_db_id)` |

---
### Table: `escalation_matrices`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **matrix_key** | `character varying` | NO | `-` | - |
| **version** | `character varying` | NO | `-` | - |
| **matrix** | `jsonb` | NO | `-` | - |
| **department_mapping** | `jsonb` | NO | `-` | - |
| **global_settings** | `jsonb` | NO | `-` | - |
| **is_active** | `boolean` | NO | `-` | - |
| **hospital_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ hospitals(id)` |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `escalation_matrices_pkey` | `CREATE UNIQUE INDEX escalation_matrices_pkey ON public.escalation_matrices USING btree (id)` |
| `ix_escalation_matrices_hospital_id` | `CREATE INDEX ix_escalation_matrices_hospital_id ON public.escalation_matrices USING btree (hospital_id)` |
| `ix_escalation_matrices_matrix_key` | `CREATE UNIQUE INDEX ix_escalation_matrices_matrix_key ON public.escalation_matrices USING btree (matrix_key)` |

---
### Table: `escalation_rule_versions`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **rule_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ escalation_rules(id)` |
| **center_id** | `uuid` | YES | `-` | - |
| **rule_name** | `character varying` | NO | `-` | - |
| **task_type** | `character varying` | NO | `-` | - |
| **conditions** | `jsonb` | NO | `-` | - |
| **escalate_to_role** | `character varying` | YES | `-` | - |
| **escalate_to_user** | `character varying` | YES | `-` | - |
| **notification_template** | `character varying` | YES | `-` | - |
| **is_active** | `boolean` | NO | `-` | - |
| **priority** | `integer` | NO | `-` | - |
| **max_escalation_level** | `integer` | NO | `-` | - |
| **trigger_delay_minutes** | `integer` | NO | `-` | - |
| **cooldown_minutes** | `integer` | NO | `-` | - |
| **actions** | `jsonb` | NO | `-` | - |
| **version** | `integer` | NO | `-` | - |
| **change_reason** | `text` | YES | `-` | - |
| **changed_by** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `escalation_rule_versions_pkey` | `CREATE UNIQUE INDEX escalation_rule_versions_pkey ON public.escalation_rule_versions USING btree (id)` |
| `ix_escalation_rule_versions_rule_id` | `CREATE INDEX ix_escalation_rule_versions_rule_id ON public.escalation_rule_versions USING btree (rule_id)` |
| `ix_escalation_rule_versions_task_type` | `CREATE INDEX ix_escalation_rule_versions_task_type ON public.escalation_rule_versions USING btree (task_type)` |

---
### Table: `escalation_rules`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **center_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ centers(id)` |
| **rule_name** | `character varying` | NO | `-` | - |
| **task_type** | `character varying` | YES | `-` | - |
| **conditions** | `jsonb` | NO | `-` | - |
| **escalate_to_role** | `character varying` | YES | `-` | - |
| **escalate_to_user** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **notification_template** | `character varying` | YES | `-` | - |
| **is_active** | `boolean` | NO | `-` | - |
| **priority** | `integer` | NO | `-` | - |
| **max_escalation_level** | `integer` | YES | `-` | - |
| **trigger_delay_minutes** | `integer` | YES | `-` | - |
| **cooldown_minutes** | `integer` | YES | `-` | - |
| **actions** | `jsonb` | YES | `-` | - |
| **version** | `integer` | YES | `-` | - |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |
| **rule_code** | `character varying` | YES | `-` | - |
| **description** | `text` | YES | `-` | - |
| **escalation_type** | `character varying` | YES | `-` | - |
| **workflow_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ workflows(id)` |
| **department_ids** | `ARRAY` | YES | `-` | - |
| **escalation_matrix** | `jsonb` | NO | `'{}'::jsonb` | - |
| **email_config** | `jsonb` | NO | `'{}'::jsonb` | - |
| **sla_hours** | `integer` | YES | `-` | - |
| **auto_resolve_on_status_change** | `boolean` | NO | `false` | - |
| **auto_resolve_statuses** | `ARRAY` | YES | `-` | - |
| **created_by** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **updated_by** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `escalation_rules_pkey` | `CREATE UNIQUE INDEX escalation_rules_pkey ON public.escalation_rules USING btree (id)` |
| `escalation_rules_rule_code_key` | `CREATE UNIQUE INDEX escalation_rules_rule_code_key ON public.escalation_rules USING btree (rule_code)` |
| `ix_escalation_rule_active_priority` | `CREATE INDEX ix_escalation_rule_active_priority ON public.escalation_rules USING btree (is_active, priority)` |
| `ix_escalation_rule_center_id` | `CREATE INDEX ix_escalation_rule_center_id ON public.escalation_rules USING btree (center_id)` |
| `ix_escalation_rule_escalation_type` | `CREATE INDEX ix_escalation_rule_escalation_type ON public.escalation_rules USING btree (escalation_type)` |
| `ix_escalation_rule_is_active` | `CREATE INDEX ix_escalation_rule_is_active ON public.escalation_rules USING btree (is_active)` |
| `ix_escalation_rule_priority` | `CREATE INDEX ix_escalation_rule_priority ON public.escalation_rules USING btree (priority)` |
| `ix_escalation_rule_rule_code` | `CREATE INDEX ix_escalation_rule_rule_code ON public.escalation_rules USING btree (rule_code)` |
| `ix_escalation_rule_rule_name` | `CREATE INDEX ix_escalation_rule_rule_name ON public.escalation_rules USING btree (rule_name)` |
| `ix_escalation_rule_type_active` | `CREATE INDEX ix_escalation_rule_type_active ON public.escalation_rules USING btree (escalation_type, is_active)` |
| `ix_escalation_rule_workflow_active` | `CREATE INDEX ix_escalation_rule_workflow_active ON public.escalation_rules USING btree (workflow_id, is_active)` |
| `ix_escalation_rule_workflow_id` | `CREATE INDEX ix_escalation_rule_workflow_id ON public.escalation_rules USING btree (workflow_id)` |
| `ix_escalation_rules_center_id` | `CREATE INDEX ix_escalation_rules_center_id ON public.escalation_rules USING btree (center_id)` |
| `ix_escalation_rules_task_type` | `CREATE INDEX ix_escalation_rules_task_type ON public.escalation_rules USING btree (task_type)` |

---
### Table: `escalation_run_states`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **workflow_code** | `character varying` | NO | `-` | - |
| **bucket_code** | `character varying` | NO | `-` | - |
| **run_date** | `timestamp without time zone` | NO | `-` | - |
| **run_time** | `character varying` | NO | `-` | - |
| **total_tasks** | `integer` | NO | `-` | - |
| **breakdown** | `jsonb` | NO | `-` | - |
| **email_sent** | `boolean` | NO | `false` | - |
| **skipped** | `boolean` | NO | `false` | - |
| **skip_reason** | `text` | YES | `-` | - |
| **created_at** | `timestamp without time zone` | NO | `now()` | - |
| **updated_at** | `timestamp without time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `escalation_run_states_pkey` | `CREATE UNIQUE INDEX escalation_run_states_pkey ON public.escalation_run_states USING btree (id)` |
| `ix_escalation_run_state_bucket_code` | `CREATE INDEX ix_escalation_run_state_bucket_code ON public.escalation_run_states USING btree (bucket_code)` |
| `ix_escalation_run_state_date_time` | `CREATE INDEX ix_escalation_run_state_date_time ON public.escalation_run_states USING btree (run_date, run_time)` |
| `ix_escalation_run_state_run_date` | `CREATE INDEX ix_escalation_run_state_run_date ON public.escalation_run_states USING btree (run_date)` |
| `ix_escalation_run_state_workflow_bucket_date` | `CREATE INDEX ix_escalation_run_state_workflow_bucket_date ON public.escalation_run_states USING btree (workflow_code, bucket_code, run_date)` |
| `ix_escalation_run_state_workflow_code` | `CREATE INDEX ix_escalation_run_state_workflow_code ON public.escalation_run_states USING btree (workflow_code)` |

---
### Table: `escalations`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **escalation_id** | `character varying` | NO | `-` | - |
| **uhid** | `character varying` | NO | `-` | - |
| **patient_name** | `character varying` | NO | `-` | - |
| **patient_age** | `character varying` | YES | `-` | - |
| **patient_gender** | `character varying` | YES | `-` | - |
| **patient_number** | `character varying` | YES | `-` | - |
| **consultant_name** | `character varying` | YES | `-` | - |
| **consultant_department** | `character varying` | YES | `-` | - |
| **payor_type** | `character varying` | YES | `-` | - |
| **call_reason** | `character varying` | YES | `-` | - |
| **call_sub_reason** | `character varying` | YES | `-` | - |
| **remarks** | `text` | YES | `-` | - |
| **prescription_images** | `ARRAY` | YES | `-` | - |
| **to_emails** | `ARRAY` | NO | `-` | - |
| **cc_emails** | `ARRAY` | YES | `-` | - |
| **bcc_emails** | `ARRAY` | YES | `-` | - |
| **from_email** | `character varying` | NO | `-` | - |
| **escalation_header** | `character varying` | NO | `-` | - |
| **agent_email** | `character varying` | YES | `-` | - |
| **coordinator_name** | `character varying` | YES | `-` | - |
| **status** | `character varying` | NO | `-` | - |
| **resolved_at** | `timestamp without time zone` | YES | `-` | - |
| **resolved_by** | `character varying` | YES | `-` | - |
| **resolution_remarks** | `text` | YES | `-` | - |
| **resolution_attachment_url** | `text` | YES | `-` | - |
| **auto_resolved** | `boolean` | NO | `-` | - |
| **nlp_confidence** | `double precision` | YES | `-` | - |
| **nlp_keywords** | `ARRAY` | YES | `-` | - |
| **turnaround_time_seconds** | `integer` | YES | `-` | - |
| **turnaround_time_human** | `character varying` | YES | `-` | - |
| **payload** | `jsonb` | NO | `-` | - |
| **email_sent** | `boolean` | NO | `-` | - |
| **email_sent_at** | `timestamp without time zone` | YES | `-` | - |
| **email_error** | `text` | YES | `-` | - |
| **hospital_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ hospitals(id)` |
| **created_by** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |
| **rule_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ escalation_rules(id)` |
| **escalation_type** | `character varying` | YES | `-` | - |
| **trigger_type** | `character varying` | YES | `-` | - |
| **trigger_reason** | `text` | YES | `-` | - |
| **entity_id** | `uuid` | YES | `-` | - |
| **entity_type** | `character varying` | YES | `-` | - |
| **priority** | `character varying` | YES | `-` | - |
| **escalation_level** | `character varying` | NO | `'L1'::character varying` | - |
| **assigned_to** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **assigned_at** | `timestamp without time zone` | YES | `-` | - |
| **due_date** | `timestamp without time zone` | YES | `-` | - |
| **is_overdue** | `boolean` | NO | `false` | - |
| **center_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ centers(id)` |
| **workflow_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ workflows(id)` |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `escalations_pkey` | `CREATE UNIQUE INDEX escalations_pkey ON public.escalations USING btree (id)` |
| `ix_escalation_assigned_status` | `CREATE INDEX ix_escalation_assigned_status ON public.escalations USING btree (assigned_to, status)` |
| `ix_escalation_assigned_to` | `CREATE INDEX ix_escalation_assigned_to ON public.escalations USING btree (assigned_to)` |
| `ix_escalation_center_id` | `CREATE INDEX ix_escalation_center_id ON public.escalations USING btree (center_id)` |
| `ix_escalation_due_date` | `CREATE INDEX ix_escalation_due_date ON public.escalations USING btree (due_date)` |
| `ix_escalation_entity` | `CREATE INDEX ix_escalation_entity ON public.escalations USING btree (entity_type, entity_id)` |
| `ix_escalation_entity_id` | `CREATE INDEX ix_escalation_entity_id ON public.escalations USING btree (entity_id)` |
| `ix_escalation_escalation_type` | `CREATE INDEX ix_escalation_escalation_type ON public.escalations USING btree (escalation_type)` |
| `ix_escalation_is_overdue` | `CREATE INDEX ix_escalation_is_overdue ON public.escalations USING btree (is_overdue)` |
| `ix_escalation_overdue` | `CREATE INDEX ix_escalation_overdue ON public.escalations USING btree (is_overdue, due_date)` |
| `ix_escalation_priority` | `CREATE INDEX ix_escalation_priority ON public.escalations USING btree (priority)` |
| `ix_escalation_rule_id` | `CREATE INDEX ix_escalation_rule_id ON public.escalations USING btree (rule_id)` |
| `ix_escalation_rule_status` | `CREATE INDEX ix_escalation_rule_status ON public.escalations USING btree (rule_id, status)` |
| `ix_escalation_status_priority` | `CREATE INDEX ix_escalation_status_priority ON public.escalations USING btree (status, priority)` |
| `ix_escalation_workflow_id` | `CREATE INDEX ix_escalation_workflow_id ON public.escalations USING btree (workflow_id)` |
| `ix_escalations_call_reason` | `CREATE INDEX ix_escalations_call_reason ON public.escalations USING btree (call_reason)` |
| `ix_escalations_consultant_department` | `CREATE INDEX ix_escalations_consultant_department ON public.escalations USING btree (consultant_department)` |
| `ix_escalations_escalation_id` | `CREATE UNIQUE INDEX ix_escalations_escalation_id ON public.escalations USING btree (escalation_id)` |
| `ix_escalations_hospital_id` | `CREATE INDEX ix_escalations_hospital_id ON public.escalations USING btree (hospital_id)` |
| `ix_escalations_resolved_at` | `CREATE INDEX ix_escalations_resolved_at ON public.escalations USING btree (resolved_at)` |
| `ix_escalations_status` | `CREATE INDEX ix_escalations_status ON public.escalations USING btree (status)` |
| `ix_escalations_uhid` | `CREATE INDEX ix_escalations_uhid ON public.escalations USING btree (uhid)` |

---
### Table: `feature_flags`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **flag_key** | `character varying` | NO | `-` | - |
| **flag_name** | `character varying` | NO | `-` | - |
| **description** | `text` | YES | `-` | - |
| **is_enabled** | `boolean` | NO | `-` | - |
| **is_global** | `boolean` | NO | `-` | - |
| **target_users** | `jsonb` | NO | `-` | - |
| **target_roles** | `jsonb` | NO | `-` | - |
| **config** | `jsonb` | NO | `-` | - |
| **rollout_percentage** | `integer` | NO | `-` | - |
| **environment** | `character varying` | NO | `-` | - |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `feature_flags_pkey` | `CREATE UNIQUE INDEX feature_flags_pkey ON public.feature_flags USING btree (id)` |
| `ix_feature_flags_flag_key` | `CREATE UNIQUE INDEX ix_feature_flags_flag_key ON public.feature_flags USING btree (flag_key)` |

---
### Table: `floor_counsellor_mappings`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `gen_random_uuid()` | `PRIMARY KEY` |
| **department** | `character varying` | NO | `-` | - |
| **opd_code** | `character varying` | NO | `-` | - |
| **floor** | `character varying` | NO | `-` | - |
| **counsellor_user_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **center_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ centers(id)` |
| **is_active** | `boolean` | NO | `true` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `floor_counsellor_mappings_pkey` | `CREATE UNIQUE INDEX floor_counsellor_mappings_pkey ON public.floor_counsellor_mappings USING btree (id)` |
| `idx_floor_counsellor_dept` | `CREATE INDEX idx_floor_counsellor_dept ON public.floor_counsellor_mappings USING btree (lower((department)::text))` |

---
### Table: `hospitals`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **name** | `character varying` | NO | `-` | - |
| **email** | `character varying` | YES | `-` | - |
| **phone** | `character varying` | YES | `-` | - |
| **website** | `character varying` | YES | `-` | - |
| **address** | `jsonb` | NO | `-` | - |
| **settings** | `jsonb` | NO | `-` | - |
| **is_active** | `boolean` | NO | `-` | - |
| **version** | `integer` | NO | `-` | - |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `hospitals_pkey` | `CREATE UNIQUE INDEX hospitals_pkey ON public.hospitals USING btree (id)` |
| `ix_hospitals_name` | `CREATE INDEX ix_hospitals_name ON public.hospitals USING btree (name)` |

---
### Table: `legacy_escalation_rules`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **center_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ centers(id)` |
| **rule_name** | `character varying` | NO | `-` | - |
| **task_type** | `character varying` | NO | `-` | - |
| **conditions** | `jsonb` | NO | `-` | - |
| **escalate_to_role** | `character varying` | YES | `-` | - |
| **escalate_to_user** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **notification_template** | `character varying` | YES | `-` | - |
| **is_active** | `boolean` | NO | `-` | - |
| **priority** | `integer` | NO | `-` | - |
| **max_escalation_level** | `integer` | NO | `-` | - |
| **trigger_delay_minutes** | `integer` | NO | `-` | - |
| **cooldown_minutes** | `integer` | NO | `-` | - |
| **actions** | `jsonb` | NO | `-` | - |
| **version** | `integer` | NO | `-` | - |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `legacy_escalation_rules_pkey` | `CREATE UNIQUE INDEX legacy_escalation_rules_pkey ON public.legacy_escalation_rules USING btree (id)` |
| `ix_legacy_escalation_rules_center_id` | `CREATE INDEX ix_legacy_escalation_rules_center_id ON public.legacy_escalation_rules USING btree (center_id)` |
| `ix_legacy_escalation_rules_task_type` | `CREATE INDEX ix_legacy_escalation_rules_task_type ON public.legacy_escalation_rules USING btree (task_type)` |

---
### Table: `ni_caller_department_mappings`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `gen_random_uuid()` | `PRIMARY KEY` |
| **center_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ centers(id)` |
| **department_pattern** | `character varying` | NO | `-` | - |
| **user_id** | `character varying` | NO | `-` | `FOREIGN KEY ➔ users(id)` |
| **is_fallback** | `boolean` | NO | `false` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `ni_caller_department_mappings_pkey` | `CREATE UNIQUE INDEX ni_caller_department_mappings_pkey ON public.ni_caller_department_mappings USING btree (id)` |
| `idx_ni_caller_dept_mapping_center` | `CREATE INDEX idx_ni_caller_dept_mapping_center ON public.ni_caller_department_mappings USING btree (center_id)` |
| `uq_ni_caller_dept_fallback` | `CREATE UNIQUE INDEX uq_ni_caller_dept_fallback ON public.ni_caller_department_mappings USING btree (center_id) WHERE (is_fallback = true)` |

---
### Table: `notifications`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **user_id** | `character varying` | NO | `-` | `FOREIGN KEY ➔ users(id)` |
| **visit_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ patient_visits(id)` |
| **action_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ visits_actions(id)` |
| **type** | `character varying` | NO | `-` | - |
| **title** | `character varying` | NO | `-` | - |
| **message** | `text` | NO | `-` | - |
| **channels** | `jsonb` | NO | `'["in_app"]'::jsonb` | - |
| **delivery_status** | `jsonb` | NO | `'{}'::jsonb` | - |
| **is_read** | `boolean` | NO | `false` | - |
| **read_at** | `timestamp with time zone` | YES | `-` | - |
| **scheduled_for** | `timestamp with time zone` | NO | `now()` | - |
| **sent_at** | `timestamp with time zone` | YES | `-` | - |
| **priority** | `character varying` | NO | `'medium'::character varying` | - |
| **data** | `jsonb` | NO | `'{}'::jsonb` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `notifications_pkey` | `CREATE UNIQUE INDEX notifications_pkey ON public.notifications USING btree (id)` |
| `ix_notifications_user_id` | `CREATE INDEX ix_notifications_user_id ON public.notifications USING btree (user_id)` |
| `ix_notifications_type` | `CREATE INDEX ix_notifications_type ON public.notifications USING btree (type)` |
| `ix_notifications_is_read` | `CREATE INDEX ix_notifications_is_read ON public.notifications USING btree (is_read)` |
| `ix_notifications_user_is_read` | `CREATE INDEX ix_notifications_user_is_read ON public.notifications USING btree (user_id, is_read)` |
| `ix_notifications_scheduled_for` | `CREATE INDEX ix_notifications_scheduled_for ON public.notifications USING btree (scheduled_for)` |

---
### Table: `nursing_visit_log`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **anc_number** | `bigint` | NO | `nextval('nursing_visit_log_anc_number_seq'::regclass)` | `PRIMARY KEY` |
| **visit_date** | `date` | NO | `-` | - |
| **uhid** | `text` | NO | `-` | - |
| **patient_name** | `text` | NO | `-` | - |
| **guardian_name** | `text` | NO | `-` | - |
| **age** | `smallint` | YES | `-` | - |
| **address** | `text` | NO | `-` | - |
| **phone_number** | `bigint` | YES | `-` | - |
| **occupation** | `text` | YES | `-` | - |
| **lmp** | `date` | YES | `-` | - |
| **edd** | `date` | YES | `-` | - |
| **doctor_name** | `text` | NO | `-` | - |
| **created_at** | `timestamp with time zone` | YES | `now()` | - |
| **updated_at** | `timestamp with time zone` | YES | `now()` | - |
| **doctor_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ doctors(id)` |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `nursing_visit_log_pkey` | `CREATE UNIQUE INDEX nursing_visit_log_pkey ON public.nursing_visit_log USING btree (anc_number)` |

---
### Table: `patient_schedules`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **schedule_code** | `character varying` | NO | `-` | - |
| **schedule_name** | `character varying` | NO | `-` | - |
| **patient_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ patients(id)` |
| **workflow_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ workflows(id)` |
| **task_type_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ task_types(id)` |
| **start_date** | `date` | NO | `-` | - |
| **expected_end_date** | `date` | YES | `-` | - |
| **actual_end_date** | `date` | YES | `-` | - |
| **status** | `character varying` | NO | `-` | - |
| **notes** | `text` | YES | `-` | - |
| **created_by_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **created_at** | `timestamp with time zone` | NO | `CURRENT_TIMESTAMP` | - |
| **updated_at** | `timestamp with time zone` | NO | `CURRENT_TIMESTAMP` | - |
| **start_time** | `time without time zone` | NO | `-` | - |
| **scheduling_type** | `character varying` | NO | `-` | - |
| **total_sessions** | `integer` | NO | `-` | - |
| **gap_days** | `integer` | NO | `-` | - |
| **skip_days** | `ARRAY` | YES | `-` | - |
| **completed_sessions** | `integer` | NO | `-` | - |
| **cancelled_sessions** | `integer` | NO | `-` | - |
| **skipped_sessions** | `integer` | NO | `-` | - |
| **duration_minutes** | `integer` | YES | `-` | - |
| **location** | `character varying` | YES | `-` | - |
| **visit_action_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ visits_actions(id)` |
| **weekly_pattern** | `ARRAY` | YES | `-` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `patient_schedules_pkey` | `CREATE UNIQUE INDEX patient_schedules_pkey ON public.patient_schedules USING btree (id)` |
| `ix_patient_schedules_patient_id` | `CREATE INDEX ix_patient_schedules_patient_id ON public.patient_schedules USING btree (patient_id)` |
| `ix_patient_schedules_schedule_code` | `CREATE UNIQUE INDEX ix_patient_schedules_schedule_code ON public.patient_schedules USING btree (schedule_code)` |
| `ix_patient_schedules_start_date` | `CREATE INDEX ix_patient_schedules_start_date ON public.patient_schedules USING btree (start_date)` |
| `ix_patient_schedules_status` | `CREATE INDEX ix_patient_schedules_status ON public.patient_schedules USING btree (status)` |
| `ix_patient_schedules_task_type_id` | `CREATE INDEX ix_patient_schedules_task_type_id ON public.patient_schedules USING btree (task_type_id)` |
| `ix_patient_schedules_visit_action_id` | `CREATE INDEX ix_patient_schedules_visit_action_id ON public.patient_schedules USING btree (visit_action_id)` |
| `ix_patient_schedules_workflow_id` | `CREATE INDEX ix_patient_schedules_workflow_id ON public.patient_schedules USING btree (workflow_id)` |

---
### Table: `patient_suppression_list`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `gen_random_uuid()` | `PRIMARY KEY` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |
| **uhid** | `character varying` | NO | `-` | - |
| **patient_name** | `character varying` | YES | `-` | - |
| **phone** | `character varying` | YES | `-` | - |
| **source_file** | `character varying` | YES | `-` | - |
| **remarks** | `text` | YES | `-` | - |
| **is_active** | `boolean` | NO | `true` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `patient_suppression_list_pkey` | `CREATE UNIQUE INDEX patient_suppression_list_pkey ON public.patient_suppression_list USING btree (id)` |
| `ix_patient_suppression_list_is_active` | `CREATE INDEX ix_patient_suppression_list_is_active ON public.patient_suppression_list USING btree (is_active)` |
| `ix_patient_suppression_list_uhid` | `CREATE INDEX ix_patient_suppression_list_uhid ON public.patient_suppression_list USING btree (uhid)` |
| `uq_patient_suppression_list_uhid` | `CREATE UNIQUE INDEX uq_patient_suppression_list_uhid ON public.patient_suppression_list USING btree (uhid)` |

---
### Table: `patient_visits`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **patient_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ patients(id)` |
| **doctor_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ doctors(id)` |
| **doctor_name** | `character varying` | YES | `-` | - |
| **visit_date** | `timestamp with time zone` | YES | `-` | - |
| **status** | `character varying` | YES | `-` | - |
| **is_escalated** | `boolean` | YES | `-` | - |
| **escalation_level** | `character varying` | YES | `-` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |
| **prescription_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ prescriptions(id)` |
| **clinical_summary** | `jsonb` | YES | `-` | - |
| **clinical_timeline** | `jsonb` | YES | `-` | - |
| **workflow_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ workflows(id)` |
| **department** | `character varying` | YES | `-` | - |
| **ip_progression_summary** | `jsonb` | YES | `-` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `patient_visits_pkey` | `CREATE UNIQUE INDEX patient_visits_pkey ON public.patient_visits USING btree (id)` |
| `idx_patient_visits_patient_workflow` | `CREATE INDEX idx_patient_visits_patient_workflow ON public.patient_visits USING btree (patient_id, workflow_id)` |
| `ix_patient_visits_workflow_id` | `CREATE INDEX ix_patient_visits_workflow_id ON public.patient_visits USING btree (workflow_id)` |

---
### Table: `patients`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **center_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ centers(id)` |
| **agent_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **uhid** | `character varying` | NO | `-` | - |
| **name** | `character varying` | NO | `-` | - |
| **phone** | `character varying` | YES | `-` | - |
| **phone_captured** | `character varying` | YES | `-` | - |
| **secondary_phone** | `character varying` | YES | `-` | - |
| **email** | `character varying` | YES | `-` | - |
| **age** | `character varying` | YES | `-` | - |
| **gender** | `character varying` | YES | `-` | - |
| **is_active** | `boolean` | NO | `-` | - |
| **bookmarked** | `boolean` | YES | `-` | - |
| **agent_worked_status** | `character varying` | YES | `-` | - |
| **clinical_summary** | `jsonb` | YES | `-` | - |
| **follow_up_date** | `date` | YES | `-` | - |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |
| **created_by_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **client_uhid** | `character varying` | YES | `-` | - |
| **workflow_status** | `character varying` | YES | `-` | - |
| **workflow_sub_status** | `character varying` | YES | `-` | - |
| **clinical_timeline** | `jsonb` | YES | `-` | - |
| **clinical_timeline_by_visits** | `jsonb` | YES | `-` | - |
| **workflow_secondary_status** | `character varying` | YES | `-` | - |
| **workflow_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ workflows(id)` |
| **stage** | `character varying` | YES | `-` | - |
| **status_action_date** | `timestamp with time zone` | YES | `-` | - |
| **workflow_type** | `character varying` | YES | `-` | - |
| **workflow_secondary_sub_status** | `character varying` | YES | `-` | - |
| **agent_worked_at** | `timestamp with time zone` | YES | `-` | - |
| **risk_category** | `character varying` | YES | `-` | - |
| **last_visit_date** | `date` | YES | `-` | - |
| **last_visit** | `jsonb` | YES | `-` | - |
| **is_verified** | `boolean` | NO | `true` | - |
| **verified_by** | `character varying` | YES | `-` | - |
| **last_verified_date** | `timestamp with time zone` | YES | `-` | - |
| **ip_progression_summary** | `jsonb` | YES | `-` | - |
| **care_plan_filters** | `jsonb` | YES | `-` | - |
| **search_vector** | `tsvector` | YES | `-` | - |
| **counselling_done** | `boolean` | YES | `false` | - |
| **package_taken** | `boolean` | YES | `false` | - |
| **first_visit** | `boolean` | YES | `false` | - |
| **previously_not_interested** | `boolean` | NO | `false` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `patients_pkey` | `CREATE UNIQUE INDEX patients_pkey ON public.patients USING btree (id)` |
| `idx_patient_agent_active` | `CREATE INDEX idx_patient_agent_active ON public.patients USING btree (agent_id, is_active)` |
| `idx_patient_center_active` | `CREATE INDEX idx_patient_center_active ON public.patients USING btree (center_id, is_active)` |
| `idx_patient_name_trgm` | `CREATE INDEX idx_patient_name_trgm ON public.patients USING gin (name gin_trgm_ops)` |
| `idx_patients_agent_id` | `CREATE INDEX idx_patients_agent_id ON public.patients USING btree (agent_id)` |
| `idx_patients_agent_id_active` | `CREATE INDEX idx_patients_agent_id_active ON public.patients USING btree (agent_id) WHERE (is_active = true)` |
| `idx_patients_agent_worked` | `CREATE INDEX idx_patients_agent_worked ON public.patients USING btree (agent_worked_status, agent_worked_at)` |
| `idx_patients_name` | `CREATE INDEX idx_patients_name ON public.patients USING btree (name)` |
| `idx_patients_agent_workflow_status` | `CREATE INDEX idx_patients_agent_workflow_status ON public.patients USING btree (agent_id, workflow_status) WHERE ((is_active = true) AND (agent_id IS NOT NULL))` |
| `idx_patients_booking_bucket` | `CREATE INDEX idx_patients_booking_bucket ON public.patients USING btree (workflow_status, follow_up_date) WHERE (((workflow_status)::text = 'booking'::text) AND (is_active = true))` |
| `idx_patients_center_id_active` | `CREATE INDEX idx_patients_center_id_active ON public.patients USING btree (center_id) WHERE (is_active = true)` |
| `idx_patients_center_workflow_status` | `CREATE INDEX idx_patients_center_workflow_status ON public.patients USING btree (center_id, workflow_status) WHERE ((is_active = true) AND (center_id IS NOT NULL))` |
| `idx_patients_client_uhid` | `CREATE INDEX idx_patients_client_uhid ON public.patients USING btree (client_uhid) WHERE (client_uhid IS NOT NULL)` |
| `idx_patients_couldnt_reach_bucket` | `CREATE INDEX idx_patients_couldnt_reach_bucket ON public.patients USING btree (workflow_status, updated_at DESC) WHERE (((workflow_status)::text = 'couldnt_reach'::text) AND (is_active = true))` |
| `idx_patients_follow_up_bucket` | `CREATE INDEX idx_patients_follow_up_bucket ON public.patients USING btree (workflow_status, workflow_secondary_status, follow_up_date) WHERE (((workflow_status)::text = 'follow_up'::text) AND (is_active = true))` |
| `idx_patients_follow_up_date_range` | `CREATE INDEX idx_patients_follow_up_date_range ON public.patients USING btree (follow_up_date) WHERE ((is_active = true) AND (follow_up_date IS NOT NULL))` |
| `idx_patients_fresh_bucket` | `CREATE INDEX idx_patients_fresh_bucket ON public.patients USING btree (workflow_status, created_at DESC) WHERE (((workflow_status)::text = 'new'::text) AND (is_active = true))` |
| `idx_patients_no_number_bucket` | `CREATE INDEX idx_patients_no_number_bucket ON public.patients USING btree (workflow_secondary_status, workflow_secondary_sub_status, created_at DESC) WHERE (((workflow_secondary_status)::text = 'couldnt_reach'::text) AND ((workflow_secondary_sub_status)::text = 'no_number'::text) AND (is_active = true))` |
| `idx_patients_not_interested_bucket` | `CREATE INDEX idx_patients_not_interested_bucket ON public.patients USING btree (workflow_status, status_action_date, updated_at DESC) WHERE (((workflow_status)::text = 'not_interested'::text) AND (is_active = true))` |
| `idx_patients_search_vector` | `CREATE INDEX idx_patients_search_vector ON public.patients USING gin (search_vector)` |
| `idx_patients_status_action_date_range` | `CREATE INDEX idx_patients_status_action_date_range ON public.patients USING btree (status_action_date) WHERE ((is_active = true) AND (status_action_date IS NOT NULL))` |
| `idx_patients_todays_call_bucket` | `CREATE INDEX idx_patients_todays_call_bucket ON public.patients USING btree (follow_up_date, workflow_secondary_status) WHERE (is_active = true)` |
| `idx_patients_workflow_id_status` | `CREATE INDEX idx_patients_workflow_id_status ON public.patients USING btree (workflow_id, workflow_status) WHERE (is_active = true)` |
| `ix_patients_center_id` | `CREATE INDEX ix_patients_center_id ON public.patients USING btree (center_id)` |
| `ix_patients_phone` | `CREATE INDEX ix_patients_phone ON public.patients USING btree (phone)` |
| `ix_patients_phone_captured` | `CREATE INDEX ix_patients_phone_captured ON public.patients USING btree (phone_captured)` |
| `ix_patients_risk_category` | `CREATE INDEX ix_patients_risk_category ON public.patients USING btree (risk_category)` |
| `ix_patients_secondary_phone` | `CREATE INDEX ix_patients_secondary_phone ON public.patients USING btree (secondary_phone)` |
| `ix_patients_stage` | `CREATE INDEX ix_patients_stage ON public.patients USING btree (stage)` |
| `ix_patients_uhid` | `CREATE UNIQUE INDEX ix_patients_uhid ON public.patients USING btree (uhid)` |
| `ix_patients_workflow_id` | `CREATE INDEX ix_patients_workflow_id ON public.patients USING btree (workflow_id)` |
| `ix_patients_workflow_secondary_status` | `CREATE INDEX ix_patients_workflow_secondary_status ON public.patients USING btree (workflow_secondary_status)` |
| `ix_patients_workflow_secondary_sub_status` | `CREATE INDEX ix_patients_workflow_secondary_sub_status ON public.patients USING btree (workflow_secondary_sub_status)` |
| `ix_patients_workflow_status` | `CREATE INDEX ix_patients_workflow_status ON public.patients USING btree (workflow_status)` |
| `ix_patients_workflow_sub_status` | `CREATE INDEX ix_patients_workflow_sub_status ON public.patients USING btree (workflow_sub_status)` |
| `ix_patients_workflow_type` | `CREATE INDEX ix_patients_workflow_type ON public.patients USING btree (workflow_type)` |

---
### Table: `prescription_files`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **prescription_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ prescriptions(id)` |
| **uploaded_by** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **filename** | `character varying` | NO | `-` | - |
| **original_filename** | `character varying` | YES | `-` | - |
| **file_type** | `character varying` | YES | `-` | - |
| **file_size** | `bigint` | YES | `-` | - |
| **mime_type** | `character varying` | YES | `-` | - |
| **storage_url** | `character varying` | YES | `-` | - |
| **bucket_name** | `character varying` | YES | `-` | - |
| **storage_path** | `character varying` | YES | `-` | - |
| **storage_provider** | `character varying` | YES | `-` | - |
| **processing_status** | `USER-DEFINED` | NO | `-` | - |
| **processing_started_at** | `timestamp without time zone` | YES | `-` | - |
| **processing_completed_at** | `timestamp without time zone` | YES | `-` | - |
| **processing_error** | `text` | YES | `-` | - |
| **extracted_data** | `jsonb` | YES | `-` | - |
| **confidence_score** | `numeric` | YES | `-` | - |
| **extraction_method** | `character varying` | YES | `-` | - |
| **checksum** | `character varying` | YES | `-` | - |
| **is_valid** | `boolean` | NO | `-` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `prescription_files_pkey` | `CREATE UNIQUE INDEX prescription_files_pkey ON public.prescription_files USING btree (id)` |
| `ix_prescription_files_processing_status` | `CREATE INDEX ix_prescription_files_processing_status ON public.prescription_files USING btree (processing_status)` |

---
### Table: `prescriptions`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **center_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ centers(id)` |
| **patient_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ patients(id)` |
| **uploaded_by** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **processed_by** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **prescription_number** | `character varying` | YES | `-` | - |
| **status** | `USER-DEFINED` | NO | `-` | - |
| **ip_admission_advised** | `boolean` | YES | `-` | - |
| **escalation_status** | `character varying` | YES | `-` | - |
| **escalation_level** | `character varying` | YES | `-` | - |
| **escalation_notes** | `text` | YES | `-` | - |
| **form_data** | `jsonb` | NO | `-` | - |
| **extracted_data** | `jsonb` | NO | `-` | - |
| **confidence_score** | `numeric` | YES | `-` | - |
| **extraction_method** | `character varying` | YES | `-` | - |
| **quality_score** | `numeric` | YES | `-` | - |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |
| **patient_form_data** | `jsonb` | YES | `-` | - |
| **is_verified** | `boolean` | NO | `-` | - |
| **verified_by** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **verified_at** | `timestamp without time zone` | YES | `-` | - |
| **prescription_type** | `character varying` | YES | `-` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `prescriptions_pkey` | `CREATE UNIQUE INDEX prescriptions_pkey ON public.prescriptions USING btree (id)` |
| `ix_prescriptions_center_id` | `CREATE INDEX ix_prescriptions_center_id ON public.prescriptions USING btree (center_id)` |
| `ix_prescriptions_form_data_gin` | `CREATE INDEX ix_prescriptions_form_data_gin ON public.prescriptions USING gin (form_data) WHERE (form_data IS NOT NULL)` |
| `ix_prescriptions_is_verified` | `CREATE INDEX ix_prescriptions_is_verified ON public.prescriptions USING btree (is_verified)` |
| `ix_prescriptions_patient_created` | `CREATE INDEX ix_prescriptions_patient_created ON public.prescriptions USING btree (patient_id, created_at) WHERE (patient_id IS NOT NULL)` |
| `ix_prescriptions_patient_id` | `CREATE INDEX ix_prescriptions_patient_id ON public.prescriptions USING btree (patient_id)` |
| `ix_prescriptions_prescription_number` | `CREATE UNIQUE INDEX ix_prescriptions_prescription_number ON public.prescriptions USING btree (prescription_number)` |
| `ix_prescriptions_status` | `CREATE INDEX ix_prescriptions_status ON public.prescriptions USING btree (status)` |
| `ix_prescriptions_uploaded_by_created` | `CREATE INDEX ix_prescriptions_uploaded_by_created ON public.prescriptions USING btree (uploaded_by, created_at) WHERE (uploaded_by IS NOT NULL)` |

---
### Table: `reminders`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **patient_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ patients(id)` |
| **patient_type** | `character varying` | NO | `'ip_recommendation_patient'::character varying` | - |
| **title** | `character varying` | NO | `-` | - |
| **reminder_date** | `timestamp with time zone` | NO | `-` | - |
| **notes** | `text` | YES | `-` | - |
| **user_id** | `character varying` | NO | `-` | `FOREIGN KEY ➔ users(id)` |
| **status** | `character varying` | NO | `'pending'::character varying` | - |
| **completed_at** | `timestamp with time zone` | YES | `-` | - |
| **dismissed_at** | `timestamp with time zone` | YES | `-` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `reminders_pkey` | `CREATE UNIQUE INDEX reminders_pkey ON public.reminders USING btree (id)` |
| `idx_reminders_notes_gin` | `CREATE INDEX idx_reminders_notes_gin ON public.reminders USING gin (notes gin_trgm_ops)` |
| `idx_reminders_patient_status_user` | `CREATE INDEX idx_reminders_patient_status_user ON public.reminders USING btree (patient_id, status, user_id)` |
| `ix_reminders_completed_at` | `CREATE INDEX ix_reminders_completed_at ON public.reminders USING btree (completed_at)` |
| `ix_reminders_dismissed_at` | `CREATE INDEX ix_reminders_dismissed_at ON public.reminders USING btree (dismissed_at)` |
| `ix_reminders_patient_id` | `CREATE INDEX ix_reminders_patient_id ON public.reminders USING btree (patient_id)` |
| `ix_reminders_patient_type` | `CREATE INDEX ix_reminders_patient_type ON public.reminders USING btree (patient_type)` |
| `ix_reminders_reminder_date` | `CREATE INDEX ix_reminders_reminder_date ON public.reminders USING btree (reminder_date)` |
| `ix_reminders_status` | `CREATE INDEX ix_reminders_status ON public.reminders USING btree (status)` |
| `ix_reminders_user_id` | `CREATE INDEX ix_reminders_user_id ON public.reminders USING btree (user_id)` |

---
### Table: `roles`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **name** | `character varying` | NO | `-` | - |
| **display_name** | `character varying` | NO | `-` | - |
| **description** | `text` | YES | `-` | - |
| **role_type** | `character varying` | NO | `-` | - |
| **permissions** | `jsonb` | NO | `-` | - |
| **config** | `jsonb` | NO | `-` | - |
| **is_active** | `boolean` | NO | `-` | - |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `roles_name_key` | `CREATE UNIQUE INDEX roles_name_key ON public.roles USING btree (name)` |
| `roles_pkey` | `CREATE UNIQUE INDEX roles_pkey ON public.roles USING btree (id)` |
| `ix_roles_role_type` | `CREATE INDEX ix_roles_role_type ON public.roles USING btree (role_type)` |

---
### Table: `schedule_adjustments`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **schedule_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ patient_schedules(id)` |
| **occurrence_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ schedule_occurrences(id)` |
| **adjustment_type** | `character varying` | NO | `-` | - |
| **reason** | `text` | YES | `-` | - |
| **adjusted_by_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **created_at** | `timestamp with time zone` | NO | `CURRENT_TIMESTAMP` | - |
| **updated_at** | `timestamp with time zone` | NO | `CURRENT_TIMESTAMP` | - |
| **old_date** | `date` | YES | `-` | - |
| **new_date** | `date` | YES | `-` | - |
| **old_time** | `time without time zone` | YES | `-` | - |
| **new_time** | `time without time zone` | YES | `-` | - |
| **adjusted_at** | `timestamp with time zone` | NO | `-` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `schedule_adjustments_pkey` | `CREATE UNIQUE INDEX schedule_adjustments_pkey ON public.schedule_adjustments USING btree (id)` |
| `ix_schedule_adjustments_occurrence_id` | `CREATE INDEX ix_schedule_adjustments_occurrence_id ON public.schedule_adjustments USING btree (occurrence_id)` |
| `ix_schedule_adjustments_schedule_id` | `CREATE INDEX ix_schedule_adjustments_schedule_id ON public.schedule_adjustments USING btree (schedule_id)` |

---
### Table: `schedule_occurrences`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **schedule_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ patient_schedules(id)` |
| **scheduled_date** | `date` | NO | `-` | - |
| **original_date** | `date` | NO | `-` | - |
| **status** | `character varying` | NO | `-` | - |
| **appointment_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ appointments(id)` |
| **notes** | `text` | YES | `-` | - |
| **completed_at** | `timestamp with time zone` | YES | `-` | - |
| **completed_by_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **created_at** | `timestamp with time zone` | NO | `CURRENT_TIMESTAMP` | - |
| **updated_at** | `timestamp with time zone` | NO | `CURRENT_TIMESTAMP` | - |
| **patient_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ patients(id)` |
| **task_type_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ task_types(id)` |
| **session_number** | `integer` | NO | `-` | - |
| **scheduled_time** | `time without time zone` | NO | `-` | - |
| **original_time** | `time without time zone` | NO | `-` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `schedule_occurrences_pkey` | `CREATE UNIQUE INDEX schedule_occurrences_pkey ON public.schedule_occurrences USING btree (id)` |
| `ix_schedule_occurrences_appointment_id` | `CREATE INDEX ix_schedule_occurrences_appointment_id ON public.schedule_occurrences USING btree (appointment_id)` |
| `ix_schedule_occurrences_patient_id` | `CREATE INDEX ix_schedule_occurrences_patient_id ON public.schedule_occurrences USING btree (patient_id)` |
| `ix_schedule_occurrences_schedule_id` | `CREATE INDEX ix_schedule_occurrences_schedule_id ON public.schedule_occurrences USING btree (schedule_id)` |
| `ix_schedule_occurrences_scheduled_date` | `CREATE INDEX ix_schedule_occurrences_scheduled_date ON public.schedule_occurrences USING btree (scheduled_date)` |
| `ix_schedule_occurrences_status` | `CREATE INDEX ix_schedule_occurrences_status ON public.schedule_occurrences USING btree (status)` |
| `ix_schedule_occurrences_task_type_id` | `CREATE INDEX ix_schedule_occurrences_task_type_id ON public.schedule_occurrences USING btree (task_type_id)` |

---
### Table: `scheduler_logs`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `gen_random_uuid()` | `PRIMARY KEY` |
| **log_type** | `character varying` | NO | `-` | - |
| **operation** | `character varying` | NO | `-` | - |
| **patient_id** | `uuid` | YES | `-` | - |
| **visit_id** | `uuid` | YES | `-` | - |
| **task_id** | `uuid` | YES | `-` | - |
| **reminder_id** | `uuid` | YES | `-` | - |
| **created_by_id** | `character varying` | YES | `-` | - |
| **previous_agent_id** | `character varying` | YES | `-` | - |
| **new_agent_id** | `character varying` | YES | `-` | - |
| **assignment_reason** | `text` | YES | `-` | - |
| **previous_workflow_id** | `uuid` | YES | `-` | - |
| **new_workflow_id** | `uuid` | YES | `-` | - |
| **workflow_change_reason** | `text` | YES | `-` | - |
| **previous_task_type_id** | `uuid` | YES | `-` | - |
| **new_task_type_id** | `uuid` | YES | `-` | - |
| **trigger_type** | `character varying` | YES | `-` | - |
| **trigger_task_title** | `text` | YES | `-` | - |
| **action_type** | `character varying` | YES | `-` | - |
| **reminder_action** | `character varying` | YES | `-` | - |
| **reminder_notes** | `text` | YES | `-` | - |
| **previous_workflow_status** | `character varying` | YES | `-` | - |
| **new_workflow_status** | `character varying` | YES | `-` | - |
| **previous_workflow_secondary_status** | `character varying` | YES | `-` | - |
| **new_workflow_secondary_status** | `character varying` | YES | `-` | - |
| **error_message** | `text` | YES | `-` | - |
| **error_stack** | `text` | YES | `-` | - |
| **error_context** | `jsonb` | YES | `-` | - |
| **batch_id** | `uuid` | YES | `-` | - |
| **execution_time_ms** | `integer` | YES | `-` | - |
| **records_affected** | `integer` | YES | `-` | - |
| **additional_data** | `jsonb` | YES | `-` | - |
| **created_at** | `timestamp without time zone` | YES | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `scheduler_logs_pkey` | `CREATE UNIQUE INDEX scheduler_logs_pkey ON public.scheduler_logs USING btree (id)` |
| `idx_scheduler_logs_batch_id` | `CREATE INDEX idx_scheduler_logs_batch_id ON public.scheduler_logs USING btree (batch_id) WHERE (batch_id IS NOT NULL)` |
| `idx_scheduler_logs_created_at` | `CREATE INDEX idx_scheduler_logs_created_at ON public.scheduler_logs USING btree (created_at)` |
| `idx_scheduler_logs_log_type` | `CREATE INDEX idx_scheduler_logs_log_type ON public.scheduler_logs USING btree (log_type)` |
| `idx_scheduler_logs_new_agent_id` | `CREATE INDEX idx_scheduler_logs_new_agent_id ON public.scheduler_logs USING btree (new_agent_id) WHERE (new_agent_id IS NOT NULL)` |
| `idx_scheduler_logs_patient_id` | `CREATE INDEX idx_scheduler_logs_patient_id ON public.scheduler_logs USING btree (patient_id) WHERE (patient_id IS NOT NULL)` |
| `idx_scheduler_logs_task_id` | `CREATE INDEX idx_scheduler_logs_task_id ON public.scheduler_logs USING btree (task_id) WHERE (task_id IS NOT NULL)` |
| `idx_scheduler_logs_trigger_type` | `CREATE INDEX idx_scheduler_logs_trigger_type ON public.scheduler_logs USING btree (trigger_type) WHERE (trigger_type IS NOT NULL)` |

---
### Table: `status_transitions`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **workflow_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ workflows(id)` |
| **from_status_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ workflow_statuses(id)` |
| **to_status_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ workflow_statuses(id)` |
| **transition_name** | `character varying` | YES | `-` | - |
| **conditions** | `jsonb` | YES | `-` | - |
| **required_fields** | `jsonb` | YES | `-` | - |
| **auto_actions** | `jsonb` | YES | `-` | - |
| **is_allowed** | `boolean` | NO | `-` | - |
| **display_order** | `integer` | NO | `-` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `status_transitions_pkey` | `CREATE UNIQUE INDEX status_transitions_pkey ON public.status_transitions USING btree (id)` |
| `ix_status_transitions_from_status_id` | `CREATE INDEX ix_status_transitions_from_status_id ON public.status_transitions USING btree (from_status_id)` |
| `ix_status_transitions_to_status_id` | `CREATE INDEX ix_status_transitions_to_status_id ON public.status_transitions USING btree (to_status_id)` |
| `ix_status_transitions_workflow_id` | `CREATE INDEX ix_status_transitions_workflow_id ON public.status_transitions USING btree (workflow_id)` |

---
### Table: `system_config`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **hospital_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ hospitals(id)` |
| **config_key** | `character varying` | NO | `-` | - |
| **config_value** | `jsonb` | NO | `-` | - |
| **description** | `text` | YES | `-` | - |
| **is_active** | `boolean` | NO | `-` | - |
| **is_encrypted** | `boolean` | NO | `-` | - |
| **config_type** | `character varying` | NO | `-` | - |
| **environment** | `character varying` | NO | `-` | - |
| **version** | `integer` | NO | `-` | - |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |
| **workflow_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ workflows(id)` |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `system_config_pkey` | `CREATE UNIQUE INDEX system_config_pkey ON public.system_config USING btree (id)` |
| `ix_system_config_config_key` | `CREATE INDEX ix_system_config_config_key ON public.system_config USING btree (config_key)` |
| `ix_system_config_hospital_id` | `CREATE INDEX ix_system_config_hospital_id ON public.system_config USING btree (hospital_id)` |
| `ix_system_config_workflow_id` | `CREATE INDEX ix_system_config_workflow_id ON public.system_config USING btree (workflow_id)` |

---
### Table: `system_config_versions`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **config_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ system_config(id)` |
| **hospital_id** | `uuid` | YES | `-` | - |
| **config_key** | `character varying` | NO | `-` | - |
| **config_value** | `jsonb` | NO | `-` | - |
| **description** | `text` | YES | `-` | - |
| **is_active** | `boolean` | NO | `-` | - |
| **is_encrypted** | `boolean` | NO | `-` | - |
| **config_type** | `character varying` | NO | `-` | - |
| **environment** | `character varying` | NO | `-` | - |
| **version** | `integer` | NO | `-` | - |
| **change_reason** | `text` | YES | `-` | - |
| **changed_by** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `system_config_versions_pkey` | `CREATE UNIQUE INDEX system_config_versions_pkey ON public.system_config_versions USING btree (id)` |
| `ix_system_config_versions_config_id` | `CREATE INDEX ix_system_config_versions_config_id ON public.system_config_versions USING btree (config_id)` |
| `ix_system_config_versions_config_key` | `CREATE INDEX ix_system_config_versions_config_key ON public.system_config_versions USING btree (config_key)` |

---
### Table: `task_snapshots`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **snapshot_date** | `timestamp without time zone` | NO | `-` | - |
| **workflow_code** | `character varying` | NO | `-` | - |
| **bucket_code** | `character varying` | NO | `-` | - |
| **total_tasks** | `integer` | NO | `0` | - |
| **task_breakdown** | `jsonb` | NO | `'{}'::jsonb` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `task_snapshots_pkey` | `CREATE UNIQUE INDEX task_snapshots_pkey ON public.task_snapshots USING btree (id)` |
| `ix_task_snapshots_date_workflow` | `CREATE INDEX ix_task_snapshots_date_workflow ON public.task_snapshots USING btree (snapshot_date, workflow_code)` |
| `ix_task_snapshots_snapshot_date` | `CREATE INDEX ix_task_snapshots_snapshot_date ON public.task_snapshots USING btree (snapshot_date)` |
| `ix_task_snapshots_workflow_code` | `CREATE INDEX ix_task_snapshots_workflow_code ON public.task_snapshots USING btree (workflow_code)` |

---
### Table: `task_transfer_logs`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `gen_random_uuid()` | `PRIMARY KEY` |
| **visit_action_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ visits_actions(id)` |
| **patient_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ patients(id)` |
| **from_agent_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **to_agent_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **doctor_name** | `character varying` | YES | `-` | - |
| **matched_coordinator** | `boolean` | YES | `false` | - |
| **transferred_by_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **created_at** | `timestamp with time zone` | YES | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `task_transfer_logs_pkey` | `CREATE UNIQUE INDEX task_transfer_logs_pkey ON public.task_transfer_logs USING btree (id)` |
| `idx_ttl_visit_action` | `CREATE INDEX idx_ttl_visit_action ON public.task_transfer_logs USING btree (visit_action_id)` |
| `idx_ttl_patient` | `CREATE INDEX idx_ttl_patient ON public.task_transfer_logs USING btree (patient_id)` |

---
### Table: `task_types`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **is_active** | `boolean` | NO | `-` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |
| **workflow_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ workflows(id)` |
| **task_type_code** | `character varying` | NO | `-` | - |
| **task_type_name** | `character varying` | NO | `-` | - |
| **description** | `text` | YES | `-` | - |
| **default_status_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ workflow_statuses(id)` |
| **default_bucket_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ workflow_buckets(id)` |
| **workflow_config** | `jsonb` | YES | `-` | - |
| **auto_create_reminder** | `boolean` | YES | `false` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `task_types_pkey` | `CREATE UNIQUE INDEX task_types_pkey ON public.task_types USING btree (id)` |
| `ix_task_types_task_type_code` | `CREATE INDEX ix_task_types_task_type_code ON public.task_types USING btree (task_type_code)` |
| `ix_task_types_workflow_id` | `CREATE INDEX ix_task_types_workflow_id ON public.task_types USING btree (workflow_id)` |

---
### Table: `user_sessions`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **shadow_user_id** | `character varying` | NO | `-` | `FOREIGN KEY ➔ users(id)` |
| **actual_user_id** | `character varying` | NO | `-` | `FOREIGN KEY ➔ users(id)` |
| **session_token** | `character varying` | YES | `-` | - |
| **started_at** | `timestamp with time zone` | NO | `-` | - |
| **ended_at** | `timestamp with time zone` | YES | `-` | - |
| **is_active** | `boolean` | NO | `-` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `user_sessions_pkey` | `CREATE UNIQUE INDEX user_sessions_pkey ON public.user_sessions USING btree (id)` |
| `ix_user_sessions_actual_user_active` | `CREATE INDEX ix_user_sessions_actual_user_active ON public.user_sessions USING btree (actual_user_id, is_active)` |
| `ix_user_sessions_session_token` | `CREATE INDEX ix_user_sessions_session_token ON public.user_sessions USING btree (session_token)` |
| `ix_user_sessions_shadow_user_active` | `CREATE INDEX ix_user_sessions_shadow_user_active ON public.user_sessions USING btree (shadow_user_id, is_active)` |

---
### Table: `users`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `character varying` | NO | `-` | `PRIMARY KEY` |
| **email** | `character varying` | NO | `-` | - |
| **hashed_password** | `character varying` | YES | `-` | - |
| **first_name** | `character varying` | NO | `-` | - |
| **last_name** | `character varying` | NO | `-` | - |
| **phone** | `character varying` | YES | `-` | - |
| **is_active** | `boolean` | NO | `-` | - |
| **role_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ roles(id)` |
| **department_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ departments(id)` |
| **center_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ centers(id)` |
| **fcm_token** | `character varying` | YES | `-` | - |
| **user_config** | `jsonb` | NO | `-` | - |
| **data** | `jsonb` | NO | `-` | - |
| **login_count** | `integer` | NO | `-` | - |
| **last_login** | `timestamp without time zone` | YES | `-` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |
| **is_shadow** | `boolean` | NO | `false` | - |
| **allowed_shadow_users** | `jsonb` | YES | `-` | - |
| **last_task_assignment_at** | `timestamp with time zone` | YES | `-` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `users_pkey` | `CREATE UNIQUE INDEX users_pkey ON public.users USING btree (id)` |
| `ix_users_email` | `CREATE UNIQUE INDEX ix_users_email ON public.users USING btree (email)` |
| `ix_users_id` | `CREATE INDEX ix_users_id ON public.users USING btree (id)` |
| `ix_users_role_id` | `CREATE INDEX ix_users_role_id ON public.users USING btree (role_id)` |

---
### Table: `visits_actions`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **patient_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ patients(id)` |
| **visit_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ patient_visits(id)` |
| **created_by_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **acted_by_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |
| **task_type_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ task_types(id)` |
| **action_type** | `character varying` | YES | `-` | - |
| **status** | `character varying` | NO | `-` | - |
| **title** | `character varying` | NO | `-` | - |
| **description** | `text` | YES | `-` | - |
| **urgency** | `character varying` | YES | `-` | - |
| **revenue_potential** | `integer` | YES | `-` | - |
| **source** | `character varying` | YES | `-` | - |
| **evidence** | `text` | YES | `-` | - |
| **due_date** | `timestamp with time zone` | YES | `-` | - |
| **associated_appointment_id** | `uuid` | YES | `-` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |
| **workflow_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ workflows(id)` |
| **workflow_type** | `character varying` | YES | `-` | - |
| **workflow_status** | `character varying` | YES | `-` | - |
| **workflow_sub_status** | `character varying` | YES | `-` | - |
| **workflow_secondary_status** | `character varying` | YES | `-` | - |
| **workflow_secondary_sub_status** | `character varying` | YES | `-` | - |
| **follow_up_date** | `date` | YES | `-` | - |
| **status_action_date** | `timestamp with time zone` | YES | `-` | - |
| **agent_worked_status** | `character varying` | YES | `-` | - |
| **agent_worked_at** | `timestamp with time zone` | YES | `-` | - |
| **agent_id** | `character varying` | YES | `-` | - |
| **first_level_assigned_at** | `timestamp without time zone` | YES | `-` | - |
| **is_fitness_case** | `boolean` | YES | `false` | - |
| **transfer_doctor_name** | `character varying` | YES | `-` | - |
| **transferred_at** | `timestamp with time zone` | YES | `-` | - |
| **transferred_by_id** | `character varying` | YES | `-` | `FOREIGN KEY ➔ users(id)` |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `visits_actions_pkey` | `CREATE UNIQUE INDEX visits_actions_pkey ON public.visits_actions USING btree (id)` |
| `idx_visits_actions_first_level` | `CREATE INDEX idx_visits_actions_first_level ON public.visits_actions USING btree (task_type_id, created_by_id, agent_id)` |
| `idx_visits_actions_first_level_assigned_at` | `CREATE INDEX idx_visits_actions_first_level_assigned_at ON public.visits_actions USING btree (first_level_assigned_at) WHERE (first_level_assigned_at IS NOT NULL)` |
| `idx_visits_actions_patient_id` | `CREATE INDEX idx_visits_actions_patient_id ON public.visits_actions USING btree (patient_id)` |
| `idx_visits_actions_second_level_filters` | `CREATE INDEX idx_visits_actions_second_level_filters ON public.visits_actions USING btree (action_type, workflow_status, workflow_secondary_sub_status, agent_id) WHERE ((action_type)::text = ANY (ARRAY[('radiology_test'::character varying)::text, ('lab_test'::character varying)::text]))` |
| `idx_visits_actions_status_task_type` | `CREATE INDEX idx_visits_actions_status_task_type ON public.visits_actions USING btree (status, task_type_id) WHERE ((status)::text = ANY (ARRAY[('pending'::character varying)::text, ('in_progress'::character varying)::text]))` |
| `idx_visits_actions_title_gin` | `CREATE INDEX idx_visits_actions_title_gin ON public.visits_actions USING gin (title gin_trgm_ops)` |
| `idx_visits_actions_visit_id` | `CREATE INDEX idx_visits_actions_visit_id ON public.visits_actions USING btree (visit_id)` |
| `ix_visit_actions_agent_created` | `CREATE INDEX ix_visit_actions_agent_created ON public.visits_actions USING btree (agent_id, created_at) WHERE (agent_id IS NOT NULL)` |
| `ix_visit_actions_patient_created` | `CREATE INDEX ix_visit_actions_patient_created ON public.visits_actions USING btree (patient_id, created_at)` |
| `ix_visit_actions_status_created` | `CREATE INDEX ix_visit_actions_status_created ON public.visits_actions USING btree (status, created_at)` |
| `ix_visit_actions_task_status_agent_created` | `CREATE INDEX ix_visit_actions_task_status_agent_created ON public.visits_actions USING btree (task_type_id, workflow_status, agent_id, created_at) WHERE (task_type_id IS NOT NULL)` |
| `ix_visit_actions_workflow_created` | `CREATE INDEX ix_visit_actions_workflow_created ON public.visits_actions USING btree (workflow_id, created_at) WHERE (workflow_id IS NOT NULL)` |
| `ix_visit_actions_workflow_type_created` | `CREATE INDEX ix_visit_actions_workflow_type_created ON public.visits_actions USING btree (workflow_type, created_at) WHERE (workflow_type IS NOT NULL)` |

---
### Table: `workflow_buckets`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `gen_random_uuid()` | `PRIMARY KEY` |
| **display_order** | `integer` | NO | `-` | - |
| **config** | `jsonb` | YES | `-` | - |
| **is_visible** | `boolean` | NO | `-` | - |
| **is_active** | `boolean` | NO | `-` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |
| **workflow_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ workflows(id)` |
| **bucket_code** | `character varying` | NO | `-` | - |
| **bucket_name** | `character varying` | NO | `-` | - |
| **bucket_type** | `character varying` | NO | `-` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `workflow_buckets_pkey` | `CREATE UNIQUE INDEX workflow_buckets_pkey ON public.workflow_buckets USING btree (id)` |
| `ix_workflow_buckets_bucket_code` | `CREATE INDEX ix_workflow_buckets_bucket_code ON public.workflow_buckets USING btree (bucket_code)` |
| `ix_workflow_buckets_workflow_id` | `CREATE INDEX ix_workflow_buckets_workflow_id ON public.workflow_buckets USING btree (workflow_id)` |

---
### Table: `workflow_rules`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **workflow_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ workflows(id)` |
| **rule_code** | `character varying` | NO | `-` | - |
| **rule_name** | `character varying` | NO | `-` | - |
| **description** | `text` | YES | `-` | - |
| **rule_type** | `character varying` | NO | `-` | - |
| **trigger_conditions** | `jsonb` | YES | `-` | - |
| **actions** | `jsonb` | YES | `-` | - |
| **priority** | `integer` | NO | `-` | - |
| **is_active** | `boolean` | NO | `-` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `workflow_rules_pkey` | `CREATE UNIQUE INDEX workflow_rules_pkey ON public.workflow_rules USING btree (id)` |
| `ix_workflow_rules_rule_code` | `CREATE INDEX ix_workflow_rules_rule_code ON public.workflow_rules USING btree (rule_code)` |
| `ix_workflow_rules_rule_type` | `CREATE INDEX ix_workflow_rules_rule_type ON public.workflow_rules USING btree (rule_type)` |
| `ix_workflow_rules_workflow_id` | `CREATE INDEX ix_workflow_rules_workflow_id ON public.workflow_rules USING btree (workflow_id)` |

---
### Table: `workflow_statuses`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **is_active** | `boolean` | NO | `-` | - |
| **config** | `jsonb` | YES | `-` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |
| **is_initial_state** | `boolean` | NO | `-` | - |
| **workflow_id** | `uuid` | NO | `-` | `FOREIGN KEY ➔ workflows(id)` |
| **bucket_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ workflow_buckets(id)` |
| **parent_status_id** | `uuid` | YES | `-` | `FOREIGN KEY ➔ workflow_statuses(id)` |
| **status_code** | `character varying` | NO | `-` | - |
| **status_name** | `character varying` | NO | `-` | - |
| **status_type** | `character varying` | NO | `-` | - |
| **is_terminal** | `boolean` | NO | `-` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `workflow_statuses_pkey` | `CREATE UNIQUE INDEX workflow_statuses_pkey ON public.workflow_statuses USING btree (id)` |
| `ix_workflow_statuses_bucket_id` | `CREATE INDEX ix_workflow_statuses_bucket_id ON public.workflow_statuses USING btree (bucket_id)` |
| `ix_workflow_statuses_parent_status_id` | `CREATE INDEX ix_workflow_statuses_parent_status_id ON public.workflow_statuses USING btree (parent_status_id)` |
| `ix_workflow_statuses_status_code` | `CREATE INDEX ix_workflow_statuses_status_code ON public.workflow_statuses USING btree (status_code)` |
| `ix_workflow_statuses_workflow_id` | `CREATE INDEX ix_workflow_statuses_workflow_id ON public.workflow_statuses USING btree (workflow_id)` |

---
### Table: `workflows`

**Columns:**
| Column | Data Type | Nullable | Default | Constraints / Keys |
| :--- | :--- | :---: | :--- | :--- |
| **id** | `uuid` | NO | `-` | `PRIMARY KEY` |
| **workflow_code** | `character varying` | NO | `-` | - |
| **workflow_name** | `character varying` | NO | `-` | - |
| **description** | `text` | YES | `-` | - |
| **has_patient_view** | `boolean` | NO | `-` | - |
| **has_task_view** | `boolean` | NO | `-` | - |
| **default_view** | `character varying` | NO | `-` | - |
| **agent_config** | `jsonb` | YES | `-` | - |
| **is_active** | `boolean` | NO | `-` | - |
| **created_at** | `timestamp with time zone` | NO | `now()` | - |
| **updated_at** | `timestamp with time zone` | NO | `now()` | - |
| **workflow_entity_type** | `character varying` | NO | `-` | - |
| **priority** | `integer` | NO | `0` | - |

**Indexes:**
| Index Name | Definition |
| :--- | :--- |
| `workflows_pkey` | `CREATE UNIQUE INDEX workflows_pkey ON public.workflows USING btree (id)` |
| `idx_workflows_code` | `CREATE INDEX idx_workflows_code ON public.workflows USING btree (workflow_code)` |
| `ix_workflows_workflow_code` | `CREATE UNIQUE INDEX ix_workflows_workflow_code ON public.workflows USING btree (workflow_code)` |
| `ix_workflows_workflow_name` | `CREATE INDEX ix_workflows_workflow_name ON public.workflows USING btree (workflow_name)` |