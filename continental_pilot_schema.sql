-- Continental Pilot Database SQL Schema Export
-- Total Tables: 57

-- ==========================================
-- CUSTOM ENUMS AND TYPES
-- ==========================================

CREATE TYPE appointmentstatus AS ENUM ('scheduled', 'cancelled', 'rescheduled', 'visited', 'no_show', 'completed');
CREATE TYPE callstatus AS ENUM ('PENDING', 'COMPLETED', 'FAILED', 'BUSY', 'NO_ANSWER', 'CANCELLED');
CREATE TYPE disposition_actor_role AS ENUM ('agent', 'handler', 'cxo', 'system');
CREATE TYPE disposition_escalation_status AS ENUM ('open', 'in_progress', 'breached', 'resolved', 'cancelled', 'not_interested', 'follow_up', 'not_connected');
CREATE TYPE disposition_escalation_type AS ENUM ('financial_concern', 'waiting_doctor_report', 'insurance', 'loan', 'insurance_loan_pending');
CREATE TYPE disposition_event_type AS ENUM ('created', 'assigned', 'nudge_sent', 'nudge_response', 'breached', 'cxo_escalated', 'cxo_nudge', 'resolved', 'cancelled', 'extension_requested', 'extension_granted', 'warning_sent', 'not_interested', 'follow_up', 'not_connected', 'transferred');
CREATE TYPE disposition_nudge_channel AS ENUM ('push', 'email', 'in_app', 'sms');
CREATE TYPE disposition_nudge_delivery_status AS ENUM ('pending', 'delivered', 'read', 'failed');
CREATE TYPE disposition_nudge_sender_role AS ENUM ('agent', 'cxo', 'system');
CREATE TYPE gender_enum AS ENUM ('MALE', 'FEMALE', 'OTHER');
CREATE TYPE occurrence_status_enum AS ENUM ('PENDING', 'SCHEDULED', 'COMPLETED', 'SKIPPED', 'CANCELLED', 'MISSED');
CREATE TYPE prescription_status_enum AS ENUM ('UPLOADED', 'PENDING', 'PROCESSING', 'COMPLETED', 'FAILED', 'ESCALATED');
CREATE TYPE processing_status_enum AS ENUM ('PENDING_UPLOAD', 'PENDING', 'PROCESSING', 'COMPLETED', 'FAILED');
CREATE TYPE recurrence_type_enum AS ENUM ('ONE_TIME', 'DAILY', 'WEEKLY', 'MONTHLY', 'CYCLE_BASED', 'CUSTOM');
CREATE TYPE schedule_status_enum AS ENUM ('ACTIVE', 'COMPLETED', 'CANCELLED', 'PAUSED');
CREATE TYPE scheduling_type_enum AS ENUM ('SIMPLE', 'WEEKLY_PATTERN');
CREATE TYPE workflow_type_enum AS ENUM ('OPD', 'IPD');


-- ==========================================
-- TABLE: alembic_version
-- ==========================================
CREATE TABLE alembic_version (
    version_num varchar(32) NOT NULL,
    CONSTRAINT alembic_version_pkey PRIMARY KEY (version_num)
);

-- Indexes
CREATE UNIQUE INDEX alembic_version_pkc ON public.alembic_version USING btree (version_num);


-- ==========================================
-- TABLE: analytics_daily_summary
-- ==========================================
CREATE TABLE analytics_daily_summary (
    center_id uuid,
    user_id varchar(128),
    date date NOT NULL,
    metric_type varchar(100) NOT NULL,
    total_count integer NOT NULL,
    completed_count integer NOT NULL,
    pending_count integer NOT NULL,
    failed_count integer NOT NULL,
    average_completion_time integer,
    median_completion_time integer,
    min_completion_time integer,
    max_completion_time integer,
    average_quality_score double precision,
    success_rate double precision,
    metrics jsonb NOT NULL,
    id uuid NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT analytics_daily_summary_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_analytics_daily_summary_center_id ON public.analytics_daily_summary USING btree (center_id);
CREATE INDEX ix_analytics_daily_summary_date ON public.analytics_daily_summary USING btree (date);
CREATE INDEX ix_analytics_daily_summary_metric_type ON public.analytics_daily_summary USING btree (metric_type);
CREATE INDEX ix_analytics_daily_summary_user_id ON public.analytics_daily_summary USING btree (user_id);


-- ==========================================
-- TABLE: analytics_events
-- ==========================================
CREATE TABLE analytics_events (
    center_id uuid,
    event_type varchar(100) NOT NULL,
    entity_type varchar(50) NOT NULL,
    entity_id uuid NOT NULL,
    user_id varchar(128),
    event_data jsonb NOT NULL,
    session_id varchar(100),
    ip_address inet,
    user_agent text,
    occurred_at timestamp without time zone NOT NULL,
    date_partition date NOT NULL,
    id uuid NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT analytics_events_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_analytics_events_center_id ON public.analytics_events USING btree (center_id);
CREATE INDEX ix_analytics_events_date_partition ON public.analytics_events USING btree (date_partition);
CREATE INDEX ix_analytics_events_entity_id ON public.analytics_events USING btree (entity_id);
CREATE INDEX ix_analytics_events_entity_type ON public.analytics_events USING btree (entity_type);
CREATE INDEX ix_analytics_events_event_type ON public.analytics_events USING btree (event_type);
CREATE INDEX ix_analytics_events_occurred_at ON public.analytics_events USING btree (occurred_at);
CREATE INDEX ix_analytics_events_user_id ON public.analytics_events USING btree (user_id);


-- ==========================================
-- TABLE: appointments
-- ==========================================
CREATE TABLE appointments (
    id uuid NOT NULL,
    patient_id uuid NOT NULL,
    visit_id uuid,
    doctor_id uuid,
    appointment_date timestamp with time zone,
    created_by_id varchar(128),
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    appointment_code varchar(50),
    notes text,
    urgency varchar(50),
    revenue_potential integer,
    workflow_id uuid,
    status USER-DEFINED,
    rescheduled_from_id uuid,
    reschedule_count integer NOT NULL,
    completed_at timestamp with time zone,
    completed_by_id varchar(128),
    cancelled_at timestamp with time zone,
    cancelled_by_id varchar(128),
    cancellation_reason text,
    no_show_at timestamp with time zone,
    marked_by_id varchar(128),
    CONSTRAINT appointments_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX idx_appointments_cancelled_at ON public.appointments USING btree (cancelled_at);
CREATE INDEX idx_appointments_completed_at ON public.appointments USING btree (completed_at);
CREATE INDEX idx_appointments_rescheduled_from ON public.appointments USING btree (rescheduled_from_id);
CREATE UNIQUE INDEX ix_appointments_appointment_code ON public.appointments USING btree (appointment_code);
CREATE INDEX ix_appointments_workflow_id ON public.appointments USING btree (workflow_id);


-- ==========================================
-- TABLE: audit_logs
-- ==========================================
CREATE TABLE audit_logs (
    center_id uuid,
    action varchar(100) NOT NULL,
    entity_type varchar(50) NOT NULL,
    entity_id uuid,
    user_id varchar(128),
    user_email varchar(255),
    old_values jsonb NOT NULL,
    new_values jsonb NOT NULL,
    changes jsonb NOT NULL,
    ip_address varchar(45),
    user_agent text,
    request_id varchar(100),
    description text,
    data jsonb NOT NULL,
    status varchar(20) NOT NULL,
    error_message text,
    id uuid NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT audit_logs_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_audit_logs_action ON public.audit_logs USING btree (action);
CREATE INDEX ix_audit_logs_center_id ON public.audit_logs USING btree (center_id);
CREATE INDEX ix_audit_logs_entity_id ON public.audit_logs USING btree (entity_id);
CREATE INDEX ix_audit_logs_entity_type ON public.audit_logs USING btree (entity_type);
CREATE INDEX ix_audit_logs_user_id ON public.audit_logs USING btree (user_id);


-- ==========================================
-- TABLE: bulk_import_batches
-- ==========================================
CREATE TABLE bulk_import_batches (
    id uuid NOT NULL,
    center_id uuid NOT NULL,
    created_by_id character varying NOT NULL,
    workflow_code varchar(50) NOT NULL DEFAULT 'opd'::character varying,
    total_visits integer NOT NULL DEFAULT 0,
    processed_count integer NOT NULL DEFAULT 0,
    failed_count integer NOT NULL DEFAULT 0,
    status varchar(10) NOT NULL DEFAULT 'pending'::character varying,
    errors jsonb,
    import_metadata jsonb,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    skipped_count integer NOT NULL DEFAULT 0,
    skipped jsonb,
    CONSTRAINT bulk_import_batches_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_bulk_import_batches_center_id ON public.bulk_import_batches USING btree (center_id);
CREATE INDEX ix_bulk_import_batches_created_by_id ON public.bulk_import_batches USING btree (created_by_id);
CREATE INDEX ix_bulk_import_batches_status ON public.bulk_import_batches USING btree (status);


-- ==========================================
-- TABLE: call_derived_analytics
-- ==========================================
CREATE TABLE call_derived_analytics (
    id uuid NOT NULL DEFAULT gen_random_uuid(),
    call_history_id uuid NOT NULL,
    patient_id uuid NOT NULL,
    journey_stage text NOT NULL,
    package_interest text NOT NULL,
    payment_mode text NOT NULL,
    revenue_segment text NOT NULL,
    blocker_code text NOT NULL,
    next_action_type text NOT NULL,
    next_action_date date,
    next_action_window text NOT NULL,
    commitment_level text NOT NULL,
    churn_risk text NOT NULL,
    conversion_flag boolean NOT NULL,
    follow_up_required boolean NOT NULL,
    priority_score integer NOT NULL,
    is_pregnant boolean,
    has_scans_booked boolean,
    has_delivery_booked boolean,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    derived_payload jsonb NOT NULL DEFAULT '{}'::jsonb,
    CONSTRAINT call_derived_analytics_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE UNIQUE INDEX call_derived_analytics_call_history_id_key ON public.call_derived_analytics USING btree (call_history_id);
CREATE INDEX ix_call_derived_call_history ON public.call_derived_analytics USING btree (call_history_id);
CREATE INDEX ix_call_derived_payload_gin ON public.call_derived_analytics USING gin (derived_payload) WHERE (derived_payload IS NOT NULL);


-- ==========================================
-- TABLE: call_history
-- ==========================================
CREATE TABLE call_history (
    id uuid NOT NULL,
    patient_id uuid NOT NULL,
    created_by_id varchar(128),
    call_status character varying,
    call_reason varchar(200),
    call_sub_reason varchar(200),
    remarks text,
    follow_up_date timestamp with time zone,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    workflow_id uuid,
    meta_data jsonb,
    entity_type varchar(50),
    escalation_id uuid,
    CONSTRAINT call_history_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_call_history_workflow_created ON public.call_history USING btree (workflow_id, created_at);
CREATE INDEX ix_call_history_patient_created ON public.call_history USING btree (patient_id, created_at);
CREATE INDEX ix_call_history_created_by_created ON public.call_history USING btree (created_by_id, created_at) WHERE (created_by_id IS NOT NULL);
CREATE INDEX ix_call_history_meta_data_gin ON public.call_history USING gin (meta_data) WHERE (meta_data IS NOT NULL);
CREATE INDEX ix_call_history_workflow_id ON public.call_history USING btree (workflow_id);
CREATE INDEX ix_call_history_escalation_id ON public.call_history USING btree (escalation_id) WHERE (escalation_id IS NOT NULL);


-- ==========================================
-- TABLE: centers
-- ==========================================
CREATE TABLE centers (
    hospital_id uuid NOT NULL,
    name varchar(200) NOT NULL,
    description text,
    email varchar(255),
    phone varchar(20),
    operating_hours jsonb NOT NULL,
    specialties jsonb NOT NULL,
    settings jsonb NOT NULL,
    is_active boolean NOT NULL,
    version integer NOT NULL,
    id uuid NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT centers_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_centers_hospital_id ON public.centers USING btree (hospital_id);
CREATE INDEX ix_centers_name ON public.centers USING btree (name);


-- ==========================================
-- TABLE: departments
-- ==========================================
CREATE TABLE departments (
    name varchar(100) NOT NULL,
    description text,
    is_active boolean NOT NULL,
    id uuid NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT departments_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE UNIQUE INDEX departments_name_key ON public.departments USING btree (name);


-- ==========================================
-- TABLE: disposition_escalation_attachments
-- ==========================================
CREATE TABLE disposition_escalation_attachments (
    id uuid NOT NULL DEFAULT gen_random_uuid(),
    escalation_id uuid NOT NULL,
    uploaded_by varchar(128) NOT NULL,
    original_filename varchar(255) NOT NULL,
    storage_path varchar(512) NOT NULL,
    bucket_name varchar(128) NOT NULL,
    mime_type varchar(128) NOT NULL,
    file_size integer NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT disposition_escalation_attachments_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_dea_escalation_id ON public.disposition_escalation_attachments USING btree (escalation_id);


-- ==========================================
-- TABLE: disposition_escalation_configs
-- ==========================================
CREATE TABLE disposition_escalation_configs (
    id uuid NOT NULL DEFAULT gen_random_uuid(),
    center_id uuid NOT NULL,
    escalation_type USER-DEFINED NOT NULL,
    handler_user_id varchar(128) NOT NULL,
    tat_minutes integer NOT NULL DEFAULT 120,
    is_active boolean NOT NULL DEFAULT true,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    breach_notification_user_ids jsonb DEFAULT '[]'::jsonb,
    CONSTRAINT disposition_escalation_configs_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_disposition_config_center_id ON public.disposition_escalation_configs USING btree (center_id);
CREATE INDEX ix_disposition_config_handler ON public.disposition_escalation_configs USING btree (handler_user_id);
CREATE UNIQUE INDEX uq_disposition_config ON public.disposition_escalation_configs USING btree (center_id, escalation_type);
CREATE INDEX ix_disposition_config_center_type ON public.disposition_escalation_configs USING btree (center_id, escalation_type);


-- ==========================================
-- TABLE: disposition_escalation_events
-- ==========================================
CREATE TABLE disposition_escalation_events (
    id uuid NOT NULL DEFAULT gen_random_uuid(),
    escalation_id uuid NOT NULL,
    event_type USER-DEFINED NOT NULL,
    actor_id varchar(128),
    actor_role USER-DEFINED NOT NULL,
    payload jsonb,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT disposition_escalation_events_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_dee_escalation_id ON public.disposition_escalation_events USING btree (escalation_id);
CREATE INDEX ix_dee_escalation_created ON public.disposition_escalation_events USING btree (escalation_id, created_at);


-- ==========================================
-- TABLE: disposition_escalation_nudges
-- ==========================================
CREATE TABLE disposition_escalation_nudges (
    id uuid NOT NULL DEFAULT gen_random_uuid(),
    escalation_id uuid NOT NULL,
    sent_by varchar(128),
    sent_by_role USER-DEFINED NOT NULL,
    sent_to varchar(128) NOT NULL,
    message text,
    channel USER-DEFINED NOT NULL DEFAULT 'push'::disposition_nudge_channel,
    delivery_status USER-DEFINED NOT NULL DEFAULT 'pending'::disposition_nudge_delivery_status,
    response_text text,
    responded_at timestamp with time zone,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT disposition_escalation_nudges_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_den_escalation_id ON public.disposition_escalation_nudges USING btree (escalation_id);
CREATE INDEX ix_den_sent_to ON public.disposition_escalation_nudges USING btree (sent_to);


-- ==========================================
-- TABLE: disposition_escalations
-- ==========================================
CREATE TABLE disposition_escalations (
    id uuid NOT NULL DEFAULT gen_random_uuid(),
    center_id uuid NOT NULL,
    patient_id uuid NOT NULL,
    encounter_id uuid,
    escalation_type USER-DEFINED NOT NULL,
    doctor_id uuid,
    created_by varchar(128) NOT NULL,
    assigned_to varchar(128) NOT NULL,
    config_id uuid NOT NULL,
    status USER-DEFINED NOT NULL DEFAULT 'open'::disposition_escalation_status,
    tat_deadline timestamp with time zone NOT NULL,
    breached_at timestamp with time zone,
    resolved_at timestamp with time zone,
    resolution_note text,
    cxo_escalated boolean NOT NULL DEFAULT false,
    cxo_escalated_at timestamp with time zone,
    nudge_count integer NOT NULL DEFAULT 0,
    warning_sent boolean NOT NULL DEFAULT false,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    remarks text,
    follow_up_at timestamp with time zone,
    not_connected_at timestamp with time zone,
    original_agent_id varchar(128),
    CONSTRAINT disposition_escalations_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_de_center_id ON public.disposition_escalations USING btree (center_id);
CREATE INDEX ix_de_patient_id ON public.disposition_escalations USING btree (patient_id);
CREATE INDEX ix_de_status ON public.disposition_escalations USING btree (status);
CREATE INDEX ix_de_center_status_assigned ON public.disposition_escalations USING btree (center_id, status, assigned_to);
CREATE INDEX ix_de_center_status_deadline ON public.disposition_escalations USING btree (center_id, status, tat_deadline);
CREATE INDEX ix_de_center_status_created ON public.disposition_escalations USING btree (center_id, status, created_at);
CREATE INDEX ix_de_original_agent_id ON public.disposition_escalations USING btree (original_agent_id) WHERE (original_agent_id IS NOT NULL);
CREATE UNIQUE INDEX uix_disp_esc_active_per_patient_type ON public.disposition_escalations USING btree (patient_id, escalation_type) WHERE (status <> ALL (ARRAY['resolved'::disposition_escalation_status, 'not_interested'::disposition_escalation_status]));


-- ==========================================
-- TABLE: doc_map_assignment_audit
-- ==========================================
CREATE TABLE doc_map_assignment_audit (
    id bigint NOT NULL DEFAULT nextval('doc_map_assignment_audit_id_seq'::regclass),
    patient_id uuid NOT NULL,
    new_agent character varying NOT NULL,
    case_used varchar(32) NOT NULL,
    changed_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT doc_map_assignment_audit_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX idx_doc_map_audit_patient ON public.doc_map_assignment_audit USING btree (patient_id);
CREATE INDEX idx_doc_map_audit_changed_at ON public.doc_map_assignment_audit USING btree (changed_at);


-- ==========================================
-- TABLE: doctor_coordinator_mappings
-- ==========================================
CREATE TABLE doctor_coordinator_mappings (
    id uuid NOT NULL DEFAULT gen_random_uuid(),
    doctor_name varchar(255) NOT NULL,
    coordinator_user_id varchar(128),
    center_id uuid,
    is_active boolean DEFAULT true,
    created_at timestamp with time zone DEFAULT now(),
    updated_at timestamp with time zone DEFAULT now(),
    CONSTRAINT doctor_coordinator_mappings_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX idx_dcm_doctor_name ON public.doctor_coordinator_mappings USING btree (lower((doctor_name)::text));
CREATE INDEX idx_dcm_center ON public.doctor_coordinator_mappings USING btree (center_id);


-- ==========================================
-- TABLE: doctors
-- ==========================================
CREATE TABLE doctors (
    id uuid NOT NULL,
    name varchar(255) NOT NULL,
    department_id uuid,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT doctors_pkey PRIMARY KEY (id)
);

-- Indexes


-- ==========================================
-- TABLE: escalation_configs
-- ==========================================
CREATE TABLE escalation_configs (
    id uuid NOT NULL,
    created_at timestamp without time zone NOT NULL DEFAULT now(),
    updated_at timestamp without time zone NOT NULL DEFAULT now(),
    config_key varchar(100) NOT NULL,
    config_value jsonb NOT NULL,
    description text,
    is_active boolean NOT NULL DEFAULT true,
    version varchar(20) NOT NULL DEFAULT '1.0'::character varying,
    updated_by varchar(128),
    CONSTRAINT escalation_configs_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE UNIQUE INDEX escalation_configs_config_key_key ON public.escalation_configs USING btree (config_key);
CREATE INDEX ix_escalation_config_config_key ON public.escalation_configs USING btree (config_key);


-- ==========================================
-- TABLE: escalation_email_replies
-- ==========================================
CREATE TABLE escalation_email_replies (
    escalation_id varchar(255) NOT NULL,
    from_email varchar(255) NOT NULL,
    to_emails ARRAY,
    subject text,
    body text NOT NULL,
    message_id varchar(500),
    in_reply_to varchar(500),
    references text,
    nlp_analysis jsonb,
    received_at timestamp without time zone NOT NULL,
    id uuid NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT escalation_email_replies_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE UNIQUE INDEX escalation_email_replies_message_id_key ON public.escalation_email_replies USING btree (message_id);
CREATE INDEX ix_escalation_email_replies_escalation_id ON public.escalation_email_replies USING btree (escalation_id);
CREATE INDEX ix_escalation_email_replies_received_at ON public.escalation_email_replies USING btree (received_at);


-- ==========================================
-- TABLE: escalation_history
-- ==========================================
CREATE TABLE escalation_history (
    id uuid NOT NULL,
    created_at timestamp without time zone NOT NULL DEFAULT now(),
    updated_at timestamp without time zone NOT NULL DEFAULT now(),
    escalation_db_id uuid NOT NULL,
    action varchar(100) NOT NULL,
    old_value jsonb,
    new_value jsonb,
    remarks text,
    changed_by varchar(128),
    CONSTRAINT escalation_history_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_escalation_history_action ON public.escalation_history USING btree (action);
CREATE INDEX ix_escalation_history_escalation_created ON public.escalation_history USING btree (escalation_db_id, created_at);
CREATE INDEX ix_escalation_history_escalation_db_id ON public.escalation_history USING btree (escalation_db_id);


-- ==========================================
-- TABLE: escalation_matrices
-- ==========================================
CREATE TABLE escalation_matrices (
    matrix_key varchar(100) NOT NULL,
    version varchar(50) NOT NULL,
    matrix jsonb NOT NULL,
    department_mapping jsonb NOT NULL,
    global_settings jsonb NOT NULL,
    is_active boolean NOT NULL,
    hospital_id uuid,
    id uuid NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT escalation_matrices_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_escalation_matrices_hospital_id ON public.escalation_matrices USING btree (hospital_id);
CREATE UNIQUE INDEX ix_escalation_matrices_matrix_key ON public.escalation_matrices USING btree (matrix_key);


-- ==========================================
-- TABLE: escalation_rule_versions
-- ==========================================
CREATE TABLE escalation_rule_versions (
    rule_id uuid NOT NULL,
    center_id uuid,
    rule_name varchar(100) NOT NULL,
    task_type varchar(50) NOT NULL,
    conditions jsonb NOT NULL,
    escalate_to_role varchar(50),
    escalate_to_user varchar(128),
    notification_template varchar(100),
    is_active boolean NOT NULL,
    priority integer NOT NULL,
    max_escalation_level integer NOT NULL,
    trigger_delay_minutes integer NOT NULL,
    cooldown_minutes integer NOT NULL,
    actions jsonb NOT NULL,
    version integer NOT NULL,
    change_reason text,
    changed_by varchar(128),
    id uuid NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT escalation_rule_versions_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_escalation_rule_versions_rule_id ON public.escalation_rule_versions USING btree (rule_id);
CREATE INDEX ix_escalation_rule_versions_task_type ON public.escalation_rule_versions USING btree (task_type);


-- ==========================================
-- TABLE: escalation_rules
-- ==========================================
CREATE TABLE escalation_rules (
    center_id uuid,
    rule_name varchar(100) NOT NULL,
    task_type varchar(50),
    conditions jsonb NOT NULL,
    escalate_to_role varchar(50),
    escalate_to_user varchar(128),
    notification_template varchar(100),
    is_active boolean NOT NULL,
    priority integer NOT NULL,
    max_escalation_level integer,
    trigger_delay_minutes integer,
    cooldown_minutes integer,
    actions jsonb,
    version integer,
    id uuid NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    rule_code varchar(100),
    description text,
    escalation_type varchar(50),
    workflow_id uuid,
    department_ids ARRAY,
    escalation_matrix jsonb NOT NULL DEFAULT '{}'::jsonb,
    email_config jsonb NOT NULL DEFAULT '{}'::jsonb,
    sla_hours integer,
    auto_resolve_on_status_change boolean NOT NULL DEFAULT false,
    auto_resolve_statuses ARRAY,
    created_by varchar(128),
    updated_by varchar(128),
    CONSTRAINT escalation_rules_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE UNIQUE INDEX escalation_rules_rule_code_key ON public.escalation_rules USING btree (rule_code);
CREATE INDEX ix_escalation_rule_active_priority ON public.escalation_rules USING btree (is_active, priority);
CREATE INDEX ix_escalation_rule_center_id ON public.escalation_rules USING btree (center_id);
CREATE INDEX ix_escalation_rule_escalation_type ON public.escalation_rules USING btree (escalation_type);
CREATE INDEX ix_escalation_rule_is_active ON public.escalation_rules USING btree (is_active);
CREATE INDEX ix_escalation_rule_priority ON public.escalation_rules USING btree (priority);
CREATE INDEX ix_escalation_rule_rule_code ON public.escalation_rules USING btree (rule_code);
CREATE INDEX ix_escalation_rule_rule_name ON public.escalation_rules USING btree (rule_name);
CREATE INDEX ix_escalation_rule_type_active ON public.escalation_rules USING btree (escalation_type, is_active);
CREATE INDEX ix_escalation_rule_workflow_active ON public.escalation_rules USING btree (workflow_id, is_active);
CREATE INDEX ix_escalation_rule_workflow_id ON public.escalation_rules USING btree (workflow_id);
CREATE INDEX ix_escalation_rules_center_id ON public.escalation_rules USING btree (center_id);
CREATE INDEX ix_escalation_rules_task_type ON public.escalation_rules USING btree (task_type);


-- ==========================================
-- TABLE: escalation_run_states
-- ==========================================
CREATE TABLE escalation_run_states (
    id uuid NOT NULL,
    workflow_code varchar(100) NOT NULL,
    bucket_code varchar(100) NOT NULL,
    run_date timestamp without time zone NOT NULL,
    run_time varchar(20) NOT NULL,
    total_tasks integer NOT NULL,
    breakdown jsonb NOT NULL,
    email_sent boolean NOT NULL DEFAULT false,
    skipped boolean NOT NULL DEFAULT false,
    skip_reason text,
    created_at timestamp without time zone NOT NULL DEFAULT now(),
    updated_at timestamp without time zone NOT NULL DEFAULT now(),
    CONSTRAINT escalation_run_states_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_escalation_run_state_bucket_code ON public.escalation_run_states USING btree (bucket_code);
CREATE INDEX ix_escalation_run_state_date_time ON public.escalation_run_states USING btree (run_date, run_time);
CREATE INDEX ix_escalation_run_state_run_date ON public.escalation_run_states USING btree (run_date);
CREATE INDEX ix_escalation_run_state_workflow_bucket_date ON public.escalation_run_states USING btree (workflow_code, bucket_code, run_date);
CREATE INDEX ix_escalation_run_state_workflow_code ON public.escalation_run_states USING btree (workflow_code);


-- ==========================================
-- TABLE: escalations
-- ==========================================
CREATE TABLE escalations (
    escalation_id varchar(255) NOT NULL,
    uhid varchar(255) NOT NULL,
    patient_name varchar(255) NOT NULL,
    patient_age varchar(50),
    patient_gender varchar(10),
    patient_number varchar(20),
    consultant_name varchar(255),
    consultant_department varchar(255),
    payor_type varchar(100),
    call_reason varchar(255),
    call_sub_reason varchar(255),
    remarks text,
    prescription_images ARRAY,
    to_emails ARRAY NOT NULL,
    cc_emails ARRAY,
    bcc_emails ARRAY,
    from_email varchar(255) NOT NULL,
    escalation_header varchar(500) NOT NULL,
    agent_email varchar(255),
    coordinator_name varchar(255),
    status varchar(50) NOT NULL,
    resolved_at timestamp without time zone,
    resolved_by varchar(255),
    resolution_remarks text,
    resolution_attachment_url text,
    auto_resolved boolean NOT NULL,
    nlp_confidence double precision,
    nlp_keywords ARRAY,
    turnaround_time_seconds integer,
    turnaround_time_human varchar(100),
    payload jsonb NOT NULL,
    email_sent boolean NOT NULL,
    email_sent_at timestamp without time zone,
    email_error text,
    hospital_id uuid,
    created_by varchar(128),
    id uuid NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    rule_id uuid,
    escalation_type varchar(50),
    trigger_type varchar(50),
    trigger_reason text,
    entity_id uuid,
    entity_type varchar(100),
    priority varchar(20),
    escalation_level varchar(10) NOT NULL DEFAULT 'L1'::character varying,
    assigned_to varchar(128),
    assigned_at timestamp without time zone,
    due_date timestamp without time zone,
    is_overdue boolean NOT NULL DEFAULT false,
    center_id uuid,
    workflow_id uuid,
    CONSTRAINT escalations_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_escalation_assigned_status ON public.escalations USING btree (assigned_to, status);
CREATE INDEX ix_escalation_assigned_to ON public.escalations USING btree (assigned_to);
CREATE INDEX ix_escalation_center_id ON public.escalations USING btree (center_id);
CREATE INDEX ix_escalation_due_date ON public.escalations USING btree (due_date);
CREATE INDEX ix_escalation_entity ON public.escalations USING btree (entity_type, entity_id);
CREATE INDEX ix_escalation_entity_id ON public.escalations USING btree (entity_id);
CREATE INDEX ix_escalation_escalation_type ON public.escalations USING btree (escalation_type);
CREATE INDEX ix_escalation_is_overdue ON public.escalations USING btree (is_overdue);
CREATE INDEX ix_escalation_overdue ON public.escalations USING btree (is_overdue, due_date);
CREATE INDEX ix_escalation_priority ON public.escalations USING btree (priority);
CREATE INDEX ix_escalation_rule_id ON public.escalations USING btree (rule_id);
CREATE INDEX ix_escalation_rule_status ON public.escalations USING btree (rule_id, status);
CREATE INDEX ix_escalation_status_priority ON public.escalations USING btree (status, priority);
CREATE INDEX ix_escalation_workflow_id ON public.escalations USING btree (workflow_id);
CREATE INDEX ix_escalations_call_reason ON public.escalations USING btree (call_reason);
CREATE INDEX ix_escalations_consultant_department ON public.escalations USING btree (consultant_department);
CREATE UNIQUE INDEX ix_escalations_escalation_id ON public.escalations USING btree (escalation_id);
CREATE INDEX ix_escalations_hospital_id ON public.escalations USING btree (hospital_id);
CREATE INDEX ix_escalations_resolved_at ON public.escalations USING btree (resolved_at);
CREATE INDEX ix_escalations_status ON public.escalations USING btree (status);
CREATE INDEX ix_escalations_uhid ON public.escalations USING btree (uhid);


-- ==========================================
-- TABLE: feature_flags
-- ==========================================
CREATE TABLE feature_flags (
    flag_key varchar(100) NOT NULL,
    flag_name varchar(200) NOT NULL,
    description text,
    is_enabled boolean NOT NULL,
    is_global boolean NOT NULL,
    target_users jsonb NOT NULL,
    target_roles jsonb NOT NULL,
    config jsonb NOT NULL,
    rollout_percentage integer NOT NULL,
    environment varchar(20) NOT NULL,
    id uuid NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT feature_flags_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE UNIQUE INDEX ix_feature_flags_flag_key ON public.feature_flags USING btree (flag_key);


-- ==========================================
-- TABLE: floor_counsellor_mappings
-- ==========================================
CREATE TABLE floor_counsellor_mappings (
    id uuid NOT NULL DEFAULT gen_random_uuid(),
    department varchar(500) NOT NULL,
    opd_code varchar(20) NOT NULL,
    floor varchar(50) NOT NULL,
    counsellor_user_id character varying,
    center_id uuid,
    is_active boolean NOT NULL DEFAULT true,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT floor_counsellor_mappings_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX idx_floor_counsellor_dept ON public.floor_counsellor_mappings USING btree (lower((department)::text));


-- ==========================================
-- TABLE: hospitals
-- ==========================================
CREATE TABLE hospitals (
    name varchar(200) NOT NULL,
    email varchar(255),
    phone varchar(20),
    website varchar(255),
    address jsonb NOT NULL,
    settings jsonb NOT NULL,
    is_active boolean NOT NULL,
    version integer NOT NULL,
    id uuid NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT hospitals_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_hospitals_name ON public.hospitals USING btree (name);


-- ==========================================
-- TABLE: legacy_escalation_rules
-- ==========================================
CREATE TABLE legacy_escalation_rules (
    center_id uuid,
    rule_name varchar(100) NOT NULL,
    task_type varchar(50) NOT NULL,
    conditions jsonb NOT NULL,
    escalate_to_role varchar(50),
    escalate_to_user varchar(128),
    notification_template varchar(100),
    is_active boolean NOT NULL,
    priority integer NOT NULL,
    max_escalation_level integer NOT NULL,
    trigger_delay_minutes integer NOT NULL,
    cooldown_minutes integer NOT NULL,
    actions jsonb NOT NULL,
    version integer NOT NULL,
    id uuid NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT legacy_escalation_rules_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_legacy_escalation_rules_center_id ON public.legacy_escalation_rules USING btree (center_id);
CREATE INDEX ix_legacy_escalation_rules_task_type ON public.legacy_escalation_rules USING btree (task_type);


-- ==========================================
-- TABLE: ni_caller_department_mappings
-- ==========================================
CREATE TABLE ni_caller_department_mappings (
    id uuid NOT NULL DEFAULT gen_random_uuid(),
    center_id uuid NOT NULL,
    department_pattern varchar(200) NOT NULL,
    user_id varchar(128) NOT NULL,
    is_fallback boolean NOT NULL DEFAULT false,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT ni_caller_department_mappings_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX idx_ni_caller_dept_mapping_center ON public.ni_caller_department_mappings USING btree (center_id);
CREATE UNIQUE INDEX uq_ni_caller_dept_fallback ON public.ni_caller_department_mappings USING btree (center_id) WHERE (is_fallback = true);


-- ==========================================
-- TABLE: notifications
-- ==========================================
CREATE TABLE notifications (
    id uuid NOT NULL,
    user_id varchar(128) NOT NULL,
    visit_id uuid,
    action_id uuid,
    type varchar(50) NOT NULL,
    title varchar(255) NOT NULL,
    message text NOT NULL,
    channels jsonb NOT NULL DEFAULT '["in_app"]'::jsonb,
    delivery_status jsonb NOT NULL DEFAULT '{}'::jsonb,
    is_read boolean NOT NULL DEFAULT false,
    read_at timestamp with time zone,
    scheduled_for timestamp with time zone NOT NULL DEFAULT now(),
    sent_at timestamp with time zone,
    priority varchar(20) NOT NULL DEFAULT 'medium'::character varying,
    data jsonb NOT NULL DEFAULT '{}'::jsonb,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT notifications_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_notifications_user_id ON public.notifications USING btree (user_id);
CREATE INDEX ix_notifications_type ON public.notifications USING btree (type);
CREATE INDEX ix_notifications_is_read ON public.notifications USING btree (is_read);
CREATE INDEX ix_notifications_user_is_read ON public.notifications USING btree (user_id, is_read);
CREATE INDEX ix_notifications_scheduled_for ON public.notifications USING btree (scheduled_for);


-- ==========================================
-- TABLE: nursing_visit_log
-- ==========================================
CREATE TABLE nursing_visit_log (
    anc_number bigint NOT NULL DEFAULT nextval('nursing_visit_log_anc_number_seq'::regclass),
    visit_date date NOT NULL,
    uhid text NOT NULL,
    patient_name text NOT NULL,
    guardian_name text NOT NULL,
    age smallint,
    address text NOT NULL,
    phone_number bigint,
    occupation text,
    lmp date,
    edd date,
    doctor_name text NOT NULL,
    created_at timestamp with time zone DEFAULT now(),
    updated_at timestamp with time zone DEFAULT now(),
    doctor_id uuid NOT NULL,
    CONSTRAINT nursing_visit_log_pkey PRIMARY KEY (anc_number)
);

-- Indexes


-- ==========================================
-- TABLE: patient_schedules
-- ==========================================
CREATE TABLE patient_schedules (
    id uuid NOT NULL,
    schedule_code varchar(50) NOT NULL,
    schedule_name varchar(200) NOT NULL,
    patient_id uuid NOT NULL,
    workflow_id uuid,
    task_type_id uuid NOT NULL,
    start_date date NOT NULL,
    expected_end_date date,
    actual_end_date date,
    status varchar(9) NOT NULL,
    notes text,
    created_by_id varchar(128),
    created_at timestamp with time zone NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at timestamp with time zone NOT NULL DEFAULT CURRENT_TIMESTAMP,
    start_time time without time zone NOT NULL,
    scheduling_type varchar(14) NOT NULL,
    total_sessions integer NOT NULL,
    gap_days integer NOT NULL,
    skip_days ARRAY,
    completed_sessions integer NOT NULL,
    cancelled_sessions integer NOT NULL,
    skipped_sessions integer NOT NULL,
    duration_minutes integer,
    location varchar(255),
    visit_action_id uuid,
    weekly_pattern ARRAY,
    CONSTRAINT patient_schedules_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_patient_schedules_patient_id ON public.patient_schedules USING btree (patient_id);
CREATE UNIQUE INDEX ix_patient_schedules_schedule_code ON public.patient_schedules USING btree (schedule_code);
CREATE INDEX ix_patient_schedules_start_date ON public.patient_schedules USING btree (start_date);
CREATE INDEX ix_patient_schedules_status ON public.patient_schedules USING btree (status);
CREATE INDEX ix_patient_schedules_task_type_id ON public.patient_schedules USING btree (task_type_id);
CREATE INDEX ix_patient_schedules_visit_action_id ON public.patient_schedules USING btree (visit_action_id);
CREATE INDEX ix_patient_schedules_workflow_id ON public.patient_schedules USING btree (workflow_id);


-- ==========================================
-- TABLE: patient_suppression_list
-- ==========================================
CREATE TABLE patient_suppression_list (
    id uuid NOT NULL DEFAULT gen_random_uuid(),
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    uhid varchar(50) NOT NULL,
    patient_name varchar(100),
    phone varchar(20),
    source_file varchar(255),
    remarks text,
    is_active boolean NOT NULL DEFAULT true,
    CONSTRAINT patient_suppression_list_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_patient_suppression_list_is_active ON public.patient_suppression_list USING btree (is_active);
CREATE INDEX ix_patient_suppression_list_uhid ON public.patient_suppression_list USING btree (uhid);
CREATE UNIQUE INDEX uq_patient_suppression_list_uhid ON public.patient_suppression_list USING btree (uhid);


-- ==========================================
-- TABLE: patient_visits
-- ==========================================
CREATE TABLE patient_visits (
    id uuid NOT NULL,
    patient_id uuid NOT NULL,
    doctor_id uuid,
    doctor_name varchar(200),
    visit_date timestamp with time zone,
    status varchar(100),
    is_escalated boolean,
    escalation_level varchar(100),
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    prescription_id uuid,
    clinical_summary jsonb,
    clinical_timeline jsonb,
    workflow_id uuid,
    department character varying,
    ip_progression_summary jsonb,
    CONSTRAINT patient_visits_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX idx_patient_visits_patient_workflow ON public.patient_visits USING btree (patient_id, workflow_id);
CREATE INDEX ix_patient_visits_workflow_id ON public.patient_visits USING btree (workflow_id);


-- ==========================================
-- TABLE: patients
-- ==========================================
CREATE TABLE patients (
    center_id uuid,
    agent_id varchar(128),
    uhid varchar(50) NOT NULL,
    name varchar(100) NOT NULL,
    phone varchar(20),
    phone_captured varchar(20),
    secondary_phone varchar(20),
    email varchar(255),
    age varchar(10),
    gender character varying,
    is_active boolean NOT NULL,
    bookmarked boolean,
    agent_worked_status varchar(50),
    clinical_summary jsonb,
    follow_up_date date,
    id uuid NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    created_by_id varchar(128),
    client_uhid varchar(50),
    workflow_status varchar(100),
    workflow_sub_status varchar(100),
    clinical_timeline jsonb,
    clinical_timeline_by_visits jsonb,
    workflow_secondary_status varchar(100),
    workflow_id uuid,
    stage varchar(100),
    status_action_date timestamp with time zone,
    workflow_type character varying,
    workflow_secondary_sub_status character varying,
    agent_worked_at timestamp with time zone,
    risk_category varchar(100),
    last_visit_date date,
    last_visit jsonb,
    is_verified boolean NOT NULL DEFAULT true,
    verified_by varchar(200),
    last_verified_date timestamp with time zone,
    ip_progression_summary jsonb,
    care_plan_filters jsonb,
    search_vector tsvector,
    counselling_done boolean DEFAULT false,
    package_taken boolean DEFAULT false,
    first_visit boolean DEFAULT false,
    previously_not_interested boolean NOT NULL DEFAULT false,
    CONSTRAINT patients_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX idx_patient_agent_active ON public.patients USING btree (agent_id, is_active);
CREATE INDEX idx_patient_center_active ON public.patients USING btree (center_id, is_active);
CREATE INDEX idx_patient_name_trgm ON public.patients USING gin (name gin_trgm_ops);
CREATE INDEX idx_patients_agent_id ON public.patients USING btree (agent_id);
CREATE INDEX idx_patients_agent_id_active ON public.patients USING btree (agent_id) WHERE (is_active = true);
CREATE INDEX idx_patients_agent_worked ON public.patients USING btree (agent_worked_status, agent_worked_at);
CREATE INDEX idx_patients_name ON public.patients USING btree (name);
CREATE INDEX idx_patients_agent_workflow_status ON public.patients USING btree (agent_id, workflow_status) WHERE ((is_active = true) AND (agent_id IS NOT NULL));
CREATE INDEX idx_patients_booking_bucket ON public.patients USING btree (workflow_status, follow_up_date) WHERE (((workflow_status)::text = 'booking'::text) AND (is_active = true));
CREATE INDEX idx_patients_center_id_active ON public.patients USING btree (center_id) WHERE (is_active = true);
CREATE INDEX idx_patients_center_workflow_status ON public.patients USING btree (center_id, workflow_status) WHERE ((is_active = true) AND (center_id IS NOT NULL));
CREATE INDEX idx_patients_client_uhid ON public.patients USING btree (client_uhid) WHERE (client_uhid IS NOT NULL);
CREATE INDEX idx_patients_couldnt_reach_bucket ON public.patients USING btree (workflow_status, updated_at DESC) WHERE (((workflow_status)::text = 'couldnt_reach'::text) AND (is_active = true));
CREATE INDEX idx_patients_follow_up_bucket ON public.patients USING btree (workflow_status, workflow_secondary_status, follow_up_date) WHERE (((workflow_status)::text = 'follow_up'::text) AND (is_active = true));
CREATE INDEX idx_patients_follow_up_date_range ON public.patients USING btree (follow_up_date) WHERE ((is_active = true) AND (follow_up_date IS NOT NULL));
CREATE INDEX idx_patients_fresh_bucket ON public.patients USING btree (workflow_status, created_at DESC) WHERE (((workflow_status)::text = 'new'::text) AND (is_active = true));
CREATE INDEX idx_patients_no_number_bucket ON public.patients USING btree (workflow_secondary_status, workflow_secondary_sub_status, created_at DESC) WHERE (((workflow_secondary_status)::text = 'couldnt_reach'::text) AND ((workflow_secondary_sub_status)::text = 'no_number'::text) AND (is_active = true));
CREATE INDEX idx_patients_not_interested_bucket ON public.patients USING btree (workflow_status, status_action_date, updated_at DESC) WHERE (((workflow_status)::text = 'not_interested'::text) AND (is_active = true));
CREATE INDEX idx_patients_search_vector ON public.patients USING gin (search_vector);
CREATE INDEX idx_patients_status_action_date_range ON public.patients USING btree (status_action_date) WHERE ((is_active = true) AND (status_action_date IS NOT NULL));
CREATE INDEX idx_patients_todays_call_bucket ON public.patients USING btree (follow_up_date, workflow_secondary_status) WHERE (is_active = true);
CREATE INDEX idx_patients_workflow_id_status ON public.patients USING btree (workflow_id, workflow_status) WHERE (is_active = true);
CREATE INDEX ix_patients_center_id ON public.patients USING btree (center_id);
CREATE INDEX ix_patients_phone ON public.patients USING btree (phone);
CREATE INDEX ix_patients_phone_captured ON public.patients USING btree (phone_captured);
CREATE INDEX ix_patients_risk_category ON public.patients USING btree (risk_category);
CREATE INDEX ix_patients_secondary_phone ON public.patients USING btree (secondary_phone);
CREATE INDEX ix_patients_stage ON public.patients USING btree (stage);
CREATE UNIQUE INDEX ix_patients_uhid ON public.patients USING btree (uhid);
CREATE INDEX ix_patients_workflow_id ON public.patients USING btree (workflow_id);
CREATE INDEX ix_patients_workflow_secondary_status ON public.patients USING btree (workflow_secondary_status);
CREATE INDEX ix_patients_workflow_secondary_sub_status ON public.patients USING btree (workflow_secondary_sub_status);
CREATE INDEX ix_patients_workflow_status ON public.patients USING btree (workflow_status);
CREATE INDEX ix_patients_workflow_sub_status ON public.patients USING btree (workflow_sub_status);
CREATE INDEX ix_patients_workflow_type ON public.patients USING btree (workflow_type);


-- ==========================================
-- TABLE: prescription_files
-- ==========================================
CREATE TABLE prescription_files (
    id uuid NOT NULL,
    prescription_id uuid,
    uploaded_by varchar(128),
    filename varchar(255) NOT NULL,
    original_filename varchar(255),
    file_type varchar(100),
    file_size bigint,
    mime_type varchar(100),
    storage_url varchar(1024),
    bucket_name varchar(200),
    storage_path varchar(500),
    storage_provider varchar(100),
    processing_status USER-DEFINED NOT NULL,
    processing_started_at timestamp without time zone,
    processing_completed_at timestamp without time zone,
    processing_error text,
    extracted_data jsonb,
    confidence_score numeric,
    extraction_method varchar(50),
    checksum varchar(64),
    is_valid boolean NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT prescription_files_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_prescription_files_processing_status ON public.prescription_files USING btree (processing_status);


-- ==========================================
-- TABLE: prescriptions
-- ==========================================
CREATE TABLE prescriptions (
    center_id uuid,
    patient_id uuid,
    uploaded_by varchar(128),
    processed_by varchar(128),
    prescription_number varchar(100),
    status USER-DEFINED NOT NULL,
    ip_admission_advised boolean,
    escalation_status varchar(50),
    escalation_level varchar(100),
    escalation_notes text,
    form_data jsonb NOT NULL,
    extracted_data jsonb NOT NULL,
    confidence_score numeric,
    extraction_method varchar(50),
    quality_score numeric,
    id uuid NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    patient_form_data jsonb,
    is_verified boolean NOT NULL,
    verified_by varchar(128),
    verified_at timestamp without time zone,
    prescription_type varchar(20),
    CONSTRAINT prescriptions_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_prescriptions_center_id ON public.prescriptions USING btree (center_id);
CREATE INDEX ix_prescriptions_form_data_gin ON public.prescriptions USING gin (form_data) WHERE (form_data IS NOT NULL);
CREATE INDEX ix_prescriptions_is_verified ON public.prescriptions USING btree (is_verified);
CREATE INDEX ix_prescriptions_patient_created ON public.prescriptions USING btree (patient_id, created_at) WHERE (patient_id IS NOT NULL);
CREATE INDEX ix_prescriptions_patient_id ON public.prescriptions USING btree (patient_id);
CREATE UNIQUE INDEX ix_prescriptions_prescription_number ON public.prescriptions USING btree (prescription_number);
CREATE INDEX ix_prescriptions_status ON public.prescriptions USING btree (status);
CREATE INDEX ix_prescriptions_uploaded_by_created ON public.prescriptions USING btree (uploaded_by, created_at) WHERE (uploaded_by IS NOT NULL);


-- ==========================================
-- TABLE: reminders
-- ==========================================
CREATE TABLE reminders (
    id uuid NOT NULL,
    patient_id uuid NOT NULL,
    patient_type varchar(50) NOT NULL DEFAULT 'ip_recommendation_patient'::character varying,
    title varchar(255) NOT NULL,
    reminder_date timestamp with time zone NOT NULL,
    notes text,
    user_id varchar(128) NOT NULL,
    status varchar(20) NOT NULL DEFAULT 'pending'::character varying,
    completed_at timestamp with time zone,
    dismissed_at timestamp with time zone,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT reminders_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX idx_reminders_notes_gin ON public.reminders USING gin (notes gin_trgm_ops);
CREATE INDEX idx_reminders_patient_status_user ON public.reminders USING btree (patient_id, status, user_id);
CREATE INDEX ix_reminders_completed_at ON public.reminders USING btree (completed_at);
CREATE INDEX ix_reminders_dismissed_at ON public.reminders USING btree (dismissed_at);
CREATE INDEX ix_reminders_patient_id ON public.reminders USING btree (patient_id);
CREATE INDEX ix_reminders_patient_type ON public.reminders USING btree (patient_type);
CREATE INDEX ix_reminders_reminder_date ON public.reminders USING btree (reminder_date);
CREATE INDEX ix_reminders_status ON public.reminders USING btree (status);
CREATE INDEX ix_reminders_user_id ON public.reminders USING btree (user_id);


-- ==========================================
-- TABLE: roles
-- ==========================================
CREATE TABLE roles (
    name varchar(100) NOT NULL,
    display_name varchar(100) NOT NULL,
    description text,
    role_type varchar(50) NOT NULL,
    permissions jsonb NOT NULL,
    config jsonb NOT NULL,
    is_active boolean NOT NULL,
    id uuid NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT roles_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE UNIQUE INDEX roles_name_key ON public.roles USING btree (name);
CREATE INDEX ix_roles_role_type ON public.roles USING btree (role_type);


-- ==========================================
-- TABLE: schedule_adjustments
-- ==========================================
CREATE TABLE schedule_adjustments (
    id uuid NOT NULL,
    schedule_id uuid NOT NULL,
    occurrence_id uuid,
    adjustment_type varchar(50) NOT NULL,
    reason text,
    adjusted_by_id varchar(128),
    created_at timestamp with time zone NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at timestamp with time zone NOT NULL DEFAULT CURRENT_TIMESTAMP,
    old_date date,
    new_date date,
    old_time time without time zone,
    new_time time without time zone,
    adjusted_at timestamp with time zone NOT NULL,
    CONSTRAINT schedule_adjustments_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_schedule_adjustments_occurrence_id ON public.schedule_adjustments USING btree (occurrence_id);
CREATE INDEX ix_schedule_adjustments_schedule_id ON public.schedule_adjustments USING btree (schedule_id);


-- ==========================================
-- TABLE: schedule_occurrences
-- ==========================================
CREATE TABLE schedule_occurrences (
    id uuid NOT NULL,
    schedule_id uuid NOT NULL,
    scheduled_date date NOT NULL,
    original_date date NOT NULL,
    status varchar(9) NOT NULL,
    appointment_id uuid,
    notes text,
    completed_at timestamp with time zone,
    completed_by_id varchar(128),
    created_at timestamp with time zone NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at timestamp with time zone NOT NULL DEFAULT CURRENT_TIMESTAMP,
    patient_id uuid NOT NULL,
    task_type_id uuid NOT NULL,
    session_number integer NOT NULL,
    scheduled_time time without time zone NOT NULL,
    original_time time without time zone NOT NULL,
    CONSTRAINT schedule_occurrences_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_schedule_occurrences_appointment_id ON public.schedule_occurrences USING btree (appointment_id);
CREATE INDEX ix_schedule_occurrences_patient_id ON public.schedule_occurrences USING btree (patient_id);
CREATE INDEX ix_schedule_occurrences_schedule_id ON public.schedule_occurrences USING btree (schedule_id);
CREATE INDEX ix_schedule_occurrences_scheduled_date ON public.schedule_occurrences USING btree (scheduled_date);
CREATE INDEX ix_schedule_occurrences_status ON public.schedule_occurrences USING btree (status);
CREATE INDEX ix_schedule_occurrences_task_type_id ON public.schedule_occurrences USING btree (task_type_id);


-- ==========================================
-- TABLE: scheduler_logs
-- ==========================================
CREATE TABLE scheduler_logs (
    id uuid NOT NULL DEFAULT gen_random_uuid(),
    log_type varchar(50) NOT NULL,
    operation varchar(100) NOT NULL,
    patient_id uuid,
    visit_id uuid,
    task_id uuid,
    reminder_id uuid,
    created_by_id varchar(100),
    previous_agent_id varchar(100),
    new_agent_id varchar(100),
    assignment_reason text,
    previous_workflow_id uuid,
    new_workflow_id uuid,
    workflow_change_reason text,
    previous_task_type_id uuid,
    new_task_type_id uuid,
    trigger_type varchar(50),
    trigger_task_title text,
    action_type varchar(50),
    reminder_action varchar(20),
    reminder_notes text,
    previous_workflow_status varchar(50),
    new_workflow_status varchar(50),
    previous_workflow_secondary_status varchar(50),
    new_workflow_secondary_status varchar(50),
    error_message text,
    error_stack text,
    error_context jsonb,
    batch_id uuid,
    execution_time_ms integer,
    records_affected integer,
    additional_data jsonb,
    created_at timestamp without time zone DEFAULT now(),
    CONSTRAINT scheduler_logs_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX idx_scheduler_logs_batch_id ON public.scheduler_logs USING btree (batch_id) WHERE (batch_id IS NOT NULL);
CREATE INDEX idx_scheduler_logs_created_at ON public.scheduler_logs USING btree (created_at);
CREATE INDEX idx_scheduler_logs_log_type ON public.scheduler_logs USING btree (log_type);
CREATE INDEX idx_scheduler_logs_new_agent_id ON public.scheduler_logs USING btree (new_agent_id) WHERE (new_agent_id IS NOT NULL);
CREATE INDEX idx_scheduler_logs_patient_id ON public.scheduler_logs USING btree (patient_id) WHERE (patient_id IS NOT NULL);
CREATE INDEX idx_scheduler_logs_task_id ON public.scheduler_logs USING btree (task_id) WHERE (task_id IS NOT NULL);
CREATE INDEX idx_scheduler_logs_trigger_type ON public.scheduler_logs USING btree (trigger_type) WHERE (trigger_type IS NOT NULL);


-- ==========================================
-- TABLE: status_transitions
-- ==========================================
CREATE TABLE status_transitions (
    id uuid NOT NULL,
    workflow_id uuid NOT NULL,
    from_status_id uuid,
    to_status_id uuid,
    transition_name varchar(100),
    conditions jsonb,
    required_fields jsonb,
    auto_actions jsonb,
    is_allowed boolean NOT NULL,
    display_order integer NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT status_transitions_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_status_transitions_from_status_id ON public.status_transitions USING btree (from_status_id);
CREATE INDEX ix_status_transitions_to_status_id ON public.status_transitions USING btree (to_status_id);
CREATE INDEX ix_status_transitions_workflow_id ON public.status_transitions USING btree (workflow_id);


-- ==========================================
-- TABLE: system_config
-- ==========================================
CREATE TABLE system_config (
    hospital_id uuid,
    config_key varchar(100) NOT NULL,
    config_value jsonb NOT NULL,
    description text,
    is_active boolean NOT NULL,
    is_encrypted boolean NOT NULL,
    config_type varchar(50) NOT NULL,
    environment varchar(20) NOT NULL,
    version integer NOT NULL,
    id uuid NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    workflow_id uuid,
    CONSTRAINT system_config_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_system_config_config_key ON public.system_config USING btree (config_key);
CREATE INDEX ix_system_config_hospital_id ON public.system_config USING btree (hospital_id);
CREATE INDEX ix_system_config_workflow_id ON public.system_config USING btree (workflow_id);


-- ==========================================
-- TABLE: system_config_versions
-- ==========================================
CREATE TABLE system_config_versions (
    config_id uuid NOT NULL,
    hospital_id uuid,
    config_key varchar(100) NOT NULL,
    config_value jsonb NOT NULL,
    description text,
    is_active boolean NOT NULL,
    is_encrypted boolean NOT NULL,
    config_type varchar(50) NOT NULL,
    environment varchar(20) NOT NULL,
    version integer NOT NULL,
    change_reason text,
    changed_by varchar(128),
    id uuid NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT system_config_versions_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_system_config_versions_config_id ON public.system_config_versions USING btree (config_id);
CREATE INDEX ix_system_config_versions_config_key ON public.system_config_versions USING btree (config_key);


-- ==========================================
-- TABLE: task_snapshots
-- ==========================================
CREATE TABLE task_snapshots (
    id uuid NOT NULL,
    snapshot_date timestamp without time zone NOT NULL,
    workflow_code character varying NOT NULL,
    bucket_code character varying NOT NULL,
    total_tasks integer NOT NULL DEFAULT 0,
    task_breakdown jsonb NOT NULL DEFAULT '{}'::jsonb,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT task_snapshots_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_task_snapshots_date_workflow ON public.task_snapshots USING btree (snapshot_date, workflow_code);
CREATE INDEX ix_task_snapshots_snapshot_date ON public.task_snapshots USING btree (snapshot_date);
CREATE INDEX ix_task_snapshots_workflow_code ON public.task_snapshots USING btree (workflow_code);


-- ==========================================
-- TABLE: task_transfer_logs
-- ==========================================
CREATE TABLE task_transfer_logs (
    id uuid NOT NULL DEFAULT gen_random_uuid(),
    visit_action_id uuid NOT NULL,
    patient_id uuid NOT NULL,
    from_agent_id varchar(128),
    to_agent_id varchar(128),
    doctor_name varchar(255),
    matched_coordinator boolean DEFAULT false,
    transferred_by_id varchar(128),
    created_at timestamp with time zone DEFAULT now(),
    CONSTRAINT task_transfer_logs_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX idx_ttl_visit_action ON public.task_transfer_logs USING btree (visit_action_id);
CREATE INDEX idx_ttl_patient ON public.task_transfer_logs USING btree (patient_id);


-- ==========================================
-- TABLE: task_types
-- ==========================================
CREATE TABLE task_types (
    id uuid NOT NULL,
    is_active boolean NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    workflow_id uuid NOT NULL,
    task_type_code varchar(50) NOT NULL,
    task_type_name varchar(100) NOT NULL,
    description text,
    default_status_id uuid,
    default_bucket_id uuid,
    workflow_config jsonb,
    auto_create_reminder boolean DEFAULT false,
    CONSTRAINT task_types_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_task_types_task_type_code ON public.task_types USING btree (task_type_code);
CREATE INDEX ix_task_types_workflow_id ON public.task_types USING btree (workflow_id);


-- ==========================================
-- TABLE: user_sessions
-- ==========================================
CREATE TABLE user_sessions (
    id uuid NOT NULL,
    shadow_user_id varchar(128) NOT NULL,
    actual_user_id varchar(128) NOT NULL,
    session_token varchar(255),
    started_at timestamp with time zone NOT NULL,
    ended_at timestamp with time zone,
    is_active boolean NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT user_sessions_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_user_sessions_actual_user_active ON public.user_sessions USING btree (actual_user_id, is_active);
CREATE INDEX ix_user_sessions_session_token ON public.user_sessions USING btree (session_token);
CREATE INDEX ix_user_sessions_shadow_user_active ON public.user_sessions USING btree (shadow_user_id, is_active);


-- ==========================================
-- TABLE: users
-- ==========================================
CREATE TABLE users (
    id varchar(128) NOT NULL,
    email varchar(255) NOT NULL,
    hashed_password varchar(255),
    first_name varchar(100) NOT NULL,
    last_name varchar(100) NOT NULL,
    phone varchar(20),
    is_active boolean NOT NULL,
    role_id uuid,
    department_id uuid,
    center_id uuid NOT NULL,
    fcm_token varchar(255),
    user_config jsonb NOT NULL,
    data jsonb NOT NULL,
    login_count integer NOT NULL,
    last_login timestamp without time zone,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    is_shadow boolean NOT NULL DEFAULT false,
    allowed_shadow_users jsonb,
    last_task_assignment_at timestamp with time zone,
    CONSTRAINT users_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE UNIQUE INDEX ix_users_email ON public.users USING btree (email);
CREATE INDEX ix_users_id ON public.users USING btree (id);
CREATE INDEX ix_users_role_id ON public.users USING btree (role_id);


-- ==========================================
-- TABLE: visits_actions
-- ==========================================
CREATE TABLE visits_actions (
    id uuid NOT NULL,
    patient_id uuid NOT NULL,
    visit_id uuid,
    created_by_id varchar(128),
    acted_by_id varchar(128),
    task_type_id uuid,
    action_type varchar(100),
    status varchar(50) NOT NULL,
    title varchar(255) NOT NULL,
    description text,
    urgency varchar(50),
    revenue_potential integer,
    source varchar(100),
    evidence text,
    due_date timestamp with time zone,
    associated_appointment_id uuid,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    workflow_id uuid,
    workflow_type varchar(50),
    workflow_status varchar(100),
    workflow_sub_status varchar(100),
    workflow_secondary_status varchar(100),
    workflow_secondary_sub_status varchar(100),
    follow_up_date date,
    status_action_date timestamp with time zone,
    agent_worked_status character varying,
    agent_worked_at timestamp with time zone,
    agent_id character varying,
    first_level_assigned_at timestamp without time zone,
    is_fitness_case boolean DEFAULT false,
    transfer_doctor_name varchar(255),
    transferred_at timestamp with time zone,
    transferred_by_id varchar(128),
    CONSTRAINT visits_actions_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX idx_visits_actions_first_level ON public.visits_actions USING btree (task_type_id, created_by_id, agent_id);
CREATE INDEX idx_visits_actions_first_level_assigned_at ON public.visits_actions USING btree (first_level_assigned_at) WHERE (first_level_assigned_at IS NOT NULL);
CREATE INDEX idx_visits_actions_patient_id ON public.visits_actions USING btree (patient_id);
CREATE INDEX idx_visits_actions_second_level_filters ON public.visits_actions USING btree (action_type, workflow_status, workflow_secondary_sub_status, agent_id) WHERE ((action_type)::text = ANY (ARRAY[('radiology_test'::character varying)::text, ('lab_test'::character varying)::text]));
CREATE INDEX idx_visits_actions_status_task_type ON public.visits_actions USING btree (status, task_type_id) WHERE ((status)::text = ANY (ARRAY[('pending'::character varying)::text, ('in_progress'::character varying)::text]));
CREATE INDEX idx_visits_actions_title_gin ON public.visits_actions USING gin (title gin_trgm_ops);
CREATE INDEX idx_visits_actions_visit_id ON public.visits_actions USING btree (visit_id);
CREATE INDEX ix_visit_actions_agent_created ON public.visits_actions USING btree (agent_id, created_at) WHERE (agent_id IS NOT NULL);
CREATE INDEX ix_visit_actions_patient_created ON public.visits_actions USING btree (patient_id, created_at);
CREATE INDEX ix_visit_actions_status_created ON public.visits_actions USING btree (status, created_at);
CREATE INDEX ix_visit_actions_task_status_agent_created ON public.visits_actions USING btree (task_type_id, workflow_status, agent_id, created_at) WHERE (task_type_id IS NOT NULL);
CREATE INDEX ix_visit_actions_workflow_created ON public.visits_actions USING btree (workflow_id, created_at) WHERE (workflow_id IS NOT NULL);
CREATE INDEX ix_visit_actions_workflow_type_created ON public.visits_actions USING btree (workflow_type, created_at) WHERE (workflow_type IS NOT NULL);


-- ==========================================
-- TABLE: workflow_buckets
-- ==========================================
CREATE TABLE workflow_buckets (
    id uuid NOT NULL DEFAULT gen_random_uuid(),
    display_order integer NOT NULL,
    config jsonb,
    is_visible boolean NOT NULL,
    is_active boolean NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    workflow_id uuid NOT NULL,
    bucket_code varchar(50) NOT NULL,
    bucket_name varchar(100) NOT NULL,
    bucket_type varchar(12) NOT NULL,
    CONSTRAINT workflow_buckets_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_workflow_buckets_bucket_code ON public.workflow_buckets USING btree (bucket_code);
CREATE INDEX ix_workflow_buckets_workflow_id ON public.workflow_buckets USING btree (workflow_id);


-- ==========================================
-- TABLE: workflow_rules
-- ==========================================
CREATE TABLE workflow_rules (
    id uuid NOT NULL,
    workflow_id uuid NOT NULL,
    rule_code varchar(50) NOT NULL,
    rule_name varchar(100) NOT NULL,
    description text,
    rule_type varchar(50) NOT NULL,
    trigger_conditions jsonb,
    actions jsonb,
    priority integer NOT NULL,
    is_active boolean NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    CONSTRAINT workflow_rules_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_workflow_rules_rule_code ON public.workflow_rules USING btree (rule_code);
CREATE INDEX ix_workflow_rules_rule_type ON public.workflow_rules USING btree (rule_type);
CREATE INDEX ix_workflow_rules_workflow_id ON public.workflow_rules USING btree (workflow_id);


-- ==========================================
-- TABLE: workflow_statuses
-- ==========================================
CREATE TABLE workflow_statuses (
    id uuid NOT NULL,
    is_active boolean NOT NULL,
    config jsonb,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    is_initial_state boolean NOT NULL,
    workflow_id uuid NOT NULL,
    bucket_id uuid,
    parent_status_id uuid,
    status_code varchar(50) NOT NULL,
    status_name varchar(300) NOT NULL,
    status_type varchar(20) NOT NULL,
    is_terminal boolean NOT NULL,
    CONSTRAINT workflow_statuses_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX ix_workflow_statuses_bucket_id ON public.workflow_statuses USING btree (bucket_id);
CREATE INDEX ix_workflow_statuses_parent_status_id ON public.workflow_statuses USING btree (parent_status_id);
CREATE INDEX ix_workflow_statuses_status_code ON public.workflow_statuses USING btree (status_code);
CREATE INDEX ix_workflow_statuses_workflow_id ON public.workflow_statuses USING btree (workflow_id);


-- ==========================================
-- TABLE: workflows
-- ==========================================
CREATE TABLE workflows (
    id uuid NOT NULL,
    workflow_code varchar(50) NOT NULL,
    workflow_name varchar(100) NOT NULL,
    description text,
    has_patient_view boolean NOT NULL,
    has_task_view boolean NOT NULL,
    default_view varchar(20) NOT NULL,
    agent_config jsonb,
    is_active boolean NOT NULL,
    created_at timestamp with time zone NOT NULL DEFAULT now(),
    updated_at timestamp with time zone NOT NULL DEFAULT now(),
    workflow_entity_type varchar(100) NOT NULL,
    priority integer NOT NULL DEFAULT 0,
    CONSTRAINT workflows_pkey PRIMARY KEY (id)
);

-- Indexes
CREATE INDEX idx_workflows_code ON public.workflows USING btree (workflow_code);
CREATE UNIQUE INDEX ix_workflows_workflow_code ON public.workflows USING btree (workflow_code);
CREATE INDEX ix_workflows_workflow_name ON public.workflows USING btree (workflow_name);


-- ==========================================
-- FOREIGN KEY CONSTRAINTS
-- ==========================================

ALTER TABLE analytics_daily_summary ADD CONSTRAINT analytics_daily_summary_center_id_fkey FOREIGN KEY (center_id) REFERENCES centers(id);
ALTER TABLE analytics_daily_summary ADD CONSTRAINT analytics_daily_summary_user_id_fkey FOREIGN KEY (user_id) REFERENCES users(id);
ALTER TABLE analytics_events ADD CONSTRAINT analytics_events_center_id_fkey FOREIGN KEY (center_id) REFERENCES centers(id);
ALTER TABLE analytics_events ADD CONSTRAINT analytics_events_user_id_fkey FOREIGN KEY (user_id) REFERENCES users(id);
ALTER TABLE appointments ADD CONSTRAINT appointments_cancelled_by_id_fkey FOREIGN KEY (cancelled_by_id) REFERENCES users(id);
ALTER TABLE appointments ADD CONSTRAINT appointments_completed_by_id_fkey FOREIGN KEY (completed_by_id) REFERENCES users(id);
ALTER TABLE appointments ADD CONSTRAINT appointments_created_by_id_fkey FOREIGN KEY (created_by_id) REFERENCES users(id);
ALTER TABLE appointments ADD CONSTRAINT appointments_doctor_id_fkey FOREIGN KEY (doctor_id) REFERENCES doctors(id);
ALTER TABLE appointments ADD CONSTRAINT appointments_marked_by_id_fkey FOREIGN KEY (marked_by_id) REFERENCES users(id);
ALTER TABLE appointments ADD CONSTRAINT appointments_patient_id_fkey FOREIGN KEY (patient_id) REFERENCES patients(id);
ALTER TABLE appointments ADD CONSTRAINT appointments_rescheduled_from_id_fkey FOREIGN KEY (rescheduled_from_id) REFERENCES appointments(id);
ALTER TABLE appointments ADD CONSTRAINT appointments_visit_id_fkey FOREIGN KEY (visit_id) REFERENCES patient_visits(id);
ALTER TABLE appointments ADD CONSTRAINT appointments_workflow_id_fkey FOREIGN KEY (workflow_id) REFERENCES workflows(id);
ALTER TABLE audit_logs ADD CONSTRAINT audit_logs_center_id_fkey FOREIGN KEY (center_id) REFERENCES centers(id);
ALTER TABLE audit_logs ADD CONSTRAINT audit_logs_user_id_fkey FOREIGN KEY (user_id) REFERENCES users(id);
ALTER TABLE call_derived_analytics ADD CONSTRAINT call_derived_analytics_call_history_id_fkey FOREIGN KEY (call_history_id) REFERENCES call_history(id);
ALTER TABLE call_derived_analytics ADD CONSTRAINT call_derived_analytics_patient_id_fkey FOREIGN KEY (patient_id) REFERENCES patients(id);
ALTER TABLE call_history ADD CONSTRAINT call_history_created_by_id_fkey FOREIGN KEY (created_by_id) REFERENCES users(id);
ALTER TABLE call_history ADD CONSTRAINT call_history_patient_id_fkey FOREIGN KEY (patient_id) REFERENCES patients(id);
ALTER TABLE call_history ADD CONSTRAINT call_history_workflow_id_fkey FOREIGN KEY (workflow_id) REFERENCES workflows(id);
ALTER TABLE centers ADD CONSTRAINT centers_hospital_id_fkey FOREIGN KEY (hospital_id) REFERENCES hospitals(id);
ALTER TABLE doctors ADD CONSTRAINT doctors_department_id_fkey FOREIGN KEY (department_id) REFERENCES departments(id);
ALTER TABLE escalation_configs ADD CONSTRAINT escalation_configs_updated_by_fkey FOREIGN KEY (updated_by) REFERENCES users(id);
ALTER TABLE escalation_email_replies ADD CONSTRAINT escalation_email_replies_escalation_id_fkey FOREIGN KEY (escalation_id) REFERENCES escalations(escalation_id);
ALTER TABLE escalation_history ADD CONSTRAINT escalation_history_changed_by_fkey FOREIGN KEY (changed_by) REFERENCES users(id);
ALTER TABLE escalation_history ADD CONSTRAINT escalation_history_escalation_db_id_fkey FOREIGN KEY (escalation_db_id) REFERENCES escalations(id);
ALTER TABLE escalation_matrices ADD CONSTRAINT escalation_matrices_hospital_id_fkey FOREIGN KEY (hospital_id) REFERENCES hospitals(id);
ALTER TABLE escalation_rule_versions ADD CONSTRAINT escalation_rule_versions_changed_by_fkey FOREIGN KEY (changed_by) REFERENCES users(id);
ALTER TABLE escalation_rule_versions ADD CONSTRAINT escalation_rule_versions_rule_id_fkey FOREIGN KEY (rule_id) REFERENCES escalation_rules(id);
ALTER TABLE escalation_rules ADD CONSTRAINT escalation_rules_center_id_fkey FOREIGN KEY (center_id) REFERENCES centers(id);
ALTER TABLE escalation_rules ADD CONSTRAINT escalation_rules_created_by_fkey FOREIGN KEY (created_by) REFERENCES users(id);
ALTER TABLE escalation_rules ADD CONSTRAINT escalation_rules_escalate_to_user_fkey FOREIGN KEY (escalate_to_user) REFERENCES users(id);
ALTER TABLE escalation_rules ADD CONSTRAINT escalation_rules_updated_by_fkey FOREIGN KEY (updated_by) REFERENCES users(id);
ALTER TABLE escalation_rules ADD CONSTRAINT escalation_rules_workflow_id_fkey FOREIGN KEY (workflow_id) REFERENCES workflows(id);
ALTER TABLE escalations ADD CONSTRAINT escalations_assigned_to_fkey FOREIGN KEY (assigned_to) REFERENCES users(id);
ALTER TABLE escalations ADD CONSTRAINT escalations_center_id_fkey FOREIGN KEY (center_id) REFERENCES centers(id);
ALTER TABLE escalations ADD CONSTRAINT escalations_created_by_fkey FOREIGN KEY (created_by) REFERENCES users(id);
ALTER TABLE escalations ADD CONSTRAINT escalations_hospital_id_fkey FOREIGN KEY (hospital_id) REFERENCES hospitals(id);
ALTER TABLE escalations ADD CONSTRAINT escalations_rule_id_fkey FOREIGN KEY (rule_id) REFERENCES escalation_rules(id);
ALTER TABLE escalations ADD CONSTRAINT escalations_workflow_id_fkey FOREIGN KEY (workflow_id) REFERENCES workflows(id);
ALTER TABLE nursing_visit_log ADD CONSTRAINT fk_nursing_doctor FOREIGN KEY (doctor_id) REFERENCES doctors(id);
ALTER TABLE patient_schedules ADD CONSTRAINT fk_patient_schedules_visit_action_id FOREIGN KEY (visit_action_id) REFERENCES visits_actions(id);
ALTER TABLE schedule_occurrences ADD CONSTRAINT fk_schedule_occurrences_patient FOREIGN KEY (patient_id) REFERENCES patients(id);
ALTER TABLE schedule_occurrences ADD CONSTRAINT fk_schedule_occurrences_task_type FOREIGN KEY (task_type_id) REFERENCES task_types(id);
ALTER TABLE patient_schedules ADD CONSTRAINT patient_schedules_created_by_id_fkey FOREIGN KEY (created_by_id) REFERENCES users(id);
ALTER TABLE patient_schedules ADD CONSTRAINT patient_schedules_patient_id_fkey FOREIGN KEY (patient_id) REFERENCES patients(id);
ALTER TABLE patient_schedules ADD CONSTRAINT patient_schedules_task_type_id_fkey FOREIGN KEY (task_type_id) REFERENCES task_types(id);
ALTER TABLE patient_schedules ADD CONSTRAINT patient_schedules_workflow_id_fkey FOREIGN KEY (workflow_id) REFERENCES workflows(id);
ALTER TABLE patient_visits ADD CONSTRAINT patient_visits_doctor_id_fkey FOREIGN KEY (doctor_id) REFERENCES doctors(id);
ALTER TABLE patient_visits ADD CONSTRAINT patient_visits_patient_id_fkey FOREIGN KEY (patient_id) REFERENCES patients(id);
ALTER TABLE patient_visits ADD CONSTRAINT patient_visits_prescription_id_fkey FOREIGN KEY (prescription_id) REFERENCES prescriptions(id);
ALTER TABLE patient_visits ADD CONSTRAINT patient_visits_workflow_id_fkey FOREIGN KEY (workflow_id) REFERENCES workflows(id);
ALTER TABLE patients ADD CONSTRAINT patients_agent_id_fkey FOREIGN KEY (agent_id) REFERENCES users(id);
ALTER TABLE patients ADD CONSTRAINT patients_center_id_fkey FOREIGN KEY (center_id) REFERENCES centers(id);
ALTER TABLE patients ADD CONSTRAINT patients_created_by_id_fkey FOREIGN KEY (created_by_id) REFERENCES users(id);
ALTER TABLE patients ADD CONSTRAINT patients_workflow_id_fkey FOREIGN KEY (workflow_id) REFERENCES workflows(id);
ALTER TABLE prescription_files ADD CONSTRAINT prescription_files_prescription_id_fkey FOREIGN KEY (prescription_id) REFERENCES prescriptions(id);
ALTER TABLE prescription_files ADD CONSTRAINT prescription_files_uploaded_by_fkey FOREIGN KEY (uploaded_by) REFERENCES users(id);
ALTER TABLE prescriptions ADD CONSTRAINT prescriptions_center_id_fkey FOREIGN KEY (center_id) REFERENCES centers(id);
ALTER TABLE prescriptions ADD CONSTRAINT prescriptions_patient_id_fkey FOREIGN KEY (patient_id) REFERENCES patients(id);
ALTER TABLE prescriptions ADD CONSTRAINT prescriptions_processed_by_fkey FOREIGN KEY (processed_by) REFERENCES users(id);
ALTER TABLE prescriptions ADD CONSTRAINT prescriptions_uploaded_by_fkey FOREIGN KEY (uploaded_by) REFERENCES users(id);
ALTER TABLE prescriptions ADD CONSTRAINT prescriptions_verified_by_fkey FOREIGN KEY (verified_by) REFERENCES users(id);
ALTER TABLE reminders ADD CONSTRAINT reminders_patient_id_fkey FOREIGN KEY (patient_id) REFERENCES patients(id);
ALTER TABLE reminders ADD CONSTRAINT reminders_user_id_fkey FOREIGN KEY (user_id) REFERENCES users(id);
ALTER TABLE schedule_adjustments ADD CONSTRAINT schedule_adjustments_adjusted_by_id_fkey FOREIGN KEY (adjusted_by_id) REFERENCES users(id);
ALTER TABLE schedule_adjustments ADD CONSTRAINT schedule_adjustments_occurrence_id_fkey FOREIGN KEY (occurrence_id) REFERENCES schedule_occurrences(id);
ALTER TABLE schedule_adjustments ADD CONSTRAINT schedule_adjustments_schedule_id_fkey FOREIGN KEY (schedule_id) REFERENCES patient_schedules(id);
ALTER TABLE schedule_occurrences ADD CONSTRAINT schedule_occurrences_appointment_id_fkey FOREIGN KEY (appointment_id) REFERENCES appointments(id);
ALTER TABLE schedule_occurrences ADD CONSTRAINT schedule_occurrences_completed_by_id_fkey FOREIGN KEY (completed_by_id) REFERENCES users(id);
ALTER TABLE schedule_occurrences ADD CONSTRAINT schedule_occurrences_schedule_id_fkey FOREIGN KEY (schedule_id) REFERENCES patient_schedules(id);
ALTER TABLE status_transitions ADD CONSTRAINT status_transitions_from_status_id_fkey FOREIGN KEY (from_status_id) REFERENCES workflow_statuses(id);
ALTER TABLE status_transitions ADD CONSTRAINT status_transitions_to_status_id_fkey FOREIGN KEY (to_status_id) REFERENCES workflow_statuses(id);
ALTER TABLE status_transitions ADD CONSTRAINT status_transitions_workflow_id_fkey FOREIGN KEY (workflow_id) REFERENCES workflows(id);
ALTER TABLE system_config ADD CONSTRAINT system_config_hospital_id_fkey FOREIGN KEY (hospital_id) REFERENCES hospitals(id);
ALTER TABLE system_config_versions ADD CONSTRAINT system_config_versions_changed_by_fkey FOREIGN KEY (changed_by) REFERENCES users(id);
ALTER TABLE system_config_versions ADD CONSTRAINT system_config_versions_config_id_fkey FOREIGN KEY (config_id) REFERENCES system_config(id);
ALTER TABLE system_config ADD CONSTRAINT system_config_workflow_id_fkey FOREIGN KEY (workflow_id) REFERENCES workflows(id);
ALTER TABLE task_types ADD CONSTRAINT task_types_default_bucket_id_fkey FOREIGN KEY (default_bucket_id) REFERENCES workflow_buckets(id);
ALTER TABLE task_types ADD CONSTRAINT task_types_default_status_id_fkey FOREIGN KEY (default_status_id) REFERENCES workflow_statuses(id);
ALTER TABLE task_types ADD CONSTRAINT task_types_workflow_id_fkey FOREIGN KEY (workflow_id) REFERENCES workflows(id);
ALTER TABLE user_sessions ADD CONSTRAINT user_sessions_actual_user_id_fkey FOREIGN KEY (actual_user_id) REFERENCES users(id);
ALTER TABLE user_sessions ADD CONSTRAINT user_sessions_shadow_user_id_fkey FOREIGN KEY (shadow_user_id) REFERENCES users(id);
ALTER TABLE users ADD CONSTRAINT users_center_id_fkey FOREIGN KEY (center_id) REFERENCES centers(id);
ALTER TABLE users ADD CONSTRAINT users_department_id_fkey FOREIGN KEY (department_id) REFERENCES departments(id);
ALTER TABLE users ADD CONSTRAINT users_role_id_fkey FOREIGN KEY (role_id) REFERENCES roles(id);
ALTER TABLE visits_actions ADD CONSTRAINT visits_actions_acted_by_id_fkey FOREIGN KEY (acted_by_id) REFERENCES users(id);
ALTER TABLE visits_actions ADD CONSTRAINT visits_actions_created_by_id_fkey FOREIGN KEY (created_by_id) REFERENCES users(id);
ALTER TABLE visits_actions ADD CONSTRAINT visits_actions_patient_id_fkey FOREIGN KEY (patient_id) REFERENCES patients(id);
ALTER TABLE visits_actions ADD CONSTRAINT visits_actions_task_type_id_fkey FOREIGN KEY (task_type_id) REFERENCES task_types(id);
ALTER TABLE visits_actions ADD CONSTRAINT visits_actions_visit_id_fkey FOREIGN KEY (visit_id) REFERENCES patient_visits(id);
ALTER TABLE visits_actions ADD CONSTRAINT visits_actions_workflow_id_fkey FOREIGN KEY (workflow_id) REFERENCES workflows(id);
ALTER TABLE workflow_buckets ADD CONSTRAINT workflow_buckets_workflow_id_fkey FOREIGN KEY (workflow_id) REFERENCES workflows(id);
ALTER TABLE workflow_rules ADD CONSTRAINT workflow_rules_workflow_id_fkey FOREIGN KEY (workflow_id) REFERENCES workflows(id);
ALTER TABLE workflow_statuses ADD CONSTRAINT workflow_statuses_bucket_id_fkey FOREIGN KEY (bucket_id) REFERENCES workflow_buckets(id);
ALTER TABLE workflow_statuses ADD CONSTRAINT workflow_statuses_parent_status_id_fkey FOREIGN KEY (parent_status_id) REFERENCES workflow_statuses(id);
ALTER TABLE workflow_statuses ADD CONSTRAINT workflow_statuses_workflow_id_fkey FOREIGN KEY (workflow_id) REFERENCES workflows(id);
ALTER TABLE bulk_import_batches ADD CONSTRAINT bulk_import_batches_center_id_fkey FOREIGN KEY (center_id) REFERENCES centers(id);
ALTER TABLE bulk_import_batches ADD CONSTRAINT bulk_import_batches_created_by_id_fkey FOREIGN KEY (created_by_id) REFERENCES users(id);
ALTER TABLE visits_actions ADD CONSTRAINT visits_actions_transferred_by_id_fkey FOREIGN KEY (transferred_by_id) REFERENCES users(id);
ALTER TABLE doctor_coordinator_mappings ADD CONSTRAINT doctor_coordinator_mappings_coordinator_user_id_fkey FOREIGN KEY (coordinator_user_id) REFERENCES users(id);
ALTER TABLE task_transfer_logs ADD CONSTRAINT task_transfer_logs_visit_action_id_fkey FOREIGN KEY (visit_action_id) REFERENCES visits_actions(id);
ALTER TABLE task_transfer_logs ADD CONSTRAINT task_transfer_logs_patient_id_fkey FOREIGN KEY (patient_id) REFERENCES patients(id);
ALTER TABLE task_transfer_logs ADD CONSTRAINT task_transfer_logs_from_agent_id_fkey FOREIGN KEY (from_agent_id) REFERENCES users(id);
ALTER TABLE task_transfer_logs ADD CONSTRAINT task_transfer_logs_to_agent_id_fkey FOREIGN KEY (to_agent_id) REFERENCES users(id);
ALTER TABLE task_transfer_logs ADD CONSTRAINT task_transfer_logs_transferred_by_id_fkey FOREIGN KEY (transferred_by_id) REFERENCES users(id);
ALTER TABLE disposition_escalation_configs ADD CONSTRAINT disposition_escalation_configs_center_id_fkey FOREIGN KEY (center_id) REFERENCES centers(id);
ALTER TABLE disposition_escalation_configs ADD CONSTRAINT disposition_escalation_configs_handler_user_id_fkey FOREIGN KEY (handler_user_id) REFERENCES users(id);
ALTER TABLE disposition_escalations ADD CONSTRAINT disposition_escalations_center_id_fkey FOREIGN KEY (center_id) REFERENCES centers(id);
ALTER TABLE disposition_escalations ADD CONSTRAINT disposition_escalations_patient_id_fkey FOREIGN KEY (patient_id) REFERENCES patients(id);
ALTER TABLE disposition_escalations ADD CONSTRAINT disposition_escalations_encounter_id_fkey FOREIGN KEY (encounter_id) REFERENCES patient_visits(id);
ALTER TABLE disposition_escalations ADD CONSTRAINT disposition_escalations_doctor_id_fkey FOREIGN KEY (doctor_id) REFERENCES doctors(id);
ALTER TABLE disposition_escalations ADD CONSTRAINT disposition_escalations_created_by_fkey FOREIGN KEY (created_by) REFERENCES users(id);
ALTER TABLE disposition_escalations ADD CONSTRAINT disposition_escalations_assigned_to_fkey FOREIGN KEY (assigned_to) REFERENCES users(id);
ALTER TABLE disposition_escalations ADD CONSTRAINT disposition_escalations_config_id_fkey FOREIGN KEY (config_id) REFERENCES disposition_escalation_configs(id);
ALTER TABLE disposition_escalation_events ADD CONSTRAINT disposition_escalation_events_escalation_id_fkey FOREIGN KEY (escalation_id) REFERENCES disposition_escalations(id);
ALTER TABLE disposition_escalation_events ADD CONSTRAINT disposition_escalation_events_actor_id_fkey FOREIGN KEY (actor_id) REFERENCES users(id);
ALTER TABLE disposition_escalation_nudges ADD CONSTRAINT disposition_escalation_nudges_escalation_id_fkey FOREIGN KEY (escalation_id) REFERENCES disposition_escalations(id);
ALTER TABLE disposition_escalation_nudges ADD CONSTRAINT disposition_escalation_nudges_sent_by_fkey FOREIGN KEY (sent_by) REFERENCES users(id);
ALTER TABLE disposition_escalation_nudges ADD CONSTRAINT disposition_escalation_nudges_sent_to_fkey FOREIGN KEY (sent_to) REFERENCES users(id);
ALTER TABLE notifications ADD CONSTRAINT notifications_user_id_fkey FOREIGN KEY (user_id) REFERENCES users(id);
ALTER TABLE notifications ADD CONSTRAINT notifications_visit_id_fkey FOREIGN KEY (visit_id) REFERENCES patient_visits(id);
ALTER TABLE notifications ADD CONSTRAINT notifications_action_id_fkey FOREIGN KEY (action_id) REFERENCES visits_actions(id);
ALTER TABLE floor_counsellor_mappings ADD CONSTRAINT floor_counsellor_mappings_counsellor_user_id_fkey FOREIGN KEY (counsellor_user_id) REFERENCES users(id);
ALTER TABLE floor_counsellor_mappings ADD CONSTRAINT floor_counsellor_mappings_center_id_fkey FOREIGN KEY (center_id) REFERENCES centers(id);
ALTER TABLE call_history ADD CONSTRAINT call_history_escalation_id_fkey FOREIGN KEY (escalation_id) REFERENCES disposition_escalations(id);
ALTER TABLE disposition_escalations ADD CONSTRAINT disposition_escalations_original_agent_id_fkey FOREIGN KEY (original_agent_id) REFERENCES users(id);
ALTER TABLE disposition_escalation_attachments ADD CONSTRAINT disposition_escalation_attachments_escalation_id_fkey FOREIGN KEY (escalation_id) REFERENCES disposition_escalations(id);
ALTER TABLE disposition_escalation_attachments ADD CONSTRAINT disposition_escalation_attachments_uploaded_by_fkey FOREIGN KEY (uploaded_by) REFERENCES users(id);
ALTER TABLE legacy_escalation_rules ADD CONSTRAINT legacy_escalation_rules_center_id_fkey FOREIGN KEY (center_id) REFERENCES centers(id);
ALTER TABLE legacy_escalation_rules ADD CONSTRAINT legacy_escalation_rules_escalate_to_user_fkey FOREIGN KEY (escalate_to_user) REFERENCES users(id);
ALTER TABLE ni_caller_department_mappings ADD CONSTRAINT ni_caller_department_mappings_center_id_fkey FOREIGN KEY (center_id) REFERENCES centers(id);
ALTER TABLE ni_caller_department_mappings ADD CONSTRAINT ni_caller_department_mappings_user_id_fkey FOREIGN KEY (user_id) REFERENCES users(id);