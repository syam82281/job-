DO $$
BEGIN
    IF NOT EXISTS (
        SELECT 1 FROM upload_batches
        WHERE filename LIKE 'synthetic_fake_1000_%'
    ) THEN
        WITH batches AS (
            INSERT INTO upload_batches (
                filename, section, source_application, total_rows,
                successful_rows, failed_rows, status, created_at
            )
            SELECT
                'synthetic_fake_1000_' || v.source_application || '_' || v.section || '.csv',
                v.section,
                v.source_application,
                125,
                125,
                0,
                'completed',
                now()
            FROM (VALUES
                ('job_verification', 'F'),
                ('job_verification', 'T&D'),
                ('job_verification', 'Z'),
                ('job_verification', 'P&D'),
                ('passport_verification', 'F'),
                ('passport_verification', 'T&D'),
                ('passport_verification', 'Z'),
                ('passport_verification', 'P&D')
            ) AS v(source_application, section)
            RETURNING id, section, source_application
        )
        INSERT INTO verification_records (
            source_application, section, state, district, application_number,
            person_name, payload, upload_batch_id, created_at
        )
        SELECT
            src.source_application,
            sec.section,
            'TEST_STATE',
            'TEST_DISTRICT_' || lpad(((g.n - 1) % 20 + 1)::text, 2, '0'),
            'TEST-APP-' || lpad(g.n::text, 6, '0'),
            'Test Person ' || lpad(g.n::text, 4, '0'),
            jsonb_build_object(
                'ID Number', 'TEST-ID-' || lpad(g.n::text, 6, '0'),
                'Name', 'Test Person ' || lpad(g.n::text, 4, '0'),
                'DOB', to_char(date '1980-01-01' + ((g.n * 17) % 10000), 'YYYY-MM-DD'),
                'POD', 'TEST-POD-' || lpad(((g.n - 1) % 50 + 1)::text, 3, '0'),
                'Address 1', 'Synthetic Test Address ' || lpad(g.n::text, 4, '0'),
                'Address 2', 'Test Block ' || lpad(((g.n - 1) % 25 + 1)::text, 2, '0'),
                'Advocate', 'Test Advocate ' || lpad(((g.n - 1) % 30 + 1)::text, 2, '0'),
                'sample_data', true
            ),
            b.id,
            now()
        FROM generate_series(1, 1000) AS g(n)
        JOIN (VALUES
            ('job_verification', 0),
            ('passport_verification', 1)
        ) AS src(source_application, parity) ON g.n % 2 = src.parity
        JOIN (VALUES
            ('F', 0),
            ('T&D', 1),
            ('Z', 2),
            ('P&D', 3)
        ) AS sec(section, section_index) ON (g.n - 1) % 4 = sec.section_index
        JOIN batches b
          ON b.source_application = src.source_application
         AND b.section = sec.section;
    END IF;
END $$;
