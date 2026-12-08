
USE dba_env;
GO

CREATE OR ALTER PROCEDURE dbo.usp_Build_DPNP_Master
    @MasterTable SYSNAME = 'DPNP_Master_All'
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;

    DECLARE
        @SchemaName SYSNAME,
        @TableName SYSNAME,
        @ObjectID INT,
        @ReferenceObjectID INT,
        @ReferenceCount INT,
        @TargetTable NVARCHAR(300),
        @ColumnDefinitions NVARCHAR(MAX),
        @InsertColumns NVARCHAR(MAX),
        @SelectColumns NVARCHAR(MAX),
        @SQL NVARCHAR(MAX),
        @TotalTables INT = 0,
        @TotalRows BIGINT = 0,
        @RowsInserted INT,
        @UniqueColumnCount INT;

    SET @TargetTable =
        QUOTENAME('dbo') + '.' + QUOTENAME(@MasterTable);

    BEGIN TRY

        BEGIN TRANSACTION;

        --------------------------------------------------
        -- STEP 1: IDENTIFY ALL SOURCE TABLES
        --------------------------------------------------

        CREATE TABLE #SourceTables
        (
            SchemaName SYSNAME,
            TableName SYSNAME,
            ObjectID INT
        );

        INSERT INTO #SourceTables
        SELECT
            s.name,
            t.name,
            t.object_id
        FROM sys.tables t
        INNER JOIN sys.schemas s
            ON t.schema_id = s.schema_id
        WHERE t.name LIKE '%DataDistribution'
          AND NOT
          (
              s.name = 'dbo'
              AND t.name = @MasterTable
          );

        SELECT @TotalTables = COUNT(*)
        FROM #SourceTables;

        IF @TotalTables = 0
            THROW 50001, 'No source tables found.', 1;

        PRINT 'Source tables found: ' +
              CAST(@TotalTables AS VARCHAR(10));

        --------------------------------------------------
        -- STEP 2: IDENTIFY REFERENCE TABLE
        --------------------------------------------------

        SELECT @ReferenceCount = COUNT(*)
        FROM #SourceTables
        WHERE TableName = 'INCHESS DataDistribution';

        IF @ReferenceCount = 0
            THROW 50002,
            'Reference table INCHESS DataDistribution not found.',
            1;

        IF @ReferenceCount > 1
            THROW 50003,
            'Multiple tables named INCHESS DataDistribution found. Resolve the schema ambiguity.',
            1;

        SELECT @ReferenceObjectID = ObjectID
        FROM #SourceTables
        WHERE TableName = 'INCHESS DataDistribution';

        --------------------------------------------------
        -- STEP 3: COLLECT COLUMNS IN REFERENCE TABLE ORDER
        --------------------------------------------------

        CREATE TABLE #MasterColumns
        (
            ColumnName SYSNAME PRIMARY KEY,
            SortOrder INT NOT NULL
        );

        -- First: columns from INCHESS in original order

        INSERT INTO #MasterColumns
        (
            ColumnName,
            SortOrder
        )
        SELECT
            c.name,
            ROW_NUMBER() OVER (ORDER BY c.column_id)
        FROM sys.columns c
        WHERE c.object_id = @ReferenceObjectID;

        -- Next: additional columns from other tables

        ;WITH ExtraColumns AS
        (
            SELECT DISTINCT
                c.name AS ColumnName
            FROM #SourceTables st
            INNER JOIN sys.columns c
                ON c.object_id = st.ObjectID
            WHERE NOT EXISTS
            (
                SELECT 1
                FROM #MasterColumns mc
                WHERE mc.ColumnName = c.name
            )
        )
        INSERT INTO #MasterColumns
        (
            ColumnName,
            SortOrder
        )
        SELECT
            ColumnName,
            (SELECT ISNULL(MAX(SortOrder), 0)
             FROM #MasterColumns)
             + ROW_NUMBER() OVER (ORDER BY ColumnName)
        FROM ExtraColumns;

        -- Check reserved tracking column

        IF EXISTS
        (
            SELECT 1
            FROM #MasterColumns
            WHERE ColumnName = 'ImportedFromTable'
        )
            THROW 50004,
            'A source column is already named ImportedFromTable. Choose another tracking column name.',
            1;

        SELECT @UniqueColumnCount = COUNT(*)
        FROM #MasterColumns;

        PRINT 'Unique columns identified: ' +
              CAST(@UniqueColumnCount AS VARCHAR(10));

        --------------------------------------------------
        -- STEP 4: CREATE MASTER TABLE COLUMN DEFINITIONS
        --------------------------------------------------

        SELECT @ColumnDefinitions =
            STUFF((
                SELECT
                    ',' + QUOTENAME(ColumnName) +
                    ' NVARCHAR(MAX) NULL'
                FROM #MasterColumns
                ORDER BY SortOrder
                FOR XML PATH(''), TYPE
            ).value('.', 'NVARCHAR(MAX)'), 1, 1, '');

        -- Add source tracking column at the end

        SET @ColumnDefinitions =
            @ColumnDefinitions +
            ', [ImportedFromTable] NVARCHAR(256) NULL';

        --------------------------------------------------
        -- STEP 5: RECREATE MASTER TABLE
        --------------------------------------------------

        SET @SQL =
            'IF OBJECT_ID(N''' +
            REPLACE(@TargetTable, '''', '''''') +
            ''', N''U'') IS NOT NULL DROP TABLE ' +
            @TargetTable + '; ' +

            'CREATE TABLE ' + @TargetTable +
            ' (' + @ColumnDefinitions + ');';

        EXEC sp_executesql @SQL;

        PRINT 'Master table created successfully.';

        --------------------------------------------------
        -- STEP 6: BUILD MASTER INSERT COLUMN LIST
        --------------------------------------------------

        SELECT @InsertColumns =
            STUFF((
                SELECT
                    ',' + QUOTENAME(ColumnName)
                FROM #MasterColumns
                ORDER BY SortOrder
                FOR XML PATH(''), TYPE
            ).value('.', 'NVARCHAR(MAX)'), 1, 1, '');

        SET @InsertColumns =
            @InsertColumns + ', [ImportedFromTable]';

        --------------------------------------------------
        -- STEP 7: MERGE ALL SOURCE TABLES
        --------------------------------------------------

        DECLARE SourceCursor CURSOR LOCAL FAST_FORWARD FOR

        SELECT
            SchemaName,
            TableName,
            ObjectID
        FROM #SourceTables
        ORDER BY TableName;

        OPEN SourceCursor;

        FETCH NEXT FROM SourceCursor
        INTO @SchemaName, @TableName, @ObjectID;

        WHILE @@FETCH_STATUS = 0
        BEGIN

            -- Match columns by name.
            -- Missing columns are populated with NULL.

            SELECT @SelectColumns =
                STUFF((
                    SELECT
                        ',' +
                        CASE
                            WHEN EXISTS
                            (
                                SELECT 1
                                FROM sys.columns sc
                                WHERE sc.object_id = @ObjectID
                                  AND sc.name = mc.ColumnName
                            )
                            THEN QUOTENAME(mc.ColumnName)

                            ELSE 'CAST(NULL AS NVARCHAR(MAX))'
                        END
                    FROM #MasterColumns mc
                    ORDER BY SortOrder
                    FOR XML PATH(''), TYPE
                ).value('.', 'NVARCHAR(MAX)'), 1, 1, '');

            -- Append original source table name

            SET @SelectColumns =
                @SelectColumns +
                ', N''' +
                REPLACE(@TableName, '''', '''''') +
                '''';

            -- Build INSERT statement

            SET @SQL =
                'INSERT INTO ' + @TargetTable +
                ' (' + @InsertColumns + ') ' +

                'SELECT ' + @SelectColumns +

                ' FROM ' +
                QUOTENAME(@SchemaName) +
                '.' +
                QUOTENAME(@TableName) +

                '; SET @Inserted = @@ROWCOUNT;';

            SET @RowsInserted = 0;

            EXEC sp_executesql
                @SQL,
                N'@Inserted INT OUTPUT',
                @Inserted = @RowsInserted OUTPUT;

            SET @TotalRows =
                @TotalRows + @RowsInserted;

            PRINT 'Imported: ' + @TableName +
                  ' | Rows: ' +
                  CAST(@RowsInserted AS VARCHAR(20));

            FETCH NEXT FROM SourceCursor
            INTO @SchemaName, @TableName, @ObjectID;

        END;

        CLOSE SourceCursor;
        DEALLOCATE SourceCursor;

        --------------------------------------------------
        -- STEP 8: COMMIT TRANSACTION
        --------------------------------------------------

        COMMIT TRANSACTION;

        --------------------------------------------------
        -- STEP 9: FINAL SUMMARY
        --------------------------------------------------

        PRINT '----------------------------------------';
        PRINT 'DPNP MASTER IMPORT COMPLETED';
        PRINT '----------------------------------------';

        PRINT 'Source tables: ' +
              CAST(@TotalTables AS VARCHAR(10));

        PRINT 'Unique columns: ' +
              CAST(@UniqueColumnCount AS VARCHAR(10));

        PRINT 'Total rows imported: ' +
              CAST(@TotalRows AS VARCHAR(20));

        PRINT 'Master table: ' + @TargetTable;

        PRINT '----------------------------------------';

        SELECT
            @TotalTables AS SourceTables,
            @UniqueColumnCount AS UniqueColumns,
            @TotalRows AS TotalRowsImported,
            @MasterTable AS MasterTableName;

    END TRY

    BEGIN CATCH

        IF CURSOR_STATUS('local', 'SourceCursor') >= 0
            CLOSE SourceCursor;

        IF CURSOR_STATUS('local', 'SourceCursor') >= -1
            DEALLOCATE SourceCursor;

        IF @@TRANCOUNT > 0
            ROLLBACK TRANSACTION;

        PRINT 'ERROR: ' + ERROR_MESSAGE();

        THROW;

    END CATCH;

END;
GO
