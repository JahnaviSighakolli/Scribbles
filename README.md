
USE dba_env;
GO

CREATE OR ALTER PROCEDURE dbo.usp_Build_DPNP_Master
    @MasterTable SYSNAME = 'DPNP_Master_All'
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE
        @SchemaName SYSNAME,
        @TableName SYSNAME,
        @ObjectID INT,
        @TargetTable NVARCHAR(300),
        @ColumnDefinitions NVARCHAR(MAX),
        @InsertColumns NVARCHAR(MAX),
        @SelectColumns NVARCHAR(MAX),
        @SQL NVARCHAR(MAX),
        @TotalTables INT = 0,
        @TotalRows BIGINT = 0,
        @RowsInserted INT;

    SET @TargetTable =
        QUOTENAME('dbo') + '.' + QUOTENAME(@MasterTable);

    --------------------------------------------------
    -- STEP 1: Identify all source tables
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
      AND NOT (s.name = 'dbo' AND t.name = @MasterTable);

    SELECT @TotalTables = COUNT(*)
    FROM #SourceTables;

    IF @TotalTables = 0
        THROW 50001, 'No source tables found.', 1;

    PRINT 'Source tables found: ' + CAST(@TotalTables AS VARCHAR(10));

    --------------------------------------------------
    -- STEP 2: Collect all unique column names
    --------------------------------------------------

    CREATE TABLE #MasterColumns
    (
        ColumnName SYSNAME
    );

    INSERT INTO #MasterColumns (ColumnName)
    SELECT DISTINCT c.name
    FROM #SourceTables st
    INNER JOIN sys.columns c
        ON c.object_id = st.ObjectID;

    -- Prevent a conflict with the tracking column
    IF EXISTS
    (
        SELECT 1
        FROM #MasterColumns
        WHERE ColumnName = 'ImportedFromTable'
    )
        THROW 50002,
        'A source column is already named ImportedFromTable. Choose another tracking column name.',
        1;

    PRINT 'Unique columns identified: ' +
          CAST((SELECT COUNT(*) FROM #MasterColumns) AS VARCHAR(10));

    --------------------------------------------------
    -- STEP 3: Create master table column definitions
    --------------------------------------------------

    SELECT @ColumnDefinitions =
        STUFF((
            SELECT
                ',' + QUOTENAME(ColumnName) + ' NVARCHAR(MAX) NULL'
            FROM #MasterColumns
            ORDER BY ColumnName
            FOR XML PATH(''), TYPE
        ).value('.', 'NVARCHAR(MAX)'), 1, 1, '');

    SET @ColumnDefinitions =
        @ColumnDefinitions +
        ', [ImportedFromTable] NVARCHAR(256) NULL';

    --------------------------------------------------
    -- STEP 4: Recreate master table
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
    -- STEP 5: Build the master column list
    --------------------------------------------------

    SELECT @InsertColumns =
        STUFF((
            SELECT
                ',' + QUOTENAME(ColumnName)
            FROM #MasterColumns
            ORDER BY ColumnName
            FOR XML PATH(''), TYPE
        ).value('.', 'NVARCHAR(MAX)'), 1, 1, '');

    SET @InsertColumns =
        @InsertColumns + ', [ImportedFromTable]';

    --------------------------------------------------
    -- STEP 6: Merge all source tables
    --------------------------------------------------

    DECLARE SourceCursor CURSOR LOCAL FAST_FORWARD FOR
    SELECT SchemaName, TableName, ObjectID
    FROM #SourceTables
    ORDER BY TableName;

    OPEN SourceCursor;

    FETCH NEXT FROM SourceCursor
    INTO @SchemaName, @TableName, @ObjectID;

    WHILE @@FETCH_STATUS = 0
    BEGIN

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
                ORDER BY mc.ColumnName
                FOR XML PATH(''), TYPE
            ).value('.', 'NVARCHAR(MAX)'), 1, 1, '');

        SET @SelectColumns =
            @SelectColumns +
            ', N''' + REPLACE(@TableName, '''', '''''') + '''';

        SET @SQL =
            'INSERT INTO ' + @TargetTable +
            ' (' + @InsertColumns + ') ' +
            'SELECT ' + @SelectColumns +
            ' FROM ' + QUOTENAME(@SchemaName) +
            '.' + QUOTENAME(@TableName) + '; ' +
            'SET @Inserted = @@ROWCOUNT;';

        SET @RowsInserted = 0;

        EXEC sp_executesql
            @SQL,
            N'@Inserted INT OUTPUT',
            @Inserted = @RowsInserted OUTPUT;

        SET @TotalRows = @TotalRows + @RowsInserted;

        PRINT 'Imported: ' + @TableName +
              ' | Rows: ' + CAST(@RowsInserted AS VARCHAR(20));

        FETCH NEXT FROM SourceCursor
        INTO @SchemaName, @TableName, @ObjectID;

    END;

    CLOSE SourceCursor;
    DEALLOCATE SourceCursor;

    --------------------------------------------------
    -- STEP 7: Final summary
    --------------------------------------------------

    PRINT '----------------------------------';
    PRINT 'DPNP MASTER IMPORT COMPLETED';
    PRINT 'Source tables: ' + CAST(@TotalTables AS VARCHAR(10));
    PRINT 'Total rows imported: ' + CAST(@TotalRows AS VARCHAR(20));
    PRINT 'Master table: ' + @TargetTable;
    PRINT '----------------------------------';

    SELECT
        @TotalTables AS SourceTables,
        @TotalRows AS TotalRowsImported,
        @MasterTable AS MasterTableName;

END;
GO
