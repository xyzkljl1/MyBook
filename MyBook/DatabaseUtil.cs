using Microsoft.Extensions.Configuration;
using SqlSugar;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Text.Json;

namespace MyBook
{
    partial class DatabaseUtil
    {
        private const string DefaultConnectionString = "server=localhost;port=3306;database=mybook;uid=root;pwd=;charset=utf8mb4;";
        private const string DatabaseWriteLockName = "MyBook.DatabaseWrite";
        private const int DatabaseWriteLockTimeoutSeconds = 300;
        private const int CurrentSnapshotSchemaVersion = 1;
        private const int InternalTransferMatchWindowDays = 14;
        private const string InitializationRecordSourcePrefix = "InitialRecord/";
        private const string BeginningHoldingRestatementSourcePrefix = "BeginningHoldingRestatement/";
        private const string InitialHoldingReason = "Initial holding";
        private const string InitialCashBalanceReason = "Initial cash balance";
        private const string BeginningHoldingRestatementReason = "持仓价格变动";
        private static readonly HashSet<string> AllowedRecordReasons = new(StringComparer.Ordinal)
        {
            "消费", "吃喝", "日用品", "水电网", "虚拟产品", "游戏", "一次性支出",
            "转账", "还款", "换汇", "链上转账", "利息", "股息", "债息", "返现", "DP", "视频收益",
            "交易", "持仓价格变动", "其它外汇换算", "应计利息", "应计债息", "应计股息",
            "手续费", "税费", "退款", "收入", "支出", "Initial cash balance", "Initial holding",
            "Missing small transactions", "Missing SMS period compensation", "应计利息汇率变动",
            "短信费用", "理财交易", "理财", "汇款冲正", "工资", "报销", "手动校正"
        };
        private static readonly string[] TransferInstitutionTypes = ["WISE", "SCHWAB", "FIRSTTRADE", "IBKR", "KRAKEN", "NEXUS", "ZA", "CICC"];
        private const string BootstrapSqlRelativePath = "Database/bootstrap.sql";
        private const string BootstrapFixedDataSqlRelativePath = "Database/bootstrap.fixed-data.sql";
        private readonly SqlSugarClient db;
        private static readonly JsonSerializerOptions SnapshotJsonOptions = new(JsonSerializerDefaults.Web);
        private static readonly Type[] SchemaTypes = [typeof(Account), typeof(AccountInternalId), typeof(DestAccountRule), typeof(AccountBalance), typeof(LoginSession), typeof(PlaidItem), typeof(Record), typeof(AllocatedExpenseItem), typeof(Holding), typeof(RateHistory), typeof(Snapshot), typeof(SnapshotItem), typeof(StatementImport)];
        private static readonly HashSet<string> SchemaViewNames = ["AccountBalances"];
        private static readonly ForeignKeyDefinition[] ForeignKeys =
        [
            new("fk_Accounts_primaryAccount", "Accounts", "_primaryAccount_Id", "Accounts", "Id"),
            new("fk_AccountInternalIds_account", "AccountInternalIds", "_account_Id", "Accounts", "Id"),
            new("fk_PlaidItems_account", "PlaidItems", "_account_Id", "Accounts", "Id"),
            new("fk_Holdings_account", "Holdings", "_account_Id", "Accounts", "Id"),
            new("fk_Records_account", "Records", "_account_Id", "Accounts", "Id"),
            new("fk_Records_holding", "Records", "_holding_Id", "Holdings", "Id"),
            new("fk_Records_statementImport", "Records", "_statementImport_Id", "StatementImports", "Id"),
            new("fk_RateHistory_statementImport", "RateHistory", "_statementImport_Id", "StatementImports", "Id"),
            new("fk_Records_matchedRecord", "Records", "matchedRecordId", "Records", "Id"),
            new("fk_AllocatedExpenseItems_record", "AllocatedExpenseItems", "_record_Id", "Records", "Id"),
            new("fk_SnapshotItems_snapshot", "SnapshotItems", "_snapshot_Id", "Snapshots", "Id"),
            new("fk_SnapshotItems_account", "SnapshotItems", "_account_Id", "Accounts", "Id")
        ];
        private static readonly string[] AllocatedExpenseDirtyTriggerColumns =
        [
            "Id",
            "_Currency_v",
            "_Currency_t",
            "DestAccount",
            "isInternal",
            "Fake",
            "matchedRecordId",
            "matchedRecordReason",
            "isRefundMatched",
            "HoldingQuantity",
            "expenseAllocationDays",
            "expenseAllocationSkipDays",
            "date",
            "postingDate",
            "updateTime",
            "Source",
            "Reason",
            "backup",
            "_account_Id",
            "_holding_Id",
            "_descCurrency_v",
            "_descCurrency_t",
            "_statementImport_Id"
        ];
        private static readonly TriggerDefinition[] Triggers = BuildTriggerDefinitions();

        public DatabaseUtil(IConfigurationRoot config)
        {
            db = CreateDatabaseClient(GetDatabaseConnectionString(config));
            DbValidateSchema();
            DbValidateForeignKeys();
            DbValidateTriggers();
            ValidateAccountPrimaryRelations();
            DbValidateAccountBalancesViewDefinition();
            ValidateAllAccountBalancesFromHoldings();
        }

        public static void DbRebuildFromBootstrapSql(IConfigurationRoot config)
        {
            var workspaceRoot = FindWorkspaceRoot();
            var bootstrapPath = Path.Combine(workspaceRoot, BootstrapSqlRelativePath);
            var fixedDataPath = Path.Combine(workspaceRoot, BootstrapFixedDataSqlRelativePath);
            if (!File.Exists(bootstrapPath))
                throw new FileNotFoundException($"Missing bootstrap schema SQL: {bootstrapPath}", bootstrapPath);
            if (!File.Exists(fixedDataPath))
                throw new FileNotFoundException($"Missing bootstrap fixed-data SQL: {fixedDataPath}", fixedDataPath);

            var db = CreateDatabaseClient(GetDatabaseConnectionString(config));
            db.DbMaintenance.CreateDatabase();
            var objectCount = db.Ado.GetInt("""
                select count(*)
                from information_schema.tables
                where table_schema = database()
                """);
            if (objectCount != 0)
                throw new InvalidOperationException("Refuse to rebuild database because the target database is not empty.");

            ExecuteSqlScript(db, bootstrapPath);
            ExecuteSqlScript(db, fixedDataPath);

            _ = new DatabaseUtil(config);
        }

        private static string GetDatabaseConnectionString(IConfigurationRoot config)
        {
            return config["database_connection"]
                ?? config.GetConnectionString("Default")
                ?? DefaultConnectionString;
        }

        private static SqlSugarClient CreateDatabaseClient(string connectionString)
        {
            return new SqlSugarClient(new ConnectionConfig
            {
                ConnectionString = connectionString,
                DbType = DbType.MySql,
                InitKeyType = InitKeyType.Attribute,
                IsAutoCloseConnection = true
            });
        }

        private static TriggerDefinition[] BuildTriggerDefinitions()
        {
            var nonDirtyColumnComparisons = String.Join(
                " AND ",
                AllocatedExpenseDirtyTriggerColumns.Select(BuildNullSafeRecordColumnComparison));
            return
            [
                new("trg_Records_alloc_exp_ins", "Records", "INSERT", "BEFORE",
                    "SET NEW.`allocatedExpenseCacheDirty` = 1"),
                new("trg_Records_alloc_exp_upd", "Records", "UPDATE", "BEFORE",
                    $"SET NEW.`allocatedExpenseCacheDirty` = IF(NOT ({nonDirtyColumnComparisons}), 1, NEW.`allocatedExpenseCacheDirty`)")
            ];
        }

        private static string BuildNullSafeRecordColumnComparison(string columnName)
        {
            if (String.Equals(columnName, "backup", StringComparison.OrdinalIgnoreCase))
                return $"CAST(OLD.`{columnName}` AS CHAR) <=> CAST(NEW.`{columnName}` AS CHAR)";
            return $"OLD.`{columnName}` <=> NEW.`{columnName}`";
        }

        private T ExecuteLockedTransaction<T>(Func<T> action)
        {
            db.Ado.BeginTran();
            var lockTaken = false;
            try
            {
                AcquireDatabaseWriteLock();
                lockTaken = true;
                var result = action();
                db.Ado.CommitTran();
                return result;
            }
            catch
            {
                db.Ado.RollbackTran();
                throw;
            }
            finally
            {
                if (lockTaken)
                    TryReleaseDatabaseWriteLock();
            }
        }

        private void ExecuteLockedTransaction(Action action)
        {
            ExecuteLockedTransaction(() =>
            {
                action();
                return true;
            });
        }

        public System.Data.DataTable QueryDebugSql(string sql)
        {
            if (String.IsNullOrWhiteSpace(sql))
                throw new ArgumentException("Debug SQL is empty.", nameof(sql));

            return db.Ado.GetDataTable(sql);
        }

        public int ExecuteDebugSql(string sql)
        {
            if (String.IsNullOrWhiteSpace(sql))
                throw new ArgumentException("Debug SQL is empty.", nameof(sql));

            return ExecuteLockedTransaction(() => db.Ado.ExecuteCommand(sql));
        }

        public List<DestAccountRule> GetDestAccountRules()
        {
            var rules = db.Queryable<DestAccountRule>().OrderBy(rule => rule.merchantText).ToList();
            foreach (var rule in rules)
            {
                if (String.IsNullOrWhiteSpace(rule.merchantText) || String.IsNullOrWhiteSpace(rule.reason))
                    throw new InvalidOperationException($"Empty merchant reason rule: {rule.merchantText}");
            }
            return rules;
        }

        // 只传入对方商户描述；多条规则可以命中同一分类，但不能任意选择冲突分类。
        public static string? MatchDestAccountReason(string merchant, IReadOnlyList<DestAccountRule> rules)
        {
            var matches = rules.Where(rule => merchant.Contains(rule.merchantText.Trim(), StringComparison.OrdinalIgnoreCase)).ToList();
            var reasons = matches.Select(rule => rule.reason.Trim()).Distinct(StringComparer.Ordinal).ToList();
            if (reasons.Count > 1)
                throw new InvalidOperationException($"Conflicting merchant reason rules: {String.Join(",", matches.Select(rule => rule.merchantText))}");
            return reasons.SingleOrDefault();
        }

        public LoginSessionLease OpenLoginSession(LoginProvider provider) =>
            new(db.CurrentConnectionConfig.ConnectionString, provider);

        internal sealed class LoginSessionLease : IDisposable
        {
            private readonly SqlSugarClient connection;
            private readonly LoginProvider provider;
            private readonly string lockName;
            private readonly int connectionId;
            private bool disposed;

            internal LoginSessionLease(string connectionString, LoginProvider provider)
            {
                this.provider = provider;
                connection = CreateDatabaseClient(connectionString);
                connection.CurrentConnectionConfig.IsAutoCloseConnection = false;
                connection.Ado.CommandTimeOut = 30;
                try
                {
                    connection.Ado.Open();
                    lockName = $"MyBook.{provider}";
                    connectionId = connection.Ado.GetInt("select connection_id()");
                    if (connection.Ado.GetInt("select get_lock(@name, 0)", new SugarParameter("@name", lockName)) != 1)
                        throw new InvalidOperationException();
                }
                catch
                {
                    connection.Dispose();
                    throw new InvalidOperationException($"{provider} session database unavailable or session in use; login was not attempted.");
                }
            }

            public void EnsureLock()
            {
                try
                {
                    if (disposed || connection.Ado.Connection.State != System.Data.ConnectionState.Open
                        || connection.Ado.GetInt("select connection_id() = @id and is_used_lock(@name) = @id",
                            new SugarParameter("@id", connectionId), new SugarParameter("@name", lockName)) != 1)
                        throw new InvalidOperationException();
                }
                catch { throw new InvalidOperationException($"{provider} session lock lost; requests stopped."); }
            }

            public string? Read()
            {
                EnsureLock();
                try { return connection.Queryable<LoginSession>().Where(row => row.provider == provider).OrderByDescending(row => row.Id).First()?.sessionJson; }
                catch { throw new InvalidOperationException($"{provider} session database read failed."); }
            }

            public void Save(string stateJson, bool newSession = false)
            {
                EnsureLock();
                try
                {
                    // Session writes commit independently of financial import validation.
                    var result = connection.Ado.UseTran(() =>
                    {
                        var latest = connection.Queryable<LoginSession>().Where(row => row.provider == provider)
                            .OrderByDescending(row => row.Id).First();
                        // Retain login history, but clear credentials from the superseded session.
                        if (newSession || latest is null)
                        {
                            if (latest is not null)
                                connection.Ado.ExecuteCommand("UPDATE LoginSessions SET sessionJson=JSON_OBJECT() WHERE Id=@id",
                                    new SugarParameter("@id", latest.Id));
                            connection.Ado.ExecuteCommand("INSERT INTO LoginSessions (provider,sessionJson,createdAt) VALUES (@provider,@state,@created)",
                                new SugarParameter("@provider", provider.ToString()),
                                new SugarParameter("@state", stateJson), new SugarParameter("@created", DateTime.Now));
                        }
                        else
                            connection.Ado.ExecuteCommand("UPDATE LoginSessions SET sessionJson=@state WHERE Id=@id",
                                new SugarParameter("@state", stateJson), new SugarParameter("@id", latest.Id));
                    });
                    if (!result.IsSuccess) throw new InvalidOperationException();
                }
                catch { throw new InvalidOperationException($"{provider} session database write failed; requests stopped."); }
            }

            public void Dispose()
            {
                if (disposed) return;
                disposed = true;
                try { connection.Ado.GetInt("select release_lock(@name)", new SugarParameter("@name", lockName)); }
                catch { /* A broken connection cannot retain a usable session lock. */ }
                finally { connection.Dispose(); }
            }
        }

        public List<PlaidItem> GetPlaidItems(PlaidEnvironment environment)
        {
            return db.Queryable<PlaidItem>()
                .Includes(item => item.Account)
                .Where(item => item.environment == environment)
                .OrderBy(item => item.Id)
                .ToList();
        }

        public int AddPlaidItem(PlaidItem item)
        {
            return ExecuteLockedTransaction(() =>
            {
                var exists = db.Queryable<PlaidItem>()
                    .Where(existing => existing.environment == item.environment && existing.itemId == item.itemId)
                    .Any();
                if (exists)
                    throw new InvalidOperationException("Plaid Item is already stored in the database.");

                item.Id = db.Insertable(item).ExecuteReturnIdentity();
                return item.Id;
            });
        }


        private static void ExecuteSqlScript(SqlSugarClient db, string path)
        {
            var autoClose = db.CurrentConnectionConfig.IsAutoCloseConnection;
            int? foreignKeyChecks = null;
            db.CurrentConnectionConfig.IsAutoCloseConnection = false;
            try
            {
                // Bootstrap SET statements and dependent inserts must use the same MySQL session.
                db.Ado.Open();
                foreignKeyChecks = db.Ado.GetInt("select @@foreign_key_checks");
                foreach (var statement in SplitSqlStatements(File.ReadAllText(path, Encoding.UTF8)))
                    db.Ado.ExecuteCommand(statement);
            }
            finally
            {
                try
                {
                    if (foreignKeyChecks.HasValue)
                        db.Ado.ExecuteCommand("set foreign_key_checks=" + foreignKeyChecks.Value);
                }
                finally
                {
                    db.CurrentConnectionConfig.IsAutoCloseConnection = autoClose;
                    if (autoClose) db.Ado.Close();
                }
            }
        }

        private static List<string> SplitSqlStatements(string sql)
        {
            var statements = new List<string>();
            var current = new StringBuilder();
            var inSingleQuote = false;
            var inDoubleQuote = false;
            var inBacktick = false;
            var inLineComment = false;
            var inBlockComment = false;

            for (var i = 0; i < sql.Length; i++)
            {
                var c = sql[i];
                var next = i + 1 < sql.Length ? sql[i + 1] : '\0';

                if (inLineComment)
                {
                    current.Append(c);
                    if (c == '\n')
                        inLineComment = false;
                    continue;
                }

                if (inBlockComment)
                {
                    current.Append(c);
                    if (c == '*' && next == '/')
                    {
                        current.Append(next);
                        i++;
                        inBlockComment = false;
                    }
                    continue;
                }

                if (inSingleQuote)
                {
                    current.Append(c);
                    if (c == '\\' && next != '\0')
                    {
                        current.Append(next);
                        i++;
                    }
                    else if (c == '\'')
                    {
                        if (next == '\'')
                        {
                            current.Append(next);
                            i++;
                        }
                        else
                        {
                            inSingleQuote = false;
                        }
                    }
                    continue;
                }

                if (inDoubleQuote)
                {
                    current.Append(c);
                    if (c == '\\' && next != '\0')
                    {
                        current.Append(next);
                        i++;
                    }
                    else if (c == '"')
                    {
                        inDoubleQuote = false;
                    }
                    continue;
                }

                if (inBacktick)
                {
                    current.Append(c);
                    if (c == '`')
                        inBacktick = false;
                    continue;
                }

                if (c == '-' && next == '-')
                {
                    current.Append(c);
                    current.Append(next);
                    i++;
                    inLineComment = true;
                    continue;
                }

                if (c == '#')
                {
                    current.Append(c);
                    inLineComment = true;
                    continue;
                }

                if (c == '/' && next == '*')
                {
                    current.Append(c);
                    current.Append(next);
                    i++;
                    inBlockComment = true;
                    continue;
                }

                if (c == '\'')
                {
                    current.Append(c);
                    inSingleQuote = true;
                    continue;
                }

                if (c == '"')
                {
                    current.Append(c);
                    inDoubleQuote = true;
                    continue;
                }

                if (c == '`')
                {
                    current.Append(c);
                    inBacktick = true;
                    continue;
                }

                if (c == ';')
                {
                    var statement = current.ToString().Trim();
                    if (!String.IsNullOrWhiteSpace(statement))
                        statements.Add(statement);
                    current.Clear();
                    continue;
                }

                current.Append(c);
            }

            var tail = current.ToString().Trim();
            if (!String.IsNullOrWhiteSpace(tail))
                statements.Add(tail);

            return statements;
        }

        private static string FindWorkspaceRoot()
        {
            foreach (var start in new[] { Directory.GetCurrentDirectory(), AppContext.BaseDirectory }.Distinct(StringComparer.OrdinalIgnoreCase))
            {
                var directory = new DirectoryInfo(start);
                while (directory is not null)
                {
                    if (File.Exists(Path.Combine(directory.FullName, "AGENTS.md"))
                        && File.Exists(Path.Combine(directory.FullName, "MyBook", "MyBook.csproj")))
                        return directory.FullName;

                    directory = directory.Parent;
                }
            }

            return Directory.GetCurrentDirectory();
        }

        private void AcquireDatabaseWriteLock()
        {
            var result = db.Ado.GetInt(
                "select get_lock(@lockName, @timeoutSeconds)",
                new SugarParameter("@lockName", DatabaseWriteLockName),
                new SugarParameter("@timeoutSeconds", DatabaseWriteLockTimeoutSeconds));
            if (result != 1)
                throw new TimeoutException($"Timed out waiting for database write lock: {DatabaseWriteLockName}");
        }

        private void TryReleaseDatabaseWriteLock()
        {
            try
            {
                db.Ado.GetInt(
                    "select release_lock(@lockName)",
                    new SugarParameter("@lockName", DatabaseWriteLockName));
            }
            catch (Exception e)
            {
                Console.WriteLine($"release database write lock fail: {e.Message}");
            }
        }

        public bool IsStatementImported(StatementImportProvider provider, DateTime time)
        {
            return IsStatementImported(provider, time, "");
        }

        public bool IsStatementImported(StatementImportProvider provider, DateTime time, string statementKey)
        {
            var importTime = NormalizeStatementImportTime(time);
            return db.Queryable<StatementImport>()
                .Any(it => it.provider == provider && it.time == importTime && it.statementKey == statementKey);
        }

        public bool IsStatementKeyImported(StatementImportProvider provider, string statementKey)
        {
            return db.Queryable<StatementImport>()
                .Any(it => it.provider == provider && it.statementKey == statementKey);
        }

        public HashSet<string> GetImportedStatementKeys(StatementImportProvider provider, List<string> statementKeys)
        {
            return db.Queryable<StatementImport>()
                .Where(import => import.provider == provider && statementKeys.Contains(import.statementKey))
                .Select(import => import.statementKey).ToList().ToHashSet(StringComparer.Ordinal);
        }

        public DateTime? GetLatestStatementImportTime(StatementImportProvider provider)
        {
            var latestImport = db.Queryable<StatementImport>()
                .Where(it => it.provider == provider)
                .OrderByDescending(it => it.time)
                .First();
            return latestImport?.time;
        }

        public DateTime? GetLatestStatementImportTimeByKeyPrefix(StatementImportProvider provider, string statementKeyPrefix)
        {
            var latestImport = db.Queryable<StatementImport>()
                .Where(import => import.provider == provider && import.statementKey.StartsWith(statementKeyPrefix))
                .OrderByDescending(import => import.time)
                .First();
            return latestImport?.time;
        }

        public DateTime? GetStatementImportCheckpointTime(StatementImportProvider provider)
        {
            return db.Queryable<StatementImport>()
                .Where(import => import.provider == provider && import.statementKey == "")
                .Select(import => (DateTime?)import.time)
                .Single();
        }

        public string? GetLatestStatementImportKey(StatementImportProvider provider)
        {
            var latestImport = db.Queryable<StatementImport>()
                .Where(it => it.provider == provider && it.statementKey != "")
                .OrderByDescending(it => it.statementKey)
                .First();
            return latestImport?.statementKey;
        }

        public DateTime? GetLatestDailyStatementDate(StatementImportProvider provider)
        {
            var key = GetLatestStatementImport(provider)?.statementKey;
            return key is null ? null : DateTime.ParseExact(key[^8..], "yyyyMMdd", CultureInfo.InvariantCulture);
        }

        public bool SaveStatementRecordsOnce(
            StatementImportProvider provider,
            DateTime time,
            IEnumerable<Record> records,
            IEnumerable<AccountBalance>? accountBalances = null,
            string statementKey = "",
            IEnumerable<AccountBalance>? beginningAccountBalances = null,
            IEnumerable<AccountInternalId>? internalCardNos = null,
            Action<int>? afterSaveInTransaction = null,
            bool forceValidateBeginningBalances = false,
            bool preserveCurrentAccountBalances = false,
            DateTime? validateCurrentBalancesRolledBackTo = null)
        {
            var recordList = records.ToList();
            var accountBalanceList = accountBalances?.ToList() ?? [];
            var beginningAccountBalanceList = beginningAccountBalances?.ToList() ?? [];
            var internalCardNoList = internalCardNos?.ToList();
            try
            {
                return ExecuteLockedTransaction(() =>
                {
                    var statementImportId = SaveStatementImportCore(
                        provider,
                        time,
                        statementKey,
                        recordList,
                        accountBalanceList,
                        beginningAccountBalanceList,
                        !preserveCurrentAccountBalances
                            && (forceValidateBeginningBalances || ShouldValidateBeginningAccountBalances(provider)),
                        internalCardNos: internalCardNoList,
                        afterSaveInTransaction: afterSaveInTransaction,
                        preserveCurrentAccountBalances: preserveCurrentAccountBalances,
                        validateCurrentBalancesRolledBackTo: validateCurrentBalancesRolledBackTo);
                    if (!statementImportId.HasValue)
                        return false;

                    // 工行自动购汇还款全额偿还上一期账单；其它银行确认此规则后再接入。
                    if (provider is StatementImportProvider.ICBCBillMail or StatementImportProvider.ICBCSIMSMS)
                        MatchFullStatementRepayments(StatementImportProvider.ICBCBillMail, StatementImportProvider.ICBCSIMSMS,
                            statementImportId.Value, recordList, "自动购汇还款");
                    MatchBlockchainTransfersForStatements([statementImportId.Value]);
                    MatchKnownInternalTransfersForStatements([statementImportId.Value]);
                    MatchInternalTransfersAroundStatement(statementImportId.Value);
                    ApplyAutomaticExpenseAllocationForStatements([statementImportId.Value]);
                    ProcessAllocatedExpenseDirtyRecordsCore();
                    return true;
                });
            }
            catch (Exception e)
            {
                if (IsDuplicateKeyException(e) && IsStatementImported(provider, time, statementKey))
                    return false;
                throw;
            }
        }

        public bool MarkStatementProcessedOnce(
            StatementImportProvider provider,
            DateTime time,
            string statementKey,
            IEnumerable<AccountInternalId>? internalCardNos = null)
        {
            var internalCardNoList = internalCardNos?.ToList() ?? [];
            try
            {
                return ExecuteLockedTransaction(() =>
                {
                    if (IsStatementImported(provider, time, statementKey))
                        return false;

                    InsertStatementImport(provider, time, statementKey);
                    if (internalCardNoList.Count > 0)
                        EnsureAccountInternalCardNos(internalCardNoList);

                    return true;
                });
            }
            catch (Exception e)
            {
                if (IsDuplicateKeyException(e) && IsStatementImported(provider, time, statementKey))
                    return false;
                throw;
            }
        }

        public void SaveStatementQueryProgress(StatementImportProvider provider, DateTime time)
            => SaveStatementQueryProgress([provider], time);

        public void SaveStatementQueryProgress(IEnumerable<StatementImportProvider> providers, DateTime time)
            => SaveStatementProgress(providers, time, ImportSchedule.SuccessfulQueryKey);

        public void SaveStatementProgress(IEnumerable<StatementImportProvider> providers, DateTime time, string statementKey)
        {
            ExecuteLockedTransaction(() =>
            {
                foreach (var provider in providers)
                {
                    var progress = db.Queryable<StatementImport>()
                        .Single(import => import.provider == provider && import.statementKey == statementKey);
                    if (progress is null)
                        InsertStatementImport(provider, time, statementKey);
                    else
                    {
                        progress.time = NormalizeStatementImportTime(time);
                        db.Updateable(progress).UpdateColumns(import => import.time).ExecuteCommand();
                    }
                }
            });
        }

        public List<bool> SaveStatementRecordsAndHoldingsOnce(
            IEnumerable<StatementRecordHoldingImport> imports,
            bool combineAccounts = false,
            Action<int>? afterSaveInTransaction = null)
        {
            var importList = imports.ToList();
            var statements = combineAccounts
                ? importList.GroupBy(import => (import.Provider, import.Time, import.StatementKey)).Select(group => group.ToList())
                : importList.Select(import => new List<StatementRecordHoldingImport> { import });
            var saved = new List<bool>();
            return ExecuteLockedTransaction(() =>
            {
                var savedStatementImportIds = new List<int>();
                var shouldValidateBeginningBalances = importList
                    .Select(import => import.Provider)
                    .Distinct()
                    .ToDictionary(provider => provider, ShouldValidateBeginningAccountBalances);

                foreach (var statement in statements)
                {
                    int? statementImportId = null;
                    foreach (var import in statement)
                    {
                        statementImportId = SaveStatementImportCore(
                            import.Provider,
                            import.Time,
                            import.StatementKey,
                            import.Records,
                            import.AccountBalances,
                            import.BeginningAccountBalances,
                            import.ForceValidateBeginningBalances || shouldValidateBeginningBalances[import.Provider],
                            import.HoldingAccount,
                            import.Holdings,
                            import.BeginningHoldings,
                            import.InternalCardNos,
                            recordDate: import.RecordDate,
                            sharedStatementImportId: statementImportId);
                        if (!statementImportId.HasValue)
                            break;
                        shouldValidateBeginningBalances[import.Provider] = true;
                    }
                    if (statementImportId.HasValue)
                    {
                        afterSaveInTransaction?.Invoke(statementImportId.Value);
                        savedStatementImportIds.Add(statementImportId.Value);
                    }
                    saved.Add(statementImportId.HasValue);
                }

                MatchBlockchainTransfersForStatements(savedStatementImportIds);
                MatchKnownInternalTransfersForStatements(savedStatementImportIds);
                foreach (var statementImportId in savedStatementImportIds)
                    MatchInternalTransfersAroundStatement(statementImportId);

                ApplyAutomaticExpenseAllocationForStatements(savedStatementImportIds);
                ProcessAllocatedExpenseDirtyRecordsCore();
                return saved;
            });
        }

        // Called inside the Wise statement transaction. A settlement only reclassifies
        // the posted debit: the principal plus any new fee must equal that debit.
        internal void ApplyWisePendingChanges(List<WiseUtil.PendingChange> changes, int statementImportId)
        {
            foreach (var change in changes)
            {
                var old = change.Original;
                var part = change.Replacement;
                var count = db.Updateable<Record>()
                    .SetColumns(r => new Record { Source = part.Source, v = part.v, DestAccount = part.DestAccount,
                        isInternal = part.isInternal, _descCurrency_v = part._descCurrency_v, _descCurrency_t = part._descCurrency_t,
                        allocatedExpenseCacheDirty = true, updateTime = part.updateTime })
                    .Where(r => r.Id == old.Id && r.Source == old.Source && r.v == old.v && r.t == old.t
                        && r._statementImport_Id == old._statementImport_Id && r.matchedRecordId == null && !r.isRefundMatched)
                    .ExecuteCommand();
                if (count != 1) throw new InvalidOperationException("Wise pending debit changed before settlement.");
                if (change.Fee is Record fee) SaveRecordsCore([fee], statementImportId);
            }
            foreach (var id in changes.Where(c => c.Replacement.isInternal)
                .Select(c => c.Original._statementImport_Id).Distinct())
                MatchInternalTransfersAroundStatement(id);
        }

        private int? SaveStatementImportCore(
            StatementImportProvider provider,
            DateTime time,
            string statementKey,
            List<Record> records,
            List<AccountBalance> accountBalances,
            List<AccountBalance> beginningAccountBalances,
            bool shouldValidateBeginningBalances,
            Account? holdingAccount = null,
            List<Holding>? holdings = null,
            List<Holding>? beginningHoldings = null,
            List<AccountInternalId>? internalCardNos = null,
            Action<int>? afterSaveInTransaction = null,
            bool preserveCurrentAccountBalances = false,
            DateTime? validateCurrentBalancesRolledBackTo = null,
            DateTime? recordDate = null,
            int? sharedStatementImportId = null)
        {
            if (!sharedStatementImportId.HasValue && IsStatementImported(provider, time, statementKey))
                return null;
            if (preserveCurrentAccountBalances && (holdingAccount is not null || holdings is not null))
                throw new InvalidOperationException($"Preserving current account balances is not supported for holding imports: {provider}.");

            var beginningHoldingRestatementRecords = BuildBeginningHoldingRestatementRecords(
                provider,
                statementKey,
                recordDate?.Date ?? GetStatementRecordDate(records, time),
                holdingAccount,
                beginningHoldings,
                shouldValidateBeginningBalances);
            var hasExternalBalances = accountBalances.Count > 0 || beginningAccountBalances.Count > 0;
            if (hasExternalBalances)
            {
                ValidateBeginningAccountBalances(
                    provider,
                    beginningAccountBalances,
                    shouldValidateBeginningBalances,
                    beginningHoldingRestatementRecords);
                ValidateRecordBalanceChanges(provider, records, beginningAccountBalances, accountBalances);
                if (preserveCurrentAccountBalances)
                {
                    if (!validateCurrentBalancesRolledBackTo.HasValue)
                        throw new InvalidOperationException($"Backfilled account balance validation date is required for {provider}.");
                    ValidateCurrentAccountBalancesRolledBackTo(
                        provider,
                        accountBalances,
                        validateCurrentBalancesRolledBackTo.Value);
                }
            }
            else
            {
                ValidateRelativeBalanceRecords(provider, records);
            }

            var initializationRecords = BuildInitializationRecords(
                provider,
                recordDate ?? time,
                statementKey,
                records,
                beginningAccountBalances,
                holdingAccount,
                beginningHoldings);
            var statementImportId = sharedStatementImportId ?? InsertStatementImport(provider, time, statementKey);

            if (holdingAccount is not null && holdings is not null)
            {
                ValidateBeginningAccountHoldingQuantities(provider, statementKey, holdingAccount, beginningHoldings ?? []);
                SaveAccountHoldingsCore(holdingAccount, holdings, GetAccountBalancesForAccount(accountBalances, holdingAccount));
                ValidateSavedAccountHoldingQuantities(provider, statementKey, holdingAccount, holdings);
            }

            if (hasExternalBalances && !preserveCurrentAccountBalances)
                SaveCashHoldingsFromAccountBalances(accountBalances, holdingAccount);

            var recordsToSave = initializationRecords.Count == 0
                ? beginningHoldingRestatementRecords.Concat(records).ToList()
                : initializationRecords.Concat(beginningHoldingRestatementRecords).Concat(records).ToList();
            // The bank report covers its own account only. Its known physical-cash counterpart
            // shares the import and transaction, but has a separate record-derived balance.
            var physicalCashRecords = records.Select(r => r.MatchedRecord).OfType<Record>()
                .Where(r => r.Account is not null && IsPhysicalCashAccount(r.Account) && !records.Contains(r)).Distinct().ToList();
            recordsToSave.AddRange(physicalCashRecords);
            foreach (var record in recordsToSave)
                if (record.Account is not null)
                    ApplyAccountTransferRules(record, GetPostingAccount(record.Account));
            SaveRecordsCore(recordsToSave, statementImportId);
            ApplyRecordDeltasToHoldings(hasExternalBalances ? physicalCashRecords : recordsToSave);

            if (internalCardNos is not null)
                EnsureAccountInternalCardNos(internalCardNos);

            afterSaveInTransaction?.Invoke(statementImportId);
            return statementImportId;
        }

        public static bool IsInitializationRecord(Record record)
        {
            return record.Source.StartsWith(InitializationRecordSourcePrefix, StringComparison.Ordinal);
        }

        private static DateTime GetStatementRecordDate(List<Record> records, DateTime importTime)
        {
            return records.Count == 0
                ? importTime.Date
                : records.Min(record => record.date).Date;
        }

        private List<Record> BuildBeginningHoldingRestatementRecords(
            StatementImportProvider provider,
            string statementKey,
            DateTime recordDate,
            Account? holdingAccount,
            List<Holding>? beginningHoldings,
            bool shouldValidateBeginningBalances)
        {
            if (!shouldValidateBeginningBalances
                || provider != StatementImportProvider.IBKRReportMail
                || holdingAccount is null
                || beginningHoldings is null
                || beginningHoldings.Count == 0)
                return [];

            var account = GetPostingAccount(holdingAccount);
            var existingHoldings = db.Queryable<Holding>()
                .Where(holding => holding._account_Id == account.Id)
                .ToList();
            if (existingHoldings.Count == 0)
                return [];

            var existingByKey = BuildRestatableHoldingValueMap(existingHoldings, "current holdings");
            var beginningByKey = BuildRestatableHoldingValueMap(beginningHoldings, "beginning holdings");
            var result = new List<Record>();
            foreach (var key in existingByKey.Keys.Union(beginningByKey.Keys, StringComparer.OrdinalIgnoreCase))
            {
                if (!existingByKey.TryGetValue(key, out var existing)
                    || !beginningByKey.TryGetValue(key, out var beginning)
                    || existing.Holding.quantity != beginning.Holding.quantity)
                    continue;

                var existingTotal = existing.Holding.totalPrice;
                var beginningTotal = beginning.Holding.totalPrice;
                if (existingTotal.t != beginningTotal.t)
                {
                    throw new InvalidOperationException(
                        $"Beginning holding restatement currency mismatch for {provider}: statementKey={statementKey}, account={account.name}, holding={beginning.Holding.code}/{beginning.Holding.holdingType}, current={existingTotal.t}, beginning={beginningTotal.t}");
                }

                var adjustment = new Currency(beginningTotal.v - existingTotal.v, beginningTotal.t);
                if (adjustment.v == 0)
                    continue;

                result.Add(CreateBeginningHoldingRestatementRecord(
                    provider,
                    statementKey,
                    account,
                    existing.Holding,
                    beginning.Holding,
                    adjustment,
                    recordDate));
            }

            return result;
        }

        private static Dictionary<string, HoldingValueRestatementItem> BuildRestatableHoldingValueMap(
            IEnumerable<Holding> holdings,
            string context)
        {
            var result = new Dictionary<string, HoldingValueRestatementItem>(StringComparer.OrdinalIgnoreCase);
            foreach (var holding in holdings)
            {
                if (Holding.IsSingleValueAsset(holding.holdingType))
                    continue;

                NormalizeHolding(holding);
                var key = GetHoldingKey(holding);
                if (!result.TryAdd(key, new HoldingValueRestatementItem(holding)))
                    throw new InvalidOperationException($"Duplicate {context}: {holding.code}/{holding.holdingType}");
            }

            return result;
        }

        private static Record CreateBeginningHoldingRestatementRecord(
            StatementImportProvider provider,
            string statementKey,
            Account account,
            Holding existingHolding,
            Holding beginningHolding,
            Currency adjustment,
            DateTime recordDate)
        {
            var record = new Record
            {
                Account = account,
                Holding = new Holding(beginningHolding.code, beginningHolding.holdingType)
                {
                    Account = account,
                    desc = beginningHolding.desc,
                    displayText = beginningHolding.displayText
                },
                date = recordDate.Date,
                postingDate = recordDate.Date,
                updateTime = DateTime.Now,
                HoldingQuantity = 0,
                DestAccount = beginningHolding.displayText,
                Source = LimitRecordText(
                    $"{BeginningHoldingRestatementSourcePrefix}{provider}; statementKey={statementKey}; holding={beginningHolding.code}/{beginningHolding.holdingType}; quantity={beginningHolding.quantity}; current={existingHolding.totalPrice.v} {existingHolding.totalPrice.t}; beginning={beginningHolding.totalPrice.v} {beginningHolding.totalPrice.t}"),
                Reason = BeginningHoldingRestatementReason
            };
            record.CopyFrom(adjustment);
            return record;
        }

        private List<Record> BuildInitializationRecords(
            StatementImportProvider provider,
            DateTime importTime,
            string statementKey,
            List<Record> records,
            List<AccountBalance> beginningAccountBalances,
            Account? holdingAccount,
            List<Holding>? beginningHoldings)
        {
            var result = new List<Record>();
            var (recordDate, postingDate) = GetInitializationRecordDates(records, importTime);
            // The restored Start snapshot already supplies these accounts' opening balances.
            var startSnapshot = GetStartSnapshot();
            var initializedAccountIds = startSnapshot is null
                ? new HashSet<int>()
                : db.Queryable<SnapshotItem>()
                    .Where(item => item._snapshot_Id == startSnapshot.Id && item._account_Id.HasValue)
                    .Select(item => item._account_Id!.Value)
                    .ToList().ToHashSet();

            if (holdingAccount is not null && beginningHoldings is not null)
            {
                var account = GetPostingAccount(holdingAccount);
                if (!initializedAccountIds.Contains(account.Id) && !AccountHasHistory(account))
                {
                    foreach (var holding in beginningHoldings)
                    {
                        NormalizeHolding(holding);
                        var amount = holding.totalPrice;
                        var hasQuantity = !Holding.IsSingleValueAsset(holding.holdingType) && holding.quantity != 0;
                        if (amount.v == 0 && !hasQuantity)
                            continue;

                        result.Add(CreateInitialHoldingRecord(
                            provider,
                            statementKey,
                            account,
                            holding,
                            amount,
                            recordDate,
                            postingDate));
                    }

                    initializedAccountIds.Add(account.Id);
                }
            }

            foreach (var group in beginningAccountBalances
                .Where(balance =>
                {
                    if (balance.Account is null)
                        throw new InvalidOperationException("Beginning account balance account is required.");
                    return true;
                })
                .GroupBy(balance => GetPostingAccount(balance.Account!).Id))
            {
                if (initializedAccountIds.Contains(group.Key))
                    continue;

                var account = db.Queryable<Account>()
                    .Where(it => it.Id == group.Key)
                    .First()
                    ?? throw new InvalidOperationException($"Account not found: {group.Key}");
                if (AccountHasHistory(account))
                    continue;

                foreach (var balance in group)
                {
                    if (balance.v == 0)
                        continue;

                    result.Add(CreateInitialCashBalanceRecord(
                        provider,
                        statementKey,
                        account,
                        balance,
                        recordDate,
                        postingDate));
                }
            }

            return result;
        }

        private static (DateTime Date, DateTime PostingDate) GetInitializationRecordDates(
            List<Record> records,
            DateTime importTime)
        {
            if (records.Count == 0)
                return (importTime.Date, importTime.Date);

            return (
                records.Min(record => record.date),
                records.Min(record => record.postingDate ?? record.date));
        }

        public bool HasAccountHistory(Account account)
        {
            return AccountHasHistory(account);
        }

        public bool HasAccountRecordsOnOrAfter(Account account, DateTime start)
        {
            account = GetPostingAccount(account);
            return db.Queryable<Record>()
                .Where(record => record._account_Id == account.Id)
                .ToList()
                .Any(record => GetHistoricalBalanceRecordDate(
                    record,
                    HistoricalBalanceDateBasis.PostingDate) >= start.Date);
        }

        private bool AccountHasHistory(Account account)
        {
            account = GetPostingAccount(account);
            return db.Queryable<Record>()
                .Where(record => record._account_Id == account.Id)
                .Any();
        }

        private static Record CreateInitialHoldingRecord(
            StatementImportProvider provider,
            string statementKey,
            Account account,
            Holding holding,
            Currency amount,
            DateTime recordDate,
            DateTime postingDate)
        {
            var record = new Record
            {
                Account = account,
                Holding = new Holding(holding.code, holding.holdingType)
                {
                    Account = account,
                    desc = holding.desc,
                    displayText = holding.displayText
                },
                date = recordDate,
                postingDate = postingDate,
                updateTime = DateTime.Now,
                Fake = true,
                HoldingQuantity = Holding.IsSingleValueAsset(holding.holdingType) ? 0 : holding.quantity,
                DestAccount = holding.displayText,
                Source = LimitRecordText(
                    $"{InitializationRecordSourcePrefix}{provider}; statementKey={statementKey}; account={account.name}; holding={holding.code}/{holding.holdingType}; quantity={holding.quantity}"),
                Reason = InitialHoldingReason
            };
            record.CopyFrom(amount);
            return record;
        }

        private static Record CreateInitialCashBalanceRecord(
            StatementImportProvider provider,
            string statementKey,
            Account account,
            AccountBalance balance,
            DateTime recordDate,
            DateTime postingDate)
        {
            var record = new Record
            {
                Account = account,
                date = recordDate,
                postingDate = postingDate,
                updateTime = DateTime.Now,
                Fake = true,
                DestAccount = balance.t.ToString(),
                Source = LimitRecordText(
                    $"{InitializationRecordSourcePrefix}{provider}; statementKey={statementKey}; account={account.name}; currency={balance.t}"),
                Reason = InitialCashBalanceReason
            };
            record.CopyFrom(balance);
            return record;
        }

        public List<RecordDetailData> GetRecordDetails(DateTime start, DateTime end, string? accountName)
        {
            return GetRecordDetails(
                start,
                end,
                String.IsNullOrWhiteSpace(accountName) ? null : [accountName]);
        }

        public List<RecordDetailData> GetRecordDetails(DateTime start, DateTime end, IReadOnlyCollection<string>? accountNames)
        {
            var startDate = start.Date;
            var endDate = end.Date.AddDays(1);
            var query = db.Queryable<Record>()
                .Where(record => record.date >= startDate && record.date < endDate);
            if (accountNames is not null)
            {
                var accountIds = accountNames
                    .Where(accountName => !String.IsNullOrWhiteSpace(accountName))
                    .Select(accountName => GetPostingAccount(GetAccountByName(accountName)).Id)
                    .Distinct()
                    .ToList();
                if (accountIds.Count == 0)
                    return [];

                query = query.Where(record => accountIds.Contains(record._account_Id));
            }

            var records = query.ToList()
                .OrderByDescending(record => record.date)
                .ThenByDescending(record => record.Id)
                .ToList();
            var accounts = db.Queryable<Account>()
                .ToList()
                .ToDictionary(account => account.Id);
            var statementImports = db.Queryable<StatementImport>()
                .ToList()
                .ToDictionary(statementImport => statementImport.Id);
            return records
                .Select(record =>
                {
                    accounts.TryGetValue(record._account_Id, out var account);
                    statementImports.TryGetValue(record._statementImport_Id, out var statementImport);
                    return new RecordDetailData
                    {
                        Id = record.Id,
                        AccountName = account?.name ?? "",
                        Amount = record.v,
                        Currency = record.t,
                        Date = record.date,
                        DestAccount = record.DestAccount,
                        IsInternal = record.isInternal,
                        MatchedRecordId = record.matchedRecordId,
                        MatchedRecordReason = record.matchedRecordReason,
                        IsRefundMatched = record.isRefundMatched,
                        HoldingQuantity = record.HoldingQuantity,
                        ExpenseAllocationDays = record.expenseAllocationDays,
                        ExpenseAllocationSkipDays = record.expenseAllocationSkipDays,
                        Source = record.Source,
                        Reason = record.Reason,
                        StatementProvider = statementImport?.provider ?? StatementImportProvider.Manual,
                        StatementKey = statementImport?.statementKey ?? "",
                        HasBackup = !String.IsNullOrWhiteSpace(record.backup)
                    };
                })
                .ToList();
        }

        public List<string> GetAccountNames()
        {
            return db.Queryable<Account>()
                .ToList()
                .Select(account => account.name)
                .OrderBy(name => name, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        public List<AccountBalanceDetailData> GetAccountBalanceDetails(string accountName)
        {
            if (String.IsNullOrWhiteSpace(accountName))
                return [];

            var account = GetPostingAccount(GetAccountByName(accountName));
            var balances = db.Queryable<AccountBalance>()
                .Where(balance => balance._account_Id == account.Id)
                .ToList()
                .ToDictionary(balance => balance.t, balance => balance.v);

            return Enum.GetValues<CurrencyType>()
                .Select(currency => new AccountBalanceDetailData
                {
                    AccountName = account.name,
                    Currency = currency,
                    Amount = balances.TryGetValue(currency, out var amount) ? amount : 0
                })
                .ToList();
        }

        public void SaveRecordDetails(IEnumerable<RecordDetailEdit> edits)
        {
            var editList = edits.ToList();
            ExecuteLockedTransaction(() =>
            {
                var accountsByName = db.Queryable<Account>()
                    .ToList()
                    .ToDictionary(account => account.name, StringComparer.OrdinalIgnoreCase);
                var manualStatementImportId = 0;
                var now = DateTime.Now;
                foreach (var edit in editList)
                {
                    var account = ResolveRecordDetailAccount(edit, accountsByName);
                    if (edit.Id <= 0)
                    {
                        manualStatementImportId = EnsureManualStatementImport(manualStatementImportId, now);
                        InsertManualRecordDetail(edit, account, manualStatementImportId, now);
                        continue;
                    }

                    UpdateRecordDetail(edit, account, now, ref manualStatementImportId);
                }

                ProcessAllocatedExpenseDirtyRecordsCore();
            });
        }

        private Account ResolveRecordDetailAccount(
            RecordDetailEdit edit,
            Dictionary<string, Account> accountsByName)
        {
            if (String.IsNullOrWhiteSpace(edit.AccountName))
                throw new InvalidOperationException("Record account is required.");
            if (!accountsByName.TryGetValue(CleanRecordText(edit.AccountName), out var account))
                throw new InvalidOperationException($"Account not found: {edit.AccountName}");

            return GetPostingAccount(account);
        }

        private int EnsureManualStatementImport(int currentStatementImportId, DateTime now)
        {
            return currentStatementImportId > 0
                ? currentStatementImportId
                : InsertStatementImport(StatementImportProvider.Manual, now, $"manual-edit-{now:yyyyMMddHHmmssffffff}");
        }

        private void InsertManualRecordDetail(
            RecordDetailEdit edit,
            Account account,
            int statementImportId,
            DateTime now)
        {
            var normalizedExpenseAllocationDays = NormalizeExpenseAllocationDays(edit.ExpenseAllocationDays);
            var normalizedExpenseAllocationSkipDays = NormalizeExpenseAllocationSkipDays(edit.ExpenseAllocationSkipDays);
            ValidateRecordExpenseAllocation(
                null,
                normalizedExpenseAllocationDays,
                normalizedExpenseAllocationSkipDays,
                account.usage,
                edit.IsInternal,
                null,
                edit.IsRefundMatched,
                edit.Amount,
                false);
            var record = new Record
            {
                v = edit.Amount,
                t = edit.Currency,
                date = NormalizeRecordDetailDate(edit.Date),
                updateTime = now,
                DestAccount = CleanRecordText(edit.DestAccount),
                isInternal = edit.IsInternal,
                isRefundMatched = edit.IsRefundMatched,
                HoldingQuantity = edit.HoldingQuantity,
                expenseAllocationDays = normalizedExpenseAllocationDays,
                expenseAllocationSkipDays = normalizedExpenseAllocationSkipDays,
                Source = CleanRecordText(edit.Source),
                Reason = CleanRecordText(edit.Reason),
                _account_Id = account.Id,
                _statementImport_Id = statementImportId,
                backup = null
            };
            SaveRecordsCore([record], statementImportId);
            ApplyRecordDeltasToHoldings([record]);
        }

        private void UpdateRecordDetail(
            RecordDetailEdit edit,
            Account account,
            DateTime now,
            ref int manualStatementImportId)
        {
            var existing = db.Queryable<Record>()
                .Where(record => record.Id == edit.Id)
                .First();
            if (existing is null)
                throw new InvalidOperationException($"Record not found: {edit.Id}");

            var statementImport = db.Queryable<StatementImport>()
                .Where(import => import.Id == existing._statementImport_Id)
                .First();
            if (statementImport is null)
                throw new InvalidOperationException($"Record statement import not found: {existing._statementImport_Id}");

            var normalizedDate = NormalizeRecordDetailDate(edit.Date);
            var normalizedDestAccount = CleanRecordText(edit.DestAccount);
            var normalizedSource = CleanRecordText(edit.Source);
            var normalizedReason = CleanRecordText(edit.Reason);
            ValidateRecordReason(normalizedReason);
            var normalizedExpenseAllocationDays = NormalizeExpenseAllocationDays(edit.ExpenseAllocationDays);
            var normalizedExpenseAllocationSkipDays = NormalizeExpenseAllocationSkipDays(edit.ExpenseAllocationSkipDays);
            if (existing._account_Id != account.Id)
                throw new InvalidOperationException($"Record account is fixed and cannot be edited: {existing.Id}");
            if (statementImport.provider != StatementImportProvider.Manual && existing.date != normalizedDate)
                throw new InvalidOperationException($"Imported record date is fixed and cannot be edited: {existing.Id}");
            if (statementImport.provider != StatementImportProvider.Manual && existing.t != edit.Currency)
                throw new InvalidOperationException($"Imported record currency is fixed and cannot be edited: {existing.Id}");
            if (existing.HoldingQuantity == 0 && edit.HoldingQuantity != 0)
                throw new InvalidOperationException($"Record holding quantity is not applicable and cannot be edited: {existing.Id}");
            ValidateRecordExpenseAllocation(
                existing.Id,
                normalizedExpenseAllocationDays,
                normalizedExpenseAllocationSkipDays,
                account.usage,
                edit.IsInternal,
                existing.matchedRecordId,
                edit.IsRefundMatched,
                edit.Amount,
                existing.Fake);

            var changed = existing._account_Id != account.Id
                || existing.v != edit.Amount
                || existing.t != edit.Currency
                || existing.date != normalizedDate
                || existing.DestAccount != normalizedDestAccount
                || existing.isInternal != edit.IsInternal
                || existing.isRefundMatched != edit.IsRefundMatched
                || existing.HoldingQuantity != edit.HoldingQuantity
                || existing.expenseAllocationDays != normalizedExpenseAllocationDays
                || existing.expenseAllocationSkipDays != normalizedExpenseAllocationSkipDays
                || existing.Source != normalizedSource
                || existing.Reason != normalizedReason;
            if (!changed)
                return;

            manualStatementImportId = EnsureManualStatementImport(manualStatementImportId, now);
            if (statementImport.provider != StatementImportProvider.Manual && String.IsNullOrWhiteSpace(existing.backup))
                existing.backup = SerializeRecordBackup(existing, statementImport);

            ApplyRecordDeltaToHolding(existing, -1);
            existing._account_Id = account.Id;
            existing._statementImport_Id = manualStatementImportId;
            existing.v = edit.Amount;
            existing.t = edit.Currency;
            existing.date = normalizedDate;
            existing.updateTime = now;
            existing.DestAccount = normalizedDestAccount;
            existing.isInternal = edit.IsInternal;
            existing.isRefundMatched = edit.IsRefundMatched;
            existing.HoldingQuantity = edit.HoldingQuantity;
            existing.expenseAllocationDays = normalizedExpenseAllocationDays;
            existing.expenseAllocationSkipDays = normalizedExpenseAllocationSkipDays;
            existing.Source = normalizedSource;
            existing.Reason = normalizedReason;
            if (statementImport.provider == StatementImportProvider.Manual)
                existing._holding_Id = EnsureCashHolding(account, existing.t).Id;
            ValidateRecordHolding(existing, account);
            db.Updateable(existing).ExecuteCommand();
            ApplyRecordDeltaToHolding(existing, 1);
        }

        private static int? NormalizeExpenseAllocationDays(int? value)
        {
            return value.HasValue && Math.Abs(value.Value) > 1 ? value.Value : null;
        }

        private static int? NormalizeExpenseAllocationSkipDays(int? value)
        {
            return value;
        }

        private static void ValidateRecordExpenseAllocation(
            int? recordId,
            int? expenseAllocationDays,
            int? expenseAllocationSkipDays,
            AccountUsage accountUsage,
            bool isInternal,
            int? matchedRecordId,
            bool isRefundMatched,
            decimal amount,
            bool fake)
        {
            if (!expenseAllocationDays.HasValue)
            {
                if (expenseAllocationSkipDays.HasValue)
                    throw new InvalidOperationException("Expense allocation skip days requires expense allocation days.");
                return;
            }

            ValidateExpenseAllocationRelativeRange(expenseAllocationDays.Value, expenseAllocationSkipDays);
            if (CanRecordHaveExpenseAllocation(accountUsage, isInternal, matchedRecordId, isRefundMatched, amount, fake))
                return;

            var recordText = recordId.HasValue ? $"Record {recordId.Value}" : "New record";
            throw new InvalidOperationException($"{recordText} cannot have expense allocation days unless it belongs to a Life or Transit account and is a non-fake, non-internal, non-refund-matched expense record.");
        }

        private static void ValidateExpenseAllocationRelativeRange(int expenseAllocationDays, int? expenseAllocationSkipDays)
        {
            if (!expenseAllocationSkipDays.HasValue)
                return;

            var skipDays = expenseAllocationSkipDays.Value;
            if (skipDays != 0 && Math.Sign(expenseAllocationDays) != Math.Sign(skipDays))
                throw new InvalidOperationException("Expense allocation days and skip days must have the same sign.");
            if (Math.Abs(skipDays) >= Math.Abs(expenseAllocationDays))
                throw new InvalidOperationException("Expense allocation skip days absolute value must be smaller than expense allocation days absolute value.");
        }

        public List<AllocatedExpenseDailyData> GetAllocatedExpenseDaily(DateTime date)
        {
            return GetAllocatedExpenseDaily(date.Date, date.Date.AddDays(1));
        }

        public List<AllocatedExpenseDailyData> GetAllocatedExpenseDaily(DateTime startInclusive, DateTime endExclusive)
        {
            var startDate = startInclusive.Date;
            var endDate = endExclusive.Date;
            if (endDate <= startDate)
                throw new ArgumentException("Allocated expense end date must be after start date.", nameof(endExclusive));

            EnsureAllocatedExpenseCacheClean();
            return ReadAllocatedExpenseDaily(startDate, endDate, GetCurrencyToRmbRates());
        }

        public List<AllocatedExpenseMonthlyData> GetAllocatedExpenseMonthly(DateTime month)
        {
            var firstMonth = new DateTime(month.Year, month.Month, 1);
            return GetAllocatedExpenseMonthly(firstMonth, firstMonth.AddMonths(1));
        }

        public List<AllocatedExpenseMonthlyData> GetAllocatedExpenseMonthly(DateTime firstMonthInclusive, DateTime endMonthExclusive)
        {
            var firstMonth = new DateTime(firstMonthInclusive.Year, firstMonthInclusive.Month, 1);
            var endMonth = new DateTime(endMonthExclusive.Year, endMonthExclusive.Month, 1);
            if (endMonth <= firstMonth)
                throw new ArgumentException("Allocated expense end month must be after first month.", nameof(endMonthExclusive));

            var daily = GetAllocatedExpenseDaily(firstMonth, endMonth);
            return daily
                .GroupBy(item => (Month: new DateTime(item.Date.Year, item.Date.Month, 1), item.Reason, item.Currency))
                .Select(group =>
                {
                    var amount = Currency.RoundMoney(group.Sum(item => item.Amount));
                    var rmbValues = group.Select(item => item.RmbAmount).ToList();
                    return new AllocatedExpenseMonthlyData
                    {
                        Month = group.Key.Month,
                        Reason = group.Key.Reason,
                        Currency = group.Key.Currency,
                        Amount = amount,
                        RmbAmount = rmbValues.Any(value => !value.HasValue)
                            ? null
                            : Currency.RoundMoney(rmbValues.Sum(value => value!.Value))
                    };
                })
                .Where(item => item.Amount != 0)
                .OrderBy(item => item.Month)
                .ThenBy(item => item.Reason)
                .ThenBy(item => item.Currency)
                .ToList();
        }

        public List<AllocatedExpenseRecordData> GetAllocatedExpenseRecordDetails(DateTime startInclusive, DateTime endExclusive)
        {
            var startDate = startInclusive.Date;
            var endDate = endExclusive.Date;
            if (endDate <= startDate)
                throw new ArgumentException("Allocated expense detail end date must be after start date.", nameof(endExclusive));

            var allocatedExpenseAccountIds = GetAllocatedExpenseAccountIds();
            return db.Queryable<Record>()
                .Where(record => !record.Fake && !record.isInternal
                    && record.matchedRecordId == null
                    && !record.isRefundMatched
                    && record.v < 0
                    && record.expenseAllocationDays != null)
                .ToList()
                .Where(record => ShouldRecordContributeToAllocatedExpense(record, allocatedExpenseAccountIds))
                .Select(record =>
                {
                    var period = GetExpenseAllocationPeriod(record)!.Value;
                    return new
                    {
                        Record = record,
                        AllocationStart = period.StartDate,
                        AllocationEndExclusive = period.EndExclusive
                    };
                })
                .Where(item => item.AllocationStart < endDate && item.AllocationEndExclusive > startDate)
                .Select(item => new AllocatedExpenseRecordData
                {
                    RecordId = item.Record.Id,
                    Date = item.Record.date.Date,
                    AllocationStart = item.AllocationStart,
                    AllocationEnd = item.AllocationEndExclusive.AddDays(-1),
                    Reason = GetRecordReasonDisplay(item.Record),
                    Currency = item.Record.t,
                    Amount = Currency.RoundMoney(-item.Record.v)
                })
                .OrderBy(item => item.Date)
                .ThenBy(item => item.AllocationStart)
                .ThenBy(item => item.Reason)
                .ThenBy(item => item.Currency)
                .ThenBy(item => item.RecordId)
                .ToList();
        }

        public void ProcessAllocatedExpenseDirtyRecords()
        {
            ExecuteLockedTransaction(ProcessAllocatedExpenseDirtyRecordsCore);
        }

        public void RebuildAllocatedExpenseCache()
        {
            ExecuteLockedTransaction(() =>
            {
                db.Deleteable<AllocatedExpenseItem>().ExecuteCommand();
                MarkAllocatedExpenseDirtyForAllRecordsCore();
                ProcessAllocatedExpenseDirtyRecordsCore();
                ValidateAllocatedExpenseCacheCore();
            });
        }

        public void ValidateAllocatedExpenseCache()
        {
            ExecuteLockedTransaction(ValidateAllocatedExpenseCacheCore);
        }

        private void ProcessAllocatedExpenseDirtyRecordsCore()
        {
            var records = db.Queryable<Record>()
                .Where(record => record.allocatedExpenseCacheDirty)
                .ToList();
            if (records.Count == 0)
                return;

            var dirtyRecordIds = records.Select(record => record.Id).Distinct().ToList();
            db.Deleteable<AllocatedExpenseItem>()
                .Where(item => dirtyRecordIds.Contains(item._record_Id))
                .ExecuteCommand();

            var allocatedExpenseAccountIds = GetAllocatedExpenseAccountIds();
            var cacheItems = records
                .SelectMany(record => BuildAllocatedExpenseCacheItems(record, allocatedExpenseAccountIds))
                .ToList();
            if (cacheItems.Count > 0)
                db.Insertable(cacheItems).ExecuteCommand();

            db.Ado.ExecuteCommand("""
                update `Records`
                set `allocatedExpenseCacheDirty` = 0
                where `allocatedExpenseCacheDirty` <> 0
                """);
        }

        private void MarkAllocatedExpenseDirtyForAllRecordsCore()
        {
            db.Ado.ExecuteCommand("""
                update `Records`
                set `allocatedExpenseCacheDirty` = 1
                """);
        }

        private void EnsureAllocatedExpenseCacheClean()
        {
            var dirtyCount = db.Queryable<Record>()
                .Where(record => record.allocatedExpenseCacheDirty)
                .Count();
            if (dirtyCount > 0)
                throw new InvalidOperationException($"Allocated expense cache is dirty for {dirtyCount} record(s). Run ProcessAllocatedExpenseDirtyRecords first.");
        }

        private void ValidateAllocatedExpenseCacheCore()
        {
            EnsureAllocatedExpenseCacheClean();

            var records = db.Queryable<Record>().ToList();
            var allocatedExpenseAccountIds = GetAllocatedExpenseAccountIds();
            var expected = records
                .SelectMany(record => BuildAllocatedExpenseCacheItems(record, allocatedExpenseAccountIds))
                .OrderBy(item => item._record_Id)
                .ThenBy(item => item.date)
                .ToList();
            var actual = db.Queryable<AllocatedExpenseItem>()
                .ToList()
                .OrderBy(item => item._record_Id)
                .ThenBy(item => item.date)
                .ToList();
            if (expected.Count != actual.Count)
                throw new InvalidOperationException($"Allocated expense cache mismatch: expected {expected.Count} item(s), actual {actual.Count} item(s).");

            for (var i = 0; i < expected.Count; i++)
            {
                var left = expected[i];
                var right = actual[i];
                if (left._record_Id != right._record_Id
                    || left.date.Date != right.date.Date
                    || left.amount != right.amount)
                {
                    throw new InvalidOperationException(
                        $"Allocated expense cache mismatch at {i}: expected record={left._record_Id}, date={left.date:yyyy-MM-dd}, amount={left.amount}; actual record={right._record_Id}, date={right.date:yyyy-MM-dd}, amount={right.amount}.");
                }
            }
        }

        private List<AllocatedExpenseDailyData> ReadAllocatedExpenseDaily(
            DateTime startDate,
            DateTime endDate,
            Dictionary<CurrencyType, decimal> exchangeRates)
        {
            var allocatedExpenseAccountIds = GetAllocatedExpenseAccountIds();
            var items = ReadAllocatedExpenseDailyFromCache(startDate, endDate, exchangeRates, allocatedExpenseAccountIds);
            items.AddRange(ReadNonAllocatedExpenseDailyFromRecords(startDate, endDate, exchangeRates, allocatedExpenseAccountIds));
            return GroupAllocatedExpenseDailyItems(items);
        }

        private List<AllocatedExpenseDailyData> ReadAllocatedExpenseDailyFromCache(
            DateTime startDate,
            DateTime endDate,
            Dictionary<CurrencyType, decimal> exchangeRates,
            HashSet<int> allocatedExpenseAccountIds)
        {
            var cacheItems = db.Queryable<AllocatedExpenseItem>()
                .Where(item => item.date >= startDate && item.date < endDate)
                .ToList();
            if (cacheItems.Count == 0)
                return [];

            var recordIds = cacheItems.Select(item => item._record_Id).Distinct().ToList();
            var records = db.Queryable<Record>()
                .Where(record => recordIds.Contains(record.Id))
                .ToList()
                .ToDictionary(record => record.Id);

            var result = new List<AllocatedExpenseDailyData>();
            foreach (var item in cacheItems)
            {
                if (!records.TryGetValue(item._record_Id, out var record))
                    throw new InvalidOperationException($"Allocated expense cache points to missing record: {item._record_Id}");
                if (!ShouldRecordContributeToAllocatedExpense(record, allocatedExpenseAccountIds))
                    continue;

                result.Add(new AllocatedExpenseDailyData
                {
                    Date = item.date.Date,
                    Reason = GetRecordReasonDisplay(record),
                    Currency = record.t,
                    Amount = item.amount,
                    RmbAmount = TryConvertToRmb(item.amount, record.t, exchangeRates)
                });
            }

            return result;
        }

        private List<AllocatedExpenseDailyData> ReadNonAllocatedExpenseDailyFromRecords(
            DateTime startDate,
            DateTime endDate,
            Dictionary<CurrencyType, decimal> exchangeRates,
            HashSet<int> allocatedExpenseAccountIds)
        {
            var records = db.Queryable<Record>()
                .Where(record => !record.Fake && !record.isInternal
                    && record.matchedRecordId == null
                    && !record.isRefundMatched
                    && record.v < 0
                    && record.date >= startDate
                    && record.date < endDate)
                .ToList();

            return records
                .Where(record => ShouldRecordContributeToDirectExpenseStatistics(record, allocatedExpenseAccountIds))
                .Select(record =>
                {
                    var amount = Currency.RoundMoney(-record.v);
                    return new AllocatedExpenseDailyData
                    {
                        Date = record.date.Date,
                        Reason = GetRecordReasonDisplay(record),
                        Currency = record.t,
                        Amount = amount,
                        RmbAmount = TryConvertToRmb(amount, record.t, exchangeRates)
                    };
                })
                .ToList();
        }

        private static List<AllocatedExpenseDailyData> GroupAllocatedExpenseDailyItems(
            IEnumerable<AllocatedExpenseDailyData> items)
        {
            return items
                .GroupBy(item => (item.Date, item.Reason, item.Currency))
                .Select(group =>
                {
                    var amount = Currency.RoundMoney(group.Sum(item => item.Amount));
                    var rmbValues = group.Select(item => item.RmbAmount).ToList();
                    return new AllocatedExpenseDailyData
                    {
                        Date = group.Key.Date,
                        Reason = group.Key.Reason,
                        Currency = group.Key.Currency,
                        Amount = amount,
                        RmbAmount = rmbValues.Any(value => !value.HasValue)
                            ? null
                            : Currency.RoundMoney(rmbValues.Sum(value => value!.Value))
                    };
                })
                .Where(item => item.Amount != 0)
                .OrderBy(item => item.Date)
                .ThenBy(item => item.Reason)
                .ThenBy(item => item.Currency)
                .ToList();
        }

        private static IEnumerable<AllocatedExpenseItem> BuildAllocatedExpenseCacheItems(
            Record record,
            HashSet<int> allocatedExpenseAccountIds)
        {
            if (!ShouldRecordContributeToAllocatedExpense(record, allocatedExpenseAccountIds))
                yield break;

            var period = GetExpenseAllocationPeriod(record)!.Value;
            for (var date = period.StartDate; date < period.EndExclusive; date = date.AddDays(1))
            {
                var amount = GetAllocatedExpenseAmountForDay(record, date, period);
                if (amount == 0)
                    continue;

                yield return new AllocatedExpenseItem
                {
                    _record_Id = record.Id,
                    date = date,
                    amount = amount
                };
            }
        }

        private static bool ShouldRecordContributeToAllocatedExpense(
            Record record,
            HashSet<int> allocatedExpenseAccountIds)
        {
            return ShouldRecordContributeToExpenseStatistics(record, allocatedExpenseAccountIds)
                && GetExpenseAllocationPeriod(record).HasValue;
        }

        private static bool ShouldRecordContributeToDirectExpenseStatistics(
            Record record,
            HashSet<int> allocatedExpenseAccountIds)
        {
            return ShouldRecordContributeToExpenseStatistics(record, allocatedExpenseAccountIds)
                && !GetExpenseAllocationPeriod(record).HasValue;
        }

        private static bool ShouldRecordContributeToExpenseStatistics(
            Record record,
            HashSet<int> allocatedExpenseAccountIds)
        {
            return allocatedExpenseAccountIds.Contains(record._account_Id)
                && CanRecordHaveExpenseAllocationCore(
                    record.isInternal,
                    record.matchedRecordId,
                    record.isRefundMatched,
                    record.v,
                    record.Fake);
        }

        private HashSet<int> GetAllocatedExpenseAccountIds()
        {
            return db.Queryable<Account>()
                .ToList()
                .Where(account => IsAllocatedExpenseAccountUsage(account.usage))
                .Select(account => account.Id)
                .ToHashSet();
        }

        private static bool CanRecordHaveExpenseAllocation(
            AccountUsage accountUsage,
            bool isInternal,
            int? matchedRecordId,
            bool isRefundMatched,
            decimal amount,
            bool fake)
        {
            return IsAllocatedExpenseAccountUsage(accountUsage)
                && CanRecordHaveExpenseAllocationCore(isInternal, matchedRecordId, isRefundMatched, amount, fake);
        }

        private static bool CanRecordHaveExpenseAllocationCore(
            bool isInternal,
            int? matchedRecordId,
            bool isRefundMatched,
            decimal amount,
            bool fake)
        {
            return !fake && !isInternal
                && matchedRecordId is null
                && !isRefundMatched
                && amount < 0;
        }

        private static bool IsAllocatedExpenseAccountUsage(AccountUsage usage)
        {
            return usage == AccountUsage.Life || usage == AccountUsage.Transit;
        }

        private static string GetRecordReasonDisplay(Record record)
        {
            return String.IsNullOrWhiteSpace(record.Reason) ? "未分类" : record.Reason;
        }

        private static ExpenseAllocationPeriod? GetExpenseAllocationPeriod(Record record)
        {
            var days = NormalizeExpenseAllocationDays(record.expenseAllocationDays);
            if (!days.HasValue)
                return null;

            ValidateExpenseAllocationRelativeRange(days.Value, record.expenseAllocationSkipDays);

            if (record.expenseAllocationSkipDays.HasValue)
            {
                var skipDays = record.expenseAllocationSkipDays.Value;
                return days.Value > 0
                    ? new ExpenseAllocationPeriod(
                        record.date.Date.AddDays(skipDays),
                        record.date.Date.AddDays(days.Value))
                    : new ExpenseAllocationPeriod(
                        record.date.Date.AddDays(days.Value),
                        record.date.Date.AddDays(skipDays));
            }

            return days.Value > 0
                ? new ExpenseAllocationPeriod(record.date.Date, record.date.Date.AddDays(days.Value))
                : new ExpenseAllocationPeriod(record.date.Date.AddDays(1 + days.Value), record.date.Date.AddDays(1));
        }

        private readonly record struct ExpenseAllocationPeriod(DateTime StartDate, DateTime EndExclusive)
        {
            public int DayCount => (EndExclusive - StartDate).Days;
        }

        private static decimal GetAllocatedExpenseAmountForDay(
            Record record,
            DateTime date,
            ExpenseAllocationPeriod period)
        {
            var total = Currency.RoundMoney(-record.v);
            var dayCount = period.DayCount;
            if (dayCount <= 1)
                return total;

            var baseAmount = Currency.RoundMoney(total / dayCount);
            if (date.Date != period.StartDate)
                return baseAmount;

            return Currency.RoundMoney(total - baseAmount * (dayCount - 1));
        }

        private static bool IsAcatsCancellation(Record record) => IsAcatsTransfer(record)
            && record.Source[(record.Source.LastIndexOf(',') + 1)..]
                .Split(';', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries)
                .Contains("Ca", StringComparer.Ordinal);

        internal static Record FindAcatsCancellationOriginal(Record cancellation, IEnumerable<Record> records)
        {
            if (!IsAcatsCancellation(cancellation) || !cancellation.isInternal || cancellation.isRefundMatched
                || cancellation.v == 0 || cancellation.HoldingQuantity == 0
                || cancellation._holding_Id <= 0 || String.IsNullOrWhiteSpace(cancellation.DestAccount))
                throw new InvalidOperationException("Invalid ACATS cancellation record.");
            var candidates = records.Where(record => record.Id != cancellation.Id
                && IsAcatsTransfer(record) && !IsAcatsCancellation(record)
                && record._account_Id == cancellation._account_Id
                && record._holding_Id == cancellation._holding_Id
                && record.date == cancellation.date && record.t == cancellation.t
                && record.v == -cancellation.v && record.HoldingQuantity == -cancellation.HoldingQuantity
                && String.Equals(record.DestAccount.Trim(), cancellation.DestAccount.Trim(), StringComparison.OrdinalIgnoreCase))
                .ToList();
            if (candidates.Count != 1)
                throw new InvalidOperationException("ACATS cancellation requires exactly one original transfer.");
            var original = candidates[0];
            if (!original.isInternal || original.isRefundMatched
                || original.matchedRecordId.HasValue || cancellation.matchedRecordId.HasValue)
                throw new InvalidOperationException("ACATS cancellation conflicts with an existing record match.");
            return original;
        }

        private void MatchInternalTransfersAroundStatement(int statementImportId)
        {
            var importedRecords = GetRecordsByStatementImport(statementImportId);
            if (importedRecords.Count == 0)
                return;

            var start = importedRecords.Min(record => record.date).AddDays(-InternalTransferMatchWindowDays);
            var end = importedRecords.Max(record => record.date).AddDays(InternalTransferMatchWindowDays);
            var records = db.Queryable<Record>()
                .Where(record => record.matchedRecordId == null
                    && !record.isRefundMatched
                    && record.date >= start
                    && record.date <= end)
                .ToList();
            if (records.Count < 2)
                return;

            var accountsByName = db.Queryable<Account>()
                .ToList()
                .ToDictionary(account => account.name, StringComparer.OrdinalIgnoreCase);

            MatchInternalTransfers(records, accountsByName, requireKnownCounterparty: false);
        }

        private void MatchKnownInternalTransfersForStatements(List<int> statementImportIds)
        {
            if (statementImportIds.Count == 0)
                return;

            var records = db.Queryable<Record>()
                .Where(record => statementImportIds.Contains(record._statementImport_Id)
                    && !record.Fake
                    && record.matchedRecordId == null
                    && !record.isRefundMatched)
                .ToList();
            foreach (var cancellation in records.Where(IsAcatsCancellation))
            {
                // Include matched originals to detect conflicts before ordinary transfer matching.
                var candidates = db.Queryable<Record>()
                    .Where(record => !record.Fake && record._account_Id == cancellation._account_Id
                        && record._holding_Id == cancellation._holding_Id && record.date == cancellation.date)
                    .ToList();
                var original = FindAcatsCancellationOriginal(cancellation, candidates);
                MatchInternalTransferPair(records.FirstOrDefault(record => record.Id == original.Id) ?? original,
                    cancellation, "ACATSCancellation");
            }
            if (records.Count < 2)
                return;

            var accountsByName = db.Queryable<Account>()
                .ToList()
                .ToDictionary(account => account.name, StringComparer.OrdinalIgnoreCase);

            MatchInternalTransfers(records, accountsByName, requireKnownCounterparty: true);
        }

        private void MatchBlockchainTransfersForStatements(List<int> statementImportIds)
        {
            if (statementImportIds.Count == 0)
                return;

            var imported = db.Queryable<Record>()
                .Where(record => statementImportIds.Contains(record._statementImport_Id)
                    && !record.Fake
                    && record.matchedRecordId == null
                    && record.blockchainTransactionHash != "")
                .ToList();
            var hashes = imported.Select(record => record.blockchainTransactionHash).Distinct().ToList();
            if (hashes.Count == 0)
                return;

            var records = db.Queryable<Record>()
                .Where(record => hashes.Contains(record.blockchainTransactionHash)
                    && !record.Fake
                    && record.matchedRecordId == null)
                .ToList();
            var holdingIds = records.Select(record => record._holding_Id).Distinct().ToList();
            var holdings = db.Queryable<Holding>()
                .Where(holding => holdingIds.Contains(holding.Id))
                .ToList()
                .ToDictionary(holding => holding.Id);
            foreach (var anchor in imported.OrderBy(record => record.Id))
            {
                if (anchor.matchedRecordId is not null)
                    continue;
                if (!holdings.TryGetValue(anchor._holding_Id, out var anchorHolding))
                    throw new InvalidOperationException($"Blockchain record holding not found: record={anchor.Id}, holding={anchor._holding_Id}.");

                var candidates = records.Where(candidate =>
                        candidate.Id != anchor.Id
                        && candidate._account_Id != anchor._account_Id
                        && candidate.matchedRecordId is null
                        && candidate.blockchain == anchor.blockchain
                        && String.Equals(candidate.blockchainTransactionHash, anchor.blockchainTransactionHash, StringComparison.OrdinalIgnoreCase)
                        && String.Equals(candidate.blockchainAssetContract, anchor.blockchainAssetContract, StringComparison.OrdinalIgnoreCase)
                        && candidate.t == anchor.t
                        && candidate.v == -anchor.v
                        && candidate.HoldingQuantity == -anchor.HoldingQuantity
                        && holdings.TryGetValue(candidate._holding_Id, out var candidateHolding)
                        && candidateHolding.holdingType == anchorHolding.holdingType
                        && String.Equals(candidateHolding.code, anchorHolding.code, StringComparison.OrdinalIgnoreCase)
                        && (!anchor.blockchainEventIndex.HasValue
                            || !candidate.blockchainEventIndex.HasValue
                            || anchor.blockchainEventIndex == candidate.blockchainEventIndex))
                    .ToList();
                if (candidates.Count != 1)
                    continue;

                anchor.isInternal = true;
                candidates[0].isInternal = true;
                MatchInternalTransferPair(
                    anchor,
                    candidates[0],
                    $"SameBlockchainEvent:{anchor.blockchain}:{anchor.blockchainTransactionHash}");
            }
        }

        private void MatchInternalTransfers(
            List<Record> records,
            Dictionary<string, Account> accountsByName,
            bool requireKnownCounterparty)
        {
            records = records.Where(record => !record.Fake).ToList();
            if (records.Any(IsAcatsTransfer))
            {
                var holdingIds = records.Select(record => record._holding_Id).Distinct().ToList();
                var holdings = db.Queryable<Holding>()
                    .Where(holding => holdingIds.Contains(holding.Id))
                    .ToList().ToDictionary(holding => holding.Id);
                foreach (var record in records)
                    record.Holding = holdings.GetValueOrDefault(record._holding_Id);
            }

            foreach (var anchor in records
                         .Where(record => record.isInternal && record.matchedRecordId is null)
                         .OrderBy(record => record.date)
                         .ThenBy(record => record.Id)
                         .ToList())
            {
                if (anchor.matchedRecordId is not null)
                    continue;

                if (TryMatchCurrencyExchange(anchor, records))
                    continue;

                TryMatchInternalTransfer(anchor, records, accountsByName, requireKnownCounterparty);
            }
        }

        private bool TryMatchCurrencyExchange(Record anchor, List<Record> records)
        {
            var conversionCode = ExtractCurrencyExchangeCode(anchor.Source);
            if (String.IsNullOrWhiteSpace(conversionCode))
                return false;

            var candidates = records
                .Where(record => record.Id != anchor.Id
                    && record.matchedRecordId is null
                    && record.isInternal
                    && !record.isRefundMatched
                    && HasOppositeSigns(anchor.v, record.v)
                    && String.Equals(ExtractCurrencyExchangeCode(record.Source), conversionCode, StringComparison.OrdinalIgnoreCase))
                .ToList();
            if (candidates.Count != 1)
                return false;

            MatchInternalTransferPair(anchor, candidates[0], $"SameConversionCode:{conversionCode}");
            return true;
        }

        private bool TryMatchInternalTransfer(
            Record anchor,
            List<Record> records,
            Dictionary<string, Account> accountsByName,
            bool requireKnownCounterparty)
        {
            var candidate = FindInternalTransferCandidate(anchor, records,
                record => ResolveInternalTransferTargetAccount(record, accountsByName), requireKnownCounterparty);
            if (candidate is null)
                return false;

            var inferred = !candidate.isInternal;
            if (inferred)
            {
                // 对侧的完整时间窗口可能超出本次导入加载的范围，补查重复的内部转账。
                var start = candidate.date.AddDays(-InternalTransferMatchWindowDays);
                var end = candidate.date.AddDays(InternalTransferMatchWindowDays);
                var competing = db.Queryable<Record>().Where(record => record.isInternal
                    && record.matchedRecordId == null && !record.isRefundMatched
                    && record.t == candidate.t && record.v == -candidate.v
                    && record.date >= start && record.date <= end).ToList();
                if (FindInternalTransferCandidate(anchor, records.Concat(competing).DistinctBy(record => record.Id).ToList(),
                    record => ResolveInternalTransferTargetAccount(record, accountsByName), requireKnownCounterparty) is null)
                    return false;
            }
            candidate.isInternal = true;
            MatchInternalTransferPair(anchor, candidate, inferred ? "InferredCounterpartyAccountAmountDate"
                : requireKnownCounterparty ? "KnownCounterpartyAccountAmountDate" : "CounterpartyAccountAmountDate");
            return true;
        }

        private static Record? FindInternalTransferCandidate(
            Record anchor, List<Record> records, Func<Record, Account?> resolveTarget, bool requireKnownCounterparty)
        {
            if (anchor.Fake || anchor.v == 0)
                return null;

            var targetAccount = resolveTarget(anchor);
            if ((requireKnownCounterparty || IsAcatsTransfer(anchor)) && targetAccount is null)
                return null;

            // 只有明确指向本人另一账户的现金转账本金，才能据此确认对侧为内部交易。
            // 不推断消费、费用、持仓转移，也不覆盖对侧已知的不同目标账户。
            bool CanInfer(Record known, Record other, Account? target) =>
                known.isInternal && known.matchedRecordId is null && !known.isRefundMatched
                && !known.Fake && !other.Fake
                && target is not null && target.Id != known._account_Id && target.Id == other._account_Id
                && IsTransferPrincipal(known) && IsTransferPrincipal(other)
                && known.HoldingQuantity == 0 && other.HoldingQuantity == 0
                && !IsAcatsTransfer(known) && !IsAcatsTransfer(other)
                && known.v != 0 && known.t == other.t && known.v == -other.v
                && known.date >= other.date.AddDays(-InternalTransferMatchWindowDays)
                && known.date <= other.date.AddDays(InternalTransferMatchWindowDays)
                && (resolveTarget(other) is not { } reverseTarget || reverseTarget.Id == known._account_Id);

            var start = anchor.date.AddDays(-InternalTransferMatchWindowDays);
            var end = anchor.date.AddDays(InternalTransferMatchWindowDays);
            var candidates = records
                .Where(record => record.Id != anchor.Id
                    && !record.Fake
                    && record.matchedRecordId is null
                    && !record.isRefundMatched
                    && (record.isInternal || CanInfer(anchor, record, targetAccount))
                    && (targetAccount is null || record._account_Id == targetAccount.Id)
                    && record.t == anchor.t
                    && record.v == -anchor.v
                    && record.date >= start
                    && record.date <= end)
                .ToList();
            candidates = candidates.Where(candidate =>
            {
                if (!IsAcatsTransfer(anchor) && !IsAcatsTransfer(candidate))
                    return true;
                var candidateTarget = resolveTarget(candidate);
                return CanMatchAcatsTransfer(anchor, candidate, targetAccount, candidateTarget);
            }).ToList();
            if (requireKnownCounterparty)
            {
                candidates = candidates
                    .Where(candidate =>
                    {
                        var candidateTarget = resolveTarget(candidate);
                        return candidateTarget is not null && candidateTarget.Id == anchor._account_Id;
                    })
                    .ToList();
            }

            if (candidates.Count != 1)
                return null;

            var result = candidates[0];
            // 对侧也必须只有这一笔内部转账可匹配，避免按遍历顺序消耗重复金额。
            if (!result.isInternal && records.Count(record => CanInfer(record, result, resolveTarget(record))) != 1)
                return null;
            return result;
        }

        private static bool IsAcatsTransfer(Record record) =>
            record.Source.Contains("/ACATSTransfer/", StringComparison.Ordinal);

        private static bool CanMatchAcatsTransfer(Record left, Record right, Account? leftTarget, Account? rightTarget)
        {
            return left._account_Id != right._account_Id
                && leftTarget?.Id == right._account_Id
                && rightTarget?.Id == left._account_Id
                && left.HoldingQuantity != 0
                && left.HoldingQuantity == -right.HoldingQuantity
                && left.Holding is not null && right.Holding is not null
                && left.Holding.holdingType == right.Holding.holdingType
                && String.Equals(left.Holding.code, right.Holding.code, StringComparison.OrdinalIgnoreCase);
        }

        private Account? ResolveInternalTransferTargetAccount(
            Record record,
            Dictionary<string, Account> accountsByName)
        {
            var accountText = record.DestAccount;
            if (TryResolveCounterpartyName(record, out var counterpartyName))
            {
                accountText = counterpartyName;
                if (accountsByName.TryGetValue(counterpartyName, out var namedAccount)
                    && !IsUndeterminedAccount(namedAccount))
                {
                    return GetPostingAccount(namedAccount);
                }
            }

            var matchedAccount = IsAcatsTransfer(record)
                ? FindAccountByInternalCardNo(accountText)
                : FindAccountByInternalCardNoText(null, $"record {record.Id} internal transfer match", accountText);
            if (matchedAccount is null || IsUndeterminedAccount(matchedAccount))
                return null;

            return GetPostingAccount(matchedAccount);
        }

        private static bool TryResolveCounterpartyName(Record record, out string counterpartyName)
        {
            counterpartyName = "";
            var destAccount = record.DestAccount.Trim();
            if (String.IsNullOrWhiteSpace(destAccount))
                return false;

            var parts = destAccount.Split("->", 2, StringSplitOptions.TrimEntries);
            if (parts.Length == 2)
            {
                counterpartyName = record.v < 0 ? parts[1] : parts[0];
                return !String.IsNullOrWhiteSpace(counterpartyName);
            }

            counterpartyName = destAccount;
            return true;
        }

        private void MatchInternalTransferPair(Record left, Record right, string reason)
        {
            if (left.Id == right.Id)
                throw new InvalidOperationException($"Record cannot match itself: {left.Id}");
            if (left.matchedRecordId is not null || right.matchedRecordId is not null)
                return;

            if (left.t != right.t && (left.Reason == "换汇" && right.Reason == "换汇"
                || reason == "FullPreviousStatementRepayment"))
            {
                var debit = left.v < 0 ? left : right;
                var credit = left.v > 0 ? left : right;
                debit.DescCurrency = new Currency(-credit.v, credit.t);
                credit.DescCurrency = null;
            }

            var updateTime = DateTime.Now;
            left.matchedRecordId = right.Id;
            left.matchedRecordReason = reason;
            left.updateTime = updateTime;
            right.matchedRecordId = left.Id;
            right.matchedRecordReason = reason;
            right.updateTime = updateTime;

            db.Updateable(left)
                .UpdateColumns(record => new { record.isInternal, record.matchedRecordId, record.matchedRecordReason, record.updateTime,
                    record._descCurrency_v, record._descCurrency_t })
                .ExecuteCommand();
            db.Updateable(right)
                .UpdateColumns(record => new { record.isInternal, record.matchedRecordId, record.matchedRecordReason, record.updateTime,
                    record._descCurrency_v, record._descCurrency_t })
                .ExecuteCommand();
        }

        private static bool HasOppositeSigns(decimal left, decimal right)
        {
            return left != 0 && right != 0 && Math.Sign(left) == -Math.Sign(right);
        }

        private static string ExtractCurrencyExchangeCode(string source)
        {
            var recordSourceCode = ExtractRecordSourceCode(source);
            if (recordSourceCode.StartsWith("BALANCE-", StringComparison.OrdinalIgnoreCase))
                return recordSourceCode;

            return "";
        }

        private static string ExtractRecordSourceCode(string source)
        {
            var match = Regex.Match(
                source ?? "",
                @"(?:^|;\s*)code=(?<code>[^;]+)",
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            return match.Success ? match.Groups["code"].Value.Trim() : "";
        }

        private static DateTime NormalizeRecordDetailDate(DateTime date)
        {
            if (date.Year < 1900)
                throw new InvalidOperationException($"Invalid record date: {date:O}");
            return date;
        }

        private static string CleanRecordText(string? value)
        {
            return value?.Trim() ?? "";
        }

        private static string LimitRecordText(string text)
        {
            const int maxLength = 1024;
            var normalized = CleanRecordText(text);
            return normalized.Length <= maxLength ? normalized : normalized[..maxLength];
        }

        private static string AppendLimitedRecordText(string current, string append)
        {
            const int maxLength = 1024;
            var normalizedAppend = CleanRecordText(append);
            if (String.IsNullOrWhiteSpace(normalizedAppend))
                return LimitRecordText(current);
            if (normalizedAppend.Length >= maxLength)
                return normalizedAppend[..maxLength];

            var normalizedCurrent = CleanRecordText(current);
            var separator = String.IsNullOrWhiteSpace(normalizedCurrent) ? "" : "; ";
            var availableCurrentLength = maxLength - normalizedAppend.Length - separator.Length;
            if (availableCurrentLength <= 0)
                return normalizedAppend;
            if (normalizedCurrent.Length > availableCurrentLength)
                normalizedCurrent = normalizedCurrent[..availableCurrentLength];

            return $"{normalizedCurrent}{separator}{normalizedAppend}";
        }

        private static string SerializeRecordBackup(Record record, StatementImport statementImport)
        {
            return JsonSerializer.Serialize(
                new RecordBackupPayloadV1(
                    1,
                    record.Id,
                    record._account_Id,
                    record._holding_Id,
                    record.v,
                    record.t,
                    record.date,
                    record.postingDate,
                    record.updateTime,
                    record.DestAccount,
                    record.isInternal,
                    record.Fake,
                    record.matchedRecordId,
                    record.matchedRecordReason,
                    record.isRefundMatched,
                    record.HoldingQuantity,
                    record.expenseAllocationDays,
                    record.expenseAllocationSkipDays,
                    record.Source,
                    record.Reason,
                    record.reasonDetail,
                    record._descCurrency_v,
                    record._descCurrency_t,
                    record._statementImport_Id,
                    statementImport.provider,
                    statementImport.statementKey),
                SnapshotJsonOptions);
        }

        public Account GetAccountByTypeAndId(string? accountType, string id)
        {
            return GetAccountByName(BuildAccountName(accountType, id));
        }

        public Account GetAccountByName(string accountName)
        {
            var account = FindAccountByName(accountName);
            if (account is null)
                throw new InvalidOperationException($"Account not found: {accountName}");

            return account;
        }

        public List<Account> GetAccountsByNamePrefix(string prefix)
        {
            return db.Queryable<Account>()
                .Where(account => account.name.StartsWith(prefix))
                .OrderBy(account => account.Id)
                .ToList();
        }

        public List<Account> GetAllAccounts()
        {
            return db.Queryable<Account>().ToList();
        }

        public AccountInternalId GetAccountInternalIdByDescription(Account account, string description)
        {
            var existingAccount = GetExistingAccountByName(account);
            var matches = db.Queryable<AccountInternalId>()
                .Where(item => item._account_Id == existingAccount.Id && item.desc == description).ToList();
            if (matches.Count != 1 || String.IsNullOrWhiteSpace(matches[0].cardNo))
                throw new InvalidOperationException(
                    $"Account internal id missing or ambiguous: accountId={existingAccount.Id}; description={description}; matches={matches.Count}");
            return matches[0];
        }

        public void EnsureAccountInternalCardNos(IEnumerable<AccountInternalId> internalIds)
        {
            var uniqueInternalIds = new Dictionary<string, AccountInternalId>(StringComparer.OrdinalIgnoreCase);
            foreach (var internalId in internalIds)
            {
                if (internalId.Account is null)
                    throw new InvalidOperationException("Account internal id account is required.");

                var cardNo = NormalizeInternalCardNoForStorage(internalId.cardNo);
                if (String.IsNullOrWhiteSpace(cardNo))
                    continue;

                var key = $"{internalId.Account.name}|{cardNo}|{internalId.currencyType?.ToString() ?? ""}";
                if (!uniqueInternalIds.ContainsKey(key))
                    uniqueInternalIds.Add(key, internalId);
            }

            foreach (var internalId in uniqueInternalIds.Values)
                EnsureAccountInternalCardNo(internalId);
        }

        public void EnsureAccountInternalCardNo(AccountInternalId internalId)
        {
            if (internalId.Account is null)
                throw new InvalidOperationException("Account internal id account is required.");

            var cardNo = NormalizeInternalCardNoForStorage(internalId.cardNo);
            if (String.IsNullOrWhiteSpace(cardNo))
                return;

            var account = GetExistingAccountByName(internalId.Account);
            var existing = db.Queryable<AccountInternalId>()
                .Where(it => it._account_Id == account.Id && it.cardNo == cardNo)
                .First();
            if (existing is not null)
            {
                LogAccountInternalCardNoKnown("already exists", internalId, account, cardNo);
                return;
            }

            internalId.Account = account;
            internalId._account_Id = account.Id;
            internalId.cardNo = cardNo;
            db.Insertable(internalId).ExecuteCommand();
            LogAccountInternalCardNoKnown("stored", internalId, account, cardNo);
        }

        public Account? FindAccountByInternalCardNo(string cardNo, string? accountType = null)
        {
            return FindAccountByExactInternalId(cardNo,
                db.Queryable<Account>().ToList(), db.Queryable<AccountInternalId>().ToList(), accountType);
        }

        internal static (bool IsInternal, Account? Account) ResolveOwnTransferAlias(
            string value, List<Account> accounts, List<AccountInternalId> aliases)
        {
            // 邮箱及姓名必须完整匹配；不能沿用账号的去标点、尾号或包含匹配。
            string Normalize(string text) => Regex.Replace(text.Trim(), @"\s+", " ");
            var token = Normalize(value);
            if (token.Length == 0) return (false, null);
            var matches = aliases.Where(alias => String.Equals(Normalize(alias.cardNo), token,
                StringComparison.OrdinalIgnoreCase)).ToList();
            var accountIds = matches.Where(alias => alias._account_Id.HasValue)
                .Select(alias => alias._account_Id!.Value).ToHashSet();
            var targets = accounts.Where(account => accountIds.Contains(account.Id) && !IsUndeterminedAccount(account)).ToList();
            if (targets.Count > 1) throw new InvalidOperationException("Conflicting internal transfer alias accounts.");
            return (targets.Count == 1 || matches.Any(alias => alias._account_Id is null), targets.SingleOrDefault());
        }

        // 调用方只传明确属于交易对方的标识和机构，不传我方信息或任意备注。
        internal (bool IsInternal, Account? Account) ResolveTransferCounterparty(
            Account? knownAccount, string[] aliases, params string?[] institutions) =>
            ResolveTransferCounterparty(knownAccount, aliases, institutions,
                db.Queryable<Account>().ToList(), db.Queryable<AccountInternalId>().ToList());

        internal static (bool IsInternal, Account? Account) ResolveTransferCounterparty(
            Account? knownAccount, string[] aliases, string?[] institutions,
            List<Account> accounts, List<AccountInternalId> internalIds)
        {
            Account Posting(Account account) => account._primaryAccount_Id is int id
                ? accounts.Single(a => a.Id == id) : account;
            var candidates = new List<Account>();
            if (knownAccount is not null && !IsUndeterminedAccount(knownAccount)) candidates.Add(Posting(knownAccount));
            var isInternal = false;
            foreach (var alias in aliases)
            {
                var match = ResolveOwnTransferAlias(alias, accounts, internalIds);
                isInternal |= match.IsInternal;
                if (match.Account is not null) candidates.Add(Posting(match.Account));
            }
            var matches = candidates.DistinctBy(account => account.Id).ToList();
            if (matches.Count > 1) throw new InvalidOperationException("Conflicting transfer counterparty accounts.");
            var target = ResolveTransferAccountByInstitution(matches.SingleOrDefault(), accounts, institutions);
            return (isInternal || target is not null || IsBrokerageInstitution(institutions), target is null ? null : Posting(target));
        }

        // 只应用于已由模块确认的转账本金；手续费和消费不调用此方法。
        internal static void ApplyTransferCounterparty(Record record, (bool IsInternal, Account? Account) match)
        {
            if (!match.IsInternal || match.Account is not null
                && (match.Account.Id == record._account_Id || match.Account.Id == record.Account?.Id)) return;
            record.isInternal = true;
            if (match.Account is not null && record.DestAccount != match.Account.name)
            {
                if (!String.IsNullOrWhiteSpace(record.DestAccount)) record.Source += $"; counterparty={record.DestAccount}";
                record.DestAccount = match.Account.name;
            }
        }

        private static Account? FindAccountByExactInternalId(string cardNo, List<Account> accounts, List<AccountInternalId> internalIds, string? accountType = null)
        {
            var token = NormalizeInternalCardToken(cardNo);
            if (token.Length == 0) return null;
            var accountIds = internalIds
                .Where(item => NormalizeInternalCardToken(item.cardNo) == token)
                .Select(item => item._account_Id).ToHashSet();
            var matches = accounts.Where(account => !IsUndeterminedAccount(account)
                && (accountType is null || String.Equals(GetAccountType(account.name), accountType, StringComparison.OrdinalIgnoreCase))
                && (accountIds.Contains(account.Id)
                    || NormalizeInternalCardToken(account.name.Split('_', 2).ElementAtOrDefault(1) ?? "") == token))
                .ToList();
            if (matches.Count > 1)
                throw new InvalidOperationException("Ambiguous exact internal account id match.");
            return matches.SingleOrDefault();
        }

        public Account? FindAccountByInternalCardNoText(string? preferredAccountType, string? matchContext, params string?[] texts)
            => FindAccountByInternalCardNoText(preferredAccountType, matchContext, true, texts);

        private static Account? ResolveTransferAccountByInstitution(Account? matchedAccount, List<Account> accounts, string?[] counterpartyNames)
        {
            var types = GetTransferInstitutionTypes(counterpartyNames);
            if (types.Count == 0) return matchedAccount;
            if (types.Count != 1)
                throw new InvalidOperationException("Ambiguous transfer counterparty institution.");
            if (matchedAccount is not null)
            {
                if (!String.Equals(GetAccountType(matchedAccount.name), types[0], StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("Transfer account identifier conflicts with counterparty institution.");
                return matchedAccount;
            }
            var candidates = accounts.Where(account => !IsUndeterminedAccount(account)
                && String.Equals(GetAccountType(account.name), types[0], StringComparison.OrdinalIgnoreCase)).ToList();
            if (candidates.Count > 1 && IsBrokerageInstitution(counterpartyNames))
                return null;
            if (candidates.Count != 1)
                throw new InvalidOperationException($"Transfer institution {types[0]} requires exactly one configured account when no account identifier matches.");
            return candidates[0];
        }

        private static List<string> GetTransferInstitutionTypes(params string?[] counterpartyNames) =>
            TransferInstitutionTypes.Where(type => counterpartyNames.Any(text => !String.IsNullOrWhiteSpace(text)
                && Regex.IsMatch(text.Trim(), type == "IBKR"
                    ? @"^(?:IBKR(?:_[A-Z0-9]+)?|INTERACTIVE\s+BROK(?:ERS)?(?:\s+(?:LLC|LTD\.?|LIMITED))?(?:\s+CASHIERING)?)$"
                    : $@"(?<![A-Za-z0-9]){(type == "FIRSTTRADE" ? "(?:FIRSTTRADE|FIRSTRADE)" : type)}(?![A-Za-z0-9])",
                    RegexOptions.IgnoreCase | RegexOptions.CultureInvariant))).ToList();

        internal static bool IsBrokerageInstitution(params string?[] counterpartyNames) =>
            GetTransferInstitutionTypes(counterpartyNames) is [var type] && type is "IBKR" or "SCHWAB" or "FIRSTTRADE";

        private static bool IsTransferPrincipal(Record record) =>
            record.Reason == "转账"
            && !WiseUtil.IsPendingDebit(record.Source)
            && !(record.Source.StartsWith("WiseApi/", StringComparison.Ordinal) && record.Source.EndsWith("/gross", StringComparison.Ordinal));

        internal static void ApplyAccountTransferRules(Record record, Account account)
        {
            // 仅处理已明确分类的现金转账本金，不用金额正负推断交易类型，也不虚构对方账户。
            if (!IsTransferPrincipal(record) || record.isRefundMatched || record.Fake || IsAcatsTransfer(record)
                || record.HoldingQuantity != 0 || record.Holding is not null && record.Holding.holdingType != HoldingType.Cash)
                return;
            // 指定账户的入金和所有投资账户的出金均来自或流向本人其他账户。
            if (account.incomingTransfersAreInternal && record.v > 0
                || account.usage == AccountUsage.Investment && record.v < 0)
                record.isInternal = true;
        }

        public Account? FindAccountByInternalCardNoText(string? preferredAccountType, string? matchContext, bool logDetails, params string?[] texts)
        {
            var usefulTexts = texts
                .Where(text => !String.IsNullOrWhiteSpace(text))
                .Select(text => text!)
                .ToList();
            if (usefulTexts.Count == 0)
                return null;

            var accounts = db.Queryable<Account>()
                .ToList()
                .ToDictionary(account => account.Id);
            var accountTypes = accounts.Values
                .Select(account => GetAccountType(account.name))
                .Where(type => !String.IsNullOrWhiteSpace(type))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
            var explicitTypes = ExtractAccountTypesFromTexts(usefulTexts, accountTypes);
            var matches = db.Queryable<AccountInternalId>()
                .ToList()
                .Where(internalId => internalId._account_Id.HasValue && accounts.ContainsKey(internalId._account_Id.Value))
                .Select(internalId => new
                {
                    InternalId = internalId,
                    Account = accounts[internalId._account_Id!.Value],
                    AccountType = GetAccountType(accounts[internalId._account_Id.Value].name),
                    Match = FindInternalCardNoMatch(internalId.cardNo, usefulTexts)
                })
                .Where(item => item.Match is not null)
                .Select(item => new InternalCardNoCandidate(item.InternalId, item.Account, item.AccountType, item.Match!))
                .ToList();
            if (matches.Count == 0)
                return null;

            var typedMatches = matches;
            if (explicitTypes.Count > 0)
                typedMatches = matches
                    .Where(item => explicitTypes.Contains(item.AccountType, StringComparer.OrdinalIgnoreCase))
                    .ToList();
            else if (!String.IsNullOrWhiteSpace(preferredAccountType))
            {
                var preferredMatches = matches
                    .Where(item => String.Equals(item.AccountType, preferredAccountType, StringComparison.OrdinalIgnoreCase))
                    .ToList();
                if (preferredMatches.Count > 0)
                    typedMatches = preferredMatches;
            }

            var prioritizedMatches = PreferKnownAccountMatches(typedMatches);
            var matchedAccounts = prioritizedMatches
                .Select(item => item.Account)
                .GroupBy(account => account.Id)
                .Select(group => group.First())
                .ToList();
            if (matchedAccounts.Count > 1)
            {
                if (!logDetails) throw new InvalidOperationException("Ambiguous internal account id match.");
                throw new InvalidOperationException(
                    $"Ambiguous internal account id match: {String.Join(", ", matchedAccounts.Select(account => account.name))}; text={String.Join(" / ", usefulTexts)}");
            }

            if (matchedAccounts.Count == 1 && logDetails)
                LogInternalCardNoMatch(matchContext, prioritizedMatches.First(), usefulTexts);

            return matchedAccounts.FirstOrDefault();
        }

        public Currency GetAccountBalance(Account account, CurrencyType currencyType)
        {
            return TryGetAccountBalance(account, currencyType, out var balance)
                ? balance
                : new Currency(0, currencyType);
        }

        public List<AccountBalance> GetCurrentAccountBalances(Account account)
        {
            account = GetPostingAccount(account);
            return db.Queryable<AccountBalance>()
                .Where(balance => balance._account_Id == account.Id)
                .ToList();
        }

        public List<Holding> GetCurrentAccountHoldings(Account account)
        {
            account = GetPostingAccount(account);
            return db.Queryable<Holding>()
                .Where(holding => holding._account_Id == account.Id)
                .ToList();
        }

        public bool TryGetAccountBalance(Account account, CurrencyType currencyType, out Currency balance)
        {
            account = GetPostingAccount(account);
            var code = currencyType.ToString();
            var holding = db.Queryable<Holding>()
                .Where(it => it._account_Id == account.Id
                    && it.code == code
                    && it.holdingType == HoldingType.Cash)
                .First();
            if (holding is null)
            {
                balance = new Currency(0, currencyType);
                return false;
            }

            if (holding.currentPrice.t != currencyType)
            {
                throw new InvalidOperationException(
                    $"Cash holding currency mismatch: account={account.name}, code={holding.code}, priceCurrency={holding.currentPrice.t}, requested={currencyType}");
            }

            if (holding.currentPrice.v == 0
                && !db.Queryable<Record>().Where(it => it._account_Id == account.Id && it.t == currencyType).Any())
            {
                balance = new Currency(0, currencyType);
                return false;
            }

            balance = new Currency(holding.currentPrice.v, currencyType);
            return true;
        }

        private Account? FindAccountByName(string accountName)
        {
            return db.Queryable<Account>()
                .Where(it => it.name == accountName)
                .First();
        }

        public static string BuildAccountName(string? accountType, string id)
        {
            var parts = new[] { accountType, id }
                .Where(part => !String.IsNullOrWhiteSpace(part))
                .Select(part => part!.Trim());
            return String.Join("_", parts);
        }

        private Account GetExistingAccountByName(Account account)
        {
            var existing = GetAccountByName(account.name);
            account.Id = existing.Id;
            return existing;
        }

        public Account GetPostingAccount(Account account)
        {
            var current = GetExistingAccountByName(account);
            if (current._primaryAccount_Id is null)
                return current;

            if (current._primaryAccount_Id.Value == current.Id)
                throw new InvalidOperationException($"Invalid account primary relation: {current.name} points to itself");

            var primary = db.Queryable<Account>()
                .Where(it => it.Id == current._primaryAccount_Id.Value)
                .First();
            if (primary is null)
                throw new InvalidOperationException($"Invalid account primary relation: {current.name} points to missing account {current._primaryAccount_Id.Value}");
            if (primary._primaryAccount_Id is not null)
                throw new InvalidOperationException($"Invalid account primary relation: primary account {primary.name} is also a supplementary account");

            return primary;
        }

        private int InsertStatementImport(StatementImportProvider provider, DateTime time, string statementKey)
        {
            return db.Insertable(new StatementImport
            {
                provider = provider,
                time = NormalizeStatementImportTime(time),
                statementKey = statementKey
            }).ExecuteReturnIdentity();
        }

        private static void ValidateRecordReason(string? reason)
        {
            if (reason is null || !AllowedRecordReasons.Contains(reason))
                throw new InvalidOperationException($"Unsupported record Reason: '{reason ?? "<null>"}'.");
        }

        private void SaveRecordsCore(List<Record> recordList, int statementImportId)
        {
            if (statementImportId <= 0)
                throw new InvalidOperationException("Record statement import is required.");

            foreach (var record in recordList)
            {
                ValidateRecordReason(record.Reason);
                if (record.Account is null)
                    throw new InvalidOperationException("Record account is required.");

                var account = GetPostingAccount(record.Account);
                record.Account = account;
                record._account_Id = account.Id;
                // Only newly inserted transfer principal is eligible, never fees or unsplit gross amounts.
                var counterparty = Regex.Split(record.DestAccount.Split(';', 2)[0], @"\bRef\s*:",
                    RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)[0];
                if (IsTransferPrincipal(record) && GetTransferInstitutionTypes(counterparty).Count > 0)
                {
                    var exact = FindAccountByName(record.DestAccount) ?? FindAccountByInternalCardNoText(
                        null, "transfer counterparty", false, counterparty);
                    // 不会向别人的券商账户转账：三家券商相关本金均为内部交易。
                    // 机构有多个账户时保留原描述，由后续匹配确定具体账户。
                    ApplyTransferCounterparty(record, ResolveTransferCounterparty(exact, [], counterparty));
                }
                ResolveRecordHolding(record, account);
                if (record._holding_Id <= 0)
                    throw new InvalidOperationException("Record holding is required.");
                record._statementImport_Id = statementImportId;
            }

            var paired = recordList.Where(record => record.MatchedRecord is not null).ToList();
            if (paired.Count == 0)
            {
                if (recordList.Count > 0)
                    db.Insertable(recordList).ExecuteCommand();
                return;
            }

            // Modules retain the known counterpart object; only database IDs remain to be filled in.
            var ids = db.Insertable(recordList).ExecuteReturnPkList<int>();
            for (var i = 0; i < recordList.Count; i++)
                recordList[i].Id = ids[i];
            foreach (var record in paired)
                MatchInternalTransferPair(record, record.MatchedRecord!,
                    record.MatchedRecord!.Account is { } target && IsPhysicalCashAccount(target) ? "PhysicalCashTransfer" : "SameTradeSource");
        }

        private void ResolveRecordHolding(Record record, Account account)
        {
            if (record.Holding is null)
            {
                record._holding_Id = EnsureCashHolding(account, record.t).Id;
                return;
            }

            var holding = record.Holding;
            NormalizeHolding(holding);
            var holdingAccount = holding.Account is null ? account : GetPostingAccount(holding.Account);
            if (holdingAccount.Id != account.Id)
            {
                throw new InvalidOperationException(
                    $"Record holding account mismatch: recordAccount={account.name}, holdingAccount={holdingAccount.name}, holding={holding.code}/{holding.holdingType}");
            }

            var existing = db.Queryable<Holding>()
                .Where(it => it._account_Id == account.Id
                    && it.code == holding.code
                    && it.holdingType == holding.holdingType)
                .First();
            if (existing is null)
            {
                holding.Account = account;
                holding._account_Id = account.Id;
                holding.quantity = Holding.IsSingleValueAsset(holding.holdingType) ? 1 : 0;
                holding.currentPrice = new Currency(0, record.t);
                holding.Id = db.Insertable(holding).ExecuteReturnIdentity();
                existing = holding;
                ValidateAccountBalancesFromHoldings(account);
            }

            ValidateRecordHolding(record, account, existing);
            record._holding_Id = existing.Id;
        }

        private void ValidateRecordHolding(Record record, Account account)
        {
            var holding = db.Queryable<Holding>()
                .Where(it => it.Id == record._holding_Id)
                .First();
            if (holding is null)
                throw new InvalidOperationException($"Record holding not found: {record._holding_Id}");

            ValidateRecordHolding(record, account, holding);
        }

        private static void ValidateRecordHolding(Record record, Account account, Holding holding)
        {
            if (holding._account_Id != account.Id)
            {
                throw new InvalidOperationException(
                    $"Record holding account mismatch: recordAccount={account.name}, holding={holding.code}/{holding.holdingType}");
            }

            if (record.t != holding.currentPrice.t)
            {
                throw new InvalidOperationException(
                    $"Record holding currency mismatch: account={account.name}, holding={holding.code}/{holding.holdingType}/{holding.currentPrice.t}, record={record.t}");
            }
        }

        private void ValidateRelativeBalanceRecords(StatementImportProvider provider, List<Record> recordList)
        {
            foreach (var record in recordList)
            {
                if (record.Account is null)
                    throw new InvalidOperationException("Record account is required.");

                var account = GetPostingAccount(record.Account);
                if (!account.relativeBalance)
                {
                    throw new InvalidOperationException(
                        $"Statement import without external balances is only allowed for relative-balance accounts: provider={provider}, account={account.name}");
                }
            }
        }

        private void ApplyAutomaticExpenseAllocationForStatements(IEnumerable<int> statementImportIds)
        {
            var statementImportIdList = statementImportIds.Where(id => id > 0).Distinct().ToList();
            if (statementImportIdList.Count == 0)
                return;

            var importsById = db.Queryable<StatementImport>()
                .Where(import => statementImportIdList.Contains(import.Id))
                .ToList()
                .ToDictionary(import => import.Id);
            if (importsById.Count == 0)
                return;

            var records = db.Queryable<Record>()
                .Where(record => statementImportIdList.Contains(record._statementImport_Id))
                .ToList();
            if (records.Count == 0)
                return;

            ApplyAutomaticExpenseAllocationForRecordsCore(records, importsById);
        }

        private void ApplyAutomaticExpenseAllocationForRecords(IEnumerable<int> recordIds)
        {
            var recordIdList = recordIds.Where(id => id > 0).Distinct().ToList();
            if (recordIdList.Count == 0)
                return;

            var records = db.Queryable<Record>()
                .Where(record => recordIdList.Contains(record.Id))
                .ToList();
            if (records.Count == 0)
                return;

            var statementImportIds = records
                .Select(record => record._statementImport_Id)
                .Distinct()
                .ToList();
            var importsById = db.Queryable<StatementImport>()
                .Where(import => statementImportIds.Contains(import.Id))
                .ToList()
                .ToDictionary(import => import.Id);

            ApplyAutomaticExpenseAllocationForRecordsCore(records, importsById);
        }

        private void ApplyAutomaticExpenseAllocationForRecordsCore(
            List<Record> records,
            Dictionary<int, StatementImport> importsById)
        {
            var accountIds = records.Select(record => record._account_Id).Distinct().ToList();
            var accountsById = db.Queryable<Account>()
                .Where(account => accountIds.Contains(account.Id))
                .ToList()
                .ToDictionary(account => account.Id);

            var recordsToUpdate = new List<Record>();
            foreach (var record in records)
            {
                if (!importsById.TryGetValue(record._statementImport_Id, out var statementImport))
                    throw new InvalidOperationException($"Record statement import not found: {record._statementImport_Id}");
                if (!accountsById.TryGetValue(record._account_Id, out var account))
                    throw new InvalidOperationException($"Record account not found: {record._account_Id}");

                var allocation = TryGetAutomaticExpenseAllocation(statementImport.provider, record);
                if (!allocation.HasValue)
                    continue;
                if (record.expenseAllocationDays.HasValue || record.expenseAllocationSkipDays.HasValue)
                    continue;

                var expenseAllocationDays = NormalizeExpenseAllocationDays(allocation.Value.Days);
                var expenseAllocationSkipDays = NormalizeExpenseAllocationSkipDays(allocation.Value.SkipDays);
                if (!expenseAllocationDays.HasValue)
                    continue;

                ValidateRecordExpenseAllocation(
                    record.Id,
                    expenseAllocationDays,
                    expenseAllocationSkipDays,
                    account.usage,
                    record.isInternal,
                    record.matchedRecordId,
                    record.isRefundMatched,
                    record.v,
                    record.Fake);

                record.expenseAllocationDays = expenseAllocationDays;
                record.expenseAllocationSkipDays = expenseAllocationSkipDays;
                record.allocatedExpenseCacheDirty = true;
                recordsToUpdate.Add(record);
            }

            if (recordsToUpdate.Count == 0)
                return;

            db.Updateable(recordsToUpdate)
                .UpdateColumns(record => new { record.expenseAllocationDays, record.expenseAllocationSkipDays, record.allocatedExpenseCacheDirty })
                .ExecuteCommand();
        }

        private static ExpenseAllocationSetting? TryGetAutomaticExpenseAllocation(StatementImportProvider provider, Record record)
        {
            if (String.Equals(record.Reason, "水电网", StringComparison.Ordinal))
                return GetPreviousMonthExpenseAllocation(record);

            return null;
        }

        private static ExpenseAllocationSetting GetPreviousMonthExpenseAllocation(Record record)
        {
            var recordDate = record.date.Date;
            var thisMonthStart = new DateTime(recordDate.Year, recordDate.Month, 1);
            var previousMonthStart = thisMonthStart.AddMonths(-1);
            return new ExpenseAllocationSetting(
                (previousMonthStart - recordDate).Days,
                (thisMonthStart - recordDate).Days);
        }

        private readonly record struct ExpenseAllocationSetting(int Days, int? SkipDays);

        private bool ShouldValidateBeginningAccountBalances(StatementImportProvider provider)
        {
            return db.Queryable<StatementImport>()
                .Where(it => it.provider == provider)
                .Count() > 1;
        }

        private void ValidateBeginningAccountBalances(
            StatementImportProvider provider,
            List<AccountBalance> beginningAccountBalances,
            bool shouldValidate,
            List<Record>? beginningAdjustmentRecords = null)
        {
            if (!shouldValidate || beginningAccountBalances.Count == 0)
                return;

            var beginningAdjustments = SumRecordAmountsByAccountAndCurrency(beginningAdjustmentRecords ?? []);
            foreach (var beginningAccountBalance in beginningAccountBalances)
            {
                if (beginningAccountBalance.Account is null)
                    throw new InvalidOperationException("Beginning account balance account is required.");

                var account = GetPostingAccount(beginningAccountBalance.Account);
                var key = (account.Id, beginningAccountBalance.t);
                var adjustment = beginningAdjustments.TryGetValue(key, out var adjustmentValue) ? adjustmentValue : 0;
                var existing = db.Queryable<AccountBalance>()
                    .Where(it => it._account_Id == account.Id && it.t == beginningAccountBalance.t)
                    .First();
                if (existing is null)
                {
                    if (adjustment == beginningAccountBalance.v)
                        continue;
                    if (beginningAccountBalance.v == 0 || !HasAccountCurrencyHistory(account.Id, beginningAccountBalance.t))
                        continue;

                    throw new InvalidOperationException(
                        $"Missing current account balance for {provider}: {account.name}/{beginningAccountBalance.t}");
                }

                var adjustedExisting = existing.v + adjustment;
                if (adjustedExisting != beginningAccountBalance.v)
                {
                    throw new InvalidOperationException(
                        $"Beginning account balance mismatch for {provider}: {account.name}/{beginningAccountBalance.t}, current={existing.v}, adjustment={adjustment}, adjusted={adjustedExisting}, beginning={beginningAccountBalance.v}");
                }
            }
        }

        private bool HasAccountCurrencyHistory(int accountId, CurrencyType currencyType)
        {
            return db.Queryable<AccountBalance>()
                    .Where(it => it._account_Id == accountId && it.t == currencyType)
                    .Any()
                || db.Queryable<Record>()
                    .Where(it => it._account_Id == accountId && it.t == currencyType)
                    .Any();
        }

        private void ValidateRecordBalanceChanges(
            StatementImportProvider provider,
            List<Record> records,
            List<AccountBalance> beginningAccountBalances,
            List<AccountBalance> endingAccountBalances)
        {
            if (beginningAccountBalances.Count == 0 || endingAccountBalances.Count == 0)
                throw new InvalidOperationException($"Record balance validation requires beginning and ending account balances for {provider}.");

            var beginningBalances = BuildAccountBalanceMap(beginningAccountBalances, "Beginning account balance");
            var endingBalances = BuildAccountBalanceMap(endingAccountBalances, "Ending account balance");
            var recordChanges = SumRecordAmountsByAccountAndCurrency(records);
            var keys = beginningBalances.Keys
                .Union(endingBalances.Keys)
                .Union(recordChanges.Keys)
                .ToList();

            foreach (var key in keys)
            {
                var beginning = beginningBalances.TryGetValue(key, out var beginningValue) ? beginningValue : 0;
                var ending = endingBalances.TryGetValue(key, out var endingValue) ? endingValue : 0;
                var change = recordChanges.TryGetValue(key, out var changeValue) ? changeValue : 0;
                var expectedEnding = beginning + change;
                if (expectedEnding != ending)
                {
                    throw new InvalidOperationException(
                        $"Record balance mismatch for {provider}: accountId={key.AccountId}, currency={key.Currency}, beginning={beginning}, records={change}, ending={ending}");
                }
            }
        }

        private void ValidateCurrentAccountBalancesRolledBackTo(
            StatementImportProvider provider,
            List<AccountBalance> expectedBalances,
            DateTime date)
        {
            if (expectedBalances.Count == 0)
                throw new InvalidOperationException($"Backfilled account balance validation requires ending account balances for {provider}.");

            var targetEnd = date.Date.AddDays(1);
            var balances = db.Queryable<AccountBalance>()
                .ToList()
                .GroupBy(balance => (balance._account_Id, balance.t))
                .ToDictionary(group => group.Key, group => group.Sum(balance => balance.v));
            var futureRecords = db.Queryable<Record>()
                .ToList()
                .Where(record => GetHistoricalBalanceRecordDate(
                    record,
                    HistoricalBalanceDateBasis.PostingDate) >= targetEnd)
                .ToList();
            foreach (var record in futureRecords)
            {
                var key = (record._account_Id, record.t);
                balances[key] = balances.TryGetValue(key, out var current)
                    ? current - record.v
                    : -record.v;
            }

            var expected = BuildAccountBalanceMap(expectedBalances, "Backfilled ending account balance");
            var accountIds = expected.Keys.Select(key => key.AccountId).Distinct().ToList();
            var accountsById = db.Queryable<Account>()
                .Where(account => accountIds.Contains(account.Id))
                .ToList()
                .ToDictionary(account => account.Id);
            foreach (var item in expected)
            {
                var actual = balances.TryGetValue(item.Key, out var actualValue) ? actualValue : 0;
                if (actual != item.Value)
                {
                    var accountName = accountsById.TryGetValue(item.Key.AccountId, out var account)
                        ? account.name
                        : item.Key.AccountId.ToString(CultureInfo.InvariantCulture);
                    throw new InvalidOperationException(
                        $"Backfilled ending balance mismatch for {provider}: {accountName}/{item.Key.Currency}, rolledBackAt={date:yyyy-MM-dd}, currentRolledBack={actual}, ending={item.Value}");
                }
            }
        }

        public Dictionary<(int AccountId, CurrencyType Currency), decimal> SumRecordAmountsByAccountAndCurrency(IEnumerable<Record> records)
        {
            var sums = new Dictionary<(int AccountId, CurrencyType Currency), decimal>();
            foreach (var record in records)
            {
                if (record.Account is null)
                    throw new InvalidOperationException("Record account is required.");

                var account = GetPostingAccount(record.Account);
                var key = (account.Id, record.t);
                sums[key] = sums.TryGetValue(key, out var current)
                    ? current + record.v
                    : record.v;
            }

            return sums.ToDictionary(item => item.Key, item => item.Value);
        }

        private Dictionary<(int AccountId, CurrencyType Currency), decimal> BuildAccountBalanceMap(
            List<AccountBalance> accountBalances,
            string context)
        {
            var balances = new Dictionary<(int AccountId, CurrencyType Currency), decimal>();
            foreach (var accountBalance in accountBalances)
            {
                if (accountBalance.Account is null)
                    throw new InvalidOperationException($"{context} account is required.");

                var account = GetPostingAccount(accountBalance.Account);
                balances[(account.Id, accountBalance.t)] = accountBalance.v;
            }

            return balances;
        }

        private List<AccountBalance> GetAccountBalancesForAccount(List<AccountBalance> accountBalances, Account account)
        {
            var postingAccount = GetPostingAccount(account);
            return accountBalances
                .Where(accountBalance =>
                {
                    if (accountBalance.Account is null)
                        throw new InvalidOperationException("Account balance account is required.");

                    return GetPostingAccount(accountBalance.Account).Id == postingAccount.Id;
                })
                .ToList();
        }

        private void SaveCashHoldingsFromAccountBalances(List<AccountBalance> accountBalances, Account? explicitHoldingAccount)
        {
            if (accountBalances.Count == 0)
                return;

            var explicitHoldingAccountId = explicitHoldingAccount is null ? (int?)null : GetPostingAccount(explicitHoldingAccount).Id;
            var normalizedBalances = accountBalances
                .Select(accountBalance =>
                {
                    if (accountBalance.Account is null)
                        throw new InvalidOperationException("Account balance account is required.");

                    var account = GetPostingAccount(accountBalance.Account);
                    return new { Account = account, Balance = accountBalance };
                })
                .Where(item => item.Account.Id != explicitHoldingAccountId)
                .ToList();
            foreach (var group in normalizedBalances.GroupBy(item => item.Account.Id))
            {
                var account = group.First().Account;
                var balances = group.Select(item => item.Balance).ToList();
                var cashHoldings = group
                    .Select(item => CreateCashHoldingFromAccountBalance(item.Balance))
                    .ToList();
                SaveAccountHoldingsCore(account, cashHoldings, balances);
            }
        }

        private Holding CreateCashHoldingFromAccountBalance(AccountBalance accountBalance)
        {
            if (accountBalance.Account is null)
                throw new InvalidOperationException("Account balance account is required.");

            var account = GetPostingAccount(accountBalance.Account);
            return new Holding(accountBalance.t.ToString(), HoldingType.Cash)
            {
                Account = account,
                desc = $"{accountBalance.t} cash balance",
                displayText = accountBalance.t.ToString(),
                currentPrice = new Currency(accountBalance.v, accountBalance.t)
            };
        }

        private Holding EnsureCashHolding(Account account, CurrencyType currency)
        {
            account = GetPostingAccount(account);
            var code = currency.ToString();
            var existing = db.Queryable<Holding>()
                .Where(holding => holding._account_Id == account.Id
                    && holding.code == code
                    && holding.holdingType == HoldingType.Cash)
                .First();
            if (existing is not null)
                return existing;

            var holding = new Holding(code, HoldingType.Cash)
            {
                Account = account,
                _account_Id = account.Id,
                desc = $"{currency} cash balance",
                displayText = code,
                currentPrice = new Currency(0, currency)
            };
            holding.Id = db.Insertable(holding).ExecuteReturnIdentity();
            ValidateAccountBalancesFromHoldings(account);
            return holding;
        }

        private void ApplyRecordDeltasToHoldings(IEnumerable<Record> records)
        {
            var affectedAccountIds = new HashSet<int>();
            foreach (var record in records)
            {
                ApplyRecordDeltaToHolding(record, 1);
                affectedAccountIds.Add(record._account_Id);
            }

            foreach (var accountId in affectedAccountIds)
                ValidateAccountBalancesFromHoldings(accountId);
        }

        private void ApplyRecordDeltaToHolding(Record record, int direction)
        {
            if (record._holding_Id <= 0)
                throw new InvalidOperationException("Record holding is required.");

            var holding = db.Queryable<Holding>()
                .Where(it => it.Id == record._holding_Id)
                .First();
            if (holding is null)
                throw new InvalidOperationException($"Record holding not found: {record._holding_Id}");
            if (holding._account_Id != record._account_Id)
                throw new InvalidOperationException($"Record holding account mismatch: record={record.Id}, holding={holding.Id}");
            if (holding.currentPrice.t != record.t)
                throw new InvalidOperationException($"Record holding currency mismatch: record={record.Id}, holding={holding.code}/{holding.holdingType}");

            var oldQuantity = holding.quantity;
            var oldTotal = holding.totalPrice.v;
            var newQuantity = oldQuantity + direction * record.HoldingQuantity;
            var newTotal = oldTotal + direction * record.v;
            if (Holding.IsSingleValueAsset(holding.holdingType))
            {
                holding.quantity = 1;
                holding.currentPrice = new Currency(newTotal, record.t);
            }
            else
            {
                holding.quantity = newQuantity;
                holding.currentPrice = new Currency(newQuantity == 0 ? 0 : newTotal / newQuantity, record.t);
            }

            db.Updateable(holding).ExecuteCommand();
            ValidateAccountBalancesFromHoldings(holding._account_Id);
        }

        private void ValidateAccountBalancesFromHoldings(Account account)
        {
            ValidateAccountBalancesFromHoldings(GetPostingAccount(account).Id);
        }

        private void ValidateAccountBalancesFromHoldings(int accountId)
        {
            var holdingSums = db.Queryable<Holding>()
                .Where(holding => holding._account_Id == accountId)
                .ToList()
                .GroupBy(holding => holding.currentPrice.t)
                .ToDictionary(group => group.Key, group => NormalizeBalanceAmount(group.Key, group.Sum(holding => holding.totalPrice.v)));
            var balanceSums = db.Queryable<AccountBalance>()
                .Where(balance => balance._account_Id == accountId)
                .ToList()
                .GroupBy(balance => balance.t)
                .ToDictionary(group => group.Key, group => NormalizeBalanceAmount(group.Key, group.Sum(balance => balance.v)));

            foreach (var currency in holdingSums.Keys.Union(balanceSums.Keys))
            {
                var holdingTotal = holdingSums.TryGetValue(currency, out var holdingValue) ? holdingValue : 0;
                var balanceTotal = balanceSums.TryGetValue(currency, out var balanceValue) ? balanceValue : 0;
                if (holdingTotal != balanceTotal)
                {
                    throw new InvalidOperationException(
                        $"Account balance view mismatch: accountId={accountId}, currency={currency}, holdings={holdingTotal}, balances={balanceTotal}");
                }
            }
        }

        private static decimal NormalizeBalanceAmount(CurrencyType currency, decimal amount)
        {
            return Currency.RoundMoney(amount);
        }

        private void ValidateAllAccountBalancesFromHoldings()
        {
            var accountIds = db.Queryable<Holding>()
                .ToList()
                .Select(holding => holding._account_Id)
                .Concat(db.Queryable<AccountBalance>().ToList().Select(balance => balance._account_Id))
                .Distinct()
                .ToList();
            foreach (var accountId in accountIds)
                ValidateAccountBalancesFromHoldings(accountId);
        }

        public void SaveAccountHoldings(Account account, IEnumerable<Holding> holdings)
        {
            var holdingList = holdings.ToList();
            ExecuteLockedTransaction(() =>
            {
                SaveAccountHoldingsCore(account, holdingList);
            });
        }

        public Snapshot CreateDailySnapshot()
        {
            return CreateDailySnapshot(DateTime.Today);
        }

        public Snapshot CreateDailySnapshot(DateTime snapshotDate)
        {
            return CreateSnapshot(
                DateTime.Now,
                SnapshotSource.AutoDaily,
                null,
                revision => BuildDailySnapshotKey(snapshotDate, revision));
        }

        public Snapshot CreateSnapshot(DateTime time, SnapshotSource source = SnapshotSource.Manual, string? snapshotKey = null)
        {
            return CreateSnapshot(
                time,
                source,
                snapshotKey,
                revision => BuildSnapshotKey(source, time, revision));
        }

        private Snapshot CreateSnapshot(
            DateTime time,
            SnapshotSource source,
            string? snapshotKey,
            Func<int, string> defaultKeyBuilder)
        {
            return ExecuteLockedTransaction(() =>
            {
                var revision = GetCurrentStatementImportRevision();
                var key = String.IsNullOrWhiteSpace(snapshotKey)
                    ? defaultKeyBuilder(revision)
                    : snapshotKey.Trim();
                var existing = db.Queryable<Snapshot>()
                    .Where(snapshot => snapshot.source == source && snapshot.snapshotKey == key)
                    .First();
                if (existing is not null)
                    return existing;

                var snapshot = new Snapshot
                {
                    source = source,
                    time = time,
                    schemaVersion = CurrentSnapshotSchemaVersion,
                    maxStatementImportId = revision,
                    effectiveDate = time.Date,
                    snapshotKey = key,
                    createdAt = DateTime.Now
                };
                snapshot.Id = db.Insertable(snapshot).ExecuteReturnIdentity();

                var accounts = db.Queryable<Account>()
                    .ToList()
                    .ToDictionary(account => account.Id);
                var items = new List<SnapshotItem>();

                foreach (var balance in db.Queryable<AccountBalance>().ToList())
                {
                    if (!accounts.TryGetValue(balance._account_Id, out var account))
                        throw new InvalidOperationException($"Snapshot account balance points to missing account: {balance._account_Id}");

                    var payload = new SnapshotAccountBalancePayloadV1(
                        account.Id,
                        account.name,
                        balance.t.ToString(),
                        balance.v);
                    items.Add(new SnapshotItem
                    {
                        Snapshot = snapshot,
                        Account = account,
                        itemType = SnapshotItemType.AccountBalance,
                        stableKey = BuildSnapshotBalanceStableKey(account.name, balance.t),
                        accountName = account.name,
                        currencyType = balance.t,
                        amount = balance.v,
                        payloadJson = JsonSerializer.Serialize(payload, SnapshotJsonOptions),
                        _snapshot_Id = snapshot.Id,
                        _account_Id = account.Id
                    });
                }

                foreach (var holding in db.Queryable<Holding>().ToList())
                {
                    if (!accounts.TryGetValue(holding._account_Id, out var account))
                        throw new InvalidOperationException($"Snapshot holding points to missing account: {holding._account_Id}");

                    var totalPrice = holding.totalPrice;
                    var payload = new SnapshotHoldingPayloadV1(
                        holding.Id,
                        account.Id,
                        account.name,
                        holding.code,
                        holding.holdingType.ToString(),
                        holding.quantity,
                        holding.currentPrice.v,
                        holding.currentPrice.t.ToString(),
                        totalPrice.v,
                        totalPrice.t.ToString(),
                        holding.displayText,
                        holding.desc);
                    items.Add(new SnapshotItem
                    {
                        Snapshot = snapshot,
                        Account = account,
                        itemType = SnapshotItemType.Holding,
                        stableKey = BuildSnapshotHoldingStableKey(account.name, holding.code, holding.holdingType),
                        accountName = account.name,
                        currencyType = totalPrice.t,
                        amount = totalPrice.v,
                        payloadJson = JsonSerializer.Serialize(payload, SnapshotJsonOptions),
                        _snapshot_Id = snapshot.Id,
                        _account_Id = account.Id
                    });
                }

                if (items.Count > 0)
                    db.Insertable(items).ExecuteCommand();

                return snapshot;
            });
        }

        private int GetCurrentStatementImportRevision()
        {
            return db.Queryable<StatementImport>()
                .OrderByDescending(import => import.Id)
                .First()
                ?.Id ?? 0;
        }

        public SnapshotData? GetDailySnapshot(DateTime date)
        {
            var keyPrefix = BuildDailySnapshotKey(date);
            var snapshot = db.Queryable<Snapshot>()
                .Where(it => it.source == SnapshotSource.AutoDaily)
                .OrderByDescending(it => it.maxStatementImportId)
                .ToList()
                .FirstOrDefault(it => it.snapshotKey == keyPrefix
                    || it.snapshotKey.StartsWith($"{keyPrefix}-r", StringComparison.Ordinal));
            return snapshot is null ? null : ReadSnapshotData(snapshot);
        }

        public SnapshotData? GetLatestSnapshotAtOrBefore(DateTime time)
        {
            var snapshot = db.Queryable<Snapshot>()
                .Where(it => it.time <= time)
                .OrderByDescending(it => it.time)
                .First();
            return snapshot is null ? null : ReadSnapshotData(snapshot);
        }

        public SnapshotData GetSnapshot(int snapshotId)
        {
            var snapshot = db.Queryable<Snapshot>()
                .Where(it => it.Id == snapshotId)
                .First();
            if (snapshot is null)
                throw new InvalidOperationException($"Snapshot not found: {snapshotId}");

            return ReadSnapshotData(snapshot);
        }

        private SnapshotData ReadSnapshotData(Snapshot snapshot)
        {
            if (snapshot.schemaVersion != CurrentSnapshotSchemaVersion)
                throw new NotSupportedException($"Unsupported snapshot schema version: {snapshot.schemaVersion}");

            var items = db.Queryable<SnapshotItem>()
                .Where(item => item._snapshot_Id == snapshot.Id)
                .ToList();
            var balances = items
                .Where(item => item.itemType == SnapshotItemType.AccountBalance)
                .Select(ParseSnapshotAccountBalanceV1)
                .ToList();
            var holdings = items
                .Where(item => item.itemType == SnapshotItemType.Holding)
                .Select(ParseSnapshotHoldingV1)
                .ToList();
            return new SnapshotData(snapshot, balances, holdings);
        }

        private static SnapshotAccountBalanceData ParseSnapshotAccountBalanceV1(SnapshotItem item)
        {
            var payload = DeserializeSnapshotPayload<SnapshotAccountBalancePayloadV1>(item);
            return new SnapshotAccountBalanceData(
                payload.AccountId,
                payload.AccountName,
                ParseEnum<CurrencyType>(payload.CurrencyType),
                payload.Amount);
        }

        private static SnapshotHoldingData ParseSnapshotHoldingV1(SnapshotItem item)
        {
            var payload = DeserializeSnapshotPayload<SnapshotHoldingPayloadV1>(item);
            return new SnapshotHoldingData(
                payload.HoldingId,
                payload.AccountId,
                payload.AccountName,
                payload.Code,
                ParseEnum<HoldingType>(payload.HoldingType),
                payload.Quantity,
                new Currency(payload.PriceAmount, ParseEnum<CurrencyType>(payload.PriceCurrencyType)),
                new Currency(payload.TotalAmount, ParseEnum<CurrencyType>(payload.TotalCurrencyType)),
                payload.DisplayText,
                payload.Description);
        }

        private static T DeserializeSnapshotPayload<T>(SnapshotItem item)
        {
            var payload = JsonSerializer.Deserialize<T>(item.payloadJson, SnapshotJsonOptions);
            if (payload is null)
                throw new InvalidOperationException($"Invalid snapshot payload: {item.Id}");

            return payload;
        }

        private static T ParseEnum<T>(string value) where T : struct, Enum
        {
            if (Enum.TryParse<T>(value, out var parsed))
                return parsed;

            throw new InvalidOperationException($"Invalid snapshot enum value: {typeof(T).Name}.{value}");
        }

        private static string BuildSnapshotKey(SnapshotSource source, DateTime time, int revision)
        {
            return source == SnapshotSource.AutoDaily
                ? BuildDailySnapshotKey(time, revision)
                : time.ToString("O", CultureInfo.InvariantCulture);
        }

        private static string BuildDailySnapshotKey(DateTime date)
        {
            return date.Date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        }

        private static string BuildDailySnapshotKey(DateTime date, int revision)
        {
            return $"{BuildDailySnapshotKey(date)}-r{revision}";
        }

        private static string BuildSnapshotBalanceStableKey(string accountName, CurrencyType currencyType)
        {
            return $"{accountName}\t{currencyType}";
        }

        private static string BuildSnapshotHoldingStableKey(string accountName, string code, HoldingType holdingType)
        {
            return $"{accountName}\t{holdingType}\t{code}";
        }

        public DashboardData GetDashboardData(DateTime today, DateTime? monthlyFlowStartMonth = null)
        {
            var currentMonth = new DateTime(today.Year, today.Month, 1);
            var firstMonth = monthlyFlowStartMonth.HasValue
                ? new DateTime(monthlyFlowStartMonth.Value.Year, monthlyFlowStartMonth.Value.Month, 1)
                : currentMonth.AddMonths(-11);
            var monthlyEndExclusive = firstMonth.AddMonths(12);
            var nextMonth = currentMonth.AddMonths(1);
            var lastMonthStart = currentMonth.AddMonths(-1);
            var lastMonthEnd = currentMonth.AddDays(-1);
            var reasonFirstMonth = lastMonthStart.AddMonths(-11);
            var recordStart = firstMonth < reasonFirstMonth ? firstMonth : reasonFirstMonth;
            var recordEnd = monthlyEndExclusive > nextMonth ? monthlyEndExclusive : nextMonth;
            var reasonMonths = Enumerable.Range(0, 12)
                .Select(reasonFirstMonth.AddMonths)
                .ToList();
            var records = db.Queryable<Record>()
                .Where(record => !record.Fake && !record.isInternal && record.matchedRecordId == null && !record.isRefundMatched && record.date >= recordStart && record.date < recordEnd)
                .ToList();
            var accountList = db.Queryable<Account>().ToList();
            var lifeAccountIds = accountList
                .Where(account => account.usage == AccountUsage.Life)
                .Select(account => account.Id)
                .ToHashSet();
            var lifeRecords = records
                .Where(record => lifeAccountIds.Contains(record._account_Id))
                .ToList();
            var monthlyAccountIds = accountList
                .Where(account => account.usage != AccountUsage.Undetermined)
                .Select(account => account.Id)
                .ToHashSet();
            var monthlyRecords = records
                .Where(record => monthlyAccountIds.Contains(record._account_Id))
                .ToList();
            var balances = db.Queryable<AccountBalance>()
                .Where(balance => balance.v != 0)
                .ToList();
            var holdings = db.Queryable<Holding>().ToList();
            var cashHoldingIds = holdings
                .Where(holding => holding.holdingType == HoldingType.Cash)
                .Select(holding => holding.Id)
                .ToHashSet();
            var accountNetFlowRecords = db.Queryable<Record>()
                .Where(record => !record.Fake && !record.isRefundMatched && record.date < today.Date.AddDays(1))
                .ToList()
                .Where(record => cashHoldingIds.Contains(record._holding_Id))
                .ToList();
            var investmentAccountIds = accountList
                .Where(account => account.usage == AccountUsage.Investment)
                .Select(account => account.Id)
                .ToHashSet();
            var investmentRecords = db.Queryable<Record>()
                .Where(record => !record.Fake && !record.isInternal && record.matchedRecordId == null && !record.isRefundMatched && record.v != 0 && record.date < today.Date.AddDays(1))
                .ToList()
                .Where(record => investmentAccountIds.Contains(record._account_Id))
                .ToList();
            var accounts = accountList.ToDictionary(account => account.Id, account => account.name);
            var holdingNames = BuildHoldingNames(holdings);
            var holdingsById = holdings.ToDictionary(holding => holding.Id);
            string HoldingKey(Record record) => BuildHoldingInvestmentKey(record, holdingNames, holdingsById);
            var exchangeRates = GetCurrencyToRmbRates();
            var assetSummaryDates = BuildAssetSummaryDates(today.Date);
            var liveHoldings = holdings.Where(holding => holding.quantity != 0 && !Holding.IsSingleValueAsset(holding.holdingType)).ToList();
            var liveAccountIds = liveHoldings.Select(holding => holding._account_Id).ToHashSet();
            var historyStart = db.Queryable<Snapshot>().Where(snapshot => snapshot.maxStatementImportId >= 0)
                .Select(snapshot => snapshot.effectiveDate).ToList().DefaultIfEmpty(today.Date).Min();
            if (historyStart < today.Date.AddYears(-1)) historyStart = today.Date.AddYears(-1);
            var historyDates = Enumerable.Range(0, Math.Max(0, (today.Date - historyStart).Days + 1))
                .Select(offset => historyStart.AddDays(offset)).ToHashSet();
            var assetSummaryBalances = BuildAssetSummaryBalanceSets(
                assetSummaryDates.Union(historyDates).OrderBy(date => date).ToList(), balances, today.Date);
            var usedCurrencies = balances
                .Select(balance => balance.t)
                .Union(records.Select(record => record.t))
                .Union(investmentRecords.Select(record => record.t))
                .Union(accountNetFlowRecords.Select(record => record.t))
                .Union(assetSummaryBalances.SelectMany(point => point.Balances.Select(balance => balance.t)))
                .Distinct()
                .ToList();
            var assetSummaryPoints = BuildAssetSummaryPoints(assetSummaryBalances.Where(point => assetSummaryDates.Contains(point.Date)).ToList(), records, exchangeRates, today.Date);
            var todayAssetSummary = assetSummaryPoints.LastOrDefault(point => point.IsToday);
            var latestImports = BuildLatestStatementImportSummaries();

            return new DashboardData
            {
                MarketValuationStartDate = GetMarketValuationStartDate(latestImports, investmentRecords),
                MarketHoldings = holdings.Where(holding => holding.quantity != 0
                    && holding.holdingType is HoldingType.NASDAQ or HoldingType.ARCA or HoldingType.SHANGHAI or HoldingType.Crypto).ToList(),
                LiveHoldings = liveHoldings,
                LiveAssetHistory = assetSummaryBalances.Where(point => historyDates.Contains(point.Date)).Select(point =>
                {
                    var included = point.Balances.Where(balance => liveAccountIds.Contains(balance._account_Id)).ToList();
                    return new AssetHistoryPoint(point.Date, point.HasData && liveAccountIds.Count > 0
                        && included.All(balance => exchangeRates.ContainsKey(balance.t))
                        ? BuildTotalAssetsRmb(included, exchangeRates) : null);
                }).ToList(),
                HoldingAccountNames = accounts,
                MarketBalances = balances,
                MarketExchangeRates = exchangeRates,
                AssetSummaryPoints = assetSummaryPoints,
                CurrencySummaries = BuildCurrencySummaries(
                    balances,
                    records.Where(record => record.date >= currentMonth && record.date < nextMonth).ToList(),
                    exchangeRates),
                MonthlyFlowSeries = BuildMonthlyFlowSeries(monthlyRecords, firstMonth),
                RmbMonthlyFlowSeries = BuildRmbMonthlyFlowSeries(monthlyRecords, firstMonth, exchangeRates),
                MonthlyAccounts = BuildMonthlyFlowAccountStatistics(
                    accountList,
                    records,
                    firstMonth,
                    exchangeRates),
                AccountNetFlows = BuildAccountNetFlowStatistics(
                    accountList,
                    balances,
                    accountNetFlowRecords,
                    exchangeRates),
                RmbReasonFlowSeriesByMonth = CalculateMonthlyRmbExpenses(lifeRecords.Concat(accountNetFlowRecords.Where(record =>
                        lifeAccountIds.Contains(record._account_Id) && (record.isInternal || record.matchedRecordId != null)
                        && record.exchangeLossCache.HasValue && IsCurrencyConversion(record))).ToList(), GetRateHistory(RateSource.GoogleFinance),
                    reasonFirstMonth, reasonMonths.Count, DateTime.Now, allowUnavailableMonths: true, fallbackRates: exchangeRates)
                    .Select(result => result.Series)
                    .ToList(),
                DefaultReasonMonthIndex = Math.Max(0, reasonMonths.FindIndex(month => month == lastMonthStart)),
                InvestmentByReason = BuildInvestmentStatistics(
                    investmentRecords,
                    today,
                    exchangeRates,
                    BuildInvestmentReasonKey),
                InvestmentByHolding = BuildInvestmentStatistics(
                    investmentRecords,
                    today,
                    exchangeRates,
                    HoldingKey),
                InvestmentAccounts = BuildInvestmentAccountStatistics(
                    accounts,
                    investmentAccountIds,
                    investmentRecords,
                    today,
                    exchangeRates,
                    HoldingKey),
                TotalAssetsRmb = todayAssetSummary?.TotalAssetsRmb ?? BuildTotalAssetsRmb(balances, exchangeRates),
                MissingExchangeRateCurrencies = usedCurrencies
                    .Where(currency => currency != CurrencyType.RMB && !exchangeRates.ContainsKey(currency))
                    .OrderBy(currency => currency)
                    .ToList(),
                LatestStatementImports = latestImports,
                LastMonthStart = lastMonthStart,
                LastMonthEnd = lastMonthEnd,
                MonthlyFlowStartMonth = firstMonth
            };
        }

        private static DateTime? GetMarketValuationStartDate(
            List<StatementImportSummaryData> imports, List<Record> investmentRecords)
        {
            var dates = new List<DateTime>();
            foreach (var import in imports)
            {
                // Use the valuation's source date, not the date the report was received or saved.
                if (import.Provider == StatementImportProvider.IBKRReportMail
                    && DateTime.TryParseExact(import.StatementKey.Split('_').Last(), "yyyy-MM-dd",
                        CultureInfo.InvariantCulture, DateTimeStyles.None, out var reportDate))
                    dates.Add(reportDate);
                if (import.Provider == StatementImportProvider.FirstTradeApi
                    && Int64.TryParse(import.StatementKey.Split(':').Last(), out var timestamp))
                    dates.Add(TimeZoneInfo.ConvertTimeBySystemTimeZoneId(
                        DateTimeOffset.FromUnixTimeMilliseconds(timestamp), "Eastern Standard Time").Date);
            }
            // Schwab does not persist quote timestamps separately; valuation records retain their source dates.
            var schwabDates = investmentRecords
                .Where(record => record.Source.StartsWith("PlaidSchwab/valuation/", StringComparison.Ordinal))
                .GroupBy(record => record._account_Id)
                .Select(group => group.Max(record => record.date).Date);
            dates.AddRange(schwabDates);
            return dates.Count == 0 ? null : dates.Min();
        }

        private List<StatementImportSummaryData> BuildLatestStatementImportSummaries()
        {
            var latestImports = db.Queryable<StatementImport>()
                .ToList()
                .GroupBy(statementImport => statementImport.provider)
                .ToDictionary(
                    group => group.Key,
                    group => group
                        .OrderByDescending(statementImport => statementImport.time)
                        .ThenByDescending(statementImport => statementImport.Id)
                        .First());

            return Enum.GetValues<StatementImportProvider>()
                .Where(provider => provider != StatementImportProvider.DailyFetch)
                .Select(provider =>
                {
                    latestImports.TryGetValue(provider, out var latestImport);
                    return new StatementImportSummaryData
                    {
                        Provider = provider,
                        Id = latestImport?.Id,
                        Time = latestImport?.time,
                        StatementKey = latestImport?.statementKey ?? ""
                    };
                })
                .ToList();
        }

        private Dictionary<CurrencyType, decimal> GetCurrencyToRmbRates()
        {
            var rates = db.Queryable<RateHistory>()
                .Where(rate => rate.source == RateSource.GoogleFinance && rate.exchangeRateToRmb > 0
                    && rate.rateDate == SqlFunc.Subqueryable<RateHistory>()
                        .Where(other => other.source == rate.source && other.currency == rate.currency
                            && other.exchangeRateToRmb > 0).Max(other => other.rateDate))
                .ToList().GroupBy(rate => rate.currency)
                .ToDictionary(group => group.Key, group => group.MaxBy(rate => rate.Id)!.exchangeRateToRmb!.Value);
            rates[CurrencyType.RMB] = 1;
            return rates;
        }

        private static List<DateTime> BuildAssetSummaryDates(DateTime today)
        {
            var start = new DateTime(today.Year, today.Month, 1).AddMonths(-3);
            var dates = new List<DateTime>();
            for (var month = start; month <= today; month = month.AddMonths(1))
            {
                var daysInMonth = DateTime.DaysInMonth(month.Year, month.Month);
                for (var day = 1; day <= daysInMonth; day += 5)
                {
                    var date = new DateTime(month.Year, month.Month, day);
                    if (date >= start && date <= today)
                        dates.Add(date);
                }
            }

            if (!dates.Contains(today))
                dates.Add(today);

            return dates
                .Distinct()
                .OrderBy(date => date)
                .ToList();
        }

        private List<AssetSummaryBalanceSet> BuildAssetSummaryBalanceSets(
            List<DateTime> dates,
            List<AccountBalance> currentBalances,
            DateTime today)
        {
            var targetRevision = GetCurrentStatementImportRevision();
            return dates
                .Select(date =>
                {
                    var result = BuildAccountBalancesAt(
                        date,
                        targetRevision,
                        today,
                        currentBalances,
                        HistoricalBalanceDateBasis.PostingDate);
                    return new AssetSummaryBalanceSet(
                        result.Date,
                        result.SnapshotTime,
                        result.HasData,
                        result.Balances);
                })
                .ToList();
        }

        public HistoricalAccountBalanceResult GetAccountBalancesAt(DateTime date)
        {
            return GetAccountBalancesAtByPostingDate(date);
        }

        public HistoricalAccountBalanceResult GetAccountBalancesAtByTransactionDate(DateTime date)
        {
            return BuildAccountBalancesAt(
                date,
                GetCurrentStatementImportRevision(),
                DateTime.Today,
                null,
                HistoricalBalanceDateBasis.TransactionDate);
        }

        public HistoricalAccountBalanceResult GetAccountBalancesAtByPostingDate(DateTime date)
        {
            return BuildAccountBalancesAt(
                date,
                GetCurrentStatementImportRevision(),
                DateTime.Today,
                null,
                HistoricalBalanceDateBasis.PostingDate);
        }

        private HistoricalAccountBalanceResult BuildAccountBalancesAt(
            DateTime date,
            int targetRevision,
            DateTime today,
            List<AccountBalance>? currentBalances,
            HistoricalBalanceDateBasis dateBasis)
        {
            var targetDate = date.Date;
            if (targetDate == today.Date)
            {
                var balances = currentBalances is null
                    ? db.Queryable<AccountBalance>().ToList().Select(CloneDashboardBalance).ToList()
                    : currentBalances.Select(CloneDashboardBalance).ToList();
                return new HistoricalAccountBalanceResult(
                    targetDate,
                    targetRevision,
                    true,
                    null,
                    null,
                    null,
                    balances);
            }

            var baseSnapshot = GetLatestBalanceSnapshotAtOrBefore(targetDate, targetRevision);
            if (baseSnapshot is null)
            {
                return new HistoricalAccountBalanceResult(
                    targetDate,
                    targetRevision,
                    false,
                    null,
                    null,
                    null,
                    []);
            }

            return new HistoricalAccountBalanceResult(
                targetDate,
                targetRevision,
                true,
                baseSnapshot.Snapshot.Id,
                baseSnapshot.Snapshot.time,
                baseSnapshot.Snapshot.maxStatementImportId,
                BuildRolledForwardBalances(baseSnapshot, targetDate, targetRevision, dateBasis));
        }

        private SnapshotData? GetLatestBalanceSnapshotAtOrBefore(DateTime date, int targetRevision)
        {
            var snapshots = db.Queryable<Snapshot>()
                .Where(it => it.maxStatementImportId >= 0
                    && it.maxStatementImportId <= targetRevision)
                .ToList();
            if (snapshots.Count == 0)
                return null;

            var snapshot = snapshots
                .Where(it => it.effectiveDate <= date.Date)
                .OrderByDescending(it => it.effectiveDate)
                .ThenByDescending(it => it.maxStatementImportId)
                .ThenByDescending(it => it.time)
                .FirstOrDefault()
                ?? snapshots
                    .OrderBy(it => it.Id)
                    .First();
            return ReadSnapshotData(snapshot);
        }

        private List<AccountBalance> BuildRolledForwardBalances(
            SnapshotData baseSnapshot,
            DateTime targetDate,
            int targetRevision,
            HistoricalBalanceDateBasis dateBasis)
        {
            var balances = baseSnapshot.AccountBalances
                .GroupBy(balance => (balance.AccountId, balance.CurrencyType))
                .ToDictionary(group => group.Key, group => group.Sum(balance => balance.Amount));
            var targetEnd = targetDate.Date.AddDays(1);
            var baseRevision = baseSnapshot.Snapshot.maxStatementImportId;
            // 快照表示某个StatementImport导入进度下的最新状态，而不是某个自然日的余额。
            // 因此只能向前滚动：从快照revision之后新增的导入里，取所有发生在目标日结束前的record。
            // 如果这些新导入的record发生在快照effectiveDate之前，也仍然要计入，因为快照创建时尚未包含它们。
            var recordQuery = db.Queryable<Record>()
                .Where(record => record._statementImport_Id > baseRevision
                    && record._statementImport_Id <= targetRevision);
            if (dateBasis == HistoricalBalanceDateBasis.TransactionDate)
                recordQuery = recordQuery.Where(record => record.date < targetEnd);

            var records = recordQuery
                .ToList()
                .Where(record => GetHistoricalBalanceRecordDate(record, dateBasis) < targetEnd)
                .ToList();
            foreach (var record in records)
            {
                var key = (record._account_Id, record.t);
                balances[key] = balances.TryGetValue(key, out var current)
                    ? current + record.v
                    : record.v;
            }

            return balances
                .Where(item => item.Value != 0)
                .Select(item => new AccountBalance
                {
                    _account_Id = item.Key.AccountId,
                    t = item.Key.CurrencyType,
                    v = item.Value
                })
                .ToList();
        }

        private static DateTime GetHistoricalBalanceRecordDate(
            Record record,
            HistoricalBalanceDateBasis dateBasis)
        {
            return dateBasis == HistoricalBalanceDateBasis.PostingDate
                ? record.postingDate ?? record.date
                : record.date;
        }

        private static AccountBalance CloneDashboardBalance(AccountBalance balance)
        {
            return new AccountBalance
            {
                _account_Id = balance._account_Id,
                t = balance.t,
                v = balance.v
            };
        }

        private static List<AssetSummaryPoint> BuildAssetSummaryPoints(
            List<AssetSummaryBalanceSet> balanceSets,
            List<Record> records,
            Dictionary<CurrencyType, decimal> exchangeRates,
            DateTime today)
        {
            return balanceSets
                .Select(point =>
                {
                    if (!point.HasData)
                    {
                        return new AssetSummaryPoint
                        {
                            Date = point.Date,
                            SnapshotTime = point.SnapshotTime,
                            IsToday = point.Date == today,
                            HasData = false
                        };
                    }

                    var monthStart = new DateTime(point.Date.Year, point.Date.Month, 1);
                    var nextDay = point.Date.AddDays(1);
                    var monthToDateRecords = records
                        .Where(record => record.date >= monthStart && record.date < nextDay)
                        .ToList();
                    return new AssetSummaryPoint
                    {
                        Date = point.Date,
                        SnapshotTime = point.SnapshotTime,
                        IsToday = point.Date == today,
                        HasData = true,
                        TotalAssetsRmb = BuildTotalAssetsRmb(point.Balances, exchangeRates),
                        CurrencySummaries = BuildCurrencySummaries(point.Balances, monthToDateRecords, exchangeRates)
                    };
                })
                .ToList();
        }

        private static decimal BuildTotalAssetsRmb(
            List<AccountBalance> balances,
            Dictionary<CurrencyType, decimal> exchangeRates)
        {
            return Currency.RoundMoney(balances
                .Select(balance => TryConvertToRmb(balance.v, balance.t, exchangeRates))
                .Where(value => value.HasValue)
                .Sum(value => value!.Value));
        }

        private static List<CurrencyBalanceSummary> BuildCurrencySummaries(
            List<AccountBalance> balances,
            List<Record> currentMonthRecords,
            Dictionary<CurrencyType, decimal> exchangeRates)
        {
            return balances
                .GroupBy(balance => balance.t)
                .Select(group =>
                {
                    var currencyRecords = currentMonthRecords
                        .Where(record => record.t == group.Key)
                        .ToList();
                    var assets = Currency.RoundMoney(group.Where(balance => balance.v > 0).Sum(balance => balance.v));
                    var liabilities = Currency.RoundMoney(group.Where(balance => balance.v < 0).Sum(balance => balance.v));
                    return new CurrencyBalanceSummary
                    {
                        Currency = group.Key,
                        Assets = assets,
                        Liabilities = liabilities,
                        Net = Currency.RoundMoney(assets + liabilities),
                        NetRmb = TryConvertToRmb(Currency.RoundMoney(assets + liabilities), group.Key, exchangeRates),
                        TotalIncome = Currency.RoundMoney(currencyRecords.Where(record => record.v > 0).Sum(record => record.v)),
                        TotalExpense = Currency.RoundMoney(-currencyRecords.Where(record => record.v < 0).Sum(record => record.v)),
                        AccountCount = group.Select(balance => balance._account_Id).Distinct().Count()
                    };
                })
                .OrderByDescending(summary => Math.Abs(TryConvertToRmb(summary.Net, summary.Currency, exchangeRates) ?? 0))
                .ThenBy(summary => summary.Currency)
                .ToList();
        }

        private static List<MonthlyFlowSeries> BuildMonthlyFlowSeries(List<Record> records, DateTime firstMonth)
        {
            var months = Enumerable.Range(0, 12)
                .Select(firstMonth.AddMonths)
                .ToList();
            return records
                .Select(record => record.t)
                .Distinct()
                .OrderBy(currency => currency)
                .Select(currency =>
                {
                    var points = months
                        .Select(month =>
                        {
                            var contributions = records
                                .Where(record => record.t == currency
                                    && record.date >= month
                                    && record.date < month.AddMonths(1))
                                .Select(IncomeExpenseUtil.GetContribution)
                                .ToList();
                            var income = Currency.RoundMoney(contributions.Sum(flow => flow.Income.v));
                            var expense = Currency.RoundMoney(contributions.Sum(flow => flow.Expense.v));
                            return new MonthlyFlowPoint
                            {
                                Month = month,
                                MonthLabel = month.ToString("MM月"),
                                Income = income,
                                Expense = expense,
                                NetChange = income - expense,
                                IncomeSegments = BuildSingleCurrencySegments(currency, income),
                                ExpenseSegments = BuildSingleCurrencySegments(currency, expense)
                            };
                        })
                        .ToList();
                    return new MonthlyFlowSeries
                    {
                        DisplayName = currency.ToString(),
                        Currency = currency,
                        Points = points,
                        TotalIncome = Currency.RoundMoney(points.Sum(point => point.Income)),
                        TotalExpense = Currency.RoundMoney(points.Sum(point => point.Expense)),
                        NetChange = Currency.RoundMoney(points.Sum(point => point.NetChange))
                    };
                })
                .ToList();
        }

        private static MonthlyFlowSeries BuildRmbMonthlyFlowSeries(
            List<Record> records,
            DateTime firstMonth,
            Dictionary<CurrencyType, decimal> exchangeRates)
        {
            var months = Enumerable.Range(0, 12)
                .Select(firstMonth.AddMonths)
                .ToList();
            var points = months
                .Select(month =>
                {
                    var contributions = records
                        .Where(record => record.date >= month && record.date < month.AddMonths(1))
                        .Select(IncomeExpenseUtil.GetContribution)
                        .Select(flow => (
                            Currency: flow.Income.t,
                            Income: TryConvertToRmb(flow.Income.v, flow.Income.t, exchangeRates) ?? 0,
                            Expense: TryConvertToRmb(flow.Expense.v, flow.Expense.t, exchangeRates) ?? 0))
                        .ToList();
                    var income = Currency.RoundMoney(contributions.Sum(flow => flow.Income));
                    var expense = Currency.RoundMoney(contributions.Sum(flow => flow.Expense));
                    return new MonthlyFlowPoint
                    {
                        Month = month,
                        MonthLabel = month.ToString("MM月"),
                        Income = income,
                        Expense = expense,
                        NetChange = income - expense,
                        IncomeSegments = BuildRmbMonthlySegments(contributions, useExpense: false),
                        ExpenseSegments = BuildRmbMonthlySegments(contributions, useExpense: true)
                    };
                })
                .ToList();
            return new MonthlyFlowSeries
            {
                DisplayName = "",
                Currency = CurrencyType.RMB,
                Points = points,
                TotalIncome = Currency.RoundMoney(points.Sum(point => point.Income)),
                TotalExpense = Currency.RoundMoney(points.Sum(point => point.Expense)),
                NetChange = Currency.RoundMoney(points.Sum(point => point.NetChange))
            };
        }

        private static List<MonthlyFlowAccountStatistics> BuildMonthlyFlowAccountStatistics(
            List<Account> accounts,
            List<Record> records,
            DateTime firstMonth,
            Dictionary<CurrencyType, decimal> exchangeRates)
        {
            var filterAccounts = accounts
                .Where(account => account.usage != AccountUsage.Undetermined)
                .Select(account => new
                {
                    AccountId = account.Id,
                    AccountName = account.name,
                    AccountType = GetAccountType(account.name)
                })
                .OrderBy(account => account.AccountType)
                .ThenBy(account => account.AccountName)
                .ToList();
            var allAccountIds = filterAccounts.Select(account => account.AccountId).ToHashSet();
            var statistics = new List<MonthlyFlowAccountStatistics>
            {
                BuildMonthlyFlowAccountStatistic(
                    "所有账户",
                    records.Where(record => allAccountIds.Contains(record._account_Id)).ToList(),
                    firstMonth,
                    exchangeRates)
            };

            foreach (var group in filterAccounts
                .GroupBy(account => account.AccountType, StringComparer.OrdinalIgnoreCase)
                .OrderBy(group => group.Key))
            {
                var groupAccounts = group
                    .OrderBy(account => account.AccountName)
                    .ToList();
                if (groupAccounts.Count > 1)
                {
                    var accountIds = groupAccounts.Select(account => account.AccountId).ToHashSet();
                    statistics.Add(BuildMonthlyFlowAccountStatistic(
                        BuildAccountTypeDisplayName(group.Key),
                        records.Where(record => accountIds.Contains(record._account_Id)).ToList(),
                        firstMonth,
                        exchangeRates));
                }

                foreach (var account in groupAccounts)
                {
                    statistics.Add(BuildMonthlyFlowAccountStatistic(
                        account.AccountName,
                        records.Where(record => record._account_Id == account.AccountId).ToList(),
                        firstMonth,
                        exchangeRates));
                }
            }

            return statistics;
        }

        private static MonthlyFlowAccountStatistics BuildMonthlyFlowAccountStatistic(
            string displayName,
            List<Record> records,
            DateTime firstMonth,
            Dictionary<CurrencyType, decimal> exchangeRates)
        {
            return new MonthlyFlowAccountStatistics
            {
                DisplayName = displayName,
                MonthlyFlowSeries = BuildMonthlyFlowSeries(records, firstMonth),
                RmbMonthlyFlowSeries = BuildRmbMonthlyFlowSeries(records, firstMonth, exchangeRates)
            };
        }

        private List<AccountNetFlowStatistics> BuildAccountNetFlowStatistics(
            List<Account> accounts,
            List<AccountBalance> balances,
            List<Record> records,
            Dictionary<CurrencyType, decimal> exchangeRates)
        {
            var accountTypesById = accounts
                .ToDictionary(account => account.Id, account => GetAccountType(account.name));
            var accountNamesById = accounts
                .ToDictionary(account => account.Id, account => account.name);
            var postingAccountNamesByName = accounts
                .GroupBy(account => account.name, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(
                    group => group.Key,
                    group => GetPostingAccount(group.First()).name,
                    StringComparer.OrdinalIgnoreCase);
            var currentBalancesByAccountId = balances
                .Where(balance => balance.v != 0 && accountTypesById.ContainsKey(balance._account_Id))
                .GroupBy(balance => balance._account_Id)
                .ToDictionary(
                    group => group.Key,
                    group => BuildAccountCurrentBalance(group.ToList(), exchangeRates));
            var currentBalancesByAccountType = balances
                .Where(balance => balance.v != 0 && accountTypesById.ContainsKey(balance._account_Id))
                .GroupBy(balance => accountTypesById[balance._account_Id], StringComparer.OrdinalIgnoreCase)
                .ToDictionary(
                    group => group.Key,
                    group => BuildAccountCurrentBalance(group.ToList(), exchangeRates),
                    StringComparer.OrdinalIgnoreCase);
            var accountTypesByName = accounts
                .GroupBy(account => account.name, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => GetAccountType(group.First().name), StringComparer.OrdinalIgnoreCase);
            var matchedRecordIds = records
                .Where(record => record.matchedRecordId.HasValue)
                .Select(record => record.matchedRecordId!.Value)
                .Distinct()
                .ToList();
            var matchedRecordAccountTypes = matchedRecordIds.Count == 0
                ? new Dictionary<int, string>()
                : db.Queryable<Record>()
                    .Where(record => matchedRecordIds.Contains(record.Id))
                    .ToList()
                    .Where(record => accountTypesById.ContainsKey(record._account_Id))
                    .ToDictionary(record => record.Id, record => accountTypesById[record._account_Id]);
            var matchedRecordAccountNames = matchedRecordIds.Count == 0
                ? new Dictionary<int, string>()
                : db.Queryable<Record>()
                    .Where(record => matchedRecordIds.Contains(record.Id))
                    .ToList()
                    .Where(record => accountNamesById.ContainsKey(record._account_Id))
                    .ToDictionary(record => record.Id, record => accountNamesById[record._account_Id]);
            var validRecords = records
                .Where(record => record.v != 0 && accountTypesById.ContainsKey(record._account_Id))
                .ToList();
            var recordsByAccountType = validRecords
                .Where(record => IsExternalToAccountType(record, accountTypesById, accountTypesByName, matchedRecordAccountTypes))
                .GroupBy(record => accountTypesById[record._account_Id], StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => group.ToList(), StringComparer.OrdinalIgnoreCase);
            var recordsByAccountId = validRecords
                .Where(record => IsExternalToAccount(record, accountNamesById, postingAccountNamesByName, matchedRecordAccountNames))
                .GroupBy(record => record._account_Id)
                .ToDictionary(group => group.Key, group => group.ToList());
            var accountIdsWithData = validRecords
                .Select(record => record._account_Id)
                .Concat(currentBalancesByAccountId.Keys)
                .Where(accountTypesById.ContainsKey)
                .Distinct()
                .ToList();
            var accountTypesWithData = accountIdsWithData
                .Select(accountId => accountTypesById[accountId])
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
            var groupRows = accountTypesWithData
                .Select(accountType =>
                {
                    currentBalancesByAccountType.TryGetValue(accountType, out var currentBalance);
                    recordsByAccountType.TryGetValue(accountType, out var netFlowRecords);
                    return BuildAccountNetFlowStatistic(
                        accountType,
                        BuildAccountTypeDisplayName(accountType),
                        true,
                        0,
                        netFlowRecords ?? [],
                        currentBalance,
                        exchangeRates);
                })
                .Where(ShouldShowAccountNetFlowStatistic)
                .OrderByDescending(statistic => statistic.CurrentBalanceRmb)
                .ThenBy(statistic => statistic.DisplayName)
                .ToList();

            var accountIdsByType = accountIdsWithData
                .GroupBy(accountId => accountTypesById[accountId], StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => group.ToList(), StringComparer.OrdinalIgnoreCase);
            var result = new List<AccountNetFlowStatistics>();
            foreach (var groupRow in groupRows)
            {
                result.Add(groupRow);
                if (!accountIdsByType.TryGetValue(groupRow.AccountPrefix, out var childAccountIds))
                    continue;

                result.AddRange(childAccountIds
                    .OrderBy(accountId => accountNamesById[accountId], StringComparer.OrdinalIgnoreCase)
                    .Select(accountId =>
                    {
                        currentBalancesByAccountId.TryGetValue(accountId, out var currentBalance);
                        recordsByAccountId.TryGetValue(accountId, out var netFlowRecords);
                        return BuildAccountNetFlowStatistic(
                            accountNamesById[accountId],
                            accountNamesById[accountId],
                            false,
                            1,
                            netFlowRecords ?? [],
                            currentBalance,
                            exchangeRates);
                    })
                    .Where(ShouldShowAccountNetFlowStatistic));
            }

            return result;
        }

        private static AccountNetFlowStatistics BuildAccountNetFlowStatistic(
            string accountPrefix,
            string displayName,
            bool isGroup,
            int treeLevel,
            List<Record> records,
            AccountCurrentBalance? currentBalance,
            Dictionary<CurrencyType, decimal> exchangeRates)
        {
            var totals = records
                .GroupBy(record => record.t)
                .Select(group =>
                {
                    var amount = group.Sum(record => record.v);
                    return new AccountNetFlowCurrencyTotal
                    {
                        Currency = group.Key,
                        Amount = amount,
                        RmbAmount = TryConvertToRmb(amount, group.Key, exchangeRates)
                    };
                })
                .Where(total => total.Amount != 0)
                .OrderByDescending(total => Math.Abs(total.RmbAmount ?? 0))
                .ThenBy(total => total.Currency)
                .ToList();

            return new AccountNetFlowStatistics
            {
                AccountPrefix = accountPrefix,
                DisplayName = displayName,
                IsGroup = isGroup,
                TreeLevel = treeLevel,
                NetRmb = RoundAccountNetFlowRmb(totals
                    .Where(total => total.RmbAmount.HasValue)
                    .Sum(total => total.RmbAmount!.Value)),
                CurrentBalanceRmb = currentBalance?.Rmb ?? 0,
                HasMissingExchangeRate = totals.Any(total => !total.RmbAmount.HasValue),
                HasMissingCurrentBalanceExchangeRate = currentBalance?.HasMissingExchangeRate ?? false,
                NetFlowCurrencyTotals = totals,
                CurrentBalanceCurrencyTotals = currentBalance?.CurrencyTotals ?? []
            };
        }

        private static bool ShouldShowAccountNetFlowStatistic(AccountNetFlowStatistics statistic)
        {
            return statistic.NetRmb != 0
                || statistic.CurrentBalanceRmb != 0
                || statistic.HasMissingExchangeRate
                || statistic.HasMissingCurrentBalanceExchangeRate
                || statistic.NetFlowCurrencyTotals.Any(total => total.Amount != 0)
                || statistic.CurrentBalanceCurrencyTotals.Any(total => total.Amount != 0);
        }

        private static AccountCurrentBalance BuildAccountCurrentBalance(
            List<AccountBalance> balances,
            Dictionary<CurrencyType, decimal> exchangeRates)
        {
            var totals = balances
                .GroupBy(balance => balance.t)
                .Select(group =>
                {
                    var amount = group.Sum(balance => balance.v);
                    return new AccountNetFlowCurrencyTotal
                    {
                        Currency = group.Key,
                        Amount = amount,
                        RmbAmount = TryConvertToRmb(amount, group.Key, exchangeRates)
                    };
                })
                .Where(total => total.Amount != 0)
                .OrderByDescending(total => Math.Abs(total.RmbAmount ?? 0))
                .ThenBy(total => total.Currency)
                .ToList();
            return new AccountCurrentBalance(
                RoundAccountNetFlowRmb(totals
                    .Where(total => total.RmbAmount.HasValue)
                    .Sum(total => total.RmbAmount!.Value)),
                totals.Any(total => !total.RmbAmount.HasValue),
                totals);
        }

        private static decimal RoundAccountNetFlowRmb(decimal value)
        {
            return Decimal.Round(value, 0, MidpointRounding.ToEven);
        }

        private static bool IsExternalToAccount(
            Record record,
            Dictionary<int, string> accountNamesById,
            Dictionary<string, string> postingAccountNamesByName,
            Dictionary<int, string> matchedRecordAccountNames)
        {
            var accountName = accountNamesById[record._account_Id];
            var counterpartyName = ResolveCounterpartyAccountName(record, postingAccountNamesByName, matchedRecordAccountNames);
            return counterpartyName is null
                || !String.Equals(accountName, counterpartyName, StringComparison.OrdinalIgnoreCase);
        }

        private static string? ResolveCounterpartyAccountName(
            Record record,
            Dictionary<string, string> postingAccountNamesByName,
            Dictionary<int, string> matchedRecordAccountNames)
        {
            if (record.matchedRecordId.HasValue
                && matchedRecordAccountNames.TryGetValue(record.matchedRecordId.Value, out var matchedAccountName))
            {
                return matchedAccountName;
            }

            if (!TryResolveCounterpartyName(record, out var counterpartyName))
                return null;

            return postingAccountNamesByName.TryGetValue(counterpartyName, out var postingAccountName)
                ? postingAccountName
                : null;
        }

        private static bool IsExternalToAccountType(
            Record record,
            Dictionary<int, string> accountTypesById,
            Dictionary<string, string> accountTypesByName,
            Dictionary<int, string> matchedRecordAccountTypes)
        {
            var accountType = accountTypesById[record._account_Id];
            var counterpartyType = ResolveCounterpartyAccountType(record, accountTypesByName, matchedRecordAccountTypes);
            return counterpartyType is null
                || !String.Equals(accountType, counterpartyType, StringComparison.OrdinalIgnoreCase);
        }

        private static string? ResolveCounterpartyAccountType(
            Record record,
            Dictionary<string, string> accountTypesByName,
            Dictionary<int, string> matchedRecordAccountTypes)
        {
            if (record.matchedRecordId.HasValue
                && matchedRecordAccountTypes.TryGetValue(record.matchedRecordId.Value, out var matchedAccountType))
            {
                return matchedAccountType;
            }

            if (!TryResolveCounterpartyName(record, out var counterpartyName))
                return null;

            return accountTypesByName.TryGetValue(counterpartyName, out var accountType)
                ? accountType
                : null;
        }

        private static ReasonFlowSeries BuildRmbReasonFlowSeries(
            List<Record> records,
            DateTime start,
            DateTime end,
            Dictionary<CurrencyType, decimal> exchangeRates)
        {
            var lastMonthRecords = records
                .Where(record => record.date >= start && record.date < end)
                .ToList();
            var items = lastMonthRecords
                .GroupBy(record => String.IsNullOrWhiteSpace(record.Reason) ? "未分类" : record.Reason)
                .SelectMany(group =>
                {
                    var result = new List<ReasonFlowItem>();
                    var expenses = BuildReasonFlowItem(group.Key, false, group.Where(record => record.v < 0), exchangeRates);
                    var incomes = BuildReasonFlowItem(group.Key, true, group.Where(record => record.v > 0), exchangeRates);
                    if (expenses is not null)
                        result.Add(expenses);
                    if (incomes is not null)
                        result.Add(incomes);
                    return result;
                })
                .Where(item => item.Total != 0)
                .OrderBy(item => item.IsIncome)
                .ThenByDescending(item => item.Total)
                .ThenBy(item => item.Reason)
                .ToList();
            return new ReasonFlowSeries
            {
                DisplayName = "",
                Currency = CurrencyType.RMB,
                Month = start,
                MonthLabel = start.ToString("yyyy年MM月"),
                Items = items,
                TotalIncome = Currency.RoundMoney(items.Where(item => item.IsIncome).Sum(item => item.Total)),
                TotalExpense = Currency.RoundMoney(items.Where(item => !item.IsIncome).Sum(item => item.Total))
            };
        }

        private static List<MonthlyFlowSegment> BuildSingleCurrencySegments(CurrencyType currency, decimal value)
        {
            var rounded = Currency.RoundMoney(value);
            return rounded == 0
                ? []
                : [new MonthlyFlowSegment { Currency = currency, Value = rounded, Label = currency.ToString() }];
        }

        private static List<MonthlyFlowSegment> BuildRmbMonthlySegments(
            IEnumerable<(CurrencyType Currency, decimal Income, decimal Expense)> contributions,
            bool useExpense)
        {
            return contributions
                .GroupBy(flow => flow.Currency)
                .OrderBy(group => group.Key)
                .Select(group => new MonthlyFlowSegment
                {
                    Currency = group.Key,
                    Value = group.Sum(flow => useExpense ? flow.Expense : flow.Income),
                    Label = group.Key.ToString()
                })
                .Where(segment => segment.Value != 0)
                .ToList();
        }

        private static ReasonFlowItem? BuildReasonFlowItem(
            string reason,
            bool isIncome,
            IEnumerable<Record> records,
            Dictionary<CurrencyType, decimal> exchangeRates)
        {
            var groups = records
                .GroupBy(record => record.t)
                .OrderBy(group => group.Key)
                .Select(group =>
                {
                    var original = group.Sum(record => record.v);
                    if (!isIncome)
                        original = -original;
                    var converted = TryConvertToRmb(original, group.Key, exchangeRates);
                    return new
                    {
                        Currency = group.Key,
                        Original = Currency.RoundMoney(original),
                        Converted = converted
                    };
                })
                .Where(item => item.Converted.HasValue && item.Converted.Value != 0)
                .ToList();
            if (groups.Count == 0)
                return null;

            var total = Currency.RoundMoney(groups.Sum(item => item.Converted!.Value));
            var detailSum = Currency.RoundMoney(groups.Sum(item => item.Converted!.Value));
            if (total != detailSum)
                throw new InvalidOperationException($"Reason currency conversion mismatch: {reason}/{(isIncome ? "income" : "expense")}");

            return new ReasonFlowItem
            {
                Reason = reason,
                IsIncome = isIncome,
                Total = total,
                CurrencyDetails = BuildCurrencyDetailText(groups.Select(item => (item.Currency, item.Original, item.Converted!.Value)))
            };
        }

        private static decimal? TryConvertToRmb(decimal value, CurrencyType currency, Dictionary<CurrencyType, decimal> exchangeRates)
        {
            return exchangeRates.TryGetValue(currency, out var rate)
                ? Currency.RoundMoney(value * rate)
                : null;
        }

        private static string BuildCurrencyDetailText(IEnumerable<(CurrencyType Currency, decimal Original, decimal Converted)> details)
        {
            var currencies = details
                .Where(item => item.Currency != CurrencyType.RMB)
                .Select(item => $"{item.Currency} ¥{item.Converted:N0}")
                .ToList();
            return currencies.Count == 0 ? "" : String.Join("、", currencies);
        }

        private static Dictionary<(int AccountId, string Code), string> BuildHoldingNames(List<Holding> holdings)
        {
            return holdings
                .GroupBy(holding => (holding._account_Id, holding.code))
                .ToDictionary(
                    group => group.Key,
                    group =>
                    {
                        var holding = group.First();
                        var display = String.IsNullOrWhiteSpace(holding.displayText)
                            ? holding.code
                            : holding.displayText;
                        if (String.IsNullOrWhiteSpace(display))
                            display = holding.holdingType.ToString();
                        return display;
                    });
        }

        private static string BuildHoldingInvestmentKey(Record record, Dictionary<(int AccountId, string Code), string> holdingNames,
            Dictionary<int, Holding> holdingsById)
        {
            if (record.Reason is "视频收益" or "利息" or "应计利息")
                return BuildInvestmentReasonKey(record);

            if (record.Reason == "其它外汇换算")
                return record.Reason;

            if (record.Reason == "手续费" && record.DestAccount == "取款费用")
                return record.Reason;

            // Account-level fees (such as ATM charges) and withholding may have no security attribution.
            if (record.Reason is "手续费" or "税费" && String.IsNullOrWhiteSpace(record.DestAccount))
                return record.Reason;

            if (record.Reason == "持仓价格变动")
            {
                if (holdingsById.TryGetValue(record._holding_Id, out var holding)
                    && holding._account_Id == record._account_Id && !String.IsNullOrWhiteSpace(holding.code))
                    return holding.code;
                throw new InvalidOperationException($"投资收益记录 {record.Id} 无法确定持仓代码：Holding {record._holding_Id}。");
            }

            if (String.IsNullOrWhiteSpace(record.DestAccount))
                throw new InvalidOperationException($"投资收益记录 {record.Id} 未关联持仓：DestAccount 为空。");

            var code = record.DestAccount;
            if (record.Reason is "股息" or "税费")
            {
                // IBKR cash details identify the security as SYMBOL(ISIN), followed by the payment description.
                var security = Regex.Match(code, @"^(?<symbol>[^\s()]+)\([A-Z]{2}[A-Z0-9]{9}\d\)(?:\s|$)");
                if (security.Success)
                    code = security.Groups["symbol"].Value;
            }

            if (holdingNames.TryGetValue((record._account_Id, code), out var display))
                return record.Reason is "股息" or "应计股息" or "手续费" or "税费" or "债息" ? code : display;
            if (record.Reason == "股息")
                throw new InvalidOperationException($"投资收益记录 {record.Id} 无法确定股息对应的证券代码。");
            return record.DestAccount;
        }

        private static string BuildInvestmentReasonKey(Record record)
        {
            var reason = record.Reason.Trim();
            if (String.IsNullOrWhiteSpace(reason))
                return "未分类";

            return reason switch
            {
                "应计利息" => "利息",
                "\u5e94\u8ba1\u80a1\u606f" => "\u80a1\u606f",
                "\u5e94\u8ba1\u7ecf\u7eaa\u5546\u5229\u606f" => "\u73b0\u91d1\u5229\u606f",
                "\u5e94\u8ba1\u73b0\u91d1\u5229\u606f" => "\u73b0\u91d1\u5229\u606f",
                "\u5e94\u8ba1\u503a\u5238\u5229\u606f" => "\u503a\u5238\u5229\u606f",
                "\u4ee3\u66ff\u80a1\u606f\u7684\u652f\u4ed8" => "\u80a1\u606f",
                "\u652f\u4ed8\u548c\u6536\u5230\u7684\u7ecf\u7eaa\u5546\u5229\u606f" => "\u73b0\u91d1\u5229\u606f",
                "\u652f\u4ed8\u548c\u6536\u5230\u7684\u503a\u5238\u5229\u606f" => "\u503a\u5238\u5229\u606f",
                "\u4ea4\u6613\u4ef7\u683c\u5f71\u54cd" => "\u6301\u4ed3\u4ef7\u683c\u53d8\u52a8",
                "\u5176\u5b83\u5916\u6c47\u6362\u7b97" => "\u5916\u6c47\u6362\u7b97\u6536\u76ca/\u635f\u5931",
                "\u73b0\u91d1\u5916\u6c47\u6362\u7b97\u6536\u76ca/\u635f\u5931" => "\u5916\u6c47\u6362\u7b97\u6536\u76ca/\u635f\u5931",
                _ => reason
            };
        }

        private static List<InvestmentAccountStatistics> BuildInvestmentAccountStatistics(
            Dictionary<int, string> accounts,
            IEnumerable<int> investmentAccountIds,
            List<Record> investmentRecords,
            DateTime today,
            Dictionary<CurrencyType, decimal> exchangeRates,
            Func<Record, string> holdingKey)
        {
            var investmentAccounts = investmentAccountIds
                .Select(accountId =>
                {
                    var accountName = accounts.TryGetValue(accountId, out var name) ? name : $"Account {accountId}";
                    return new
                    {
                        AccountId = accountId,
                        AccountName = accountName,
                        AccountType = GetAccountType(accountName)
                    };
                })
                .OrderBy(account => account.AccountType)
                .ThenBy(account => account.AccountName)
                .ToList();

            var statistics = new List<InvestmentAccountStatistics>
            {
                BuildInvestmentAccountStatistic("所有账户", investmentRecords, today, exchangeRates, holdingKey)
            };

            foreach (var group in investmentAccounts
                .GroupBy(account => account.AccountType, StringComparer.OrdinalIgnoreCase)
                .OrderBy(group => group.Key))
            {
                var groupAccounts = group
                    .OrderBy(account => account.AccountName)
                    .ToList();
                if (groupAccounts.Count > 1)
                {
                    var accountIds = groupAccounts.Select(account => account.AccountId).ToHashSet();
                    var accountRecords = investmentRecords
                        .Where(record => accountIds.Contains(record._account_Id))
                        .ToList();
                    statistics.Add(BuildInvestmentAccountStatistic(
                        BuildAccountTypeDisplayName(group.Key),
                        accountRecords,
                        today,
                        exchangeRates,
                        holdingKey));
                }

                foreach (var account in groupAccounts)
                {
                    var accountRecords = investmentRecords
                        .Where(record => record._account_Id == account.AccountId)
                        .ToList();
                    var statistic = BuildInvestmentAccountStatistic(
                        account.AccountName,
                        accountRecords,
                        today,
                        exchangeRates,
                        holdingKey);
                    statistics.Add(statistic);
                }
            }

            return statistics;
        }

        private static InvestmentAccountStatistics BuildInvestmentAccountStatistic(
            string displayName,
            List<Record> records,
            DateTime today,
            Dictionary<CurrencyType, decimal> exchangeRates,
            Func<Record, string> holdingKey)
        {
            return new InvestmentAccountStatistics
            {
                DisplayName = displayName,
                ByReason = BuildInvestmentStatistics(
                    records,
                    today,
                    exchangeRates,
                    BuildInvestmentReasonKey),
                ByHolding = BuildInvestmentStatistics(
                    records,
                    today,
                    exchangeRates,
                    holdingKey)
            };
        }

        private static string GetAccountType(string accountName)
        {
            var normalized = accountName.Trim();
            var separatorIndex = normalized.IndexOf('_');
            return separatorIndex > 0 ? normalized[..separatorIndex] : normalized;
        }

        private static string BuildAccountTypeDisplayName(string accountType)
        {
            return String.IsNullOrWhiteSpace(accountType)
                ? "未分类账户"
                : $"{accountType} 账户";
        }

        private static string NormalizeInternalCardNoForStorage(string value)
        {
            return Regex.Replace(value.Trim(), @"\s+", "");
        }

        private static HashSet<string> ExtractAccountTypesFromTexts(List<string> texts, List<string> accountTypes)
        {
            var result = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var accountType in accountTypes)
            {
                var escapedType = Regex.Escape(accountType);
                if (texts.Any(text => Regex.IsMatch(
                        text,
                        $@"(^|[^A-Za-z0-9]){escapedType}\s*[-_:]",
                        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)))
                    result.Add(accountType);
            }

            return result;
        }

        private static InternalCardNoMatchDetail? FindInternalCardNoMatch(string cardNo, List<string> texts)
        {
            var cardToken = NormalizeInternalCardToken(cardNo);
            var cardDigits = NormalizeInternalCardDigits(cardNo);
            if (cardToken.Length < 3 && cardDigits.Length < 3)
                return null;

            foreach (var text in texts)
            {
                var textToken = NormalizeInternalCardToken(text);
                if (cardToken.Length >= 3 && textToken.Contains(cardToken, StringComparison.Ordinal))
                    return new InternalCardNoMatchDetail(text, "normalized token contains full card number");

                var textDigits = NormalizeInternalCardDigits(text);
                if (cardDigits.Length >= 3 && textDigits.Contains(cardDigits, StringComparison.Ordinal))
                    return new InternalCardNoMatchDetail(text, "digits contain full card number");

                foreach (Match match in Regex.Matches(text, @"\d{3,}", RegexOptions.CultureInvariant))
                {
                    var digits = match.Value;
                    if (cardDigits.EndsWith(digits, StringComparison.Ordinal))
                        return new InternalCardNoMatchDetail(text, $"text digits {digits} match card suffix");
                }
            }

            return null;
        }

        private static List<InternalCardNoCandidate> PreferKnownAccountMatches(List<InternalCardNoCandidate> matches)
        {
            var knownMatches = matches
                .Where(match => !IsUndeterminedAccount(match.Account))
                .ToList();
            return knownMatches.Count > 0 ? knownMatches : matches;
        }

        private static bool IsUndeterminedAccount(Account account)
        {
            return account.usage == AccountUsage.Undetermined;
        }

        private static string NormalizeInternalCardToken(string value)
        {
            return Regex.Replace(value, @"[^A-Za-z0-9]", "").ToUpperInvariant();
        }

        private static string NormalizeInternalCardDigits(string value)
        {
            return Regex.Replace(value, @"\D", "");
        }

        private static void LogAccountInternalCardNoKnown(string action, AccountInternalId internalId, Account account, string cardNo)
        {
            if (String.IsNullOrWhiteSpace(internalId.sourceText))
                return;

            Console.WriteLine(
                $"Internal card {action}: source=\"{NormalizeLogText(internalId.sourceText)}\"; account={account.name}; cardNo={cardNo}; currency={internalId.currencyType?.ToString() ?? ""}");
        }

        private static void LogInternalCardNoMatch(string? matchContext, InternalCardNoCandidate candidate, List<string> allTexts)
        {
            var source = String.IsNullOrWhiteSpace(matchContext)
                ? "unspecified"
                : NormalizeLogText(matchContext);
            Console.WriteLine(
                $"Internal card match: source=\"{source}\"; account={candidate.Account.name}; cardNo={candidate.InternalId.cardNo}; matchedText=\"{NormalizeLogText(candidate.Match.Text)}\"; match={candidate.Match.MatchReason}; allText=\"{NormalizeLogText(String.Join(" | ", allTexts))}\"");
        }

        private static string NormalizeLogText(string text)
        {
            return Regex.Replace(text, @"\s+", " ").Trim().Replace("\"", "'");
        }

        private sealed record InternalCardNoCandidate(
            AccountInternalId InternalId,
            Account Account,
            string AccountType,
            InternalCardNoMatchDetail Match);

        private sealed record InternalCardNoMatchDetail(string Text, string MatchReason);

        private static InvestmentStatistics BuildInvestmentStatistics(
            List<Record> records,
            DateTime today,
            Dictionary<CurrencyType, decimal> exchangeRates,
            Func<Record, string> keySelector)
        {
            var end = today.Date.AddDays(1);
            return new InvestmentStatistics
            {
                Periods =
                [
                    BuildInvestmentStatisticsPeriod("过去一个月", records, today.Date.AddMonths(-1), end, exchangeRates, keySelector),
                    BuildInvestmentStatisticsPeriod("年初至今", records, new DateTime(today.Year, 1, 1), end, exchangeRates, keySelector)
                ]
            };
        }

        private static InvestmentStatisticsPeriod BuildInvestmentStatisticsPeriod(
            string title,
            List<Record> records,
            DateTime start,
            DateTime end,
            Dictionary<CurrencyType, decimal> exchangeRates,
            Func<Record, string> keySelector)
        {
            var usdRates = exchangeRates.TryGetValue(CurrencyType.USD, out var usdToRmb) && usdToRmb > 0
                ? exchangeRates.ToDictionary(pair => pair.Key, pair => pair.Value / usdToRmb)
                : new Dictionary<CurrencyType, decimal>();
            usdRates[CurrencyType.USD] = 1m;
            var items = records
                .Where(record => record.date >= start && record.date < end && record.v != 0)
                .GroupBy(keySelector)
                .Select(group =>
                {
                    var usdAmounts = group.Select(record => usdRates.TryGetValue(record.t, out var rate)
                        ? (decimal?)Currency.RoundMoney(record.v * rate) : null).ToList();
                    return new InvestmentStatisticsItem
                    {
                        Name = group.Key,
                        Total = Currency.RoundMoney(group
                            .Select(record => TryConvertToRmb(record.v, record.t, exchangeRates))
                            .Where(value => value.HasValue)
                            .Sum(value => value!.Value)),
                        TotalUsd = usdAmounts.All(value => value.HasValue) ? usdAmounts.Sum(value => value!.Value) : null
                    };
                })
                .Where(item => item.Total != 0 || item.TotalUsd != 0)
                .OrderByDescending(item => item.Total)
                .ThenBy(item => item.Name)
                .ToList();
            return new InvestmentStatisticsPeriod
            {
                Title = title,
                Items = items,
                Total = Currency.RoundMoney(items.Sum(item => item.Total)),
                TotalUsd = items.All(item => item.TotalUsd.HasValue) ? items.Sum(item => item.TotalUsd!.Value) : null
            };
        }

        public DatabaseCleanupResult CleanVolatileData(int? cleanToSnapshotId = null)
        {
            var beforeCounts = ReadCleanupCounts();
            ExecuteLockedTransaction(() =>
            {
                var identifiers = ReadAccountIdentifierPreservationItems();
                var plaidItems = ReadPlaidItemPreservationItems();
                if (cleanToSnapshotId.HasValue)
                    CleanToSnapshotCore(cleanToSnapshotId.Value);
                else
                    CleanToStartSnapshotCore();
                if (!identifiers.SequenceEqual(ReadAccountIdentifierPreservationItems()))
                    throw new InvalidOperationException("Database cleanup must not change AccountInternalIds rows.");
                if (!plaidItems.SequenceEqual(ReadPlaidItemPreservationItems()))
                    throw new InvalidOperationException("Database cleanup must not change PlaidItems rows.");
                ProcessAllocatedExpenseDirtyRecordsCore();
            });

            return new DatabaseCleanupResult(
                beforeCounts,
                ReadCleanupCounts(),
                db.Queryable<StatementImport>()
                    .OrderBy(it => it.provider)
                    .OrderBy(it => it.time)
                    .ToList());
        }

        private List<(int, string, string, CurrencyType?, int?)> ReadAccountIdentifierPreservationItems() =>
            db.Queryable<AccountInternalId>().OrderBy(item => item.Id).ToList()
                .Select(item => (item.Id, item.cardNo, item.desc, item.currencyType, item._account_Id)).ToList();

        private List<(int, PlaidEnvironment, string, string, string?, string?, DateTime, DateTime, int?)> ReadPlaidItemPreservationItems() =>
            db.Queryable<PlaidItem>().OrderBy(item => item.Id).ToList()
                .Select(item => (item.Id, item.environment, item.itemId, item.accessToken,
                    item.institutionId, item.institutionName, item.createdAtUtc, item.updateTimeUtc, item._account_Id)).ToList();

        private void CleanToStartSnapshotCore()
        {
            var fixedRateIds = GetFixedRateHistoryIds();
            db.Deleteable<RateHistory>().Where(r => !fixedRateIds.Contains(r.Id)).ExecuteCommand();
            var startSnapshot = GetStartSnapshot();
            CleanSnapshotsAfterStartSnapshot(startSnapshot);
            ClearAllRecordMatches();
            db.Deleteable<Record>().ExecuteCommand();
            db.Ado.ExecuteCommand("""
                delete from `StatementImports`
                where `statementKey` <> ''
                """);
            if (startSnapshot is null)
            {
                db.Deleteable<Holding>().ExecuteCommand();
                return;
            }

            RestoreCurrentStateFromSnapshot(ReadSnapshotData(startSnapshot));
        }

        private Snapshot? GetStartSnapshot()
        {
            return db.Queryable<Snapshot>()
                .Where(snapshot => snapshot.source == SnapshotSource.Start)
                .OrderBy(snapshot => snapshot.Id)
                .First();
        }

        private void CleanSnapshotsAfterStartSnapshot(Snapshot? startSnapshot)
        {
            if (startSnapshot is null)
            {
                db.Deleteable<SnapshotItem>().ExecuteCommand();
                db.Deleteable<Snapshot>().ExecuteCommand();
                return;
            }

            db.Ado.ExecuteCommand("""
                delete from `SnapshotItems`
                where `_snapshot_Id` <> @snapshotId
                """,
                new SugarParameter("@snapshotId", startSnapshot.Id));
            db.Ado.ExecuteCommand("""
                delete from `Snapshots`
                where `Id` <> @snapshotId
                """,
                new SugarParameter("@snapshotId", startSnapshot.Id));
        }

        private void CleanToSnapshotCore(int snapshotId)
        {
            var snapshot = db.Queryable<Snapshot>()
                .Where(it => it.Id == snapshotId)
                .First();
            if (snapshot is null)
                throw new InvalidOperationException($"Snapshot not found: {snapshotId}");
            if (snapshot.maxStatementImportId < 0)
                throw new InvalidOperationException($"Snapshot does not have a valid import revision: {snapshotId}");

            var snapshotData = ReadSnapshotData(snapshot);
            DeleteSnapshotsAfter(snapshot);
            ClearAllRecordMatches();
            db.Ado.ExecuteCommand("""
                delete from `Records`
                where `_statementImport_Id` > @maxStatementImportId
                """,
                new SugarParameter("@maxStatementImportId", snapshot.maxStatementImportId));
            db.Ado.ExecuteCommand("""
                delete from `StatementImports`
                where `Id` > @maxStatementImportId
                """,
                new SugarParameter("@maxStatementImportId", snapshot.maxStatementImportId));
            RestoreCurrentStateFromSnapshot(snapshotData);
        }

        private void DeleteSnapshotsAfter(Snapshot snapshot)
        {
            db.Ado.ExecuteCommand("""
                delete snapshotItem
                from `SnapshotItems` snapshotItem
                join `Snapshots` snapshot
                    on snapshotItem.`_snapshot_Id` = snapshot.`Id`
                where snapshot.`maxStatementImportId` > @maxStatementImportId
                    or (
                        snapshot.`maxStatementImportId` = @maxStatementImportId
                        and snapshot.`Id` > @snapshotId
                    )
                """,
                new SugarParameter("@maxStatementImportId", snapshot.maxStatementImportId),
                new SugarParameter("@snapshotId", snapshot.Id));
            db.Ado.ExecuteCommand("""
                delete from `Snapshots`
                where `maxStatementImportId` > @maxStatementImportId
                    or (
                        `maxStatementImportId` = @maxStatementImportId
                        and `Id` > @snapshotId
                    )
                """,
                new SugarParameter("@maxStatementImportId", snapshot.maxStatementImportId),
                new SugarParameter("@snapshotId", snapshot.Id));
        }

        private void RestoreCurrentStateFromSnapshot(SnapshotData snapshot)
        {
            var holdings = snapshot.Holdings
                .Select(CreateHoldingFromSnapshot)
                .ToList();
            ValidateRestoredHoldings(snapshot, holdings);
            RestoreHoldingsFromSnapshot(snapshot, holdings);
            ValidateCurrentBalancesMatchSnapshot(snapshot);
        }

        private static Holding CreateHoldingFromSnapshot(SnapshotHoldingData snapshotHolding)
        {
            var holding = new Holding
            {
                Id = snapshotHolding.HoldingId,
                _account_Id = snapshotHolding.AccountId,
                code = snapshotHolding.Code,
                holdingType = snapshotHolding.HoldingType,
                quantity = snapshotHolding.Quantity,
                _currentPrice_v = snapshotHolding.CurrentPrice.v,
                _currentPrice_t = snapshotHolding.CurrentPrice.t,
                displayText = snapshotHolding.DisplayText,
                desc = snapshotHolding.Description
            };
            if (holding.totalPrice != snapshotHolding.TotalPrice)
            {
                throw new InvalidOperationException(
                    $"Snapshot holding total mismatch: account={snapshotHolding.AccountName}, code={snapshotHolding.Code}, type={snapshotHolding.HoldingType}, snapshot={snapshotHolding.TotalPrice.v}/{snapshotHolding.TotalPrice.t}, restored={holding.totalPrice.v}/{holding.totalPrice.t}");
            }

            return holding;
        }

        private void RestoreHoldingsFromSnapshot(SnapshotData snapshot, List<Holding> snapshotHoldings)
        {
            var existingHoldings = db.Queryable<Holding>().ToList();
            var affectedAccountIds = existingHoldings
                .Select(holding => holding._account_Id)
                .Concat(snapshot.AccountBalances.Select(balance => balance.AccountId))
                .Concat(snapshotHoldings.Select(holding => holding._account_Id))
                .ToHashSet();
            var usedHoldingIds = new HashSet<int>();

            foreach (var snapshotHolding in snapshotHoldings)
            {
                var existing = snapshotHolding.Id > 0
                    ? existingHoldings.FirstOrDefault(holding => holding.Id == snapshotHolding.Id)
                    : null;
                existing ??= existingHoldings.FirstOrDefault(holding =>
                    holding._account_Id == snapshotHolding._account_Id
                    && holding.code == snapshotHolding.code
                    && holding.holdingType == snapshotHolding.holdingType);

                if (existing is null)
                {
                    InsertSnapshotHolding(snapshotHolding);
                    usedHoldingIds.Add(snapshotHolding.Id);
                    continue;
                }

                existing._account_Id = snapshotHolding._account_Id;
                existing.code = snapshotHolding.code;
                existing.holdingType = snapshotHolding.holdingType;
                existing.quantity = snapshotHolding.quantity;
                existing._currentPrice_v = snapshotHolding._currentPrice_v;
                existing._currentPrice_t = snapshotHolding._currentPrice_t;
                existing.displayText = snapshotHolding.displayText;
                existing.desc = snapshotHolding.desc;
                db.Updateable(existing).ExecuteCommand();
                usedHoldingIds.Add(existing.Id);
            }

            var referencedHoldingIds = db.Queryable<Record>()
                .Select(record => record._holding_Id)
                .ToList()
                .ToHashSet();
            foreach (var staleHolding in existingHoldings.Where(holding => !usedHoldingIds.Contains(holding.Id)))
            {
                if (referencedHoldingIds.Contains(staleHolding.Id))
                {
                    staleHolding.quantity = Holding.IsSingleValueAsset(staleHolding.holdingType) ? 1 : 0;
                    staleHolding.currentPrice = new Currency(0, staleHolding.currentPrice.t);
                    db.Updateable(staleHolding).ExecuteCommand();
                    continue;
                }

                db.Deleteable<Holding>()
                    .Where(holding => holding.Id == staleHolding.Id)
                    .ExecuteCommand();
            }

            foreach (var accountId in affectedAccountIds)
                ValidateAccountBalancesFromHoldings(accountId);
        }

        private void InsertSnapshotHolding(Holding holding)
        {
            if (holding.Id <= 0)
            {
                holding.Id = db.Insertable(holding).ExecuteReturnIdentity();
                return;
            }

            db.Ado.ExecuteCommand("""
                insert into `Holdings`
                    (`Id`, `code`, `holdingType`, `quantity`, `desc`, `displayText`, `_currentPrice_v`, `_currentPrice_t`, `_account_Id`)
                values
                    (@id, @code, @holdingType, @quantity, @desc, @displayText, @currentPriceValue, @currentPriceCurrency, @accountId)
                """,
                new SugarParameter("@id", holding.Id),
                new SugarParameter("@code", holding.code),
                new SugarParameter("@holdingType", holding.holdingType.ToString()),
                new SugarParameter("@quantity", holding.quantity),
                new SugarParameter("@desc", holding.desc),
                new SugarParameter("@displayText", holding.displayText),
                new SugarParameter("@currentPriceValue", holding.currentPrice.v),
                new SugarParameter("@currentPriceCurrency", holding.currentPrice.t.ToString()),
                new SugarParameter("@accountId", holding._account_Id));
        }

        private static void ValidateRestoredHoldings(SnapshotData snapshot, List<Holding> holdings)
        {
            var balanceSums = snapshot.AccountBalances
                .GroupBy(balance => (balance.AccountId, balance.CurrencyType))
                .ToDictionary(group => group.Key, group => NormalizeBalanceAmount(group.Key.CurrencyType, group.Sum(balance => balance.Amount)));
            var holdingSums = holdings
                .GroupBy(holding => (holding._account_Id, holding.currentPrice.t))
                .ToDictionary(group => group.Key, group => NormalizeBalanceAmount(group.Key.t, group.Sum(holding => holding.totalPrice.v)));
            foreach (var key in balanceSums.Keys.Union(holdingSums.Keys))
            {
                var balance = balanceSums.TryGetValue(key, out var balanceValue) ? balanceValue : 0;
                var holding = holdingSums.TryGetValue(key, out var holdingValue) ? holdingValue : 0;
                if (balance != holding)
                {
                    throw new InvalidOperationException(
                        $"Snapshot holding balance mismatch: accountId={key.Item1}, currency={key.Item2}, snapshotBalance={balance}, holdings={holding}");
                }
            }
        }

        private void ValidateCurrentBalancesMatchSnapshot(SnapshotData snapshot)
        {
            var expected = snapshot.AccountBalances
                .GroupBy(balance => (balance.AccountId, balance.CurrencyType))
                .ToDictionary(group => group.Key, group => NormalizeBalanceAmount(group.Key.CurrencyType, group.Sum(balance => balance.Amount)));
            var actual = db.Queryable<AccountBalance>()
                .ToList()
                .GroupBy(balance => (balance._account_Id, balance.t))
                .ToDictionary(group => group.Key, group => NormalizeBalanceAmount(group.Key.t, group.Sum(balance => balance.v)));
            foreach (var key in expected.Keys.Union(actual.Keys))
            {
                var expectedValue = expected.TryGetValue(key, out var expectedBalance) ? expectedBalance : 0;
                var actualValue = actual.TryGetValue(key, out var actualBalance) ? actualBalance : 0;
                if (expectedValue != actualValue)
                {
                    throw new InvalidOperationException(
                        $"Restored account balance mismatch: accountId={key.Item1}, currency={key.Item2}, snapshot={expectedValue}, current={actualValue}");
                }
            }
        }

        public void CleanWiseImportedData()
        {
            ExecuteLockedTransaction(() =>
            {
                var wiseAccount = GetAccountByName("WISE");
                ClearRecordMatchesForStatementProvider(StatementImportProvider.WiseApi);
                var wiseImportIds = db.Queryable<StatementImport>()
                    .Where(import => import.provider == StatementImportProvider.WiseApi && import.statementKey != "")
                    .Select(import => import.Id)
                    .ToList();
                var wiseRecords = wiseImportIds.Count == 0
                    ? []
                    : db.Queryable<Record>()
                        .Where(record => wiseImportIds.Contains(record._statementImport_Id))
                        .ToList();
                foreach (var record in wiseRecords)
                    ApplyRecordDeltaToHolding(record, -1);

                if (wiseImportIds.Count > 0)
                    db.Deleteable<Record>().Where(record => wiseImportIds.Contains(record._statementImport_Id)).ExecuteCommand();
                DeleteUnreferencedAccountHoldings(wiseAccount.Id);
                ValidateAccountBalancesFromHoldings(wiseAccount.Id);
                if (wiseImportIds.Count > 0)
                    db.Deleteable<StatementImport>().In(wiseImportIds).ExecuteCommand();

                ProcessAllocatedExpenseDirtyRecordsCore();
            });
        }

        private void DeleteUnreferencedAccountHoldings(int accountId)
        {
            var referencedHoldingIds = db.Queryable<Record>()
                .Where(record => record._account_Id == accountId)
                .Select(record => record._holding_Id)
                .ToList()
                .ToHashSet();
            var deleteIds = db.Queryable<Holding>()
                .Where(holding => holding._account_Id == accountId)
                .ToList()
                .Where(holding => !referencedHoldingIds.Contains(holding.Id))
                .Select(holding => holding.Id)
                .ToList();
            if (deleteIds.Count > 0)
                db.Deleteable<Holding>().In(deleteIds).ExecuteCommand();
        }

        private void ClearAllRecordMatches()
        {
            db.Ado.ExecuteCommand("""
                update `Records`
                set `matchedRecordId` = null,
                    `matchedRecordReason` = ''
                where `matchedRecordId` is not null
                    or `matchedRecordReason` <> ''
                """);
        }

        private void ClearRecordMatchesForStatementProvider(StatementImportProvider provider)
        {
            db.Ado.ExecuteCommand("""
                update `Records` record
                left join `Records` matchedRecord
                    on record.`matchedRecordId` = matchedRecord.`Id`
                left join `StatementImports` recordImport
                    on record.`_statementImport_Id` = recordImport.`Id`
                left join `StatementImports` matchedImport
                    on matchedRecord.`_statementImport_Id` = matchedImport.`Id`
                set record.`matchedRecordId` = null,
                    record.`matchedRecordReason` = ''
                where recordImport.`provider` = @provider
                    or matchedImport.`provider` = @provider
                """,
                new SugarParameter("@provider", provider.ToString()));
        }

        private Dictionary<string, int> ReadCleanupCounts()
        {
            return new Dictionary<string, int>
            {
                ["Accounts"] = db.Queryable<Account>().Count(),
                ["AccountInternalIds"] = db.Queryable<AccountInternalId>().Count(),
                ["destAccountRules"] = db.Queryable<DestAccountRule>().Count(),
                ["AccountBalances"] = db.Queryable<AccountBalance>().Count(),
                ["StatementImports"] = db.Queryable<StatementImport>().Count(),
                ["Records"] = db.Queryable<Record>().Count(),
                ["Holdings"] = db.Queryable<Holding>().Count(),
                ["Snapshots"] = db.Queryable<Snapshot>().Count(),
                ["SnapshotItems"] = db.Queryable<SnapshotItem>().Count()
            };
        }

        internal List<(string Code, HoldingType HoldingType)> GetMarketPriceTargets() => db.Queryable<Holding>()
            .Where(holding => holding.quantity != 0 && (holding.holdingType == HoldingType.NASDAQ
                || holding.holdingType == HoldingType.ARCA || holding.holdingType == HoldingType.SHANGHAI
                || holding.holdingType == HoldingType.Crypto))
            .Select(holding => new { holding.code, holding.holdingType }).ToList()
            .Select(holding => (Code: holding.holdingType == HoldingType.Crypto
                ? KrakenPubUtil.GetBaseAsset(holding.code) : holding.code, HoldingType: holding.holdingType))
            .Distinct().OrderBy(target => target.Code).ToList();

        // The first inserted quote for each source and currency is fixed data.
        private List<int> GetFixedRateHistoryIds() => db.Queryable<RateHistory>()
            .GroupBy(r => new { r.source, r.currency })
            .Select(r => SqlFunc.AggregateMin(r.Id)).ToList();

        internal Dictionary<CurrencyType, DateTime> GetLatestCompleteExchangeRateTimes(RateSource source)
        {
            return db.Queryable<RateHistory>().Where(r => r.source == source
                    && r.exchangeRateToRmb > 0 && r.exchangeRateFromRmb > 0)
                .GroupBy(r => r.currency)
                .Select(r => new { Currency = r.currency, Time = SqlFunc.AggregateMax(r.rateDate) })
                .ToList().ToDictionary(r => r.Currency, r => r.Time);
        }

        internal List<RateHistory> GetRateHistory(params RateSource[] sources)
            => db.Queryable<RateHistory>().Where(rate => sources.Contains(rate.source))
                .OrderBy(rate => rate.rateDate).ToList();

        internal void SaveRateHistory(IReadOnlyList<RateHistory> rates, bool completeMissingGross = false)
            => ExecuteLockedTransaction(() => SaveRateHistoryCore(rates, completeMissingGross));

        internal void SaveIFastRateHistory(IReadOnlyList<RateHistory> rates, IReadOnlyList<RateHistory> corrections)
        {
            ExecuteLockedTransaction(() =>
            {
                // Keep the original ID (including a fixed baseline) when confirmation corrects a forecast.
                foreach (var correction in corrections)
                    db.Updateable(correction).UpdateColumns(item => new
                        { item.rateDate, item.grossRate, item.fetchedAt }).ExecuteCommand();
                SaveRateHistoryCore(rates, completeMissingGross: true);
            });
        }

        private void SaveRateHistoryCore(IReadOnlyList<RateHistory> rates, bool completeMissingGross)
        {
            foreach (var rate in rates)
            {
                foreach (var value in new[] { rate.exchangeRateToRmb, rate.exchangeRateFromRmb }.OfType<decimal>())
                {
                    if (value <= 0)
                        throw new InvalidOperationException($"Invalid exchange rate: {rate.source}/{rate.currency} {rate.rateDate:O}.");
                    MySqlDecimalColumnTypes.ValidateCurrencyValue(value, nameof(RateHistory));
                }
                if (rate.exchangeRateToRmb.HasValue != rate.exchangeRateFromRmb.HasValue)
                    continue;
                var existing = db.Queryable<RateHistory>().Where(r => r.source == rate.source
                    && r.currency == rate.currency && r.rateDate == rate.rateDate).First();
                if (existing is null)
                    db.Insertable(rate).ExecuteCommand();
                else if (MergeRateHistoryValues(existing, rate, completeMissingGross))
                    db.Updateable(existing).UpdateColumns(item => new
                        { item.exchangeRateToRmb, item.exchangeRateFromRmb, item.grossRate, item.fetchedAt }).ExecuteCommand();
            }
        }

        internal static bool MergeRateHistoryValues(RateHistory existing, RateHistory rate, bool completeMissingGross = false)
        {
            if (existing.exchangeRateToRmb.HasValue && rate.exchangeRateToRmb.HasValue && existing.exchangeRateToRmb != rate.exchangeRateToRmb
                || existing.exchangeRateFromRmb.HasValue && rate.exchangeRateFromRmb.HasValue && existing.exchangeRateFromRmb != rate.exchangeRateFromRmb
                || existing.aer != rate.aer || existing.grossRate != rate.grossRate
                    && (!completeMissingGross || existing.grossRate.HasValue && rate.grossRate.HasValue))
                throw new InvalidOperationException($"Conflicting rate history: {rate.source}, {rate.currency}, {rate.rateDate:O}.");
            var completeExchangeRate = existing.exchangeRateToRmb is null && rate.exchangeRateToRmb.HasValue
                || existing.exchangeRateFromRmb is null && rate.exchangeRateFromRmb.HasValue;
            var completeGross = completeMissingGross && existing.grossRate is null && rate.grossRate.HasValue;
            // Return the stored pair to the caller so progress includes sides completed by this import.
            rate.exchangeRateToRmb ??= existing.exchangeRateToRmb;
            rate.exchangeRateFromRmb ??= existing.exchangeRateFromRmb;
            existing.exchangeRateToRmb = rate.exchangeRateToRmb;
            existing.exchangeRateFromRmb = rate.exchangeRateFromRmb;
            if (completeExchangeRate && rate.fetchedAt > existing.fetchedAt) existing.fetchedAt = rate.fetchedAt;
            // Preserve the existing iFast rule: only fill missing Gross, never erase it.
            if (completeGross) existing.grossRate = rate.grossRate;
            return completeExchangeRate || completeGross;
        }

        public List<Record> GetRecordsByStatementImport(int statementImportId)
        {
            return db.Queryable<Record>()
                .Where(record => record._statementImport_Id == statementImportId)
                .ToList();
        }

        public List<Record> GetAccountRecords(Account account)
        {
            var postingAccount = GetPostingAccount(account);
            return db.Queryable<Record>().Where(record => record._account_Id == postingAccount.Id).ToList();
        }

        public List<Record> GetStatementRecords(StatementImportProvider provider, DateTime start, DateTime end)
        {
            var importIds = db.Queryable<StatementImport>()
                .Where(statementImport => statementImport.provider == provider)
                .Select(statementImport => statementImport.Id)
                .ToList();
            if (importIds.Count == 0)
                return [];

            return db.Queryable<Record>()
                .Where(record => importIds.Contains(record._statementImport_Id)
                    && record.date >= start
                    && record.date < end)
                .ToList();
        }

        public List<Record> GetStatementRecords(StatementImportProvider provider, Account account, DateTime start, DateTime end)
        {
            var postingAccount = GetPostingAccount(account);
            return db.Queryable<Record>()
                .Where(record => record._account_Id == postingAccount.Id && record.date >= start && record.date < end
                    && SqlFunc.Subqueryable<StatementImport>().Where(import => import.Id == record._statementImport_Id
                        && import.provider == provider).Any())
                .ToList();
        }

        public Record? GetICBCSIMCompensationAnchor(Record compensation)
        {
            // A cross-day gap may start before the queried SMS range; fetch only its preceding balance anchor.
            return db.Queryable<Record>()
                .Where(record => record._account_Id == compensation._account_Id && record.t == compensation.t
                    && record.Id < compensation.Id && !record.Source.Contains("ICBCSIMCompensation")
                    && SqlFunc.Subqueryable<StatementImport>().Where(import => import.Id == record._statementImport_Id
                        && import.provider == StatementImportProvider.ICBCSIMSMS).Any())
                .OrderByDescending(record => record.Id).First();
        }

        public List<Record> GetStatementRecords(StatementImportProvider provider, Account account)
        {
            var postingAccount = GetPostingAccount(account);
            var importIds = db.Queryable<StatementImport>()
                .Where(statementImport => statementImport.provider == provider)
                .Select(statementImport => statementImport.Id)
                .ToList();
            if (importIds.Count == 0)
                return [];

            return db.Queryable<Record>()
                .Where(record => importIds.Contains(record._statementImport_Id)
                    && record._account_Id == postingAccount.Id)
                .ToList();
        }

        public List<StatementImport> GetStatementImports(StatementImportProvider provider)
        {
            return db.Queryable<StatementImport>()
                .Where(statementImport => statementImport.provider == provider)
                .ToList();
        }

        public StatementImport? GetLatestStatementImport(StatementImportProvider provider)
        {
            return db.Queryable<StatementImport>()
                .Where(statementImport => statementImport.provider == provider && statementImport.statementKey != ""
                    && statementImport.statementKey != ImportSchedule.SuccessfulQueryKey)
                .OrderByDescending(statementImport => statementImport.Id).First();
        }

        public HashSet<string> GetRecordSourceCodes(string prefix)
        {
            return db.Queryable<Record>()
                .Where(record => record.Source.Contains($"code={prefix}"))
                .Select(record => record.Source)
                .ToList()
                .Select(ExtractRecordSourceCode)
                .Where(code => code.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
        }

        public bool SaveRecordSourceSupplementsOnce(
            StatementImportProvider provider,
            DateTime time,
            string statementKey,
            IEnumerable<RecordSourceSupplement> supplements,
            IEnumerable<AccountInternalId>? internalCardNos = null)
        {
            var supplementList = supplements.ToList();
            var internalCardNoList = internalCardNos?.ToList() ?? [];
            if (supplementList.Count == 0)
                return false;

            try
            {
                return ExecuteLockedTransaction(() =>
                {
                    if (IsStatementImported(provider, time, statementKey))
                        return false;

                    InsertStatementImport(provider, time, statementKey);
                    AppendRecordSourceSupplements(supplementList);

                    if (internalCardNoList.Count > 0)
                        EnsureAccountInternalCardNos(internalCardNoList);

                    return true;
                });
            }
            catch (Exception e)
            {
                if (IsDuplicateKeyException(e) && IsStatementImported(provider, time, statementKey))
                    return false;
                throw;
            }
        }

        public void AppendRecordSourceSupplements(IEnumerable<RecordSourceSupplement> supplements)
        {
            var supplementList = supplements.ToList();
            if (supplementList.Count == 0)
                return;

            var now = DateTime.Now;
            var fieldSupplementRecordIds = new List<int>();
            foreach (var supplement in supplementList)
            {
                var record = db.Queryable<Record>()
                    .Where(it => it.Id == supplement.RecordId)
                    .First();
                if (record is null)
                    throw new InvalidOperationException($"Supplement target record not found: {supplement.RecordId}");

                if (record.Source.Contains($"code={supplement.SourceCode}", StringComparison.OrdinalIgnoreCase))
                    continue;

                record.Source = AppendLimitedRecordText(record.Source, supplement.SourceAppend);
                record.updateTime = now;
                var fieldsUpdated = ApplyRecordFieldSupplement(record, supplement.FieldSupplement);
                if (fieldsUpdated)
                {
                    ValidateRecordReason(record.Reason);
                    record.allocatedExpenseCacheDirty = true;
                    fieldSupplementRecordIds.Add(record.Id);
                    db.Updateable(record)
                        .UpdateColumns(it => new
                        {
                            it.Source,
                            it.updateTime,
                            it.date,
                            it.postingDate,
                            it.DestAccount,
                            it.Reason,
                            it.isInternal,
                            it._descCurrency_v,
                            it._descCurrency_t,
                            it.allocatedExpenseCacheDirty
                        })
                        .ExecuteCommand();
                }
                else
                {
                    db.Updateable(record)
                        .UpdateColumns(it => new { it.Source, it.updateTime })
                        .ExecuteCommand();
                }
            }

            if (fieldSupplementRecordIds.Count > 0)
            {
                ApplyAutomaticExpenseAllocationForRecords(fieldSupplementRecordIds);
                ProcessAllocatedExpenseDirtyRecordsCore();
            }
        }

        private static bool ApplyRecordFieldSupplement(Record record, RecordFieldSupplement? supplement)
        {
            if (supplement is null)
                return false;

            var updated = false;
            if (supplement.Date.HasValue && record.date != supplement.Date.Value)
            {
                record.date = supplement.Date.Value;
                updated = true;
            }

            if (supplement.PostingDate.HasValue && record.postingDate != supplement.PostingDate.Value)
            {
                record.postingDate = supplement.PostingDate.Value;
                updated = true;
            }

            if (supplement.DestAccount is not null && record.DestAccount != supplement.DestAccount)
            {
                record.DestAccount = supplement.DestAccount;
                updated = true;
            }

            if (supplement.Reason is not null && record.Reason != supplement.Reason)
            {
                record.Reason = supplement.Reason;
                updated = true;
            }

            if (supplement.DescCurrency is not null && record.DescCurrency != supplement.DescCurrency)
            {
                record.DescCurrency = supplement.DescCurrency;
                updated = true;
            }

            if (supplement.IsInternal.HasValue && record.isInternal != supplement.IsInternal.Value)
            {
                record.isInternal = supplement.IsInternal.Value;
                updated = true;
            }

            return updated;
        }

        public void MarkRecordsAsRefundMatched(IEnumerable<Record> records, bool withinImportTransaction = false)
        {
            var updates = records.ToList();
            if (updates.Count == 0)
                return;

            void Mark()
            {
                var now = DateTime.Now;
                foreach (var record in updates)
                {
                    record.isRefundMatched = true;
                    record.updateTime = now;
                }

                db.Updateable(updates)
                    .UpdateColumns(record => new { record.isRefundMatched, record.updateTime })
                    .ExecuteCommand();
                ProcessAllocatedExpenseDirtyRecordsCore();
            }
            if (withinImportTransaction) Mark();
            else ExecuteLockedTransaction(Mark);
        }

        public static DateTime NormalizeStatementImportTime(DateTime time)
        {
            // Unspecified values are already local calendar dates; convert UTC instants before truncating.
            return (time.Kind == DateTimeKind.Utc ? time.ToLocalTime() : time).Date;
        }

        private static bool IsDuplicateKeyException(Exception exception)
        {
            for (var current = exception; current is not null; current = current.InnerException)
            {
                if (current.Message.Contains("Duplicate entry", StringComparison.OrdinalIgnoreCase))
                    return true;
            }

            return false;
        }

        private void DbValidateSchema()
        {
            foreach (var type in SchemaTypes)
            {
                var tableName = GetTableName(type);
                var objectType = GetDatabaseObjectType(tableName);
                if (objectType is null)
                    throw new InvalidOperationException($"Database schema mismatch: missing table {tableName}");

                var expectedObjectType = SchemaViewNames.Contains(tableName)
                    ? "VIEW"
                    : "BASE TABLE";
                if (!objectType.Equals(expectedObjectType, StringComparison.OrdinalIgnoreCase))
                {
                    throw new InvalidOperationException(
                        $"Database schema mismatch: {tableName} must be {expectedObjectType}, actual {objectType}");
                }

                var dbColumns = GetDatabaseColumnTypes(tableName);
                var codeColumns = GetColumnNames(type);

                var missingColumns = codeColumns.Except(dbColumns.Keys, StringComparer.OrdinalIgnoreCase).ToList();
                var extraColumns = dbColumns.Keys.Except(codeColumns, StringComparer.OrdinalIgnoreCase).ToList();
                if (missingColumns.Count > 0 || extraColumns.Count > 0)
                {
                    var missingText = missingColumns.Count > 0 ? String.Join(",", missingColumns) : "none";
                    var extraText = extraColumns.Count > 0 ? String.Join(",", extraColumns) : "none";
                    throw new InvalidOperationException(
                        $"Database schema mismatch: table {tableName}, missing columns [{missingText}], extra columns [{extraText}]");
                }
                ValidateEnumColumnTypes(type, tableName, dbColumns);
            }
        }

        private static void ValidateEnumColumnTypes(Type type, string tableName, IReadOnlyDictionary<string, string> dbColumns)
        {
            foreach (var property in GetColumnProperties(type))
            {
                var column = property.GetCustomAttribute<SugarColumn>();
                if (column?.ColumnDataType?.StartsWith("enum(", StringComparison.OrdinalIgnoreCase) != true) continue;
                var name = String.IsNullOrWhiteSpace(column.ColumnName) ? property.Name : column.ColumnName;
                var actual = dbColumns[name];
                // ENUM labels and their order are part of the schema; never update them automatically.
                if (!String.Equals(column.ColumnDataType, actual, StringComparison.Ordinal))
                    throw new InvalidOperationException(
                        $"Database schema mismatch: enum {tableName}.{name}, expected {column.ColumnDataType}, actual {actual}.");
            }
        }

        private string? GetDatabaseObjectType(string tableName)
        {
            var result = db.Ado.GetDataTable("""
                select `TABLE_TYPE`
                from `information_schema`.`TABLES`
                where `TABLE_SCHEMA` = database()
                    and `TABLE_NAME` = @tableName
                """,
                new SugarParameter("@tableName", tableName));
            return result.Rows.Count == 0 ? null : result.Rows[0]["TABLE_TYPE"]?.ToString();
        }

        private Dictionary<string, string> GetDatabaseColumnTypes(string tableName)
        {
            var result = db.Ado.GetDataTable("""
                select `COLUMN_NAME`, `COLUMN_TYPE`
                from `information_schema`.`COLUMNS`
                where `TABLE_SCHEMA` = database()
                    and `TABLE_NAME` = @tableName
                """,
                new SugarParameter("@tableName", tableName));
            var columns = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (System.Data.DataRow row in result.Rows)
            {
                var name = row["COLUMN_NAME"]?.ToString();
                if (!String.IsNullOrWhiteSpace(name))
                    columns.Add(name, row["COLUMN_TYPE"].ToString()!);
            }

            return columns;
        }

        private void DbValidateAccountBalancesViewDefinition()
        {
            var createView = GetViewCreateSql("AccountBalances");
            var normalized = NormalizeSqlForComparison(createView);
            var requiredFragments = new[]
            {
                "view accountbalances as select",
                "row_number() over",
                "join accounts",
                "group by",
                "accountname",
                "_account_id",
                "_currentprice_t",
                "holdingtype in ('ust','crypto','nasdaq','arca')",
                "round",
                "quantity *",
                "_currentprice_v",
                "having",
                "amount <> 0"
            };
            foreach (var fragment in requiredFragments)
            {
                if (!normalized.Contains(fragment, StringComparison.Ordinal))
                    throw new InvalidOperationException($"Database schema mismatch: AccountBalances view definition is not the expected holdings rollup.");
            }

            if (normalized.Contains("case _currentprice_t when", StringComparison.Ordinal)
                || normalized.Contains("case holdings._currentprice_t when", StringComparison.Ordinal))
                throw new InvalidOperationException("Database schema mismatch: AccountBalances view still uses hard-coded currency id mapping.");
        }

        private string GetViewCreateSql(string viewName)
        {
            var result = db.Ado.GetDataTable($"show create view `{viewName}`");
            if (result.Rows.Count == 0)
                throw new InvalidOperationException($"Database schema mismatch: missing view {viewName}");

            foreach (System.Data.DataColumn column in result.Columns)
            {
                if (String.Equals(column.ColumnName, "Create View", StringComparison.OrdinalIgnoreCase))
                    return result.Rows[0][column]?.ToString() ?? "";
            }

            throw new InvalidOperationException($"Database schema mismatch: cannot read create SQL for view {viewName}");
        }

        private static string NormalizeSqlForComparison(string sql)
        {
            return Regex.Replace(sql.Replace("`", ""), @"\s+", " ")
                .Trim()
                .ToLowerInvariant();
        }

        private void DbValidateForeignKeys()
        {
            foreach (var foreignKey in ForeignKeys)
            {
                var exists = db.Ado.GetInt("""
                    select count(*)
                    from information_schema.key_column_usage
                    where table_schema = database()
                        and constraint_name = @constraintName
                        and table_name = @tableName
                        and column_name = @columnName
                        and referenced_table_name = @referencedTableName
                        and referenced_column_name = @referencedColumnName
                    """,
                    new SugarParameter("@constraintName", foreignKey.ConstraintName),
                    new SugarParameter("@tableName", foreignKey.TableName),
                    new SugarParameter("@columnName", foreignKey.ColumnName),
                    new SugarParameter("@referencedTableName", foreignKey.ReferencedTableName),
                    new SugarParameter("@referencedColumnName", foreignKey.ReferencedColumnName)) > 0;
                if (!exists)
                {
                    throw new InvalidOperationException(
                        $"Database schema mismatch: missing foreign key {foreignKey.ConstraintName} on {foreignKey.TableName}.{foreignKey.ColumnName}");
                }
            }
        }

        private void DbValidateTriggers()
        {
            foreach (var trigger in Triggers)
            {
                var exists = db.Ado.GetInt("""
                    select count(*)
                    from information_schema.triggers
                    where trigger_schema = database()
                        and trigger_name = @triggerName
                        and event_object_table = @tableName
                        and event_manipulation = @event
                        and action_timing = @timing
                    """,
                    new SugarParameter("@triggerName", trigger.Name),
                    new SugarParameter("@tableName", trigger.TableName),
                    new SugarParameter("@event", trigger.EventName),
                    new SugarParameter("@timing", trigger.Timing)) > 0;
                if (!exists)
                {
                    throw new InvalidOperationException(
                        $"Database schema mismatch: missing trigger {trigger.Name} on {trigger.TableName}");
                }
            }
        }

        private void ValidateAccountPrimaryRelations()
        {
            var accounts = db.Queryable<Account>().ToList();
            var accountsById = accounts.ToDictionary(account => account.Id);
            foreach (var account in accounts.Where(account => account._primaryAccount_Id.HasValue))
            {
                var primaryAccountId = account._primaryAccount_Id!.Value;
                if (primaryAccountId == account.Id)
                    throw new InvalidOperationException($"Invalid account primary relation: {account.name} points to itself");

                if (!accountsById.TryGetValue(primaryAccountId, out var primaryAccount))
                    throw new InvalidOperationException($"Invalid account primary relation: {account.name} points to missing account {primaryAccountId}");

                if (primaryAccount._primaryAccount_Id.HasValue)
                    throw new InvalidOperationException($"Invalid account primary relation: primary account {primaryAccount.name} is also a supplementary account");
            }
        }

        private static string GetTableName(Type type)
        {
            if (type == typeof(Account))
                return "Accounts";
            if (type == typeof(AccountInternalId))
                return "AccountInternalIds";
            if (type == typeof(DestAccountRule))
                return "destAccountRules";
            if (type == typeof(AccountBalance))
                return "AccountBalances";
            if (type == typeof(LoginSession))
                return "LoginSessions";
            if (type == typeof(PlaidItem))
                return "PlaidItems";
            if (type == typeof(Record))
                return "Records";
            if (type == typeof(AllocatedExpenseItem))
                return "AllocatedExpenseItems";
            if (type == typeof(Holding))
                return "Holdings";
            if (type == typeof(Snapshot))
                return "Snapshots";
            if (type == typeof(SnapshotItem))
                return "SnapshotItems";
            if (type == typeof(StatementImport))
                return "StatementImports";
            return type.Name;
        }

        private static IEnumerable<PropertyInfo> GetColumnProperties(Type type) =>
            type.GetProperties(BindingFlags.Instance | BindingFlags.Public)
                .Where(property => property.GetIndexParameters().Length == 0)
                .Where(property => property.GetCustomAttribute<SugarColumn>()?.IsIgnore != true)
                .Where(property => !HasNavigateAttribute(property));

        private static HashSet<string> GetColumnNames(Type type)
        {
            return GetColumnProperties(type)
                .Select(property =>
                {
                    var column = property.GetCustomAttribute<SugarColumn>();
                    return String.IsNullOrWhiteSpace(column?.ColumnName) ? property.Name : column.ColumnName;
                })
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
        }

        private static bool HasNavigateAttribute(PropertyInfo property)
        {
            return property.GetCustomAttributes()
                .Any(attribute => attribute.GetType().Name is "Navigate" or "NavigateAttribute");
        }

        private static string GetHoldingKey(Holding holding)
        {
            return $"{holding.code}\t{holding.holdingType}";
        }

        private void ValidateBeginningAccountHoldingQuantities(
            StatementImportProvider provider,
            string statementKey,
            Account account,
            List<Holding> beginningHoldings)
        {
            account = GetAccountByName(account.name);
            var existingHoldings = db.Queryable<Holding>()
                .Where(it => it._account_Id == account.Id)
                .ToList();
            if (existingHoldings.Count == 0)
                return;

            var currentQuantities = BuildHoldingQuantityMap(existingHoldings, "current holdings");
            var beginningQuantities = BuildHoldingQuantityMap(beginningHoldings, "beginning holdings");
            ValidateHoldingQuantityMaps(
                provider,
                statementKey,
                account,
                "Beginning holding quantity mismatch",
                "current",
                currentQuantities,
                "beginning",
                beginningQuantities);
        }

        private void ValidateSavedAccountHoldingQuantities(
            StatementImportProvider provider,
            string statementKey,
            Account account,
            List<Holding> endingHoldings)
        {
            account = GetAccountByName(account.name);
            var savedHoldings = db.Queryable<Holding>()
                .Where(it => it._account_Id == account.Id)
                .ToList();
            var savedQuantities = BuildHoldingQuantityMap(savedHoldings, "saved holdings");
            var endingQuantities = BuildHoldingQuantityMap(endingHoldings, "ending holdings");
            ValidateHoldingQuantityMaps(
                provider,
                statementKey,
                account,
                "Ending holding quantity mismatch",
                "saved",
                savedQuantities,
                "ending",
                endingQuantities);
        }

        private static Dictionary<string, HoldingQuantityData> BuildHoldingQuantityMap(
            IEnumerable<Holding> holdings,
            string context)
        {
            var quantities = new Dictionary<string, HoldingQuantityData>(StringComparer.OrdinalIgnoreCase);
            foreach (var holding in holdings)
            {
                if (Holding.IsSingleValueAsset(holding.holdingType))
                    continue;

                var key = GetHoldingKey(holding);
                if (quantities.ContainsKey(key))
                    throw new InvalidOperationException($"Duplicate {context}: {holding.code}/{holding.holdingType}");

                quantities[key] = new HoldingQuantityData(holding.code, holding.holdingType, holding.quantity);
            }

            return quantities;
        }

        private static void ValidateHoldingQuantityMaps(
            StatementImportProvider provider,
            string statementKey,
            Account account,
            string message,
            string leftName,
            Dictionary<string, HoldingQuantityData> left,
            string rightName,
            Dictionary<string, HoldingQuantityData> right)
        {
            foreach (var key in left.Keys.Union(right.Keys, StringComparer.OrdinalIgnoreCase))
            {
                left.TryGetValue(key, out var leftValue);
                right.TryGetValue(key, out var rightValue);
                var code = leftValue?.Code ?? rightValue?.Code ?? key;
                var holdingType = leftValue?.HoldingType ?? rightValue?.HoldingType ?? HoldingType.NASDAQ;
                var leftQuantity = leftValue?.Quantity ?? 0;
                var rightQuantity = rightValue?.Quantity ?? 0;
                if (leftQuantity != rightQuantity)
                {
                    throw new InvalidOperationException(
                        $"{message} for {provider}: statementKey={statementKey}, account={account.name}, code={code}, type={holdingType}, {leftName}={leftQuantity}, {rightName}={rightQuantity}");
                }
            }
        }

        private void SaveAccountHoldingsCore(Account account, List<Holding> holdingList, List<AccountBalance>? expectedBalances = null)
        {
            account = GetAccountByName(account.name);

            foreach (var holding in holdingList)
            {
                NormalizeHolding(holding);
                holding.Account = account;
                holding._account_Id = account.Id;
            }

            if (expectedBalances is not null)
                ValidateAccountHoldingsBalance(account, holdingList, expectedBalances);

            var existingHoldings = db.Queryable<Holding>()
                .Where(it => it._account_Id == account.Id)
                .ToList();
            var currentKeys = holdingList.Select(GetHoldingKey)
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
            foreach (var staleHolding in existingHoldings.Where(holding => !currentKeys.Contains(GetHoldingKey(holding))))
            {
                staleHolding.quantity = Holding.IsSingleValueAsset(staleHolding.holdingType) ? 1 : 0;
                staleHolding.currentPrice = new Currency(0, staleHolding.currentPrice.t);
                db.Updateable(staleHolding).ExecuteCommand();
            }

            foreach (var holding in holdingList)
            {
                var existing = existingHoldings.FirstOrDefault(it =>
                    it.code == holding.code && it.holdingType == holding.holdingType);
                if (existing is null)
                {
                    db.Insertable(holding).ExecuteCommand();
                    continue;
                }

                existing.quantity = holding.quantity;
                existing.desc = holding.desc;
                existing.displayText = holding.displayText;
                existing._currentPrice_v = holding._currentPrice_v;
                existing._currentPrice_t = holding._currentPrice_t;
                existing._account_Id = account.Id;
                db.Updateable(existing).ExecuteCommand();
            }

            ValidateAccountBalancesFromHoldings(account);
        }

        private static void NormalizeHolding(Holding holding)
        {
            if (Holding.IsSingleValueAsset(holding.holdingType))
                holding.quantity = 1;
        }

        private void ValidateAccountHoldingsBalance(Account account, List<Holding> holdings, List<AccountBalance> accountBalances)
        {
            if (accountBalances.Count == 0)
                throw new InvalidOperationException($"Missing expected account balance for holdings: {account.name}");

            var balanceSums = accountBalances
                .GroupBy(balance => balance.t)
                .ToDictionary(group => group.Key, group => NormalizeBalanceAmount(group.Key, group.Sum(balance => balance.v)));
            var holdingSums = holdings
                .GroupBy(holding => holding.currentPrice.t)
                .ToDictionary(group => group.Key, group => NormalizeBalanceAmount(group.Key, group.Sum(holding => holding.totalPrice.v)));
            var currencies = balanceSums.Keys
                .Union(holdingSums.Keys)
                .ToList();

            foreach (var currency in currencies)
            {
                var accountBalance = balanceSums.TryGetValue(currency, out var balance) ? balance : 0;
                var holdingTotal = holdingSums.TryGetValue(currency, out var total) ? total : 0;
                if (accountBalance != holdingTotal)
                {
                    throw new InvalidOperationException(
                        $"Holding balance mismatch for {account.name}/{currency}: accountBalance={accountBalance}, holdings={holdingTotal}");
                }
            }
        }

        private sealed record SnapshotAccountBalancePayloadV1(
            int AccountId,
            string AccountName,
            string CurrencyType,
            decimal Amount);

        private sealed record SnapshotHoldingPayloadV1(
            int HoldingId,
            int AccountId,
            string AccountName,
            string Code,
            string HoldingType,
            decimal Quantity,
            decimal PriceAmount,
            string PriceCurrencyType,
            decimal TotalAmount,
            string TotalCurrencyType,
            string DisplayText,
            string Description);

        private sealed record HoldingValueRestatementItem(Holding Holding);

        private sealed record RecordBackupPayloadV1(
            int SchemaVersion,
            int Id,
            int AccountId,
            int HoldingId,
            decimal Amount,
            CurrencyType Currency,
            DateTime Date,
            DateTime? PostingDate,
            DateTime UpdateTime,
            string DestAccount,
            bool IsInternal,
            bool Fake,
            int? MatchedRecordId,
            string MatchedRecordReason,
            bool IsRefundMatched,
            decimal HoldingQuantity,
            int? ExpenseAllocationDays,
            int? ExpenseAllocationSkipDays,
            string Source,
            string Reason,
            string ReasonDetail,
            decimal? DescCurrencyAmount,
            CurrencyType? DescCurrency,
            int StatementImportId,
            StatementImportProvider StatementProvider,
            string StatementKey);

        private sealed record AssetSummaryBalanceSet(
            DateTime Date,
            DateTime? SnapshotTime,
            bool HasData,
            List<AccountBalance> Balances);

        private sealed record HoldingQuantityData(
            string Code,
            HoldingType HoldingType,
            decimal Quantity);

        private sealed record AccountCurrentBalance(
            decimal Rmb,
            bool HasMissingExchangeRate,
            List<AccountNetFlowCurrencyTotal> CurrencyTotals);

        private enum HistoricalBalanceDateBasis
        {
            TransactionDate,
            PostingDate
        }

        private sealed record ForeignKeyDefinition(
            string ConstraintName,
            string TableName,
            string ColumnName,
            string ReferencedTableName,
            string ReferencedColumnName);

        private sealed record TriggerDefinition(
            string Name,
            string TableName,
            string EventName,
            string Timing,
            string ActionStatement)
        {
            public string CreateSql => $"""
                CREATE TRIGGER `{Name}`
                {Timing} {EventName} ON `{TableName}`
                FOR EACH ROW {ActionStatement};
                """;
        }

    }

    class SnapshotData
    {
        public SnapshotData(
            Snapshot snapshot,
            List<SnapshotAccountBalanceData> accountBalances,
            List<SnapshotHoldingData> holdings)
        {
            Snapshot = snapshot;
            AccountBalances = accountBalances;
            Holdings = holdings;
        }

        public Snapshot Snapshot { get; }
        public List<SnapshotAccountBalanceData> AccountBalances { get; }
        public List<SnapshotHoldingData> Holdings { get; }
    }

    record SnapshotAccountBalanceData(
        int AccountId,
        string AccountName,
        CurrencyType CurrencyType,
        decimal Amount);

    record SnapshotHoldingData(
        int HoldingId,
        int AccountId,
        string AccountName,
        string Code,
        HoldingType HoldingType,
        decimal Quantity,
        Currency CurrentPrice,
        Currency TotalPrice,
        string DisplayText,
        string Description);

    public sealed record HistoricalAccountBalanceResult(
        DateTime Date,
        int TargetRevision,
        bool HasData,
        int? SnapshotId,
        DateTime? SnapshotTime,
        int? SnapshotRevision,
        List<AccountBalance> Balances);

    record RecordSourceSupplement(
        int RecordId,
        string SourceCode,
        string SourceAppend,
        RecordFieldSupplement? FieldSupplement = null);

    record RecordFieldSupplement(
        DateTime? Date = null,
        DateTime? PostingDate = null,
        string? DestAccount = null,
        string? Reason = null,
        Currency? DescCurrency = null,
        bool? IsInternal = null);

    class DatabaseCleanupResult
    {
        public DatabaseCleanupResult(
            Dictionary<string, int> beforeCounts,
            Dictionary<string, int> afterCounts,
            List<StatementImport> fixedStatementImports)
        {
            BeforeCounts = beforeCounts;
            AfterCounts = afterCounts;
            FixedStatementImports = fixedStatementImports;
        }

        public Dictionary<string, int> BeforeCounts { get; }
        public Dictionary<string, int> AfterCounts { get; }
        public List<StatementImport> FixedStatementImports { get; }
    }


    class StatementRecordHoldingImport
    {
        public StatementRecordHoldingImport(
            StatementImportProvider provider,
            DateTime time,
            string statementKey,
            Account holdingAccount,
            List<Record> records,
            List<Holding> holdings,
            List<AccountBalance> accountBalances,
            List<AccountBalance> beginningAccountBalances,
            List<Holding>? beginningHoldings = null,
            List<AccountInternalId>? internalCardNos = null,
            DateTime? recordDate = null,
            bool forceValidateBeginningBalances = false)
        {
            Provider = provider;
            Time = time;
            StatementKey = statementKey;
            HoldingAccount = holdingAccount;
            Records = records;
            Holdings = holdings;
            AccountBalances = accountBalances;
            BeginningAccountBalances = beginningAccountBalances;
            BeginningHoldings = beginningHoldings ?? [];
            InternalCardNos = internalCardNos ?? [];
            RecordDate = recordDate;
            ForceValidateBeginningBalances = forceValidateBeginningBalances;
        }

        public StatementImportProvider Provider { get; }
        public DateTime Time { get; }
        public string StatementKey { get; }
        public Account HoldingAccount { get; }
        public List<Record> Records { get; }
        public List<Holding> Holdings { get; }
        public List<AccountBalance> AccountBalances { get; }
        public List<AccountBalance> BeginningAccountBalances { get; }
        public List<Holding> BeginningHoldings { get; }
        public List<AccountInternalId> InternalCardNos { get; }
        public DateTime? RecordDate { get; }
        public bool ForceValidateBeginningBalances { get; }
    }
}
