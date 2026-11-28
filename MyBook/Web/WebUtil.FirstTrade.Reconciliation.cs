using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using Microsoft.VisualBasic.FileIO;

namespace MyBook;

partial class WebUtil
{
    private sealed record FirstTradeExportRow(DateTime Date, DateTime? Settlement, string Type, string Symbol,
        decimal Quantity, decimal Price, decimal Amount, string Description, string? Subaccount = null,
        string? FitId = null, decimal? Commission = null, decimal? Fees = null, decimal WithheldTax = 0,
        string? TransferToLabel = null);

    private static List<FirstTradeTransaction>? ReconcileFirstTradeSources(FirstTradeAccountCapture item)
    {
        var csv = ReadFirstTradeCsv(item.Csv);
        var (ofx, asOf) = ReadFirstTradeOfx(item);
        var type7Journals = csv.Where(r => r.Type == "OTHER" && r.Quantity != 0
                && r.Description.EndsWith("TFR from Type 7", StringComparison.OrdinalIgnoreCase))
            .Select(r => (r.Date, r.Symbol, Math.Abs(r.Quantity))).ToHashSet();
        // OFX can truncate the transfer name before the ACAT reference present in the CSV.
        var truncatedMatches = new HashSet<FirstTradeExportRow>();
        for (var i = 0; i < ofx.Count; i++)
        {
            var row = ofx[i];
            if (row.TransferToLabel is not string label) continue;
            var candidates = csv.Where(r => r.Date == row.Date && r.Amount == row.Amount && r.Quantity == 0
                && Clean(r.Description).Contains(label, StringComparison.Ordinal)).ToList();
            if (!candidates.Any(r => r.Type == "ACATS_CASH")) continue;
            if (candidates.Count != 1 || !truncatedMatches.Add(candidates[0]))
                throw new FirstTradeException("ambiguous truncated OFX ACATS transfer name");
            ofx[i] = row with { Type = "ACATS_CASH" };
        }
        var result = new List<FirstTradeTransaction>();
        var pending = false;
        var occurrences = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (var row in item.HistoryPages.SelectMany(p => p.GetProperty("items").EnumerateArray()))
        {
            var date = FirstTradeDate(FirstTradeText(row, "report_date"), "yyyy-MM-dd");
            if (date < item.HistoryFrom.Date || date > item.HistoryThrough.Date)
                throw new FirstTradeException("out-of-range history transaction");
            var type = FirstTradeText(row, "trans_str");
            if (type == "WITHDRAW") type = "WITHDRAWAL";
            var description = FirstTradeText(row, "description");
            var subaccount = FirstTradeText(row, "account_type");
            var symbol = FirstTradeText(row, "symbol", allowEmpty: true);
            var quantity = FirstTradeNumber(row, "quantity");
            var price = FirstTradeNumber(row, "trade_price");
            var amount = FirstTradeNumber(row, "amount");
            type = NormalizeFirstTradeCashType(type, description, quantity, amount);
            var tx = new FirstTradeTransaction("", date, type, description, subaccount, symbol, quantity, price, amount);
            if (subaccount is not ("Cash" or "Margin") && !IsFirstTradeType7Transfer(tx))
                throw new FirstTradeException("unsupported history subaccount");
            var csvRow = Match(csv, tx, "CSV");
            var withheldTax = csvRow?.WithheldTax ?? 0;
            var ofxRow = Match(ofx, tx, "OFX", withheldTax);
            // Missing rows after the report's coverage date are normal publication lag.
            // Validate the rest of the capture before waiting, so lag cannot hide covered-row conflicts.
            var requiresOfx = !(type == "OTHER" && quantity != 0);
            if (date <= asOf && csvRow is null) throw new FirstTradeException($"CSV missing history transaction on {date:yyyy-MM-dd}");
            if (date <= asOf && ofxRow is null && requiresOfx)
                throw new FirstTradeException($"OFX missing history transaction on {date:yyyy-MM-dd}");
            if (csvRow is null || ofxRow is null && requiresOfx)
            {
                pending = true;
                continue;
            }
            if (csvRow.Settlement is DateTime csvSettlement && ofxRow?.Settlement is DateTime ofxSettlement && csvSettlement != ofxSettlement)
                throw new FirstTradeException("CSV/OFX settlement dates disagree");
            if (csvRow.Commission is decimal c && ofxRow?.Commission is decimal oc && c != oc
                || csvRow.Fees is decimal f && ofxRow?.Fees is decimal of && f != of)
                throw new FirstTradeException("CSV/OFX charge details disagree");
            var commission = csvRow.Commission ?? ofxRow?.Commission ?? 0;
            var fees = csvRow.Fees ?? ofxRow?.Fees ?? 0;
            if (commission < 0 || fees < 0 || Decimal.Round(commission, 2) != commission
                || Decimal.Round(fees, 2) != fees)
                throw new FirstTradeException("invalid commission or fee precision");
            if (type is "BOUGHT" or "SOLD")
            {
                var gross = Decimal.Round(Math.Abs(quantity) * price, 2, MidpointRounding.AwayFromZero);
                FirstTradeEqual((type == "BOUGHT" ? -gross : gross) - commission - fees, amount,
                    $"trade amount after reported charges on {date:yyyy-MM-dd}");
            }
            else if (commission != 0 || fees != 0)
                throw new FirstTradeException("non-trade has unsupported embedded charges");
            // Description is mutable. Decimal strings avoid JSON scale differences changing identity.
            var identityQuantity = type == "OTHER" && IsFirstTradeOutgoingAcats(description) ? -Math.Abs(quantity) : Math.Abs(quantity);
            var hash = FirstTradeHash(JsonSerializer.Serialize(new { date, type, subaccount, symbol,
                quantity = identityQuantity.ToString("G29", CultureInfo.InvariantCulture),
                price = price.ToString("G29", CultureInfo.InvariantCulture), amount = amount.ToString("G29", CultureInfo.InvariantCulture) }));
            occurrences.TryGetValue(hash, out var occurrence);
            occurrences[hash] = ++occurrence;
            var identity = hash + ":" + occurrence;
            result.Add(tx with { Key = ofxRow?.FitId is string id ? "ofx:" + id : "v2:" + identity,
                Identity = identity, SettlementDate = csvRow.Settlement ?? ofxRow?.Settlement,
                Commission = commission, Fees = fees, WithheldTax = withheldTax });
        }
        if (csv.Any(InRange) || ofx.Any(InRange)) throw new FirstTradeException("export contains transactions missing from API history");
        return pending ? null : result;

        bool InRange(FirstTradeExportRow row) => row.Date >= item.HistoryFrom.Date && row.Date <= item.HistoryThrough.Date;

        FirstTradeExportRow? Match(List<FirstTradeExportRow> rows, FirstTradeTransaction tx, string source, decimal withheldTax = 0)
        {
            // CSV labels cash transfers OTHER. OFX also labels the separately reported card fee DEBIT.
            var candidates = rows.Where(r => r.Date == tx.Date
                && (r.Type == tx.Type || source == "CSV" && r.Type == "OTHER" && tx.Type is "DEPOSIT" or "WITHDRAWAL"
                    || source == "OFX" && r.Type == "WITHDRAWAL" && tx.Type == "FEE"
                        && NormalizeFirstTradeCashType("OTHER", tx.Description, tx.Quantity, tx.Amount) == "FEE")
                && r.Amount == tx.Amount - withheldTax
                && Math.Abs(r.Quantity) == Math.Abs(tx.Quantity) && r.Price == tx.Price
                && (r.Quantity == 0 || r.Symbol == tx.Symbol)
                && (source != "CSV" || tx.Type != "OTHER" || tx.Quantity == 0
                    || IsFirstTradeOutgoingAcats(r.Description) == IsFirstTradeOutgoingAcats(tx.Description)
                        && (!type7Journals.Contains((tx.Date, tx.Symbol, Math.Abs(tx.Quantity))) && !IsFirstTradeType7Transfer(tx)
                            || MatchesType7JournalLabel(r.Description, tx)))
                && (r.Subaccount is null || r.Subaccount.Equals(tx.Subaccount, StringComparison.OrdinalIgnoreCase))).ToList();
            if (candidates.Count > 1)
            {
                var exact = candidates.Where(r => Clean(r.Description) == Clean(tx.Description)).ToList();
                // Reserve case-variant Type 7 rows when a legacy journal's CSV description has a different prefix.
                candidates = exact.Count == 0 && source == "CSV" && type7Journals.Contains((tx.Date, tx.Symbol, Math.Abs(tx.Quantity)))
                    && IsFirstTradeSubaccountTransfer(tx) && !IsFirstTradeType7Transfer(tx)
                    && candidates.Any(r => Type7JournalLabel(r.Description) != Type7JournalLabel(r.Description, StringComparison.Ordinal))
                    ? candidates.Where(r => Type7JournalLabel(r.Description) == Type7JournalLabel(r.Description, StringComparison.Ordinal)).ToList()
                    : exact;
            }
            if (candidates.Count > 1 && candidates.Distinct().Count() == 1) candidates = [candidates[0]];
            if (candidates.Count > 1) throw new FirstTradeException($"ambiguous {source} transaction match");
            var found = candidates.SingleOrDefault();
            if (found is not null) rows.Remove(found);
            return found;
        }
        static bool MatchesType7JournalLabel(string csvDescription, FirstTradeTransaction tx)
        {
            if (IsFirstTradeType7Transfer(tx))
                return Type7JournalLabel(csvDescription) == Type7JournalLabel(tx.Description);
            return Type7JournalLabel(csvDescription, StringComparison.Ordinal) == Type7JournalLabel(tx.Description, StringComparison.Ordinal);
        }
        static string? Type7JournalLabel(string description, StringComparison comparison = StringComparison.OrdinalIgnoreCase) =>
            description.EndsWith("TFR from Type 7", comparison) ? "TFR from Type 7"
            : description.EndsWith("TFR to Type 2", comparison) ? "TFR to Type 2" : null;
        static string Clean(string value) => Regex.Replace(value.ToUpperInvariant(), @"\s+", " ").Trim();
    }

    private static string NormalizeFirstTradeCashType(string type, string description, decimal quantity, decimal amount)
    {
        if (type != "OTHER") return type;
        if (quantity == 0 && amount < 0 && IsFirstTradeTransferFee(amount, quantity, description)) return "ACATS_FEE";
        if (quantity == 0 && amount != 0 && IsFirstTradeOutgoingAcats(description)) return "ACATS_CASH";
        if (IsFirstTradeFeeReimbursement(description)) return "FEE_REFUND";
        if (description.Contains("CASH ADVANCE ATM ", StringComparison.Ordinal)) return "WITHDRAWAL";
        if (description.Contains("FOREIGN CARD TRANSACTION FEE ", StringComparison.Ordinal)) return "FEE";
        return type;
    }

    private static bool IsFirstTradeFeeReimbursement(string description) =>
        Regex.IsMatch(description, @"\bTRANSACTION FEE REIMB\b", RegexOptions.CultureInvariant);

    private static bool IsFirstTradeTransferFee(decimal debit, decimal quantity, params string[] descriptions)
    {
        var recognized = false;
        foreach (var description in descriptions)
        {
            var text = description.Trim();
            var fee = Regex.Match(text, @"\ATRANSFER[ \t]+FEE[ \t]*\$[ \t]*([0-9]+(?:\.[0-9]+)?)\z",
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            if (fee.Success && quantity == 0)
            {
                // Compare the digits directly: parsing an over-precise decimal could round a mismatch away.
                if (CanonicalAmount(fee.Groups[1].Value) != CanonicalAmount((-debit).ToString(CultureInfo.InvariantCulture)))
                    throw new FirstTradeException("transfer fee description amount: exact validation failed");
                recognized = true;
            }
            else if (text.Equals("TRANSFER FEE", StringComparison.OrdinalIgnoreCase)
                || (Regex.IsMatch(text, @"\bACAT", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)
                    && Regex.IsMatch(text, @"\bTRANSFER FEE\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)))
                recognized = true;
        }
        return recognized;

        static string CanonicalAmount(string value) =>
            (value.Contains('.') ? value.TrimEnd('0').TrimEnd('.') : value).TrimStart('0');
    }

    private static bool IsFirstTradeOutgoingAcats(string description) =>
        Regex.IsMatch(description, @"\bTRANSFER TO .+ ACAT", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    private static bool IsFirstTradeType7Transfer(FirstTradeTransaction tx)
    {
        if (tx.Type != "OTHER" || tx.Quantity == 0 || tx.Subaccount is not ("Margin" or "Unknown")) return false;
        var suffix = tx.Subaccount == "Margin" ? "TFR to Type 2" : "TFR from Type 7";
        return tx.Description.EndsWith(suffix, StringComparison.Ordinal)
            || tx.Description.EndsWith(suffix, StringComparison.OrdinalIgnoreCase)
                && !IsFirstTradeOutgoingAcats(tx.Description) && !IsFirstTradeIncomingAcats(tx.Description);
    }

    private static bool IsFirstTradeIncomingAcats(string description) =>
        Regex.IsMatch(description, @"\bTRANSFER FROM .+ ACAT", RegexOptions.IgnoreCase);

    private static bool IsFirstTradeSubaccountTransfer(FirstTradeTransaction tx) => tx.Type == "OTHER" && tx.Quantity != 0
        && ((tx.Subaccount == "Cash" && (tx.Description.EndsWith("TFR to Type 2", StringComparison.Ordinal)
                || tx.Description.EndsWith("TFR from Type 2", StringComparison.Ordinal)))
            || (tx.Subaccount == "Margin" && (tx.Description.EndsWith("TFR from Type 1", StringComparison.Ordinal)
                || tx.Description.EndsWith("TFR to Type 1", StringComparison.Ordinal)))
            || IsFirstTradeType7Transfer(tx));

    private static HashSet<string> MatchFirstTradePrevious(List<FirstTradeTransaction> transactions, List<Record> previous,
        DateTime from, DateTime through)
    {
        var known = new HashSet<string>(StringComparer.Ordinal);
        foreach (var group in previous.Where(r => r.Source.StartsWith("FirstTrade transaction|", StringComparison.Ordinal))
            .GroupBy(r => r.Source.Split('|')[1]))
        {
            var record = group.FirstOrDefault(r => r.Source.Contains("|cash|", StringComparison.Ordinal)) ?? group.First();
            var identity = Regex.Match(record.Source, @"\|identity=([A-F0-9]+:\d+)").Groups[1].Value;
            var matches = transactions.Where(tx => tx.Key == group.Key || (identity.Length > 0 && tx.Identity == identity)
                || MatchesLegacy(tx, record, group.Key)).ToList();
            if (matches.Count > 1) throw new FirstTradeException("ambiguous previously imported transaction");
            if (matches.Count == 1)
            {
                var tx = matches[0];
                if (identity.Length > 0 && (identity != tx.Identity
                    || group.Where(r => r.Source.Contains("|fee|", StringComparison.Ordinal)).Sum(r => r.v) != -tx.Fees
                    || group.Where(r => r.Source.Contains("|commission|", StringComparison.Ordinal)).Sum(r => r.v) != -tx.Commission
                    || group.Where(r => r.Source.Contains("|tax|", StringComparison.Ordinal)).Sum(r => r.v) != -tx.WithheldTax))
                    throw new FirstTradeException($"previously imported transaction details revised on {tx.Date:yyyy-MM-dd}");
                if (!known.Add(matches[0].Key)) throw new FirstTradeException("multiple previous transactions match one incoming transaction");
            }
            else if (record.date.Date >= from.Date && record.date.Date <= through.Date)
                throw new FirstTradeException($"previously imported transaction removed or revised on {record.date:yyyy-MM-dd}");
        }
        return known;

        static bool MatchesLegacy(FirstTradeTransaction tx, Record record, string key)
        {
            if (key.StartsWith("v2:") || key.StartsWith("ofx:") || record.date.Date != tx.Date || record.v != tx.Amount) return false;
            var prefix = "FirstTrade transaction|" + key + "|cash|" + tx.Type + " " + tx.Subaccount + " ";
            if (!record.Source.StartsWith(prefix, StringComparison.Ordinal)) return false;
            var date = tx.Date; var type = tx.Type; var description = record.Source[prefix.Length..];
            var subaccount = tx.Subaccount; var symbol = tx.Symbol; var quantity = tx.Quantity; var price = tx.Price; var amount = tx.Amount;
            var hash = FirstTradeHash(JsonSerializer.Serialize(new { date, type, description, subaccount, symbol, quantity, price, amount }));
            return key == hash + ":" + tx.Identity.Split(':')[1];
        }
    }

    private static List<FirstTradeExportRow> ReadFirstTradeCsv(string text)
    {
        using var reader = new TextFieldParser(new StringReader(text)) { HasFieldsEnclosedInQuotes = true, TrimWhiteSpace = true };
        reader.SetDelimiters(",");
        var header = reader.ReadFields();
        string[] expected = ["Symbol", "Quantity", "Price", "Action", "Description", "TradeDate", "SettledDate", "Interest", "Amount", "Commission", "Fee", "CUSIP", "RecordType"];
        if (header is null || !header.SequenceEqual(expected)) throw new FirstTradeException("invalid CSV export header; web login may be required");
        var result = new List<FirstTradeExportRow>();
        while (!reader.EndOfData)
        {
            var fields = reader.ReadFields()!;
            if (fields.Length != expected.Length || FirstTradeDecimal(fields[7]) != 0 || fields[12] is not ("Trade" or "Financial"))
                throw new FirstTradeException("unsupported CSV row or accrued interest");
            var type = fields[3].ToUpperInvariant() switch { "BUY" => "BOUGHT", "SELL" => "SOLD", var value => value };
            var quantity = FirstTradeDecimal(fields[1]);
            var amount = FirstTradeDecimal(fields[8]);
            type = NormalizeFirstTradeCashType(type, fields[4], quantity, amount);
            decimal withheldTax = 0;
            if (type == "INTEREST" && fields[4].StartsWith("FULLYPAID LENDING REBATE", StringComparison.Ordinal)
                && fields[4].Contains("TAX WITHHELD", StringComparison.Ordinal))
            {
                // CSV reports gross lending income and names the tax in its description; OFX reports net income.
                var tax = Regex.Matches(fields[4], @"TAX WITHHELD[^$\r\n]*\$([0-9]+\.[0-9]{2})(?![0-9.])");
                if (tax.Count != 1) throw new FirstTradeException("missing or ambiguous lending withholding tax in CSV");
                withheldTax = FirstTradeDecimal(tax[0].Groups[1].Value);
                if (withheldTax > FirstTradeDecimal(fields[8])) throw new FirstTradeException("lending withholding tax exceeds income");
            }
            result.Add(new(FirstTradeDate(fields[5], "yyyy-MM-dd"), FirstTradeDate(fields[6], "yyyy-MM-dd"),
                type, fields[0], quantity, fields[2].Length == 0 ? 0 : FirstTradeDecimal(fields[2]),
                amount, fields[4], Commission: FirstTradeDecimal(fields[9]), Fees: FirstTradeDecimal(fields[10]), WithheldTax: withheldTax));
        }
        return result;
    }

    private static (List<FirstTradeExportRow> Rows, DateTime AsOf) ReadFirstTradeOfx(FirstTradeAccountCapture item)
    {
        var start = item.Ofx.IndexOf("<OFX>", StringComparison.Ordinal);
        if (start < 0) throw new FirstTradeException("invalid OFX export; web login may be required");
        using var reader = XmlReader.Create(new StringReader(item.Ofx[start..]), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
        var root = XDocument.Load(reader).Root!;
        if (root.Descendants("STATUS").Any(s => s.Element("CODE")?.Value != "0")) throw new FirstTradeException("OFX reports failure status");
        var statement = root.Descendants("INVSTMTRS").SingleOrDefault() ?? throw new FirstTradeException("OFX investment statement missing");
        if (statement.Element("INVACCTFROM")?.Element("ACCTID")?.Value != item.Account || statement.Element("CURDEF")?.Value != "USD")
            throw new FirstTradeException("OFX account or currency mismatch");
        var list = statement.Element("INVTRANLIST") ?? throw new FirstTradeException("OFX transactions missing");
        var asOf = Date(statement.Element("DTASOF")?.Value);
        if (Date(list.Element("DTSTART")?.Value) > item.HistoryFrom.Date || Date(list.Element("DTEND")?.Value) < item.HistoryThrough.Date
            || asOf > item.HistoryThrough.Date)
            throw new FirstTradeException("OFX date range does not cover requested range");
        var symbols = root.Descendants("SECINFO").ToDictionary(s => s.Element("SECID")!.Element("UNIQUEID")!.Value,
            s => s.Element("TICKER")?.Value ?? "", StringComparer.Ordinal);
        var result = new List<FirstTradeExportRow>();
        var ids = new HashSet<string>(StringComparer.Ordinal);
        foreach (var row in list.Elements().Where(e => e.Name.LocalName is not ("DTSTART" or "DTEND")))
        {
            string Text(string name) => row.Descendants(name).SingleOrDefault()?.Value ?? "";
            decimal Number(string name) => Text(name) is { Length: > 0 } value ? FirstTradeDecimal(value) : 0;
            var id = Text("FITID");
            if (id.Length == 0 || id.Length > 180 || id.Contains('|') || !ids.Add(id)) throw new FirstTradeException("invalid or duplicate OFX transaction ID");
            var description = Text("MEMO");
            var type = row.Name.LocalName switch
            {
                "BUYSTOCK" when Text("BUYTYPE") == "BUY" => "BOUGHT",
                "SELLSTOCK" when Text("SELLTYPE") == "SELL" => "SOLD",
                "INCOME" when Text("INCOMETYPE") == "DIV" => "DIVIDEND",
                "INCOME" when Text("INCOMETYPE") == "INTEREST" || description.StartsWith("FULLYPAID LENDING REBATE", StringComparison.Ordinal) => "INTEREST",
                "INCOME" when Text("INCOMETYPE") == "MISC"
                    && description.StartsWith("INTEREST ON CREDIT BALANCE", StringComparison.Ordinal) => "INTEREST",
                "INVBANKTRAN" when Text("NAME") is "XFER CASH TO MARGIN" or "XFER MARGIN TO CASH" => "OTHER",
                "INVBANKTRAN" when Text("TRNTYPE") == "DEBIT" && Number("TRNAMT") < 0
                    && IsFirstTradeTransferFee(Number("TRNAMT"), Number("UNITS"), Text("NAME"), description) => "ACATS_FEE",
                "INVBANKTRAN" when (Text("TRNTYPE") == "CREDIT" && Number("TRNAMT") > 0
                    || Text("TRNTYPE") == "DEBIT" && Number("TRNAMT") < 0)
                    && (IsFirstTradeOutgoingAcats(description) || IsFirstTradeOutgoingAcats(Text("NAME"))) => "ACATS_CASH",
                "INVBANKTRAN" when Text("TRNTYPE") == "CREDIT"
                    && (IsFirstTradeFeeReimbursement(Text("NAME")) || IsFirstTradeFeeReimbursement(description)) => "FEE_REFUND",
                "INVBANKTRAN" when Text("TRNTYPE") is "DEP" or "CREDIT" => "DEPOSIT",
                "INVBANKTRAN" when Text("TRNTYPE") == "DEBIT" && Number("TRNAMT") < 0 => "WITHDRAWAL",
                "INVBANKTRAN" when Text("TRNTYPE") == "FEE" => "FEE",
                _ => throw new FirstTradeException($"unsupported OFX transaction type: {Regex.Replace(row.Name.LocalName, "[^A-Z_]", "?")}; subtype={Regex.Replace(Text("TRNTYPE") + Text("INCOMETYPE") + Text("BUYTYPE") + Text("SELLTYPE"), "[^A-Z_]", "?")}; date={Date(Text("DTTRADE").Length > 0 ? Text("DTTRADE") : Text("DTPOSTED")):yyyy-MM-dd}")
            };
            var trade = type is "BOUGHT" or "SOLD";
            if (trade && (Text("COMMISSION").Length == 0 || Text("FEES").Length == 0)) throw new FirstTradeException("OFX trade charges missing");
            result.Add(new(Date(Text("DTTRADE").Length > 0 ? Text("DTTRADE") : Text("DTPOSTED")),
                Text("DTSETTLE").Length > 0 ? Date(Text("DTSETTLE")) : null, type,
                symbols.GetValueOrDefault(Text("UNIQUEID"), ""), Number("UNITS"), Number("UNITPRICE"),
                Number(row.Name.LocalName == "INVBANKTRAN" ? "TRNAMT" : "TOTAL"),
                description.Length > 0 ? description : Text("NAME"), Text("SUBACCTFUND"), id,
                trade ? Number("COMMISSION") : null, trade ? Number("FEES") : null,
                TransferToLabel: row.Name.LocalName == "INVBANKTRAN"
                    && (type == "DEPOSIT" && Text("TRNTYPE") == "CREDIT" && Number("TRNAMT") > 0
                        || type == "WITHDRAWAL" && Number("TRNAMT") < 0)
                    && Text("NAME").Trim().StartsWith("TRANSFER TO ", StringComparison.Ordinal)
                    ? Regex.Replace(Text("NAME").ToUpperInvariant(), @"\s+", " ").Trim() : null));
        }
        return (result, asOf);
        static DateTime Date(string? value) => value?.Length >= 8 ? FirstTradeDate(value[..8], "yyyyMMdd")
            : throw new FirstTradeException("missing OFX date");
    }

    private static DateTime FirstTradeDate(string text, string format) => DateTime.TryParseExact(text, format,
        CultureInfo.InvariantCulture, DateTimeStyles.None, out var value) ? value : throw new FirstTradeException("invalid source date");
    private static decimal FirstTradeDecimal(string text)
    {
        if (!Decimal.TryParse(text, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var value))
            throw new FirstTradeException("invalid export number");
        MySqlDecimalColumnTypes.ValidateCurrencyValue(value, "FirstTrade export");
        return value;
    }
    private static string FirstTradeHash(string text) => Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(text)));
}
