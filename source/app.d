module app;

import std.algorithm : map, strip;
import std.array : array, split;
import std.conv : to, ConvException;
import std.file : readText;
import std.stdio : writeln, writefln;
import std.string : lineSplitter, replace;

struct AuditSummary {
    size_t totalRows;
    size_t driftedRows;
    size_t invalidNumericCells;
    double totalMonthlyRent;
}

double parseCurrency(string raw) {
    auto cleaned = raw.strip().replace("$", "").replace(",", "").replace("(", "-").replace(")", "");
    if (cleaned.length == 0 || cleaned == "-") {
        return 0.0;
    }
    return to!double(cleaned);
}

AuditSummary auditRentRollCsv(string csvContent, size_t rentColumnIndex) {
    AuditSummary summary;
    size_t expectedCols = 0;
    bool isHeader = true;

    foreach (line; csvContent.lineSplitter()) {
        auto trimmed = line.strip();
        if (trimmed.length == 0) continue;
        auto cols = trimmed.split(",");
        if (isHeader) {
            expectedCols = cols.length;
            isHeader = false;
            continue;
        }
        summary.totalRows++;
        if (cols.length != expectedCols) {
            summary.driftedRows++;
            continue;
        }
        if (rentColumnIndex < cols.length) {
            try {
                summary.totalMonthlyRent += parseCurrency(cols[rentColumnIndex]);
            } catch (ConvException) {
                summary.invalidNumericCells++;
            }
        }
    }
    return summary;
}

unittest {
    auto sample = "Unit,Tenant,MonthlyRent\n101,Acme Logistics,$4250.00\n102,Northstar Dental,$3800.50\n";
    auto res = auditRentRollCsv(sample, 2);
    assert(res.totalRows == 2);
    assert(res.driftedRows == 0);
    assert(res.invalidNumericCells == 0);
    assert(res.totalMonthlyRent > 8050.0 && res.totalMonthlyRent < 8051.0);
}

void main(string[] args) {
    if (args.length < 2) {
        writeln("Usage: rentroll-csv-audit <path/to/rent_roll.csv> [rent_column_index]");
        return;
    }
    size_t colIdx = args.length >= 3 ? to!size_t(args[2]) : 2;
    auto content = readText(args[1]);
    auto res = auditRentRollCsv(content, colIdx);
    writefln("Rows=%d Drifted=%d InvalidNumeric=%d TotalMonthlyRent=%.2f",
        res.totalRows, res.driftedRows, res.invalidNumericCells, res.totalMonthlyRent);
}
