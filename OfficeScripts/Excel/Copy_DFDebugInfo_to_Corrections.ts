// @ts-nocheck
function main(workbook: ExcelScript.Workbook) {
    // Remove autofilter from all sheets (so we can safely read/write)
    workbook.getWorksheets().forEach(sheet => {
        const autoFilter = sheet.getAutoFilter();
        if (autoFilter) autoFilter.remove();
    });

    // ===== Helper types =====
    type Cell = string | number | boolean | null;

    // ===== Helper: normalize + combine all columns into Col A, starting at row 3; clear columns B..last for same rows =====
    const normalizeCollapseIntoAFromRow3 = (sheet: ExcelScript.Worksheet): void => {
        if (!sheet) return;

        const used = sheet.getUsedRange();
        if (!used) return;

        const startRow = used.getRowIndex();
        const startCol = used.getColumnIndex();
        const totalRows = used.getRowCount();
        const totalCols = used.getColumnCount();

        const dataStartRow = Math.max(2, startRow);
        const dataEndExclusive = startRow + totalRows;
        const rowsToProcess = dataEndExclusive - dataStartRow;
        if (rowsToProcess <= 0) return;

        const lastColExclusive = startCol + totalCols;
        const widthFromA = Math.max(1, lastColExclusive);

        const dataRange = sheet.getRangeByIndexes(dataStartRow, 0, rowsToProcess, widthFromA);
        const values = dataRange.getValues() as Cell[][];

        const MAX_CELL = 32767;
        const outColA: string[][] = new Array(rowsToProcess);
        for (let r = 0; r < rowsToProcess; r++) {
            const line = (values[r] ?? []).map(v => (v ?? "").toString()).join("");
            const normalized = line.replace(/\s+</g, "<").replace(/>\s+/g, ">");
            outColA[r] = [normalized.length > MAX_CELL ? normalized.slice(0, MAX_CELL) : normalized];
        }

        sheet.getRangeByIndexes(dataStartRow, 0, rowsToProcess, 1).setValues(outColA);

        if (lastColExclusive > 1) {
            sheet
                .getRangeByIndexes(dataStartRow, 1, rowsToProcess, lastColExclusive - 1)
                .clear(ExcelScript.ClearApplyTo.all);
        }
    };

    const xmlSheet = workbook.getWorksheet("HRIS_XML");
    if (xmlSheet) {
        normalizeCollapseIntoAFromRow3(xmlSheet);
    }

    const debugSheet = workbook.getWorksheet("HRIS_DFDebugInfo");
    if (debugSheet) {
        normalizeCollapseIntoAFromRow3(debugSheet);
    }

    const correctionsSheet: ExcelScript.Worksheet | null = workbook.getWorksheet("Corrections");
    const errorLogSheet: ExcelScript.Worksheet | null = workbook.getWorksheet("Integration Error Log 2");
    const mappingSheet: ExcelScript.Worksheet | null = workbook.getWorksheet("HRIS_WDDFMapping");

    if (!debugSheet || !xmlSheet || !correctionsSheet || !errorLogSheet || !mappingSheet) {
        throw new Error("One or more required worksheets are missing.");
    }

    [debugSheet, xmlSheet].forEach((s: ExcelScript.Worksheet) => {
        s.getRange("E3:E9").clear(ExcelScript.ClearApplyTo.all);
    });

    type PosVal = { value: string; index: number };
    type XmlData = { job: string; reason: string; payGroup: string; effectiveDate: string };

    const norm = (s: Cell): string => (s ?? "").toString().trim();
    const isIsoDate = (s: string): boolean => /^\d{4}\-\d{2}\-\d{2}$/.test(s);
    const toTime = (s: string): number => new Date(s).getTime();
    const cmpDesc = (a: string, b: string): number => toTime(b) - toTime(a);
    const lastNonEmpty = (arr: PosVal[]): string => {
        const vals: string[] = arr.map((x: PosVal) => x.value).filter((v: string) => v !== "");
        return vals.length ? vals[vals.length - 1] : "";
    };

    const nsTag = (name: string): RegExp =>
        new RegExp(`<(?:\\w+:)?${name}>([\\s\\S]*?)<\\/(?:\\w+:)?${name}>`, "gi");

    const attrInTag = (attrs: string[]): RegExp =>
        new RegExp(`<[^>]*\\b(?:${attrs.join("|")})\\s*=\\s*"(.*?)"[^>]*>`, "gi");

    const sectionRe = (name: string): RegExp =>
        new RegExp(`<(?:\\w+:)?${name}\\b([\\s\\S]*?)<\\/(?:\\w+:)?${name}>`, "gi");

    const collect = (src: string, re: RegExp): PosVal[] => {
        const out: PosVal[] = [];
        let m: RegExpExecArray | null;
        re.lastIndex = 0;
        while ((m = re.exec(src)) !== null) {
            out.push({ value: norm(m[1] as string), index: m.index });
        }
        return out;
    };

    const xmlMap: Record<string, XmlData> = {};
    const diagLines: string[] = [];
    let reasonsCaptured = 0;

    const xmlUsed: ExcelScript.Range | null = xmlSheet.getUsedRange();
    const xmlValsRaw: Cell[][] = xmlUsed ? (xmlUsed.getValues() as Cell[][]) : [];

    const xmlRawJoined: string = xmlSheet
        .getRange("A3:A100000")
        .getValues()
        .map((r: Cell[]) => norm(r[0]))
        .join("");

    const looksLikeXML: boolean = xmlRawJoined.includes("<") && xmlRawJoined.includes(">");

    const parseEmployeeBlock = (block: string): XmlData => {
        const job = lastNonEmpty([
            ...collect(block, nsTag("JobXrefCode")),
            ...collect(block, attrInTag(["JobXrefCode"]))
        ]);
        const payGroup = lastNonEmpty([
            ...collect(block, nsTag("PayGroupXrefCode")),
            ...collect(block, attrInTag(["PayGroupXrefCode"]))
        ]);
        const effsAll: PosVal[] = [
            ...collect(block, nsTag("EffectiveStart")),
            ...collect(block, nsTag("Effective_Start"))
        ];
        const effectiveDate = effsAll.length
            ? [...effsAll].sort((a, b) => cmpDesc(a.value, b.value))[0].value
            : "";
        const reasonsAll: PosVal[] = [
            ...collect(block, nsTag("ReasonXrefCode")),
            ...collect(block, nsTag("Reason")),
            ...collect(block, attrInTag(["ReasonXrefCode", "Reason"]))
        ].filter(pv => pv.value !== "");
        const reason = reasonsAll.length ? reasonsAll[reasonsAll.length - 1].value : "N/A";
        return { job, reason, payGroup, effectiveDate };
    };

    if (looksLikeXML) {
        const parts: string[] = xmlRawJoined.split(/<(?:\w+:)?Employee\b/i);
        const blocks: string[] = parts.slice(1).map(p => "<Employee" + p);
        for (const block of blocks) {
            const keys: string[] = [
                lastNonEmpty(collect(block, nsTag("XRefCode"))),
                lastNonEmpty(collect(block, nsTag("EmployeeNumber")))
            ].filter(v => !!v);
            const rec: XmlData = parseEmployeeBlock(block);
            if (keys.length) {
                for (const k of keys) xmlMap[k] = rec;
                if (rec.reason && rec.reason !== "N/A") reasonsCaptured++;
            }
        }
        diagLines.push(
            `Mode: XML parsing. Employees parsed: ${Object.keys(xmlMap).length}. Reasons found: ${reasonsCaptured}.`
        );
    }

    const debugText: string = debugSheet
        .getRange("A3:A100000")
        .getValues()
        .map((r: Cell[]) => norm(r[0]))
        .join("\n");

    const employeeIssuesMap: Record<string, string[]> = {};
    const jobMessageRegex: RegExp = /<JobMessageText>([\s\S]*?)<\/JobMessageText>/g;
    let jm: RegExpExecArray | null;

    while ((jm = jobMessageRegex.exec(debugText)) !== null) {
        const block = norm(jm[1] as string);
        const lines = block
            .split(/\r?\n/)
            .map(l => l.trim())
            .filter(l => !!l);

        let currentEmp = "";
        let bucket: string[] = [];

        const flush = (): void => {
            if (currentEmp && bucket.length) {
                if (!employeeIssuesMap[currentEmp]) employeeIssuesMap[currentEmp] = [];
                employeeIssuesMap[currentEmp].push(bucket.join("\n"));
            }
            bucket = [];
        };

        for (const line of lines) {
            const mNum = line.match(/^Employee\s*Number:?\s*(\d+)/i);
            const mXrf = line.match(/^Employee\s*XRefCode:?\s*(\d+)/i);
            if (mNum || mXrf) {
                flush();
                currentEmp = (mNum?.[1] ?? mXrf?.[1]) ?? "";
            } else if (currentEmp) {
                bucket.push(line.replace(/^"|"$/g, ""));
            }
        }
        flush();
    }

    console.log(`employeeIssuesMap count: ${Object.keys(employeeIssuesMap).length}`);
    console.log(`xmlMap count: ${Object.keys(xmlMap).length}`);

    const rowsOut: (string | number)[][] = [];
    const missingIds: string[] = [];
    let fallbackFixes = 0;
    let primaryHits = 0;

    const logVals: Cell[][] = errorLogSheet.getRange("A2:B100000").getValues() as Cell[][];
    let runDate = "", runTime = "";
    for (let i = logVals.length - 1; i >= 0; i--) {
        const d = norm(logVals[i][0]);
        const t = norm(logVals[i][1]);
        if (d && t) { runDate = d; runTime = t; break; }
    }

    for (const empId in employeeIssuesMap) {
        const issue = employeeIssuesMap[empId].join("\n\n");
        const data: XmlData = xmlMap[empId] ?? { job: "", reason: "N/A", payGroup: "", effectiveDate: "" };
        if (xmlMap[empId]) primaryHits++;
        rowsOut.push([
            runDate,
            runTime,
            empId,
            issue,
            "",
            data.effectiveDate,
            data.reason,
            data.payGroup
        ]);
    }

    const colC = correctionsSheet.getRange("C1:C100000").getValues() as Cell[][];
    let lastUsedRow = 0;
    for (let i = 0; i < colC.length; i++) {
        const v = norm(colC[i][0]);
        if (v !== "") lastUsedRow = i;
    }
    if (rowsOut.length > 0) {
        correctionsSheet.getRangeByIndexes(lastUsedRow + 1, 0, rowsOut.length, 8).setValues(rowsOut);
    } else {
        console.log("No rows to write to Corrections.");
    }

    const usedRange: ExcelScript.Range | null = correctionsSheet.getUsedRange();
    const af: ExcelScript.AutoFilter = correctionsSheet.getAutoFilter() ?? correctionsSheet.getRange("A1:J1").getAutoFilter();
    if (usedRange) af.apply(usedRange);

    const now = new Date();
    const formatter = new Intl.DateTimeFormat("en-CA", {
        timeZone: "America/Toronto",
        year: "numeric", month: "2-digit", day: "2-digit",
        hour: "2-digit", minute: "2-digit", second: "2-digit", hour12: false
    });
    const parts = formatter.formatToParts(now);
    const getPart = (t: string): string => (parts.find((p) => p.type === t)?.value ?? "");
    const dateStr = `${getPart("year")}-${getPart("month")}-${getPart("day")}`;
    const timeStr = `${getPart("hour")}:${getPart("minute")}:${getPart("second")}`;

    const message1 = `✅ [${dateStr} ${timeStr}] DF Debug Info + HR Import fields copied to Corrections.`;
    const message2 = "If info (Reason, Pay group, etc.) is not present in HR Import data, N/A will be populated.";
    const message3 = `Diagnostics — Mode: ${looksLikeXML ? "XML" : "Table"}, Primary hits: ${primaryHits}, Fallback fixes: ${fallbackFixes}, Still missing: ${missingIds.length}`;
    const message4 = missingIds.length ? `Missing (first 8): ${missingIds.slice(0, 8).join(", ")}` : "";

    const bannerRanges: ExcelScript.Range[] = [
        debugSheet.getRange("E3"), debugSheet.getRange("E4"), debugSheet.getRange("E5"),
        xmlSheet.getRange("E3"), xmlSheet.getRange("E4"), xmlSheet.getRange("E5"),
        xmlSheet.getRange("E6"), xmlSheet.getRange("E7")
    ];
    const diagIntro = diagLines[0] ?? "";
    const bannerValues: string[] = [message1, message2, message3, message1, message2, message3, diagIntro, message4];

    bannerRanges.forEach((r: ExcelScript.Range, i: number) => r.setValue(bannerValues[i]));
    bannerRanges.forEach((r: ExcelScript.Range) => {
        const f = r.getFormat();
        f.getFont().setBold(true);
        f.getFont().setColor("#006400");
        f.getFont().setSize(9);
        f.setWrapText(false);
    });

    [correctionsSheet, errorLogSheet].forEach(sheet => {
        if (sheet) {
            const usedRange = sheet.getUsedRange();
            if (usedRange) {
                const autoFilter = sheet.getAutoFilter();
                if (autoFilter) {
                    autoFilter.apply(usedRange);
                }
            }
        }
    });
}
