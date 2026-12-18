type CvpCellValue = string | number | boolean;
/**
 * CVP_Import_to_Table_FINAL_V3_2
 *
 * CONTROLLED UPDATE OF FINAL_V3_1
 *
 * V3.2 FIX (2026-12-08):
 *   Office Scripts compiles for...of over Map.values() into an
 *   index loop that never runs, so V3.1 checked 0 of 5908 rows
 *   (registeredRowsMatched = 0, skippedNotRegistered = 0).
 *   V3.2 iterates over a plain array of contract IDs instead,
 *   verifies that every CSV contract was processed, and removes
 *   old rows of tblCVP_NaujiDuomenys instead of leaving blanks.
 *   tblCVP_NaujiDuomenys is replaced only when new/changed rows
 *   exist, so repeated runs on the same CSV do not empty it.
 *
 * Power Automate:
 *   Excel Online (Business) -> Run script
 *
 * PARAMETERS:
 *   csvText
 *   todayIso
 *   sourceFileName
 *
 * REQUIRED TABLES:
 *   tblRegistracija
 *   tblCVP_NaujiDuomenys
 *   tblCVP_Archyvas
 *
 * OPTIONAL:
 *   tblBVPZ_Maitinimas
 *
 * BUSINESS LOGIC:
 * --------------------------------------------------------------
 * 1. Read monitored juridical codes from tblRegistracija.
 * 2. Keep only Tikrinti = TAIP.
 * 3. Parse complete CVP CSV.
 * 4. Ignore any notice/text before the real CSV header.
 * 5. Deduplicate CSV by Sutarties_ID using latest edit date.
 * 6. Keep only registered juridical codes.
 * 7. Keep only contracts where Galiojimo data >= todayIso.
 * 8. Optional BVPZ filter is used only if tblBVPZ_Maitinimas
 *    exists and contains codes.
 * 9. Load tblCVP_Archyvas once.
 * 10. Same ID + same edit date = unchanged.
 * 11. Same ID + different edit date = Pakeista.
 * 12. No same ID + no logical match = Nauja.
 * 13. No same ID + logical contract match + different edit
 *     date = Pakeista.
 * 14. Write only Nauja/Pakeista to tblCVP_NaujiDuomenys.
 * 15. Append those same rows to tblCVP_Archyvas.
 *
 * V3.1 SAFETY IMPROVEMENTS:
 * --------------------------------------------------------------
 * - Strict todayIso validation.
 * - Explicit BVPZ-column validation when BVPZ filtering is active.
 * - Stronger logical-match diagnostics.
 * - More tolerant table/header mapping.
 *
 * PERFORMANCE:
 * --------------------------------------------------------------
 * No Apply to each.
 * No per-row Power Automate Excel calls.
 * No per-row archive lookup.
 * Archive is loaded once.
 *
 * CSV columns are identified by HEADER NAME, not fixed position.
 */

function cvpImportCore(
  workbook: ExcelScript.Workbook,
  csvText: string,
  todayIso: string,
  sourceFileName: string
): string {

  const started = Date.now();

  // ============================================================
  // 1. REQUIRED EXCEL TABLES
  // ============================================================

  const registrationTable =
    workbook.getTable("tblRegistracija");

  const newDataTable =
    workbook.getTable("tblCVP_NaujiDuomenys");

  const archiveTable =
    workbook.getTable("tblCVP_Archyvas");

  // ============================================================
  // 2. SAFE INPUTS
  // ============================================================

  // V3.4: failo gale gali būti pirkimų dalis „#CVP_PIRKIMAI“ (kompiuterio skriptas V4)
  const pirkCut =
    cvpSplitPirkimai(
      typeof csvText === "string"
        ? csvText
        : String(csvText ?? "")
    );

  const safeCsvText =
    pirkCut.contracts;

  const safeTodayIso =
    typeof todayIso === "string"
      ? todayIso.trim()
      : String(todayIso ?? "").trim();

  const safeSourceFileName =
    typeof sourceFileName === "string"
      ? sourceFileName.trim()
      : String(sourceFileName ?? "").trim();

  // ============================================================
  // 3. VALIDATE TODAY ISO
  // ============================================================

  if (
    !isValidIsoDate(
      safeTodayIso
    )
  ) {

    return JSON.stringify({

      status: "ERROR",

      error:
        "todayIso turi būti galiojanti data YYYY-MM-DD formatu.",

      receivedTodayIso:
        safeTodayIso,

      sourceFileName:
        safeSourceFileName,

      durationMs:
        Date.now() - started
    });
  }

  // ============================================================
  // 4. VALIDATE CSV INPUT
  // ============================================================

  if (
    !safeCsvText
  ) {

    return JSON.stringify({

      status: "ERROR",

      error:
        "csvText yra tuščias.",

      sourceFileName:
        safeSourceFileName,

      todayIso:
        safeTodayIso,

      durationMs:
        Date.now() - started
    });
  }

  // ============================================================
  // 5. READ NEW DATA TABLE HEADERS
  // ============================================================

  const m = /^sutartys_(\d{4}-\d{2}-\d{2})\.csv$/.exec(safeSourceFileName);
  if (!m || !isValidIsoDate(m[1]) || m[1] > safeTodayIso || m[1] < cvpAddDays(safeTodayIso, -1)) {
    throw new Error("Neteisinga arba neaktuali CSV failo data/pavadinimas: " + safeSourceFileName);
  }

  const newDataHeaders =
    getTableHeaders(
      newDataTable
    );

  if (
    newDataHeaders.length === 0
  ) {

    throw new Error(
      "tblCVP_NaujiDuomenys neturi antraštės eilutės."
    );
  }

  // ============================================================
  // 6. OPTIONAL BVPZ TABLE
  // ============================================================

  const bvpzCodes =
    new Set<string>();

  let bvpzFilterApplied =
    false;

  let bvpzTableFound =
    false;

  try {

    const bvpzTable =
      workbook.getTable(
        "tblBVPZ_Maitinimas"
      );

    bvpzTableFound =
      true;

    const bvpzHeaders =
      getTableHeaders(
        bvpzTable
      );

    const bvpzCodeIndex =
      findHeaderIndex(
        bvpzHeaders,
        "BVPZ_kodas"
      );

    if (
      bvpzCodeIndex >= 0
    ) {

      const bvpzRows =
        getTableRows(
          bvpzTable
        );

      for (
        const row of bvpzRows
      ) {

        if (
          bvpzCodeIndex >= row.length
        ) {
          continue;
        }

        const code =
          normalizeCode(
            row[bvpzCodeIndex]
          );

        if (
          code
        ) {

          bvpzCodes.add(
            code
          );
        }
      }

      bvpzFilterApplied =
        bvpzCodes.size > 0;
    }

  } catch (e) {

    bvpzTableFound =
      false;

    bvpzFilterApplied =
      false;
  }

  // ============================================================
  // 7. READ REGISTRATION
  // ============================================================

  // Mandatory 55 filter even if an optional lookup table does not exist.
  bvpzFilterApplied = true;
  const registrationHeaders =
    getTableHeaders(
      registrationTable
    );

  const registrationRows =
    getTableRows(
      registrationTable
    );

  const regCodeIndex =
    findHeaderIndex(
      registrationHeaders,
      "Juridinis_kodas"
    );

  const regCheckIndex =
    findHeaderIndex(
      registrationHeaders,
      "Tikrinti"
    );

  if (
    regCodeIndex < 0 ||
    regCheckIndex < 0
  ) {

    throw new Error(
      "tblRegistracija turi turėti stulpelius Juridinis_kodas ir Tikrinti."
    );
  }

  const watchedCodes =
    new Set<string>();

  for (
    const row of registrationRows
  ) {

    if (
      regCodeIndex >= row.length ||
      regCheckIndex >= row.length
    ) {
      continue;
    }

    const checkValue =
      normalizeText(
        row[regCheckIndex]
      ).toUpperCase();

    if (
      checkValue !== "TAIP"
    ) {
      continue;
    }

    const code =
      normalizeCode(
        row[regCodeIndex]
      );

    if (
      code
    ) {

      watchedCodes.add(
        code
      );
    }
  }

  // ============================================================
  // 8. PARSE CSV
  // ============================================================

  const csvRows =
    parseCsvSemicolon(
      safeCsvText
    );

  // ============================================================
  // 9. FIND REAL CSV HEADER
  // ============================================================

  const headerRowIndex =
    csvRows.findIndex(
      (row) =>
        row.length > 0 &&
        normalizeHeader(row[0])
          .includes(
            "sutarties unikalus id"
          )
    );

  if (
    headerRowIndex < 0
  ) {

    return JSON.stringify({

      status: "ERROR",

      error:
        "CSV antraštė 'Sutarties unikalus ID' nerasta.",

      sourceFileName:
        safeSourceFileName,

      todayIso:
        safeTodayIso,

      watchedRegistrationCodes:
        watchedCodes.size,

      csvPhysicalRows:
        csvRows.length,

      durationMs:
        Date.now() - started
    });
  }

  const csvHeaders =
    csvRows[
      headerRowIndex
    ].map(
      (value) =>
        normalizeText(value)
    );

  const dataRows =
    csvRows.slice(
      headerRowIndex + 1
    );

  // ============================================================
  // 10. FIND CSV COLUMNS BY HEADER
  // ============================================================

  const csvIdIndex =
    findCsvHeaderIndex(
      csvHeaders,
      [
        "Sutarties unikalus ID",
        "Sutarties unikalus Id"
      ]
    );

  const csvContractIndex =
    findCsvHeaderIndex(
      csvHeaders,
      [
        "Sutarties numeris"
      ]
    );

  const csvObjectIndex =
    findCsvHeaderIndex(
      csvHeaders,
      [
        "Sutarties objektas"
      ]
    );

  const csvPurchaseIndex =
    findCsvHeaderIndex(
      csvHeaders,
      [
        "Pirkimo numeris"
      ]
    );

  const csvBvpzIndex =
    findCsvHeaderIndex(
      csvHeaders,
      [
        "BVPŽ kodas",
        "BVPZ kodas"
      ]
    );

  const csvOrganizationIndex =
    findCsvHeaderIndex(
      csvHeaders,
      [
        "Perkančioji organizacija"
      ]
    );

  const csvJuridicalIndex =
    findCsvHeaderIndex(
      csvHeaders,
      [
        "Perkančiosios organizacijos kodas"
      ]
    );

  const csvSupplierIndex =
    findCsvHeaderIndex(
      csvHeaders,
      [
        "Tiekėjas (-ai)",
        "Tiekejas (-ai)"
      ]
    );

  const csvSupplierCodeIndex =
    findCsvHeaderIndex(
      csvHeaders,
      [
        "Tiekėjo kodas",
        "Tiekejo kodas"
      ]
    );

  const csvValueIndex =
    findCsvHeaderIndex(
      csvHeaders,
      [
        "Vertė"
      ]
    );

  const csvSignedDateIndex =
    findCsvHeaderIndex(
      csvHeaders,
      [
        "Sudarymo data",
        "Pasirašymo data"
      ]
    );

  const csvValidUntilIndex =
    findCsvHeaderIndex(
      csvHeaders,
      [
        "Galiojimo data"
      ]
    );

  const csvPublishedDateIndex =
    findCsvHeaderIndex(
      csvHeaders,
      [
        "Paskelbimo data"
      ]
    );

  const csvEditIndex =
    findCsvHeaderIndex(
      csvHeaders,
      [
        "Paskutinio redagavimo data"
      ]
    );

  const csvTypeIndex =
    findCsvHeaderIndex(
      csvHeaders,
      [
        "Tipas"
      ]
    );

  // V3.3: stulpeliai, kuriuos prideda kompiuterio skriptas V2
  const csvDocsIndex =
    findCsvHeaderIndex(csvHeaders, ["Dokumentai"]);
  const csvBvpzNameIndex =
    findCsvHeaderIndex(csvHeaders, ["BVPŽ pavadinimas", "BVPZ pavadinimas"]);


  // ============================================================
  // 11. VALIDATE REQUIRED CSV COLUMNS
  // ============================================================

  const missingCsvColumns:
    string[] = [];

  if (
    csvIdIndex < 0
  ) {

    missingCsvColumns.push(
      "Sutarties unikalus ID"
    );
  }

  if (
    csvJuridicalIndex < 0
  ) {

    missingCsvColumns.push(
      "Perkančiosios organizacijos kodas"
    );
  }

  if (
    csvValidUntilIndex < 0
  ) {

    missingCsvColumns.push(
      "Galiojimo data"
    );
  }

  if (
    csvEditIndex < 0
  ) {

    missingCsvColumns.push(
      "Paskutinio redagavimo data"
    );
  }

  if (
    missingCsvColumns.length > 0
  ) {

    return JSON.stringify({

      status: "ERROR",

      error:
        "CSV antraštėje trūksta būtinų stulpelių.",

      missingCsvColumns,

      csvHeaders,

      sourceFileName:
        safeSourceFileName,

      todayIso:
        safeTodayIso,

      watchedRegistrationCodes:
        watchedCodes.size,

      durationMs:
        Date.now() - started
    });
  }

  // ============================================================
  // 12. BVPZ VALIDATION
  // ============================================================

  if (
    bvpzFilterApplied &&
    csvBvpzIndex < 0
  ) {

    return JSON.stringify({

      status: "ERROR",

      error:
        "tblBVPZ_Maitinimas turi BVPŽ kodų, todėl filtras aktyvus, tačiau CSV antraštėje nerastas BVPŽ kodas.",

      bvpzFilterApplied:
        true,

      bvpzCodesAvailable:
        bvpzCodes.size,

      csvBvpzIndex,

      csvHeaders,

      sourceFileName:
        safeSourceFileName,

      todayIso:
        safeTodayIso,

      durationMs:
        Date.now() - started
    });
  }

  // ============================================================
  // 13. READ ARCHIVE
  // ============================================================

  const archiveHeaders =
    getTableHeaders(
      archiveTable
    );

  const archiveRows =
    getTableRows(
      archiveTable
    );

  const archiveIdIndex =
    findHeaderIndex(
      archiveHeaders,
      "Sutarties_ID"
    );

  const archiveEditIndex =
    findHeaderIndex(
      archiveHeaders,
      "Paskutinio_redagavimo_data"
    );

  const archiveRegIndex =
    findHeaderIndex(
      archiveHeaders,
      "Juridinis_kodas"
    );

  const archiveContractIndex =
    findHeaderIndex(
      archiveHeaders,
      "Sutarties_numeris"
    );

  const archivePurchaseIndex =
    findHeaderIndex(
      archiveHeaders,
      "Pirkimo_numeris"
    );

  const archiveSupplierIndex =
    findHeaderIndex(
      archiveHeaders,
      "Tiekejo_kodas"
    );

  const archiveObjectIndex =
    findHeaderIndex(
      archiveHeaders,
      "Objektas"
    );

  if (
    archiveIdIndex < 0 ||
    archiveEditIndex < 0
  ) {

    throw new Error(
      "tblCVP_Archyvas turi turėti Sutarties_ID ir Paskutinio_redagavimo_data."
    );
  }

  // ============================================================
  // 14. BUILD ARCHIVE INDEX
  // ============================================================

  type ArchiveRecord = {

    row:
      (string | number | boolean)[],

    edit:
      string,

    logicalKey:
      string
  };

  const archiveById =
    new Map<string, ArchiveRecord>();

  const archiveByLogical =
    new Map<string, ArchiveRecord>();

  let archiveLogicalKeyCount =
    0;

  for (
    const row of archiveRows
  ) {

    if (
      archiveIdIndex >= row.length ||
      archiveEditIndex >= row.length
    ) {
      continue;
    }

    const id =
      normalizeText(
        row[archiveIdIndex]
      );

    if (
      !id
    ) {
      continue;
    }

    const edit =
      normalizeDate(
        row[archiveEditIndex]
      );

    const logicalKey =
      makeLogicalKeyFromArchive(
        row,
        archiveRegIndex,
        archiveContractIndex,
        archivePurchaseIndex,
        archiveSupplierIndex,
        archiveObjectIndex
      );

    const existingById =
      archiveById.get(
        id
      );

    if (
      !existingById ||
      compareDateStrings(
        edit,
        existingById.edit
      ) >= 0
    ) {

      archiveById.set(
        id,
        {
          row,
          edit,
          logicalKey
        }
      );
    }

    if (
      logicalKey
    ) {

      archiveLogicalKeyCount++;

      const existingLogical =
        archiveByLogical.get(
          logicalKey
        );

      if (
        !existingLogical ||
        compareDateStrings(
          edit,
          existingLogical.edit
        ) >= 0
      ) {

        archiveByLogical.set(
          logicalKey,
          {
            row,
            edit,
            logicalKey
          }
        );
      }
    }
  }

  // ============================================================
  // 15. DEDUPLICATE CSV BY CONTRACT ID
  // ============================================================

  const latestCsvById =
    new Map<string, string[]>();

  // V3.2: plain array of IDs (Map iterators do not work in Office Scripts)
  const latestCsvIds:
    string[] = [];

  let skippedMalformed =
    0;

  let duplicateCsvRows =
    0;

  for (
    const row of dataRows
  ) {

    if (
      !row ||
      row.length !== csvHeaders.length
    ) {

      if (
        row &&
        row.length > 0
      ) {

        skippedMalformed++;
      }

      continue;
    }

    const id =
      normalizeText(
        row[csvIdIndex]
      );

    if (
      !id
    ) {

      skippedMalformed++;

      continue;
    }

    const existing =
      latestCsvById.get(
        id
      );

    if (
      !existing
    ) {

      latestCsvById.set(
        id,
        row
      );

      latestCsvIds.push(
        id
      );

      continue;
    }

    duplicateCsvRows++;

    const oldEdit =
      normalizeDate(
        existing[csvEditIndex]
      );

    const newEdit =
      normalizeDate(
        row[csvEditIndex]
      );

    const cmp = compareDateStrings(newEdit, oldEdit);
    if (cmp > 0) {
      latestCsvById.set(id, row);
    } else if (cmp === 0 && JSON.stringify(existing) !== JSON.stringify(row)) {
      if (existing.some((v,i) => i !== csvBvpzIndex && v !== row[i])) {
        throw new Error("Vienodos datos prieštaringas CSV sutarties ID: " + id);
      }
      const merged = existing.slice();
      const codes = (existing[csvBvpzIndex] + ";" + row[csvBvpzIndex]).split(/[;,|\s]+/).filter(v=>!!v);
      merged[csvBvpzIndex] = codes.filter((v,i)=>codes.indexOf(v)===i).sort().join(";");
      latestCsvById.set(id, merged);
    }
  }

  // ============================================================
  // 15A. V3.3: SUTARČIŲ ANALIZĖ (garantai, pratęsimai, nutraukimai)
  // ============================================================

  // V3.3: vartotojo patikrinti nutraukimai (lapas NUTRAUKIMAI)
  if (skippedMalformed > 0 || latestCsvIds.length === 0) {
    throw new Error("Tuščias arba nepilnas CSV; įrašymas atšauktas.");
  }
  if (watchedCodes.size === 0) throw new Error("Nėra stebimų įstaigų.");
  // Fail closed on regressive data, including expired rows, before any writes.
  for (const id of latestCsvIds) {
    const row = latestCsvById.get(id);
    if (!row) continue;
    if (!watchedCodes.has(normalizeCode(row[csvJuridicalIndex])) || !cvpIs55(row[csvBvpzIndex])) continue;
    const prev = archiveById.get(id);
    const edit = normalizeDate(row[csvEditIndex]);
    if (!edit || !normalizeDate(row[csvValidUntilIndex])) throw new Error("Nežinoma redagavimo arba galiojimo data: " + id);
    if (prev && prev.edit && edit < prev.edit) throw new Error("Senesnė sutarties versija: " + id);
  }
  let termDecisions: { [key: string]: CvpTermDecision } = {};
  try {
    termDecisions = cvpReadTermDecisions(workbook);
  } catch (e) {
    termDecisions = {};
  }

  const analysis =
    analyzeContracts(
      latestCsvIds.filter(id => {
        const row = latestCsvById.get(id);
        return !!row && cvpIs55(row[csvBvpzIndex]);
      }),
      latestCsvById,
      watchedCodes,
      safeTodayIso,
      {
        id: csvIdIndex,
        numberIdx: csvContractIndex,
        objectIdx: csvObjectIndex,
        purchase: csvPurchaseIndex,
        bvpz: csvBvpzIndex,
        bvpzName: csvBvpzNameIndex,
        org: csvOrganizationIndex,
        code: csvJuridicalIndex,
        supplier: csvSupplierIndex,
        supplierCode: csvSupplierCodeIndex,
        value: csvValueIndex,
        signed: csvSignedDateIndex,
        validUntil: csvValidUntilIndex,
        edit: csvEditIndex,
        type: csvTypeIndex,
        docs: csvDocsIndex,
        published: csvPublishedDateIndex
      },
      termDecisions
    );

  // Completeness safety: no active snapshot may silently drop a previously published monitored ID.
  const currentGuard=workbook.getTable("tblAktuali");
  const guardHeaders=getTableHeaders(currentGuard);
  const guardId=findHeaderIndex(guardHeaders,"Sutarties_ID");
  const guardCode=findHeaderIndex(guardHeaders,"Juridinis_kodas");
  if (guardId < 0 || guardCode < 0) throw new Error("Pirma būtina vienareikšmė aktualios bazės ID migracija.");
  for (const prior of getTableRows(currentGuard)) {
    const code=normalizeCode(prior[guardCode]);
    if(!code || !watchedCodes.has(code)) continue;
    const id=normalizeText(prior[guardId]);
    const incoming=latestCsvById.get(id);
    if(!id || !incoming || normalizeCode(incoming[csvJuridicalIndex])!==code || !cvpIs55(incoming[csvBvpzIndex])) {
      throw new Error("Nepilnas arba pasikeitusios apimties šaltinis; ankstesnė aktuali bazė išsaugota. ID: "+id);
    }
  }
  for(const inputId of latestCsvIds){
    const row=latestCsvById.get(inputId);
    if(!row)continue;
    for(let i=0;i<row.length;i++){
      const v=normalizeText(row[i]);
      if(/^[=+@-]/.test(v)&&!(i===csvValueIndex&&/^[+-]?\d+[.,]?\d*$/.test(v))&&!(i===csvSupplierIndex&&v==="-"))throw new Error("Nesaugi Excel formulę primenanti CSV reikšmė, ID: "+inputId);
    }
  }
  const placePlan=cvpBuildPlacePlan(workbook,analysis.contracts);
  cvpLocTableRows(workbook,"tblSutartysPadaliniai",LINK_HEADERS);
  cvpLocTableRows(workbook,"tblCVPRysiuIstorija",LINK_HISTORY_HEADERS);
  const changeLog: CvpChange[] = [];
  const newGarantDateIndex =
    findHeaderIndex(newDataHeaders, "Garantinio_rasto_data");


  // ============================================================
  // 16. COUNTERS
  // ============================================================

  let skippedExpired =
    0;

  let skippedNotRegistered =
    0;

  let skippedBvpz =
    0;

  let logicalMatches =
    0;

  let logicalMatchesChanged =
    0;

  let logicalMatchesUnchanged =
    0;

  let newCount =
    0;

  let changedCount =
    0;

  let unchangedCount =
    0;

  let registeredRowsMatched =
    0;

  let candidateRows =
    0;

  const rowsToWrite:
    (string | number | boolean)[][] =
    [];

  // ============================================================
  // 17. MAIN BUSINESS LOGIC
  // ============================================================

  let processedRows =
    0;

  for (
    let rowIndex = 0;
    rowIndex < latestCsvIds.length;
    rowIndex++
  ) {

    const row =
      latestCsvById.get(
        latestCsvIds[rowIndex]
      );

    if (
      !row
    ) {
      continue;
    }

    processedRows++;

    // ----------------------------------------------------------
    // Juridical code
    // ----------------------------------------------------------

    const juridinisKodas =
      normalizeCode(
        row[csvJuridicalIndex]
      );

    // ----------------------------------------------------------
    // Registration filter
    // ----------------------------------------------------------

    if (
      !juridinisKodas ||
      !watchedCodes.has(
        juridinisKodas
      )
    ) {

      skippedNotRegistered++;

      continue;
    }

    registeredRowsMatched++;

    // ----------------------------------------------------------
    // Validity filter
    // ----------------------------------------------------------

    const galiojaIki =
      normalizeDate(
        row[csvValidUntilIndex]
      );

    if (!galiojaIki) throw new Error("Trūksta galiojimo datos: "+normalizeText(row[csvIdIndex]));
    if (galiojaIki < safeTodayIso) {
      skippedExpired++; // Excluded from current, not from historical version updates.
      // Keep new historical-only IDs out of the daily change feed, but never
      // discard a newer version of an already tracked contract.
      if (!archiveById.has(normalizeText(row[csvIdIndex]))) continue;
    }

    // ----------------------------------------------------------
    // Optional BVPZ filter
    // ----------------------------------------------------------

    if (!cvpIs55(row[csvBvpzIndex])) {
      skippedBvpz++;
      continue;
    }

    // ----------------------------------------------------------
    // Candidate
    // ----------------------------------------------------------

    candidateRows++;

    const id =
      normalizeText(
        row[csvIdIndex]
      );

    const currentEdit =
      normalizeDate(
        row[csvEditIndex]
      );

    const logicalKey =
      makeLogicalKeyFromCsv(
        row,
        csvJuridicalIndex,
        csvContractIndex,
        csvPurchaseIndex,
        csvSupplierCodeIndex,
        csvObjectIndex
      );

    const exact =
      archiveById.get(
        id
      );

    let status =
      "";

    // ==========================================================
    // EXACT ID MATCH
    // ==========================================================

    if (exact) {
      if (currentEdit > exact.edit) {
        status = "Pakeista";
        changedCount++;
      } else {
        const provisional = mapCsvRowToNewDataTable(row, "", newDataHeaders,
          csvIdIndex, csvContractIndex, csvJuridicalIndex, csvOrganizationIndex,
          csvObjectIndex, csvPurchaseIndex, csvBvpzIndex, csvSupplierIndex,
          csvSupplierCodeIndex, csvValueIndex, csvSignedDateIndex, csvValidUntilIndex,
          csvPublishedDateIndex, csvEditIndex, csvTypeIndex, analysis.extraById[id] || {});
        const oldSupplierCode=normalizeCode(exact.row[findHeaderIndex(archiveHeaders,"Tiekejo_kodas")]);
        const newSupplierCode=normalizeCode(row[csvSupplierCodeIndex]);
        const differences = cvpDiffFields(exact.row, archiveHeaders, provisional, newDataHeaders)
          .filter(x => {
            if(x.field==="Garantinis raštas")return false;
            if(x.field==="Objektas"&&cvpUnwrapCsvText(x.oldValue)===cvpUnwrapCsvText(x.newValue))return false;
            if(x.field==="Tiekėjas"&&oldSupplierCode&&oldSupplierCode===newSupplierCode&&cvpSupplierQuoteKey(x.oldValue)===cvpSupplierQuoteKey(x.newValue))return false;
            return true;
          });
        if (differences.length > 0) throw new Error("Vienodos datos, skirtingo turinio konfliktas: " + id+"; laukai: "+differences.map(x=>x.field).join(", "));
        unchangedCount++;
        continue;
      }
    } else {
      const logical = logicalKey ? archiveByLogical.get(logicalKey) : undefined;
      if (logical) {
        logicalMatches++;
        // Separate source identifiers must not silently overwrite one another.
        if (currentEdit <= logical.edit) throw new Error("Neaiškus skirtingų ID loginis atitikimas: " + id);
        status = "Pakeista";
        logicalMatchesChanged++;
        changedCount++;
      } else {
        status = "Nauja";
        newCount++;
      }
    }

    // ==========================================================
    // MAP RESULT
    // ==========================================================

    const mapped =
      mapCsvRowToNewDataTable(
        row,
        status,
        newDataHeaders,
        csvIdIndex,
        csvContractIndex,
        csvJuridicalIndex,
        csvOrganizationIndex,
        csvObjectIndex,
        csvPurchaseIndex,
        csvBvpzIndex,
        csvSupplierIndex,
        csvSupplierCodeIndex,
        csvValueIndex,
        csvSignedDateIndex,
        csvValidUntilIndex,
        csvPublishedDateIndex,
        csvEditIndex,
        csvTypeIndex,
        analysis.extraById[id] || {}
      );

      // V3.3: garanto data ir ankstesnė versija istorijai
      const previous =
        exact
          ? exact
          : (logicalKey ? archiveByLogical.get(logicalKey) : undefined);
      const extraNow = analysis.extraById[id];
      if (newGarantDateIndex >= 0 && extraNow && extraNow["Garantinis_raštas"].indexOf("TAIP") === 0) {
        const oldGarantDateIndex = findHeaderIndex(archiveHeaders, "Garantinio_rasto_data");
        const oldDate =
          previous && oldGarantDateIndex >= 0
            ? normalizeDate(previous.row[oldGarantDateIndex])
            : "";
        mapped[newGarantDateIndex] = oldDate;
      }
      changeLog.push({
        id,
        status,
        newRow: mapped,
        oldRow: status === "Pakeista" && previous ? previous.row : null
      });


    rowsToWrite.push(
      mapped
    );
  }

  // ============================================================
  // 17A. V3.2 GUARD: EVERY CSV CONTRACT MUST BE PROCESSED
  // ============================================================

  if (
    processedRows !==
    latestCsvById.size
  ) {

    return JSON.stringify({

      status: "ERROR",

      version: "FINAL_V3.9_STAGE9_CANDIDATE",

      error:
        "Apdorota ne visos CSV sutartys. Excel lentelės nekeistos.",

      processedRows,

      latestCsvByIdCount:
        latestCsvById.size,

      sourceFileName:
        safeSourceFileName,

      todayIso:
        safeTodayIso,

      durationMs:
        Date.now() - started
    });
  }

  // ============================================================
  // 18. CLEAR CURRENT NEW DATA SNAPSHOT
  // ============================================================

  // V3.2: the snapshot is replaced only when there is something new,
  // so a repeated run with the same CSV keeps the last detected changes.
  const oldNewDataRowCount =
    newDataTable.getRowCount();

  if (
    rowsToWrite.length > 0 &&
    oldNewDataRowCount > 0
  ) {

    try {

      // V3.2: remove old rows so no blank rows stay on top
      newDataTable.deleteRowsAt(
        0,
        oldNewDataRowCount
      );

    } catch (e) {

      newDataTable
        .getRangeBetweenHeaderAndTotal()
        .clear(
          ExcelScript.ClearApplyTo.contents
        );
    }
  }

  // ============================================================
  // 19. WRITE NEW / CHANGED
  // ============================================================

  if (
    rowsToWrite.length > 0
  ) {

    newDataTable.addRows(
      -1,
      rowsToWrite
    );

    const archiveWriteRows =
      rowsToWrite.map(
        (row) =>
          mapRowBetweenTables(
            row,
            newDataHeaders,
            archiveHeaders
          )
      );

    archiveTable.addRows(
      -1,
      archiveWriteRows
    );
  }

  // ============================================================
  // 19A. V3.3: ISTORIJA, POKYČIAI, AKTUALI BAZĖ, DOKUMENTAI, KONTROLĖ
  // ============================================================

  let post: CvpPostResult | null = null;
  let postError = "";
  try {
    const registryNames: { [code: string]: string } = {};
    const regNameIndex = findHeaderIndex(registrationHeaders, "Mokykla");
    const watchedList: string[] = [];
    for (const row of registrationRows) {
      const code = normalizeCode(row[regCodeIndex]);
      if (!code || !watchedCodes.has(code) || watchedList.indexOf(code) >= 0) {
        continue;
      }
      watchedList.push(code);
      registryNames[code] = regNameIndex >= 0 ? normalizeText(row[regNameIndex]) : code;
    }
    post = postProcess(workbook, {
      pirkimai: pirkCut,
      today: safeTodayIso,
      analysis,
      changes: changeLog,
      newDataHeaders,
      archiveHeaders,
      watchedCodes: watchedList,
      registryNames,
      placePlan,
      sourceFileName:safeSourceFileName
    });
  } catch (e) {
    postError = String(e);
  }


  // ============================================================
  // 20. RETURN DIAGNOSTICS
  // ============================================================

  if (postError || (post && (post.termError || post.purchasesError || post.registrasError))) {
    throw new Error("Poimportinė klaida: " + [postError, post?.termError, post?.purchasesError, post?.registrasError].filter(v => Boolean(v)).join("; "));
  }
  return JSON.stringify({

    status:
      "OK",

    version:
      "FINAL_V3.9_STAGE9_CANDIDATE",

    sourceFileName:
      safeSourceFileName,

    todayIso:
      safeTodayIso,

    watchedRegistrationCodes:
      watchedCodes.size,

    csvPhysicalRows:
      dataRows.length,

    csvRecordsParsed:
      dataRows.length,

    latestCsvByIdCount:
      latestCsvById.size,

    processedRows,

    registeredRowsMatched,

    candidateRows,

    rowsWritten:
      rowsToWrite.length,

    newCount,

    changedCount,

    unchangedCount,

    skippedExpired,

    skippedNotRegistered,

    skippedBvpz,

    skippedMalformed,

    duplicateCsvRows,

    logicalMatches,

    logicalMatchesChanged,

    logicalMatchesUnchanged,

    archiveRowsRead:
      archiveRows.length,

    archiveIndexedById:
      archiveById.size,

    archiveLogicalKeyCount,

    archiveIndexedByLogical:
      archiveByLogical.size,

    bvpzTableFound,

    bvpzFilterApplied,

    bvpzCodesAvailable:
      bvpzCodes.size,

    csvIdIndex,

    csvJuridicalIndex,

    csvValidUntilIndex,

    csvEditIndex,

    csvBvpzIndex,

    docsColumn: analysis.docsColumn,
    post,
    postError,
    durationMs:
      Date.now() - started
  });
}


// =================================================================
// VALIDATE ISO DATE
// =================================================================

function isValidIsoDate(
  value: string
): boolean {

  if (
    !/^\d{4}-\d{2}-\d{2}$/.test(
      value
    )
  ) {

    return false;
  }

  const parts =
    value.split("-");

  const year =
    Number(parts[0]);

  const month =
    Number(parts[1]);

  const day =
    Number(parts[2]);

  if (
    month < 1 ||
    month > 12 ||
    day < 1 ||
    day > 31
  ) {

    return false;
  }

  const testDate =
    new Date(
      Date.UTC(
        year,
        month - 1,
        day
      )
    );

  return (
    testDate.getUTCFullYear() === year &&
    testDate.getUTCMonth() === month - 1 &&
    testDate.getUTCDate() === day
  );
}


// =================================================================
// TABLE HEADERS
// =================================================================

function getTableHeaders(
  table: ExcelScript.Table
): string[] {

  const values =
    table
      .getHeaderRowRange()
      .getValues();

  if (
    values.length === 0 ||
    values[0].length === 0
  ) {

    return [];
  }

  return values[0].map(
    (value) =>
      normalizeText(value)
  );
}


// =================================================================
// TABLE ROWS
// =================================================================

function getTableRows(
  table: ExcelScript.Table
): (string | number | boolean)[][] {

  if (
    table.getRowCount() === 0
  ) {

    return [];
  }

  return table
    .getRangeBetweenHeaderAndTotal()
    .getValues();
}


// =================================================================
// HEADER INDEX
// =================================================================

function findHeaderIndex(
  headers: string[],
  wanted: string
): number {

  const safeWanted =
    normalizeHeader(wanted);

  for (
    let i = 0;
    i < headers.length;
    i++
  ) {

    if (
      normalizeHeader(headers[i]) ===
      safeWanted
    ) {

      return i;
    }
  }

  return -1;
}


// =================================================================
// CSV HEADER INDEX
// =================================================================

function findCsvHeaderIndex(
  headers: string[],
  possibleNames: string[]
): number {

  const normalizedHeaders =
    headers.map(
      (h) =>
        normalizeHeader(h)
    );

  for (
    const name of possibleNames
  ) {

    const normalizedName =
      normalizeHeader(name);

    const index =
      normalizedHeaders.indexOf(
        normalizedName
      );

    if (
      index >= 0
    ) {

      return index;
    }
  }

  return -1;
}


// =================================================================
// NORMALIZE HEADER
// =================================================================

function normalizeHeader(
  value:
    string |
    number |
    boolean |
    undefined
): string {

  return normalizeText(value)
    .replace(
      /\s+/g,
      " "
    )
    .toLowerCase();
}


// =================================================================
// NORMALIZE TEXT
// =================================================================

function normalizeText(
  value:
    string |
    number |
    boolean |
    undefined
): string {

  if (
    value === undefined ||
    value === null
  ) {

    return "";
  }

  return String(value)
    .replace(
      /^\uFEFF/,
      ""
    )
    .trim();
}


// =================================================================
// NORMALIZE CODE
// =================================================================

function normalizeCode(
  value:
    string |
    number |
    boolean |
    undefined
): string {

  return normalizeText(value)
    .replace(
      /\s+/g,
      ""
    );
}


// =================================================================
// NORMALIZE DATE
// =================================================================

function normalizeDate(
  value:
    string |
    number |
    boolean |
    undefined
): string {

  if (
    value === undefined ||
    value === null ||
    value === ""
  ) {

    return "";
  }

  // --------------------------------------------------------------
  // Excel serial date
  // --------------------------------------------------------------

  if (
    typeof value === "number"
  ) {

    const milliseconds =
      Date.UTC(
        1899,
        11,
        30
      ) +
      value *
      86400000;

    return new Date(
      milliseconds
    )
      .toISOString()
      .slice(
        0,
        10
      );
  }

  const text =
    normalizeText(value);

  if (
    !text
  ) {

    return "";
  }

  // --------------------------------------------------------------
  // ISO date
  // --------------------------------------------------------------

  const isoMatch =
    text.match(
      /(\d{4}-\d{2}-\d{2})/
    );

  if (
    isoMatch &&
    isValidIsoDate(
      isoMatch[1]
    )
  ) {

    return isoMatch[1];
  }

  // --------------------------------------------------------------
  // Numeric Excel date stored as text
  // --------------------------------------------------------------

  const numericText =
    text.replace(
      ",",
      "."
    );

  if (
    /^\d+(\.\d+)?$/.test(
      numericText
    )
  ) {

    const numericValue =
      Number(
        numericText
      );

    if (
      !Number.isNaN(
        numericValue
      )
    ) {

      const milliseconds =
        Date.UTC(
          1899,
          11,
          30
        ) +
        numericValue *
        86400000;

      return new Date(
        milliseconds
      )
        .toISOString()
        .slice(
          0,
          10
        );
    }
  }

  // --------------------------------------------------------------
  // Lithuanian date format:
  // DD.MM.YYYY
  // --------------------------------------------------------------

  const ltMatch =
    text.match(
      /^(\d{1,2})\.(\d{1,2})\.(\d{4})$/
    );

  if (
    ltMatch
  ) {

    const day =
      ltMatch[1].padStart(
        2,
        "0"
      );

    const month =
      ltMatch[2].padStart(
        2,
        "0"
      );

    const year =
      ltMatch[3];

    const result =
      `${year}-${month}-${day}`;

    if (
      isValidIsoDate(
        result
      )
    ) {

      return result;
    }
  }

  return "";
}


// =================================================================
// COMPARE DATE STRINGS
// =================================================================

function compareDateStrings(
  a: string,
  b: string
): number {

  const safeA =
    normalizeText(a);

  const safeB =
    normalizeText(b);

  if (
    safeA === safeB
  ) {

    return 0;
  }

  if (
    !safeA
  ) {

    return -1;
  }

  if (
    !safeB
  ) {

    return 1;
  }

  return safeA > safeB
    ? 1
    : -1;
}


// =================================================================
// LOGICAL KEY FROM CSV
// =================================================================

function makeLogicalKeyFromCsv(
  row: string[],
  juridicalIndex: number,
  contractIndex: number,
  purchaseIndex: number,
  supplierIndex: number,
  objectIndex: number
): string {

  const juridinis =
    safeCsvValue(
      row,
      juridicalIndex
    );

  const contract =
    safeCsvValue(
      row,
      contractIndex
    );

  const purchase =
    safeCsvValue(
      row,
      purchaseIndex
    );

  const supplier =
    safeCsvValue(
      row,
      supplierIndex
    );

  const object =
    safeCsvValue(
      row,
      objectIndex
    )
      .toLowerCase()
      .replace(
        /\s+/g,
        " "
      );

  if (
    !juridinis ||
    (
      !contract &&
      !purchase
    ) ||
    !supplier
  ) {

    return "";
  }

  return [
    normalizeCode(juridinis),
    contract.toLowerCase(),
    purchase.toLowerCase(),
    normalizeCode(supplier),
    object
  ].join("|");
}


// =================================================================
// LOGICAL KEY FROM ARCHIVE
// =================================================================

function makeLogicalKeyFromArchive(
  row:
    (string | number | boolean)[],
  regIndex: number,
  contractIndex: number,
  purchaseIndex: number,
  supplierIndex: number,
  objectIndex: number
): string {

  if (
    regIndex < 0 ||
    contractIndex < 0 ||
    purchaseIndex < 0 ||
    supplierIndex < 0 ||
    objectIndex < 0
  ) {

    return "";
  }

  if (
    regIndex >= row.length ||
    contractIndex >= row.length ||
    purchaseIndex >= row.length ||
    supplierIndex >= row.length ||
    objectIndex >= row.length
  ) {

    return "";
  }

  const juridinis =
    normalizeCode(
      row[regIndex]
    );

  const contract =
    normalizeText(
      row[contractIndex]
    );

  const purchase =
    normalizeText(
      row[purchaseIndex]
    );

  const supplier =
    normalizeCode(
      row[supplierIndex]
    );

  const object =
    normalizeText(
      row[objectIndex]
    )
      .toLowerCase()
      .replace(
        /\s+/g,
        " "
      );

  if (
    !juridinis ||
    (
      !contract &&
      !purchase
    ) ||
    !supplier
  ) {

    return "";
  }

  return [
    juridinis,
    contract.toLowerCase(),
    purchase.toLowerCase(),
    supplier,
    object
  ].join("|");
}


// =================================================================
// SAFE CSV VALUE
// =================================================================

function safeCsvValue(
  row: string[],
  index: number
): string {

  if (
    index < 0 ||
    index >= row.length
  ) {

    return "";
  }

  return normalizeText(
    row[index]
  );
}


// =================================================================
// MAP CSV ROW TO NEW DATA TABLE
// =================================================================

function mapCsvRowToNewDataTable(
  row: string[],
  status: string,
  targetHeaders: string[],
  idIndex: number,
  contractIndex: number,
  juridicalIndex: number,
  organizationIndex: number,
  objectIndex: number,
  purchaseIndex: number,
  bvpzIndex: number,
  supplierIndex: number,
  supplierCodeIndex: number,
  valueIndex: number,
  signedDateIndex: number,
  validUntilIndex: number,
  publishedDateIndex: number,
  editIndex: number,
  typeIndex: number,
  extra: { [key: string]: string }
):
  (string | number | boolean)[] {

  const values:
    {
      [key: string]:
      string |
      number |
      boolean
    } = {};

  values["Sutarties_ID"] =
    safeCsvValue(
      row,
      idIndex
    );

  values["Sutarties_numeris"] =
    safeCsvValue(
      row,
      contractIndex
    );

  values["Juridinis_kodas"] =
    normalizeCode(
      safeCsvValue(
        row,
        juridicalIndex
      )
    );

  values["Mokykla"] =
    safeCsvValue(
      row,
      organizationIndex
    );

  values["Objektas"] =
    safeCsvValue(
      row,
      objectIndex
    );

  values["Pirkimo_numeris"] =
    safeCsvValue(
      row,
      purchaseIndex
    );

  values["BVPZ_kodas"] =
    safeCsvValue(
      row,
      bvpzIndex
    );

  values["Tiekejas"] =
    safeCsvValue(
      row,
      supplierIndex
    );

  values["Tiekejo_kodas"] =
    safeCsvValue(
      row,
      supplierCodeIndex
    );

  values["Verte"] =
    normalizeMoney(
      safeCsvValue(
        row,
        valueIndex
      )
    );

  values["Pasirasymo_data"] =
    normalizeDate(
      safeCsvValue(
        row,
        signedDateIndex
      )
    );

  values["Galioja_iki"] =
    normalizeDate(
      safeCsvValue(
        row,
        validUntilIndex
      )
    );

  values["Paskelbimo_data"] =
    normalizeDate(
      safeCsvValue(
        row,
        publishedDateIndex
      )
    );

  values["Paskutinio_redagavimo_data"] =
    normalizeDate(
      safeCsvValue(
        row,
        editIndex
      )
    );

  values["Statusas"] =
    status;

  values["Nuskaitymo_data"] =
    new Date()
      .toISOString();

  // V3.3: papildomi laukai (tipas, CPO, BVPŽ pavadinimas, nuoroda, garantas)
  const extraKeys = Object.keys(extra || {});
  for (let k = 0; k < extraKeys.length; k++) {
    values[extraKeys[k]] = extra[extraKeys[k]];
  }

  return targetHeaders.map(
    (header) => {

      const key =
        normalizeText(
          header
        );

      return (
        values[key] ?? ""
      );
    }
  );
}


// =================================================================
// MAP NEW DATA ROW TO ARCHIVE TABLE
// =================================================================

function mapRowBetweenTables(
  row:
    (string | number | boolean)[],
  fromHeaders:
    string[],
  toHeaders:
    string[]
):
  (string | number | boolean)[] {

  const values:
    {
      [key: string]:
      string |
      number |
      boolean
    } = {};

  const count =
    Math.min(
      row.length,
      fromHeaders.length
    );

  for (
    let i = 0;
    i < count;
    i++
  ) {

    const header =
      normalizeText(
        fromHeaders[i]
      );

    if (
      header
    ) {

      values[header] =
        row[i];
    }
  }

  return toHeaders.map(
    (header) => {

      const key =
        normalizeText(
          header
        );

      if (
        normalizeHeader(key) ===
        "archyvavimo_data"
      ) {

        return new Date()
          .toISOString();
      }

      return (
        values[key] ?? ""
      );
    }
  );
}


// =================================================================
// NORMALIZE MONEY
// =================================================================

function normalizeMoney(
  value:
    string |
    number |
    boolean |
    undefined
):
  string |
  number {

  const text =
    normalizeText(value);

  if (
    !text
  ) {

    return "";
  }

  const cleaned =
    text.replace(
      /\s/g,
      ""
    );

  if (
    !cleaned
  ) {

    return "";
  }

  const commaIndex =
    cleaned.lastIndexOf(",");

  let normalized =
    cleaned;

  if (
    commaIndex >= 0
  ) {

    normalized =
      cleaned.substring(
        0,
        commaIndex
      )
        .replace(
          /\./g,
          ""
        ) +
      "." +
      cleaned.substring(
        commaIndex + 1
      );
  }

  const numericValue =
    Number(
      normalized
    );

  if (
    Number.isNaN(
      numericValue
    )
  ) {

    return text;
  }

  return numericValue;
}


// =================================================================
// REAL SEMICOLON CSV PARSER
// =================================================================

function parseCsvSemicolon(
  text: string
): string[][] {

  const rows:
    string[][] = [];

  let row:
    string[] = [];

  let field =
    "";

  let inQuotes =
    false;

  const safeText =
    String(text ?? "");

  const normalizedText =
    safeText.replace(
      /^\uFEFF/,
      ""
    );

  for (
    let i = 0;
    i < normalizedText.length;
    i++
  ) {

    const character =
      normalizedText[i];

    // ----------------------------------------------------------
    // Inside quoted field
    // ----------------------------------------------------------

    if (
      inQuotes
    ) {

      if (
        character === '"'
      ) {

        if (
          i + 1 <
          normalizedText.length &&
          normalizedText[i + 1] === '"'
        ) {

          field += '"';

          i++;

        } else {

          inQuotes =
            false;
        }

      } else {

        field +=
          character;
      }

      continue;
    }

    // ----------------------------------------------------------
    // Start quoted field
    // ----------------------------------------------------------

    if (
      character === '"'
    ) {

      inQuotes =
        true;

      continue;
    }

    // ----------------------------------------------------------
    // Separator
    // ----------------------------------------------------------

    if (
      character === ';'
    ) {

      row.push(
        field
      );

      field =
        "";

      continue;
    }

    // ----------------------------------------------------------
    // CR
    // ----------------------------------------------------------

    if (
      character === '\r'
    ) {

      if (
        i + 1 <
        normalizedText.length &&
        normalizedText[i + 1] === '\n'
      ) {

        i++;
      }

      row.push(
        field
      );

      field =
        "";

      if (
        row.length > 1 ||
        normalizeText(row[0]) !== ""
      ) {

        rows.push(
          row
        );
      }

      row =
        [];

      continue;
    }

    // ----------------------------------------------------------
    // LF
    // ----------------------------------------------------------

    if (
      character === '\n'
    ) {

      row.push(
        field
      );

      field =
        "";

      if (
        row.length > 1 ||
        normalizeText(row[0]) !== ""
      ) {

        rows.push(
          row
        );
      }

      row =
        [];

      continue;
    }

    // ----------------------------------------------------------
    // Normal character
    // ----------------------------------------------------------

    field +=
      character;
  }

  // ------------------------------------------------------------
  // Final field
  // ------------------------------------------------------------
  if (inQuotes) throw new Error("Neuždarytos CSV kabutės.");
  row.push(
    field
  );

  if (
    row.length > 1 ||
    normalizeText(row[0]) !== ""
  ) {

    rows.push(
      row
    );
  }

  return rows;
}


// =================================================================
// =================================================================
// V3.3 PAPILDYMAI: sutarčių analizė, garantai, istorija, pokyčiai,
// aktuali bazė, sutarčių dokumentai ir KONTROLĖ puslapis
// =================================================================
// =================================================================

interface CvpDoc {
  fileId: number;
  name: string;
  kind: string;
  url: string;
}

interface CvpContract {
  id: string;
  code: string;
  org: string;
  numberText: string;
  numKey: string;
  objectText: string;
  purchase: string;
  bvpz: string;
  bvpzName: string;
  supplier: string;
  supplierCode: string;
  value: number;
  signed: string;
  published: string;
  validUntil: string;
  edit: string;
  type: string;
  docs: CvpDoc[];
  docsKnown: boolean;
  isTermination: boolean;
  isAmendment: boolean;
  terminatedOn: string;
  termState: string;
  termNote: string;
  endDate: string;
  valid: boolean;
  main: boolean;
  groupKey: string;
  url: string;
}

interface CvpGroup {
  key: string;
  code: string;
  org: string;
  supplier: string;
  supplierCode: string;
  ids: string[];
  relevant: boolean;
  garant: string;
  extMissing: boolean;
  garantUrl: string;
  garantName: string;
  endDate: string;
  value: number;
  numbers: string[];
}

interface CvpAnalysis {
  contracts: CvpContract[];
  byId: { [id: string]: CvpContract };
  groups: CvpGroup[];
  groupByKey: { [key: string]: CvpGroup };
  extraById: { [id: string]: { [key: string]: string } };
  docsColumn: boolean;
  signals: CvpTermSignal[];
}

// Sutarties nutraukimo požymis (CVP IS įrašas arba dokumentas „...nutrauk...“)
interface CvpTermSignal {
  key: string;
  recordId: string;
  code: string;
  org: string;
  supplier: string;
  source: string;
  evidence: string;
  url: string;
  date: string;
  targets: string[];
  markRecord: boolean;
  decision: string;
  decisionDate: string;
  firstSeen: string;
  effective: string;
  state: string;
  relevant: boolean;
  inTable: boolean;
}

// Vartotojo patikrinimas lentelėje tblNutraukimai
interface CvpTermDecision {
  result: string;
  date: string;
  firstSeen: string;
}

interface CvpCsvIndexes {
  id: number;
  numberIdx: number;
  objectIdx: number;
  purchase: number;
  bvpz: number;
  bvpzName: number;
  published: number;
  org: number;
  code: number;
  supplier: number;
  supplierCode: number;
  value: number;
  signed: number;
  validUntil: number;
  edit: number;
  type: number;
  docs: number;
}

interface CvpChange {
  id: string;
  status: string;
  newRow: (string | number | boolean)[];
  oldRow: (string | number | boolean)[] | null;
}

interface CvpPirkCut {
  contracts: string;
  section: string | null;
  scanned: number;
  fetchedAt: string;
}

interface CvpPurchase {
  id: string;
  code: string;
  title: string;
  caName: string;
  by: string;
  published: string;
  deadline: string;
  procedure: string;
  cvpStatus: string;
  awardDate: string;
  fetchedAt: string;
  state: string;
  stateText: string;
  contractText: string;
}

interface CvpPostInput {
  sourceFileName:string;
  placePlan: CvpPlacePlan;
  pirkimai: CvpPirkCut;
  today: string;
  analysis: CvpAnalysis;
  changes: CvpChange[];
  newDataHeaders: string[];
  archiveHeaders: string[];
  watchedCodes: string[];
  registryNames: { [code: string]: string };
}

interface CvpPostResult {
  historyAdded: number;
  changesAdded: number;
  historySeeded: number;
  expiredAdded: number;
  backfilledNew: number;
  backfilledArchive: number;
  currentRows: number;
  documentRows: number;
  kontroleWritten: boolean;
  kontroleRows: number;
  institutions: number;
  noContract: number;
  noGarant: number;
  extGarant: number;
  ending90: number;
  termSignals: number;
  termToCheck: number;
  termTableWritten: boolean;
  termError: string;
  purchases: number;
  purchasesRunning: number;
  purchasesSource: string;
  purchasesTableWritten: boolean;
  purchasesError: string;
  registrasRows: number;
  registrasChanged: number;
  registrasUnmatched: number;
  registrasError: string;
}

const CVP_BASE_URL = "https://eviesiejipirkimai.lt";
const GARANT_RE = /garant|laidav|draud|u[žz]tik[rt]|polis/i;
const EXT_RE = /prat[ęe]s|termin|galiojim/i;
const AMEND_OBJ_RE = /^(susitarim|papildom|priedas|pakeitim|sutarties pakeitim)/i;
const TERM_RE = /nutrauk/i;
const MAIN_MIN_VALUE = 10000;

// -----------------------------------------------------------------
// Bendros pagalbinės funkcijos
// -----------------------------------------------------------------

function cvpCell(
  row: string[],
  index: number
): string {
  if (index < 0 || index >= row.length) {
    return "";
  }
  return normalizeText(row[index]);
}

function cvpNumber(
  value: string | number | boolean | undefined
): number {
  const money = normalizeMoney(value);
  if (typeof money === "number") {
    return money;
  }
  return 0;
}

function cvpNumKey(
  value: string
): string {
  const text = normalizeText(value).toUpperCase().replace(/\s+/g, "");
  const match = text.match(/^[A-Z0-9ĄČĘĖĮŠŲŪŽ\-\/\.]+/);
  return (match ? match[0] : "").replace(/[\.\-\/]+$/, "");
}

function cvpFixLt(
  value: string
): string {
  const map: { [ch: string]: string } = {
    "à": "ą", "è": "č", "æ": "ę", "ë": "ė", "á": "į", "ð": "š", "ø": "ų", "û": "ū", "þ": "ž",
    "À": "Ą", "È": "Č", "Æ": "Ę", "Ë": "Ė", "Á": "Į", "Ð": "Š", "Ø": "Ų", "Û": "Ū", "Þ": "Ž"
  };
  return String(value || "").replace(/[àèæëáðøûþÀÈÆËÁÐØÛÞ]/g, (ch: string) => map[ch] || ch);
}

function cvpAddDays(
  iso: string,
  days: number
): string {
  const parts = iso.split("-");
  const ms = Date.UTC(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2])) + days * 86400000;
  return new Date(ms).toISOString().slice(0, 10);
}

function cvpDaysBetween(
  fromIso: string,
  toIso: string
): number {
  const a = fromIso.split("-");
  const b = toIso.split("-");
  const ms = Date.UTC(Number(b[0]), Number(b[1]) - 1, Number(b[2])) -
    Date.UTC(Number(a[0]), Number(a[1]) - 1, Number(a[2]));
  return Math.round(ms / 86400000);
}

function cvpMoney(
  value: number
): string {
  if (!value && value !== 0) {
    return "";
  }
  const fixed = Math.abs(value).toFixed(2);
  const parts = fixed.split(".");
  let whole = parts[0];
  let out = "";
  while (whole.length > 3) {
    out = " " + whole.slice(whole.length - 3) + out;
    whole = whole.slice(0, whole.length - 3);
  }
  out = whole + out;
  return (value < 0 ? "-" : "") + out + "," + parts[1] + " €";
}

function cvpHash(
  text: string
): string {
  let h1 = 0x811c9dc5;
  let h2 = 0x01000193;
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    h1 = Math.imul(h1 ^ c, 16777619) >>> 0;
    h2 = Math.imul(h2 + c, 2246822519) >>> 0;
  }
  return h1.toString(16) + h2.toString(16) + "-" + text.length;
}

function cvpDocKind(
  name: string
): string {
  if (GARANT_RE.test(name)) {
    return "Garantas";
  }
  if (TERM_RE.test(name)) {
    return "Nutraukimas";
  }
  if (/susitarim|pakeitim|papildom|prat[ęe]s/i.test(name)) {
    return "Pakeitimas";
  }
  if (/sutart/i.test(name)) {
    return "Sutartis";
  }
  return "Kita";
}

function cvpContractUrl(
  code: string,
  numberText: string
): string {
  return CVP_BASE_URL +
    "/index.php?option=com_vptpublic&task=sutartys&Itemid=109&filter_show=1&filter_limit=10&filter_jarcode=" +
    encodeURIComponent(code) +
    (numberText ? "&filter_number=" + encodeURIComponent(numberText) : "");
}

function cvpRowFor(
  headers: string[],
  values: { [key: string]: string | number | boolean }
): (string | number | boolean)[] {
  return headers.map((header: string) => {
    const key = normalizeText(header);
    const value = values[key];
    return value === undefined ? "" : value;
  });
}

function cvpHeaderIndex(
  headers: string[],
  name: string
): number {
  return findHeaderIndex(headers, name);
}

function cvpTableIsBlank(
  rows: (string | number | boolean)[][]
): boolean {
  for (const row of rows) {
    for (const cell of row) {
      if (normalizeText(cell) !== "") {
        return false;
      }
    }
  }
  return true;
}

function cvpReplaceRows(
  table: ExcelScript.Table,
  rows: (string | number | boolean)[][]
): void {
  // Perrašoma vietoje: Excel Online ne visada ištrina daug eilučių vienu kartu.
  let count = table.getRowCount();
  if (rows.length === 0) {
    if (count > 0) {
      table.getRangeBetweenHeaderAndTotal().clear(ExcelScript.ClearApplyTo.contents);
    }
    return;
  }
  const width = rows[0].length;
  if (count < rows.length) {
    table.addRows(-1, rows.slice(count));
    if (count > 0) {
      table.getRangeBetweenHeaderAndTotal().getAbsoluteResizedRange(count, width).setValues(rows.slice(0, count));
    }
  } else {
    table.getRangeBetweenHeaderAndTotal().getAbsoluteResizedRange(rows.length, width).setValues(rows);
  }
  // perteklinės eilutės trinamos iš galo dalimis po 50
  count = table.getRowCount();
  let guard = 0;
  while (count > rows.length && guard < 200) {
    guard++;
    const chunk = Math.min(50, count - rows.length);
    try {
      table.deleteRowsAt(count - chunk, chunk);
    } catch (e) {
      const extra = table.getRangeBetweenHeaderAndTotal().getRow(rows.length).getAbsoluteResizedRange(count - rows.length, width);
      extra.clear(ExcelScript.ClearApplyTo.contents);
      break;
    }
    count = table.getRowCount();
  }
}

function cvpAppendRows(
  table: ExcelScript.Table,
  rows: (string | number | boolean)[][]
): void {
  if (rows.length === 0) {
    return;
  }
  const count = table.getRowCount();
  if (count > 0) {
    const existing = getTableRows(table);
    if (cvpTableIsBlank(existing)) {
      table.deleteRowsAt(0, count);
    }
  }
  table.addRows(-1, rows);
}

// -----------------------------------------------------------------
// Dokumentų stulpelio skaitymas
// -----------------------------------------------------------------

function cvpParseDocs(
  text: string,
  contractId: string,
  hasColumn: boolean
): { known: boolean; docs: CvpDoc[] } {
  const docs: CvpDoc[] = [];
  if (!hasColumn) {
    return { known: false, docs };
  }
  const safe = normalizeText(text);
  if (safe === "?") {
    return { known: false, docs };
  }
  if (!safe) {
    return { known: true, docs };
  }
  const parts = safe.split(" ;; ");
  for (const part of parts) {
    const cut = part.indexOf("::");
    if (cut <= 0) {
      continue;
    }
    const fileId = Number(part.slice(0, cut).trim());
    const name = part.slice(cut + 2).trim();
    if (!fileId || !name) {
      continue;
    }
    docs.push({
      fileId,
      name,
      kind: cvpDocKind(name),
      url: CVP_BASE_URL + "/download.php?dok_id=" + contractId + "&file_id=" + fileId
    });
  }
  return { known: true, docs };
}

// -----------------------------------------------------------------
// Sutarčių analizė
// -----------------------------------------------------------------

function analyzeContracts(
  ids: string[],
  rowsById: Map<string, string[]>,
  watchedCodes: Set<string>,
  today: string,
  ix: CvpCsvIndexes,
  decisions: { [key: string]: CvpTermDecision }
): CvpAnalysis {
  const contracts: CvpContract[] = [];
  const byId: { [id: string]: CvpContract } = {};
  const docsColumn = ix.docs >= 0;

  for (let i = 0; i < ids.length; i++) {
    const row = rowsById.get(ids[i]);
    if (!row) {
      continue;
    }
    const code = normalizeCode(cvpCell(row, ix.code));
    if (!code || !watchedCodes.has(code)) {
      continue;
    }
    const id = cvpCell(row, ix.id);
    const objectText = cvpCell(row, ix.objectIdx);
    const numberText = cvpCell(row, ix.numberIdx);
    const parsed = cvpParseDocs(cvpCell(row, ix.docs), id, docsColumn);
    const supplierCode = normalizeCode(cvpCell(row, ix.supplierCode));
    const supplier = cvpCell(row, ix.supplier);
    const type = cvpCell(row, ix.type);
    const contract: CvpContract = {
      id,
      code,
      org: cvpCell(row, ix.org),
      numberText,
      numKey: cvpNumKey(numberText),
      objectText,
      purchase: cvpCell(row, ix.purchase),
      bvpz: cvpCell(row, ix.bvpz),
      bvpzName: cvpCell(row, ix.bvpzName),
      supplier,
      supplierCode,
      value: cvpNumber(cvpCell(row, ix.value)),
      signed: normalizeDate(cvpCell(row, ix.signed)),
      published: ix.published >= 0 ? normalizeDate(cvpCell(row, ix.published)) : "",
      validUntil: normalizeDate(cvpCell(row, ix.validUntil)),
      edit: normalizeDate(cvpCell(row, ix.edit)),
      type,
      docs: parsed.docs,
      docsKnown: parsed.known,
      isTermination: TERM_RE.test(objectText),
      isAmendment: AMEND_OBJ_RE.test(objectText),
      terminatedOn: "",
      termState: "",
      termNote: "",
      endDate: "",
      valid: false,
      main: false,
      groupKey: code + "|" + (supplierCode || supplier.toLowerCase()),
      url: cvpContractUrl(code, numberText)
    };
    contracts.push(contract);
    byId[id] = contract;
  }

  // Nutraukimo požymiai:
  //  a) atskiras CVP IS įrašas, kurio objekte „nutrauk...“ (data – jo galiojimo data);
  //  b) dokumentas „...nutrauk...“ prie SP įrašo, kurio galiojimo data ankstesnė
  //     už pagrindinės sutarties – data žinoma;
  //  c) dokumentas „...nutrauk...“ be aiškios datos – „galimai nutraukta, patikrinti“.
  // Vartotojo patikrinimas (tblNutraukimai) turi pirmenybę.
  const signals: CvpTermSignal[] = [];
  const signalByKey: { [key: string]: boolean } = {};
  const signedBefore = (c: CvpContract, r: CvpContract): boolean => !(r.signed && c.signed && c.signed > r.signed);
  const addSignal = (r: CvpContract, key: string, source: string, evidence: string, url: string, date: string, targets: CvpContract[], markRecord: boolean): void => {
    if (signalByKey[key] || targets.length === 0) {
      return;
    }
    signalByKey[key] = true;
    signals.push({
      key, recordId: r.id, code: r.code, org: r.org, supplier: r.supplier,
      source, evidence, url, date,
      targets: targets.map((c: CvpContract) => c.id),
      markRecord, decision: "", decisionDate: "", firstSeen: today,
      effective: "", state: "", relevant: false, inTable: false
    });
  };
  for (const r of contracts) {
    if (r.isTermination) {
      const date = r.validUntil || r.signed;
      const targets = contracts.filter((c: CvpContract) => c.id !== r.id && !c.isTermination && c.groupKey === r.groupKey && signedBefore(c, r) && !!c.validUntil && (!date || c.validUntil > date));
      addSignal(r, r.id + "|objektas", "CVP IS įrašas", r.objectText, r.url, date, targets, false);
      continue;
    }
    for (const d of r.docs) {
      if (d.kind !== "Nutraukimas") {
        continue;
      }
      const key = r.id + "|" + d.fileId;
      const amend = r.type === "SP" || r.isAmendment;
      let dated: CvpContract[] = [];
      if (amend && r.validUntil) {
        dated = contracts.filter((c: CvpContract) => c.id !== r.id && !c.isTermination && c.groupKey === r.groupKey && signedBefore(c, r) && c.validUntil > r.validUntil);
        const same = dated.filter((c: CvpContract) => !!r.numKey && c.numKey === r.numKey);
        if (same.length > 0) {
          dated = same;
        }
      }
      if (dated.length > 0) {
        addSignal(r, key, "Dokumentas", d.name, d.url, r.validUntil, dated, true);
      } else {
        const targets: CvpContract[] = [];
        if (amend) {
          for (const c of contracts) {
            if (c.id !== r.id && !c.isTermination && c.groupKey === r.groupKey && c.type !== "SP" && !c.isAmendment && !!r.numKey && c.numKey === r.numKey) {
              targets.push(c);
            }
          }
        }
        targets.push(r);
        addSignal(r, key, "Dokumentas", d.name, d.url, "", targets, false);
      }
    }
  }
  for (const sg of signals) {
    const dec = decisions[sg.key];
    if (dec) {
      sg.inTable = true;
      sg.decision = dec.result;
      sg.decisionDate = dec.date;
      if (dec.firstSeen) {
        sg.firstSeen = dec.firstSeen;
      }
    }
    sg.relevant = sg.targets.some((id: string) => byId[id].validUntil >= today);
    const label = (sg.source === "CVP IS įrašas" ? "CVP IS įrašas „" : "dokumentas „") + sg.evidence + "“";
    if (sg.decision === "Ne nutraukimas") {
      sg.state = "ATMESTA";
      continue;
    }
    // The institution/supplier group is not proof of contract identity.
    // Different contract numbers or multiple candidates must remain a review signal.
    const sourceRecord = byId[sg.recordId];
    const exactTargets = sg.targets.filter(id => id === sg.recordId ||
      (!!sourceRecord.numKey && byId[id].numKey === sourceRecord.numKey));
    const unambiguous = sg.targets.length === 1 && exactTargets.length === 1;
    let eff = unambiguous ? (sg.decisionDate || sg.date) : "";
    if (unambiguous && !eff && sg.decision === "Nutraukta") {
      const rec = byId[sg.recordId];
      eff = rec && sg.targets.indexOf(rec.id) < 0 && rec.signed ? rec.signed : sg.firstSeen;
    }
    sg.effective = eff;
    if (!eff) {
      sg.state = "GALIMAI";
      for (const id of sg.targets) {
        const c = byId[id];
        if (!c.termState) {
          c.termState = "GALIMAI";
          c.termNote = sg.decision === "Planuojama"
            ? "Planuojamas nutraukimas (data nenurodyta): " + label
            : "Galimai nutraukta – patikrinti " + (sg.source === "CVP IS įrašas" ? "CVP IS įrašą „" : "dokumentą „") + sg.evidence + "“";
        }
      }
      continue;
    }
    sg.state = eff < today ? "NUTRAUKTA" : "NUTRAUKIAMA";
    if (sg.markRecord) {
      byId[sg.recordId].isTermination = true;
    }
    for (const id of sg.targets) {
      const c = byId[id];
      if (c.validUntil && c.validUntil > eff && (!c.terminatedOn || eff < c.terminatedOn)) {
        c.terminatedOn = eff;
        c.termState = "DATA";
        c.termNote = "Nutraukimas " + eff + " pagal " + label + (sg.decision ? " (patikrinta)" : " (nepatikrinta)");
      }
    }
  }

  for (const c of contracts) {
    c.endDate = c.terminatedOn || c.validUntil;
    c.valid = !c.isTermination && !!c.endDate && c.endDate >= today;
    c.main = c.value >= MAIN_MIN_VALUE && !c.isAmendment && !c.isTermination;
  }

  // Grupės: įstaiga + tiekėjas
  const groups: CvpGroup[] = [];
  const groupByKey: { [key: string]: CvpGroup } = {};
  for (const c of contracts) {
    if (!c.valid) {
      continue;
    }
    let g = groupByKey[c.groupKey];
    if (!g) {
      g = {
        key: c.groupKey, code: c.code, org: c.org, supplier: c.supplier, supplierCode: c.supplierCode,
        ids: [], relevant: false, garant: "NETAIKOMA", extMissing: false, garantUrl: "", garantName: "",
        endDate: "", value: 0, numbers: []
      };
      groupByKey[c.groupKey] = g;
      groups.push(g);
    }
    g.ids.push(c.id);
    if (c.main) {
      g.relevant = true;
      g.value += c.value;
    }
    if (c.numKey && g.numbers.indexOf(c.numKey) < 0) {
      g.numbers.push(c.numKey);
    }
  }

  for (const g of groups) {
    const validRows = g.ids.map((id: string) => byId[id]);
    const related: CvpContract[] = [];
    for (const c of contracts) {
      if (c.groupKey !== g.key || c.isTermination) {
        continue;
      }
      if (c.valid || (c.numKey && g.numbers.indexOf(c.numKey) >= 0)) {
        related.push(c);
      }
    }
    let maxG = 0;
    let allKnown = true;
    for (const c of related) {
      if (!c.docsKnown) {
        allKnown = false;
      }
      for (const d of c.docs) {
        if (d.kind === "Garantas" && d.fileId > maxG) {
          maxG = d.fileId;
          g.garantUrl = d.url;
          g.garantName = d.name;
        }
      }
    }
    let maxExt = 0;
    for (const r of validRows) {
      for (const d of r.docs) {
        if (d.kind !== "Garantas" && EXT_RE.test(d.name) && d.fileId > maxExt) {
          maxExt = d.fileId;
        }
      }
      if (r.isAmendment || r.type === "SP") {
        let extends_ = EXT_RE.test(r.objectText);
        if (!extends_) {
          let baseMax = "";
          for (const b of related) {
            if (b.numKey === r.numKey && b.type !== "SP" && !b.isAmendment && b.id < r.id && b.validUntil > baseMax) {
              baseMax = b.validUntil;
            }
          }
          extends_ = !!baseMax && r.validUntil > baseMax;
        }
        if (extends_) {
          const marker = Number(r.id) || 0;
          if (marker > maxExt) {
            maxExt = marker;
          }
        }
      }
    }
    if (g.relevant) {
      g.garant = maxG > 0 ? "TAIP" : (allKnown ? "NE" : "NEŽINOMA");
      g.extMissing = maxG > 0 && maxExt > maxG;
    }
    let end = "";
    for (const r of validRows) {
      if ((g.relevant ? r.main || r.type === "SP" : true) && r.endDate > end) {
        end = r.endDate;
      }
    }
    g.endDate = end;
    // naujausias tiekėjo pavadinimas
    let newest = validRows[0];
    for (const r of validRows) {
      if (r.id > newest.id) {
        newest = r;
      }
    }
    g.supplier = newest.supplier;
    g.org = newest.org;
  }

  const extraById: { [id: string]: { [key: string]: string } } = {};
  for (const c of contracts) {
    const g = c.valid ? groupByKey[c.groupKey] : undefined;
    let garantText = "";
    if (g) {
      if (g.garant === "TAIP") {
        garantText = g.extMissing ? "TAIP (pratęsimui – NE)" : "TAIP";
      } else if (g.garant === "NE") {
        garantText = "NE";
      } else if (g.garant === "NEŽINOMA") {
        garantText = "Nežinoma";
      } else {
        garantText = "Netaikoma";
      }
    }
    extraById[c.id] = {
      "Pirkimo_tipas": c.type,
      "CPO": /^CPO/i.test(c.numberText) ? "TAIP" : "NE",
      "BVPZ_pavadinimas": c.bvpzName,
      "CVP_nuoroda": c.url,
      "Garantinis_raštas": garantText,
      "Garantinio_rasto_nuoroda": g && g.garant === "TAIP" ? g.garantUrl : ""
    };
  }

  return { contracts, byId, groups, groupByKey, extraById, docsColumn, signals };
}

// -----------------------------------------------------------------
// PIRKIMAI: naujosios CVP IS skelbiami pirkimai (VPT API, kompiuterio skriptas V4)
// -----------------------------------------------------------------

const PIRK_MARK = "#CVP_PIRKIMAI";
const PIRK_HEADERS = [
  "Pirkimo_ID", "Juridinis_kodas", "Mokykla", "Pavadinimas", "Perkancioji_organizacija", "Atpazinta_pagal",
  "Paskelbta", "Pasiulymu_terminas", "Procedura", "CVP_IS_busena", "CVP_IS_sutarties_data",
  "Pirkimo_busena", "Sudaryta_sutartis", "Nuoroda", "Duomenys_gauti"
];

function cvpSplitPirkimai(
  text: string
): CvpPirkCut {
  const out: CvpPirkCut = { contracts: text, section: null, scanned: 0, fetchedAt: "" };
  let at = -1;
  if (text.indexOf(PIRK_MARK) === 0 || text.indexOf("﻿" + PIRK_MARK) === 0) {
    at = 0;
  } else {
    const i = text.indexOf("\n" + PIRK_MARK);
    if (i >= 0) {
      at = i + 1;
    }
  }
  if (at < 0) {
    return out;
  }
  out.contracts = text.slice(0, at);
  const rest = text.slice(at);
  const nl = rest.indexOf("\n");
  const markLine = (nl >= 0 ? rest.slice(0, nl) : rest).replace(/\r$/, "");
  const parts = markLine.split(";");
  out.scanned = Number(parts[1]) || 0;
  out.fetchedAt = normalizeText(parts[2] || "");
  out.section = nl >= 0 ? rest.slice(nl + 1) : "";
  return out;
}

function cvpPurchaseUrl(
  id: string
): string {
  return "https://viesiejipirkimai.lt/epps/cft/prepareViewCfTWS.do?resourceId=" + encodeURIComponent(id);
}

// Pirkimo būsena: vykdomas / įvykęs (užbaigtas) / nutrauktas / rinkos konsultacija
function cvpPurchaseState(
  p: CvpPurchase,
  a: CvpAnalysis,
  today: string
): void {
  const deadlineDay = p.deadline.slice(0, 10);
  const linked = a.contracts.filter((c: CvpContract) => !!p.id && normalizeText(c.purchase) === p.id && !c.isTermination);
  linked.sort((x: CvpContract, y: CvpContract) => x.signed.localeCompare(y.signed));
  const describe = (c: CvpContract): string => "sudaryta " + c.signed + " su " + c.supplier + (c.numberText ? " (sut. " + c.numberText + ")" : "");
  p.contractText = "";
  if (/market consultation/i.test(p.procedure)) {
    p.state = "KONSULTACIJA";
    p.stateText = "Rinkos konsultacija" + ((deadlineDay && deadlineDay < today) || /concluded|closed/i.test(p.cvpStatus) ? " (baigta)" : " (vyksta)");
    return;
  }
  if (linked.length > 0) {
    p.state = "ĮVYKĘS";
    p.stateText = "Įvykęs (užbaigtas)";
    p.contractText = describe(linked[0]);
    return;
  }
  if (/cancel|terminat/i.test(p.cvpStatus)) {
    p.state = "NUTRAUKTAS";
    p.stateText = "Nutrauktas (neįvykęs)";
    return;
  }
  // sutartis to paties kodo, sudaryta per 120 d. po pasiūlymų termino (be pirkimo numerio)
  const from = deadlineDay || p.published;
  const to = from ? cvpAddDays(from, 120) : "";
  const near = a.contracts.filter((c: CvpContract) => c.code === p.code && !c.isTermination && !c.isAmendment &&
    c.type !== "SP" && !/MVPŽ|ŽS|SPŽ/.test(c.type) && !!from && c.signed >= from && c.signed <= to);
  near.sort((x: CvpContract, y: CvpContract) => x.signed.localeCompare(y.signed));
  if (p.awardDate || /awarded|established/i.test(p.cvpStatus)) {
    p.state = "ĮVYKĘS";
    p.stateText = "Įvykęs (užbaigtas)";
    p.contractText = near.length > 0 ? describe(near[0]) : (p.awardDate ? "sutartis sudaryta " + p.awardDate + " (CVP IS sutarčių sąraše dar nėra)" : "sutartis CVP IS sutarčių sąraše dar nerasta");
    return;
  }
  if (deadlineDay ? deadlineDay >= today : /^(bid submission|proposal submission)$/i.test(p.cvpStatus)) {
    p.state = "VYKDOMAS";
    p.stateText = "Vykdomas – teikiami pasiūlymai" + (p.deadline ? " iki " + p.deadline : "");
    return;
  }
  if (near.length > 0) {
    p.state = "ĮVYKĘS";
    p.stateText = "Įvykęs (užbaigtas)";
    p.contractText = describe(near[0]) + " – susieta pagal datą";
    return;
  }
  if (p.published && p.published < cvpAddDays(today, -365)) {
    p.state = "NEAIŠKU";
    p.stateText = "Būsena neaiški: CVP IS „" + p.cvpStatus + "“, sutartis nerasta";
    return;
  }
  p.state = "VYKDOMAS";
  p.stateText = "Vykdomas – vertinami pasiūlymai" + (deadlineDay ? " (terminas baigėsi " + deadlineDay + ")" : "");
}

// Pirkimai iš CSV dalies arba (jei šiandien negauti) iš esamos lentelės tblPirkimai
function cvpLoadPurchases(
  workbook: ExcelScript.Workbook,
  cut: CvpPirkCut
): { list: CvpPurchase[]; source: string } {
  const list: CvpPurchase[] = [];
  if (cut && cut.section !== null) {
    const rows = parseCsvSemicolon(cut.section);
    if (rows.length > 0) {
      const h = rows[0].map((x: string) => normalizeText(x));
      const col = (name: string): number => h.indexOf(name);
      const ix = {
        id: col("Pirkimo ID"), title: col("Pavadinimas"), ca: col("Perkančioji organizacija"), code: col("Įstaigos kodas"),
        by: col("Atpažinta pagal"), pub: col("Paskelbta"), dl: col("Pasiūlymų terminas"), proc: col("Procedūra"),
        st: col("CVP IS būsena"), aw: col("Sutarties sudarymo data"), acc: col("Sutartį priėmė tiekėjas")
      };
      if (ix.id < 0 || ix.code < 0 || ix.st < 0) {
        throw new Error("Pirkimų dalies antraštė neatpažinta");
      }
      const get = (r: string[], i: number): string => (i >= 0 && i < r.length ? normalizeText(r[i]) : "");
      for (let i = 1; i < rows.length; i++) {
        const r = rows[i];
        const id = get(r, ix.id);
        if (!id) {
          continue;
        }
        list.push({
          id, code: normalizeCode(get(r, ix.code)), title: get(r, ix.title), caName: get(r, ix.ca), by: get(r, ix.by),
          published: get(r, ix.pub), deadline: get(r, ix.dl), procedure: get(r, ix.proc), cvpStatus: get(r, ix.st),
          awardDate: get(r, ix.aw) || get(r, ix.acc), fetchedAt: cut.fetchedAt,
          state: "", stateText: "", contractText: ""
        });
      }
    }
    return { list, source: "VPT API " + cut.fetchedAt + ", peržiūrėta " + cut.scanned + " pirkimų" };
  }
  const table = workbook.getTable("tblPirkimai");
  if (!table) {
    return { list, source: "" };
  }
  const h = getTableHeaders(table);
  const g = (r: (string | number | boolean)[], name: string): string => {
    const i = cvpHeaderIndex(h, name);
    return i >= 0 && i < r.length ? normalizeText(r[i]) : "";
  };
  const gd = (r: (string | number | boolean)[], name: string): string => {
    const i = cvpHeaderIndex(h, name);
    return i >= 0 && i < r.length ? (cvpIsoOrEmpty(r[i]) || normalizeText(r[i])) : "";
  };
  let fetched = "";
  for (const r of getTableRows(table)) {
    const id = g(r, "Pirkimo_ID");
    if (!id) {
      continue;
    }
    fetched = g(r, "Duomenys_gauti") || fetched;
    list.push({
      id, code: normalizeCode(g(r, "Juridinis_kodas")), title: g(r, "Pavadinimas"), caName: g(r, "Perkancioji_organizacija"),
      by: g(r, "Atpazinta_pagal"), published: gd(r, "Paskelbta"), deadline: g(r, "Pasiulymu_terminas"), procedure: g(r, "Procedura"),
      cvpStatus: g(r, "CVP_IS_busena"), awardDate: gd(r, "CVP_IS_sutarties_data"), fetchedAt: g(r, "Duomenys_gauti"),
      state: "", stateText: "", contractText: ""
    });
  }
  return { list, source: list.length > 0 || fetched ? "šiandien negauti – rodomi " + (fetched || "ankstesni") + " duomenys" : "" };
}

function cvpWritePurchaseTable(
  workbook: ExcelScript.Workbook,
  list: CvpPurchase[],
  names: { [code: string]: string }
): boolean {
  let table = workbook.getTable("tblPirkimai");
  if (!table && list.length === 0) {
    return false;
  }
  let created = false;
  if (!table) {
    let sheet = workbook.getWorksheet("PIRKIMAI");
    if (!sheet) {
      sheet = workbook.addWorksheet("PIRKIMAI");
    }
    sheet.getRangeByIndexes(0, 0, 1, PIRK_HEADERS.length).setValues([PIRK_HEADERS]);
    table = sheet.addTable(sheet.getRangeByIndexes(0, 0, 2, PIRK_HEADERS.length), true);
    table.setName("tblPirkimai");
    created = true;
  }
  const headers = getTableHeaders(table);
  const sorted = list.slice();
  sorted.sort((x: CvpPurchase, y: CvpPurchase) => (y.published.localeCompare(x.published)) || x.id.localeCompare(y.id) || x.code.localeCompare(y.code));
  const rows = sorted.map((p: CvpPurchase) => cvpRowFor(headers, {
    "Pirkimo_ID": p.id,
    "Juridinis_kodas": p.code,
    "Mokykla": names[p.code] || p.caName,
    "Pavadinimas": p.title,
    "Perkancioji_organizacija": p.caName,
    "Atpazinta_pagal": p.by,
    "Paskelbta": p.published,
    "Pasiulymu_terminas": p.deadline,
    "Procedura": p.procedure,
    "CVP_IS_busena": p.cvpStatus,
    "CVP_IS_sutarties_data": p.awardDate,
    "Pirkimo_busena": p.stateText,
    "Sudaryta_sutartis": p.contractText,
    "Nuoroda": cvpPurchaseUrl(p.id),
    "Duomenys_gauti": p.fetchedAt
  }));
  const dateCols = ["Paskelbta", "CVP_IS_sutarties_data"];
  const norm = (lst: (string | number | boolean)[][]): string => JSON.stringify(lst.map((r: (string | number | boolean)[]) => headers.map((h: string, i: number) => (dateCols.indexOf(h) >= 0 ? (cvpIsoOrEmpty(r[i]) || normalizeText(r[i])) : normalizeText(r[i])))));
  const existing = getTableRows(table).filter((r: (string | number | boolean)[]) => !cvpTableIsBlank([r]));
  if (!created && norm(rows) === norm(existing)) {
    return false;
  }
  // Pirkimo ID ir kodas – tekstas (kad Excel nepaverstų skaičiais), terminas – tekstas su laiku
  for (const name of ["Pirkimo_ID", "Juridinis_kodas", "Pasiulymu_terminas", "Duomenys_gauti"]) {
    const ci = cvpHeaderIndex(headers, name);
    if (ci >= 0 && rows.length > 0) {
      try {
        table.getWorksheet().getRangeByIndexes(1, ci, Math.max(rows.length, table.getRowCount()) + 1, 1).setNumberFormat("@");
      } catch (e) {
        // formatas neprivalomas
      }
    }
  }
  cvpReplaceRows(table, rows);
  if (created) {
    table.getHeaderRowRange().getFormat().getFont().setBold(true);
    const widths = [80, 85, 260, 360, 220, 130, 85, 120, 150, 140, 95, 260, 320, 120, 110];
    for (let c = 0; c < headers.length && c < widths.length; c++) {
      table.getWorksheet().getRangeByIndexes(0, c, 1, 1).getFormat().setColumnWidth(widths[c]);
    }
  }
  return true;
}

// -----------------------------------------------------------------
// REGISTRAS: vartotojo lapas (eilutė = mokykla arba jos pastatas).
// Stulpeliai atpažįstami pagal antraštes; pildomi automatiškai.
// Mokyklos stulpelis (B) ir Nr. nekeičiami; įstaigos kodas įrašomas,
// jei tuščias (vartotojo įrašytas kodas turi pirmenybę).
// -----------------------------------------------------------------

const REG_TYPE_TAIL = ["mokykla-darželis", "mokykla", "pradinė", "progimnazija", "gimnazija", "licėjus", "centras", "ugdymo",
  "mokymo", "mokykla-daugiafunkcis", "universitetinė", "vidurinė", "meno", "sporto", "ir", "sveikatinimo", "specialioji",
  "jaunimo", "pagrindinė", "katalikiška"];
const REG_GENERIC_RE = /^(g|pr|pl|per|al|nr|str|gatvė|adresu|pastat\S*|patalp\S*|korpus\S*|filial\S*|skyri\S*|kaun\S*|gimnaz\S*|ginaz\S*|progimnaz\S*|mokykl\S*|licėj\S*|darželi\S*|centr\S*|pradinė)$/;

function cvpRegNorm(
  value: string | number | boolean
): string {
  let v = " " + normalizeText(value).toLowerCase() + " ";
  v = v.replace(/[„“"”'«»,()]/g, " ").replace(/\./g, ". ");
  v = v.replace(/ ktu /g, " kauno technologijos universiteto ").replace(/ vdu /g, " vytauto didžiojo universiteto ");
  return v.replace(/\s+/g, " ").trim();
}

function cvpRegKey(
  name: string
): string {
  const w = cvpRegNorm(name).replace(/^kauno /, "").split(" ").filter((x: string) => !!x && x !== ".");
  while (w.length > 1 && REG_TYPE_TAIL.indexOf(w[w.length - 1]) >= 0) {
    w.pop();
  }
  let k = w.length > 0 ? w[w.length - 1] : "";
  if (!k || REG_TYPE_TAIL.indexOf(k) >= 0) {
    return "";
  }
  if (k.length > 6) {
    k = k.slice(0, k.length - 2);
  }
  return k.length >= 3 && k.indexOf("kauno") !== 0 ? k : "";
}

function cvpRegStem(
  w: string
): string {
  if (w.length <= 3) {
    return w;
  }
  return w.length <= 5 ? w.slice(0, w.length - 1) : w.slice(0, 5);
}

function cvpRegWordRe(
  stem: string
): RegExp {
  return new RegExp("(^|[^0-9a-ząčęėįšųūž])" + stem.replace(/[.*+?^${}()|[\]\\-]/g, "\\$&"), "i");
}

function cvpMonths(
  from: string,
  to: string
): number {
  if (!from || !to) {
    return 0;
  }
  return Math.round(cvpDaysBetween(from, to) / 30.4375 * 10) / 10;
}

interface RegRow {
  r: number;
  code: string;
  userCode: boolean;
  words: string[];
  matched: CvpContract[];
}

function cvpFillRegistras(
  workbook: ExcelScript.Workbook,
  input: CvpPostInput,
  a: CvpAnalysis,
  inst: CvpInstitution[],
  purchases: CvpPurchase[],
  today: string
): { rows: number; changed: number; unmatched: number } {
  const out = { rows: 0, changed: 0, unmatched: 0 };
  let sheet: ExcelScript.Worksheet | undefined = undefined;
  for (const ws of workbook.getWorksheets()) {
    if (normalizeText(ws.getName()).toLowerCase() === "registras") {
      sheet = ws;
    }
  }
  if (!sheet) {
    return out;
  }
  const used = sheet.getUsedRange();
  if (!used) {
    return out;
  }
  const grid = used.getValues();
  if (grid.length < 2) {
    return out;
  }
  // antraštės – pirmoje naudojamo ploto eilutėje
  const rowOff = used.getRowIndex();
  const colOff = used.getColumnIndex();
  const head = grid[0].map((x: string | number | boolean) => cvpRegNorm(x));
  const find = (test: (h: string) => boolean): number => {
    for (let i = 0; i < head.length; i++) {
      if (test(head[i])) return i;
    }
    return -1;
  };
  const col = {
    name: find((h: string) => h === "mokykla" || h.indexOf("mokykla") === 0 || h.indexOf("įstaiga") === 0),
    supplier: find((h: string) => h.indexOf("tiekėjas") === 0),
    number: find((h: string) => h.indexOf("sutarties nr") === 0),
    type: find((h: string) => h.indexOf("sutarties tipas") === 0),
    state: find((h: string) => h.indexOf("vykdomas pirkimas") >= 0),
    garant: find((h: string) => h.indexOf("garantin") >= 0),
    visible: find((h: string) => h.indexOf("paviešinti") >= 0 || h.indexOf("matomi") >= 0),
    signed: find((h: string) => h.indexOf("pasirašymo data") >= 0),
    until: find((h: string) => h.indexOf("iki") >= 0 && h.indexOf("pratęsta") < 0 && h.indexOf("liko") < 0 && h.indexOf("galioja") >= 0),
    extFrom: find((h: string) => h.indexOf("pratęsta") >= 0 && h.indexOf("nuo") >= 0),
    extTo: find((h: string) => h.indexOf("pratęsta") >= 0 && h.indexOf("iki") >= 0),
    total: find((h: string) => h.indexOf("galiojimo laikas") >= 0),
    left: find((h: string) => h.indexOf("kiek liko") >= 0),
    passed: find((h: string) => h.indexOf("praėjo") >= 0),
    noVat: find((h: string) => h.indexOf("be pvm") >= 0),
    vat: find((h: string) => h.indexOf("su pvm") >= 0),
    code: find((h: string) => h.indexOf("įstaigos kodas") >= 0 || h === "kodas" || h.indexOf("juridinis") >= 0),
    note: find((h: string) => h.indexOf("pastabos") === 0)
  };
  if (col.name < 0) {
    throw new Error("Lape Registras nerastas stulpelis „Mokykla“");
  }

  // Įstaigų pavadinimai (registras + CVP IS) ir atpažinimo raktai
  const known: { [code: string]: string[] } = {};
  for (const code of input.watchedCodes) {
    known[code] = [];
    if (input.registryNames[code]) known[code].push(cvpFixLt(input.registryNames[code]));
  }
  for (const c of a.contracts) {
    if (known[c.code] && c.org && known[c.code].indexOf(c.org) < 0) known[c.code].push(c.org);
  }
  for (const s of inst) {
    if (known[s.code] && known[s.code].indexOf(s.name) < 0) known[s.code].push(s.name);
  }
  const codes = Object.keys(known);
  const keyRes: { code: string; re: RegExp }[] = [];
  const nameWords: { [code: string]: string[] } = {};
  for (const code of codes) {
    const seen: string[] = [];
    nameWords[code] = [];
    for (const n of known[code]) {
      const k = cvpRegKey(n);
      if (k && seen.indexOf(k) < 0) {
        seen.push(k);
        keyRes.push({ code, re: cvpRegWordRe(k) });
      }
      for (const w of cvpRegNorm(n).split(" ")) {
        if (w && nameWords[code].indexOf(w) < 0) nameWords[code].push(w);
      }
    }
  }
  const matchCode = (text: string): string => {
    const t = cvpRegNorm(text);
    for (const code of codes) {
      for (const n of known[code]) {
        if (cvpRegNorm(n) === t) return code;
      }
    }
    let best = "";
    let pos = 1e9;
    for (const k of keyRes) {
      const m = k.re.exec(t);
      if (m && m.index < pos) {
        pos = m.index;
        best = k.code;
      }
    }
    return best;
  };
  const instBy: { [code: string]: CvpInstitution } = {};
  for (const s of inst) instBy[s.code] = s;

  const candidatesOf = (code: string): CvpContract[] => a.contracts.filter((c: CvpContract) => c.code === code && c.valid &&
    !c.isTermination && !c.isAmendment && c.type !== "SP" && c.value >= MAIN_MIN_VALUE);
  const latest = (list: CvpContract[]): CvpContract | undefined => {
    let best: CvpContract | undefined = undefined;
    for (const c of list) {
      if (!best || c.signed > best.signed || (c.signed === best.signed && (c.value > best.value || (c.value === best.value && c.id > best.id)))) best = c;
    }
    return best;
  };

  // 1-as praėjimas: įstaiga ir pastato žodžiai kiekvienai eilutei
  const rows: RegRow[] = [];
  for (let r = 1; r < grid.length; r++) {
    const name = normalizeText(grid[r][col.name]);
    if (!name) continue;
    const userCodeVal = col.code >= 0 ? normalizeCode(grid[r][col.code]) : "";
    const code = userCodeVal && known[userCodeVal] ? userCodeVal : (userCodeVal || matchCode(name));
    const words: string[] = [];
    if (code && nameWords[code]) {
      for (const raw of cvpRegNorm(name).split(" ")) {
        const w = raw.replace(/[^0-9a-ząčęėįšųūž-]/g, "");
        if (!w || w.length < 3 || /^\d/.test(w) || REG_GENERIC_RE.test(w) || nameWords[code].indexOf(w) >= 0 || words.indexOf(w) >= 0) continue;
        words.push(w);
      }
    }
    const linkedIds = cvpPlaceIdsForRow(input.placePlan,code,name);
    const matched = candidatesOf(code).filter(c=>linkedIds.includes(c.id));
    rows.push({ r, code, userCode: !!userCodeVal, words, matched });
  }

  // 2-as praėjimas: kiekvienos eilutės sutartis
  const chosen: { [r: number]: CvpContract | undefined } = {};
  const chosenNote: { [r: number]: string } = {};
  for (const row of rows) {
    if (!row.code || !known[row.code]) continue;
    const s = instBy[row.code];
    const all = candidatesOf(row.code);
    const siblings = rows.filter((x: RegRow) => x.code === row.code);
    const branch = siblings.length > 1 || input.placePlan.places.some(p=>p.code===row.code&&p.regLabel===normalizeText(grid[row.r][col.name]));
    let c: CvpContract | undefined = undefined;
    if (branch && row.matched.length > 0) {
      c = latest(row.matched);
    } else if (branch) {
      // No allocation based on guesswork. Keep legal entity contracts in AKTUALI_BAZĖ.
      if(all.length) chosenNote[row.r]="Įstaiga turi galiojančių sutarčių, tačiau šios vietos ryšys nepatvirtintas; žr. SUTARTYS_PADALINIAI";
    } else {
      c = s && s.hasMain && s.actual ? s.actual : latest(all);
    }
    chosen[row.r] = c;
  }

  // 3-as praėjimas: reikšmės
  const dateCols = [col.signed, col.until, col.extFrom, col.extTo];
  const norm = (ci: number, v: string | number | boolean): string => {
    if (dateCols.indexOf(ci) >= 0) return cvpIsoOrEmpty(v) || normalizeText(v);
    if (typeof v === "number") return String(Math.round(v * 100) / 100);
    const t = normalizeText(v);
    return /^-?\d+(\.\d+)?$/.test(t) ? String(Math.round(Number(t) * 100) / 100) : t;
  };
  for (const row of rows) {
    out.rows++;
    const vals: { [ci: number]: string | number } = {};
    const notes: string[] = [];
    const set = (ci: number, v: string | number): void => {
      if (ci >= 0) vals[ci] = v;
    };
    if (!row.code || !known[row.code]) {
      out.unmatched++;
      notes.push(row.code ? "Įstaigos kodas " + row.code + " nėra tarp stebimų (REGISTRACIJA)" : "Įstaiga neatpažinta – įrašykite įstaigos kodą");
    } else {
      if (!row.userCode) set(col.code, row.code);
      const s = instBy[row.code];
      const all = candidatesOf(row.code);
      const siblings = rows.filter((x: RegRow) => x.code === row.code);
      const c = chosen[row.r];
      if (chosenNote[row.r]) notes.push(chosenNote[row.r]);
      const run = purchases.filter((p: CvpPurchase) => p.code === row.code && p.state === "VYKDOMAS");
      run.sort((x: CvpPurchase, y: CvpPurchase) => y.published.localeCompare(x.published));
      const runText = run.length > 0 ? "vykdomas pirkimas „" + run[0].title + "“ (" + run[0].stateText + ")" : "";
      if (c) {
        // pratęsimai (SP to paties numerio ar tiekėjo, galiojantys ilgiau)
        let extTo = "";
        for (const x of a.contracts) {
          if (x.id === c.id || x.isTermination || x.groupKey !== c.groupKey || !(x.type === "SP" || x.isAmendment)) continue;
          if (c.numKey && x.numKey && x.numKey !== c.numKey) continue;
          if (x.validUntil > c.validUntil && x.validUntil > extTo) extTo = x.validUntil;
        }
        let finalEnd = extTo || c.validUntil;
        if (c.terminatedOn && c.terminatedOn < finalEnd) finalEnd = c.terminatedOn;
        const g = a.groupByKey[c.groupKey];
        let state = "Galioja";
        if (c.termState === "GALIMAI") state = "Galioja (galimai nutraukta – patikrinti)";
        else if (c.terminatedOn) state = "Galioja, nutraukiama " + c.terminatedOn;
        else if (finalEnd <= cvpAddDays(today, 90)) state = "Galioja, baigiasi po " + cvpDaysBetween(today, finalEnd) + " d.";
        if (runText) state += "; " + runText;
        set(col.supplier, c.supplier);
        set(col.number, c.numberText);
        set(col.type, cvpTypeText(c.type));
        set(col.state, state);
        set(col.garant, !g || !g.relevant ? "Netaikoma" : (g.garant === "TAIP" ? (g.extMissing ? "Paviešintas (pratęsimui – NEPAVIEŠINTAS)" : "Paviešintas") : (g.garant === "NE" ? "NEPAVIEŠINTAS" : "Nežinoma (dokumentai nenuskaityti)")));
        set(col.visible, "TAIP" + (c.published && c.published > "1971" ? ", paskelbta " + c.published : ""));
        set(col.signed, c.signed);
        set(col.until, c.validUntil);
        set(col.extFrom, extTo ? cvpAddDays(c.validUntil, 1) : "");
        set(col.extTo, extTo);
        set(col.total, cvpMonths(c.signed, finalEnd));
        set(col.left, Math.max(0, cvpMonths(today, finalEnd)));
        set(col.passed, Math.max(0, cvpMonths(c.signed, today)));
        // The source supplies a contract total, not a separately verified VAT basis or per-site allocation.
        set(col.noVat, "");
        set(col.vat, "");
        notes.push("CVP skelbiama visos sutarties vertė: "+c.value+" EUR; PVM pagrindas ir vietai tenkanti dalis nepatvirtinti. Nesumuoti pagal pastatus.");

        if (c.termNote) notes.push(c.termNote);
        // kitos galiojančios įstaigos sutartys, nepriskirtos kitiems šios įstaigos pastatams
        const others = all.filter((x: CvpContract) => x.id !== c.id);
        if (others.length > 0) notes.push("Kitos galiojančios: " + others.map((x: CvpContract) => x.supplier + " " + x.numberText + " iki " + x.endDate).join("; "));
      } else {
        set(col.supplier, "");
        set(col.number, "");
        set(col.type, "");
        set(col.state, chosenNote[row.r] ? "Vietos sutartis nenustatyta" : (runText ? "Nėra galiojančios sutarties; " + runText : "Nėra galiojančios sutarties"));
        set(col.garant, "");
        set(col.visible, "NE");
        for (const ci of [col.signed, col.until, col.extFrom, col.extTo, col.total, col.left, col.passed, col.noVat, col.vat]) set(ci, "");
        if (s && s.note) notes.push(s.note);
      }
    }
    set(col.note, notes.join(". "));
    // keičiamos tik besiskiriančios eilutės
    const cis = Object.keys(vals).map((k: string) => Number(k));
    let diff = false;
    for (const ci of cis) {
      const old = ci < grid[row.r].length ? grid[row.r][ci] : "";
      if (norm(ci, old) !== norm(ci, vals[ci])) {
        diff = true;
      }
    }
    if (diff && cis.length > 0) {
      // vienas įrašymas eilutei: nuo pirmo iki paskutinio pildomo stulpelio,
      // tarpiniai (nepildomi) stulpeliai perrašomi ta pačia reikšme
      const lo = Math.min.apply(null, cis);
      const hi = Math.max.apply(null, cis);
      const line: (string | number | boolean)[] = [];
      for (let ci = lo; ci <= hi; ci++) {
        line.push(vals[ci] !== undefined ? vals[ci] : (ci < grid[row.r].length ? grid[row.r][ci] : ""));
      }
      sheet.getRangeByIndexes(rowOff + row.r, colOff + lo, 1, hi - lo + 1).setValues([line]);
      out.changed++;
    }
  }
  return out;
}

// -----------------------------------------------------------------
// NUTRAUKIMAI: požymių registras su vartotojo patikrinimu
// -----------------------------------------------------------------

const TERM_HEADERS = [
  "Signalo_ID", "Mokykla", "Tiekejas", "Sutartis", "Pozymis", "Dokumento_nuoroda",
  "CVP_IS_nutraukimo_data", "Automatinis_vertinimas", "Patikrinimas",
  "Faktine_nutraukimo_data", "Pastaba", "Pirma_karta_rasta"
];
const TERM_USER_COLS = ["Patikrinimas", "Faktine_nutraukimo_data", "Pastaba"];
const TERM_DATE_COLS = ["CVP_IS_nutraukimo_data", "Faktine_nutraukimo_data", "Pirma_karta_rasta"];

function cvpTermDecisionValue(
  value: string | number | boolean
): string {
  const t = normalizeText(value).toLowerCase();
  if (!t) {
    return "";
  }
  if (/^ne($|[^a-ząčęėįšųūž])|atmest/.test(t)) {
    return "Ne nutraukimas";
  }
  if (/planuoj/.test(t)) {
    return "Planuojama";
  }
  if (/nutraukt|^taip|patvirt/.test(t)) {
    return "Nutraukta";
  }
  return "";
}

function cvpIsoOrEmpty(
  value: string | number | boolean
): string {
  const d = normalizeDate(value);
  return /^\d{4}-\d{2}-\d{2}$/.test(d) ? d : "";
}

function cvpReadTermDecisions(
  workbook: ExcelScript.Workbook
): { [key: string]: CvpTermDecision } {
  const out: { [key: string]: CvpTermDecision } = {};
  const table = workbook.getTable("tblNutraukimai");
  if (!table) {
    return out;
  }
  const h = getTableHeaders(table);
  const ki = cvpHeaderIndex(h, "Signalo_ID");
  const pi = cvpHeaderIndex(h, "Patikrinimas");
  const di = cvpHeaderIndex(h, "Faktine_nutraukimo_data");
  const fi = cvpHeaderIndex(h, "Pirma_karta_rasta");
  if (ki < 0) {
    return out;
  }
  for (const r of getTableRows(table)) {
    const key = normalizeText(r[ki]);
    if (!key) {
      continue;
    }
    out[key] = {
      result: pi >= 0 ? cvpTermDecisionValue(r[pi]) : "",
      date: di >= 0 ? cvpIsoOrEmpty(r[di]) : "",
      firstSeen: fi >= 0 ? cvpIsoOrEmpty(r[fi]) : ""
    };
  }
  return out;
}

function cvpTermAssessment(
  sg: CvpTermSignal
): string {
  if (sg.state === "ATMESTA") {
    return "Patikrinta: ne nutraukimas";
  }
  const checked = sg.decision ? " (patikrinta)" : " (pagal CVP IS – patikrinti)";
  if (sg.state === "NUTRAUKTA") {
    return "Nutraukta " + sg.effective + checked;
  }
  if (sg.state === "NUTRAUKIAMA") {
    return "Nutraukiama " + sg.effective + checked;
  }
  if (sg.decision === "Planuojama") {
    return "Planuojamas nutraukimas – įrašykite faktinę datą";
  }
  const m = /(20\d{2})[-.](\d{2})[-.](\d{2})/.exec(sg.evidence);
  return "Data nežinoma – patikrinti dokumentą, ar sutartis nutraukta" + (m ? " (pavadinime data " + m[1] + "-" + m[2] + "-" + m[3] + ")" : "");
}

function cvpTermContracts(
  sg: CvpTermSignal,
  a: CvpAnalysis
): string {
  const list = sg.targets.map((id: string) => a.byId[id]);
  const main = list.filter((c: CvpContract) => c.type !== "SP" && !c.isAmendment);
  const show = main.length > 0 ? main : list;
  return show.map((c: CvpContract) => (c.numberText || c.id) + " (" + (c.type ? c.type + ", " : "") + "sudaryta " + c.signed + ", iki " + c.validUntil + ")").join("; ");
}

function cvpWriteTermTable(
  workbook: ExcelScript.Workbook,
  a: CvpAnalysis,
  today: string
): boolean {
  let table = workbook.getTable("tblNutraukimai");
  const wanted = a.signals.filter((sg: CvpTermSignal) => sg.relevant || sg.inTable);
  if (!table && wanted.length === 0) {
    return false;
  }
  let created = false;
  if (!table) {
    let sheet = workbook.getWorksheet("NUTRAUKIMAI");
    if (!sheet) {
      sheet = workbook.addWorksheet("NUTRAUKIMAI");
    }
    sheet.getRangeByIndexes(0, 0, 1, TERM_HEADERS.length).setValues([TERM_HEADERS]);
    table = sheet.addTable(sheet.getRangeByIndexes(0, 0, 2, TERM_HEADERS.length), true);
    table.setName("tblNutraukimai");
    created = true;
  }
  const headers = getTableHeaders(table);
  const keyIdx = cvpHeaderIndex(headers, "Signalo_ID");
  const existing = getTableRows(table).filter((r: (string | number | boolean)[]) => keyIdx >= 0 && normalizeText(r[keyIdx]) !== "");
  const byKey: { [key: string]: CvpTermSignal } = {};
  for (const sg of a.signals) {
    byKey[sg.key] = sg;
  }
  const build = (sg: CvpTermSignal, old: (string | number | boolean)[] | null): (string | number | boolean)[] => {
    const v: { [key: string]: string | number | boolean } = {
      "Signalo_ID": sg.key,
      "Mokykla": sg.org,
      "Tiekejas": sg.supplier,
      "Sutartis": cvpTermContracts(sg, a),
      "Pozymis": (sg.source === "CVP IS įrašas" ? "CVP IS įrašas: " : "Dokumentas: ") + sg.evidence,
      "Dokumento_nuoroda": sg.url,
      "CVP_IS_nutraukimo_data": sg.date,
      "Automatinis_vertinimas": cvpTermAssessment(sg),
      "Pirma_karta_rasta": sg.firstSeen
    };
    for (const col of TERM_USER_COLS) {
      const i = cvpHeaderIndex(headers, col);
      const raw = old && i >= 0 && i < old.length ? old[i] : "";
      v[col] = col === "Faktine_nutraukimo_data" ? (cvpIsoOrEmpty(raw) || raw) : raw;
    }
    return cvpRowFor(headers, v);
  };
  const rows: (string | number | boolean)[][] = [];
  const done: { [key: string]: boolean } = {};
  for (const r of existing) {
    const key = normalizeText(r[keyIdx]);
    done[key] = true;
    rows.push(byKey[key] ? build(byKey[key], r) : r);
  }
  const fresh = wanted.filter((sg: CvpTermSignal) => !done[sg.key]);
  fresh.sort((x: CvpTermSignal, y: CvpTermSignal) => x.org.localeCompare(y.org, "lt") || x.key.localeCompare(y.key));
  for (const sg of fresh) {
    rows.push(build(sg, null));
  }
  // rašoma tik pasikeitus turiniui, kad netrukdytų vartotojo įvedimui
  const norm = (list: (string | number | boolean)[][]): string => JSON.stringify(list.map((r: (string | number | boolean)[]) => headers.map((h: string, i: number) => (TERM_DATE_COLS.indexOf(h) >= 0 ? (cvpIsoOrEmpty(r[i]) || normalizeText(r[i])) : normalizeText(r[i])))));
  if (!created && norm(rows) === norm(existing)) {
    return false;
  }
  cvpReplaceRows(table, rows);
  if (created) {
    const head = table.getHeaderRowRange();
    head.getFormat().getFont().setBold(true);
    const widths = [150, 260, 200, 300, 330, 120, 95, 300, 120, 95, 220, 95];
    for (let c = 0; c < headers.length && c < widths.length; c++) {
      table.getWorksheet().getRangeByIndexes(0, c, 1, 1).getFormat().setColumnWidth(widths[c]);
    }
  }
  try {
    const pi = cvpHeaderIndex(headers, "Patikrinimas");
    if (pi >= 0 && rows.length > 0) {
      const col = table.getRangeBetweenHeaderAndTotal().getColumn(pi);
      col.getDataValidation().clear();
      col.getDataValidation().setRule({ list: { inCellDropDown: true, source: "Nutraukta,Planuojama,Ne nutraukimas" } });
    }
  } catch (e) {
    // pasirinkimų sąrašas neprivalomas
  }
  return true;
}

// -----------------------------------------------------------------
// Pakeistų laukų nustatymas
// -----------------------------------------------------------------

function cvpDiffFields(
  oldRow: (string | number | boolean)[],
  oldHeaders: string[],
  newRow: (string | number | boolean)[],
  newHeaders: string[]
): { field: string; oldValue: string; newValue: string }[] {
  const fields: { name: string; kind: string; label: string }[] = [
    { name: "Sutarties_numeris", kind: "t", label: "Sutarties numeris" },
    { name: "Objektas", kind: "t", label: "Objektas" },
    { name: "Tiekejas", kind: "t", label: "Tiekėjas" },
    { name: "Tiekejo_kodas", kind: "t", label: "Tiekėjo kodas" },
    { name: "Verte", kind: "m", label: "Vertė" },
    { name: "Pasirasymo_data", kind: "d", label: "Sudarymo data" },
    { name: "Galioja_iki", kind: "d", label: "Galioja iki" },
    { name: "Pirkimo_numeris", kind: "t", label: "Pirkimo numeris" },
    { name: "BVPZ_kodas", kind: "t", label: "BVPŽ kodas" },
    { name: "Garantinis_raštas", kind: "g", label: "Garantinis raštas" }
  ];
  const out: { field: string; oldValue: string; newValue: string }[] = [];
  for (const f of fields) {
    const oi = cvpHeaderIndex(oldHeaders, f.name);
    const ni = cvpHeaderIndex(newHeaders, f.name);
    if (oi < 0 || ni < 0) {
      continue;
    }
    let a = "";
    let b = "";
    if (f.kind === "d") {
      a = normalizeDate(oldRow[oi]);
      b = normalizeDate(newRow[ni]);
    } else if (f.kind === "m") {
      const av = cvpNumber(oldRow[oi]);
      const bv = cvpNumber(newRow[ni]);
      a = av ? cvpMoney(av) : "";
      b = bv ? cvpMoney(bv) : "";
    } else {
      a = normalizeText(oldRow[oi]);
      b = normalizeText(newRow[ni]);
      if (f.kind === "g" && !a) {
        continue;
      }
    }
    if (a !== b) {
      out.push({ field: f.label, oldValue: a, newValue: b });
    }
  }
  return out;
}

// -----------------------------------------------------------------
// Įrašai į ISTORIJA ir POKYČIAI
// -----------------------------------------------------------------

function cvpHistoryRow(
  headers: string[],
  date: string,
  c: { id: string; code: string; org: string; status: string; value: string | number; until: string; supplier: string },
  changeType: string,
  fields: string,
  note: string
): (string | number | boolean)[] {
  return cvpRowFor(headers, {
    "Nuskaitymo_data": date,
    "Sutarties_ID": c.id,
    "Juridinis_kodas": c.code,
    "Mokykla": c.org,
    "Statusas": c.status,
    "Verte": c.value,
    "Galioja_iki": c.until,
    "Tiekejas": c.supplier,
    "Pakeitimo_tipas": changeType,
    "Pakeistas_laukas": fields,
    "Pastabos": note
  });
}

function cvpChangeRow(
  headers: string[],
  date: string,
  c: { id: string; org: string; supplier: string; value: string | number; until: string; url: string; garant: string },
  change: string,
  field: string,
  oldValue: string,
  newValue: string,
  note: string
): (string | number | boolean)[] {
  return cvpRowFor(headers, {
    "Pokycio_data": date,
    "Sutarties_ID": c.id,
    "Mokykla": c.org,
    "Pokytis": change,
    "Pakeistas_laukas": field,
    "Senas_duomuo": oldValue,
    "Naujas_duomuo": newValue,
    "Tiekejas": c.supplier,
    "Verte": c.value,
    "Galioja_iki": c.until,
    "CVP_nuoroda": c.url,
    "Garantinis_raštas": c.garant,
    "Pastabos": note
  });
}

function cvpValueOf(
  row: (string | number | boolean)[],
  headers: string[],
  name: string
): string | number | boolean {
  const i = cvpHeaderIndex(headers, name);
  return i >= 0 && i < row.length ? row[i] : "";
}

// -----------------------------------------------------------------
// Pagrindinė V3.3 papildoma dalis
// -----------------------------------------------------------------

function postProcess(
  workbook: ExcelScript.Workbook,
  input: CvpPostInput
): CvpPostResult {
  const today = input.today;
  const a = input.analysis;
  const result: CvpPostResult = {
    historyAdded: 0, changesAdded: 0, historySeeded: 0, expiredAdded: 0,
    backfilledNew: 0, backfilledArchive: 0, currentRows: 0, documentRows: 0,
    kontroleWritten: false, kontroleRows: 0, institutions: 0, noContract: 0,
    noGarant: 0, extGarant: 0, ending90: 0,
    termSignals: 0, termToCheck: 0, termTableWritten: false, termError: "",
    purchases: 0, purchasesRunning: 0, purchasesSource: "", purchasesTableWritten: false, purchasesError: "",
    registrasRows: 0, registrasChanged: 0, registrasUnmatched: 0, registrasError: ""
  };

  const newDataTable = workbook.getTable("tblCVP_NaujiDuomenys");
  const archiveTable = workbook.getTable("tblCVP_Archyvas");
  const historyTable = workbook.getTable("tblIstorija");
  const changesTable = workbook.getTable("tblPokyčiai");
  const currentTable = workbook.getTable("tblAktuali");
  const docsTable = workbook.getTable("tblSutartiesDokumentai");

  const garantOf = (id: string): string => {
    const extra = a.extraById[id];
    return extra ? extra["Garantinis_raštas"] : "";
  };

  // ---------------- 1. Tuščių naujų stulpelių užpildymas ----------------
  const fillCols = ["Pirkimo_tipas", "CPO", "BVPZ_pavadinimas", "CVP_nuoroda", "Garantinis_raštas", "Garantinio_rasto_nuoroda", "Garantinio_rasto_data"];
  const backfill = (table: ExcelScript.Table): number => {
    if (!table) {
      return 0;
    }
    const headers = getTableHeaders(table);
    const idIdx = cvpHeaderIndex(headers, "Sutarties_ID");
    if (idIdx < 0 || table.getRowCount() === 0) {
      return 0;
    }
    const body = table.getRangeBetweenHeaderAndTotal();
    const rows = body.getValues();
    let changedCells = 0;
    for (const col of fillCols) {
      const ci = cvpHeaderIndex(headers, col);
      if (ci < 0) {
        continue;
      }
      let changed = false;
      const columnValues: (string | number | boolean)[][] = [];
      for (const row of rows) {
        const current = row[ci];
        let next: string | number | boolean = current;
        const id = normalizeText(row[idIdx]);
        const extra = a.extraById[id];
        if (normalizeText(current) === "" && extra) {
          if (col === "Garantinio_rasto_data") {
            next = ""; // Never invent an issue date.
          } else {
            next = extra[col];
          }
          if (normalizeText(next) !== "") {
            changed = true;
            changedCells++;
          }
        }
        columnValues.push([next]);
      }
      if (changed) {
        body.getColumn(ci).setValues(columnValues);
      }
    }
    return changedCells;
  };
  result.backfilledNew = backfill(newDataTable);
  result.backfilledArchive = backfill(archiveTable);

  // ---------------- 2. ISTORIJA ir POKYČIAI ----------------
  const histHeaders = historyTable ? getTableHeaders(historyTable) : [];
  const chHeaders = changesTable ? getTableHeaders(changesTable) : [];
  const histExisting = historyTable ? getTableRows(historyTable) : [];
  const histRows = histExisting.filter((r: (string | number | boolean)[]) => !cvpTableIsBlank([r]));
  const histAdd: (string | number | boolean)[][] = [];
  const chAdd: (string | number | boolean)[][] = [];
  const nd = input.newDataHeaders;
  const ah = input.archiveHeaders;

  const describe = (row: (string | number | boolean)[], headers: string[], id: string) => {
    const c = a.byId[id];
    return {
      id,
      code: normalizeText(cvpValueOf(row, headers, "Juridinis_kodas")),
      org: normalizeText(cvpValueOf(row, headers, "Mokykla")),
      status: normalizeText(cvpValueOf(row, headers, "Statusas")),
      value: cvpValueOf(row, headers, "Verte") as string | number,
      until: normalizeDate(cvpValueOf(row, headers, "Galioja_iki")),
      supplier: normalizeText(cvpValueOf(row, headers, "Tiekejas")),
      url: c ? c.url : normalizeText(cvpValueOf(row, headers, "CVP_nuoroda")),
      garant: garantOf(id)
    };
  };

  const pushChange = (
    date: string,
    newRow: (string | number | boolean)[],
    oldRow: (string | number | boolean)[] | null,
    oldHeaders: string[],
    status: string,
    note: string
  ): void => {
    const id = normalizeText(cvpValueOf(newRow, nd, "Sutarties_ID"));
    const d = describe(newRow, nd, id);
    if (status === "Nauja") {
      histAdd.push(cvpHistoryRow(histHeaders, date, d, "Nauja sutartis", "", note));
      chAdd.push(cvpChangeRow(chHeaders, date, d, "Nauja sutartis", "", "", d.supplier + (d.until ? ", iki " + d.until : ""), note));
      return;
    }
    const diffs = oldRow ? cvpDiffFields(oldRow, oldHeaders, newRow, nd) : [];
    const names = diffs.map((x: { field: string }) => x.field).join(", ");
    histAdd.push(cvpHistoryRow(histHeaders, date, d, "Pakeista", names || "Redaguota CVP IS (pagrindiniai laukai nepakito)", note));
    if (diffs.length === 0) {
      chAdd.push(cvpChangeRow(chHeaders, date, d, "Pakeista", "Redaguota CVP IS", "", "", note || (oldRow ? "Pagrindiniai laukai nepakito" : "Ankstesnė versija nerasta")));
    }
    for (const x of diffs) {
      chAdd.push(cvpChangeRow(chHeaders, date, d, "Pakeista", x.field, x.oldValue, x.newValue, note));
    }
  };

  // 2a. Pirmas paleidimas: istorija atkuriama iš archyvo (paskutinių 7 d. įrašai)
  if (historyTable && histRows.length === 0 && input.changes.length === 0) {
    const archiveAll = getTableRows(archiveTable);
    const aid = cvpHeaderIndex(ah, "Sutarties_ID");
    const aedit = cvpHeaderIndex(ah, "Paskutinio_redagavimo_data");
    const adate = cvpHeaderIndex(ah, "Archyvavimo_data");
    const astatus = cvpHeaderIndex(ah, "Statusas");
    const from7 = cvpAddDays(today, -7);
    const latestById: { [id: string]: (string | number | boolean)[] } = {};
    const order: string[] = [];
    // tik paskutinio importo įrašai (archyvavimo laikas – 10 min. nuo naujausio)
    let lastStamp = 0;
    const stampOf = (v: string | number | boolean): number => {
      const t = Date.parse(normalizeText(v));
      return isNaN(t) ? 0 : t;
    };
    if (adate >= 0) {
      for (const row of archiveAll) {
        const st = stampOf(row[adate]);
        if (st > lastStamp) {
          lastStamp = st;
        }
      }
    }
    if (aid >= 0 && adate >= 0 && lastStamp > 0) {
      for (const row of archiveAll) {
        const id = normalizeText(row[aid]);
        const archived = normalizeDate(row[adate]);
        if (!id || !archived || archived < from7 || archived > today || stampOf(row[adate]) < lastStamp - 600000) {
          continue;
        }
        const existing = latestById[id];
        if (!existing) {
          order.push(id);
          latestById[id] = row;
        } else if (normalizeDate(row[aedit]) >= normalizeDate(existing[aedit])) {
          latestById[id] = row;
        }
      }
    }
    for (const id of order) {
      const row = latestById[id];
      const edit = normalizeDate(row[aedit]);
      const archived = normalizeDate(row[adate]);
      let prev: (string | number | boolean)[] | null = null;
      let prevEdit = "";
      for (const ar of archiveAll) {
        if (normalizeText(ar[aid]) !== id) {
          continue;
        }
        const e = normalizeDate(ar[aedit]);
        if (e < edit && e >= prevEdit) {
          prev = ar;
          prevEdit = e;
        }
      }
      const status = astatus >= 0 ? normalizeText(row[astatus]) : "";
      const asNew = mapRowBetweenTables(row, ah, nd);
      pushChange(archived, asNew, prev, ah, status === "Nauja" ? "Nauja" : "Pakeista", "Atkurta iš paskutinio importo " + archived);
      result.historySeeded++;
    }
  }

  // 2b. Šio paleidimo pakeitimai
  for (const ch of input.changes) {
    pushChange(today, ch.newRow, ch.oldRow, ah, ch.status, "");
  }

  // 2c. Pasibaigusios / nutrauktos sutartys (per paskutines 30 d.)
  const histIdIdx = cvpHeaderIndex(histHeaders, "Sutarties_ID");
  const histTypeIdx = cvpHeaderIndex(histHeaders, "Pakeitimo_tipas");
  const histUntilIdx = cvpHeaderIndex(histHeaders, "Galioja_iki");
  const ended: { [id: string]: boolean } = {};
  for (const r of histRows) {
    if (histIdIdx >= 0 && histTypeIdx >= 0 && /pasibaig|nutrauk/i.test(normalizeText(r[histTypeIdx]))) {
      ended[normalizeText(r[histIdIdx])+"|"+normalizeDate(r[histUntilIdx])] = true;
    }
  }
  const archiveIds: { [id: string]: boolean } = {};
  {
    const aid = cvpHeaderIndex(ah, "Sutarties_ID");
    for (const r of getTableRows(archiveTable)) {
      archiveIds[normalizeText(r[aid])] = true;
    }
  }
  const from30 = cvpAddDays(today, -30);
  for (const c of a.contracts) {
    if (c.valid || c.isTermination || !c.endDate || c.endDate >= today || c.endDate < from30) {
      continue;
    }
    if (!archiveIds[c.id] || ended[c.id+"|"+c.endDate]) {
      continue;
    }
    const type = c.terminatedOn ? "Nutraukta" : "Pasibaigė";
    const d = { id: c.id, code: c.code, org: c.org, status: type, value: c.value, until: c.endDate, supplier: c.supplier, url: c.url, garant: "" };
    histAdd.push(cvpHistoryRow(histHeaders, today, d, type, "Galioja iki", ""));
    chAdd.push(cvpChangeRow(chHeaders, today, d, type, "Galioja iki", "", c.endDate, ""));
    result.expiredAdded++;
  }

  if (historyTable && histAdd.length > 0) {
    cvpAppendRows(historyTable, histAdd);
  }
  if (changesTable && chAdd.length > 0) {
    cvpAppendRows(changesTable, chAdd);
  }
  result.historyAdded = histAdd.length;
  result.changesAdded = chAdd.length;

  // ---------------- 3. Įstaigų suvestinė ----------------
  const allHistory = histRows.concat(histAdd);
  const inst = buildInstitutions(input, a, today);
  result.institutions = inst.length;
  for (const s of inst) {
    if (!s.hasMain) result.noContract++;
    if (s.noGarant.length > 0) result.noGarant++;
    if (s.extGarant.length > 0) result.extGarant++;
    if (s.hasMain && s.endDate && s.endDate <= cvpAddDays(today, 90)) result.ending90++;
  }

  // ---------------- 4. AKTUALI_BAZĖ ir SUTARTIES_DOKUMENTAI ----------------
  const curHeaders = currentTable ? getTableHeaders(currentTable) : [];
  const docHeaders = docsTable ? getTableHeaders(docsTable) : [];
  const docDates = new Map<string, CvpCellValue[]>();
  const di = cvpHeaderIndex(docHeaders, "Sutarties_ID");
  const du = cvpHeaderIndex(docHeaders, "Dokumento_nuoroda");
  const dd = cvpHeaderIndex(docHeaders, "CVP_dokumento_data");
  const dg = cvpHeaderIndex(docHeaders, "Garantinio_rasto_data");
  if (di >= 0 && du >= 0) {
    for (const row of getTableRows(docsTable)) {
      docDates.set(normalizeText(row[di]) + "|" + normalizeText(row[du]), row);
    }
  }
  const actualIds: { [id: string]: boolean } = {};
  for (const s of inst) {
    if (s.actual && s.hasMain) {
      actualIds[s.actual.id] = true;
    }
  }
  const valid = a.contracts.filter((c: CvpContract) => c.valid);
  valid.sort((x: CvpContract, y: CvpContract) => (x.org + "|" + x.endDate + "|" + x.id).localeCompare(y.org + "|" + y.endDate + "|" + y.id));
  const currentRows: (string | number | boolean)[][] = [];
  const docRows: (string | number | boolean)[][] = [];
  const in90 = cvpAddDays(today, 90);
  for (const c of valid) {
    const base = c.terminatedOn ? "Nutraukiama " + c.terminatedOn : c.termState === "GALIMAI" ? "Galimai nutraukta – patikrinti" : (c.endDate <= in90 ? "Baigiasi per 90 d." : "Galioja");
    const st = actualIds[c.id] ? "Aktuali" + (base === "Galioja" ? "" : ", " + base.charAt(0).toLowerCase() + base.slice(1)) : base;
    currentRows.push(cvpRowFor(curHeaders, {
      "Sutarties_ID": c.id,
      "Juridinis_kodas": c.code,
      "Mokykla": c.org,
      "Tiekejas": c.supplier,
      "Objektas": c.objectText,
      "Verte": c.value,
      "Pasirasymo_data": c.signed,
      "Galioja_iki": c.endDate,
      "Statusas": st,
      "CVP_nuoroda": c.url,
      "Atnaujinimo_data": c.edit
    }));
    const g = a.groupByKey[c.groupKey];
    for (const d of c.docs) {
      const oldDoc = docDates.get(c.id + "|" + d.url);
      docRows.push(cvpRowFor(docHeaders, {
        "Sutarties_ID": c.id,
        "Mokykla": c.org,
        "Dokumento_tipas": d.kind,
        "Dokumento_pavadinimas": d.name,
        "Dokumento_nuoroda": d.url,
        "Dokumento_yra": "TAIP",
        "CVP_dokumento_data": oldDoc && dd >= 0 ? oldDoc[dd] : "",
        "Garantinio_rasto_data": oldDoc && dg >= 0 ? oldDoc[dg] : "",
        "Nuskaitymo_data": today
      }));
    }
    if (g && g.relevant && g.garant === "NE" && c.main) {
      docRows.push(cvpRowFor(docHeaders, {
        "Sutarties_ID": c.id,
        "Mokykla": c.org,
        "Dokumento_tipas": "Garantas",
        "Dokumento_pavadinimas": "Garantinis raštas nepaviešintas",
        "Dokumento_nuoroda": c.url,
        "Dokumento_yra": "NE",
        "CVP_dokumento_data": "",
        "Garantinio_rasto_data": "",
        "Nuskaitymo_data": today
      }));
    }
  }
  // Document history is not equivalent to current contract scope. Preserve actual prior documents.
  const existsCol=cvpHeaderIndex(docHeaders,"Dokumento_yra");
  for(const old of getTableRows(docsTable)) {
    if(di<0||du<0||existsCol<0||normalizeText(old[existsCol]).toUpperCase()!=="TAIP")continue;
    if(!normalizeText(old[di])||!normalizeText(old[du]))continue;
    const key=normalizeText(old[di])+"|"+normalizeText(old[du]);
    if(!docRows.some(row=>normalizeText(row[di])+"|"+normalizeText(row[du])===key))docRows.push(old);
  }
  cvpWritePlacePlan(workbook,input.placePlan,today,input.sourceFileName);
  result.currentRows = currentRows.length;
  result.documentRows = docRows.length;

  // ---------------- 4A. NUTRAUKIMAI ----------------
  const relevantSignals = a.signals.filter((sg: CvpTermSignal) => sg.relevant);
  result.termSignals = relevantSignals.length;
  result.termToCheck = relevantSignals.filter((sg: CvpTermSignal) => !sg.decision && sg.state !== "ATMESTA").length;
  try {
    result.termTableWritten = cvpWriteTermTable(workbook, a, today);
  } catch (e) {
    result.termError = String(e);
  }

  // ---------------- 4B. PIRKIMAI ----------------
  let purchases: CvpPurchase[] = [];
  try {
    const loaded = cvpLoadPurchases(workbook, input.pirkimai);
    purchases = loaded.list;
    result.purchasesSource = loaded.source;
    for (const p of purchases) {
      cvpPurchaseState(p, a, today);
    }
    const instNames: { [code: string]: string } = {};
    for (const s of inst) {
      instNames[s.code] = s.name;
    }
    result.purchases = purchases.length;
    result.purchasesRunning = purchases.filter((p: CvpPurchase) => p.state === "VYKDOMAS").length;
    result.purchasesTableWritten = cvpWritePurchaseTable(workbook, purchases, instNames);
  } catch (e) {
    result.purchasesError = String(e);
  }

  // ---------------- 4C. REGISTRAS (vartotojo lapas, pastatų lygiu) ----------------
  try {
    const rg = cvpFillRegistras(workbook, input, a, inst, purchases, today);
    result.registrasRows = rg.rows;
    result.registrasChanged = rg.changed;
    result.registrasUnmatched = rg.unmatched;
  } catch (e) {
    result.registrasError = String(e);
  }

  // ---------------- 5. KONTROLĖ ----------------
  const page = buildKontrole(today, inst, a, allHistory, histHeaders, purchases, result.purchasesSource || (result.purchasesError ? "klaida: " + result.purchasesError : ""));
  result.kontroleRows = page.values.length;
  const signature = cvpHash(JSON.stringify([currentRows, docRows, page.values, "v3.8"]));
  let sheet = workbook.getWorksheet("KONTROLĖ");
  if (!sheet) {
    sheet = workbook.addWorksheet("KONTROLĖ");
  }
  const sigCell = sheet.getRange("Z1");
  const oldSignature = normalizeText(sigCell.getValue() as string);
  if (oldSignature !== signature) {
    if (currentTable) {
      cvpReplaceRows(currentTable, currentRows);
    }
    if (docsTable) {
      cvpReplaceRows(docsTable, docRows);
    }
    writeKontrole(sheet, page);
    sheet.getRange("Z1").setValue(signature);
    sheet.getRange("Z:Z").setColumnHidden(true);
    result.kontroleWritten = true;
  }
  return result;
}

// -----------------------------------------------------------------
// Įstaigų suvestinė
// -----------------------------------------------------------------

interface CvpInstitution {
  code: string;
  name: string;
  validCount: number;
  hasMain: boolean;
  hasAny: boolean;
  everHad: boolean;
  lastEnded: string;
  actual: CvpContract | undefined;
  actualText: string;
  actualGarant: string;
  others: string[];
  term: string;
  mainSupplier: string;
  endDate: string;
  garant: string;
  noGarant: string[];
  extGarant: string[];
  unknown: string[];
  status: string;
  level: number;
  note: string;
}

// Sutarties tipo paaiškinimas (pagal CVP IS legendą)
function cvpTypeText(
  type: string
): string {
  const t = normalizeText(type);
  const map: { [key: string]: string } = {
    "TSP": "tarptautinis ar supaprastintas pirkimas",
    "MVP": "mažos vertės pirkimas",
    "PPS": "pagrindinė sutartis",
    "SP": "sutarties pakeitimas",
    "MVPŽ": "mažos vertės žodinė sutartis",
    "Ilgalaikė MVPŽ": "ilgalaikė mažos vertės žodinė sutartis",
    "SPŽ": "supaprastinto pirkimo žodinė sutartis",
    "VS": "vidaus sandoris",
    "ŽS": "žodinė sutartis",
    "PSĮ": "pirkimas iš susijusių įmonių",
    "KSS": "koncesijos sutartis"
  };
  if (!t) {
    return "";
  }
  return map[t] ? t + " – " + map[t] : t;
}

function cvpContractText(
  c: CvpContract
): string {
  const type = cvpTypeText(c.type);
  return c.supplier +
    (c.signed ? ", sudaryta " + c.signed : "") +
    (type ? " (" + type + ")" : "");
}

// Aktuali sutartis: iš galiojančių – vėliausiai sudaryta (pasirašyta)
function cvpPickActual(
  valid: CvpContract[]
): { contract: CvpContract | undefined; main: boolean } {
  const later = (x: CvpContract, y: CvpContract): boolean => {
    if (x.signed !== y.signed) return x.signed > y.signed;
    if (x.value !== y.value) return x.value > y.value;
    return x.id > y.id;
  };
  const pick = (list: CvpContract[]): CvpContract | undefined => {
    let best: CvpContract | undefined = undefined;
    for (const c of list) {
      if (!best || later(c, best)) {
        best = c;
      }
    }
    return best;
  };
  const base = valid.filter((c: CvpContract) => !c.isTermination && !c.isAmendment);
  const tier1 = base.filter((c: CvpContract) => c.type !== "SP" && c.value >= MAIN_MIN_VALUE);
  if (tier1.length > 0) {
    return { contract: pick(tier1), main: true };
  }
  const tier2 = base.filter((c: CvpContract) => c.value >= MAIN_MIN_VALUE);
  if (tier2.length > 0) {
    return { contract: pick(tier2), main: true };
  }
  return { contract: pick(base), main: false };
}

function buildInstitutions(
  input: CvpPostInput,
  a: CvpAnalysis,
  today: string
): CvpInstitution[] {
  const out: CvpInstitution[] = [];
  const in90 = cvpAddDays(today, 90);
  for (const code of input.watchedCodes) {
    const mine = a.contracts.filter((c: CvpContract) => c.code === code);
    const valid = mine.filter((c: CvpContract) => c.valid);
    let name = "";
    let newest = "";
    for (const c of mine) {
      if (c.org && c.id > newest) {
        newest = c.id;
        name = c.org;
      }
    }
    if (!name) {
      name = cvpFixLt(input.registryNames[code] || code);
    }
    let lastEnded = "";
    let lastEndedC: CvpContract | undefined = undefined;
    for (const c of mine) {
      if (!c.valid && !c.isTermination && c.endDate > lastEnded && c.endDate < today) {
        lastEnded = c.endDate;
        lastEndedC = c;
      }
    }

    const picked = cvpPickActual(valid);
    const actual = picked.contract;
    const hasMain = picked.main && !!actual;
    let actualGarant = "";
    let endDate = "";
    let actualText = "";
    if (actual) {
      actualText = cvpContractText(actual);
      endDate = actual.endDate;
      // pratęsimai (SP) tos pačios sutarties – galiojimo pabaiga pagal vėliausią
      for (const c of valid) {
        if (c.type === "SP" && c.groupKey === actual.groupKey && c.numKey && c.numKey === actual.numKey && c.endDate > endDate) {
          endDate = c.endDate;
        }
      }
      const g = a.groupByKey[actual.groupKey];
      if (!hasMain || !g || !g.relevant) {
        actualGarant = "Netaikoma (<10 000 €)";
      } else if (g.garant === "TAIP") {
        actualGarant = g.extMissing ? "Be garanto sut. pratęsimui" : "Garantas yra";
      } else if (g.garant === "NE") {
        actualGarant = "Be garanto";
      } else {
        actualGarant = "Nežinoma";
      }
    }
    const others: string[] = [];
    if (actual) {
      for (const c of valid) {
        if (c.id === actual.id || c.isTermination || c.isAmendment || c.type === "SP" || c.value < MAIN_MIN_VALUE) {
          continue;
        }
        others.push(c.supplier + " iki " + c.endDate + (c.type ? " (" + c.type + ")" : "") +
          (c.termState === "GALIMAI" ? " – galimai nutraukta" : (c.terminatedOn ? " – nutraukiama" : "")));
      }
    }
    const label = actualText + (endDate ? ", iki " + endDate : "");
    const s: CvpInstitution = {
      code, name,
      validCount: valid.length,
      hasMain,
      hasAny: valid.length > 0,
      everHad: mine.length > 0,
      lastEnded,
      actual,
      actualText,
      actualGarant,
      others,
      term: "",
      mainSupplier: actual ? actual.supplier : "",
      endDate: hasMain ? endDate : "",
      garant: hasMain ? actualGarant : "",
      noGarant: hasMain && actualGarant === "Be garanto" ? [label] : [],
      extGarant: hasMain && actualGarant === "Be garanto sut. pratęsimui" ? [label] : [],
      unknown: hasMain && actualGarant === "Nežinoma" ? [label] : [],
      status: "", level: 0, note: ""
    };
    const otherNote = others.length > 0 ? "Dar galioja: " + others.join("; ") : "";
    if (hasMain && actual && actual.termState === "GALIMAI") {
      s.term = "Aktuali sutartis galimai nutraukta – patikrinti";
    } else if (hasMain && actual && actual.terminatedOn) {
      s.term = "Aktuali sutartis nutraukiama " + actual.terminatedOn;
    }
    const lastNote = lastEndedC && lastEndedC.terminatedOn
      ? "Paskutinė sutartis (" + lastEndedC.supplier + ") nutraukta " + lastEnded + " – nauja neįkelta. " + lastEndedC.termNote
      : "Paskutinė baigėsi " + lastEnded;
    if (!s.hasMain) {
      s.status = "Nėra galiojančios sutarties";
      s.level = 3;
      s.note = !s.everHad ? "CVP IS sutarčių nėra" : (actual ? "Galioja tik smulki sutartis: " + actualText + ", iki " + actual.endDate : (lastEnded ? lastNote : "Sutartys negalioja"));
    } else if (s.term && actual) {
      s.status = s.term;
      s.level = others.length === 0 ? 3 : 2;
      s.note = actual.termNote + (others.length === 0 ? ". Kitos galiojančios pagrindinės sutarties CVP IS nėra." : ". " + otherNote);
    } else if (actualGarant === "Be garanto") {
      s.status = "Aktuali sutartis be garanto";
      s.level = 3;
      s.note = otherNote;
    } else if (actualGarant === "Be garanto sut. pratęsimui") {
      s.status = "Aktuali sutartis be garanto sut. pratęsimui";
      s.level = 3;
      s.note = otherNote;
    } else if (endDate && endDate <= in90) {
      s.status = "Sutartis baigiasi";
      s.level = 2;
      s.note = "Liko " + cvpDaysBetween(today, endDate) + " d." + (otherNote ? " " + otherNote : "");
    } else if (actualGarant === "Nežinoma") {
      s.status = "Garantą patikrinti";
      s.level = 2;
      s.note = "Nepavyko nuskaityti CVP IS dokumentų" + (otherNote ? ". " + otherNote : "");
    } else {
      s.status = "Tvarkinga";
      s.level = 1;
      s.note = otherNote;
    }
    out.push(s);
  }
  out.sort((x: CvpInstitution, y: CvpInstitution) => x.name.localeCompare(y.name, "lt"));
  return out;
}

// -----------------------------------------------------------------
// KONTROLĖ puslapio turinys
// -----------------------------------------------------------------

interface CvpStyle {
  row: number;
  col: number;
  rows: number;
  cols: number;
  fill: string;
  bold: boolean;
  color: string;
  size: number;
  border: boolean;
  wrap: boolean;
}

interface CvpPage {
  values: string[][];
  styles: CvpStyle[];
  widths: number[];
}

const KONTROLE_COLS = 10;

function buildKontrole(
  today: string,
  inst: CvpInstitution[],
  a: CvpAnalysis,
  history: (string | number | boolean)[][],
  histHeaders: string[],
  purchases: CvpPurchase[],
  purchasesSource: string
): CvpPage {
  const values: string[][] = [];
  const styles: CvpStyle[] = [];
  const blank = (): string[] => {
    const r: string[] = [];
    for (let i = 0; i < KONTROLE_COLS; i++) r.push("");
    return r;
  };
  const style = (row: number, col: number, rows: number, cols: number, o: { fill?: string; bold?: boolean; color?: string; size?: number; border?: boolean; wrap?: boolean }): void => {
    styles.push({
      row, col, rows, cols,
      fill: o.fill || "", bold: !!o.bold, color: o.color || "", size: o.size || 0,
      border: !!o.border, wrap: !!o.wrap
    });
  };
  const add = (cells: { [col: number]: string }): number => {
    const r = blank();
    for (const k of Object.keys(cells)) {
      r[Number(k)] = cells[Number(k)];
    }
    values.push(r);
    return values.length - 1;
  };

  const RED = "#FFC7CE";
  const YELLOW = "#FFF2CC";
  const BLUE = "#DDEBF7";
  const GREEN = "#C6EFCE";
  const HEAD = "#D9D9D9";
  const DARK_RED = "#C00000";
  const in90 = cvpAddDays(today, 90);
  const from7 = cvpAddDays(today, -7);

  // Antraštė
  const t = add({ 0: "MAITINIMO SUTARČIŲ KONTROLĖ" });
  style(t, 0, 1, KONTROLE_COLS, { bold: true, size: 16 });
  const sub = add({ 0: "Būklė " + today + ". Duomenys: CVP IS (sutartys ir paskelbti dokumentai), atnaujinama automatiškai po kiekvieno importo." });
  style(sub, 0, 1, KONTROLE_COLS, { color: "#595959" });
  add({});

  // Rodikliai
  const total = inst.length;
  const withMain = inst.filter((s: CvpInstitution) => s.hasMain).length;
  const noMain = total - withMain;
  const noG = inst.filter((s: CvpInstitution) => s.noGarant.length > 0).length;
  const extG = inst.filter((s: CvpInstitution) => s.extGarant.length > 0).length;
  const end90 = inst.filter((s: CvpInstitution) => s.hasMain && s.endDate && s.endDate <= in90).length;
  const histDateIdx = cvpHeaderIndex(histHeaders, "Nuskaitymo_data");
  const histTypeIdx = cvpHeaderIndex(histHeaders, "Pakeitimo_tipas");
  const histUntilIdx = cvpHeaderIndex(histHeaders, "Galioja_iki");
  const recent = history.filter((r: (string | number | boolean)[]) => histDateIdx >= 0 && normalizeDate(r[histDateIdx]) >= from7);
  const newCount = recent.filter((r: (string | number | boolean)[]) => /nauja/i.test(normalizeText(r[histTypeIdx]))).length;
  const chCount = recent.length - newCount;
  const ok = inst.filter((s: CvpInstitution) => s.level === 1).length;
  const termInst = inst.filter((s: CvpInstitution) => !!s.term).length;
  const termSig = a.signals.filter((sg: CvpTermSignal) => sg.relevant);
  const termOpen = termSig.filter((sg: CvpTermSignal) => !sg.decision && sg.state !== "ATMESTA");
  const termDone = termSig.filter((sg: CvpTermSignal) => !!sg.decision);
  const from12 = cvpAddDays(today, -365);
  const purRunning = purchases.filter((p: CvpPurchase) => p.state === "VYKDOMAS");
  const purDone = purchases.filter((p: CvpPurchase) => p.state === "ĮVYKĘS" && p.published >= from12);
  const kp = add({ 0: "RODIKLIAI" });
  style(kp, 0, 1, KONTROLE_COLS, { bold: true, fill: HEAD });
  const kpiRows: [string, string, string, string][] = [
    ["Stebimos įstaigos", String(total), "Aktuali sutartis be garanto", String(noG)],
    ["Turi galiojančią pagrindinę sutartį", String(withMain), "Aktuali sutartis be garanto sut. pratęsimui", String(extG)],
    ["Nėra galiojančios sutarties", String(noMain), "Sutartis baigiasi per 90 d.", String(end90)],
    ["Tvarkingos (be pastabų)", String(ok), "Naujos / pakeistos sutartys per 7 d.", newCount + " / " + chCount],
    ["Aktuali sutartis nutraukiama / galimai nutraukta", String(termInst), "Nutraukimo požymiai nepatikrinti", String(termOpen.length)],
    ["Vykdomi pirkimai (CVP IS)", String(purRunning.length), "Įvykę pirkimai per 12 mėn. (CVP IS)", String(purDone.length)]
  ];
  const kpiStart = values.length;
  for (const k of kpiRows) {
    add({ 1: k[0], 2: k[1], 4: k[2], 5: k[3] });
  }
  style(kpiStart, 2, kpiRows.length, 1, { bold: true });
  style(kpiStart, 5, kpiRows.length, 1, { bold: true });
  style(kpiStart, 1, kpiRows.length, 2, { border: true });
  style(kpiStart, 4, kpiRows.length, 2, { border: true });
  add({});

  // Dviejų stulpelių sąrašų blokai
  const pair = (
    leftTitle: string, leftItems: string[], leftFill: string,
    rightTitle: string, rightItems: string[], rightFill: string
  ): void => {
    const h = add({ 1: leftTitle + " (" + leftItems.length + ")", 4: rightTitle + " (" + rightItems.length + ")" });
    style(h, 0, 1, 3, { fill: HEAD, bold: true, color: leftFill === BLUE ? "#000000" : DARK_RED });
    style(h, 3, 1, 3, { fill: HEAD, bold: true, color: rightFill === BLUE ? "#000000" : DARK_RED });
    const n = Math.max(5, leftItems.length, rightItems.length);
    const start = values.length;
    for (let i = 0; i < n; i++) {
      add({
        0: i < leftItems.length || i < 5 ? String(i + 1) : "",
        1: leftItems[i] || "",
        3: i < rightItems.length || i < 5 ? String(i + 1) : "",
        4: rightItems[i] || ""
      });
    }
    style(start, 0, n, 3, { fill: leftFill, wrap: true });
    style(start, 3, n, 3, { fill: rightFill, wrap: true });
    style(h, 0, n + 1, 3, { border: true });
    style(h, 3, n + 1, 3, { border: true });
    add({});
  };

  const noContract = inst.filter((s: CvpInstitution) => !s.hasMain).map((s: CvpInstitution) => s.name + " — " + s.note);
  const ending = inst
    .filter((s: CvpInstitution) => s.hasMain && s.endDate && s.endDate <= in90)
    .map((s: CvpInstitution) => s.name + " — " + s.actualText + ", iki " + s.endDate + " (liko " + cvpDaysBetween(today, s.endDate) + " d.)");
  pair("Nepaviešinta galiojanti sutartis", noContract, RED, "Sutartis baigiasi per 90 d.", ending, YELLOW);

  const garantNo: string[] = [];
  const garantExt: string[] = [];
  for (const s of inst) {
    for (const g of s.noGarant) garantNo.push(s.name + " — " + g);
    for (const g of s.extGarant) garantExt.push(s.name + " — " + g);
  }
  pair("Aktuali sutartis be garanto", garantNo, RED, "Aktuali sutartis be garanto sut. pratęsimui", garantExt, RED);

  const termText = (sg: CvpTermSignal): string => {
    const name = (inst.filter((s: CvpInstitution) => s.code === sg.code)[0] || { name: sg.org }).name;
    return name + " — " + sg.supplier + ", sut. " + cvpTermContracts(sg, a) + ": " + cvpTermAssessment(sg) +
      " [" + (sg.source === "CVP IS įrašas" ? "CVP IS įrašas" : "dok.") + " „" + sg.evidence + "“]";
  };
  const sortTerm = (x: CvpTermSignal, y: CvpTermSignal): number => x.org.localeCompare(y.org, "lt") || x.key.localeCompare(y.key);
  pair("Nutraukimo požymiai – patikrinti lape NUTRAUKIMAI", termOpen.slice().sort((a,b) => sortTerm(a,b)).map(x => termText(x)), RED,
    "Nutraukimai patikrinti", termDone.slice().sort((a,b) => sortTerm(a,b)).map(x => termText(x)), BLUE);

  // Pirkimai
  const instName = (code: string, fallback: string): string => (inst.filter((s: CvpInstitution) => s.code === code)[0] || { name: fallback }).name;
  const purText = (p: CvpPurchase): string => instName(p.code, p.caName) + " — " + p.title + ": " + p.stateText +
    (p.contractText ? ", " + p.contractText : "") + " (paskelbta " + p.published + (p.by === "savivaldybės pirkimas" ? ", skelbė savivaldybė" : "") + ")";
  const byPub = (x: CvpPurchase, y: CvpPurchase): number => y.published.localeCompare(x.published) || x.code.localeCompare(y.code);
  pair("Vykdomi pirkimai", purRunning.slice().sort((a,b) => byPub(a,b)).map(x => purText(x)), YELLOW,
    "Įvykę pirkimai (užbaigti) per 12 mėn.", purDone.slice().sort((a,b) => byPub(a,b)).map(x => purText(x)), GREEN);
  const pn = add({ 1: "Pirkimų duomenys: " + (purchasesSource || "negauti") + ". Šaltinis – naujoji CVP IS (VPT API). CPO LT elektroninio katalogo užsakymai CVP IS neskelbiami, todėl jų čia nėra. Visi pirkimai – lape PIRKIMAI." });
  style(pn, 0, 1, KONTROLE_COLS, { color: "#595959", wrap: true });
  add({});

  const idIdx = cvpHeaderIndex(histHeaders, "Sutarties_ID");
  const orgIdx = cvpHeaderIndex(histHeaders, "Mokykla");
  const supIdx = cvpHeaderIndex(histHeaders, "Tiekejas");
  const valIdx = cvpHeaderIndex(histHeaders, "Verte");
  const untilIdx = cvpHeaderIndex(histHeaders, "Galioja_iki");
  const fieldIdx = cvpHeaderIndex(histHeaders, "Pakeistas_laukas");
  const get = (r: (string | number | boolean)[], i: number): string => (i >= 0 && i < r.length ? normalizeText(r[i]) : "");
  const sortedRecent = recent.slice();
  sortedRecent.sort((x: (string | number | boolean)[], y: (string | number | boolean)[]) => {
    const dx = normalizeDate(x[histDateIdx]);
    const dy = normalizeDate(y[histDateIdx]);
    if (dx !== dy) return dx < dy ? 1 : -1;
    return get(x, orgIdx).localeCompare(get(y, orgIdx), "lt");
  });
  const newItems: string[] = [];
  const changedItems: string[] = [];
  for (const r of sortedRecent) {
    const date = normalizeDate(r[histDateIdx]);
    const type = get(r, histTypeIdx);
    const v = cvpNumber(r[valIdx]);
    const until = normalizeDate(r[untilIdx]);
    const c = a.byId[get(r, idIdx)];
    const ref = c ? " [" + (c.type ? c.type + " " : "") + (c.numberText || c.id) + "]" : "";
    if (/nauja/i.test(type)) {
      newItems.push(date + " " + get(r, orgIdx) + " — " + get(r, supIdx) + (v ? ", " + cvpMoney(v) : "") + (until ? ", iki " + until : "") + ref);
    } else {
      changedItems.push(date + " " + get(r, orgIdx) + " — " + type + (get(r, fieldIdx) ? ": " + get(r, fieldIdx) : "") + (get(r, supIdx) ? " (" + get(r, supIdx) + ")" : "") + ref);
    }
  }
  pair("Naujai įkeltos sutartys per 7 d.", newItems, BLUE, "Atnaujinta informacija per 7 d.", changedItems, BLUE);

  const unknown: string[] = [];
  for (const s of inst) {
    for (const g of s.unknown) unknown.push(s.name + " — " + g);
  }
  if (unknown.length > 0 || !a.docsColumn) {
    const h = add({ 1: "Garantų nepavyko patikrinti (CVP IS dokumentai nenuskaityti): " + (a.docsColumn ? unknown.length : "visos įstaigos") });
    style(h, 0, 1, KONTROLE_COLS, { fill: YELLOW, bold: true });
    for (const u of unknown) add({ 1: u });
    add({});
  }

  // Įstaigų suvestinė
  const ih = add({ 0: "ĮSTAIGŲ SUVESTINĖ" });
  style(ih, 0, 1, KONTROLE_COLS, { bold: true, fill: HEAD });
  const sub2 = add({ 0: "Aktuali sutartis – iš galiojančių pagrindinių sutarčių (≥10 000 €) vėliausiai sudaryta (pasirašyta)." });
  style(sub2, 0, 1, KONTROLE_COLS, { color: "#595959" });
  const head = add({ 0: "Nr.", 1: "Įstaiga", 2: "Būsena", 3: "Galioj. sut.", 4: "Aktuali sutartis (tiekėjas, sudaryta, tipas)", 5: "Galioja iki", 6: "Liko d.", 7: "Aktuali sutartis be garanto / be garanto sut. pratęsimui", 8: "Pastabos", 9: "Naujas pirkimas (CVP IS)" });
  const in180 = cvpAddDays(today, 180);
  const purFor = (s: CvpInstitution): { text: string; fill: string } => {
    const mine = purchases.filter((p: CvpPurchase) => p.code === s.code && p.published >= from12 && p.state !== "NEAIŠKU");
    mine.sort((a,b) => byPub(a,b));
    const run = mine.filter((p: CvpPurchase) => p.state === "VYKDOMAS")[0];
    if (run) {
      return { text: run.stateText + " (paskelbta " + run.published + ")", fill: YELLOW };
    }
    const done = mine.filter((p: CvpPurchase) => p.state === "ĮVYKĘS")[0];
    const ending = s.hasMain && !!s.endDate && s.endDate <= in180;
    if (done && (!s.actual || !s.hasMain || done.published > s.actual.signed || !ending)) {
      return { text: "Įvykęs (užbaigtas)" + (done.contractText ? ": " + done.contractText : "") + " (paskelbta " + done.published + ")", fill: GREEN };
    }
    if (ending) {
      return { text: "CVP IS nerastas (sutartis baigiasi " + s.endDate + ")", fill: YELLOW };
    }
    const other = mine[0];
    return { text: other ? other.stateText + " (paskelbta " + other.published + ")" : "", fill: "" };
  };
  style(head, 0, 1, KONTROLE_COLS, { bold: true, fill: HEAD, wrap: true });
  const sorted = inst.slice().sort((x: CvpInstitution, y: CvpInstitution) => (y.level - x.level) || x.name.localeCompare(y.name, "lt"));
  const tableStart = values.length;
  for (let i = 0; i < sorted.length; i++) {
    const s = sorted[i];
    const pf = purFor(s);
    const r = add({
      0: String(i + 1),
      1: s.name,
      2: s.status,
      3: String(s.validCount),
      4: s.hasMain ? s.actualText : "",
      5: s.endDate,
      6: s.endDate ? String(cvpDaysBetween(today, s.endDate)) : "",
      7: s.garant === "Be garanto" || s.garant === "Be garanto sut. pratęsimui" ? s.garant : (s.garant === "Garantas yra" ? "Garantas yra" : s.garant),
      8: s.note,
      9: pf.text
    });
    if (pf.fill) {
      style(r, 9, 1, 1, { fill: pf.fill });
    }
    style(r, 2, 1, 1, { fill: s.level === 3 ? RED : (s.level === 2 ? YELLOW : GREEN) });
    if (s.garant === "Be garanto" || s.garant === "Be garanto sut. pratęsimui") {
      style(r, 7, 1, 1, { fill: RED, bold: true });
    } else if (s.garant === "Garantas yra") {
      style(r, 7, 1, 1, { fill: GREEN });
    } else if (s.garant === "Nežinoma") {
      style(r, 7, 1, 1, { fill: YELLOW });
    }
  }
  style(head, 0, sorted.length + 1, KONTROLE_COLS, { border: true });
  style(tableStart, 0, sorted.length, KONTROLE_COLS, { wrap: true });
  add({});

  // Tiekėjai
  const sup: { [key: string]: { name: string; inst: string[]; count: number; value: number } } = {};
  const supKeys: string[] = [];
  for (const g of a.groups) {
    if (!g.relevant) continue;
    const key = g.supplierCode || g.supplier.toLowerCase();
    if (!sup[key]) {
      sup[key] = { name: g.supplier, inst: [], count: 0, value: 0 };
      supKeys.push(key);
    }
    if (sup[key].inst.indexOf(g.code) < 0) sup[key].inst.push(g.code);
    sup[key].count += g.ids.length;
    sup[key].value += g.value;
  }
  supKeys.sort((x: string, y: string) => (sup[y].inst.length - sup[x].inst.length) || sup[x].name.localeCompare(sup[y].name, "lt"));
  const shh = add({ 0: "TIEKĖJAI (galiojančios pagrindinės sutartys)" });
  style(shh, 0, 1, KONTROLE_COLS, { bold: true, fill: HEAD });
  const sh = add({ 0: "Nr.", 1: "Tiekėjas", 2: "Įstaigų", 3: "Sut.", 4: "Bendra sutarčių vertė" });
  style(sh, 0, 1, 5, { bold: true, fill: HEAD });
  for (let i = 0; i < supKeys.length; i++) {
    const s = sup[supKeys[i]];
    add({ 0: String(i + 1), 1: s.name, 2: String(s.inst.length), 3: String(s.count), 4: cvpMoney(s.value) });
  }
  style(sh, 0, supKeys.length + 1, 5, { border: true });

  return {
    values,
    styles,
    widths: [34, 330, 170, 45, 330, 85, 55, 160, 300, 260]
  };
}

// -----------------------------------------------------------------
// KONTROLĖ įrašymas į lapą
// -----------------------------------------------------------------

function writeKontrole(
  sheet: ExcelScript.Worksheet,
  page: CvpPage
): void {
  sheet.getRange("A:Y").clear(ExcelScript.ClearApplyTo.all);
  const rows = page.values.length;
  if (rows === 0) {
    return;
  }
  const all = sheet.getRangeByIndexes(0, 0, rows, KONTROLE_COLS);
  all.setNumberFormat("@");
  all.setValues(page.values);
  all.getFormat().getFont().setName("Calibri");
  all.getFormat().getFont().setSize(10);
  all.getFormat().setVerticalAlignment(ExcelScript.VerticalAlignment.top);
  for (let c = 0; c < page.widths.length; c++) {
    sheet.getRangeByIndexes(0, c, 1, 1).getFormat().setColumnWidth(page.widths[c]);
  }
  for (const s of page.styles) {
    const range = sheet.getRangeByIndexes(s.row, s.col, s.rows, s.cols);
    const format = range.getFormat();
    if (s.fill) {
      format.getFill().setColor(s.fill);
    }
    if (s.bold) {
      format.getFont().setBold(true);
    }
    if (s.color) {
      format.getFont().setColor(s.color);
    }
    if (s.size) {
      format.getFont().setSize(s.size);
    }
    if (s.wrap) {
      format.setWrapText(true);
    }
    if (s.border) {
      const edges = [
        ExcelScript.BorderIndex.edgeTop,
        ExcelScript.BorderIndex.edgeBottom,
        ExcelScript.BorderIndex.edgeLeft,
        ExcelScript.BorderIndex.edgeRight,
        ExcelScript.BorderIndex.insideHorizontal,
        ExcelScript.BorderIndex.insideVertical
      ];
      for (const e of edges) {
        const b = format.getRangeBorder(e);
        b.setStyle(ExcelScript.BorderLineStyle.continuous);
        b.setColor("#A6A6A6");
      }
    }
  }
  sheet.getRangeByIndexes(0, 0, rows, KONTROLE_COLS).getFormat().autofitRows();
}

function cvpIs55(value: string): boolean {
  return normalizeText(value).split(/[;,|\s]+/).some((code: string) => /^55\d{6}(?:-\d)?$/.test(code));
}

// CVP: exact contract ID -> multiple physical locations. No financial values in the relation.
interface CvpPlace {
  key: string;
  code: string;
  officialId: string;
  address: string;
  label: string;
  source: string;
  regLabel: string;
}
interface CvpPlaceLink {
  id: string;
  code: string;
  key: string;
  officialId: string;
  address: string;
  status: string;
  evidence: string;
  source: string;
}
interface CvpPlacePlan {
  places: CvpPlace[];
  links: CvpPlaceLink[];
}
interface CvpLocationContract {
  id: string;
  code: string;
  objectText: string;
  docs: {name: string}[];
  valid: boolean;
}
const PLACE_HEADERS = ["Vietos_raktas","Juridinis_kodas","Padalinio_ID","Adresas","Pavadinimas","Saltinis","Registro_eilutes_pavadinimas"];
const LINK_HEADERS = ["Sutarties_ID","Juridinis_kodas","Vietos_raktas","Padalinio_ID","Adresas","Ryšio_būsena","Įrodymas","Vietos_šaltinis"];
const LINK_HISTORY_HEADERS = ["Įvykio_nr","Importo_data","Šaltinio_failas","Veiksmas",...LINK_HEADERS];
const CONFIRM_HEADERS = ["Sutarties_ID","Vietos_raktas","Patvirtinta","Įrodymas"];
function cvpLocText(v: string | number | boolean): string {
  return String(v ?? "").trim();
}
function cvpLocNorm(v: string): string {
  return v.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"")
    .replace(/\b(?:gatve|g)\b/g,"g").replace(/\b(?:prospektas|per|pr)\b/g,"pr")
    .replace(/\b(?:plentas|pl)\b/g,"pl").replace(/[^a-z0-9]+/g," ").trim().replace(/\s+/g," ");
}
function cvpLocAddress(v: string): string {
  return cvpLocNorm(v).replace(/^kaunas\s+/,"").replace(/\s+kaunas$/,"");
}
function cvpLocKey(code: string,address: string): string {
  return code+"|"+cvpLocAddress(address);
}
function cvpLocIncludes(hay: string, address: string): boolean {
  const needle = cvpLocAddress(address);
  // Address without building number is not adequate evidence.
  if (!/\b\d+[a-z]?\b/.test(needle) || needle.split(" ").length < 2) return false;
  return (" "+cvpLocNorm(hay)+" ").indexOf(" "+needle+" ") >= 0;
}
function cvpLocTableRows(book: ExcelScript.Workbook, name: string, headers: string[]): (string|number|boolean)[][] {
  const table=book.getTable(name);
  if (!table) throw new Error("Trūksta "+name+"; pirmiausia atlikti saugią schemos migraciją.");
  const found=table.getHeaderRowRange().getValues()[0].map(x=>cvpLocText(x));
  if (found.length!==headers.length || headers.some((h,i)=>h!==found[i])) throw new Error("Nesutampa "+name+" antraštės.");
  return table.getRowCount()?table.getRangeBetweenHeaderAndTotal().getValues():[];
}
function cvpReadPlaces(book: ExcelScript.Workbook): CvpPlace[] {
  const branches=book.getTable("tblPadaliniai");
  if (!branches) throw new Error("Nėra tblPadaliniai.");
  const h=branches.getHeaderRowRange().getValues()[0].map(x=>cvpLocText(x));
  const ci=h.indexOf("Tikslinis_kodas"), ai=h.indexOf("Adresas"), pi=h.indexOf("Padalinio_ID"), ni=h.indexOf("Padalinio_pavadinimas");
  if ([ci,ai,pi,ni].some(i=>i<0)) throw new Error("Padalinių struktūra netinkama.");
  const out:CvpPlace[]=[];
  const officialIds=new Set<string>();
  for (const r of branches.getRangeBetweenHeaderAndTotal().getValues()) {
    const code=cvpLocText(r[ci]), address=cvpLocText(r[ai]), officialId=cvpLocText(r[pi]);
    if (!/^\d{9}$/.test(code)||!address||!officialId) throw new Error("Nepilna padalinio eilutė: "+code);
    if (officialIds.has(officialId)) throw new Error("Kartojasi oficialus padalinio ID: "+officialId);
    officialIds.add(officialId);
    const key=cvpLocKey(code,address);
    if (out.some(p=>p.key===key)) throw new Error("Du oficialūs padaliniai vienodu adresu; reikia patvirtinti: "+key);
    out.push({key,code,officialId,address,label:cvpLocText(r[ni]),source:"tblPadaliniai",regLabel:""});
  }
  for(const r of cvpLocTableRows(book,"tblCVPVietos",PLACE_HEADERS)) {
    if(r.every(v=>!cvpLocText(v))) continue;
    const code=cvpLocText(r[1]), address=cvpLocText(r[3]), key=cvpLocText(r[0]);
    if(!/^\d{9}$/.test(code)||!address||key!==cvpLocKey(code,address)) throw new Error("Netinkamas vietos raktas: "+key);
    const previous=out.find(p=>p.key===key);
    if(previous) {
      // Manual location catalogue may provide a Registras row label, never overwrite official ID.
      if(cvpLocText(r[6])) {
        if(previous.regLabel && previous.regLabel!==cvpLocText(r[6])) throw new Error("Vieta priskirta kelioms nesutampančioms registro eilutėms.");
        previous.regLabel=cvpLocText(r[6]);
      }
    } else {
      if(cvpLocText(r[2])) throw new Error("Rankinis katalogas negali sukurti oficialaus ID.");
      out.push({key,code,officialId:"",address,label:cvpLocText(r[4]),source:"Registras (vietinis; oficialus ID nežinomas)",regLabel:cvpLocText(r[6])});
    }
  }
  return out;
}
function cvpBuildPlacePlan(book: ExcelScript.Workbook, contracts:CvpLocationContract[]): CvpPlacePlan {
  const places=cvpReadPlaces(book);
  const approved=cvpLocTableRows(book,"tblCVPRysiuPatvirtinimai",CONFIRM_HEADERS);
  const seen=new Set<string>();
  const links:CvpPlaceLink[]=[];
  // Confirmations are explicit user evidence, never assigned to another juridical entity.
  for(const r of approved){
    if(r.every(v=>!cvpLocText(v))) continue;
    if(!["TAIP","NE"].includes(cvpLocText(r[2]).toUpperCase())||!cvpLocText(r[0])||!cvpLocText(r[1])||!cvpLocText(r[3])) throw new Error("Nepilnas ryšio patvirtinimas.");
    const k=cvpLocText(r[0])+"|"+cvpLocText(r[1]);
    if(seen.has(k)) throw new Error("Pasikartojantis rankinis ryšio patvirtinimas.");
    seen.add(k);
  }
  for(const c of contracts) {
    if(!c.valid) continue;
    if(!c.id||!/^\d{9}$/.test(c.code)) throw new Error("Netinkamas sutarties identifikatorius.");
    const matching=places.filter(p=>p.code===c.code);
    for(const r of approved) {
      if(cvpLocText(r[0])===c.id && !matching.some(p=>p.key===cvpLocText(r[1]))) throw new Error("Patvirtinimas sieja kitą arba nežinomą įstaigą: "+c.id);
    }
    let count=0;
    for(const p of matching) {
      const manual=approved.find(r=>cvpLocText(r[0])===c.id&&cvpLocText(r[1])===p.key);
      if(manual && cvpLocText(manual[2]).toUpperCase()==="NE") continue;
      const isManual=!!manual&&cvpLocText(manual[2]).toUpperCase()==="TAIP";
      const exact=cvpLocIncludes(c.objectText,p.address);
      const doc=c.docs.find(d=>cvpLocIncludes(d.name,p.address));
      if(!isManual&&!exact&&!doc) continue;
      const status=isManual?"PATVIRTINTA_RANKINIU":exact?"ADRESAS_OBJEKTE":"TIKRINTI_DOKUMENTO_PAVADINIMA";
      const evidence=isManual&&manual?cvpLocText(manual[3]):exact?c.objectText:doc?doc.name:"";
      links.push({id:c.id,code:c.code,key:p.key,officialId:p.officialId,address:p.address,status,evidence,source:p.source});
      if(isManual||exact) count++;
    }
    if(!count) links.push({id:c.id,code:c.code,key:"",officialId:"",address:"",status:"VIETA_NENUSTATYTA",evidence:"Sutartis susieta su juridiniu asmeniu; veiklos vieta šaltinyje neįrodyta.",source:"CVP"});
  }
  return {places,links};
}
function cvpPlaceIdsForRow(plan:CvpPlacePlan, code:string,label:string): string[] {
  const places=plan.places.filter(p=>p.code===code&&p.regLabel===label);
  const keys=places.map(p=>p.key);
  return plan.links.filter(l=>l.code===code&&keys.includes(l.key)&&["PATVIRTINTA_RANKINIU","ADRESAS_OBJEKTE"].includes(l.status)).map(l=>l.id);
}
function cvpWritePlacePlan(book:ExcelScript.Workbook,plan:CvpPlacePlan,today:string,source:string):void {
  const table=book.getTable("tblSutartysPadaliniai");
  const history=book.getTable("tblCVPRysiuIstorija");
  cvpLocTableRows(book,"tblSutartysPadaliniai",LINK_HEADERS);
  const oldHistory=cvpLocTableRows(book,"tblCVPRysiuIstorija",LINK_HISTORY_HEADERS).filter(r=>r.some(v=>!!cvpLocText(v)));
  const rows=plan.links.map(l=>[l.id,l.code,l.key,l.officialId,l.address,l.status,l.evidence,l.source]);
  const old=(table.getRowCount()?table.getRangeBetweenHeaderAndTotal().getValues():[]).filter(r=>r.some(v=>!!cvpLocText(v)));
  const key=(r:(string|number|boolean)[]):string=>JSON.stringify([cvpLocText(r[0]),cvpLocText(r[1]),cvpLocText(r[2])]);
  const prior=new Map<string,CvpCellValue[]>();
  const next=new Map<string,string[]>();
  for(const r of old){const k=key(r);if(prior.has(k))throw new Error("Pasikartojantis ankstesnis vietos ryšys.");prior.set(k,r);}
  for(const r of rows){const k=key(r);if(next.has(k))throw new Error("Pasikartojantis naujas vietos ryšys.");next.set(k,r);}
  const events:(string|number|boolean)[][]=[];
  let seq=0;
  for(const r of oldHistory){const n=Number(r[0]);if(!Number.isInteger(n)||n<=seq)throw new Error("Ryšių istorijos įvykių seka sugadinta.");seq=n;}
  const add=(action:string,r:(string|number|boolean)[]):void=>{ events.push([++seq,today,source,action,...r]);};
  if(!oldHistory.length)for(const r of old)add("ANKSTESNĖ_BŪSENA",r);
  for(const r of old){
    const n=next.get(key(r));
    if(!n)add("PAŠALINTA_IŠ_AKTUALIŲ",r);
    else if(JSON.stringify(r.map(v=>cvpLocText(v)))!==JSON.stringify(n))add("ANKSTESNĖ_VERSIJA",r);
  }
  for(const r of rows){
    const prev=prior.get(key(r));
    if(!prev)add("PRIDĖTA",r);
    else if(JSON.stringify(prev.map(v=>cvpLocText(v)))!==JSON.stringify(r))add("PAKEISTA",r);
  }
  if(events.length){
    if(history.getRowCount()&&oldHistory.length===0)history.deleteRowsAt(0,history.getRowCount());
    history.addRows(-1,events);
  }
  if(JSON.stringify(old.map(r=>r.map(v=>cvpLocText(v))))===JSON.stringify(rows))return;
  if(table.getRowCount())table.deleteRowsAt(0,table.getRowCount());
  if(rows.length)table.addRows(-1,rows);
}


interface CvpRunSavedTable {name:string; rows:CvpCellValue[][]}
interface CvpRunSavedSheet {name:string; r:number;c:number; values:CvpCellValue[][]; formulas:string[][]}
const CVP_MUTABLE_TABLES=["tblCVP_NaujiDuomenys","tblCVP_Archyvas","tblAktuali","tblIstorija","tblPokyčiai","tblSutartiesDokumentai","tblSutartysPadaliniai","tblCVPRysiuIstorija","tblNutraukimai","tblPirkimai"];
function main(workbook:ExcelScript.Workbook,csvText:string,todayIso:string,sourceFileName:string):string {
  const saved:CvpRunSavedTable[]=[];
  for(const name of CVP_MUTABLE_TABLES){
    const t=workbook.getTable(name);
    if(!t)throw new Error("Prieš importą trūksta būtinos lentelės: "+name);
    saved.push({name,rows:getTableRows(t)});
  }
  const sheets:CvpRunSavedSheet[]=[];
  for(const w of workbook.getWorksheets()){
    if(!["Registras","KONTROLĖ"].includes(w.getName()))continue;
    const r=w.getUsedRange();
    if(r)sheets.push({name:w.getName(),r:r.getRowIndex(),c:r.getColumnIndex(),values:r.getValues(),formulas:r.getFormulas()});
  }
  try{
    const raw=cvpImportCore(workbook,csvText,todayIso,sourceFileName);
    const parsed=JSON.parse(raw) as {status:string;error?:string};
    if(parsed.status!=="OK")throw new Error(parsed.error||"Importas nebaigtas.");
    return raw;
  }catch(e){
    const restoreErrors:string[]=[];
    for(const snapshot of saved){
      try{
        const t=workbook.getTable(snapshot.name);
        if(JSON.stringify(getTableRows(t))===JSON.stringify(snapshot.rows))continue;
        while(t.getRowCount()>snapshot.rows.length)t.deleteRowsAt(snapshot.rows.length,Math.min(50,t.getRowCount()-snapshot.rows.length));
        const count=t.getRowCount();
        if(count<snapshot.rows.length)t.addRows(-1,snapshot.rows.slice(count));
        if(snapshot.rows.length)t.getRangeBetweenHeaderAndTotal().setValues(snapshot.rows);
        if(JSON.stringify(getTableRows(t))!==JSON.stringify(snapshot.rows))throw new Error("Atkurtos reikšmės nesutampa");
      }catch(re){restoreErrors.push(snapshot.name+": "+String(re));}
    }
    for(const snapshot of sheets){
      try{
        const w=workbook.getWorksheet(snapshot.name);
        const used=w.getUsedRange();
        if(used&&JSON.stringify(used.getValues())===JSON.stringify(snapshot.values)&&JSON.stringify(used.getFormulas())===JSON.stringify(snapshot.formulas)&&used.getRowIndex()===snapshot.r&&used.getColumnIndex()===snapshot.c)continue;
        if(used)used.clear(ExcelScript.ClearApplyTo.contents);
        if(snapshot.values.length&&snapshot.values[0].length){
          const restore=w.getRangeByIndexes(snapshot.r,snapshot.c,snapshot.values.length,snapshot.values[0].length);
          restore.setValues(snapshot.values);
          for(let r=0;r<snapshot.formulas.length;r++)for(let c=0;c<snapshot.formulas[r].length;c++){
            const f=snapshot.formulas[r][c];
            if(typeof f==="string"&&f.startsWith("="))restore.getCell(r,c).setFormula(f);
          }
          if(JSON.stringify(restore.getValues())!==JSON.stringify(snapshot.values)||JSON.stringify(restore.getFormulas())!==JSON.stringify(snapshot.formulas))throw new Error("Atkurto lapo reikšmės nesutampa");
        }
      }catch(re){restoreErrors.push(snapshot.name+": "+String(re));}
    }
    if(restoreErrors.length)throw new Error("IMPORTAS NEPAVYKO; ATKŪRIMAS NEPILNAS, naudoti atsarginę kopiją. "+String(e)+" | "+restoreErrors.join("; "));
    throw new Error("IMPORTAS NEPAVYKO; tikslinių lentelių reikšmės patikrintos/atkurtos. "+String(e));
  }
}

// Only equivalent CSV quoting, never arbitrary fuzzy name matching.
function cvpUnwrapCsvText(v:string):string {
  let x=String(v??"").trim();
  if(x.length>=2&&x.startsWith('"')&&x.endsWith('"'))x=x.slice(1,-1).replace(/""/g,'"');
  return x;
}
function cvpSupplierQuoteKey(v:string):string {
  return cvpUnwrapCsvText(v).replace(/["„“”«»]/g,"").replace(/\s+/g," ").trim();
}
