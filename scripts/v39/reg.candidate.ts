type CvpCellValue = string | number | boolean;
/**
 * CVP_Atnaujinti_Registracija_FINAL_v3
 * Power Automate -> Excel Online (Business) -> Run script
 *
 * Inputs:
 *   entitiesCsv
 *   branchesCsv
 *   todayIso
 */

interface RunResult {
  status: string;
  todayIso: string;
  entitiesCsvRows: number;
  branchesCsvRows: number;
  tblRegistracijaRowsWritten: number;
  tblPadaliniaiRowsWritten: number;
  durationMs: number;
}

function main(
  workbook: ExcelScript.Workbook,
  entitiesCsv: string,
  branchesCsv: string,
  todayIso: string
): RunResult {
  const started = Date.now();

  const registrationTable = workbook.getTable("tblRegistracija");
  const branchesTable = workbook.getTable("tblPadaliniai");

  const entityRows = parseCsvAuto(entitiesCsv);
  const branchRows = parseCsvAuto(branchesCsv);

  if (entityRows.length < 2) {
    throw new Error("entitiesCsv negrąžino duomenų eilučių.");
  }
  if (branchRows.length < 2) {
    throw new Error("branchesCsv negrąžino duomenų eilučių.");
  }

  const entityHeaders = entityRows[0].map((v: string) => normalizeHeader(v));
  const branchHeaders = branchRows[0].map((v: string) => normalizeHeader(v));

  const entityData = entityRows.slice(1).filter((r: string[]) =>
    r.some((v: string) => normalizeText(v) !== "")
  );
  const branchData = branchRows.slice(1).filter((r: string[]) =>
    r.some((v: string) => normalizeText(v) !== "")
  );

  if (entityData.length !== 57) {
    throw new Error(
      "entitiesCsv turi turėti 57 tikslines eilutes, rasta " + entityData.length + "."
    );
  }
  if (branchData.length === 0) {
    throw new Error("branchesCsv neturi nė vienos padalinio eilutės.");
  }

  const regHeaderValues = registrationTable.getHeaderRowRange().getValues()[0];
  const branchHeaderValues = branchesTable.getHeaderRowRange().getValues()[0];

  const regHeaders = regHeaderValues.map((v: string | number | boolean) =>
    normalizeHeader(String(v))
  );
  const targetBranchHeaders = branchHeaderValues.map((v: string | number | boolean) =>
    normalizeHeader(String(v))
  );

  const registrationOutput = entityData.map((row: string[]) =>
    mapRow(entityHeaders, row, regHeaders, "entities", todayIso)
  );
  const branchesOutput = branchData.map((row: string[]) =>
    mapRow(branchHeaders, row, targetBranchHeaders, "branches", todayIso)
  );

  if (registrationOutput.length === 0) {
    throw new Error("Nesugeneruotos tblRegistracija eilutės.");
  }
  if (branchesOutput.length === 0) {
    throw new Error("Nesugeneruotos tblPadaliniai eilutės.");
  }

  // Preserve user choices and notes by exact juridical code; refuse changed target scope.
  const ci = regHeaders.indexOf("juridinis_kodas");
  const ti = regHeaders.indexOf("tikrinti");
  const pi = regHeaders.indexOf("pastabos");
  const bi = targetBranchHeaders.indexOf("tikslinis_kodas");
  if (ci < 0 || ti < 0 || bi < 0 || registrationTable.getRowCount() !== 57) {
    throw new Error("Nesutampa registracijos struktūra arba tikslinių įstaigų skaičius.");
  }
  const old = registrationTable.getRangeBetweenHeaderAndTotal().getValues();
  const byCode = new Map<string, CvpCellValue[]>();
  for (const row of old) {
    const code = normalizeText(row[ci]);
    const flag = normalizeText(row[ti]).toUpperCase();
    if (!/^\d{9}$/.test(code) || byCode.has(code) || (flag !== "TAIP" && flag !== "NE")) {
      throw new Error("Neteisingas esamas juridinis kodas arba Tikrinti reikšmė.");
    }
    byCode.set(code, row);
  }
  const incoming = new Set<string>();
  for (const row of registrationOutput) {
    const code = normalizeText(row[ci]);
    const prev = byCode.get(code);
    if (!prev || incoming.has(code)) throw new Error("Pasikeitė arba kartojasi tikslinis juridinis kodas: " + code);
    incoming.add(code);
    row[ti] = prev[ti];
    if (pi >= 0) row[pi] = prev[pi];
  }
  const branchIds=new Set<string>();
  const branchCodes=new Set<string>();
  const branchIdIndex=targetBranchHeaders.indexOf("padalinio_id");
  const branchAddressIndex=targetBranchHeaders.indexOf("adresas");
  if(branchIdIndex<0||branchAddressIndex<0) throw new Error("Trūksta padalinio ID arba adreso lauko.");
  for (const row of branchesOutput) {
    const code=normalizeText(row[bi]), id=normalizeText(row[branchIdIndex]);
    if (!incoming.has(code)||!id||branchIds.has(id)||!normalizeText(row[branchAddressIndex])) throw new Error("Netinkamas arba pasikartojantis padalinys: "+id);
    branchIds.add(id);
    branchCodes.add(code);
  }
  if(branchCodes.size!==57) throw new Error("Padalinių šaltinyje trūksta tikslinių įstaigų.");
  for(const oldBranch of branchesTable.getRangeBetweenHeaderAndTotal().getValues()){
    const id=normalizeText(oldBranch[branchIdIndex]);
    if(id&&!branchIds.has(id)) throw new Error("Šaltinyje trūksta ankstesnio padalinio ID: "+id);
  }
  if (incoming.size !== 57) throw new Error("Nepilna tikslinių kodų aibė.");
  // All validation above is read-only. Write existing registration rows in place to preserve table and row order.
  const ordered=old.map(row=>registrationOutput.find(r=>normalizeText(r[ci])===normalizeText(row[ci]))!);
  const oldBranches=branchesTable.getRangeBetweenHeaderAndTotal().getValues();
  try {
    registrationTable.getRangeBetweenHeaderAndTotal().setValues(ordered);
    replaceTableRows(branchesTable, branchesOutput);
  } catch(e) {
    registrationTable.getRangeBetweenHeaderAndTotal().setValues(old);
    replaceTableRows(branchesTable, oldBranches);
    throw new Error("Registro keitimas nutrauktas; bandytas atstatymas: "+String(e));
  }

  return {
    status: "OK",
    todayIso: todayIso,
    entitiesCsvRows: entityData.length,
    branchesCsvRows: branchData.length,
    tblRegistracijaRowsWritten: registrationOutput.length,
    tblPadaliniaiRowsWritten: branchesOutput.length,
    durationMs: Date.now() - started
  };
}

function replaceTableRows(
  table: ExcelScript.Table,
  rows: (string | number | boolean)[][]
): void {
  const existing = table.getRowCount();

  if (existing > 0) {
    table.deleteRowsAt(0, existing);
  }

  if (rows.length > 0) {
    table.addRows(-1, rows);
  }
}

function mapRow(
  sourceHeaders: string[],
  sourceRow: string[],
  targetHeaders: string[],
  dataset: string,
  todayIso: string
): (string | number | boolean)[] {
  const values: { [key: string]: string | number | boolean } = {};

  for (let i = 0; i < sourceHeaders.length; i++) {
    values[sourceHeaders[i]] = normalizeText(sourceRow[i]);
  }

  const get = (...names: string[]): string | number | boolean => {
    for (const name of names) {
      const key = normalizeHeader(name);
      if (Object.prototype.hasOwnProperty.call(values, key)) {
        return values[key];
      }
    }
    return "";
  };

  const mapped: { [key: string]: string | number | boolean } = {};

  mapped[normalizeHeader("Nr")] = get("Nr");
  mapped[normalizeHeader("Juridinis_kodas")] = get(
    "Juridinis_kodas",
    "Juridinio asmens kodas",
    "Juridinis kodas"
  );
  mapped[normalizeHeader("Mokykla")] = get(
    "Mokykla",
    "Pavadinimas",
    "Padalinio_pavadinimas"
  );
  mapped[normalizeHeader("Istaigos_tipas")] = get(
    "Istaigos_tipas",
    "Įstaigos_tipas",
    "Istaigos tipas"
  );
  mapped[normalizeHeader("Savivaldybe")] = get(
    "Savivaldybe",
    "Savivaldybė"
  );
  mapped[normalizeHeader("Adresas")] = get("Adresas");
  mapped[normalizeHeader("Tikrinti")] = get("Tikrinti");
  mapped[normalizeHeader("Istaigos_statusas")] = get(
    "Istaigos_statusas",
    "Įstaigos_statusas",
    "Istaigos statusas"
  );
  mapped[normalizeHeader("Aptikimo_saltinis")] = get(
    "Aptikimo_saltinis",
    "Aptikimo šaltinis"
  );
  mapped[normalizeHeader("Aptikimo_data")] = get(
    "Aptikimo_data",
    "Aptikimo data"
  );
  mapped[normalizeHeader("Pastabos")] = get("Pastabos");

  mapped[normalizeHeader("Padalinio_pavadinimas")] = get(
    "Padalinio_pavadinimas",
    "Padalinio pavadinimas"
  );
  mapped[normalizeHeader("Padalinio_ID")] = get(
    "Padalinio_ID",
    "Padalinio ID"
  );
  mapped[normalizeHeader("Tikslinis_kodas")] = get(
    "Tikslinis_kodas",
    "Tikslinis kodas"
  );
  mapped[normalizeHeader("Tikslinis_pavadinimas")] = get(
    "Tikslinis_pavadinimas",
    "Tikslinis pavadinimas"
  );
  mapped[normalizeHeader("Saltinio_data")] = get(
    "Saltinio_data",
    "Šaltinio data"
  );

  const dateKey = normalizeHeader(
    dataset === "entities" ? "Aptikimo_data" : "Saltinio_data"
  );

  if (normalizeDate(mapped[dateKey]) === "") {
    mapped[dateKey] = ""; // Unknown source date is not the import date.
  }

  return targetHeaders.map((header: string) => {
    if (Object.prototype.hasOwnProperty.call(mapped, header)) {
      return mapped[header];
    }
    return "";
  });
}

function normalizeText(value: string | number | boolean | undefined): string {
  if (value === undefined || value === null) {
    return "";
  }
  return String(value).replace(/^\uFEFF/, "").trim();
}

function normalizeHeader(value: string): string {
  let s = normalizeText(value).toLowerCase();

  const replacements: { [key: string]: string } = {
    "ą": "a",
    "č": "c",
    "ę": "e",
    "ė": "e",
    "į": "i",
    "š": "s",
    "ų": "u",
    "ū": "u",
    "ž": "z"
  };

  const replacementKeys = Object.keys(replacements);
  for (const k of replacementKeys) {
    s = s.replace(new RegExp(k, "g"), replacements[k]);
  }

  s = s.replace(/[^a-z0-9]+/g, "_");
  s = s.replace(/^_+|_+$/g, "");
  return s;
}

function normalizeDate(value: string | number | boolean): string {
  const text = normalizeText(value);
  if (!text) {
    return "";
  }

  const m = text.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) {
    return m[1] + "-" + m[2] + "-" + m[3];
  }

  return "";
}

function parseCsvAuto(text: string): string[][] {
  const normalized = text.replace(/^\uFEFF/, "");
  const delimiter = detectDelimiter(normalized);
  return parseCsv(normalized, delimiter);
}

function detectDelimiter(text: string): string {
  const firstBreak = text.search(/[\r\n]/);
  const header = firstBreak >= 0 ? text.slice(0, firstBreak) : text;

  let semicolons = 0;
  let commas = 0;
  let inQuotes = false;

  for (let i = 0; i < header.length; i++) {
    const ch = header[i];

    if (ch === '"') {
      if (inQuotes && i + 1 < header.length && header[i + 1] === '"') {
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (!inQuotes && ch === ";") {
      semicolons++;
    } else if (!inQuotes && ch === ",") {
      commas++;
    }
  }

  return semicolons > commas ? ";" : ",";
}

function parseCsv(text: string, delimiter: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];

    if (inQuotes) {
      if (ch === '"') {
        if (i + 1 < text.length && text[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
      continue;
    }

    if (ch === '"') {
      inQuotes = true;
    } else if (ch === delimiter) {
      row.push(field);
      field = "";
    } else if (ch === "\r") {
      if (i + 1 < text.length && text[i + 1] === "\n") {
        i++;
      }

      row.push(field);
      field = "";

      if (row.length > 1 || row[0] !== "") {
        rows.push(row);
      }

      row = [];
    } else if (ch === "\n") {
      row.push(field);
      field = "";

      if (row.length > 1 || row[0] !== "") {
        rows.push(row);
      }

      row = [];
    } else {
      field += ch;
    }
  }

  row.push(field);

  if (row.length > 1 || row[0] !== "") {
    rows.push(row);
  }

  return rows;
}
