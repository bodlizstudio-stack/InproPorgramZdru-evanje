// Testi nikoli ne berejo ali pišejo v pravo mapo data/: vsi podatki gredo v začasno mapo, ki se na koncu izbriše.
import fs from "node:fs";
import os from "node:os";
import path from "node:path";

export const TEST_DATA_DIR = fs.mkdtempSync(path.join(os.tmpdir(), "inpro-test-"));
process.env.INPRO_DATA_DIR = TEST_DATA_DIR;
process.on("exit", () => fs.rmSync(TEST_DATA_DIR, { recursive: true, force: true }));
