// Empties a package's dist/ before tsc builds it, so files from renamed or deleted sources (or a
// rename that only changed case) can't linger and be packed. Run from the package's folder.
import { rmSync } from "node:fs";

rmSync("dist", { recursive: true, force: true });
