// Druga połowa pisanie-format.mjs (ten sam test w WebKit, czyli iPhone i Safari), osobno, żeby CI mogło puścić obie naraz.
process.env.ENGINE = "webkit";
await import("./pisanie-format.mjs");
