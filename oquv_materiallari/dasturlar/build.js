// Foydalanish: node dasturlar/build.js poetika [metod ...]  (fayllar oquv_materiallari/ ga yoziladi)
const path = require("path");
const { build } = require("../dastur_lib.js");
(async () => {
  for (const n of process.argv.slice(2)) {
    const d = require(`./${n}.js`);
    await build(d, path.join(__dirname, "..", d.fayl));
  }
})();
