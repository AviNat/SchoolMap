/* Builds the data of index.html (specs-data.js) from the two Excel files. Used by build-data-page.html (in the
   browser) and by build-specs-data.mjs (Node), so both give the same result.
   1. the specializations file: one row per school and specialization (שנה, סמל מוסד, שם מוסד, מגזר, פיקוח,
      שם ישוב, קוד ההתמחות, ההתמחות, סוג מוסד, 10, 11, 12, ...)
   2. the locations file: one row per school (סמל מוסד, שם, יישוב, רשות, מחוז, מגזר, פיקוח, מעמד, שלב, סוג,
      קו רוחב, קו אורך)
   Only what the page needs is kept: names of principals and supervisors, phones and addresses are left out. */
(function (root) {
  "use strict";

  /* ---------- a minimal .xlsx reader ----------
     bytes: Uint8Array of the file; inflateRaw(Uint8Array) -> Promise<Uint8Array> (raw deflate).
     -> Promise of the first sheet as rows (arrays of strings) */
  async function unzip(bytes, inflateRaw) {
    var dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength), eocd = -1, i;
    for (i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error("הקובץ אינו קובץ xlsx");
    var count = dv.getUint16(eocd + 10, true), p = dv.getUint32(eocd + 16, true), files = {}, dec = new TextDecoder("utf-8");
    for (var k = 0; k < count; k++) {
      if (dv.getUint32(p, true) !== 0x02014b50) throw new Error("קובץ xlsx פגום");
      var method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true);
      var nlen = dv.getUint16(p + 28, true), xlen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true);
      var local = dv.getUint32(p + 42, true);
      var name = dec.decode(bytes.subarray(p + 46, p + 46 + nlen));
      var start = local + 30 + dv.getUint16(local + 26, true) + dv.getUint16(local + 28, true);
      files[name] = { method: method, raw: bytes.subarray(start, start + csize) };
      p += 46 + nlen + xlen + clen;
    }
    return {
      has: function (n) { return !!files[n]; },
      text: async function (n) {
        var f = files[n];
        return dec.decode(f.method === 8 ? await inflateRaw(f.raw) : f.raw);
      }
    };
  }
  var ENT = { lt: "<", gt: ">", quot: '"', apos: "'", amp: "&" };
  function unxml(s) {
    return s.replace(/&(lt|gt|quot|apos|amp|#\d+|#x[0-9a-f]+);/gi, function (m, e) {
      var l = e.toLowerCase();
      if (ENT[l]) return ENT[l];
      return String.fromCodePoint(l[1] === "x" ? parseInt(l.slice(2), 16) : parseInt(l.slice(1), 10));
    });
  }
  function textOf(xml) {
    var out = "", re = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g, m;
    while ((m = re.exec(xml))) out += unxml(m[1]);
    return out;
  }
  function colIndex(ref) {
    var n = 0, letters = ref.replace(/\d+$/, "");
    for (var i = 0; i < letters.length; i++) n = n * 26 + letters.charCodeAt(i) - 64;
    return n - 1;
  }
  async function readXlsx(bytes, inflateRaw) {
    var z = await unzip(bytes, inflateRaw), m;
    var shared = [];
    if (z.has("xl/sharedStrings.xml")) {
      var ss = await z.text("xl/sharedStrings.xml"), reS = /<si>([\s\S]*?)<\/si>/g;
      while ((m = reS.exec(ss))) shared.push(textOf(m[1]));
    }
    /* the first sheet of the workbook, through the relationships file */
    var wb = await z.text("xl/workbook.xml");
    var rid = (wb.match(/<sheet\b[^>]*\br:id="([^"]+)"/) || [])[1];
    var rels = z.has("xl/_rels/workbook.xml.rels") ? await z.text("xl/_rels/workbook.xml.rels") : "";
    var target = "worksheets/sheet1.xml";
    if (rid) {
      var relRe = /<Relationship\b[^>]*>/g, rel;
      while ((rel = relRe.exec(rels))) {
        if (rel[0].indexOf('Id="' + rid + '"') >= 0) { target = (rel[0].match(/Target="([^"]+)"/) || [])[1] || target; break; }
      }
    }
    target = "xl/" + target.replace(/^\/?xl\//, "").replace(/^\//, "");
    if (!z.has(target)) throw new Error("לא נמצא גיליון בקובץ");
    var sheet = await z.text(target), rows = [], reR = /<row\b[^>]*>([\s\S]*?)<\/row>/g, r;
    while ((r = reR.exec(sheet))) {
      var row = [], reC = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, c;
      while ((c = reC.exec(r[1]))) {
        var attrs = c[1], body = c[2] || "";
        var ref = (attrs.match(/\br="([A-Z]+\d+)"/) || [])[1];
        var type = (attrs.match(/\bt="([^"]+)"/) || [])[1];
        var v = (body.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
        var val = "";
        if (type === "s" && v != null) val = shared[Number(v)];
        else if (type === "inlineStr") val = textOf(body);
        else if (v != null) val = unxml(v);
        if (/^-?\d+\.\d{9,}$/.test(val)) val = String(Number(val));   // 31.754871000000001 -> 31.754871
        row[ref ? colIndex(ref) : row.length] = String(val).trim();
      }
      rows.push(Array.from(row, function (x) { return x == null ? "" : x; }));
    }
    return rows;
  }

  /* rows -> objects keyed by header; checks that the needed headers are there */
  function table(rows, needed, file) {
    if (!rows.length) throw new Error(file + ": הגיליון ריק");
    var head = rows[0].map(function (h) { return String(h).replace(/\s+/g, " ").trim(); });
    var miss = needed.filter(function (h) { return head.indexOf(h) < 0; });
    if (miss.length) throw new Error(file + ": חסרות עמודות: " + miss.join(", ") + "\nהעמודות שנמצאו: " + head.join(" | "));
    return rows.slice(1).filter(function (r) { return r.some(function (x) { return x !== ""; }); }).map(function (r) {
      var o = {};
      head.forEach(function (h, i) { o[h] = r[i] == null ? "" : r[i]; });
      return o;
    });
  }

  /* latitude / longitude (WGS84) -> ITM (Israeli Transverse Mercator, EPSG:2039), used by govmap.
     GRS80, forward transverse Mercator. The datum shift is left out, as in build-data.mjs - a few metres at most. */
  function latLngToItm(latDeg, lngDeg) {
    var a = 6378137, f = 1 / 298.257222101, k0 = 1.0000067;
    var lat0 = 31.7343936111 * Math.PI / 180, lon0 = 35.2045169444 * Math.PI / 180;
    var E0 = 219529.584, N0 = 626907.390;
    var e2 = f * (2 - f), ep2 = e2 / (1 - e2);
    function M(phi) {
      return a * ((1 - e2 / 4 - 3 * e2 * e2 / 64 - 5 * Math.pow(e2, 3) / 256) * phi
        - (3 * e2 / 8 + 3 * e2 * e2 / 32 + 45 * Math.pow(e2, 3) / 1024) * Math.sin(2 * phi)
        + (15 * e2 * e2 / 256 + 45 * Math.pow(e2, 3) / 1024) * Math.sin(4 * phi)
        - (35 * Math.pow(e2, 3) / 3072) * Math.sin(6 * phi));
    }
    var phi = latDeg * Math.PI / 180, lam = lngDeg * Math.PI / 180;
    var sin = Math.sin(phi), cos = Math.cos(phi), tan = Math.tan(phi);
    var N = a / Math.sqrt(1 - e2 * sin * sin), T = tan * tan, C = ep2 * cos * cos, A = (lam - lon0) * cos;
    var E = E0 + k0 * N * (A + (1 - T + C) * Math.pow(A, 3) / 6 + (5 - 18 * T + T * T + 72 * C - 58 * ep2) * Math.pow(A, 5) / 120);
    var Nn = N0 + k0 * (M(phi) - M(lat0) + N * tan * (A * A / 2 + (5 - T + 9 * C + 4 * C * C) * Math.pow(A, 4) / 24
      + (61 - 58 * T + T * T + 600 * C - 330 * ep2) * Math.pow(A, 6) / 720));
    return [Math.round(E * 10) / 10, Math.round(Nn * 10) / 10];
  }

  /* specRows, locRows: the two sheets as rows (arrays) -> { out, report: [strings], summary } */
  function build(specSheet, locSheet, today) {
    var specRows = table(specSheet, ["סמל מוסד", "שם מוסד", "מגזר", "פיקוח", "קוד ההתמחות", "ההתמחות"], "קובץ ההתמחויות");
    var locRows = table(locSheet, ["סמל מוסד", "שם", "קו רוחב", "קו אורך"], "קובץ המיקומים");
    var report = [];
    function code(v) { var n = Number(String(v).replace(/\D/g, "")); return n > 0 ? n : 0; }

    /* the latest school year in the specializations file */
    var years = Array.from(new Set(specRows.map(function (r) { return r["שנה"]; }).filter(Boolean))).sort();
    var year = years.length ? years[years.length - 1] : "";
    if (years.length > 1) report.push("בקובץ ההתמחויות יש כמה שנים (" + years.join(", ") + "): נלקחה רק " + year);
    var rowsOfYear = year ? specRows.filter(function (r) { return !r["שנה"] || r["שנה"] === year; }) : specRows;

    /* schools: from the locations file, then from the specializations file */
    var schools = new Map();
    function blank(c) { return { c: c, n: "", t: "", r: "", d: "", g: "", p: "", k: "", s: "", h: "", ty: "" }; }
    locRows.forEach(function (r) {
      var c = code(r["סמל מוסד"]);
      if (!c) { report.push("קובץ המיקומים: שורה בלי סמל מוסד (" + r["שם"] + ")"); return; }
      if (schools.has(c)) { report.push("קובץ המיקומים: המוסד " + c + " מופיע פעמיים - נלקחה השורה הראשונה"); return; }
      var s = Object.assign(blank(c), {
        n: r["שם"], t: r["יישוב"] || "", r: r["רשות"] || "", d: r["מחוז"] || "", g: r["מגזר"] || "", p: r["פיקוח"] || "",
        s: r["מעמד"] || "", h: r["שלב"] || "", ty: r["סוג"] || ""
      });
      var lat = Number(r["קו רוחב"]), lng = Number(r["קו אורך"]);
      if (lat > 29 && lat < 34 && lng > 34 && lng < 36.5) {
        s.lat = +lat.toFixed(6); s.lng = +lng.toFixed(6);
        var xy = latLngToItm(lat, lng); s.x = xy[0]; s.y = xy[1];
      } else report.push("קובץ המיקומים: למוסד " + c + " אין קו רוחב / קו אורך תקינים (" + r["קו רוחב"] + ", " + r["קו אורך"] + ")");
      schools.set(c, s);
    });

    var specs = new Map(), seenPair = new Set(), differs = new Set(), majorNames = {};
    rowsOfYear.forEach(function (r) {
      var c = code(r["סמל מוסד"]), sc = String(r["קוד ההתמחות"]).trim();
      if (!c || !sc) { report.push("קובץ ההתמחויות: שורה בלי סמל מוסד או בלי קוד התמחות (" + r["שם מוסד"] + ")"); return; }
      var s = schools.get(c);
      if (!s) {
        s = Object.assign(blank(c), { n: r["שם מוסד"], t: r["שם ישוב"] || "", d: r["מחוז תקשוב"] || "" });
        schools.set(c, s);
      }
      /* sector and supervision: the specializations file decides; a different value in the locations file is reported */
      [["g", "מגזר"], ["p", "פיקוח"]].forEach(function (kc) {
        var key = kc[0], col = kc[1], v = r[col] || "";
        if (!v) return;
        if (s[key] && s[key] !== v && !s["_" + key] && !differs.has(c + key)) {
          differs.add(c + key);
          report.push("המוסד " + c + ": " + col + ' בקובץ ההתמחויות "' + v + '" ובקובץ המיקומים "' + s[key] + '" - נלקח "' + v + '"');
        }
        s[key] = v; s["_" + key] = true;
      });
      if (r["סוג מוסד"]) s.k = r["סוג מוסד"];
      if (!s.n) s.n = r["שם מוסד"];
      /* the major's name, if the file has a "שם מגמה" or "מגמה" column (a number there is a code, not a name) */
      var mjName = String(r["שם מגמה"] || r["מגמה"] || "").trim();
      if (mjName && !/^\d+$/.test(mjName) && !majorNames[sc.slice(0, 2)]) majorNames[sc.slice(0, 2)] = mjName;
      if (!specs.has(sc)) specs.set(sc, { c: sc, n: r["ההתמחות"], m: [] });
      var spec = specs.get(sc);
      if (!spec.n) spec.n = r["ההתמחות"];
      var pair = c + "|" + sc;
      if (seenPair.has(pair)) return;   // the same school and specialization twice (e.g. two "כיתה" rows)
      seenPair.add(pair);
      var grades = ["10", "11", "12"].filter(function (g) { return r[g] && r[g] !== "-" && r[g] !== "0"; }).join(",");
      spec.m.push(grades ? [c, grades] : [c]);
    });

    var teaching = new Set();
    specs.forEach(function (sp) { sp.m.forEach(function (m) { teaching.add(m[0]); }); });
    var noLoc = Array.from(schools.values()).filter(function (s) { return s.x == null && teaching.has(s.c); });
    if (noLoc.length) report.push(noLoc.length + " מוסדות שמלמדים התמחות בלי מיקום, ולא יופיעו על המפה: " +
      noLoc.slice(0, 30).map(function (s) { return s.c; }).join(", ") + (noLoc.length > 30 ? " ..." : ""));
    var short = Array.from(specs.keys()).filter(function (k) { return k.length < 4; });
    if (short.length) report.push("קודי התמחות קצרים מ-4 ספרות (אולי ירד אפס מוביל באקסל): " + short.slice(0, 20).join(", "));

    var out = {
      built: today || new Date().toISOString().slice(0, 10),
      year: year,
      majors: majorNames,
      schools: Array.from(schools.values()).sort(function (a, b) { return a.c - b.c; }).map(function (s) {
        var o = {};
        Object.keys(s).forEach(function (k) { if (k[0] !== "_" && s[k] !== "" && s[k] != null) o[k] = s[k]; });
        return o;
      }),
      specs: Array.from(specs.values()).sort(function (a, b) { return a.n.localeCompare(b.n, "he"); })
        .map(function (sp) { sp.m.sort(function (a, b) { return a[0] - b[0]; }); return sp; })
    };
    var pairs = out.specs.reduce(function (n, s) { return n + s.m.length; }, 0);
    return {
      out: out, report: report, pairs: pairs,
      summary: out.schools.length + " מוסדות, " + out.specs.length + " התמחויות, " + pairs + " זוגות מוסד-התמחות" +
        (year ? ", שנה " + year : "")
    };
  }

  /* the text of specs-data.js */
  function toJs(out) {
    return "/* generated from the Excel files on " + out.built + " - do not edit */\n" +
      "window.SPECS_DATA = {\n" +
      '"built": ' + JSON.stringify(out.built) + ', "year": ' + JSON.stringify(out.year) + ",\n" +
      '"majors": ' + JSON.stringify(out.majors || {}) + ",\n" +
      '"schools": [\n' + out.schools.map(function (s) { return JSON.stringify(s); }).join(",\n") + "\n],\n" +
      '"specs": [\n' + out.specs.map(function (s) { return JSON.stringify(s); }).join(",\n") + "\n]\n};\n";
  }

  var api = { readXlsx: readXlsx, table: table, latLngToItm: latLngToItm, build: build, toJs: toJs };
  if (typeof module === "object" && module.exports) module.exports = api; else root.SpecsBuild = api;
})(this);
