/* The search for index.html: which schools teach a specialization and have the same attributes as a
   chosen school. No DOM here, so it also runs in Node (tests). */
(function (root) {
  "use strict";

  /* attributes a school can be matched on; key = field in specs-data.js */
  var ATTRS = [
    { key: "g", label: "מגזר", on: true },
    { key: "p", label: "פיקוח", on: true },
    { key: "k", label: "סוג מוסד", on: true },
    { key: "s", label: "מעמד", on: false },
    { key: "h", label: "שלב", on: false },
    { key: "d", label: "מחוז", on: false },
    { key: "r", label: "רשות", on: false }
  ];

  /* the major (מגמה) is the first two digits of the specialization code.
     Its name comes from the data (a "מגמה" / "שם מגמה" column in the specializations file) or from MAJOR_NAMES
     here, e.g. { "30": "..." } - MAJOR_NAMES wins. A major without a name is shown as "מגמה 30", and in the
     list of majors by its specializations. */
  var MAJOR_NAMES = {};
  function major(specCode) { return String(specCode).slice(0, 2); }

  function index(data) {
    var schools = new Map(), specs = new Map(), bySchool = new Map(), majors = new Map();
    data.schools.forEach(function (s) { schools.set(s.c, s); });
    data.specs.forEach(function (sp) {
      specs.set(String(sp.c), sp);
      var mj = major(sp.c);
      if (!majors.has(mj)) majors.set(mj, []);
      majors.get(mj).push(sp);
      sp.m.forEach(function (m) {
        if (!bySchool.has(m[0])) bySchool.set(m[0], []);
        bySchool.get(m[0]).push(sp);
      });
    });
    /* majors in code order */
    majors = new Map(Array.from(majors.keys()).sort().map(function (k) { return [k, majors.get(k)]; }));
    var names = Object.assign({}, data.majors || {}, MAJOR_NAMES);
    /* a major without specializations (e.g. 94 כימיה, 95 פיזיקה, 96 ביולוגיה): its code has only two digits,
       so the major itself is the one "specialization" to search by. Its name is the major's name. */
    function wholeMajor(m) {
      var l = majors.get(String(m)) || [];
      return l.length === 1 && String(l[0].c) === String(m) ? l[0] : null;
    }
    majors.forEach(function (l, m) { if (!names[m] && wholeMajor(m)) names[m] = wholeMajor(m).n; });
    return {
      data: data, schools: schools, specs: specs, bySchool: bySchool, majors: majors, wholeMajor: wholeMajor,
      /* "17 – name" or "מגמה 17" */
      majorName: function (m) { return names[m] ? m + " – " + names[m] : "מגמה " + m; },
      /* for the list of majors: the name, or else the specializations, e.g. "17 – חשבונאות, ניהול משאבי אנוש" */
      majorLabel: function (m) {
        if (names[m]) return m + " – " + names[m];
        var t = (majors.get(m) || []).map(function (sp) { return sp.n; }).join(", ");
        return m + " – " + (t.length > 70 ? t.slice(0, 68) + "…" : t);
      }
    };
  }

  /* "640086", "640086 - name" or a number -> 640086 (0 if none) */
  function parseSchool(v) { var m = String(v == null ? "" : v).match(/\d{3,7}/); return m ? Number(m[0]) : 0; }
  /* "3010", "3010 - name" -> "3010" */
  function parseSpec(v) { var m = String(v == null ? "" : v).trim().match(/^[0-9A-Za-z]+/); return m ? m[0] : ""; }

  /* schools that teach spec and equal the school on every key in keys. A key the school has no value for
     (e.g. סוג מוסד of a school without specializations) is not checked and is returned in skipped.
     Without a school (schoolCode 0 / empty): every school that teaches spec, keys ignored, school null.
     -> { school, spec, matches: [{ school, grades }], self: grades or null, skipped: [keys], error } */
  function find(ix, schoolCode, specCode, keys) {
    var school = ix.schools.get(Number(schoolCode)), spec = ix.specs.get(String(specCode));
    if (!schoolCode) {
      if (!spec) return { error: "spec" };
      return { school: null, spec: spec, self: null, skipped: [], matches: spec.m.filter(function (m) { return ix.schools.has(m[0]); })
        .map(function (m) { return { school: ix.schools.get(m[0]), grades: m[1] || "" }; }) };
    }
    if (!school) return { error: "school" };
    if (!spec) return { error: "spec", school: school };
    var skipped = keys.filter(function (k) { return !school[k]; });
    keys = keys.filter(function (k) { return !!school[k]; });
    var self = null, matches = [];
    spec.m.forEach(function (m) {
      var s = ix.schools.get(m[0]);
      if (!s) return;
      if (s.c === school.c) { self = m[1] || ""; }
      for (var i = 0; i < keys.length; i++) if ((s[keys[i]] || "") !== (school[keys[i]] || "")) return;
      matches.push({ school: s, grades: m[1] || "" });
    });
    return { school: school, spec: spec, matches: matches, self: self, skipped: skipped };
  }

  /* URL query <-> state: ?school=640086&spec=3010&match=g,p,k */
  function readQuery(search) {
    var q = new URLSearchParams(search || "");
    var match = q.get("match");
    return {
      school: parseSchool(q.get("school") || q.get("semel")),
      spec: parseSpec(q.get("spec") || ""),
      keys: match == null ? null : match.split(",").filter(function (k) {
        return ATTRS.some(function (a) { return a.key === k; });
      })
    };
  }
  function writeQuery(state) {
    var q = new URLSearchParams();
    if (state.school) q.set("school", state.school);
    if (state.spec) q.set("spec", state.spec);
    var def = ATTRS.filter(function (a) { return a.on; }).map(function (a) { return a.key; }).join(",");
    if (state.keys && state.keys.join(",") !== def) q.set("match", state.keys.join(","));
    return q.toString();
  }

  var api = { ATTRS: ATTRS, MAJOR_NAMES: MAJOR_NAMES, major: major, index: index, find: find, parseSchool: parseSchool, parseSpec: parseSpec,
    readQuery: readQuery, writeQuery: writeQuery };
  if (typeof module === "object" && module.exports) module.exports = api; else root.SpecsCore = api;
})(this);
