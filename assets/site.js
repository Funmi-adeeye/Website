/*
  Site header and tabs for funmilayoadeeye.com
  ------------------------------------------------
  To add, rename, reorder or remove a tab, edit the TABS list below.
  Each tab is: [ "Label shown", "folder-name/" , "id" ].
  Then make sure that folder has an index.html (copy any tab's index.html as a starting point,
  and set data-tab="id" on its <header> so the tab highlights).
*/
(function () {
  // To hide a tab, put // at the start of its line. To show it again, delete the //.
  var TABS = [
    ["Challenges", "challenges/", "challenges"],
    // ["Projects", "projects/", "projects"],
    // ["Resources", "resources/", "resources"],
    ["About me", "about/", "about"],
    // ["Funmi's random thoughts", "thoughts/", "thoughts"],
  ];

  // Works on the real domain and on a preview address: links are built from where this file lives.
  var me = document.currentScript && document.currentScript.src;
  var base = me ? me.replace(/assets\/site\.js(\?.*)?$/, "") : "/";

  var header = document.getElementById("site-header");
  if (!header) return;
  var current = header.getAttribute("data-tab") || "";

  var bar = document.createElement("div");
  bar.className = "bar";
  var brand = document.createElement("a");
  brand.className = "site-brand";
  brand.href = base;
  brand.innerHTML = "Funmilayo Adeeye<span>.</span>";
  bar.appendChild(brand);

  var nav = document.createElement("nav");
  nav.className = "site-nav";
  nav.setAttribute("aria-label", "Main");
  TABS.forEach(function (t) {
    var a = document.createElement("a");
    a.href = base + t[1];
    a.textContent = t[0];
    if (t[2] === current) { a.className = "on"; a.setAttribute("aria-current", "page"); }
    nav.appendChild(a);
  });
  bar.appendChild(nav);
  header.appendChild(bar);

  var on = nav.querySelector(".on");
  if (on && on.scrollIntoView) setTimeout(function () { on.scrollIntoView({ block: "nearest", inline: "center" }); }, 0);

  var footer = document.getElementById("site-footer");
  if (footer) footer.textContent = "© " + new Date().getFullYear() + " Funmilayo Adeeye";
})();
