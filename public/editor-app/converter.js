/*
 * Office Word Editor — Krutidev <-> Unicode converter.
 * Mapping/algorithm adapted from the public UPDES (updes.up.nic.in) font
 * converter so results match the official tool.
 */
(function (root) {
  'use strict';

  // Replace ONLY the first occurrence, literally (no regex / $ semantics).
  function replaceFirst(s, find, rep) {
    if (!find) return s;
    var i = s.indexOf(find);
    if (i < 0) return s;
    return s.slice(0, i) + rep + s.slice(i + find.length);
  }

  // Keep the original sequential first-replace loop semantics.
  function applyTable(s, fromArr, toArr) {
    for (var k = 0; k < fromArr.length; k++) {
      var a = fromArr[k];
      if (!a) continue;
      var guard = 0;
      while (s.indexOf(a) !== -1) {
        s = replaceFirst(s, a, toArr[k]);
        if (++guard > 100000) break; // safety only
      }
    }
    return s;
  }

  // ---------------------------------------------------------------
  // Krutidev -> Unicode (forward), transcribed from UPDES.
  // ---------------------------------------------------------------
  var K2U_FROM = [
    "ñ","Q+Z","sas","aa",")Z","ZZ","‘","’","“","”",
    "å","ƒ","„","…","†","‡","ˆ","‰","Š","‹",
    "¶+","d+","[+k","[+","x+","T+","t+","M+","<+","Q+",";+","j+","u+",
    "Ùk","Ù","ä","–","—","é","™","=kk","f=k",
    "à","á","â","ã","ºz","º","í","{k","{","=","«",
    "Nî","Vî","Bî","Mî","<î","|","K","}",
    "J","Vª","Mª","<ªª","Nª","Ø","Ý","nzZ","æ","ç","Á","xz","#",":",
    "v‚","vks","vkS","vk","v","b±","Ã","bZ","b","m","Å",",s",",","_",
    "ô","d","Dk","D","£","[k","[","x","Xk","X","Ä","?k","?","³",
    "p","Pk","P","N","t","Tk","T",">","÷","¥",
    "ê","ë","V","B","ì","ï","M+","<+","M","<",".k",".",    
    "r","Rk","R","Fk","F",")","n","/k","èk","/","Ë","è","u","Uk","U",   
    "i","Ik","I","Q","¶","c","Ck","C","Hk","H","e","Ek","E",
    ";","¸","j","y","Yk","Y","G","o","Ok","O",
    "'k","'","\"k","\"","l","Lk","L","g", 
    "È","z", 
    "Ì","Í","Î","Ï","Ñ","Ò","Ó","Ô","Ö","Ø","Ù","Ük","Ü",
    "‚","¨","ks","©","kS","k","h","q","w","`","s","¢","S",
    "a","¡","%","W","•","·","∙","·","~j","~","\\","+"," ः",
    "^","*","Þ","ß","(","¼","½","¿","À","¾","A","-","&","&","Œ","]","~ ","@",
    "ाे","ाॅ","ंै","े्र","अौ","अो","आॅ"
  ];

  var K2U_TO = [
    "॰","QZ+","sa","a","र्द्ध","Z","\"","\"","'","'",
    "०","१","२","३","४","५","६","७","८","९",   
    "फ़्","क़","ख़","ख़्","ग़","ज़्","ज़","ड़","ढ़","फ़","य़","ऱ","ऩ",    
    "त्त","त्त्","क्त","दृ","कृ","न्न","न्न्","=k","f=",
    "ह्न","ह्य","हृ","ह्म","ह्र","ह्","द्द","क्ष","क्ष्","त्र","त्र्", 
    "छ्य","ट्य","ठ्य","ड्य","ढ्य","द्य","ज्ञ","द्व",
    "श्र","ट्र","ड्र","ढ्र","छ्र","क्र","फ्र","र्द्र","द्र","प्र","प्र","ग्र","रु","रू",
    "ऑ","ओ","औ","आ","अ","ईं","ई","ई","इ","उ","ऊ","ऐ","ए","ऋ",
    "क्क","क","क","क्","ख","ख","ख्","ग","ग","ग्","घ","घ","घ्","ङ",
    "च","च","च्","छ","ज","ज","ज्","झ","झ्","ञ",
    "ट्ट","ट्ठ","ट","ठ","ड्ड","ड्ढ","ड़","ढ़","ड","ढ","ण","ण्",   
    "त","त","त्","थ","थ्","द्ध","द","ध","ध","ध्","ध्","ध्","न","न","न्",    
    "प","प","प्","फ","फ्","ब","ब","ब्","भ","भ्","म","म","म्",  
    "य","य्","र","ल","ल","ल्","ळ","व","व","व्",   
    "श","श्","ष","ष्","स","स","स्","ह", 
    "ीं","्र",    
    "द्द","ट्ट","ट्ठ","ड्ड","कृ","भ","्य","ड्ढ","झ्","क्र","त्त्","श","श्",
    "ॉ","ो","ो","ौ","ौ","ा","ी","ु","ू","ृ","े","े","ै",
    "ं","ँ","ः","ॅ","ऽ","ऽ","ऽ","ऽ","्र","्","?","़",":",
    "‘","’","“","”",";","(",")","{","}","=","।",".","-","µ","॰",",","् ","/",
    "ो","ॉ","ैं","्रे","औ","ओ","ऑ"
  ];

  function forwardReplaceSymbols(str) {
    var s = str;
    if (s === "") return s;

    s = applyTable(s, K2U_FROM, K2U_TO);

    // Special glyphs
    s = s.split("±").join("Zं");          // reph + anusvar
    s = s.split("Æ").join("र्f");         // "f" = ि, move forward later
    s = s.split("Ç").join("fa");          // ि + anusvar forms
    s = s.split("É").join("र्fa");
    s = s.split("Ê").join("ीZ");

    // Move "f" (chhotee i) one position forward: fC -> Cि
    var p = s.indexOf("f");
    while (p !== -1) {
      var next = s.charAt(p + 1);
      if (next === "") break;
      s = replaceFirst(s, "f" + next, next + "ि");
      p = s.indexOf("f", p + 1);
    }

    // Move "fa" two positions forward: faC -> Cिं
    p = s.indexOf("fa");
    while (p !== -1) {
      var next2 = s.charAt(p + 2);
      if (next2 === "") break;
      s = replaceFirst(s, "fa" + next2, next2 + "िं");
      p = s.indexOf("fa", p + 2);
    }

    // Remove chhotee-i from half letters: ि्C -> ्Cि
    p = s.indexOf("ि्");
    while (p !== -1) {
      var cons = s.charAt(p + 2);
      if (cons === "") break;
      s = replaceFirst(s, "ि्" + cons, "्" + cons + "ि");
      p = s.indexOf("ि्", p + 2);
    }

    // Reph "Z": move "र्" before the cluster it belongs to.
    var matras = "अ आ इ ई उ ऊ ए ऐ ओ औ ा ि ी ु ू ृ े ै ो ौ ं : ँ ॅ";
    var rp = s.indexOf("Z");
    while (rp > 0) {
      var half = rp - 1;
      var ch = s.charAt(half);
      while (half >= 0 && matras.indexOf(ch) !== -1) {
        half--;
        ch = s.charAt(half);
      }
      var prev = half - 1;
      if (prev > 0) {
        var pch = s.charAt(prev);
        while (pch === "्") {
          half = prev - 1;
          ch = s.charAt(half);
          prev = half - 1;
          pch = s.charAt(prev);
        }
      }
      var cluster = s.substr(half, rp - half);
      var replacement = "र्" + cluster;
      s = replaceFirst(s, cluster + "Z", replacement);
      rp = s.indexOf("Z");
    }

    return s;
  }

  // Original tool processes text in space-aligned 6000-char chunks.
  function krutidevToUnicode(text) {
    var src = String(text == null ? "" : text);
    if (!src) return "";
    var MAX = 6000, out = "", i = 0;
    if (src.length <= MAX) return forwardReplaceSymbols(src);
    while (i < src.length) {
      var end = Math.min(src.length, i + MAX);
      if (end < src.length) {
        var sp = src.lastIndexOf(" ", end);
        if (sp > i) end = sp;
      }
      out += forwardReplaceSymbols(src.slice(i, end));
      i = end;
    }
    return out;
  }

  // ---------------------------------------------------------------
  // Unicode -> Krutidev (reverse), transcribed from UPDES.
  // ---------------------------------------------------------------
  var U2K_FROM = [
    "‘","’","“","”","(",")","{","}","=","।","?","-","µ","॰",",",".","् ", 
    "०","१","२","३","४","५","६","७","८","९","x","+",";","_",
    "फ़्","क़","ख़","ग़","ज़्","ज़","ड़","ढ़","फ़","य़","ऱ","ऩ",    
    "त्त्","त्त","क्त","दृ","कृ",
    "श्व","ह्न","ह्य","हृ","ह्म","ह्र","ह्","द्द","क्ष्","क्ष","त्र्","त्र","ज्ञ",
    "छ्य","ट्य","ठ्य","ड्य","ढ्य","द्य","द्व",
    "श्र","ट्र","ड्र","ढ्र","छ्र","क्र","फ्र","द्र","प्र","ग्र","रु","रू",
    "्र",
    "ओ","औ","आ","अ","ई","इ","उ","ऊ","ऐ","ए","ऋ",
    "क्","क","क्क","ख्","ख","ग्","ग","घ्","घ","ङ",
    "चै","च्","च","छ","ज्","ज","झ्","झ","ञ",
    "ट्ट","ट्ठ","ट","ठ","ड्ड","ड्ढ","ड","ढ","ण्","ण",  
    "त्","त","थ्","थ","द्ध","द","ध्","ध","न्","न",  
    "प्","प","फ्","फ","ब्","ब","भ्","भ","म्","म",
    "य्","य","र","ल्","ल","ळ","व्","व", 
    "श्", "श",  "ष्", "ष",  "स्",   "स",   "ह",     
    "ऑ","ॉ","ो","ौ","ा","ी","ु","ू","ृ","े","ै",
    "ं","ँ","ः","ॅ","ऽ","् ","्","़","/"
  ];

  var U2K_TO = [
    "^","*","Þ","ß","¼","½","¿","À","¾","A","\\","&","&","Œ","]","-","~ ", 
    "å","ƒ","„","…","†","‡","ˆ","‰","Š","‹","Û","$","(","&",
    "¶+","d+","[k+","x+","T+","t+","M+","<+","Q+",";+","j+","u+",
    "Ù","Ùk","ä","–","—",       
    "Üo","à","á","â","ã","ºz","º","í","{","{k","«","=","K", 
    "Nî","Vî","Bî","Mî","<î","|","}",
    "J","Vª","Mª","<ªª","Nª","Ø","Ý","æ","ç","xz","#",":",
    "z",
    "vks","vkS","vk","v","bZ","b","m","Å",",s",",","_",
    "D","d","ô","[","[k","X","x","?","?k","³", 
    "pkS","P","p","N","T","t","÷",">","¥",
    "ê","ë","V","B","ì","ï","M","<",".",".k",   
    "R","r","F","Fk",")","n","è","èk","U","u",   
    "I","i","¶","Q","C","c","H","Hk","E","e",
    "¸",";","j","Y","y","G","O","o",
    "'","'k","\"","\"k","L","l","g",      
    "v‚","‚","ks","kS","k","h","q","w","`","s","S",
    "a","¡","%","W","·","~ ","~","+","@"
  ];

  function reverseReplaceSymbols(str) {
    var s = str;
    if (s === "") return s;

    // two-byte nukta varNas -> one-byte
    s = s.split("त्र्य").join("«य");
    s = s.split("श्र्य").join("Ü‍‍zय");
    s = replaceFirst(s, "क़", "क़");
    s = replaceFirst(s, "ख़‌", "ख़");
    s = replaceFirst(s, "ग़", "ग़");
    s = replaceFirst(s, "ज़", "ज़");
    s = replaceFirst(s, "ड़", "ड़");
    s = replaceFirst(s, "ढ़", "ढ़");
    s = replaceFirst(s, "ऩ", "ऩ");
    s = replaceFirst(s, "फ़", "फ़");
    s = replaceFirst(s, "य़", "य़");
    s = replaceFirst(s, "ऱ", "ऱ");

    // Move ि before its consonant (as "f").
    var p = s.indexOf("ि");
    while (p !== -1) {
      var left = s.charAt(p - 1);
      if (left === "") break;
      s = replaceFirst(s, left + "ि", "f" + left);
      p = p - 1;
      while (s.charAt(p - 1) === "्" && p !== 0) {
        var str = s.charAt(p - 2) + "्";
        s = replaceFirst(s, str + "f", "f" + str);
        p = p - 2;
      }
      p = s.indexOf("ि", p + 1);
    }

    // Move "र्" (reph) after its cluster as "Z".
    var matras = "ािीुूृेैोौं:ँॅ";
    s = s + "  ";
    var rp = s.indexOf("र्");
    while (rp > 0) {
      var zpos = rp + 2;
      var ch = s.charAt(zpos);
      while (zpos < s.length && matras.indexOf(ch) !== -1) {
        zpos++;
        ch = s.charAt(zpos);
      }
      var right = zpos + 1;
      if (right > 0) {
        var rch = s.charAt(right);
        while (rch === "्") {
          zpos = right + 1;
          ch = s.charAt(zpos);
          right = zpos + 1;
          rch = s.charAt(right);
        }
      }
      var part = s.substr(rp + 2, (zpos - rp) - 1);
      s = replaceFirst(s, "र्" + part, part + "Z");
      rp = s.indexOf("र्");
    }
    s = s.substr(0, s.length - 2);

    s = applyTable(s, U2K_FROM, U2K_TO);

    s = s.split("Zksa").join("ksZa");
    s = s.split("~ Z").join("Z~");
    s = s.split("Zk").join("kZ");
    s = s.split("Zh").join("Ê");
    return s;
  }

  function unicodeToKrutidev(text) {
    var src = String(text == null ? "" : text);
    if (!src) return "";
    var MAX = 6000, out = "", i = 0;
    if (src.length <= MAX) return reverseReplaceSymbols(src);
    while (i < src.length) {
      var end = Math.min(src.length, i + MAX);
      if (end < src.length) {
        var sp = src.lastIndexOf(" ", end);
        if (sp > i) end = sp;
      }
      out += reverseReplaceSymbols(src.slice(i, end));
      i = end;
    }
    return out;
  }

  var api = {
    krutidevToUnicode: krutidevToUnicode,
    unicodeToKrutidev: unicodeToKrutidev,
    _tables: { K2U_FROM: K2U_FROM, K2U_TO: K2U_TO, U2K_FROM: U2K_FROM, U2K_TO: U2K_TO }
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.StonicFontConverter = api;
})(typeof window !== 'undefined' ? window : globalThis);
