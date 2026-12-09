/**
 * WPS 表格 -> Microsoft Office Excel 无损兼容转换引擎 (纯前端 JS 版)
 * - 将 WPS 独有的 =DISPIMG("ID_...", 1) 嵌入单元格图片无损转为 Excel 标准浮动图片
 * - 保持原图纵横比居中贴合单元格，并设为「随单元格改变位置和大小」
 * - 自动清理导致 Excel 拒绝打开的 Excel 4.0 宏名称定义（EVALUATE / GET.CELL 等）
 * - 100% 在本地浏览器内存处理，文件不上传任何服务器
 */
(function (root) {
  "use strict";

  const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
  const NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types";
  const NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
  const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const NS_ETC = "http://www.wps.cn/officeDocument/2017/etCustomData";

  const REL_TYPE_DRAWING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";
  const REL_TYPE_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
  const REL_TYPE_WPS_CELLIMAGE = "http://www.wps.cn/officeDocument/2020/cellImage";
  const CT_WORKBOOK_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
  const CT_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml";

  const EMU_PER_PX = 9525;
  const EMU_PER_PT = 12700;

  const XLM4_PATTERN = /\b(EVALUATE|GET\.CELL|GET\.WORKBOOK|GET\.DOCUMENT|GET\.FORMULA|GET\.NAME|FILES|EXEC|CALL|REGISTER)\s*\(/i;
  const DISPIMG_PATTERN = /DISPIMG\s*\(\s*"([^"]+)"/i;
  const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

  function colLettersToIdx(colStr) {
    let idx = 0;
    const s = colStr.toUpperCase();
    for (let i = 0; i < s.length; i++) {
      idx = idx * 26 + (s.charCodeAt(i) - 64);
    }
    return idx - 1;
  }

  function parseCellRef(ref) {
    const m = /^([A-Za-z]+)(\d+)$/.exec(ref || "");
    if (!m) throw new Error("无效单元格坐标: " + ref);
    return [colLettersToIdx(m[1]), parseInt(m[2], 10) - 1];
  }

  function parseRangeRef(ref) {
    if (ref.includes(":")) {
      const [a, b] = ref.split(":");
      const [c1, r1] = parseCellRef(a);
      const [c2, r2] = parseCellRef(b);
      return [c1, r1, c2, r2];
    }
    const [c, r] = parseCellRef(ref);
    return [c, r, c, r];
  }

  function colWidthToEmu(widthChars) {
    const px = Math.max(12.0, widthChars * 7.2 + 4.0);
    return Math.round(px * EMU_PER_PX);
  }

  function rowHeightToEmu(heightPt) {
    return Math.round(Math.max(10.0, heightPt) * EMU_PER_PT);
  }

  /**
   * 纯二进制头解析图片宽高 (PNG / JPEG / GIF / BMP / WebP)，不依赖外部库
   */
  function getImageDimensionsFromBytes(u8) {
    if (!u8 || u8.length < 24) return [100, 100];

    // PNG: 89 50 4E 47 0D 0A 1A 0A, IHDR width@16, height@20 (big-endian)
    if (u8[0] === 0x89 && u8[1] === 0x50 && u8[2] === 0x4e && u8[3] === 0x47) {
      const w = ((u8[16] << 24) | (u8[17] << 16) | (u8[18] << 8) | u8[19]) >>> 0;
      const h = ((u8[20] << 24) | (u8[21] << 16) | (u8[22] << 8) | u8[23]) >>> 0;
      if (w > 0 && h > 0) return [w, h];
    }

    // GIF: GIF87a / GIF89a, width@6, height@8 (little-endian)
    if (u8[0] === 0x47 && u8[1] === 0x49 && u8[2] === 0x46) {
      const w = u8[6] | (u8[7] << 8);
      const h = u8[8] | (u8[9] << 8);
      if (w > 0 && h > 0) return [w, h];
    }

    // BMP: 42 4D, width@18, height@22 (little-endian signed int32)
    if (u8[0] === 0x42 && u8[1] === 0x4d && u8.length >= 26) {
      const w = Math.abs(u8[18] | (u8[19] << 8) | (u8[20] << 16) | (u8[21] << 24));
      const h = Math.abs(u8[22] | (u8[23] << 8) | (u8[24] << 16) | (u8[25] << 24));
      if (w > 0 && h > 0) return [w, h];
    }

    // JPEG: FF D8
    if (u8[0] === 0xff && u8[1] === 0xd8) {
      let offset = 2;
      while (offset + 8 < u8.length) {
        if (u8[offset] !== 0xff) {
          offset++;
          continue;
        }
        while (offset < u8.length && u8[offset] === 0xff) offset++;
        if (offset >= u8.length) break;
        const marker = u8[offset++];
        if (marker === 0xd9 || marker === 0xda) break;
        if (marker >= 0xd0 && marker <= 0xd7) continue;
        if (offset + 2 > u8.length) break;
        const segLen = (u8[offset] << 8) | u8[offset + 1];
        if (
          (marker >= 0xc0 && marker <= 0xc3) ||
          (marker >= 0xc5 && marker <= 0xc7) ||
          (marker >= 0xc9 && marker <= 0xcb) ||
          (marker >= 0xcd && marker <= 0xcf)
        ) {
          if (offset + 7 <= u8.length) {
            const h = (u8[offset + 3] << 8) | u8[offset + 4];
            const w = (u8[offset + 5] << 8) | u8[offset + 6];
            if (w > 0 && h > 0) return [w, h];
          }
          break;
        }
        if (segLen < 2) break;
        offset += segLen;
      }
    }

    // WebP: RIFF....WEBP
    if (
      u8[0] === 0x52 && u8[1] === 0x49 && u8[2] === 0x46 && u8[3] === 0x46 &&
      u8[8] === 0x57 && u8[9] === 0x45 && u8[10] === 0x42 && u8[11] === 0x50
    ) {
      const chunk = String.fromCharCode(u8[12], u8[13], u8[14], u8[15]);
      if (chunk === "VP8X" && u8.length >= 30) {
        const w = 1 + (u8[24] | (u8[25] << 8) | (u8[26] << 16));
        const h = 1 + (u8[27] | (u8[28] << 8) | (u8[29] << 16));
        if (w > 0 && h > 0) return [w, h];
      } else if (chunk === "VP8 " && u8.length >= 30) {
        const w = (u8[26] | (u8[27] << 8)) & 0x3fff;
        const h = (u8[28] | (u8[29] << 8)) & 0x3fff;
        if (w > 0 && h > 0) return [w, h];
      } else if (chunk === "VP8L" && u8.length >= 25) {
        const bits = u8[21] | (u8[22] << 8) | (u8[23] << 16) | (u8[24] << 24);
        const w = (bits & 0x3fff) + 1;
        const h = ((bits >> 14) & 0x3fff) + 1;
        if (w > 0 && h > 0) return [w, h];
      }
    }

    return [100, 100];
  }

  function parseXml(xmlText, DOMParserImpl) {
    const parser = new DOMParserImpl();
    return parser.parseFromString(xmlText, "application/xml");
  }

  function serializeXml(doc, XMLSerializerImpl) {
    const serializer = new XMLSerializerImpl();
    let str = serializer.serializeToString(doc);
    if (!str.startsWith("<?xml")) {
      str = XML_DECL + str;
    }
    return str;
  }

  function nextRid(relsDoc) {
    let maxNum = 0;
    const rels = relsDoc.getElementsByTagNameNS(NS_PKG_REL, "Relationship");
    for (let i = 0; i < rels.length; i++) {
      const m = /^rId(\d+)$/.exec(rels[i].getAttribute("Id") || "");
      if (m) maxNum = Math.max(maxNum, parseInt(m[1], 10));
    }
    return "rId" + (maxNum + 1);
  }

  function nextPicId(drawingDoc) {
    let maxId = 1;
    const cnvs = drawingDoc.getElementsByTagNameNS(NS_XDR, "cNvPr");
    for (let i = 0; i < cnvs.length; i++) {
      const id = parseInt(cnvs[i].getAttribute("id") || "0", 10);
      if (!Number.isNaN(id)) maxId = Math.max(maxId, id);
    }
    return maxId + 1;
  }

  function locateOffset(offset, startIdx, endIdx, sizesMap, defaultSz) {
    let acc = 0;
    for (let idx = startIdx; idx <= endIdx; idx++) {
      const sz = sizesMap.has(idx) ? sizesMap.get(idx) : defaultSz;
      if (offset <= acc + sz || idx === endIdx) {
        return [idx, Math.max(0, Math.min(offset - acc, sz))];
      }
      acc += sz;
    }
    return [endIdx, 0];
  }

  function buildTwoCellAnchor(
    drawingDoc,
    c1, r1, c2, r2,
    colWidthsEmu, rowHeightsEmu,
    defaultColEmu, defaultRowEmu,
    imgW, imgH,
    picId, picName, rid
  ) {
    let totalW = 0;
    for (let c = c1; c <= c2; c++) {
      totalW += colWidthsEmu.has(c) ? colWidthsEmu.get(c) : defaultColEmu;
    }
    let totalH = 0;
    for (let r = r1; r <= r2; r++) {
      totalH += rowHeightsEmu.has(r) ? rowHeightsEmu.get(r) : defaultRowEmu;
    }

    const padX = Math.max(EMU_PER_PX * 2, Math.floor(totalW * 0.04));
    const padY = Math.max(EMU_PER_PX * 2, Math.floor(totalH * 0.04));
    const availW = Math.max(EMU_PER_PX * 4, totalW - 2 * padX);
    const availH = Math.max(EMU_PER_PX * 4, totalH - 2 * padY);

    const scale = Math.min(availW / Math.max(1, imgW), availH / Math.max(1, imgH));
    const fitW = Math.round(imgW * scale);
    const fitH = Math.round(imgH * scale);

    const startX = Math.floor((totalW - fitW) / 2);
    const startY = Math.floor((totalH - fitH) / 2);
    const endX = startX + fitW;
    const endY = startY + fitH;

    const [fromCol, fromColOff] = locateOffset(startX, c1, c2, colWidthsEmu, defaultColEmu);
    const [toCol, toColOff] = locateOffset(endX, c1, c2, colWidthsEmu, defaultColEmu);
    const [fromRow, fromRowOff] = locateOffset(startY, r1, r2, rowHeightsEmu, defaultRowEmu);
    const [toRow, toRowOff] = locateOffset(endY, r1, r2, rowHeightsEmu, defaultRowEmu);

    const xdrEl = (name) => drawingDoc.createElementNS(NS_XDR, "xdr:" + name);
    const aEl = (name) => drawingDoc.createElementNS(NS_A, "a:" + name);

    const anchor = xdrEl("twoCellAnchor");

    const elFrom = xdrEl("from");
    const fc = xdrEl("col"); fc.textContent = String(fromCol);
    const fco = xdrEl("colOff"); fco.textContent = String(fromColOff);
    const fr = xdrEl("row"); fr.textContent = String(fromRow);
    const fro = xdrEl("rowOff"); fro.textContent = String(fromRowOff);
    elFrom.appendChild(fc); elFrom.appendChild(fco); elFrom.appendChild(fr); elFrom.appendChild(fro);
    anchor.appendChild(elFrom);

    const elTo = xdrEl("to");
    const tc = xdrEl("col"); tc.textContent = String(toCol);
    const tco = xdrEl("colOff"); tco.textContent = String(toColOff);
    const tr = xdrEl("row"); tr.textContent = String(toRow);
    const tro = xdrEl("rowOff"); tro.textContent = String(toRowOff);
    elTo.appendChild(tc); elTo.appendChild(tco); elTo.appendChild(tr); elTo.appendChild(tro);
    anchor.appendChild(elTo);

    const pic = xdrEl("pic");
    const nvPicPr = xdrEl("nvPicPr");
    const cNvPr = xdrEl("cNvPr");
    cNvPr.setAttribute("id", String(picId));
    cNvPr.setAttribute("name", picName);
    nvPicPr.appendChild(cNvPr);

    const cNvPicPr = xdrEl("cNvPicPr");
    const picLocks = aEl("picLocks");
    picLocks.setAttribute("noChangeAspect", "1");
    cNvPicPr.appendChild(picLocks);
    nvPicPr.appendChild(cNvPicPr);
    pic.appendChild(nvPicPr);

    const blipFill = xdrEl("blipFill");
    const blip = aEl("blip");
    blip.setAttributeNS(NS_REL, "r:embed", rid);
    blipFill.appendChild(blip);
    const stretch = aEl("stretch");
    stretch.appendChild(aEl("fillRect"));
    blipFill.appendChild(stretch);
    pic.appendChild(blipFill);

    const spPr = xdrEl("spPr");
    const xfrm = aEl("xfrm");
    const off = aEl("off");
    off.setAttribute("x", "0");
    off.setAttribute("y", "0");
    const ext = aEl("ext");
    ext.setAttribute("cx", String(fitW));
    ext.setAttribute("cy", String(fitH));
    xfrm.appendChild(off);
    xfrm.appendChild(ext);
    spPr.appendChild(xfrm);

    const prstGeom = aEl("prstGeom");
    prstGeom.setAttribute("prst", "rect");
    prstGeom.appendChild(aEl("avLst"));
    spPr.appendChild(prstGeom);
    pic.appendChild(spPr);

    anchor.appendChild(pic);
    anchor.appendChild(xdrEl("clientData"));
    return anchor;
  }

  /**
   * 转换单个 WPS xlsx/xlsm ArrayBuffer 为标准 Excel 兼容版 Uint8Array
   */
  async function convertWpsWorkbook(arrayBuffer, options) {
    const opts = options || {};
    const JSZipLib = opts.JSZip || root.JSZip;
    const DOMParserImpl = opts.DOMParser || root.DOMParser;
    const XMLSerializerImpl = opts.XMLSerializer || root.XMLSerializer;

    if (!JSZipLib) throw new Error("JSZip 未加载");

    const zip = await JSZipLib.loadAsync(arrayBuffer);
    const stats = {
      convertedImages: 0,
      sheetsProcessed: 0,
      removedMacroNames: [],
    };

    // 1. 解析 xl/cellimages.xml & xl/_rels/cellimages.xml.rels
    const idToMedia = new Map();
    const ciFile = zip.file("xl/cellimages.xml");
    const ciRelsFile = zip.file("xl/_rels/cellimages.xml.rels");
    if (ciFile && ciRelsFile) {
      const ciRelsDoc = parseXml(await ciRelsFile.async("string"), DOMParserImpl);
      const ridToTarget = new Map();
      const rels = ciRelsDoc.getElementsByTagNameNS(NS_PKG_REL, "Relationship");
      for (let i = 0; i < rels.length; i++) {
        const rid = rels[i].getAttribute("Id");
        const target = rels[i].getAttribute("Target") || "";
        let fullTarget;
        if (target.startsWith("/")) fullTarget = target.slice(1);
        else if (target.startsWith("../")) fullTarget = target.slice(3);
        else fullTarget = "xl/" + target;
        ridToTarget.set(rid, fullTarget);
      }

      const ciDoc = parseXml(await ciFile.async("string"), DOMParserImpl);
      const cellImages = ciDoc.getElementsByTagNameNS(NS_ETC, "cellImage");
      for (let i = 0; i < cellImages.length; i++) {
        const cnv = cellImages[i].getElementsByTagNameNS(NS_XDR, "cNvPr")[0];
        const blip = cellImages[i].getElementsByTagNameNS(NS_A, "blip")[0];
        if (!cnv || !blip) continue;
        const name = cnv.getAttribute("name");
        const embed = blip.getAttributeNS(NS_REL, "embed") || blip.getAttribute("r:embed");
        if (name && embed && ridToTarget.has(embed)) {
          idToMedia.set(name, ridToTarget.get(embed));
        }
      }
    }

    // 预读取所有被引用图片的原始尺寸
    const mediaSizes = new Map();
    const uniqueMedia = new Set(idToMedia.values());
    for (const mPath of uniqueMedia) {
      const mf = zip.file(mPath);
      if (mf) {
        const bytes = await mf.async("uint8array");
        mediaSizes.set(mPath, getImageDimensionsFromBytes(bytes));
      }
    }

    // 2. 清理 xl/workbook.xml 中的 Excel 4.0 宏定义名称
    const wbFile = zip.file("xl/workbook.xml");
    if (wbFile) {
      const wbDoc = parseXml(await wbFile.async("string"), DOMParserImpl);
      const dnContainer = wbDoc.getElementsByTagNameNS(NS_MAIN, "definedNames")[0];
      if (dnContainer) {
        const dns = Array.from(dnContainer.getElementsByTagNameNS(NS_MAIN, "definedName"));
        for (const dn of dns) {
          const text = dn.textContent || "";
          if (XLM4_PATTERN.test(text)) {
            stats.removedMacroNames.push((dn.getAttribute("name") || "") + "=" + text);
            dnContainer.removeChild(dn);
          }
        }
        if (dnContainer.getElementsByTagNameNS(NS_MAIN, "definedName").length === 0) {
          dnContainer.parentNode.removeChild(dnContainer);
        }
      }
      zip.file("xl/workbook.xml", serializeXml(wbDoc, XMLSerializerImpl));
    }

    // 3. 清理 xl/_rels/workbook.xml.rels 中的 WPS cellImage 和 vbaProject 引用
    const wbRelsFile = zip.file("xl/_rels/workbook.xml.rels");
    if (wbRelsFile) {
      const wbRelsDoc = parseXml(await wbRelsFile.async("string"), DOMParserImpl);
      const rels = Array.from(wbRelsDoc.getElementsByTagNameNS(NS_PKG_REL, "Relationship"));
      for (const rel of rels) {
        const rtype = rel.getAttribute("Type") || "";
        if (rtype === REL_TYPE_WPS_CELLIMAGE || rtype.includes("vbaProject")) {
          rel.parentNode.removeChild(rel);
        }
      }
      zip.file("xl/_rels/workbook.xml.rels", serializeXml(wbRelsDoc, XMLSerializerImpl));
    }

    // 4. 统计已有 drawing 编号
    let nextDrawingNum = 1;
    zip.forEach((relPath) => {
      const m = /^xl\/drawings\/drawing(\d+)\.xml$/.exec(relPath);
      if (m) nextDrawingNum = Math.max(nextDrawingNum, parseInt(m[1], 10) + 1);
    });

    const ctFile = zip.file("[Content_Types].xml");
    const ctDoc = parseXml(await ctFile.async("string"), DOMParserImpl);

    // 5. 遍历所有 worksheet，将 DISPIMG 转为标准 twoCellAnchor
    const sheetPaths = [];
    zip.forEach((relPath, entry) => {
      if (!entry.dir && /^xl\/worksheets\/sheet\d+\.xml$/.test(relPath)) {
        sheetPaths.push(relPath);
      }
    });
    sheetPaths.sort();

    for (const sheetPath of sheetPaths) {
      const sheetDoc = parseXml(await zip.file(sheetPath).async("string"), DOMParserImpl);

      // 默认行高列宽
      const sf = sheetDoc.getElementsByTagNameNS(NS_MAIN, "sheetFormatPr")[0];
      const defaultColChars = sf && sf.getAttribute("defaultColWidth") ? parseFloat(sf.getAttribute("defaultColWidth")) : 8.5;
      const defaultRowPt = sf && sf.getAttribute("defaultRowHeight") ? parseFloat(sf.getAttribute("defaultRowHeight")) : 15.0;
      const defaultColEmu = colWidthToEmu(defaultColChars);
      const defaultRowEmu = rowHeightToEmu(defaultRowPt);

      // 自定义列宽
      const colWidthsEmu = new Map();
      const cols = sheetDoc.getElementsByTagNameNS(NS_MAIN, "col");
      for (let i = 0; i < cols.length; i++) {
        const cmin = parseInt(cols[i].getAttribute("min") || "1", 10) - 1;
        const cmax = parseInt(cols[i].getAttribute("max") || "1", 10) - 1;
        const w = parseFloat(cols[i].getAttribute("width") || String(defaultColChars));
        const wEmu = colWidthToEmu(w);
        for (let c = cmin; c <= Math.min(cmax, 16383); c++) {
          colWidthsEmu.set(c, wEmu);
        }
      }

      // 自定义行高
      const rowHeightsEmu = new Map();
      const rows = sheetDoc.getElementsByTagNameNS(NS_MAIN, "row");
      for (let i = 0; i < rows.length; i++) {
        const rIdx = parseInt(rows[i].getAttribute("r") || "1", 10) - 1;
        const ht = rows[i].getAttribute("ht");
        if (ht !== null && ht !== "") {
          rowHeightsEmu.set(rIdx, rowHeightToEmu(parseFloat(ht)));
        }
      }

      // 合并单元格映射
      const mergeMap = new Map();
      const merges = sheetDoc.getElementsByTagNameNS(NS_MAIN, "mergeCell");
      for (let i = 0; i < merges.length; i++) {
        const ref = merges[i].getAttribute("ref");
        if (ref) {
          const [c1, r1, c2, r2] = parseRangeRef(ref);
          mergeMap.set(c1 + "," + r1, [c1, r1, c2, r2]);
        }
      }

      // 查找 DISPIMG 单元格
      const dispimgCells = [];
      const cells = sheetDoc.getElementsByTagNameNS(NS_MAIN, "c");
      for (let i = 0; i < cells.length; i++) {
        const cEl = cells[i];
        const fEl = cEl.getElementsByTagNameNS(NS_MAIN, "f")[0];
        const vEl = cEl.getElementsByTagNameNS(NS_MAIN, "v")[0];
        const formulaTxt = fEl && fEl.textContent ? fEl.textContent : "";
        const valTxt = vEl && vEl.textContent ? vEl.textContent : "";
        const m = DISPIMG_PATTERN.exec(formulaTxt) || DISPIMG_PATTERN.exec(valTxt);
        if (m && idToMedia.has(m[1])) {
          const [colIdx, rowIdx] = parseCellRef(cEl.getAttribute("r"));
          dispimgCells.push({ cEl, colIdx, rowIdx, imgId: m[1] });
        }
      }

      if (dispimgCells.length === 0) continue;
      stats.sheetsProcessed++;

      // 获取或新建 sheet rels
      const sheetFname = sheetPath.split("/").pop();
      const sheetRelsPath = "xl/worksheets/_rels/" + sheetFname + ".rels";
      let sheetRelsDoc;
      if (zip.file(sheetRelsPath)) {
        sheetRelsDoc = parseXml(await zip.file(sheetRelsPath).async("string"), DOMParserImpl);
      } else {
        sheetRelsDoc = parseXml(
          XML_DECL + `<Relationships xmlns="${NS_PKG_REL}"/>`,
          DOMParserImpl
        );
      }

      // 查找已有 drawing
      let drawingPath = null;
      const sRels = sheetRelsDoc.getElementsByTagNameNS(NS_PKG_REL, "Relationship");
      for (let i = 0; i < sRels.length; i++) {
        if (sRels[i].getAttribute("Type") === REL_TYPE_DRAWING) {
          const tgt = sRels[i].getAttribute("Target") || "";
          if (tgt.startsWith("../")) drawingPath = "xl/" + tgt.slice(3);
          else if (tgt.startsWith("/")) drawingPath = tgt.slice(1);
          else drawingPath = "xl/worksheets/" + tgt;
          break;
        }
      }

      let drawingDoc;
      if (!drawingPath || !zip.file(drawingPath)) {
        const drawingName = "drawing" + nextDrawingNum + ".xml";
        nextDrawingNum++;
        drawingPath = "xl/drawings/" + drawingName;
        const drawingRid = nextRid(sheetRelsDoc);

        const newRel = sheetRelsDoc.createElementNS(NS_PKG_REL, "Relationship");
        newRel.setAttribute("Id", drawingRid);
        newRel.setAttribute("Type", REL_TYPE_DRAWING);
        newRel.setAttribute("Target", "../drawings/" + drawingName);
        sheetRelsDoc.documentElement.appendChild(newRel);

        if (sheetDoc.getElementsByTagNameNS(NS_MAIN, "drawing").length === 0) {
          const drawingEl = sheetDoc.createElementNS(NS_MAIN, "drawing");
          drawingEl.setAttributeNS(NS_REL, "r:id", drawingRid);
          const extLst = sheetDoc.getElementsByTagNameNS(NS_MAIN, "extLst")[0];
          if (extLst) {
            sheetDoc.documentElement.insertBefore(drawingEl, extLst);
          } else {
            sheetDoc.documentElement.appendChild(drawingEl);
          }
        }

        drawingDoc = parseXml(
          XML_DECL + `<xdr:wsDr xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}" xmlns:r="${NS_REL}"/>`,
          DOMParserImpl
        );

        const ov = ctDoc.createElementNS(NS_CT, "Override");
        ov.setAttribute("PartName", "/" + drawingPath);
        ov.setAttribute("ContentType", CT_DRAWING);
        ctDoc.documentElement.appendChild(ov);
      } else {
        drawingDoc = parseXml(await zip.file(drawingPath).async("string"), DOMParserImpl);
      }

      const drawingFname = drawingPath.split("/").pop();
      const drawingRelsPath = "xl/drawings/_rels/" + drawingFname + ".rels";
      let drawingRelsDoc;
      if (zip.file(drawingRelsPath)) {
        drawingRelsDoc = parseXml(await zip.file(drawingRelsPath).async("string"), DOMParserImpl);
      } else {
        drawingRelsDoc = parseXml(
          XML_DECL + `<Relationships xmlns="${NS_PKG_REL}"/>`,
          DOMParserImpl
        );
      }

      // 复用已有图片关系
      const targetToRid = new Map();
      const dRels = drawingRelsDoc.getElementsByTagNameNS(NS_PKG_REL, "Relationship");
      for (let i = 0; i < dRels.length; i++) {
        if (dRels[i].getAttribute("Type") === REL_TYPE_IMAGE) {
          targetToRid.set(dRels[i].getAttribute("Target") || "", dRels[i].getAttribute("Id") || "");
        }
      }

      let picId = nextPicId(drawingDoc);

      for (const item of dispimgCells) {
        const mediaPath = idToMedia.get(item.imgId);
        const relTarget = mediaPath.startsWith("xl/") ? "../" + mediaPath.slice(3) : mediaPath;

        let imgRid;
        if (targetToRid.has(relTarget)) {
          imgRid = targetToRid.get(relTarget);
        } else {
          imgRid = nextRid(drawingRelsDoc);
          const relEl = drawingRelsDoc.createElementNS(NS_PKG_REL, "Relationship");
          relEl.setAttribute("Id", imgRid);
          relEl.setAttribute("Type", REL_TYPE_IMAGE);
          relEl.setAttribute("Target", relTarget);
          drawingRelsDoc.documentElement.appendChild(relEl);
          targetToRid.set(relTarget, imgRid);
        }

        const mergeKey = item.colIdx + "," + item.rowIdx;
        const [c1, r1, c2, r2] = mergeMap.has(mergeKey)
          ? mergeMap.get(mergeKey)
          : [item.colIdx, item.rowIdx, item.colIdx, item.rowIdx];
        const [imgW, imgH] = mediaSizes.has(mediaPath) ? mediaSizes.get(mediaPath) : [100, 100];

        const anchor = buildTwoCellAnchor(
          drawingDoc,
          c1, r1, c2, r2,
          colWidthsEmu, rowHeightsEmu,
          defaultColEmu, defaultRowEmu,
          imgW, imgH,
          picId, "Picture " + picId, imgRid
        );
        drawingDoc.documentElement.appendChild(anchor);
        picId++;

        // 清除单元格中的 DISPIMG 公式和缓存值，保留样式 s 与坐标 r
        while (item.cEl.firstChild) {
          item.cEl.removeChild(item.cEl.firstChild);
        }
        item.cEl.removeAttribute("t");
        item.cEl.removeAttribute("cm");

        stats.convertedImages++;
      }

      zip.file(sheetPath, serializeXml(sheetDoc, XMLSerializerImpl));
      zip.file(sheetRelsPath, serializeXml(sheetRelsDoc, XMLSerializerImpl));
      zip.file(drawingPath, serializeXml(drawingDoc, XMLSerializerImpl));
      zip.file(drawingRelsPath, serializeXml(drawingRelsDoc, XMLSerializerImpl));
    }

    // 6. 移除 WPS 私有 cellimages 部件及残留 vbaProject.bin
    zip.remove("xl/cellimages.xml");
    zip.remove("xl/_rels/cellimages.xml.rels");
    zip.remove("xl/vbaProject.bin");

    // 7. 更新 [Content_Types].xml
    const overrides = Array.from(ctDoc.getElementsByTagNameNS(NS_CT, "Override"));
    for (const ov of overrides) {
      const pname = ov.getAttribute("PartName") || "";
      if (pname === "/xl/cellimages.xml" || pname === "/xl/vbaProject.bin") {
        ov.parentNode.removeChild(ov);
      } else if (pname === "/xl/workbook.xml") {
        ov.setAttribute("ContentType", CT_WORKBOOK_XLSX);
      }
    }
    zip.file("[Content_Types].xml", serializeXml(ctDoc, XMLSerializerImpl));

    const outputBytes = await zip.generateAsync({
      type: "uint8array",
      compression: "DEFLATE",
      compressionOptions: { level: 6 },
    });

    return { bytes: outputBytes, stats };
  }

  const api = { convertWpsWorkbook, getImageDimensionsFromBytes };
  if (typeof module !== "undefined" && module.exports) {
    module.exports = api;
  } else {
    root.WpsExcelConverter = api;
  }
})(typeof globalThis !== "undefined" ? globalThis : window);
