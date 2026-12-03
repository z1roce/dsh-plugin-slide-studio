/**
 * ooxml-postprocess.mjs
 * 100% 纯 Node.js + Chromium 原生 XML DOM 实现的微软原厂级 OOXML 空间镜头转场与排版后处理器（零 Python 依赖）：
 * 1. 东亚 CJK 避头尾排版 (eaLnBrk="1", hangingPunct="1", zh-CN 语言标记)
 * 2. 超链接去下划线美化 (u="none", ahyp:hlinkClr="tx")
 * 3. 画布外群组摄像机平滑 (Off-Canvas <p:grpSp> Camera Rig Morph)：
 *    bento-assemble / parallax-slide / stagger-rise 零遮挡、零空白帧丝滑切换
 * 4. 原生图表动态展开时间轴 (<p:timing> wheel(1) 360° 轮盘 / wipe 擦除)
 * 5. 全页 cNvPr/@id 唯一重排，根除 PptxGenJS 表格 ID 撞号隐患
 */

import fs from 'node:fs/promises';
import { JSZip } from './browser-runtime.mjs';
import { prepareOptical } from './optical-ooxml.mjs';

export async function runPureNodeOoxmlPostprocess(pptxPath, manifestObj, page) {
  const slideConfigs = manifestObj?.slides || [];
  if (!slideConfigs.length) return;

  const rawBuf = await fs.readFile(pptxPath);
  const zip = await JSZip.loadAsync(rawBuf);
  const optical = await prepareOptical(zip, slideConfigs, page);
  const contentTypes = await zip.file('[Content_Types].xml').async('string');

  const slideXmlMap = {};
  const relsXmlMap = {};
  for (let i = 0; i < slideConfigs.length; i += 1) {
    const spart = `ppt/slides/slide${i + 1}.xml`;
    const rpart = `ppt/slides/_rels/slide${i + 1}.xml.rels`;
    if (zip.file(spart)) {
      slideXmlMap[i] = await zip.file(spart).async('string');
      relsXmlMap[i] = zip.file(rpart)
        ? await zip.file(rpart).async('string')
        : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>';
    }
  }

  const updated = await page.evaluate(
    ({ slidesIn, relsIn, configs, optical, contentTypes }) => {
      const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
      const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
      const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
      const NS_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
      const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
      const NS_P14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
      const NS_P159 = 'http://schemas.microsoft.com/office/powerpoint/2015/09/main';
      const NS_AHYP = 'http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor';
      const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
      const REL_IMAGE_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

      const parser = new DOMParser();
      const serializer = new XMLSerializer();
      const contentDoc = parser.parseFromString(contentTypes, 'application/xml');
      const contentRoot = contentDoc.documentElement;
      for (const [ext, mime] of Object.entries(optical.types)) {
        const existing = Array.from(contentRoot.children).find(el =>
          el.localName === 'Default' && el.getAttribute('Extension')?.toLowerCase() === ext);
        if (existing) {
          if (existing.getAttribute('ContentType') !== mime) existing.setAttribute('ContentType', mime);
          continue;
        }
        const el = contentDoc.createElementNS(contentRoot.namespaceURI, 'Default');
        el.setAttribute('Extension', ext);
        el.setAttribute('ContentType', mime);
        contentRoot.appendChild(el);
      }

      const slideDocs = {};
      const relDocs = {};
      for (const k of Object.keys(slidesIn)) {
        slideDocs[k] = parser.parseFromString(slidesIn[k], 'application/xml');
        relDocs[k] = parser.parseFromString(relsIn[k], 'application/xml');
      }

      const directChild = (parent, ns, local) => {
        if (!parent) return null;
        for (const ch of Array.from(parent.children)) {
          if (ch.namespaceURI === ns && ch.localName === local) return ch;
        }
        return null;
      };

      const ensureRelForTarget = (relsRoot, relType, target) => {
        const rels = Array.from(relsRoot.children);
        for (const r of rels) {
          if (r.getAttribute('Type') === relType && r.getAttribute('Target') === target) {
            return r.getAttribute('Id');
          }
        }
        const used = new Set(rels.map((r) => r.getAttribute('Id')));
        let idx = 1;
        while (used.has(`rId${idx}`)) idx += 1;
        const newId = `rId${idx}`;
        const el = relsRoot.ownerDocument.createElementNS(NS_REL, 'Relationship');
        el.setAttribute('Id', newId);
        el.setAttribute('Type', relType);
        el.setAttribute('Target', target);
        relsRoot.appendChild(el);
        return newId;
      };

      const getRelTarget = (relsRoot, rid) => {
        for (const r of Array.from(relsRoot.children)) {
          if (r.getAttribute('Id') === rid) {
            return { target: r.getAttribute('Target'), type: r.getAttribute('Type') };
          }
        }
        return null;
      };

      const reassignUniqueIds = (doc) => {
        const objects = Array.from(doc.getElementsByTagNameNS(NS_P, 'cNvPr'));
        const reserved = new Set(objects.map(el => el.getAttribute('id')));
        const seen = new Set();
        let fresh = 1;
        for (const cnv of objects) {
          let id = cnv.getAttribute('id');
          if (!/^[1-9]\d*$/.test(id) || seen.has(id)) {
            while (reserved.has(String(fresh))) fresh++;
            id = String(fresh++);
            cnv.setAttribute('id', id);
          }
          seen.add(id);
        }
      };

      const sanitizeCjkAndHyperlinks = (doc, cleanNames) => {
        for (const p of Array.from(doc.getElementsByTagNameNS(NS_A, 'p'))) {
          const pprs = Array.from(p.children).filter((c) => c.namespaceURI === NS_A && c.localName === 'pPr');
          for (const dup of pprs.slice(1)) p.removeChild(dup);
          let ppr = pprs[0];
          if (!ppr) {
            ppr = doc.createElementNS(NS_A, 'a:pPr');
            p.insertBefore(ppr, p.firstChild);
          }
          ppr.setAttribute('eaLnBrk', '1');
          ppr.setAttribute('hangingPunct', '1');
        }

        const rprs = [
          ...Array.from(doc.getElementsByTagNameNS(NS_A, 'rPr')),
          ...Array.from(doc.getElementsByTagNameNS(NS_A, 'endParaRPr')),
        ];
        for (const rpr of rprs) {
          rpr.setAttribute('lang', 'zh-CN');
          rpr.setAttribute('altLang', 'en-US');
        }

        for (const sp of Array.from(doc.getElementsByTagNameNS(NS_P, 'sp'))) {
          const nvSpPr = directChild(sp, NS_P, 'nvSpPr');
          const cnv = directChild(nvSpPr, NS_P, 'cNvPr');
          if (!cnv) continue;
          const shouldClean = cleanNames.has(cnv.getAttribute('name') || '');
          for (const rpr of Array.from(sp.getElementsByTagNameNS(NS_A, 'rPr'))) {
            const hlink = directChild(rpr, NS_A, 'hlinkClick');
            if (hlink) {
              if (shouldClean) rpr.setAttribute('u', 'none');
              if (!directChild(hlink, NS_A, 'extLst')) {
                const extLst = doc.createElementNS(NS_A, 'a:extLst');
                const ext = doc.createElementNS(NS_A, 'a:ext');
                ext.setAttribute('uri', '{A12FA001-AC4F-418D-AE19-62706E023703}');
                const hclr = doc.createElementNS(NS_AHYP, 'ahyp:hlinkClr');
                hclr.setAttribute('val', 'tx');
                ext.appendChild(hclr);
                extLst.appendChild(ext);
                hlink.appendChild(extLst);
              }
            }
          }
        }
      };

      const getXfrmBounds = (shapeEl) => {
        const spPr = directChild(shapeEl, NS_P, 'spPr') || directChild(shapeEl, NS_P, 'grpSpPr');
        const xfrm = directChild(spPr, NS_A, 'xfrm');
        const off = directChild(xfrm, NS_A, 'off');
        const ext = directChild(xfrm, NS_A, 'ext');
        if (!off || !ext) return null;
        return [
          parseInt(off.getAttribute('x') || '0', 10),
          parseInt(off.getAttribute('y') || '0', 10),
          parseInt(ext.getAttribute('cx') || '0', 10),
          parseInt(ext.getAttribute('cy') || '0', 10),
        ];
      };

      const buildGroupShape = (doc, groupName, members) => {
        const valid = members.map(getXfrmBounds).filter((b) => b && b[2] > 0 && b[3] > 0);
        if (!valid.length) return null;
        const minX = Math.min(...valid.map((b) => b[0]));
        const minY = Math.min(...valid.map((b) => b[1]));
        const maxR = Math.max(...valid.map((b) => b[0] + b[2]));
        const maxB = Math.max(...valid.map((b) => b[1] + b[3]));
        const w = Math.max(1, maxR - minX);
        const h = Math.max(1, maxB - minY);

        const grp = doc.createElementNS(NS_P, 'p:grpSp');
        const nvGrp = doc.createElementNS(NS_P, 'p:nvGrpSpPr');
        const cnv = doc.createElementNS(NS_P, 'p:cNvPr');
        cnv.setAttribute('id', '0');
        cnv.setAttribute('name', groupName);
        nvGrp.appendChild(cnv);
        nvGrp.appendChild(doc.createElementNS(NS_P, 'p:cNvGrpSpPr'));
        nvGrp.appendChild(doc.createElementNS(NS_P, 'p:nvPr'));
        grp.appendChild(nvGrp);

        const grpPr = doc.createElementNS(NS_P, 'p:grpSpPr');
        const xfrm = doc.createElementNS(NS_A, 'a:xfrm');
        const mkBox = (tag, ax, ay, attr1, attr2) => {
          const e = doc.createElementNS(NS_A, `a:${tag}`);
          e.setAttribute(attr1, String(ax));
          e.setAttribute(attr2, String(ay));
          return e;
        };
        xfrm.appendChild(mkBox('off', minX, minY, 'x', 'y'));
        xfrm.appendChild(mkBox('ext', w, h, 'cx', 'cy'));
        xfrm.appendChild(mkBox('chOff', minX, minY, 'x', 'y'));
        xfrm.appendChild(mkBox('chExt', w, h, 'cx', 'cy'));
        grpPr.appendChild(xfrm);
        grp.appendChild(grpPr);
        return grp;
      };

      const cloneGroupOffCanvas = (dstDoc, grpEl, srcRelsRoot, dstRelsRoot, dxEmu, dyEmu, scale = 1.0) => {
        const ghost = dstDoc.importNode(grpEl, true);
        for (const cnv of ghost.getElementsByTagNameNS(NS_P, 'cNvPr')) cnv.setAttribute('id', '0');
        for (const tag of ['hlinkClick', 'hlinkHover']) {
          for (const hl of Array.from(ghost.getElementsByTagNameNS(NS_A, tag))) {
            hl.parentNode?.removeChild(hl);
          }
        }
        for (const blip of Array.from(ghost.getElementsByTagNameNS(NS_A, 'blip'))) {
          const oldRid = blip.getAttributeNS(NS_R, 'embed') || blip.getAttribute('r:embed');
          if (oldRid) {
            const info = getRelTarget(srcRelsRoot, oldRid);
            if (info?.target) {
              const newRid = ensureRelForTarget(dstRelsRoot, info.type || REL_IMAGE_TYPE, info.target);
              blip.setAttributeNS(NS_R, 'r:embed', newRid);
            }
          }
        }
        const grpPr = directChild(ghost, NS_P, 'grpSpPr');
        const xfrm = directChild(grpPr, NS_A, 'xfrm');
        const off = directChild(xfrm, NS_A, 'off');
        const ext = directChild(xfrm, NS_A, 'ext');
        if (off && ext) {
          const ox = parseInt(off.getAttribute('x') || '0', 10);
          const oy = parseInt(off.getAttribute('y') || '0', 10);
          const ow = parseInt(ext.getAttribute('cx') || '1', 10);
          const oh = parseInt(ext.getAttribute('cy') || '1', 10);
          off.setAttribute('x', String(ox + Math.round(dxEmu)));
          off.setAttribute('y', String(oy + Math.round(dyEmu)));
          ext.setAttribute('cx', String(Math.max(1, Math.round(ow * scale))));
          ext.setAttribute('cy', String(Math.max(1, Math.round(oh * scale))));
        }
        return ghost;
      };

      const collectShapeMap = (doc) => {
        reassignUniqueIds(doc);
        const map = Object.create(null);
        const cSld = directChild(doc.documentElement, NS_P, 'cSld');
        const spTree = directChild(cSld, NS_P, 'spTree');
        if (!spTree) return map;

        let tblIdx = 0;
        let chartIdx = 0;
        for (const child of Array.from(spTree.children)) {
          const local = child.localName;
          let kind = local;
          let cnv = null;
          if (local === 'sp') cnv = directChild(directChild(child, NS_P, 'nvSpPr'), NS_P, 'cNvPr');
          else if (local === 'pic') cnv = directChild(directChild(child, NS_P, 'nvPicPr'), NS_P, 'cNvPr');
          else if (local === 'grpSp') cnv = directChild(directChild(child, NS_P, 'nvGrpSpPr'), NS_P, 'cNvPr');
          else if (local === 'graphicFrame') {
            cnv = directChild(directChild(child, NS_P, 'nvGraphicFramePr'), NS_P, 'cNvPr');
            if (child.getElementsByTagNameNS(NS_A, 'tbl').length) kind = 'table';
            else if (child.getElementsByTagNameNS(NS_C, 'chart').length) kind = 'chart';
            else kind = 'graphic';
          } else continue;
          if (!cnv) continue;

          const spid = cnv.getAttribute('id');
          if (kind === 'table') map[`@table:${tblIdx++}`] = { spid, kind, cnv, el: child };
          else if (kind === 'chart') map[`@chart:${chartIdx++}`] = { spid, kind, cnv, el: child };
          const nm = cnv.getAttribute('name');
          if (nm) map[nm] = { spid, kind, cnv, el: child };
        }
        return map;
      };

      const parseXmlFrag = (targetDoc, xmlStr) => {
        const fragDoc = parser.parseFromString(xmlStr, 'application/xml');
        if (fragDoc.getElementsByTagName('parsererror').length) throw new Error('Invalid generated slide XML');
        return targetDoc.importNode(fragDoc.documentElement, true);
      };

      const buildTransitionEl = (doc, spec) => {
        const mode = spec?.type || 'none';
        if (!mode || mode === 'none') return null;
        const durMs = Math.round(Number(spec?.durationMs || 780));
        const spd = durMs <= 800 ? 'med' : 'slow';
        if (mode === 'morph') {
          return parseXmlFrag(
            doc,
            `<mc:AlternateContent xmlns:mc="${NS_MC}"><mc:Choice xmlns:p159="${NS_P159}" Requires="p159"><p:transition xmlns:p="${NS_P}" xmlns:p14="${NS_P14}" spd="${spd}" p14:dur="${durMs}"><p159:morph option="byObject"/></p:transition></mc:Choice><mc:Fallback><p:transition xmlns:p="${NS_P}" spd="${spd}"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>`
          );
        }
        if (mode === 'zoom') {
          return parseXmlFrag(
            doc,
            `<mc:AlternateContent xmlns:mc="${NS_MC}"><mc:Choice xmlns:p14="${NS_P14}" Requires="p14"><p:transition xmlns:p="${NS_P}" spd="${spd}" p14:dur="${durMs}"><p14:warp dir="in"/></p:transition></mc:Choice><mc:Fallback><p:transition xmlns:p="${NS_P}" spd="${spd}"><p:zoom dir="in"/></p:transition></mc:Fallback></mc:AlternateContent>`
          );
        }
        const dirAttr = spec?.dir || 'l';
        const inner = mode === 'push' ? `<p:push dir="${dirAttr}"/>` : mode === 'wipe' ? `<p:wipe dir="${dirAttr}"/>` : '<p:fade/>';
        return parseXmlFrag(
          doc,
          `<mc:AlternateContent xmlns:mc="${NS_MC}"><mc:Choice xmlns:p14="${NS_P14}" Requires="p14"><p:transition xmlns:p="${NS_P}" spd="${spd}" p14:dur="${durMs}">${inner}</p:transition></mc:Choice><mc:Fallback><p:transition xmlns:p="${NS_P}" spd="${spd}">${inner}</p:transition></mc:Fallback></mc:AlternateContent>`
        );
      };

      const buildTimingEl = (doc, resolvedAnims) => {
        if (!resolvedAnims.length) return null;
        let tnId = 1;
        const nextId = () => tnId++;
        const presetMap = {
          fade: ['10', '0', 'fade'],
          'float-up': ['42', '0', 'fade'],
          wheel: ['21', '1', 'wheel(1)'],
          'wipe-right': ['22', '8', 'wipe(left)'],
          'wipe-up': ['22', '1', 'wipe(up)'],
          'zoom-in': ['53', '16', 'fade'],
        };

        const makeParXml = (item, nodeType) => {
          let eff = item.effect;
          if (['chart', 'table', 'graphic', 'graphicFrame'].includes(item.kind) && eff === 'float-up') eff = 'fade';
          const [pid, psub, filter] = presetMap[eff] || presetMap.fade;
          const dur = Math.max(100, Math.round(item.dur));
          const dly = Math.max(0, Math.round(item.dly));
          const floatXml =
            eff === 'float-up'
              ? `<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="${nextId()}" dur="${dur}" fill="hold"/><p:tgtEl><p:spTgt spid="${item.spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="#ppt_y+0.032"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav></p:tavLst></p:anim>`
              : '';
          return `<p:par><p:cTn id="${nextId()}" presetID="${pid}" presetClass="entr" presetSubtype="${psub}" fill="hold" grpId="0" nodeType="${nodeType}"><p:stCondLst><p:cond delay="${dly}"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="${nextId()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="${item.spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set><p:animEffect transition="in" filter="${filter}"><p:cBhvr><p:cTn id="${nextId()}" dur="${dur}"/><p:tgtEl><p:spTgt spid="${item.spid}"/></p:tgtEl></p:cBhvr></p:animEffect>${floatXml}</p:childTnLst></p:cTn></p:par>`;
        };

        const rootId = nextId();
        const mainId = nextId();
        const autoItems = resolvedAnims.filter((x) => x.trig !== 'click');
        const clickItems = resolvedAnims.filter((x) => x.trig === 'click');

        let seqBody = '';
        if (autoItems.length) {
          const sId = nextId();
          const gId = nextId();
          const childrenXml = autoItems.map((it) => makeParXml(it, 'withEffect')).join('');
          seqBody += `<p:par><p:cTn id="${sId}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="${mainId}"/></p:cond></p:stCondLst><p:childTnLst><p:par><p:cTn id="${gId}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${childrenXml}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`;
        }
        for (const it of clickItems) {
          const sId = nextId();
          const gId = nextId();
          seqBody += `<p:par><p:cTn id="${sId}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${gId}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${makeParXml(it, 'clickEffect')}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`;
        }

        const seenBld = new Set();
        let bldXml = '';
        for (const it of resolvedAnims) {
          if (!['sp', 'chart'].includes(it.kind) || seenBld.has(it.spid)) continue;
          seenBld.add(it.spid);
          if (it.kind === 'chart') bldXml += `<p:bldGraphic spid="${it.spid}" grpId="0"><p:bldAsOne/></p:bldGraphic>`;
          else if (it.kind === 'sp') bldXml += `<p:bldP spid="${it.spid}" grpId="0" animBg="1"/>`;
        }
        const bldWrap = bldXml ? `<p:bldLst>${bldXml}</p:bldLst>` : '';

        return parseXmlFrag(
          doc,
          `<p:timing xmlns:p="${NS_P}"><p:tnLst><p:par><p:cTn id="${rootId}" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="${mainId}" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${seqBody}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>${bldWrap}</p:timing>`
        );
      };

      // 第一遍：CJK 避头尾、超链接美化、封装 <p:grpSp>
      const builtRigGroups = {};
      for (const key of Object.keys(slideDocs)) {
        const i = Number(key);
        const doc = slideDocs[i];
        const cfg = configs[i] || {};
        sanitizeCjkAndHyperlinks(doc, new Set(cfg.cleanHyperlinkObjects || []));
        const smap = collectShapeMap(doc);

        for (const [objName, morphName] of Object.entries(cfg.morphRenames || {})) {
          if (smap[objName]) smap[objName].cnv.setAttribute('name', morphName);
        }

        const cSld = directChild(doc.documentElement, NS_P, 'cSld');
        const spTree = directChild(cSld, NS_P, 'spTree');
        if (optical.fragments[i]) {
          const fragment = parseXmlFrag(doc, optical.fragments[i]);
          for (const blip of fragment.getElementsByTagNameNS(NS_A, 'blip')) {
            const target = blip.getAttributeNS(NS_R, 'embed');
            blip.setAttributeNS(NS_R, 'r:embed', ensureRelForTarget(relDocs[i].documentElement, REL_IMAGE_TYPE, target));
          }
          // The root group properties must precede every drawing, including optical backgrounds.
          const foreground = Array.from(spTree.children).find(el => !['nvGrpSpPr', 'grpSpPr'].includes(el.localName));
          for (const node of Array.from(fragment.children)) spTree.insertBefore(node, foreground || null);
        }
        builtRigGroups[i] = [];
        for (const rig of cfg.cameraRigGroups || []) {
          const memberEls = [];
          for (const mname of rig.memberObjectNames || []) {
            const hit = smap[mname];
            if (hit && (hit.kind === 'sp' || hit.kind === 'pic') && hit.el.parentNode === spTree) {
              memberEls.push(hit.el);
            }
          }
          if (memberEls.length >= 1) {
            const refNode = memberEls[0];
            const grpEl = buildGroupShape(doc, rig.groupName, memberEls);
            if (grpEl) {
              spTree.insertBefore(grpEl, refNode);
              for (const el of memberEls) grpEl.appendChild(el);
              builtRigGroups[i].push({ grpEl, rig });
            }
          }
        }
      }

      // 第二遍：在上一页 (i - 1) 画布外生成不可见预置起始分身
      for (const [key, rigList] of Object.entries(builtRigGroups)) {
        const i = Number(key);
        if (!slideDocs[i - 1] || !rigList.length) continue;
        const prevDoc = slideDocs[i - 1];
        const prevSpTree = directChild(directChild(prevDoc.documentElement, NS_P, 'cSld'), NS_P, 'spTree');
        if (!prevSpTree) continue;
        for (const { grpEl, rig } of rigList) {
          const ghost = cloneGroupOffCanvas(
            prevDoc,
            grpEl,
            relDocs[i].documentElement,
            relDocs[i - 1].documentElement,
            rig.dxEmu || 0,
            rig.dyEmu || 0,
            rig.scale ?? 0.94
          );
          prevSpTree.appendChild(ghost);
        }
      }

      // 第三遍：重排唯一 ID、注入 transition 与 timing、序列化回 XML 字符串
      const slidesOut = {};
      const relsOut = {};
      const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

      for (const key of Object.keys(slideDocs)) {
        const i = Number(key);
        const doc = slideDocs[i];
        const cfg = configs[i] || {};
        const smap = collectShapeMap(doc);

        const transition = cfg.transition ?? (cfg.optical && { type: 'morph', durationMs: cfg.optical.durationMs ?? 1050 });
        const transEl = buildTransitionEl(doc, transition);
        const resolvedAnims = [];
        for (const anim of cfg.animations || []) {
          const hit = anim.objectName && (smap[anim.objectName] || smap[cfg.morphRenames?.[anim.objectName]]);
          if (hit) {
            resolvedAnims.push({
              spid: hit.spid,
              kind: hit.kind,
              effect: anim.effect || 'fade',
              dly: anim.delayMs || 0,
              dur: anim.durationMs || 480,
              trig: anim.trigger || 'auto',
            });
          }
        }
        const timingEl = buildTimingEl(doc, resolvedAnims);
        if (transEl || timingEl) {
          const root = doc.documentElement;
          for (const ch of Array.from(root.children)) {
            const oldTransition = ch.namespaceURI === NS_P && ch.localName === 'transition' ||
              ch.namespaceURI === NS_MC && ch.localName === 'AlternateContent' && ch.getElementsByTagNameNS(NS_P, 'transition').length;
            if ((transEl && oldTransition) || (timingEl && ch.namespaceURI === NS_P && ch.localName === 'timing')) root.removeChild(ch);
          }
          const extLst = directChild(root, NS_P, 'extLst');
          if (transEl) root.insertBefore(transEl, directChild(root, NS_P, 'timing') || extLst || null);
          if (timingEl) root.insertBefore(timingEl, extLst || null);
        }

        const rawSlideXml = serializer.serializeToString(doc).replace(/^<\?xml[^>]*\?>\s*/i, '');
        const rawRelsXml = serializer.serializeToString(relDocs[i]).replace(/^<\?xml[^>]*\?>\s*/i, '');
        slidesOut[i] = XML_DECL + rawSlideXml;
        relsOut[i] = XML_DECL + rawRelsXml;
      }

      const rawContentTypes = serializer.serializeToString(contentDoc).replace(/^<\?xml[^>]*\?>\s*/i, '');
      return { slidesOut, relsOut, contentTypes: XML_DECL + rawContentTypes };
    },
    { slidesIn: slideXmlMap, relsIn: relsXmlMap, configs: slideConfigs, optical, contentTypes }
  );

  if (Object.keys(optical.types).length) zip.file('[Content_Types].xml', updated.contentTypes);
  for (const [k, xmlStr] of Object.entries(updated.slidesOut)) {
    const idx = Number(k) + 1;
    zip.file(`ppt/slides/slide${idx}.xml`, xmlStr);
  }
  for (const [k, xmlStr] of Object.entries(updated.relsOut)) {
    const idx = Number(k) + 1;
    zip.file(`ppt/slides/_rels/slide${idx}.xml.rels`, xmlStr);
  }

  const outBuf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  const tmpPath = `${pptxPath}.ooxml_tmp`;
  await fs.writeFile(tmpPath, outBuf);
  await fs.rename(tmpPath, pptxPath);
}
