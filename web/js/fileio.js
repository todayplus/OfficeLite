/* 오피스 라이트 — file open/save (Electron · File System Access · basic) */
(function () {
  'use strict';
  const OL = window.OL;
  const desk = window.olDesktop || null;

  const TYPES = {
    word: { exts: ['docx', 'hwpx', 'hlt', 'txt', 'md', 'htm', 'html'], saveExt: 'docx', mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', desc: 'Word 문서', label: '문서' },
    excel: { exts: ['xlsx', 'xlsm', 'csv'], saveExt: 'xlsx', mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', desc: 'Excel 통합 문서', label: '스프레드시트' },
    ppt: { exts: ['pptx'], saveExt: 'pptx', mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', desc: 'PowerPoint 프레젠테이션', label: '프레젠테이션' },
  };
  OL.FILE_TYPES = TYPES;
  OL.extOf = (name) => { const m = /\.([^.\\/]+)$/.exec(name || ''); return m ? m[1].toLowerCase() : ''; };
  OL.baseName = (name) => (name || '').replace(/^.*[\\/]/, '').replace(/\.[^.]+$/, '');
  OL.typeFromName = (name) => {
    const e = OL.extOf(name);
    for (const t in TYPES) if (TYPES[t].exts.includes(e)) return t;
    return null;
  };
  OL.unsupportedReason = (name) => {
    const e = OL.extOf(name);
    if (e === 'hlz' || e === 'fin') return `.${e.toUpperCase()} 파일은 제출용·보관용 파일이라 열 수 없습니다. 통합명세서작성기에서 저장한 명세서 원본(.HLT)을 열어 주세요.`;
    if (e === 'hwp') return `.hwp 파일은 바로 열 수 없습니다. 한글에서 [다른 이름으로 저장] → 파일 형식 'HWPX'로 저장하거나, 'HWP&DOC 변환기'로 .hwpx·.docx로 바꾼 뒤 열어 주세요.`;
    if (['doc', 'rtf', 'odt'].includes(e)) return `.${e} 파일은 바로 열 수 없습니다. 'HWP&DOC 변환기' 등으로 .docx로 바꾼 뒤 열어 주세요.`;
    if (['xls', 'ods'].includes(e)) return `.${e} 파일은 바로 열 수 없습니다. Excel에서 .xlsx로 저장한 뒤 열어 주세요.`;
    if (['ppt', 'odp'].includes(e)) return `.${e} 파일은 바로 열 수 없습니다. PowerPoint에서 .pptx로 저장한 뒤 열어 주세요.`;
    return `지원하지 않는 파일 형식입니다: ${name}`;
  };
  const ALL_EXTS = [].concat(TYPES.word.exts, TYPES.excel.exts, TYPES.ppt.exts);

  function acceptMap(types) {
    const acc = {};
    (types || Object.keys(TYPES)).forEach((t) => {
      TYPES[t].exts.forEach((e) => {
        const mime = e === 'csv' ? 'text/csv' : e === 'txt' ? 'text/plain' : e === 'md' ? 'text/markdown' : e === 'htm' || e === 'html' ? 'text/html' : e === 'hwpx' ? 'application/hwp+zip' : e === 'hlt' ? 'application/octet-stream' : TYPES[t].mime;
        (acc[mime] = acc[mime] || []).push('.' + e);
      });
    });
    return acc;
  }

  const io = {
    mode: desk ? 'electron' : ('showOpenFilePicker' in window && !OL.inFrame && !OL.inArtifact ? 'fsa' : 'basic'),

    /** returns [{name, data:ArrayBuffer, ref}] */
    async pickOpen(o = {}) {
      const types = o.types || Object.keys(TYPES);
      if (this.mode === 'electron') {
        const filters = [{ name: 'Office 문서', extensions: [].concat(...types.map((t) => TYPES[t].exts)) }];
        const list = await desk.openDialog({ filters, multiple: o.multiple !== false });
        return (list || []).map((f) => ({ name: f.name, data: toAB(f.data), ref: { kind: 'path', path: f.path } }));
      }
      if (this.mode === 'fsa') {
        try {
          const handles = await window.showOpenFilePicker({ multiple: o.multiple !== false, excludeAcceptAllOption: false, types: [{ description: 'Office 문서', accept: acceptMap(types) }], id: 'ol-open' });
          const out = [];
          for (const h of handles) { const f = await h.getFile(); out.push({ name: f.name, data: await f.arrayBuffer(), ref: { kind: 'handle', handle: h } }); }
          return out;
        } catch (e) {
          if (e && e.name === 'AbortError') return [];
          console.warn('FSA open failed, fallback', e);
          this.mode = 'basic';
        }
      }
      const accept = [].concat(...types.map((t) => TYPES[t].exts.map((x) => '.' + x))).join(',');
      const files = await OL.pickFile(accept, o.multiple !== false);
      const out = [];
      for (const f of files) out.push({ name: f.name, data: await f.arrayBuffer(), ref: null });
      return out;
    },

    async readRef(ref) {
      if (!ref) throw new Error('파일 위치 정보가 없습니다.');
      if (ref.kind === 'path') {
        if (!desk) throw new Error('데스크톱 앱에서만 열 수 있는 경로입니다.');
        const r = await desk.readFile(ref.path);
        return { name: r.name, data: toAB(r.data) };
      }
      if (ref.kind === 'handle') {
        const h = ref.handle;
        if (h.queryPermission) {
          let p = await h.queryPermission({ mode: 'read' });
          if (p !== 'granted') p = await h.requestPermission({ mode: 'read' });
          if (p !== 'granted') throw new Error('파일 접근 권한이 거부되었습니다.');
        }
        const f = await h.getFile();
        return { name: f.name, data: await f.arrayBuffer() };
      }
      throw new Error('알 수 없는 파일 위치');
    },

    canWrite(ref) { return !!ref && (ref.kind === 'path' || ref.kind === 'handle'); },

    async writeRef(ref, blob) {
      if (ref.kind === 'path') { await desk.writeFile(ref.path, new Uint8Array(await blob.arrayBuffer())); return true; }
      if (ref.kind === 'handle') {
        const h = ref.handle;
        if (h.queryPermission) {
          let p = await h.queryPermission({ mode: 'readwrite' });
          if (p !== 'granted') p = await h.requestPermission({ mode: 'readwrite' });
          if (p !== 'granted') throw new Error('파일 쓰기 권한이 거부되었습니다.');
        }
        const w = await h.createWritable();
        await w.write(blob);
        await w.close();
        return true;
      }
      return false;
    },

    /** save-as dialog; returns {ref, name} or null if cancelled. In basic mode downloads and returns {ref:null,name} */
    async saveAs(blob, suggestedName, ext, desc) {
      if (this.mode === 'electron') {
        const path = await desk.saveDialog({ defaultPath: suggestedName, filters: [{ name: desc || ext.toUpperCase(), extensions: [ext] }] });
        if (!path) return null;
        await desk.writeFile(path, new Uint8Array(await blob.arrayBuffer()));
        return { ref: { kind: 'path', path }, name: path.replace(/^.*[\\/]/, '') };
      }
      if (this.mode === 'fsa' && window.showSaveFilePicker) {
        try {
          const mime = blob.type || 'application/octet-stream';
          const h = await window.showSaveFilePicker({ suggestedName, types: [{ description: desc || ext.toUpperCase(), accept: { [mime]: ['.' + ext] } }], id: 'ol-save' });
          const w = await h.createWritable();
          await w.write(blob); await w.close();
          return { ref: { kind: 'handle', handle: h }, name: h.name };
        } catch (e) {
          if (e && e.name === 'AbortError') return null;
          console.warn('FSA save failed, fallback', e);
          this.mode = 'basic';
        }
      }
      if (!(await OL.download(blob, suggestedName))) return null;
      return { ref: null, name: suggestedName, downloaded: true };
    },

    /** export a derived file (pdf, csv...). */
    async exportFile(blob, name, ext, desc) {
      const r = await this.saveAs(blob, name, ext, desc);
      if (r) OL.toast(r.downloaded ? `'${name}' 파일을 내려받았습니다.` : `'${r.name}'(으)로 저장했습니다.`, 'ok');
      return r;
    },

    refLabel(ref) {
      if (!ref) return '';
      if (ref.kind === 'path') return ref.path;
      if (ref.kind === 'handle') return '내 PC';
      return '';
    },
  };
  function toAB(d) {
    if (d instanceof ArrayBuffer) return d;
    if (d && d.buffer) return d.buffer.slice(d.byteOffset, d.byteOffset + d.byteLength);
    return d;
  }
  OL.fileio = io;
  OL.ALL_EXTS = ALL_EXTS;
})();
