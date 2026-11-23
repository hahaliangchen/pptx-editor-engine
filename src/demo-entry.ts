import { connectStudio, fetchStudioFile, preview } from './quickagent-preview';
import { runPageTool } from "./page/page-tools";
import PptViewer from "./index";
import { InspectorPanel } from "./editor/inspector-panel";
import { InsertBar } from "./editor/insert-bar";
import { Filmstrip } from "./filmstrip";
import { HistoryPanel } from "./editor/history-panel";
import { ApiPlayground } from "./api/playground";
import { PptVirtualDocument } from "./pptx-parser";
import "./style.css";

// Setup Mock Presentation Demo with embedded mock XML strings
const mockPresentation: PptVirtualDocument = {
  size: { width: 1920, height: 1080 },
  styleRegistry: { rules: {} },
  slides: [
    {
      id: "slide_1",
      rawXml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr/>
      <p:grpSpPr/>
      <!-- Slide Background Shape -->
      <p:sp>
        <p:spPr>
          <a:xfrm>
            <a:off x="0" y="0"/>
            <a:ext cx="9144000" cy="5142864"/>
          </a:xfrm>
          <a:prstGeom prst="rect"/>
          <a:solidFill>
            <a:srgbClr val="0F172A"/>
          </a:solidFill>
        </p:spPr>
      </p:sp>
      <!-- Title Box Shape and Text -->
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Title Box"/>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm>
            <a:off x="952500" y="714375"/>
            <a:ext cx="7239000" cy="3714750"/>
          </a:xfrm>
          <a:prstGeom prst="rect"/>
          <a:solidFill>
            <a:srgbClr val="1E293B"/>
          </a:solidFill>
        </p:spPr>
        <p:txBody>
          <a:bodyPr anchor="ctr"/>
          <a:p>
            <a:pPr algn="ctr"/>
            <a:r>
              <a:rPr sz="6400" b="1">
                <a:solidFill><a:srgbClr val="38BDF8"/></a:solidFill>
              </a:rPr>
              <a:t>PPTX Virtual DOM &amp; WASM Rendering Engine</a:t>
            </a:r>
          </a:p>
          <a:p>
            <a:pPr algn="ctr"/>
            <a:r>
              <a:rPr sz="3200">
                <a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill>
              </a:rPr>
              <a:t>Powered by Rust (WebAssembly) &amp; TypeScript</a:t>
            </a:r>
          </a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`,
      elements: [
        {
          type: "shape",
          id: "bg_1",
          shapeType: "rect",
          rect: { x: 0, y: 0, w: 1920, h: 1080 },
          fill: "#0f172a"
        },
        {
          type: "shape",
          id: "accent_card",
          shapeType: "rect",
          rect: { x: 200, y: 150, w: 1520, h: 780 },
          fill: "#1e293b"
        },
        {
          type: "text",
          id: "title",
          rect: { x: 300, y: 350, w: 1320, h: 200 },
          content: "PPTX Virtual DOM & WASM Rendering Engine",
          style: { fontSize: 64, color: "#38bdf8", bold: true, align: "center" }
        },
        {
          type: "text",
          id: "subtitle",
          rect: { x: 300, y: 550, w: 1320, h: 100 },
          content: "Powered by Rust (WebAssembly) & TypeScript",
          style: { fontSize: 32, color: "#94a3b8", bold: false, align: "center" }
        },
        {
          type: "shape",
          id: "decor_1",
          shapeType: "ellipse",
          rect: { x: 910, y: 700, w: 100, h: 100 },
          fill: "#6366f1"
        }
      ]
    },
    {
      id: "slide_2",
      rawXml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr/>
      <p:grpSpPr/>
      <p:sp>
        <p:spPr>
          <a:xfrm>
            <a:off x="0" y="0"/>
            <a:ext cx="9144000" cy="5142864"/>
          </a:xfrm>
          <a:prstGeom prst="rect"/>
          <a:solidFill><a:srgbClr val="0F172A"/></a:solidFill>
        </p:spPr>
      </p:sp>
      <p:sp>
        <p:txBody>
          <a:p>
            <a:r>
              <a:rPr sz="4400" b="1"><a:solidFill><a:srgbClr val="38BDF8"/></a:solidFill></a:rPr>
              <a:t>Supported Elements &amp; Styles</a:t>
            </a:r>
          </a:p>
        </p:txBody>
      </p:sp>
      <!-- Column 1: Vector shapes -->
      <p:sp>
        <p:spPr>
          <a:xfrm>
            <a:off x="476250" y="1190625"/>
            <a:ext cx="2381250" cy="2857500"/>
          </a:xfrm>
          <a:prstGeom prst="rect"/>
          <a:solidFill><a:srgbClr val="1E293B"/></a:solidFill>
        </p:spPr>
        <p:txBody>
          <a:p>
            <a:r>
              <a:rPr sz="2400"><a:solidFill><a:srgbClr val="E2E8F0"/></a:solidFill></a:rPr>
              <a:t>Vector Shapes&#x0A;&#x0A;- Rectangle&#x0A;- Ellipse / Circle&#x0A;- Triangle&#x0A;&#x0A;Rendered natively in Rust via Canvas.</a:t>
            </a:r>
          </a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`,
      elements: [
        {
          type: "shape",
          id: "bg_2",
          shapeType: "rect",
          rect: { x: 0, y: 0, w: 1920, h: 1080 },
          fill: "#0f172a"
        },
        {
          type: "text",
          id: "slide2_title",
          rect: { x: 100, y: 100, w: 1720, h: 100 },
          content: "Supported Elements & Styles",
          style: { fontSize: 44, color: "#38bdf8", bold: true, align: "left" }
        },
        {
          type: "shape",
          id: "col_1",
          shapeType: "rect",
          rect: { x: 100, y: 250, w: 500, h: 600 },
          fill: "#1e293b"
        },
        {
          type: "text",
          id: "col_1_txt",
          rect: { x: 130, y: 280, w: 440, h: 540 },
          content: "Vector Shapes\n\n- Rectangle\n- Ellipse / Circle\n- Triangle\n\nRendered natively in Rust via HTML5 Canvas context.",
          style: { fontSize: 24, color: "#e2e8f0", bold: false, align: "left" }
        },
        {
          type: "shape",
          id: "col_2",
          shapeType: "rect",
          rect: { x: 710, y: 250, w: 500, h: 600 },
          fill: "#1e293b"
        },
        {
          type: "text",
          id: "col_2_txt",
          rect: { x: 740, y: 280, w: 440, h: 540 },
          content: "Rich Typography\n\n- Customizable Sizing\n- Font Weight (Bold)\n- Hex Colors\n- Alignments (Left, Center, Right)",
          style: { fontSize: 24, color: "#e2e8f0", bold: false, align: "left" }
        },
        {
          type: "shape",
          id: "col_3",
          shapeType: "rect",
          rect: { x: 1320, y: 250, w: 500, h: 600 },
          fill: "#1e293b"
        },
        {
          type: "text",
          id: "col_3_txt",
          rect: { x: 1350, y: 280, w: 440, h: 540 },
          content: "Single Source of Truth\n\nEverything you see is parsed into a JSON Virtual DOM. Extremely flexible for interactive editors, dragging, and resizing.",
          style: { fontSize: 24, color: "#e2e8f0", bold: false, align: "left" }
        }
      ]
    },
    {
      id: "slide_3",
      rawXml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr/>
      <p:grpSpPr/>
      <p:sp>
        <p:spPr>
          <a:xfrm>
            <a:off x="0" y="0"/>
            <a:ext cx="9144000" cy="5142864"/>
          </a:xfrm>
          <a:prstGeom prst="rect"/>
          <a:solidFill><a:srgbClr val="0F172A"/></a:solidFill>
        </p:spPr>
      </p:sp>
      <!-- Geometry shapes -->
      <p:sp>
        <p:spPr>
          <a:xfrm>
            <a:off x="1190625" y="1428750"/>
            <a:ext cx="1428750" cy="1428750"/>
          </a:xfrm>
          <a:prstGeom prst="rect"/>
          <a:solidFill><a:srgbClr val="F43F5E"/></a:solidFill>
        </p:spPr>
      </p:sp>
      <p:sp>
        <p:spPr>
          <a:xfrm>
            <a:off x="3857625" y="1428750"/>
            <a:ext cx="1428750" cy="1428750"/>
          </a:xfrm>
          <a:prstGeom prst="ellipse"/>
          <a:solidFill><a:srgbClr val="10B981"/></a:solidFill>
        </p:spPr>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`,
      elements: [
        {
          type: "shape",
          id: "bg_3",
          shapeType: "rect",
          rect: { x: 0, y: 0, w: 1920, h: 1080 },
          fill: "#0f172a"
        },
        {
          type: "text",
          id: "slide3_title",
          rect: { x: 100, y: 100, w: 1720, h: 100 },
          content: "Theme and Vector Performance Showcase",
          style: { fontSize: 44, color: "#38bdf8", bold: true, align: "left" }
        },
        {
          type: "shape",
          id: "sh_rect",
          shapeType: "rect",
          rect: { x: 250, y: 300, w: 300, h: 300 },
          fill: "#f43f5e"
        },
        {
          type: "shape",
          id: "sh_ellipse",
          shapeType: "ellipse",
          rect: { x: 810, y: 300, w: 300, h: 300 },
          fill: "#10b981"
        },
        {
          type: "shape",
          id: "sh_triangle",
          shapeType: "triangle",
          rect: { x: 1370, y: 300, w: 300, h: 300 },
          fill: "#f59e0b"
        },
        {
          type: "text",
          id: "labels",
          rect: { x: 100, y: 700, w: 1720, h: 200 },
          content: "Natively compiled to WebAssembly for smooth 60fps rendering pipelines.",
          style: { fontSize: 28, color: "#94a3b8", bold: false, align: "center" }
        }
      ]
    }
  ]
};

const initializeDemo = () => {
  console.log('wosjfisjofsijfjsiljf')
  const container = document.getElementById("canvas-wrapper");
  const welcomeView = document.getElementById("welcome-view");
  const pageIndicator = document.getElementById("page-indicator");
  const btnPrev = document.getElementById("btn-prev") as HTMLButtonElement;
  const btnNext = document.getElementById("btn-next") as HTMLButtonElement;
  const slideList = document.getElementById("slide-list");
  const sidebarCount = document.getElementById("sidebar-count");
  const debugTextBoxes = document.getElementById("debug-text-boxes") as HTMLInputElement;
  const fileUploader = document.getElementById("file-uploader") as HTMLInputElement;

  if (!container || !welcomeView || !pageIndicator || !btnPrev || !btnNext || !slideList || !sidebarCount || !debugTextBoxes || !fileUploader) {
    console.error("Missing required DOM elements");
    return;
  }

  const btnUndo = document.getElementById("btn-undo") as HTMLButtonElement;
  const btnRedo = document.getElementById("btn-redo") as HTMLButtonElement;
  const btnDelete = document.getElementById("btn-delete") as HTMLButtonElement;
  const btnExport = document.getElementById("btn-export") as HTMLButtonElement;
  const selectionHint = document.getElementById("selection-hint") as HTMLElement;
  const zoomLevel = document.getElementById("zoom-level") as HTMLButtonElement;
  const docTitle = document.getElementById("doc-title") as HTMLElement;
  const docSubtitle = document.getElementById("doc-subtitle") as HTMLElement;
  const defaultSubtitle = docSubtitle.textContent || "";
  const historyPanel = new HistoryPanel(
    document.getElementById("btn-history") as HTMLButtonElement,
    (position) => viewer.jumpToHistory(position)
  );

  /** Header text and tab title say whether there is anything not yet exported. */
  const showSaveStatus = (dirty: boolean) => {
    const editable = viewer.canExport();
    docSubtitle.textContent = !editable ? defaultSubtitle : dirty ? "有未导出的修改" : "没有未导出的修改";
    docSubtitle.classList.toggle("is-dirty", editable && dirty);
    document.title = `${editable && dirty ? "● " : ""}${editable ? openedFileName : "PPTX Editor Engine"}`;
  };
  window.addEventListener("beforeunload", (event) => {
    if (!viewer.hasUnsavedEdits()) return;
    event.preventDefault();
    event.returnValue = "";
  });
  const confirmDiscard = (): boolean =>
    !viewer.hasUnsavedEdits() || confirm("当前文稿有尚未导出的修改，确定放弃这些修改并打开新的文稿吗？");
  let openedFileName = "presentation.pptx";
  const imageUploader = document.getElementById("image-uploader") as HTMLInputElement | null;
  const insertRoot = document.getElementById("insert-bar");
  const insertBar = insertRoot
    ? new InsertBar(insertRoot, {
      onTool: kind => viewer.setTool(kind),
      onImage: () => imageUploader?.click()
    })
    : null;
  if (imageUploader) {
    imageUploader.addEventListener("change", async () => {
      const file = imageUploader.files?.[0];
      imageUploader.value = "";
      if (!file) return;
      try {
        await viewer.insertImage(file);
      } catch (err: unknown) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });
  }
  insertBar?.update(null, false);
  const inspectorRoot = document.getElementById("inspector");
  const inspector = inspectorRoot
    ? new InspectorPanel(inspectorRoot, {
      onShapeStyle: op => viewer.applyShapeStyle(op),
      onAlignText: align => viewer.alignParagraphs(align),
      onAlignSlide: edge => viewer.alignToSlide(edge),
      onArrange: mode => viewer.arrange(mode),
      onDuplicate: () => void viewer.duplicate(),
      onBounds: (change, keepRatio) => viewer.setBounds(change, keepRatio),
      onRotate: degrees => viewer.setRotation(degrees)
    })
    : null;

  // Initialize Viewer
  const viewer = new PptViewer({
    container,
    readOnly: preview,
    debugTextBoxes: debugTextBoxes.checked,
    onEditStateChange: (state) => {
      btnUndo.disabled = !state.canUndo;
      btnRedo.disabled = !state.canRedo;
      btnDelete.disabled = state.selectionCount === 0;
      selectionHint.textContent = state.selectionCount === 0
        ? "点击选择元素"
        : `已选中 ${state.selectionCount} 个元素`;
      btnExport.disabled = !viewer.canExport();
      inspector?.update(state.properties, state.selectionCount);
      historyPanel.update(state.history.entries, state.history.position);
      showSaveStatus(state.dirty);
      insertBar?.update(state.tool, viewer.canExport());
    },
    onSlideEdited: async (index) => {
      await filmstrip.refresh(index);
    },
    onSlideChange: (index) => {
      pageIndicator.textContent = `Slide ${index + 1} / ${viewer.getSlidesCount()}`;
      btnPrev.disabled = index === 0;
      btnNext.disabled = index === viewer.getSlidesCount() - 1;
      filmstrip.setActive(index);
    },
    onLoadComplete: async (ast) => {
      console.log(`[Demo] onLoadComplete:start slides=${ast.slides.length}`);
      welcomeView.style.display = "none";
      await filmstrip.rebuild(ast.slides, viewer.getCurrentSlideIndex());
      console.log("[Demo] onLoadComplete:done");
    },
    onZoomChange: (percent, fit) => {
      zoomLevel.textContent = `${Math.round(percent)}%`;
      zoomLevel.classList.toggle("is-fit", fit);
    },
    onSlidesChanged: async (doc, index) => {
      await filmstrip.rebuild(doc.slides, index);
      pageIndicator.textContent = `Slide ${index + 1} / ${doc.slides.length}`;
      btnPrev.disabled = index === 0;
      btnNext.disabled = index === doc.slides.length - 1;
    }
  });
  // Handle for browser tests and debugging (e.g. pptViewer.renderPagePng(1)).
  (window as any).pptViewer = viewer;
  (window as any).pptRunTool = (name: string, args: unknown) => runPageTool(viewer, name, args);

  const report = (err: unknown) => alert(err instanceof Error ? err.message : String(err));
  const filmstrip = new Filmstrip(slideList, sidebarCount, {
    select: (index) => void viewer.selectSlide(index),
    add: (index) => void viewer.addSlide(index).catch(report),
    duplicate: (index) => void viewer.duplicateSlide(index).catch(report),
    remove: (index) => { try { viewer.deleteSlide(index); } catch (err) { report(err); } },
    move: (from, to) => { try { viewer.moveSlide(from, to); } catch (err) { report(err); } },
    renderThumbnails: (indices) => viewer.renderThumbnails(240, indices)
  });
  document.getElementById("btn-zoom-in")!.onclick = () => viewer.zoomStep(1);
  document.getElementById("btn-zoom-out")!.onclick = () => viewer.zoomStep(-1);
  zoomLevel.onclick = () => viewer.setZoom("fit");
  document.addEventListener("keydown", (e) => {
    if (!(e.ctrlKey || e.metaKey) || e.altKey) return;
    const target = e.target as HTMLElement | null;
    if (target?.closest("input, textarea, [contenteditable='true']")) return;
    if (e.key === "=" || e.key === "+") {
      e.preventDefault();
      viewer.zoomStep(1);
    } else if (e.key === "-") {
      e.preventDefault();
      viewer.zoomStep(-1);
    } else if (e.key === "0") {
      e.preventDefault();
      viewer.setZoom("fit");
    }
  });
  const btnAddSlide = document.getElementById("btn-add-slide");
  if (btnAddSlide) {
    btnAddSlide.onclick = () => void viewer.addSlide().catch(report);
  }

  // The JSON interface, for trying by hand (drawer) or from the console / a test driver.
  const aiButton = document.getElementById("btn-ai");
  if (aiButton) new ApiPlayground(viewer.api, aiButton, () => viewer.getCurrentSlideIndex() + 1);
  (window as unknown as Record<string, unknown>).pptEngine = viewer.api;

  // Load Demo triggers
  const loadDemo = () => {
    if (!confirmDiscard()) return;
    viewer.loadVirtualDocument(mockPresentation).then(() => {
      btnExport.disabled = true;
      docTitle.textContent = "PPTX Editor Engine";
      showSaveStatus(false);
    });
  };

  const btnLoadDemo = document.getElementById("btn-load-demo");
  if (btnLoadDemo) btnLoadDemo.onclick = loadDemo;

  const btnWelcomeDemo = document.getElementById("btn-welcome-demo");
  if (btnWelcomeDemo) btnWelcomeDemo.onclick = loadDemo;

  const btnWelcomeUpload = document.getElementById("btn-welcome-upload");
  console.log("[Demo] btnWelcomeUpload:", btnWelcomeUpload);
  const openFilePicker = () => {
    console.log("[Upload] picker:open-request");
    if (fileUploader.disabled) return;
    fileUploader.value = "";
    const picker = (fileUploader as HTMLInputElement & {
      showPicker?: () => void;
    }).showPicker;
    if (picker) {
      try {
        picker.call(fileUploader);
        return;
      } catch {
        // Fall back to click() when showPicker is unavailable or restricted.
      }
    }
    fileUploader.click();
  };
  if (btnWelcomeUpload) btnWelcomeUpload.onclick = openFilePicker;

  const isPptxFile = (file: File): boolean =>
    file.name.toLowerCase().endsWith(".pptx");

  const loadPptxFile = async (file: File, signal?: AbortSignal): Promise<void> => {
    if (preview && !signal) return;
    console.log(`[Upload] load:start name=${file.name} type=${file.type || "unknown"} bytes=${file.size}`);
    if (!isPptxFile(file)) {
      console.error(`[Upload] rejected extension name=${file.name}`);
      if (signal) throw new Error("请选择 .pptx 演示文稿文件。");
      alert("请选择 .pptx 演示文稿文件。");
      return;
    }

    if (!confirmDiscard()) {
      fileUploader.value = "";
      return;
    }

    const uploadControl = fileUploader.closest("label");
    fileUploader.disabled = true;
    uploadControl?.setAttribute("aria-busy", "true");
    pageIndicator.textContent = "正在打开...";
    openedFileName = file.name;

    try {
      console.log("[Upload] arrayBuffer:start");
      const buffer = await file.arrayBuffer();
      signal?.throwIfAborted();
      console.log(`[Upload] arrayBuffer:done bytes=${buffer.byteLength}`);
      console.log("[Upload] viewer.loadPptx:start");
      const presentation = await viewer.loadPptx(buffer);
      console.log(`[Upload] viewer.loadPptx:done slides=${presentation.slides.length}`);
      if (presentation.slides.length === 0) {
        throw new Error("文件中没有解析到可显示的幻灯片。");
      }
      docTitle.textContent = file.name;
      showSaveStatus(false);
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : String(err);
      console.error("Failed to load PPTX file:", err);
      pageIndicator.textContent = "打开失败";
      if (signal) throw err;
      alert(`打开 PPTX 失败：${message}`);
    } finally {
      console.log("[Upload] load:finished");
      fileUploader.disabled = false;
      uploadControl?.removeAttribute("aria-busy");
      // Reset the control so choosing the same file again still emits change.
      fileUploader.value = "";
    }
  };

  // Controls
  btnUndo.onclick = () => viewer.undo();
  btnRedo.onclick = () => viewer.redo();
  btnDelete.onclick = () => viewer.deleteSelection();

  const exportPptx = async () => {
    if (preview) return;
    if (!viewer.canExport()) return;
    btnExport.disabled = true;
    try {
      const blob = await viewer.exportPptx();
      const link = document.createElement("a");
      link.href = URL.createObjectURL(blob);
      link.download = openedFileName.replace(/\.pptx$/i, "") + "-edited.pptx";
      link.click();
      window.setTimeout(() => URL.revokeObjectURL(link.href), 10000);
    } catch (err: unknown) {
      alert(`导出失败：${err instanceof Error ? err.message : String(err)}`);
    } finally {
      btnExport.disabled = !viewer.canExport();
    }
  };
  btnExport.onclick = () => void exportPptx();
  document.addEventListener("keydown", (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "s") {
      e.preventDefault();
      void exportPptx();
    }
  });

  btnPrev.onclick = () => viewer.prevSlide();
  btnNext.onclick = () => viewer.nextSlide();
  debugTextBoxes.onchange = () => viewer.setDebugTextBoxes(debugTextBoxes.checked);

  // File Uploader
  fileUploader.onchange = (e) => {
    const file = (e.target as HTMLInputElement).files?.[0];
    console.log(`[Upload] input:change file=${file?.name || "none"}`);
    if (!file) return;
    void loadPptxFile(file);
  };

  // Drag & Drop
  const dropzone = document.getElementById("dropzone");
  if (dropzone) {
    window.addEventListener("dragenter", (e) => {
      e.preventDefault();
      dropzone.classList.add("dragover");
    });

    dropzone.addEventListener("dragleave", (e) => {
      e.preventDefault();
      dropzone.classList.remove("dragover");
    });

    dropzone.addEventListener("dragover", (e) => {
      e.preventDefault();
    });

    dropzone.addEventListener("drop", async (e) => {
      e.preventDefault();
      dropzone.classList.remove("dragover");

      const file = e.dataTransfer?.files[0];
      if (file) void loadPptxFile(file);
    });
  }
  if (preview) {
    document.documentElement.dataset.mode = 'preview';
    for (const node of document.querySelectorAll<HTMLElement>('.edit-toolbar,.header-actions,#insert-bar,#inspector,#btn-add-slide,#btn-welcome-demo,#btn-welcome-upload')) {
      node.style.display = 'none';
    }
  }
  let opening: Promise<unknown> = Promise.resolve();
  connectStudio({ kind:'ppt', theme(value) { document.documentElement.dataset.theme=value; }, error(error) {
    pageIndicator.textContent = error instanceof Error ? error.message : String(error);
  }, async load(url,name,signal,reload) {
    const file = await fetchStudioFile(url,name,signal);
    const op = opening.catch(() => {}).then(async () => {
      signal.throwIfAborted();
      const index=viewer.getCurrentSlideIndex();
      await loadPptxFile(file,signal);
      if (reload && !signal.aborted) await viewer.selectSlide(Math.min(index,viewer.getSlidesCount()-1));
      return {pages:viewer.getSlidesCount()};
    });
    opening=op;
    return op;
  } });
};

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", initializeDemo, { once: true });
} else {
  initializeDemo();
}
