import React, { useState, useRef } from "react";
import { PDFDocument } from "pdf-lib";
import * as pdfjsLib from "pdfjs-dist";
import * as FileSaverNS from "file-saver";
import { Document as DocxDocument, Packer, Paragraph, TextRun, ImageRun } from "docx";
import { v4 as uuidv4 } from "uuid";

// Icons
import { Edit, Image as ImageIcon, Download, FileText, Plus } from "lucide-react";

// Configure pdf.js worker
pdfjsLib.GlobalWorkerOptions.workerSrc =
  `https://cdnjs.cloudflare.com/ajax/libs/pdf.js/${pdfjsLib.version}/pdf.worker.min.js`;

// FileSaver wrapper
const saveBlob = (blob, filename) => {
  const saveAsFn = FileSaverNS.saveAs || FileSaverNS.default;
  if (typeof saveAsFn === "function") {
    saveAsFn(blob, filename);
  } else {
    const link = document.createElement("a");
    link.href = URL.createObjectURL(blob);
    link.download = filename;
    link.click();
  }
};

export default function PdfEditor() {
  const [pdfDoc, setPdfDoc] = useState(null);
  const [pages, setPages] = useState([]);
  const [annotations, setAnnotations] = useState({});
  const fileInputRef = useRef();

  // Load PDF file
  const handleFileUpload = async (e) => {
    const file = e.target.files[0];
    if (!file) return;

    const arrayBuffer = await file.arrayBuffer();
    const doc = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
    setPdfDoc(doc);

    const newPages = [];
    for (let i = 1; i <= doc.numPages; i++) {
      const page = await doc.getPage(i);
      const viewport = page.getViewport({ scale: 1.5 });
      newPages.push({ page, viewport });
    }
    setPages(newPages);
    setAnnotations({});
  };

  // Create blank PDF
  const handleCreateBlankPdf = async () => {
    const newDoc = await PDFDocument.create();
    newDoc.addPage([595, 842]); // A4 size
    const pdfBytes = await newDoc.save();
    const doc = await pdfjsLib.getDocument({ data: pdfBytes }).promise;
    setPdfDoc(doc);

    const page = await doc.getPage(1);
    const viewport = page.getViewport({ scale: 1.5 });
    setPages([{ page, viewport }]);
    setAnnotations({});
  };

  // Add text
  const handleAddText = (pageIndex) => {
    const text = prompt("Enter text:");
    if (!text) return;
    const newAnn = { id: uuidv4(), type: "text", value: text, x: 100, y: 100 };
    setAnnotations((prev) => ({
      ...prev,
      [pageIndex]: [...(prev[pageIndex] || []), newAnn],
    }));
  };

  // Add image
  const handleAddImage = (pageIndex) => {
    const input = document.createElement("input");
    input.type = "file";
    input.accept = "image/*";
    input.onchange = (e) => {
      const file = e.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        const newAnn = {
          id: uuidv4(),
          type: "image",
          value: reader.result,
          x: 150,
          y: 150,
          width: 100,
          height: 100,
        };
        setAnnotations((prev) => ({
          ...prev,
          [pageIndex]: [...(prev[pageIndex] || []), newAnn],
        }));
      };
      reader.readAsDataURL(file);
    };
    input.click();
  };

  // Save edited PDF
  const handleExportPdf = async () => {
    const pdfBytes = await (await pdfDoc).getData();
    const pdfLibDoc = await PDFDocument.load(pdfBytes);
    for (let i = 0; i < pdfLibDoc.getPageCount(); i++) {
      const page = pdfLibDoc.getPage(i);
      const anns = annotations[i] || [];
      for (const ann of anns) {
        if (ann.type === "text") {
          page.drawText(ann.value, { x: ann.x, y: ann.y, size: 12 });
        }
        if (ann.type === "image") {
          const imgBytes = await fetch(ann.value).then((res) => res.arrayBuffer());
          const img = await pdfLibDoc.embedPng(imgBytes);
          page.drawImage(img, {
            x: ann.x,
            y: ann.y,
            width: ann.width,
            height: ann.height,
          });
        }
      }
    }
    const editedBytes = await pdfLibDoc.save();
    saveBlob(new Blob([editedBytes]), "edited.pdf");
  };

  // Export DOCX (with layout + images)
  const handleExportDocx = async () => {
    const children = [];
    for (let i = 0; i < pages.length; i++) {
      const { page, viewport } = pages[i];
      const canvas = document.createElement("canvas");
      const ctx = canvas.getContext("2d");
      canvas.width = viewport.width;
      canvas.height = viewport.height;
      await page.render({ canvasContext: ctx, viewport }).promise;
      const imgData = canvas.toDataURL("image/png");

      // Add page snapshot
      children.push(
        new Paragraph({
          children: [new ImageRun({ data: await fetch(imgData).then(r=>r.arrayBuffer()), transformation: { width: 500, height: 700 } })],
        })
      );

      // Add annotations
      const anns = annotations[i] || [];
      anns.forEach((ann) => {
        if (ann.type === "text") {
          children.push(
            new Paragraph({ children: [new TextRun({ text: ann.value, bold: false })] })
          );
        } else if (ann.type === "image") {
          children.push(
            new Paragraph({
              children: [
                new ImageRun({
                  data: fetch(ann.value).then((r) => r.arrayBuffer()),
                  transformation: { width: ann.width, height: ann.height },
                }),
              ],
            })
          );
        }
      });
    }

    const doc = new DocxDocument({ sections: [{ children }] });
    const blob = await Packer.toBlob(doc);
    saveBlob(blob, "exported.docx");
  };

  return (
    <div className="p-4 space-y-4">
      <div className="flex gap-2">
        <button
          onClick={() => fileInputRef.current.click()}
          className="px-3 py-2 bg-blue-600 text-white rounded flex items-center gap-2"
        >
          <Edit size={16} /> Upload PDF
        </button>
        <button
          onClick={handleCreateBlankPdf}
          className="px-3 py-2 bg-green-600 text-white rounded flex items-center gap-2"
        >
          <Plus size={16} /> New PDF
        </button>
        <button
          onClick={handleExportPdf}
          className="px-3 py-2 bg-purple-600 text-white rounded flex items-center gap-2"
        >
          <Download size={16} /> Export PDF
        </button>
        <button
          onClick={handleExportDocx}
          className="px-3 py-2 bg-teal-600 text-white rounded flex items-center gap-2"
        >
          <FileText size={16} /> Export DOCX
        </button>
        <input
          type="file"
          ref={fileInputRef}
          onChange={handleFileUpload}
          className="hidden"
          accept="application/pdf"
        />
      </div>

      <div className="space-y-8">
        {pages.map((p, i) => (
          <div key={i} className="relative border shadow-lg inline-block">
            <canvas
              width={p.viewport.width}
              height={p.viewport.height}
              ref={(ref) => {
                if (ref) p.page.render({ canvasContext: ref.getContext("2d"), viewport: p.viewport });
              }}
            />
            <div className="absolute top-2 right-2 flex gap-2">
              <button
                onClick={() => handleAddText(i)}
                className="px-2 py-1 bg-yellow-400 rounded text-sm"
              >
                Add Text
              </button>
              <button
                onClick={() => handleAddImage(i)}
                className="px-2 py-1 bg-pink-400 rounded text-sm"
              >
                <ImageIcon size={14} />
              </button>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

