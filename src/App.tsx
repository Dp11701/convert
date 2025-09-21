import { useState } from "react";
import * as pdfjsLib from "pdfjs-dist";
import { Document, Packer, Paragraph, HeadingLevel } from "docx";
import Tesseract from "tesseract.js";
import { DOMParser } from "xmldom";

// Cấu hình PDF.js worker
pdfjsLib.GlobalWorkerOptions.workerSrc = `https://unpkg.com/pdfjs-dist@${pdfjsLib.version}/build/pdf.worker.min.mjs`;

function App() {
  const [dragActive, setDragActive] = useState(false);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [convertedFile, setConvertedFile] = useState<{
    blob: Blob;
    fileName: string;
  } | null>(null);
  const [success, setSuccess] = useState(false);
  const [processingMode, setProcessingMode] = useState<"text" | "ocr">("text");
  const [ocrProgress, setOcrProgress] = useState<{
    current: number;
    total: number;
    pageProgress: number;
  }>({ current: 0, total: 0, pageProgress: 0 });

  // Function to parse hOCR XML and extract text lines with bbox information
  const parseHOCR = (hocrText: string) => {
    const parser = new DOMParser();
    const doc = parser.parseFromString(hocrText, "text/xml");
    const lines = doc.getElementsByTagName("span");

    const result: Array<{
      text: string;
      isHeading: boolean;
      bbox?: { x0: number; y0: number; x1: number; y1: number };
    }> = [];

    for (let i = 0; i < lines.length; i++) {
      const line = lines[i];
      const className = line.getAttribute("class");

      if (className === "ocr_line") {
        const title = line.getAttribute("title") || "";
        const text = line.textContent?.trim() || "";

        if (text) {
          // Parse bbox from title attribute
          const bboxMatch = title.match(/bbox (\d+) (\d+) (\d+) (\d+)/);
          let bbox;
          let isHeading = false;

          if (bboxMatch) {
            const x0 = parseInt(bboxMatch[1]);
            const y0 = parseInt(bboxMatch[2]);
            const x1 = parseInt(bboxMatch[3]);
            const y1 = parseInt(bboxMatch[4]);
            const height = y1 - y0;

            bbox = { x0, y0, x1, y1 };
            isHeading = height > 40; // Height > 40px is considered heading
          }

          result.push({ text, isHeading, bbox });
        }
      }
    }

    return result;
  };

  const handleFile = async (file: File) => {
    // Reset states
    setError(null);
    setSuccess(false);
    setConvertedFile(null);
    setOcrProgress({ current: 0, total: 0, pageProgress: 0 });

    // Validate file type
    if (file.type !== "application/pdf") {
      setError("Vui lòng chọn file PDF!");
      return;
    }

    // Validate file size (max 10MB)
    if (file.size > 10 * 1024 * 1024) {
      setError("File quá lớn! Vui lòng chọn file nhỏ hơn 10MB.");
      return;
    }

    setLoading(true);
    try {
      if (processingMode === "text") {
        // Original text extraction method
        const fileReader = new FileReader();
        fileReader.onload = async () => {
          const typedArray = new Uint8Array(fileReader.result as ArrayBuffer);
          const pdf = await pdfjsLib.getDocument(typedArray).promise;

          const textPages: string[] = [];

          for (let i = 1; i <= pdf.numPages; i++) {
            const page = await pdf.getPage(i);
            const content = await page.getTextContent();
            const strings = content.items.map((item: any) => item.str);
            // Giữ nguyên cấu trúc văn bản, thêm xuống dòng giữa các trang
            textPages.push(strings.join(" "));
          }

          // Tạo Word document - giữ nguyên nội dung văn bản
          const doc = new Document({
            sections: [
              {
                children: textPages.flatMap((text, index) => [
                  new Paragraph({
                    text: text,
                  }),
                  // Thêm khoảng trắng giữa các trang (trừ trang cuối)
                  ...(index < textPages.length - 1
                    ? [new Paragraph({ text: "" })]
                    : []),
                ]),
              },
            ],
          });

          const blob = await Packer.toBlob(doc);
          const fileName = file.name.replace(/\.pdf$/i, ".docx");

          // Ensure the blob has correct MIME type
          const docxBlob = new Blob([blob], {
            type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
          });

          // Lưu file đã convert thay vì tự động download
          setConvertedFile({ blob: docxBlob, fileName });
          setSuccess(true);
          console.log("PDF converted successfully!");
          console.log("File name:", fileName);
          console.log("Blob type:", docxBlob.type);
          console.log("Blob size:", docxBlob.size, "bytes");
        };

        fileReader.onerror = () => {
          setError("Lỗi đọc file PDF!");
          setLoading(false);
        };

        fileReader.readAsArrayBuffer(file);
      } else {
        // OCR method - Convert PDF to images first, then OCR
        const fileReader = new FileReader();
        fileReader.onload = async () => {
          try {
            const typedArray = new Uint8Array(fileReader.result as ArrayBuffer);
            const pdf = await pdfjsLib.getDocument(typedArray).promise;

            const allLines: Array<{
              text: string;
              isHeading: boolean;
              bbox?: { x0: number; y0: number; x1: number; y1: number };
            }> = [];
            const totalPages = pdf.numPages;

            // Initialize progress
            setOcrProgress({ current: 0, total: totalPages, pageProgress: 0 });

            // Process each page
            for (let pageNum = 1; pageNum <= totalPages; pageNum++) {
              const page = await pdf.getPage(pageNum);
              const viewport = page.getViewport({ scale: 2.0 }); // Higher scale for better OCR

              // Create canvas to render PDF page as image
              const canvas = document.createElement("canvas");
              const context = canvas.getContext("2d");
              canvas.height = viewport.height;
              canvas.width = viewport.width;

              // Render PDF page to canvas
              await page.render({
                canvasContext: context!,
                viewport: viewport,
                canvas: canvas,
              }).promise;

              // Convert canvas to image data for OCR
              const imageData = canvas.toDataURL("image/png");

              // Perform OCR on this page
              const { data } = await Tesseract.recognize(imageData, "vie", {
                logger: (m) => {
                  if (m.status === "recognizing text") {
                    const pageProgress = Math.round(m.progress * 100);
                    setOcrProgress({
                      current: pageNum,
                      total: totalPages,
                      pageProgress,
                    });
                    console.log(
                      `Page ${pageNum}/${totalPages}: ${pageProgress}%`
                    );
                  }
                },
              });

              // Parse hOCR XML to extract structured text
              if (data.hocr) {
                const pageLines = parseHOCR(data.hocr);
                allLines.push(...pageLines);
              } else {
                // Fallback to regular text if hOCR is not available
                const lines = data.text
                  .split("\n")
                  .filter((line) => line.trim());
                lines.forEach((line) => {
                  allLines.push({ text: line.trim(), isHeading: false });
                });
              }

              // Clean up canvas
              canvas.remove();
            }

            // Create Word document with structured content
            const docChildren = allLines.map((line) => {
              if (line.isHeading) {
                return new Paragraph({
                  text: line.text,
                  heading: HeadingLevel.HEADING_1,
                  spacing: {
                    before: 400,
                    after: 200,
                  },
                });
              } else {
                return new Paragraph({
                  text: line.text,
                  spacing: {
                    after: 200,
                  },
                });
              }
            });

            const doc = new Document({
              sections: [
                {
                  children: docChildren,
                },
              ],
            });

            const blob = await Packer.toBlob(doc);
            const fileName = file.name.replace(/\.pdf$/i, ".docx");

            // Ensure the blob has correct MIME type
            const docxBlob = new Blob([blob], {
              type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            });

            setConvertedFile({ blob: docxBlob, fileName });
            setSuccess(true);
            console.log("OCR conversion completed successfully!");
            console.log("File name:", fileName);
            console.log("Blob type:", docxBlob.type);
            console.log("Blob size:", docxBlob.size, "bytes");
          } catch (err) {
            console.error("OCR Error:", err);
            setError("Lỗi OCR! Vui lòng thử lại với file PDF khác.");
          } finally {
            setLoading(false);
          }
        };

        fileReader.onerror = () => {
          setError("Lỗi đọc file PDF cho OCR!");
          setLoading(false);
        };

        fileReader.readAsArrayBuffer(file);
      }
    } catch (error) {
      console.error("Error converting PDF:", error);
      setError(
        `Lỗi chuyển đổi PDF: ${
          error instanceof Error ? error.message : "Unknown error"
        }`
      );
    } finally {
      if (processingMode === "text") {
        setLoading(false);
      }
    }
  };

  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setDragActive(false);
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      handleFile(e.dataTransfer.files[0]);
    }
  };

  const handleChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files[0]) {
      handleFile(e.target.files[0]);
    }
  };

  const handleDownload = () => {
    if (convertedFile) {
      // Ensure proper MIME type for DOCX
      const blob = new Blob([convertedFile.blob], {
        type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      });

      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = convertedFile.fileName;
      link.style.display = "none";
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      URL.revokeObjectURL(url);
    }
  };

  const handleReset = () => {
    setError(null);
    setSuccess(false);
    setConvertedFile(null);
    setLoading(false);
    setOcrProgress({ current: 0, total: 0, pageProgress: 0 });
  };

  return (
    <div className="min-h-screen bg-gradient-to-br from-slate-900 via-purple-900 to-slate-900 text-white relative overflow-hidden">
      {/* Background decoration */}
      <div className="absolute inset-0 opacity-20">
        <div
          className="w-full h-full"
          style={{
            backgroundImage: `url("data:image/svg+xml,%3Csvg width='60' height='60' viewBox='0 0 60 60' xmlns='http://www.w3.org/2000/svg'%3E%3Cg fill='none' fill-rule='evenodd'%3E%3Cg fill='%239C92AC' fill-opacity='0.05'%3E%3Ccircle cx='30' cy='30' r='2'/%3E%3C/g%3E%3C/g%3E%3C/svg%3E")`,
            backgroundRepeat: "repeat",
          }}
        ></div>
      </div>

      <div className="relative z-10 flex flex-col items-center justify-center min-h-screen p-4">
        {/* Header */}
        <div className="text-center mb-8">
          <h1 className="text-4xl md:text-5xl font-bold bg-gradient-to-r from-blue-400 via-purple-400 to-pink-400 bg-clip-text text-transparent mb-4">
            PDF to Word Converter cho Chinh
          </h1>
          <p className="text-gray-300 text-lg max-w-2xl mb-6">
            Chuyển đổi file PDF sang Word một cách nhanh chóng và dễ dàng
          </p>

          {/* Processing Mode Selection */}
          <div className="flex justify-center mb-6">
            <div className="bg-gray-800/50 backdrop-blur-sm rounded-xl p-1 border border-gray-700/50">
              <button
                onClick={() => setProcessingMode("text")}
                className={`px-4 py-2 rounded-lg transition-all duration-300 ${
                  processingMode === "text"
                    ? "bg-blue-500 text-white shadow-lg"
                    : "text-gray-300 hover:text-white hover:bg-gray-700/50"
                }`}
              >
                <svg
                  className="w-4 h-4 inline mr-2"
                  fill="currentColor"
                  viewBox="0 0 20 20"
                >
                  <path
                    fillRule="evenodd"
                    d="M4 4a2 2 0 012-2h4.586A2 2 0 0112 2.586L15.414 6A2 2 0 0116 7.414V16a2 2 0 01-2 2H6a2 2 0 01-2-2V4zm2 6a1 1 0 011-1h6a1 1 0 110 2H7a1 1 0 01-1-1zm1 3a1 1 0 100 2h6a1 1 0 100-2H7z"
                    clipRule="evenodd"
                  />
                </svg>
                Trích xuất văn bản
              </button>
              <button
                onClick={() => setProcessingMode("ocr")}
                className={`px-4 py-2 rounded-lg transition-all duration-300 ${
                  processingMode === "ocr"
                    ? "bg-purple-500 text-white shadow-lg"
                    : "text-gray-300 hover:text-white hover:bg-gray-700/50"
                }`}
              >
                <svg
                  className="w-4 h-4 inline mr-2"
                  fill="currentColor"
                  viewBox="0 0 20 20"
                >
                  <path
                    fillRule="evenodd"
                    d="M4 3a2 2 0 00-2 2v10a2 2 0 002 2h12a2 2 0 002-2V5a2 2 0 00-2-2H4zm12 12H4l4-8 3 6 2-4 3 6z"
                    clipRule="evenodd"
                  />
                </svg>
                OCR (Nhận dạng hình ảnh)
              </button>
            </div>
          </div>

          <div className="text-sm text-gray-400 max-w-md mx-auto">
            {processingMode === "text"
              ? "Trích xuất văn bản từ PDF có thể chỉnh sửa được (nhanh hơn)"
              : "Sử dụng OCR để nhận dạng văn bản từ hình ảnh PDF (chậm hơn nhưng chính xác hơn)"}
          </div>
        </div>

        {/* Error Message */}
        {error && (
          <div className="mb-6 p-4 bg-red-500/20 border border-red-500/30 text-red-100 rounded-xl max-w-md text-center backdrop-blur-sm shadow-lg">
            <div className="flex items-center justify-center mb-2">
              <svg
                className="w-6 h-6 mr-2"
                fill="currentColor"
                viewBox="0 0 20 20"
              >
                <path
                  fillRule="evenodd"
                  d="M18 10a8 8 0 11-16 0 8 8 0 0116 0zm-7 4a1 1 0 11-2 0 1 1 0 012 0zm-1-9a1 1 0 00-1 1v4a1 1 0 102 0V6a1 1 0 00-1-1z"
                  clipRule="evenodd"
                />
              </svg>
              <span className="font-semibold">Lỗi</span>
            </div>
            <p>{error}</p>
          </div>
        )}

        {/* Success Message */}
        {success && convertedFile && (
          <div className="mb-8 p-6 bg-green-500/20 border border-green-500/30 text-green-100 rounded-2xl max-w-lg text-center backdrop-blur-sm shadow-2xl">
            <div className="flex items-center justify-center mb-4">
              <div className="w-16 h-16 bg-green-500/30 rounded-full flex items-center justify-center">
                <svg
                  className="w-8 h-8 text-green-400"
                  fill="currentColor"
                  viewBox="0 0 20 20"
                >
                  <path
                    fillRule="evenodd"
                    d="M16.707 5.293a1 1 0 010 1.414l-8 8a1 1 0 01-1.414 0l-4-4a1 1 0 011.414-1.414L8 12.586l7.293-7.293a1 1 0 011.414 0z"
                    clipRule="evenodd"
                  />
                </svg>
              </div>
            </div>
            <h3 className="text-xl font-bold mb-2 text-green-300">
              Chuyển đổi thành công!
            </h3>
            <p className="mb-6 text-green-200">
              File Word đã sẵn sàng để tải xuống
            </p>
            <div className="flex flex-col sm:flex-row gap-3 justify-center">
              <button
                onClick={handleDownload}
                className="px-6 py-3 bg-gradient-to-r from-blue-500 to-blue-600 hover:from-blue-600 hover:to-blue-700 rounded-xl transition-all duration-300 transform hover:scale-105 shadow-lg font-semibold flex items-center justify-center"
              >
                <svg
                  className="w-5 h-5 mr-2"
                  fill="currentColor"
                  viewBox="0 0 20 20"
                >
                  <path
                    fillRule="evenodd"
                    d="M3 17a1 1 0 011-1h12a1 1 0 110 2H4a1 1 0 01-1-1zm3.293-7.707a1 1 0 011.414 0L9 10.586V3a1 1 0 112 0v7.586l1.293-1.293a1 1 0 111.414 1.414l-3 3a1 1 0 01-1.414 0l-3-3a1 1 0 010-1.414z"
                    clipRule="evenodd"
                  />
                </svg>
                Tải xuống {convertedFile.fileName}
              </button>
              <button
                onClick={handleReset}
                className="px-6 py-3 bg-gradient-to-r from-gray-600 to-gray-700 hover:from-gray-700 hover:to-gray-800 rounded-xl transition-all duration-300 transform hover:scale-105 shadow-lg font-semibold flex items-center justify-center"
              >
                <svg
                  className="w-5 h-5 mr-2"
                  fill="currentColor"
                  viewBox="0 0 20 20"
                >
                  <path
                    fillRule="evenodd"
                    d="M4 2a1 1 0 011 1v2.101a7.002 7.002 0 0111.601 2.566 1 1 0 11-1.885.666A5.002 5.002 0 005.999 7H9a1 1 0 010 2H4a1 1 0 01-1-1V3a1 1 0 011-1zm.008 9.057a1 1 0 011.276.61A5.002 5.002 0 0014.001 13H11a1 1 0 110-2h5a1 1 0 011 1v5a1 1 0 11-2 0v-2.101a7.002 7.002 0 01-11.601-2.566 1 1 0 01.61-1.276z"
                    clipRule="evenodd"
                  />
                </svg>
                Chuyển đổi file khác
              </button>
            </div>
          </div>
        )}

        {/* Upload Area */}
        {!success && (
          <div
            onDragOver={(e) => {
              e.preventDefault();
              setDragActive(true);
            }}
            onDragLeave={() => setDragActive(false)}
            onDrop={handleDrop}
            className={`w-full max-w-2xl h-80 border-2 border-dashed rounded-2xl flex items-center justify-center cursor-pointer transition-all duration-300 transform ${
              dragActive
                ? "border-blue-400 bg-blue-500/20 scale-105 shadow-2xl"
                : "border-gray-500/50 bg-white/5 hover:bg-white/10 hover:border-gray-400"
            } backdrop-blur-sm`}
          >
            <label className="flex flex-col items-center justify-center w-full h-full p-8">
              <input
                type="file"
                accept="application/pdf"
                onChange={handleChange}
                hidden
              />
              {loading ? (
                <div className="text-center">
                  <div className="relative mb-6">
                    <div className="w-16 h-16 border-4 border-blue-500/30 border-t-blue-500 rounded-full animate-spin mx-auto"></div>
                    <div className="absolute inset-0 flex items-center justify-center">
                      <svg
                        className="w-6 h-6 text-blue-400"
                        fill="currentColor"
                        viewBox="0 0 20 20"
                      >
                        <path
                          fillRule="evenodd"
                          d="M4 2a1 1 0 011 1v2.101a7.002 7.002 0 0111.601 2.566 1 1 0 11-1.885.666A5.002 5.002 0 005.999 7H9a1 1 0 010 2H4a1 1 0 01-1-1V3a1 1 0 011-1zm.008 9.057a1 1 0 011.276.61A5.002 5.002 0 0014.001 13H11a1 1 0 110-2h5a1 1 0 011 1v5a1 1 0 11-2 0v-2.101a7.002 7.002 0 01-11.601-2.566 1 1 0 01.61-1.276z"
                          clipRule="evenodd"
                        />
                      </svg>
                    </div>
                  </div>
                  <p className="text-lg font-semibold text-blue-300 animate-pulse">
                    {processingMode === "text"
                      ? "Đang trích xuất văn bản..."
                      : "Đang nhận dạng văn bản (OCR)..."}
                  </p>
                  <p className="text-sm text-gray-400 mt-2">
                    {processingMode === "text"
                      ? "Vui lòng chờ trong giây lát"
                      : "Đang phân tích cấu trúc văn bản và tạo heading/paragraph..."}
                  </p>
                  {processingMode === "ocr" && ocrProgress.total > 0 && (
                    <div className="mt-4 w-full max-w-xs mx-auto">
                      <div className="flex justify-between text-xs text-gray-400 mb-1">
                        <span>
                          Trang {ocrProgress.current}/{ocrProgress.total}
                        </span>
                        <span>{ocrProgress.pageProgress}%</span>
                      </div>
                      <div className="w-full bg-gray-700 rounded-full h-2">
                        <div
                          className="bg-gradient-to-r from-purple-500 to-blue-500 h-2 rounded-full transition-all duration-300"
                          style={{
                            width: `${
                              ((ocrProgress.current - 1) / ocrProgress.total +
                                ocrProgress.pageProgress /
                                  100 /
                                  ocrProgress.total) *
                              100
                            }%`,
                          }}
                        ></div>
                      </div>
                    </div>
                  )}
                </div>
              ) : (
                <div className="text-center">
                  <div className="w-20 h-20 bg-gradient-to-br from-blue-500/20 to-purple-500/20 rounded-2xl flex items-center justify-center mb-6 mx-auto">
                    <svg
                      className="w-10 h-10 text-blue-400"
                      fill="currentColor"
                      viewBox="0 0 20 20"
                    >
                      <path
                        fillRule="evenodd"
                        d="M4 4a2 2 0 012-2h4.586A2 2 0 0112 2.586L15.414 6A2 2 0 0116 7.414V16a2 2 0 01-2 2H6a2 2 0 01-2-2V4zm2 6a1 1 0 011-1h6a1 1 0 110 2H7a1 1 0 01-1-1zm1 3a1 1 0 100 2h6a1 1 0 100-2H7z"
                        clipRule="evenodd"
                      />
                    </svg>
                  </div>
                  <h3 className="text-xl font-semibold mb-2 text-gray-200">
                    {dragActive
                      ? "Thả file PDF vào đây"
                      : "Kéo thả file PDF vào đây"}
                  </h3>
                  <p className="text-gray-400 mb-4">
                    hoặc{" "}
                    <span className="text-blue-400 font-semibold">
                      click để chọn file
                    </span>
                  </p>
                  <div className="text-xs text-gray-500 bg-gray-800/50 rounded-lg px-3 py-2 inline-block">
                    Hỗ trợ file PDF tối đa 10MB
                  </div>
                </div>
              )}
            </label>
          </div>
        )}
      </div>
    </div>
  );
}

export default App;
