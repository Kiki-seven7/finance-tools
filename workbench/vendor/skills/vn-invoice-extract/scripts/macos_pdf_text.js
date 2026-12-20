// macOS 原生 PDF 文本提取回退（JXA / osascript 调用）。
// 用法: osascript -l JavaScript macos_pdf_text.js <input.pdf> <临时文件前缀>
// 输出 JSON:
//   {ok:true, method:"pdfkit", pageCount:N, text:"..."}           有文本层：PDFKit 直接取文本
//   {ok:true, method:"ocr", pages:[{page, items:[{t,x,y,w,h}]}]}  扫描件：渲染页面 + Vision OCR（坐标供 Python 侧按行重组）
//   {ok:false, error:"..."}
ObjC.import('Vision');
ObjC.import('AppKit');
ObjC.import('PDFKit');
ObjC.import('Foundation');

function run(argv) {
  var path = argv[0] || '';
  var tmpBase = argv[1] || '/tmp/vn_pdf_ocr';
  var doc = $.PDFDocument.alloc.initWithURL($.NSURL.fileURLWithPath(path));
  if (!doc || doc.isNil()) {
    return JSON.stringify({ok: false, error: 'PDFKit 无法打开该 PDF'});
  }
  var pageCount = doc.pageCount;
  var s = doc.string;
  var text = (s && !s.isNil()) ? ObjC.unwrap(s) : '';
  // PDFKit 可能用换页符分页
  text = text.replace(/\u000c/g, '\n').replace(/\r\n?/g, '\n').trim();
  if (text.length > 0) {
    return JSON.stringify({ok: true, method: 'pdfkit', pageCount: pageCount, text: text});
  }

  // 无文本层（扫描件）：逐页渲染为 PNG，再用 Vision OCR 识别
  if (typeof $.VNRecognizeTextRequest === 'undefined' || !$.VNRecognizeTextRequest) {
    return JSON.stringify({ok: false, error: '系统 Vision 框架不可用'});
  }
  var pages = [];
  for (var p = 0; p < pageCount; p++) {
    var page = doc.pageAtIndex(p);
    var box = page.boundsForBox(0);
    var w = 1600;
    var h = Math.max(1, Math.round(w * box.size.height / Math.max(1, box.size.width)));
    var img = page.thumbnailOfSizeForBox($.NSMakeSize(w, h), 0);
    var tiff = img.TIFFRepresentation;
    var rep = $.NSBitmapImageRep.imageRepWithData(tiff);
    var png = rep.representationUsingTypeProperties($.NSBitmapImageFileTypePNG, $());
    var pngPath = tmpBase + '-' + p + '.png';
    png.writeToFileAtomically(pngPath, true);

    var req = $.VNRecognizeTextRequest.alloc.init;
    req.recognitionLevel = 0; // accurate
    req.usesLanguageCorrection = true;
    try { req.recognitionLanguages = ['vi-VN', 'en-US']; } catch (e) {}
    var handler = $.VNImageRequestHandler.alloc.initWithURLOptions($.NSURL.fileURLWithPath(pngPath), $());
    var err = Ref();
    var ok = handler.performRequestsError($.NSArray.arrayWithObject(req), err);
    var items = [];
    if (ok) {
      var results = req.results;
      var n = results.count;
      for (var i = 0; i < n; i++) {
        var obs = results.objectAtIndex(i);
        var cand = obs.topCandidates(1);
        if (cand.count > 0) {
          var b = obs.boundingBox;
          items.push({
            t: ObjC.unwrap(cand.objectAtIndex(0).string),
            x: Number(b.origin.x),
            y: Number(b.origin.y),
            w: Number(b.size.width),
            h: Number(b.size.height)
          });
        }
      }
    }
    pages.push({page: p + 1, items: items});
  }
  return JSON.stringify({ok: true, method: 'ocr', pages: pages});
}
