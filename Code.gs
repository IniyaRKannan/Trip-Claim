const GEMINI_MODEL = "gemini-3.1-flash-lite";

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const tripName = data.tripName || "Trip Claim";
    const recipientEmail = data.email;
    const files = data.files || [];

    if (!recipientEmail || files.length === 0) {
      return jsonResponse({ status: "error", message: "Missing email or files" });
    }

    const apiKey = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
    if (!apiKey) {
      return jsonResponse({ status: "error", message: "GEMINI_API_KEY not set in Script Properties" });
    }

    // 1. Extract date, category, vendor, and amount from each receipt
    const receipts = files.map((file) => {
      const info = extractReceiptDetails(file, apiKey);
      return {
        name: file.name,
        mimeType: file.mimeType || "image/jpeg",
        base64: file.base64,
        date: info.date || "Unknown_Date",
        category: info.category || "Other",
        vendor: info.vendor || "Unknown",
        amount: Number(info.amount) || 0
      };
    });

    // 2. Group FIRST by Date, THEN by Category
    const grouped = {};
    receipts.forEach((r) => {
      if (!grouped[r.date]) grouped[r.date] = {};
      if (!grouped[r.date][r.category]) grouped[r.date][r.category] = [];
      grouped[r.date][r.category].push(r);
    });

    const sortedDates = Object.keys(grouped).sort();
    const safeTripName = tripName.replace(/[^a-zA-Z0-9 _-]/g, "").trim() || "Trip_Claim";
    const attachments = [];
    const tempDocIds = [];

    // 3A. Build the SUMMARY PDF (1 separate PDF)
    const summaryDoc = DocumentApp.create(`${safeTripName}_Summary`);
    const summaryBody = summaryDoc.getBody();
    summaryBody.appendParagraph(`${tripName} — Summary`).setHeading(DocumentApp.ParagraphHeading.HEADING1);
    summaryBody.appendParagraph(`Generated: ${new Date().toDateString()}`);

    const tableRows = [["Date", "Category", "Receipts", "Subtotal"]];
    let grandTotal = 0;

    sortedDates.forEach((date) => {
      Object.keys(grouped[date]).sort().forEach((category) => {
        const items = grouped[date][category];
        const subtotal = items.reduce((sum, item) => sum + item.amount, 0);
        grandTotal += subtotal;
        tableRows.push([date, category, String(items.length), subtotal.toFixed(2)]);
      });
    });

    tableRows.push(["TOTAL", "", String(receipts.length), grandTotal.toFixed(2)]);
    summaryBody.appendTable(tableRows);
    summaryDoc.saveAndClose();

    tempDocIds.push(summaryDoc.getId());
    attachments.push(
      DriveApp.getFileById(summaryDoc.getId())
        .getAs(MimeType.PDF)
        .setName(`${safeTripName}_Summary.pdf`)
    );

    // 3B. Build a SEPARATE PDF for each Date + Category
    sortedDates.forEach((date) => {
      Object.keys(grouped[date]).sort().forEach((category) => {
        const items = grouped[date][category];
        const subtotal = items.reduce((sum, item) => sum + item.amount, 0);
        const safeDate = date.replace(/[^a-zA-Z0-9_-]/g, "_");
        const safeCategory = category.replace(/[^a-zA-Z0-9_-]/g, "_");
        const pdfTitle = `${safeDate}_${safeCategory}`;

        const doc = DocumentApp.create(pdfTitle);
        const body = doc.getBody();

        body.appendParagraph(`${tripName}`).setHeading(DocumentApp.ParagraphHeading.HEADING3);
        body.appendParagraph(`${date} — ${category}`).setHeading(DocumentApp.ParagraphHeading.HEADING1);
        body.appendParagraph(`Receipts: ${items.length} | Subtotal: ${subtotal.toFixed(2)}`);

        items.forEach((item, idx) => {
          body.appendParagraph(`${idx + 1}. ${item.vendor} — ${item.amount.toFixed(2)}`)
              .setHeading(DocumentApp.ParagraphHeading.HEADING3);

          const bytes = Utilities.base64Decode(item.base64);
          const blob = Utilities.newBlob(bytes, item.mimeType, item.name);
          const img = body.appendImage(blob);

          const maxWidth = 420;
          if (img.getWidth() > maxWidth) {
            const ratio = maxWidth / img.getWidth();
            img.setWidth(maxWidth);
            img.setHeight(Math.round(img.getHeight() * ratio));
          }
        });

        doc.saveAndClose();
        tempDocIds.push(doc.getId());
        attachments.push(
          DriveApp.getFileById(doc.getId())
            .getAs(MimeType.PDF)
            .setName(`${pdfTitle}.pdf`)
        );
      });
    });

    // 4. Send ONE email with all PDFs attached
    const fileList = attachments.map((a) => `- ${a.getName()}`).join("\n");
    MailApp.sendEmail({
      to: recipientEmail,
      subject: `TripClaim PDFs: ${tripName}`,
      body: `Attached are ${attachments.length} PDFs for "${tripName}" (${receipts.length} receipts, Total: ${grandTotal.toFixed(2)}):\n\n${fileList}`,
      attachments: attachments
    });

    // 5. Trash all temporary Google Docs so Drive stays clean
    tempDocIds.forEach((id) => {
      DriveApp.getFileById(id).setTrashed(true);
    });

    return jsonResponse({
      status: "success",
      receivedFiles: receipts.length,
      pdfCount: attachments.length,
      grandTotal: grandTotal
    });
  } catch (error) {
    return jsonResponse({ status: "error", message: error.toString() });
  }
}

function extractReceiptDetails(file, apiKey) {
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${GEMINI_MODEL}:generateContent?key=${apiKey}`;

  const payload = {
    contents: [{
      parts: [
        {
          text: "Extract the receipt date (YYYY-MM-DD), vendor name, total amount (number only), and category (one of: Food, Laundry, Taxi, Hotel, Travel, Other)."
        },
        {
          inlineData: {
            mimeType: file.mimeType || "image/jpeg",
            data: file.base64
          }
        }
      ]
    }],
    generationConfig: {
      responseMimeType: "application/json",
      responseSchema: {
        type: "OBJECT",
        properties: {
          date: { type: "STRING" },
          vendor: { type: "STRING" },
          amount: { type: "NUMBER" },
          category: {
            type: "STRING",
            enum: ["Food", "Laundry", "Taxi", "Hotel", "Travel", "Other"]
          }
        },
        required: ["date", "vendor", "amount", "category"]
      }
    }
  };

  const res = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const json = JSON.parse(res.getContentText());
  const text = json.candidates?.[0]?.content?.parts?.[0]?.text || "{}";
  return JSON.parse(text);
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
