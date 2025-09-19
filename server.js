const express = require("express");
const axios = require("axios");
require("dotenv").config();
const ExcelJS = require("exceljs");
const multer = require("multer");
const { BlobServiceClient } = require("@azure/storage-blob");

const app = express();
app.use(express.json());

// receipts 컨테이너
const blobServiceClient = BlobServiceClient.fromConnectionString(
  process.env.AZURE_STORAGE_CONNECTION_STRING
);
const receiptsContainer = blobServiceClient.getContainerClient("receipts");

const upload = multer({ storage: multer.memoryStorage() });



// Blob stream helper
async function streamToBuffer(readableStream) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    readableStream.on("data", (data) => chunks.push(data));
    readableStream.on("end", () => resolve(Buffer.concat(chunks)));
    readableStream.on("error", reject);
  });
}

// 여러 파일 OCR → 지출결의서 작성
app.post("/api/receiptocr", async (req, res) => {
  console.log("/api/receiptocr");
  try {
    const { keyword, month } = req.body;

    if (!keyword || !month) {
      console.log("keyword와 month(1~12)가 필요합니다.");
      return res
        .status(400)
        .json({ error: "keyword와 month(1~12)가 필요합니다." });
    }

    const allowedExtensions = [".jpg", ".jpeg", ".png", ".pdf"];
    const matchedFiles = [];

    // 1. 조건에 맞는 Blob 파일 검색
    for await (const blob of receiptsContainer.listBlobsFlat({
      includeMetadata: true,
    })) {
      const createdOn = blob.properties.createdOn || blob.properties.lastModified;
      if (!createdOn) continue;

      const blobMonth = new Date(createdOn).getMonth() + 1;
      const isReceiptFile = allowedExtensions.some((ext) =>
        blob.name.toLowerCase().endsWith(ext)
      );

      if (blobMonth === parseInt(month, 10) && blob.name.includes(keyword) && isReceiptFile) {
        matchedFiles.push(blob.name);
      }
    }

    if (matchedFiles.length === 0) {
      console.log(`${month}월에 '${keyword}'이(가) 포함된 파일을 찾을 수 없습니다.`);
      return res.status(404).json({
        error: `${month}월에 '${keyword}'이(가) 포함된 파일을 찾을 수 없습니다.`,
      });
    }

    // 2. 템플릿 불러오기
    const templateBlob = receiptsContainer.getBlobClient("지출결의서.xlsx");
    const downloadResponse = await templateBlob.download();
    const buffer = await streamToBuffer(downloadResponse.readableStreamBody);

    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(buffer);
    const worksheet = workbook.worksheets[0];

    // 3. 각 파일 OCR → 한 줄씩 작성
    let sum = 0;
    let rowIndex = 7; // 예: 7행부터 시작
    for (const fileName of matchedFiles) {
      const blobClient = receiptsContainer.getBlobClient(fileName);
      const sasUrl = `${blobClient.url}?${process.env.STORAGE_SAS_TOKEN}`;

      // OCR 호출
      const endpoint = process.env.FORM_RECOGNIZER_ENDPOINT;
      const apiKey = process.env.FORM_RECOGNIZER_KEY;
      const analyzeUrl = `${endpoint}/formrecognizer/documentModels/prebuilt-receipt:analyze?api-version=2023-07-31`;

      const analyzeResponse = await axios.post(
        analyzeUrl,
        { urlSource: sasUrl },
        {
          headers: {
            "Ocp-Apim-Subscription-Key": apiKey,
            "Content-Type": "application/json",
          },
        }
      );

      const operationLocation = analyzeResponse.headers["operation-location"];
      let result;
      for (let i = 0; i < 10; i++) {
        await new Promise((r) => setTimeout(r, 2000));
        const getResult = await axios.get(operationLocation, {
          headers: { "Ocp-Apim-Subscription-Key": apiKey },
        });
        if (getResult.data.status === "succeeded") {
          result = getResult.data;
          break;
        }
      }

      const doc = result?.analyzeResult?.documents?.[0];
      
      // console.log("===== OCR Fields =====");
      // console.log(JSON.stringify(doc?.fields, null, 2));


      let total = doc?.fields?.Total?.valueNumber ?? null;
      if (typeof total === "number" && total < 0) {
        total = Math.abs(total); // 음수를 양수로 변환
      }
      const transactionDate = doc?.fields?.TransactionDate?.valueDate ?? null;
      if (transactionDate) {
        const dateObj = new Date(transactionDate);
        worksheet.getCell(`A${rowIndex}`).value = dateObj;
        worksheet.getCell(`A${rowIndex}`).numFmt = "MM/DD"; // 06/10 형태
      }

      const merchantName = doc?.fields?.MerchantName?.valueString || "";
      let itemDesc = "";
      if (Array.isArray(doc?.fields?.Items?.valueArray)) {
        itemDesc = doc.fields.Items.valueArray
          .map(it => it.valueObject?.Description?.valueString || "")
          .join(" ");
      }

      // 적요 분류
      const textForClassify = merchantName + " " + itemDesc;
      const purpose = classifyPurpose(textForClassify);
      worksheet.getCell(`B${rowIndex}`).value = purpose;

      worksheet.getCell(`C${rowIndex}`).value = total;
      sum += total ?? 0;
      rowIndex++;
    }

    worksheet.getCell("C24").value = sum;

    // 마지막 줄에 오늘 날짜
    worksheet.getCell(`A26`).value = new Date()
      .toISOString()
      .split("T")[0];

    // 4. 결과 파일 업로드
    const outputName = `지출결의서_${keyword}_${month}월_${Date.now()}.xlsx`;
    const blockBlobClient = receiptsContainer.getBlockBlobClient(outputName);

    const outBuffer = await workbook.xlsx.writeBuffer();
    await blockBlobClient.uploadData(outBuffer);

    const fileUrl = blockBlobClient.url + "?" + process.env.STORAGE_SAS_TOKEN;

    res.json({
      message: "여러 OCR + 지출결의서 생성 완료",
      keyword,
      month,
      total : sum,
      count: matchedFiles.length,
      fileUrl,
    });
  } catch (err) {
    console.error("에러:", err.message);
    res.status(500).json({ error: "실패", details: err.message });
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Server running on port ${PORT}`));

// ----------------------
// 업로드만 하는 API
// ----------------------
app.post("/uploads", upload.single("file"), async (req, res) => {
  console.log(`/upload !!`);
  try {
    // 1. Blob 업로드
    const blobName = Date.now() + "-" + req.file.originalname;
    const blockBlobClient = receiptsContainer.getBlockBlobClient(blobName);

    await blockBlobClient.upload(req.file.buffer, req.file.size);

    const fileUrl = `${blockBlobClient.url}?${process.env.STORAGE_SAS_TOKEN}`;

    res.json({
      message: "업로드 성공",
      fileUrl,
    });
  } catch (err) {
    console.error("오류:", err.message);
    res.status(500).json({ error: "업로드 실패", details: err.message });
  }
});

// Blob에서 월 + 이름으로 문서 검색
app.get("/api/receiptocr-search", async (req, res) => {
  try {
    const keyword = req.query.keyword || "방은지";
    const month = parseInt(req.query.month, 10); // 예: 9

    if (!month || month < 1 || month > 12) {
      return res.status(400).json({ error: "유효한 month(1~12)를 입력하세요." });
    }
    const allowedExtensions = [".jpg", ".jpeg", ".png", ".pdf"];
    const matchedFiles = [];

    // 컨테이너 안의 Blob 파일들 순회
    for await (const blob of receiptsContainer.listBlobsFlat({ includeMetadata: true })) {
      const createdOn = blob.properties.createdOn || blob.properties.lastModified;
      if (!createdOn) continue;

      const blobMonth = new Date(createdOn).getMonth() + 1; // JS는 0~11
      const isReceiptFile = allowedExtensions.some((ext) =>
        blob.name.toLowerCase().endsWith(ext)
      );

      if (blobMonth === month && blob.name.includes(keyword) && isReceiptFile) {
        matchedFiles.push({
          fileName: blob.name,
          createdOn,
        });
      }
    }

    if (matchedFiles.length === 0) {
      return res.status(404).json({
        error: `${month}월에 '${keyword}'이(가) 포함된 파일을 찾을 수 없습니다.`,
      });
    }

    res.json({
      message: "월 + 키워드 검색 성공",
      keyword,
      month,
      count: matchedFiles.length,
      files: matchedFiles,
    });
  } catch (err) {
    console.error("검색 오류:", err.message);
    res.status(500).json({ error: "검색 실패", details: err.message });
  }
});

function classifyPurpose(text) {
  const foodKeywords = ["식당", "음식", "식비", "점심", "저녁", "국수", "김밥", "라면", "카페", "한식"];
  const transportKeywords = ["택시", "버스", "지하철", "교통", "기차", "KTX", "고속", "주차"];

  if (foodKeywords.some(k => text.includes(k))) {
    return "식대";
  } else if (transportKeywords.some(k => text.includes(k))) {
    return "교통";
  } else {
    return "기타";
  }
}
