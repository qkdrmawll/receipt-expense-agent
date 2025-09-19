const axios = require("axios");

module.exports = async function (context, req) {
  context.log("✅ receiptOcr function called!");

  try {
    const endpoint = process.env.FORM_RECOGNIZER_ENDPOINT;
    const apiKey = process.env.FORM_RECOGNIZER_KEY;

    const imageUrl =
      req.body?.url ||
      "https://raw.githubusercontent.com/Azure-Samples/cognitive-services-REST-api-samples/master/curl/form-recognizer/contoso-receipt.png";

    const analyzeUrl = `${endpoint}/formrecognizer/documentModels/prebuilt-receipt:analyze?api-version=2023-07-31`;

    // 1. 분석 요청
    const analyzeResponse = await axios.post(
      analyzeUrl,
      { urlSource: imageUrl },
      {
        headers: {
          "Ocp-Apim-Subscription-Key": apiKey,
          "Content-Type": "application/json",
        },
      }
    );

    const operationLocation = analyzeResponse.headers["operation-location"];

    // 2. 결과가 준비될 때까지 폴링
    let result;
    for (let i = 0; i < 10; i++) {
      await new Promise((resolve) => setTimeout(resolve, 2000));
      const getResult = await axios.get(operationLocation, {
        headers: { "Ocp-Apim-Subscription-Key": apiKey },
      });

      if (getResult.data.status === "succeeded") {
        result = getResult.data;
        break;
      } else if (getResult.data.status === "failed") {
        throw new Error("OCR 분석 실패");
      }
    }

    if (!result) throw new Error("결과를 가져오지 못했습니다.");

    const doc = result?.analyzeResult?.documents?.[0];

    // 총액과 날짜만 추출
    const total = doc?.fields?.Total?.valueNumber || null;
    const transactionDate = doc?.fields?.TransactionDate?.valueDate || null;

    context.log("total:", total);
    context.log("transactionDate:", transactionDate);

    context.res = {
      status: 200,
      body: {
        message: "OCR 호출 성공 ✅",
        total,
        transactionDate,
      },
    };
  } catch (err) {
    context.log.error("❌ OCR Error:", err.message);
    context.res = {
      status: 500,
      body: { error: "OCR 요청 실패", details: err.message },
    };
  }
};
