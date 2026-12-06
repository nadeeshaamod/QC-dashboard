const MAX_FILE_BYTES = 15 * 1024 * 1024;
const MAX_REDIRECTS = 6;

function isAllowedHost(hostname) {
  const host = hostname.toLowerCase();
  return host === "1drv.ms" ||
    host === "onedrive.live.com" ||
    host.endsWith(".onedrive.live.com") ||
    host === "sharepoint.com" ||
    host.endsWith(".sharepoint.com") ||
    host === "1drv.com" ||
    host.endsWith(".1drv.com") ||
    host === "live.com" ||
    host.endsWith(".live.com");
}

function jsonResponse(statusCode, message) {
  return {
    statusCode,
    headers: {
      "content-type": "application/json; charset=utf-8",
      "cache-control": "no-store"
    },
    body: JSON.stringify({ message })
  };
}

async function readLimitedBody(response) {
  const contentLength = Number(response.headers.get("content-length"));
  if (Number.isFinite(contentLength) && contentLength > MAX_FILE_BYTES) {
    throw new Error("The workbook is larger than the 15 MB download limit.");
  }

  const reader = response.body.getReader();
  const chunks = [];
  let totalBytes = 0;
  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    totalBytes += value.byteLength;
    if (totalBytes > MAX_FILE_BYTES) {
      await reader.cancel();
      throw new Error("The workbook is larger than the 15 MB download limit.");
    }
    chunks.push(Buffer.from(value));
  }
  return Buffer.concat(chunks, totalBytes);
}

exports.handler = async event => {
  if (event.httpMethod !== "GET") {
    return jsonResponse(405, "Only GET requests are supported.");
  }

  let workbookUrl;
  try {
    workbookUrl = new URL(event.queryStringParameters?.url || "");
    if (workbookUrl.protocol !== "https:" || !isAllowedHost(workbookUrl.hostname)) {
      return jsonResponse(400, "Use a public HTTPS OneDrive or SharePoint workbook link.");
    }
    if (workbookUrl.hostname.toLowerCase() === "1drv.ms") {
      workbookUrl.searchParams.set("download", "1");
    }
  } catch (error) {
    return jsonResponse(400, "A valid OneDrive or SharePoint workbook URL is required.");
  }

  try {
    let response;
    for (let redirectCount = 0; redirectCount <= MAX_REDIRECTS; redirectCount += 1) {
      response = await fetch(workbookUrl, {
        redirect: "manual",
        signal: AbortSignal.timeout(20000),
        headers: { accept: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, application/vnd.ms-excel, text/csv, application/octet-stream" }
      });

      if (![301, 302, 303, 307, 308].includes(response.status)) break;
      const location = response.headers.get("location");
      if (!location) return jsonResponse(502, "OneDrive returned a redirect without a destination.");
      workbookUrl = new URL(location, workbookUrl);
      if (workbookUrl.protocol !== "https:" || !isAllowedHost(workbookUrl.hostname)) {
        return jsonResponse(502, "OneDrive redirected to an unsupported download host.");
      }
      if (redirectCount === MAX_REDIRECTS) {
        return jsonResponse(502, "OneDrive redirected too many times to download the workbook.");
      }
    }

    if (!response?.ok) {
      if (response?.status === 401 || response?.status === 403) {
        return jsonResponse(response.status, "OneDrive denied the download. This link may require Microsoft sign-in; scheduled sync needs an Anyone-with-the-link view link, if your organization's sharing policy allows it.");
      }
      return jsonResponse(response?.status || 502, `OneDrive returned HTTP ${response?.status || "an unknown error"}.`);
    }
    const contentType = response.headers.get("content-type") || "application/octet-stream";
    if (contentType.toLowerCase().includes("text/html")) {
      await response.body?.cancel();
      return jsonResponse(403, "This OneDrive link requires a Microsoft sign-in. Scheduled sync needs an Anyone-with-the-link view link, if your organization's sharing policy allows it.");
    }
    const workbook = await readLimitedBody(response);
    if (!workbook.length) return jsonResponse(502, "OneDrive returned an empty workbook.");

    return {
      statusCode: 200,
      headers: {
        "content-type": contentType,
        "cache-control": "no-store",
        "content-disposition": "attachment; filename=\"workbook.xlsx\""
      },
      isBase64Encoded: true,
      body: workbook.toString("base64")
    };
  } catch (error) {
    console.error("OneDrive workbook download failed.", error);
    return jsonResponse(502, error.name === "TimeoutError"
      ? "The OneDrive download timed out. Try again."
      : error.message || "Could not download the workbook from OneDrive.");
  }
};
