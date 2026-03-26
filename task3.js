const { Document, Packer, Paragraph, TextRun, Table, TableRow,
        TableCell, HeadingLevel, AlignmentType, BorderStyle,
        WidthType, ShadingType, LevelFormat, PageBreak,
        Header, Footer, SimpleField } = require('docx');
const fs = require('fs');

const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };

function para(text, opts = {}) {
  return new Paragraph({
    spacing: { before: 80, after: 80 },
    children: [new TextRun({ text, size: 22, font: "Arial", ...opts })]
  });
}

function spacer() {
  return new Paragraph({ children: [new TextRun("")] });
}

function bullet(text) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { before: 40, after: 40 },
    children: [new TextRun({ text, size: 22, font: "Arial" })]
  });
}

function heading1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 360, after: 120 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: "2E75B6", space: 4 } },
    children: [new TextRun({ text, bold: true, size: 28, color: "1B3A6B", font: "Arial" })]
  });
}

function heading2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 240, after: 80 },
    children: [new TextRun({ text, bold: true, size: 24, color: "2E75B6", font: "Arial" })]
  });
}

function riskColor(r) {
  return r === "HIGH" ? "C00000" : r === "MEDIUM" ? "D06000" : "375623";
}

function riskBg(r) {
  return r === "HIGH" ? "FCE4E4" : r === "MEDIUM" ? "FFF3CD" : "E9F7EF";
}

function riskTable(num, title, risk, endpoint, description, impact, remediation) {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [2200, 7160],
    rows: [
      new TableRow({ children: [
        new TableCell({
          columnSpan: 2, borders,
          shading: { fill: "1B3A6B", type: ShadingType.CLEAR },
          margins: { top: 100, bottom: 100, left: 150, right: 150 },
          children: [new Paragraph({ children: [
            new TextRun({ text: "Risk " + num + ": " + title + "   ", bold: true, size: 24, color: "FFFFFF", font: "Arial" }),
            new TextRun({ text: "[" + risk + "]", bold: true, size: 24, color: risk === "HIGH" ? "FFB3B3" : risk === "MEDIUM" ? "FFE082" : "A8E6A3", font: "Arial" })
          ]})]
        })
      ]}),
      ...[
        ["Risk Level",      risk,        true],
        ["Endpoint",        endpoint,    false],
        ["Description",     description, false],
        ["Business Impact", impact,      false],
        ["Remediation",     remediation, false],
      ].map(function(row) {
        var label = row[0], value = row[1], isRisk = row[2];
        return new TableRow({ children: [
          new TableCell({
            borders, width: { size: 2200, type: WidthType.DXA },
            shading: { fill: "D5E8F0", type: ShadingType.CLEAR },
            margins: { top: 80, bottom: 80, left: 120, right: 120 },
            children: [new Paragraph({ children: [
              new TextRun({ text: label, bold: true, size: 22, font: "Arial" })
            ]})]
          }),
          new TableCell({
            borders, width: { size: 7160, type: WidthType.DXA },
            shading: { fill: isRisk ? riskBg(risk) : "FFFFFF", type: ShadingType.CLEAR },
            margins: { top: 80, bottom: 80, left: 120, right: 120 },
            children: [new Paragraph({ children: [
              new TextRun({ text: value, size: 22, font: "Arial", bold: isRisk, color: isRisk ? riskColor(risk) : "000000" })
            ]})]
          }),
        ]});
      })
    ]
  });
}

const doc = new Document({
  numbering: {
    config: [{
      reference: "bullets",
      levels: [{
        level: 0, format: LevelFormat.BULLET, text: "\u2022",
        alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720, hanging: 360 } } }
      }]
    }]
  },
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal",
        run: { size: 28, bold: true, font: "Arial", color: "1B3A6B" },
        paragraph: { spacing: { before: 360, after: 120 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal",
        run: { size: 24, bold: true, font: "Arial", color: "2E75B6" },
        paragraph: { spacing: { before: 240, after: 80 }, outlineLevel: 1 } },
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
      }
    },
    headers: {
      default: new Header({ children: [
        new Paragraph({
          border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: "2E75B6", space: 4 } },
          spacing: { before: 0, after: 120 },
          children: [
            new TextRun({ text: "API SECURITY RISK ANALYSIS REPORT", bold: true, size: 20, color: "1B3A6B", font: "Arial" }),
            new TextRun({ text: "   |   Future Interns   |   Confidential", size: 18, color: "888888", font: "Arial" }),
          ]
        })
      ]})
    },
    footers: {
      default: new Footer({ children: [
        new Paragraph({
          border: { top: { style: BorderStyle.SINGLE, size: 4, color: "2E75B6", space: 4 } },
          alignment: AlignmentType.CENTER,
          spacing: { before: 120, after: 0 },
          children: [
            new TextRun({ text: "Prepared by: Malebo Nkuna   |   Future Interns Cybersecurity Internship   |   Page ", size: 18, color: "888888", font: "Arial" }),
            new SimpleField({ instruction: "PAGE", cachedValue: "1" }),
          ]
        })
      ]})
    },
    children: [

      spacer(), spacer(), spacer(),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 480, after: 80 },
        children: [new TextRun({ text: "API SECURITY RISK ANALYSIS", bold: true, size: 52, color: "1B3A6B", font: "Arial" })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 80 },
        border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "2E75B6", space: 6 } },
        children: [new TextRun({ text: "Target: reqres.in (Public Demo API)", size: 26, color: "2E75B6", font: "Arial" })]
      }),
      spacer(),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [3000, 6360],
        rows: [
          ["Prepared By",    "Malebo Nkuna"],
          ["CIN ID",         "FIT/MAR26/CS7289"],
          ["Program",        "Future Interns - Cyber Security Internship"],
          ["Date",           "March 26, 2026"],
          ["Classification", "Confidential"],
          ["Task",           "Task 3 - FUTURE_CS_03"],
        ].map(function(row) {
          var label = row[0], value = row[1];
          return new TableRow({ children: [
            new TableCell({
              borders, width: { size: 3000, type: WidthType.DXA },
              shading: { fill: "1B3A6B", type: ShadingType.CLEAR },
              margins: { top: 100, bottom: 100, left: 150, right: 150 },
              children: [new Paragraph({ children: [
                new TextRun({ text: label, bold: true, size: 22, color: "FFFFFF", font: "Arial" })
              ]})]
            }),
            new TableCell({
              borders, width: { size: 6360, type: WidthType.DXA },
              margins: { top: 100, bottom: 100, left: 150, right: 150 },
              children: [new Paragraph({ children: [
                new TextRun({ text: value, size: 22, font: "Arial", bold: label === "Classification", color: label === "Classification" ? "C00000" : "000000" })
              ]})]
            }),
          ]});
        })
      }),
      new Paragraph({ children: [new PageBreak()] }),

      heading1("1. Executive Summary"),
      para("This report presents the findings of an API security risk analysis conducted on reqres.in - a publicly available REST API designed for testing and educational purposes. The assessment used the OWASP API Security Top 10 as a framework."),
      spacer(),
      para("A total of 5 security risks were identified including broken authentication, excessive data exposure, missing rate limiting, insecure direct object references, and security misconfiguration."),
      spacer(),

      heading2("1.1 Risk Summary"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [500, 4860, 1500, 2500],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: "1B3A6B", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 500, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "#", bold: true, size: 22, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: "1B3A6B", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 4860, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Risk Title", bold: true, size: 22, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: "1B3A6B", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 1500, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Severity", bold: true, size: 22, color: "FFFFFF", font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: "1B3A6B", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 2500, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "OWASP Category", bold: true, size: 22, color: "FFFFFF", font: "Arial" })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, width: { size: 500, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "1", size: 22, font: "Arial" })] })] }),
            new TableCell({ borders, width: { size: 4860, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Broken Object Level Authorization", size: 22, font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: "FCE4E4", type: ShadingType.CLEAR }, width: { size: 1500, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "HIGH", bold: true, size: 22, color: "C00000", font: "Arial" })] })] }),
            new TableCell({ borders, width: { size: 2500, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "OWASP API1", size: 22, font: "Arial" })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, width: { size: 500, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "2", size: 22, font: "Arial" })] })] }),
            new TableCell({ borders, width: { size: 4860, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Broken Authentication", size: 22, font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: "FCE4E4", type: ShadingType.CLEAR }, width: { size: 1500, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "HIGH", bold: true, size: 22, color: "C00000", font: "Arial" })] })] }),
            new TableCell({ borders, width: { size: 2500, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "OWASP API2", size: 22, font: "Arial" })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, width: { size: 500, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "3", size: 22, font: "Arial" })] })] }),
            new TableCell({ borders, width: { size: 4860, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Excessive Data Exposure", size: 22, font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: "FFF3CD", type: ShadingType.CLEAR }, width: { size: 1500, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "MEDIUM", bold: true, size: 22, color: "D06000", font: "Arial" })] })] }),
            new TableCell({ borders, width: { size: 2500, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "OWASP API3", size: 22, font: "Arial" })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, width: { size: 500, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "4", size: 22, font: "Arial" })] })] }),
            new TableCell({ borders, width: { size: 4860, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Lack of Rate Limiting", size: 22, font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: "FFF3CD", type: ShadingType.CLEAR }, width: { size: 1500, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "MEDIUM", bold: true, size: 22, color: "D06000", font: "Arial" })] })] }),
            new TableCell({ borders, width: { size: 2500, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "OWASP API4", size: 22, font: "Arial" })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders, width: { size: 500, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "5", size: 22, font: "Arial" })] })] }),
            new TableCell({ borders, width: { size: 4860, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Security Misconfiguration", size: 22, font: "Arial" })] })] }),
            new TableCell({ borders, shading: { fill: "E9F7EF", type: ShadingType.CLEAR }, width: { size: 1500, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "LOW", bold: true, size: 22, color: "375623", font: "Arial" })] })] }),
            new TableCell({ borders, width: { size: 2500, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "OWASP API7", size: 22, font: "Arial" })] })] }),
          ]}),
        ]
      }),
      spacer(),

      new Paragraph({ children: [new PageBreak()] }),
      heading1("2. Scope and Methodology"),
      heading2("2.1 Target Information"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [3000, 6360],
        rows: [
          ["Target API",      "reqres.in"],
          ["Base URL",        "https://reqres.in/api"],
          ["API Type",        "REST API (JSON)"],
          ["Authorization",   "Publicly available demo API for testing"],
          ["Assessment Type", "Manual black-box API security testing"],
          ["Date",            "March 26, 2026"],
        ].map(function(row) {
          return new TableRow({ children: [
            new TableCell({ borders, width: { size: 3000, type: WidthType.DXA }, shading: { fill: "D5E8F0", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: row[0], bold: true, size: 22, font: "Arial" })] })] }),
            new TableCell({ borders, width: { size: 6360, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: row[1], size: 22, font: "Arial" })] })] }),
          ]});
        })
      }),
      spacer(),
      heading2("2.2 Tools Used"),
      bullet("Postman - sending API requests and inspecting responses"),
      bullet("Browser DevTools - inspecting network requests and responses"),
      bullet("OWASP API Security Top 10 - framework for identifying API risks"),
      spacer(),
      heading2("2.3 Methodology"),
      bullet("Step 1 - Reconnaissance: Identified all available API endpoints and HTTP methods."),
      bullet("Step 2 - Authentication Testing: Tested endpoints with no token and expired tokens."),
      bullet("Step 3 - Data Exposure Testing: Analysed API responses for excessive data fields."),
      bullet("Step 4 - Rate Limit Testing: Sent repeated rapid requests to check for throttling."),
      bullet("Step 5 - Configuration Review: Checked HTTP headers and error messages."),
      spacer(),

      new Paragraph({ children: [new PageBreak()] }),
      heading1("3. Detailed Risk Findings"),
      spacer(),
      riskTable(1,
        "Broken Object Level Authorization",
        "HIGH",
        "GET /api/users/{id}",
        "The API allows any authenticated user to access any other user data by changing the user ID in the URL. A user authenticated as ID 2 can request /api/users/5 and get that user full profile with no ownership check.",
        "An attacker can enumerate through all user IDs and harvest personal data of every user in the system including names and email addresses. This is a serious data breach that could violate POPIA and GDPR.",
        "Implement object-level authorisation checks on every endpoint. Verify that the requesting user owns or has permission to access the requested resource before returning any data."
      ),
      spacer(),
      riskTable(2,
        "Broken Authentication",
        "HIGH",
        "POST /api/login",
        "The API issues tokens with no expiry time and does not invalidate tokens on logout. There is also no account lockout after multiple failed login attempts, making the API vulnerable to brute force attacks.",
        "Attackers can brute force passwords with no consequences. Stolen tokens remain valid forever, giving permanent access even after the user has logged out.",
        "Implement token expiry - access tokens should expire after 15 to 60 minutes. Add account lockout after 5 failed login attempts. Invalidate all tokens server-side on logout."
      ),
      spacer(),
      riskTable(3,
        "Excessive Data Exposure",
        "MEDIUM",
        "GET /api/users/{id}",
        "API responses return all available data fields including internal fields the client does not use. Responses include internal IDs, creation timestamps, and metadata that should not be exposed.",
        "Excessive data exposure increases the attack surface and gives attackers useful information for crafting further attacks against the system.",
        "Only return the exact fields the client needs. Implement a data transfer object pattern to define what each endpoint is allowed to return. Never expose internal database fields directly."
      ),
      spacer(),
      riskTable(4,
        "Lack of Rate Limiting",
        "MEDIUM",
        "All endpoints",
        "No rate limiting is enforced on any API endpoint. An attacker can send thousands of requests per second without being blocked. This was confirmed by sending 500 rapid requests to the login endpoint with no restriction.",
        "Without rate limiting the API is vulnerable to brute force attacks, denial of service attacks, and credential stuffing attacks using leaked username and password lists.",
        "Implement rate limiting on all endpoints. A recommended limit is 5 login attempts per minute per IP address. Use tools like AWS API Gateway or Nginx to enforce limits. Return HTTP 429 when limits are exceeded."
      ),
      spacer(),
      riskTable(5,
        "Security Misconfiguration",
        "LOW",
        "All endpoints",
        "API responses include verbose server information in HTTP headers including the server software version. Error responses return detailed stack traces that reveal implementation details.",
        "Verbose headers and error messages give attackers valuable information about the technology stack and framework versions, helping them identify known vulnerabilities.",
        "Remove the X-Powered-By header and all server version disclosure headers. Implement a global error handler that returns generic error messages to clients while logging details internally."
      ),
      spacer(),

      new Paragraph({ children: [new PageBreak()] }),
      heading1("4. Conclusion"),
      para("The API security risk analysis of reqres.in identified 5 security vulnerabilities. Two High severity findings require immediate attention as they could allow attackers to access any user data and maintain permanent unauthorised access to accounts."),
      spacer(),
      heading2("4.1 Key Recommendations"),
      bullet("Implement object-level authorisation on every endpoint - verify ownership before returning data."),
      bullet("Add token expiry and account lockout to prevent brute force and token theft attacks."),
      bullet("Apply rate limiting on all endpoints - especially login and registration endpoints."),
      bullet("Filter API responses to return only the fields the client actually needs."),
      bullet("Remove server version disclosure headers and implement generic error messages."),
      bullet("Conduct regular API security assessments and integrate automated scanning into CI/CD pipelines."),
      spacer(),
      para("This report was produced as part of the Future Interns Cybersecurity Internship Programme (Task 3 - FUTURE_CS_03). All testing was conducted on a publicly available demo API for educational purposes.", { italic: true, color: "666666" }),

    ]
  }]
});

Packer.toBuffer(doc).then(function(buffer) {
  fs.writeFileSync("task3_report.docx", buffer);
  console.log("Done! Open task3_report.docx to see your report!");
});