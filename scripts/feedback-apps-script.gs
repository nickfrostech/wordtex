/**
 * WordTeX Feedback Receiver — Google Apps Script Web App
 *
 * Setup (3 minutes):
 * 1. Open https://sheets.new and create a Google Sheet named "WordTeX Feedback".
 * 2. Go to Extensions -> Apps Script, delete any default code, and paste this file.
 * 3. Click Deploy -> New deployment -> Select type: Web app.
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. Click Deploy, authorize when prompted, and copy the Web App URL.
 * 5. Put that URL in your project's `.env` file as:
 *      VITE_FEEDBACK_URL=https://script.google.com/macros/s/YOUR_ID/exec
 *
 * @format
 */

const NOTIFY_EMAIL = "nb.nicholasbenson@gmail.com";

function doPost(e) {
	try {
		const raw = (e && e.postData && e.postData.contents) || "{}";
		const data = JSON.parse(raw);

		// Honeypot spam check: silently accept without saving/emailing
		if (data.website) {
			return jsonResponse({ ok: true });
		}

		const category = String(data.category || "general").trim();
		const summary = String(data.summary || "").trim();
		const details = String(data.details || "").trim();
		const latex = String(data.latex || "").trim();
		const email = String(data.email || "").trim();
		const userAgent = String(data.userAgent || "").trim();

		if (!summary || !details) {
			return jsonResponse({
				ok: false,
				error: "Summary and details are required.",
			});
		}

		// 1. Append to active Google Sheet
		const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
		if (sheet.getLastRow() === 0) {
			sheet.appendRow([
				"Timestamp",
				"Category",
				"Summary",
				"Details",
				"Sample LaTeX",
				"User Email",
				"User Agent",
			]);
			sheet.getRange(1, 1, 1, 7).setFontWeight("bold");
		}

		const now = new Date();
		sheet.appendRow([
			now,
			category,
			summary,
			details,
			latex,
			email,
			userAgent,
		]);

		// 2. Send email notification to creator
		const subject = `[WordTeX ${category.toUpperCase()}] ${summary}`;
		const bodyLines = [
			`Category: ${category}`,
			`Summary: ${summary}`,
			email ? `From: ${email}` : "From: (anonymous)",
			"",
			"Details:",
			details,
		];

		if (latex) {
			bodyLines.push("", "Sample LaTeX:", latex);
		}
		if (userAgent) {
			bodyLines.push("", `Client: ${userAgent}`);
		}

		const mailOptions = {
			to: NOTIFY_EMAIL,
			subject: subject,
			body: bodyLines.join("\n"),
		};
		if (email && email.indexOf("@") > 0) {
			mailOptions.replyTo = email;
		}

		MailApp.sendEmail(mailOptions);

		return jsonResponse({ ok: true });
	} catch (err) {
		return jsonResponse({
			ok: false,
			error: err && err.message ? err.message : String(err),
		});
	}
}

function doGet() {
	return jsonResponse({ ok: true, service: "WordTeX Feedback" });
}

function jsonResponse(payload) {
	return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(
		ContentService.MimeType.JSON,
	);
}
