// Built-in document templates. Square-bracketed text is for the user to replace;
// {{Field}} placeholders are filled by mail merge.

export interface Template {
  id: string;
  name: string;
  category: "Letters" | "Business" | "Personal" | "Mail merge";
  description: string;
  theme: string;
  html: () => string;
}

const today = () => new Date().toLocaleDateString("en-GB", { day: "numeric", month: "long", year: "numeric" });

export const TEMPLATES: Template[] = [
  {
    id: "blank",
    name: "Blank document",
    category: "Personal",
    description: "An empty page.",
    theme: "modern",
    html: () => "<p></p>",
  },
  {
    id: "formal-letter",
    name: "Formal letter",
    category: "Letters",
    description: "UK block-style formal letter.",
    theme: "classic",
    html: () => `
<p style="text-align:right">[Your Name]<br>[Street Address]<br>[Town or City]<br>[Postcode]<br>[Phone] · [Email]</p>
<p style="text-align:right">${today()}</p>
<p>[Recipient Name]<br>[Job Title]<br>[Organisation]<br>[Street Address]<br>[Town or City]<br>[Postcode]</p>
<p>Dear [Mr/Ms/Dr Surname],</p>
<p><strong>Re: [Subject of the letter]</strong></p>
<p>I am writing to [state the purpose of your letter clearly in one or two sentences].</p>
<p>[Give the background and any details the reader needs. Keep each paragraph to one main point.]</p>
<p>[Say what you would like to happen next, and by when.]</p>
<p>Thank you for your time. I look forward to hearing from you.</p>
<p>Yours sincerely,</p>
<p><br><br>[Your Name]</p>`,
  },
  {
    id: "business-letter",
    name: "Business letter",
    category: "Letters",
    description: "Letterhead, reference line and signature block.",
    theme: "professional",
    html: () => `
<h1 style="text-align:center">[COMPANY NAME]</h1>
<p style="text-align:center">[Address line] · [Town] · [Postcode] · [Phone] · [Website]</p>
<hr>
<p>Our ref: [REF-0001]<br>Your ref: [Their reference]</p>
<p>${today()}</p>
<p>[Recipient Name]<br>[Organisation]<br>[Address]<br>[Postcode]</p>
<p>Dear [Recipient Name],</p>
<p><strong>[Subject]</strong></p>
<p>[Opening paragraph: introduce the reason for writing.]</p>
<p>[Main paragraph: details, figures and supporting information.]</p>
<p>[Closing paragraph: next steps and contact details.]</p>
<p>Yours sincerely,</p>
<p><br><br>[Name]<br>[Job Title]<br>[Company Name]</p>`,
  },
  {
    id: "cover-letter",
    name: "Cover letter",
    category: "Letters",
    description: "Job application cover letter.",
    theme: "modern",
    html: () => `
<p>[Your Name]<br>[Phone] · [Email] · [LinkedIn]</p>
<p>${today()}</p>
<p>[Hiring Manager Name]<br>[Company]<br>[Address]</p>
<p>Dear [Hiring Manager Name],</p>
<p>I am excited to apply for the [Job Title] role at [Company], advertised on [where you saw it]. With [X years] of experience in [field], I am confident I can [key contribution].</p>
<p>In my current role at [Current Employer], I [achievement with a measurable result]. I also [second achievement].</p>
<p>I am particularly drawn to [Company] because [genuine reason]. I would welcome the chance to discuss how I can help your team.</p>
<p>Thank you for considering my application.</p>
<p>Kind regards,</p>
<p>[Your Name]</p>`,
  },
  {
    id: "complaint-letter",
    name: "Complaint letter",
    category: "Letters",
    description: "Polite, firm complaint with a clear request.",
    theme: "classic",
    html: () => `
<p style="text-align:right">[Your Name]<br>[Address]<br>[Postcode]</p>
<p style="text-align:right">${today()}</p>
<p>Customer Services<br>[Company]<br>[Address]</p>
<p>Dear Sir or Madam,</p>
<p><strong>Complaint: [order number / account number]</strong></p>
<p>I am writing to complain about [product or service], which I [bought/used] on [date] at [place].</p>
<p>Unfortunately, [describe the problem and its effect on you].</p>
<p>To resolve this, I would like you to [refund / replace / repair / apologise]. I have enclosed copies of [receipts, photos].</p>
<p>Please reply within 14 days. If I do not hear from you, I will consider taking the matter further.</p>
<p>Yours faithfully,</p>
<p>[Your Name]</p>`,
  },
  {
    id: "resignation-letter",
    name: "Resignation letter",
    category: "Letters",
    description: "Short, professional resignation.",
    theme: "modern",
    html: () => `
<p>${today()}</p>
<p>[Manager Name]<br>[Company]</p>
<p>Dear [Manager Name],</p>
<p>Please accept this letter as formal notice of my resignation from my position as [Job Title]. In line with my contract, my last day will be [date].</p>
<p>Thank you for the opportunities and support during my time here. I will do everything I can to make the handover smooth.</p>
<p>Yours sincerely,</p>
<p>[Your Name]</p>`,
  },
  {
    id: "memo",
    name: "Memo",
    category: "Business",
    description: "Internal memorandum.",
    theme: "clean",
    html: () => `
<h1>Memo</h1>
<table><tbody>
<tr><th>To</th><td>[Names or team]</td></tr>
<tr><th>From</th><td>[Your name]</td></tr>
<tr><th>Date</th><td>${today()}</td></tr>
<tr><th>Subject</th><td>[Subject]</td></tr>
</tbody></table>
<p>[Purpose of the memo in one sentence.]</p>
<h2>Details</h2>
<ul><li><p>[Point one]</p></li><li><p>[Point two]</p></li></ul>
<h2>Action required</h2>
<p>[Who needs to do what, and by when.]</p>`,
  },
  {
    id: "invoice",
    name: "Invoice",
    category: "Business",
    description: "Itemised invoice with totals and payment details.",
    theme: "clean",
    html: () => `
<h1>INVOICE</h1>
<p><strong>[Your Business Name]</strong><br>[Address]<br>[Email] · [Phone]</p>
<table><tbody>
<tr><th>Invoice no.</th><td>[INV-0001]</td><th>Date</th><td>${today()}</td></tr>
<tr><th>Bill to</th><td>[Client name and address]</td><th>Due</th><td>[Due date]</td></tr>
</tbody></table>
<p></p>
<table><tbody>
<tr><th>Description</th><th>Qty</th><th>Unit price</th><th>Amount</th></tr>
<tr><td>[Item or service]</td><td>1</td><td>£0.00</td><td>£0.00</td></tr>
<tr><td>[Item or service]</td><td>1</td><td>£0.00</td><td>£0.00</td></tr>
<tr><td></td><td></td><th>Subtotal</th><td>£0.00</td></tr>
<tr><td></td><td></td><th>VAT (20%)</th><td>£0.00</td></tr>
<tr><td></td><td></td><th>Total</th><td><strong>£0.00</strong></td></tr>
</tbody></table>
<h3>Payment details</h3>
<p>Account name: [Name]<br>Sort code: [00-00-00]<br>Account number: [00000000]<br>Reference: [INV-0001]</p>
<p>Thank you for your business.</p>`,
  },
  {
    id: "report",
    name: "Report",
    category: "Business",
    description: "Title page, contents and numbered sections.",
    theme: "professional",
    html: () => `
<h1 style="text-align:center">[Report Title]</h1>
<p style="text-align:center">[Subtitle]</p>
<p style="text-align:center">Prepared by [Author] · ${today()}</p>
<div data-page-break></div>
<nav data-toc data-items="[]"></nav>
<div data-page-break></div>
<h1>1. Executive summary</h1>
<p>[A short overview of the purpose, key findings and recommendations.]</p>
<h1>2. Introduction</h1>
<p>[Background, scope and objectives.]</p>
<h1>3. Findings</h1>
<h2>3.1 [Finding]</h2>
<p>[Evidence and analysis.]</p>
<h2>3.2 [Finding]</h2>
<p>[Evidence and analysis.]</p>
<h1>4. Recommendations</h1>
<ol><li><p>[Recommendation]</p></li><li><p>[Recommendation]</p></li></ol>
<h1>5. Conclusion</h1>
<p>[Summary of the report.]</p>`,
  },
  {
    id: "cv",
    name: "CV",
    category: "Personal",
    description: "Clean one-page CV.",
    theme: "modern",
    html: () => `
<h1 style="text-align:center">[Your Name]</h1>
<p style="text-align:center">[Town] · [Phone] · [Email] · [LinkedIn or website]</p>
<hr>
<h2>Profile</h2>
<p>[Two or three sentences on who you are, your strengths, and what you're looking for.]</p>
<h2>Experience</h2>
<h3>[Job Title] — [Employer], [Town]</h3>
<p><em>[Month Year] – Present</em></p>
<ul><li><p>[Achievement with a measurable result]</p></li><li><p>[Responsibility or achievement]</p></li></ul>
<h3>[Job Title] — [Employer], [Town]</h3>
<p><em>[Month Year] – [Month Year]</em></p>
<ul><li><p>[Achievement]</p></li><li><p>[Achievement]</p></li></ul>
<h2>Education</h2>
<p><strong>[Qualification]</strong>, [Institution] — [Year]</p>
<h2>Skills</h2>
<p>[Skill] · [Skill] · [Skill] · [Skill]</p>
<h2>Interests</h2>
<p>[Interests]</p>
<p><em>References available on request.</em></p>`,
  },
  {
    id: "merge-letter",
    name: "Mail merge letter",
    category: "Mail merge",
    description: "Letter with {{fields}} ready for Mailings ▸ Merge.",
    theme: "classic",
    html: () => `
<p style="text-align:right">[Your Organisation]<br>[Address]</p>
<p style="text-align:right">${today()}</p>
<p>{{FirstName}} {{LastName}}<br>{{Address}}<br>{{Town}}<br>{{Postcode}}</p>
<p>Dear {{FirstName}},</p>
<p>[Write your message here. Use Mailings ▸ Insert Field to add more fields from your spreadsheet.]</p>
<p>Yours sincerely,</p>
<p>[Your Name]</p>`,
  },
];
