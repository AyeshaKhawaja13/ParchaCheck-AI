import { jsPDF } from 'jspdf';
import html2canvas from 'html2canvas';
import { makeCheckedImages } from './checkedImage';

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

async function appendHtmlPageToPdf(pdf, htmlContent, isFirstPage) {
  const container = document.createElement('div');
  container.style.position = 'fixed';
  container.style.left = '-10000px';
  container.style.top = '0';
  container.style.width = '794px';
  container.style.background = '#ffffff';
  container.style.color = '#111827';
  container.style.fontFamily = "'Inter', 'Segoe UI', Arial, sans-serif";
  container.style.boxSizing = 'border-box';
  container.innerHTML = htmlContent;

  document.body.appendChild(container);
  try {
    const canvas = await html2canvas(container, {
      scale: 2,
      useCORS: true,
      backgroundColor: '#ffffff',
    });

    const pageWidth = pdf.internal.pageSize.getWidth();
    const pageHeight = pdf.internal.pageSize.getHeight();
    const full = Math.floor((canvas.width * (pageHeight - 16)) / pageWidth);
    const ctx = canvas.getContext('2d');
    const blank = (y) => {
      const d = ctx.getImageData(0, y, canvas.width, 1).data;
      for (let i = 0; i < d.length; i += 16) if (d[i] < 245) return false;
      return true;
    };
    for (let top = 0, n = 0; top < canvas.height; n += 1) {
      let end = Math.min(top + full, canvas.height);
      if (end < canvas.height) {
        let y = end;
        while (y > top + full * 0.6 && !blank(y)) y -= 1;
        if (y > top + full * 0.6) end = y;
      }
      const part = document.createElement('canvas');
      part.width = canvas.width;
      part.height = end - top;
      part.getContext('2d').drawImage(canvas, 0, -top);
      if (!isFirstPage || n > 0) pdf.addPage();
      pdf.addImage(part.toDataURL('image/png'), 'PNG', 0, 8, pageWidth, (part.height * pageWidth) / part.width);
      top = end;
    }
  } finally {
    document.body.removeChild(container);
  }
}

/**
 * Generates and downloads a checked-paper PDF:
 * - Annotated uploaded paper pages with red-ink marks & corrections (for 'complete')
 * - Clean MARKING SUMMARY page (Marks obtained, Section-wise, Wrong MCQs, Teacher's comments)
 * - Detailed question-by-question breakdown & generated lessons
 */
export async function downloadStudyNotesPdf({
  session,
  mode = 'complete', // 'complete' | 'wrong' | 'handwritten'
  lessonLang = 'en',
}) {
  const { metadata, analysis, lessons = {} } = session;
  const allQuestions = analysis?.questions || [];
  const isHandwritten = mode === 'handwritten';
  const questions =
    mode === 'wrong'
      ? allQuestions.filter((q) => q.status !== 'Correct')
      : allQuestions;

  const isWrongOnly = mode === 'wrong';

  if (isHandwritten) {
    const sections = [];
    if (analysis?.performanceReport?.summary) {
      sections.push({
        heading: 'Paper Overview & Key Focus',
        body: analysis.performanceReport.summary,
        bullets: analysis.teacherComments || [],
      });
    }
    const revisionItems = allQuestions.filter((q) => q.status !== 'Correct');
    const targetQuestions = revisionItems.length > 0 ? revisionItems : allQuestions;
    for (const q of targetQuestions) {
      sections.push({
        heading: `${q.questionNumber}: ${q.extractedQuestion}`,
        body: [q.explanation, q.explanationRoman].filter(Boolean).join(' | '),
        bullets: [`Your Answer: ${q.studentAnswer}`, `Topic: ${q.concept}`],
      });
    }
    for (const [conceptName, lessonData] of Object.entries(lessons)) {
      const c = lessonLang === 'ur' ? lessonData.urdu : lessonData.english;
      sections.push({
        heading: `${conceptName} — ${c.title}`,
        body: c.simpleExplanation,
        bullets: c.steps || [],
        examples: (c.examples || []).map((ex) => `${ex.problem} -> ${ex.solution}`),
      });
    }

    await downloadTailoredPdf({
      fileName: `${(session.fileName || 'paper').replace(/\.[^.]+$/, '')}-handwritten-notes.pdf`,
      noteStyle: 'handwritten',
      title: `${metadata?.studentName || 'Student'} — Handwritten Study Notes`,
      subtitle: `Based on ${session.fileName}`,
      language: lessonLang,
      sections,
      conclusion: 'Revise each highlighted formula and re-attempt the solved examples before your next test.',
    });
    return;
  }
  const pdf = new jsPDF('p', 'mm', 'a4');
  let hasAddedPage = false;

  const totalScoreText =
    analysis?.hasAnswerKey && analysis?.performanceReport?.totalMarksAwarded !== null
      ? `Total: ${analysis.performanceReport.totalMarksAwarded} / ${analysis.performanceReport.totalMarksPossible}`
      : 'Checked Paper (No Answer Key)';

  // 1. Annotated Uploaded Paper Image Pages (red-ink marking style)
  const pageImages = await makeCheckedImages(session);

  if (!isWrongOnly && pageImages.length > 0) {
    for (let pIdx = 0; pIdx < pageImages.length; pIdx += 1) {
      const slice = allQuestions.filter(
        (q, i) => (q.page ? q.page - 1 : i % pageImages.length) === pIdx
      );
      const marginMarksHtml = slice
        .map((q) => {
          const symbol =
            q.status === 'Correct'
              ? '✓'
              : q.status === 'Partially Correct'
              ? '✓/×'
              : q.status === 'Incorrect'
              ? '×'
              : '?';
          const markBadge =
            analysis?.hasAnswerKey && q.marksAwarded !== null
              ? `${q.marksAwarded}/${q.maxMarks}`
              : q.status;

          return `
            <div style="border:1.5px solid #dc2626;border-radius:8px;padding:7px 9px;background:#fff5f5;margin-bottom:8px;">
              <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;">
                <strong style="color:#dc2626;font-size:12px;">${escapeHtml(q.questionNumber)} ${symbol}</strong>
                <span style="border:1.5px solid #dc2626;border-radius:999px;padding:1px 7px;font-size:11px;font-weight:800;color:#dc2626;background:#ffffff;">
                  ${escapeHtml(markBadge)}
                </span>
              </div>
              ${
                q.status !== 'Correct'
                  ? `<div style="font-size:10.5px;color:#b91c1c;margin-top:4px;line-height:1.35;font-weight:600;">
                      ${escapeHtml(q.explanation)}${q.explanationRoman ? `<br/><b>Roman Urdu:</b> ${escapeHtml(q.explanationRoman)}` : ''}
                    </div>`
                  : ''
              }
            </div>
          `;
        })
        .join('');

      const annotatedPageHtml = `
        <div style="padding:20px 24px;min-height:1100px;display:flex;flex-direction:column;">
          <div style="display:flex;justify-content:space-between;align-items:center;border-bottom:2px solid #dc2626;padding-bottom:8px;margin-bottom:12px;">
            <div style="border:2.5px solid #dc2626;border-radius:999px;padding:4px 14px;color:#dc2626;font-size:16px;font-weight:800;">
              ${escapeHtml(totalScoreText)}
            </div>
            <div style="font-size:12px;font-weight:700;color:#dc2626;">
              Page ${pIdx + 1} of ${pageImages.length} • ${escapeHtml(metadata?.studentName || 'Student')}
            </div>
          </div>

          <div style="display:grid;grid-template-columns:1fr 220px;gap:14px;align-items:start;">
            <div style="border:1px solid #cbd5e1;border-radius:8px;overflow:hidden;background:#f8fafc;">
              <img src="${pageImages[pIdx]}" style="width:100%;max-height:960px;object-fit:contain;display:block;" />
            </div>
            <div>
              <div style="font-size:11px;font-weight:800;color:#dc2626;text-transform:uppercase;letter-spacing:0.05em;margin-bottom:8px;">
                Red-Ink Marks &amp; Notes
              </div>
              ${marginMarksHtml || '<div style="font-size:12px;color:#475569;">Reviewed</div>'}
            </div>
          </div>
        </div>
      `;

      await appendHtmlPageToPdf(pdf, annotatedPageHtml, !hasAddedPage);
      hasAddedPage = true;
    }
  }

  // 2. MARKING SUMMARY Page (matching the user's Page 12 layout)
  const sectionTableHtml =
    analysis?.hasAnswerKey && analysis?.sectionBreakdown?.length > 0
      ? `<div style="margin-top:16px;">
          <div style="font-size:14px;font-weight:800;color:#1e3a8a;margin-bottom:6px;">Section-wise</div>
          <table style="width:100%;border-collapse:collapse;font-size:12.5px;">
            <thead>
              <tr style="background:#f8fafc;border-top:1.5px solid #0f172a;border-bottom:1.5px solid #0f172a;">
                <th style="text-align:left;padding:7px 10px;font-weight:700;">Section</th>
                <th style="text-align:left;padding:7px 10px;font-weight:700;">Marks obtained</th>
                <th style="text-align:left;padding:7px 10px;font-weight:700;">Out of</th>
              </tr>
            </thead>
            <tbody>
              ${analysis.sectionBreakdown
                .map(
                  (s) => `
                <tr style="border-bottom:1px solid #cbd5e1;">
                  <td style="padding:7px 10px;font-weight:600;">${escapeHtml(s.section)}</td>
                  <td style="padding:7px 10px;">${escapeHtml(s.marksAwarded ?? '—')}</td>
                  <td style="padding:7px 10px;">${escapeHtml(s.maxMarks ?? '—')}</td>
                </tr>`
                )
                .join('')}
            </tbody>
          </table>
        </div>`
      : '';

  const wrongMcqsHtml =
    analysis?.wrongMcqs?.length > 0
      ? `<div style="margin-top:16px;">
          <div style="font-size:14px;font-weight:800;color:#1e3a8a;margin-bottom:6px;">MCQs — wrong answers</div>
          <table style="width:100%;border-collapse:collapse;font-size:12.5px;">
            <thead>
              <tr style="background:#f8fafc;border-top:1.5px solid #0f172a;border-bottom:1.5px solid #0f172a;">
                <th style="text-align:left;padding:7px 10px;font-weight:700;">Q.</th>
                <th style="text-align:left;padding:7px 10px;font-weight:700;">Student</th>
                <th style="text-align:left;padding:7px 10px;font-weight:700;">Correct</th>
                <th style="text-align:left;padding:7px 10px;font-weight:700;">Topic</th>
              </tr>
            </thead>
            <tbody>
              ${analysis.wrongMcqs
                .map(
                  (m) => `
                <tr style="border-bottom:1px solid #cbd5e1;">
                  <td style="padding:7px 10px;font-weight:700;">${escapeHtml(m.questionNumber)}</td>
                  <td style="padding:7px 10px;">${escapeHtml(m.studentAnswer)}</td>
                  <td style="padding:7px 10px;font-weight:700;">${escapeHtml(m.correctAnswer)}</td>
                  <td style="padding:7px 10px;">${escapeHtml(m.topic)}</td>
                </tr>`
                )
                .join('')}
            </tbody>
          </table>
        </div>`
      : '';

  const teacherCommentsHtml =
    analysis?.teacherComments?.length > 0
      ? `<div style="margin-top:18px;">
          <div style="font-size:14px;font-weight:800;color:#b91c1c;margin-bottom:8px;">
            Teacher’s comments — weak points to revise
          </div>
          <div style="font-size:12.5px;color:#111827;line-height:1.65;">
            ${analysis.teacherComments.map((c) => `<div style="margin-bottom:5px;">${escapeHtml(c)}</div>`).join('')}
          </div>
        </div>`
      : '';

  const questionsHtml =
    questions.length === 0
      ? `<div style="padding:14px;border:1px solid #cbd5e1;background:#f8fafc;border-radius:8px;font-size:13px;">
          All questions in this paper were marked Correct.
        </div>`
      : questions
          .map((q) => {
            const marksText =
              analysis?.hasAnswerKey && q.marksAwarded !== null
                ? ` (${q.marksAwarded}/${q.maxMarks})`
                : '';

            return `
              <div style="border:1px solid #cbd5e1;border-radius:8px;padding:11px 13px;margin-bottom:9px;page-break-inside:avoid;">
                <div style="font-weight:700;font-size:13px;color:#0f172a;">
                  ${escapeHtml(q.questionNumber)}: ${escapeHtml(q.extractedQuestion)} — ${escapeHtml(q.status)}${escapeHtml(marksText)}
                </div>
                <div style="margin-top:6px;padding:6px 9px;background:#f8fafc;border-radius:6px;font-size:12.5px;">
                  <strong>Student Answer:</strong> ${escapeHtml(q.studentAnswer)}
                </div>
                <div style="margin-top:6px;padding:6px 9px;background:#f0fdf4;border:1px solid #bbf7d0;border-radius:6px;font-size:12.5px;">
                  <strong>Expected Answer / Worked Solution:</strong> ${escapeHtml(q.correctAnswer || 'Not available')}
                </div>
                <div style="margin-top:6px;font-size:12.5px;color:#111827;line-height:1.5;">
                  <strong>Marking Notes:</strong> ${escapeHtml(q.explanation)}${q.explanationRoman ? `<br/><b>Roman Urdu:</b> ${escapeHtml(q.explanationRoman)}` : ''}
                </div>
              </div>
            `;
          })
          .join('');

  const lessonEntries = Object.entries(lessons);
  const lessonsHtml =
    lessonEntries.length > 0
      ? `<div style="margin-top:18px;">
          <h3 style="font-size:14.5px;font-weight:800;color:#0f172a;margin:0 0 10px;border-bottom:1.5px solid #0f172a;padding-bottom:5px;">
            Personalized Study Lessons (${lessonLang === 'ur' ? 'Roman Urdu' : 'English'})
          </h3>
          ${lessonEntries
            .map(([conceptName, lessonData]) => {
              const c = lessonLang === 'ur' ? lessonData.urdu : lessonData.english;
              const isUr = false;
              const dirStyle = isUr
                ? "direction:rtl;text-align:right;font-family:'Jameel Noori Nastaleeq', 'Noto Nastaliq Urdu','Segoe UI',Tahoma,sans-serif;line-height:2.1;"
                : 'line-height:1.55;';
              return `
                <div style="border:1px solid #cbd5e1;background:#f8fafc;border-radius:8px;padding:12px;margin-bottom:10px;${dirStyle}">
                  <div style="font-size:11px;font-weight:700;">${escapeHtml(conceptName)}</div>
                  <div style="font-size:13.5px;font-weight:700;margin:4px 0 6px;">${escapeHtml(c.title)}</div>
                  <div style="font-size:12.5px;">${escapeHtml(c.simpleExplanation)}</div>
                  <ol style="margin:6px 0;padding-${isUr ? 'right' : 'left'}:18px;font-size:12.5px;">
                    ${(c.steps || []).map((st) => `<li>${escapeHtml(st)}</li>`).join('')}
                  </ol>
                </div>
              `;
            })
            .join('')}
        </div>`
      : '';

  const summaryPageHtml = `
    <div style="padding:32px 38px;">
      <div style="margin-bottom:14px;">
        <div style="font-size:20px;font-weight:800;color:#b91c1c;letter-spacing:0.02em;">
          ${isWrongOnly ? 'REVISION NOTES — WRONG QUESTIONS' : 'MARKING SUMMARY'}
        </div>
        <div style="font-size:12.5px;color:#334155;margin-top:3px;">
          Student: <strong>${escapeHtml(metadata?.studentName || 'Student')}</strong>
          | Class: ${escapeHtml(metadata?.studentClass || '—')}
          | Subject: ${escapeHtml(metadata?.subject || '—')}
          | Paper: ${escapeHtml(session.fileName || metadata?.fileName || 'Paper')}
        </div>
        <div style="display:inline-block;margin-top:10px;border:2.5px solid #dc2626;border-radius:999px;padding:4px 16px;font-size:17px;font-weight:800;color:#b91c1c;">
          ${
            analysis?.hasAnswerKey && analysis?.performanceReport?.totalMarksAwarded !== null
              ? `Marks obtained: ${analysis.performanceReport.totalMarksAwarded} / ${analysis.performanceReport.totalMarksPossible}`
              : 'Marks: Not Assigned (No Answer Key)'
          }
        </div>
      </div>

      ${
        analysis?.performanceReport?.summary
          ? `<div style="font-size:12.5px;color:#111827;line-height:1.55;margin-bottom:12px;">
              ${escapeHtml(analysis.performanceReport.summary)}
            </div>`
          : ''
      }

      ${sectionTableHtml}
      ${wrongMcqsHtml}
      ${teacherCommentsHtml}

      <h3 style="font-size:14.5px;font-weight:800;color:#0f172a;margin:20px 0 10px;border-bottom:1.5px solid #0f172a;padding-bottom:4px;">
        ${isWrongOnly ? 'Questions Needing Revision' : 'Question-by-Question Evaluation'} (${questions.length})
      </h3>
      ${questionsHtml}
      ${lessonsHtml}
    </div>
  `;

  await appendHtmlPageToPdf(pdf, summaryPageHtml, !hasAddedPage);

  const baseName = (session.fileName || 'paper').replace(/\.[^.]+$/, '');
  const suffix = isWrongOnly ? 'wrong-questions-notes' : 'checked-paper-report';
  pdf.save(`${baseName}-${suffix}.pdf`);
}

/**
 * Generates and downloads a detailed, AI-tailored PDF document requested
 * directly inside the follow-up chat in either Handwritten Notebook style
 * or Computerized Academic style.
 */
export async function downloadTailoredPdf(pdfDoc) {
  if (!pdfDoc) return;
  const isUr = pdfDoc.language === 'ur';
  const isHandwritten = pdfDoc.noteStyle === 'handwritten';

  if (isHandwritten) {
    const hwFont = isUr
      ? "'Jameel Noori Nastaleeq', 'Noto Nastaliq Urdu', 'Segoe UI', Tahoma, sans-serif"
      : "'Patrick Hand', 'Caveat', 'Comic Sans MS', cursive";
    const dirStyle = isUr
      ? `direction:rtl;text-align:right;font-family:${hwFont};line-height:2.2;`
      : `font-family:${hwFont};line-height:1.62;`;

    const sectionsHtml = (pdfDoc.sections || [])
      .map(
        (sec) => `
        <div style="margin-bottom:22px;page-break-inside:avoid;">
          <div style="font-size:19px;font-weight:700;color:#b91c1c;border-bottom:2px dashed #fca5a5;display:inline-block;padding-bottom:2px;margin-bottom:8px;">
            ${escapeHtml(sec.heading)}
          </div>
          ${
            sec.body
              ? `<p style="font-size:16.5px;color:#1e3a8a;margin:0 0 8px;">${escapeHtml(sec.body)}</p>`
              : ''
          }
          ${
            sec.bullets?.length
              ? `<ul style="margin:6px 0;padding-${isUr ? 'right' : 'left'}:22px;font-size:16px;color:#0f172a;">
                  ${sec.bullets.map((b) => `<li style="margin-bottom:5px;">${escapeHtml(b)}</li>`).join('')}
                </ul>`
              : ''
          }
          ${
            sec.examples?.length
              ? `<div style="margin-top:8px;padding:10px 14px;border-left:3.5px solid #047857;background:rgba(236,253,245,0.65);border-radius:6px;font-size:16px;color:#065f46;">
                  <strong style="color:#047857;">Solved Example:</strong>
                  ${sec.examples.map((ex) => `<div style="margin-top:3px;">${escapeHtml(ex)}</div>`).join('')}
                </div>`
              : ''
          }
          ${
            sec.codeBlock
              ? `<pre style="background:rgba(255,255,255,0.75);border:1.5px dashed #94a3b8;border-radius:6px;padding:10px 12px;font-family:Consolas,monospace;font-size:12px;white-space:pre-wrap;margin:10px 0;color:#0f172a;">${escapeHtml(sec.codeBlock)}</pre>`
              : ''
          }
        </div>
      `
      )
      .join('');

    const notebookHtml = `
      <div style="position:relative;min-height:1120px;background-color:#fffdf6;background-image:repeating-linear-gradient(to bottom, transparent 0px, transparent 31px, #dbeafe 32px);padding:34px 36px 40px 76px;${dirStyle}">
        <!-- Red vertical double margin line -->
        <div style="position:absolute;top:0;bottom:0;left:54px;width:4px;border-left:1.5px solid #f87171;border-right:1.5px solid #f87171;"></div>

        <!-- Notebook Page Header -->
        <div style="display:flex;justify-content:space-between;align-items:flex-end;border-bottom:2px solid #dc2626;padding-bottom:8px;margin-bottom:20px;">
          <div>
            <div style="font-size:12px;font-weight:700;color:#dc2626;letter-spacing:0.04em;">
              PARCHA CHECK AI • HANDWRITTEN STUDY NOTES
            </div>
            <h1 style="font-size:25px;font-weight:700;color:#1e3a8a;margin:2px 0 0;">
              ${escapeHtml(pdfDoc.title || 'Study Notes')}
            </h1>
            ${
              pdfDoc.subtitle
                ? `<div style="font-size:15px;color:#334155;">${escapeHtml(pdfDoc.subtitle)}</div>`
                : ''
            }
          </div>
          <div style="font-size:13px;color:#475569;border:1px solid #cbd5e1;padding:4px 10px;border-radius:6px;background:#ffffff;">
            Date: ${new Date().toLocaleDateString()}
          </div>
        </div>

        ${sectionsHtml}

        ${
          pdfDoc.conclusion
            ? `<div style="margin-top:18px;padding:10px 14px;border:1.5px dashed #dc2626;border-radius:8px;background:rgba(254,242,242,0.55);font-size:16px;color:#991b1b;">
                <strong>Key Takeaway:</strong> ${escapeHtml(pdfDoc.conclusion)}
              </div>`
            : ''
        }
      </div>
    `;

    const pdf = new jsPDF('p', 'mm', 'a4');
    await appendHtmlPageToPdf(pdf, notebookHtml, true);
    const fileName = (pdfDoc.fileName || 'handwritten-notes.pdf').endsWith('.pdf')
      ? pdfDoc.fileName
      : `${pdfDoc.fileName || 'handwritten-notes'}.pdf`;
    pdf.save(fileName);
    return;
  }

  const dirStyle = isUr
    ? "direction:rtl;text-align:right;font-family:'Jameel Noori Nastaleeq', 'Noto Nastaliq Urdu','Segoe UI',Tahoma,sans-serif;line-height:2.1;"
    : "font-family:'Inter','Segoe UI',Arial,sans-serif;line-height:1.55;";

  const infoTableHtml =
    pdfDoc.infoTable?.length > 0
      ? `<table style="width:100%;border-collapse:collapse;margin-bottom:20px;font-size:12.5px;">
          <thead>
            <tr style="background:#0f172a;color:#ffffff;">
              <th style="text-align:${isUr ? 'right' : 'left'};padding:8px 12px;border:1px solid #0f172a;">Details</th>
              <th style="text-align:${isUr ? 'right' : 'left'};padding:8px 12px;border:1px solid #0f172a;">Information</th>
            </tr>
          </thead>
          <tbody>
            ${pdfDoc.infoTable
              .map(
                (row) => `
              <tr>
                <td style="padding:7px 12px;border:1px solid #cbd5e1;font-weight:700;width:34%;">${escapeHtml(row.label)}</td>
                <td style="padding:7px 12px;border:1px solid #cbd5e1;">${escapeHtml(row.value)}</td>
              </tr>`
              )
              .join('')}
          </tbody>
        </table>`
      : '';

  const sectionsHtml = (pdfDoc.sections || [])
    .map((sec) => {
      const tableHtml =
        sec.table?.headers?.length > 0 && sec.table?.rows?.length > 0
          ? `<table style="width:100%;border-collapse:collapse;margin:10px 0;font-size:12px;">
              <thead>
                <tr style="background:#0f172a;color:#ffffff;">
                  ${sec.table.headers
                    .map(
                      (h) =>
                        `<th style="text-align:${isUr ? 'right' : 'left'};padding:7px 10px;border:1px solid #0f172a;">${escapeHtml(h)}</th>`
                    )
                    .join('')}
                </tr>
              </thead>
              <tbody>
                ${sec.table.rows
                  .map(
                    (r) => `
                  <tr>
                    ${r
                      .map(
                        (cell) =>
                          `<td style="padding:6px 10px;border:1px solid #cbd5e1;">${escapeHtml(cell)}</td>`
                      )
                      .join('')}
                  </tr>`
                  )
                  .join('')}
              </tbody>
            </table>`
          : '';

      const codeHtml = sec.codeBlock
        ? `<pre style="background:#f8fafc;border:1px solid #cbd5e1;border-radius:6px;padding:12px;font-family:Consolas,monospace;font-size:11.5px;white-space:pre-wrap;margin:10px 0;color:#111827;">${escapeHtml(sec.codeBlock)}</pre>`
        : '';

      return `
        <div style="margin-bottom:18px;page-break-inside:avoid;">
          <h3 style="font-size:15px;font-weight:800;color:#0f172a;margin:0 0 6px;border-bottom:1px solid #e2e8f0;padding-bottom:4px;">
            ${escapeHtml(sec.heading)}
          </h3>
          ${
            sec.body
              ? `<p style="font-size:13px;color:#111827;margin:0 0 8px;">${escapeHtml(sec.body)}</p>`
              : ''
          }
          ${tableHtml}
          ${
            sec.bullets?.length
              ? `<ul style="margin:6px 0;padding-${isUr ? 'right' : 'left'}:20px;font-size:12.5px;color:#111827;">
                  ${sec.bullets.map((b) => `<li style="margin-bottom:4px;">${escapeHtml(b)}</li>`).join('')}
                </ul>`
              : ''
          }
          ${
            sec.examples?.length
              ? `<div style="margin-top:8px;padding:10px 12px;background:#f8fafc;border:1px solid #cbd5e1;border-radius:6px;font-size:12.5px;color:#111827;">
                  ${sec.examples.map((ex) => `<div style="margin-bottom:4px;"><strong>Example / Solution:</strong> ${escapeHtml(ex)}</div>`).join('')}
                </div>`
              : ''
          }
          ${codeHtml}
        </div>
      `;
    })
    .join('');

  const conclusionHtml = pdfDoc.conclusion
    ? `<div style="margin-top:16px;padding-top:10px;border-top:2px solid #0f172a;">
        <h3 style="font-size:15px;font-weight:800;color:#0f172a;margin:0 0 6px;">Conclusion</h3>
        <p style="font-size:13px;color:#111827;margin:0;">${escapeHtml(pdfDoc.conclusion)}</p>
      </div>`
    : '';

  const pdf = new jsPDF('p', 'mm', 'a4');
  await appendHtmlPageToPdf(
    pdf,
    `<div style="padding:34px 40px;${dirStyle}">
      <div style="text-align:center;margin-bottom:20px;">
        <h1 style="font-size:22px;font-weight:800;color:#0f172a;margin:0 0 4px;text-transform:uppercase;">
          ${escapeHtml(pdfDoc.title || 'Preparation Notes')}
        </h1>
        ${
          pdfDoc.subtitle
            ? `<div style="font-size:14px;font-weight:700;color:#111827;">${escapeHtml(pdfDoc.subtitle)}</div>`
            : ''
        }
      </div>
      ${infoTableHtml}
      ${sectionsHtml}
      ${conclusionHtml}
    </div>`,
    true
  );

  const fileName = (pdfDoc.fileName || 'study-notes.pdf').endsWith('.pdf')
    ? pdfDoc.fileName
    : `${pdfDoc.fileName || 'study-notes'}.pdf`;
  pdf.save(fileName);
}
