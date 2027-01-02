import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  HeadingLevel,
  Table,
  TableRow,
  TableCell,
  WidthType,
  BorderStyle,
} from 'docx';

function triggerBlobDownload(blob, fileName) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

function makeTable(headers, rows) {
  const border = { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' };
  const borders = { top: border, bottom: border, left: border, right: border };

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        children: headers.map(
          (h) =>
            new TableCell({
              borders,
              shading: { fill: '0F172A' },
              children: [
                new Paragraph({
                  children: [new TextRun({ text: String(h), bold: true, color: 'FFFFFF', size: 20 })],
                }),
              ],
            })
        ),
      }),
      ...rows.map(
        (row) =>
          new TableRow({
            children: row.map(
              (cell) =>
                new TableCell({
                  borders,
                  children: [
                    new Paragraph({
                      children: [new TextRun({ text: String(cell ?? ''), size: 20 })],
                    }),
                  ],
                })
            ),
          })
      ),
    ],
  });
}

/**
 * Generates and downloads an editable Word (.docx) answer key and marking report.
 */
export async function downloadStudyNotesDocx({ session, mode = 'complete', lessonLang = 'en' }) {
  const { metadata, analysis, lessons = {} } = session;
  const allQuestions = analysis?.questions || [];
  const questions =
    mode === 'wrong' ? allQuestions.filter((q) => q.status !== 'Correct') : allQuestions;
  const isWrongOnly = mode === 'wrong';
  const report = analysis?.performanceReport;
  const hasAnswerKey = Boolean(analysis?.hasAnswerKey);
  const fileName = session.fileName || metadata?.fileName || 'paper';
  const marksSummary =
    hasAnswerKey && report?.totalMarksAwarded != null
      ? `${report.totalMarksAwarded} / ${report.totalMarksPossible ?? metadata?.totalMarks ?? '—'}`
      : 'Not assigned — no answer key was provided';

  const children = [
    new Paragraph({
      heading: HeadingLevel.HEADING_1,
      children: [
        new TextRun({
          text: isWrongOnly
            ? 'Revision Answer Key — Questions Needing Review'
            : 'Checked Paper — Answer Key & Marking Scheme',
          bold: true,
        }),
      ],
    }),
    new Paragraph({
      children: [new TextRun({ text: 'Evaluation report with expected answers and examiner feedback.' })],
      spacing: { after: 160 },
    }),
    makeTable(
      ['Paper Details', 'Information'],
      [
        ['Student', metadata?.studentName || 'Student'],
        ['Class', metadata?.studentClass || 'Not provided'],
        ['Subject', metadata?.subject || 'Not provided'],
        ['Source Paper', fileName],
        ['Total Paper Marks', metadata?.totalMarks || 'Not provided'],
        ['Marks Awarded', marksSummary],
      ]
    ),
  ];

  if (report?.summary) {
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        children: [new TextRun({ text: 'Performance Summary', bold: true })],
        spacing: { before: 240 },
      }),
      new Paragraph({
        text: report.summary,
        spacing: { after: 200 },
      })
    );
  }

  if (hasAnswerKey && analysis?.sectionBreakdown?.length > 0) {
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        children: [new TextRun({ text: 'Section-wise Marks', bold: true })],
        spacing: { before: 160 },
      }),
      makeTable(
        ['Section', 'Marks Awarded', 'Marks Possible'],
        analysis.sectionBreakdown.map((section) => [
          section.section,
          section.marksAwarded ?? '—',
          section.maxMarks ?? '—',
        ])
      )
    );
  }

  if (questions.length > 0) {
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        children: [new TextRun({ text: 'Quick Answer Key', bold: true })],
        spacing: { before: 240 },
      }),
      makeTable(
        ['Question', 'Expected Answer', 'Marks'],
        questions.map((q) => [
          q.questionNumber,
          q.correctAnswer || 'Not available',
          hasAnswerKey && q.maxMarks != null
            ? `${q.marksAwarded ?? '—'} / ${q.maxMarks}`
            : 'Not assigned',
        ])
      )
    );
  }

  children.push(
    new Paragraph({
      heading: HeadingLevel.HEADING_2,
      children: [
        new TextRun({
          text: isWrongOnly ? 'Detailed Revision Solutions' : 'Detailed Solutions & Marking Notes',
          bold: true,
        }),
      ],
      spacing: { before: 240 },
    })
  );

  for (const q of questions) {
    const marksText =
      hasAnswerKey && q.marksAwarded != null && q.maxMarks != null
        ? ` — Marks: ${q.marksAwarded}/${q.maxMarks}`
        : '';
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_3,
        children: [
          new TextRun({
            text: `${q.questionNumber}: ${q.extractedQuestion || 'Question'} — ${q.status}${marksText}`,
            bold: true,
          }),
        ],
        spacing: { before: 180, after: 80 },
      }),
      new Paragraph({
        children: [
          new TextRun({ text: 'Student Response: ', bold: true }),
          new TextRun({ text: q.studentAnswer || 'No readable response' }),
        ],
        spacing: { after: 80 },
      }),
      new Paragraph({
        children: [
          new TextRun({ text: 'Expected Answer / Worked Solution: ', bold: true }),
          new TextRun({ text: q.correctAnswer || 'Not available' }),
        ],
        spacing: { after: 80 },
      }),
      new Paragraph({
        children: [
          new TextRun({ text: 'Marking Notes: ', bold: true }),
          new TextRun({ text: q.explanation || 'No additional marking notes.' }),
        ],
        spacing: { after: 80 },
      })
    );
    if (q.explanationRoman) {
      children.push(
        new Paragraph({
          children: [
            new TextRun({ text: 'Roman Urdu: ', bold: true }),
            new TextRun({ text: q.explanationRoman }),
          ],
          spacing: { after: 120 },
        })
      );
    }
  }

  if (questions.length === 0) {
    children.push(new Paragraph({ text: 'No questions are available for this report.' }));
  }

  if (report?.strengths?.length > 0) {
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        children: [new TextRun({ text: 'Strengths', bold: true })],
        spacing: { before: 240 },
      })
    );
    for (const strength of report.strengths) {
      children.push(new Paragraph({ text: `• ${strength}`, spacing: { after: 60 } }));
    }
  }

  if (report?.areasForImprovement?.length > 0) {
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        children: [new TextRun({ text: 'Areas for Improvement', bold: true })],
        spacing: { before: 200 },
      })
    );
    for (const area of report.areasForImprovement) {
      children.push(new Paragraph({ text: `• ${area}`, spacing: { after: 60 } }));
    }
  }

  if (analysis?.strugglingConcepts?.length > 0) {
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        children: [new TextRun({ text: 'Concepts to Revise', bold: true })],
        spacing: { before: 200 },
      })
    );
    for (const concept of analysis.strugglingConcepts) {
      children.push(new Paragraph({ text: `• ${concept}`, spacing: { after: 60 } }));
    }
  }

  if (analysis?.teacherComments?.length > 0) {
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        children: [new TextRun({ text: "Examiner's Notes", bold: true })],
        spacing: { before: 240 },
      })
    );
    for (const comment of analysis.teacherComments) {
      children.push(new Paragraph({ text: comment, spacing: { after: 60 } }));
    }
  }

  for (const [conceptName, lessonData] of Object.entries(lessons)) {
    const lesson = lessonLang === 'ur' ? lessonData.urdu : lessonData.english;
    if (!lesson) continue;
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        children: [new TextRun({ text: `${conceptName}: ${lesson.title}`, bold: true })],
        spacing: { before: 240 },
      }),
      new Paragraph({ text: lesson.simpleExplanation || '', spacing: { after: 100 } })
    );
    for (const step of lesson.steps || []) {
      children.push(new Paragraph({ text: `• ${step}`, spacing: { after: 40 } }));
    }
  }

  const doc = new Document({ sections: [{ children }] });
  const blob = await Packer.toBlob(doc);
  const baseName = fileName.replace(/\.[^.]+$/, '');
  const suffix = isWrongOnly ? 'revision-answer-key' : 'answer-key-marking-scheme';
  triggerBlobDownload(blob, `${baseName}-${suffix}.docx`);
}

/**
 * Generates and downloads an editable Word (.docx) version of an AI-tailored study document.
 */
export async function downloadTailoredDocx(docData) {
  if (!docData) return;

  const children = [
    new Paragraph({
      heading: HeadingLevel.HEADING_1,
      children: [new TextRun({ text: docData.title || 'Study Notes', bold: true })],
    }),
  ];

  if (docData.subtitle) {
    children.push(
      new Paragraph({
        children: [new TextRun({ text: docData.subtitle, bold: true })],
        spacing: { after: 200 },
      })
    );
  }

  if (docData.infoTable?.length > 0) {
    children.push(
      makeTable(
        ['Details', 'Information'],
        docData.infoTable.map((r) => [r.label, r.value])
      ),
      new Paragraph({ text: '', spacing: { after: 160 } })
    );
  }

  for (const sec of docData.sections || []) {
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        children: [new TextRun({ text: sec.heading || '', bold: true })],
        spacing: { before: 200 },
      })
    );
    if (sec.body) {
      children.push(new Paragraph({ text: sec.body, spacing: { after: 100 } }));
    }
    if (sec.table?.headers?.length > 0 && sec.table?.rows?.length > 0) {
      children.push(
        makeTable(sec.table.headers, sec.table.rows),
        new Paragraph({ text: '', spacing: { after: 120 } })
      );
    }
    for (const b of sec.bullets || []) {
      children.push(new Paragraph({ text: `• ${b}`, spacing: { after: 50 } }));
    }
    for (const ex of sec.examples || []) {
      children.push(
        new Paragraph({
          children: [
            new TextRun({ text: 'Example / Solution: ', bold: true }),
            new TextRun({ text: ex }),
          ],
          spacing: { before: 60, after: 80 },
        })
      );
    }
    if (sec.codeBlock) {
      children.push(
        new Paragraph({
          children: [new TextRun({ text: sec.codeBlock, font: 'Consolas', size: 18 })],
          spacing: { before: 80, after: 120 },
        })
      );
    }
  }

  if (docData.conclusion) {
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        children: [new TextRun({ text: 'Conclusion', bold: true })],
        spacing: { before: 200 },
      }),
      new Paragraph({ text: docData.conclusion })
    );
  }

  const doc = new Document({ sections: [{ children }] });
  const blob = await Packer.toBlob(doc);
  const rawName = (docData.fileName || 'study-notes').replace(/\.[^.]+$/, '');
  triggerBlobDownload(blob, `${rawName}.docx`);
}
