function createReviewDoc_(review) {
  const doc = DocumentApp.create("Apps Script Code Review");
  const body = doc.getBody();

  body.appendParagraph("Apps Script Code Review").setHeading(DocumentApp.ParagraphHeading.TITLE);

  addSection_(body, "Summary", review.summary || "");
  addListSection_(body, "Strengths", review.strengths || []);
  addListSection_(body, "Potential Bugs", review.bugs || []);
  addListSection_(body, "Performance", review.performance || []);
  addListSection_(body, "Security", review.security || []);
  addListSection_(body, "Best Practices", review.bestPractices || []);

  body.appendParagraph("Suggested Refactor").setHeading(DocumentApp.ParagraphHeading.HEADING2);
  body.appendParagraph(review.refactoredCode || "No refactored code returned.");

  return "Code review created:\n" + doc.getUrl();
}

function addSection_(body, heading, text) {
  body.appendParagraph(heading).setHeading(DocumentApp.ParagraphHeading.HEADING2);
  body.appendParagraph(text || "");
}

function addListSection_(body, heading, items) {
  body.appendParagraph(heading).setHeading(DocumentApp.ParagraphHeading.HEADING2);
  if (!items.length) {
    body.appendParagraph("No major issues found.");
    return;
  }
  items.forEach(function(item) {
    body.appendListItem(String(item));
  });
}