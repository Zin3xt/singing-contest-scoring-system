/**
 * Singing Contest Scoring System
 *
 * Paste this file into Apps Script as Code.gs.
 * Then run setupContestWorkbook() once from the Apps Script editor.
 */

const SHEETS = {
  SETTINGS: 'Settings',
  CONTESTANTS: 'Contestants',
  CRITERIA: 'Criteria',
  JUDGE_SCORES: 'Judge Scores',
  AUDIENCE_VOTES: 'Audience Votes',
  TALLY: 'Tally',
  PUBLIC_SCOREBOARD: 'Public Scoreboard'
};

const SETTINGS = {
  CONTEST_NAME: 'Contest name',
  JUDGE_WEIGHT: 'Judge score weight percentage',
  AUDIENCE_WEIGHT: 'Audience vote weight percentage',
  SHOW_NAMES: 'Show names on public scoreboard',
  VOTING_STATUS: 'Voting status',
  WEB_APP_URL: 'Web App URL'
};

const CONTESTANT_HEADERS = [
  'Contestant ID',
  'Contestant Name',
  'Display Code',
  'Song Title',
  'QR Vote Link',
  'QR Code Image',
  'Status'
];

const CRITERIA_HEADERS = ['Criteria Name', 'Max Score', 'Weight %'];
const JUDGE_HEADERS = [
  'Timestamp',
  'Judge Name',
  'Contestant ID',
  'Overall Performance',
  'Entertainment Value',
  'Audience Impact',
  'Song Interpretation',
  'Voice Quality',
  'Total Score',
  'Remarks'
];
const VOTE_HEADERS = [
  'Timestamp',
  'Voter ID or device/session ID',
  'Contestant ID',
  'Vote Count',
  'Valid/Invalid'
];
const TALLY_HEADERS = [
  'Rank',
  'Contestant ID',
  'Display Name',
  'Judge 1 Score',
  'Judge 2 Score',
  'Judge 3 Score',
  'Average Judge Score',
  'Audience Votes',
  'Audience Score',
  'Final Score',
  'Status'
];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Contest Admin')
    .addItem('Setup / Repair Template', 'setupContestWorkbook')
    .addSeparator()
    .addItem('Add Contestant', 'addContestant')
    .addItem('Generate QR Codes', 'generateQrCodes')
    .addItem('Show Main Voting Link', 'showMainVotingLink')
    .addSeparator()
    .addItem('Open Voting', 'openVoting')
    .addItem('Close Voting', 'closeVoting')
    .addSeparator()
    .addItem('Refresh Tally', 'refreshTally')
    .addItem('Show/Hide Contestant Names', 'toggleShowNames')
    .addSeparator()
    .addItem('Reset Contest Data', 'resetContestData')
    .addToUi();
}

function setupContestWorkbook() {
  const ss = SpreadsheetApp.getActive();
  setupSettings_(ss);
  setupContestants_(ss);
  setupCriteria_(ss);
  setupJudgeScores_(ss);
  setupAudienceVotes_(ss);
  setupTally_(ss);
  setupPublicScoreboard_(ss);
  refreshTally();
  SpreadsheetApp.getUi().alert('Contest workbook setup is complete.');
}

function addContestant() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActive();
  setupContestWorkbookIfNeeded_(ss);

  const namePrompt = ui.prompt('Add Contestant', 'Enter contestant name:', ui.ButtonSet.OK_CANCEL);
  if (namePrompt.getSelectedButton() !== ui.Button.OK) return;
  const contestantName = namePrompt.getResponseText().trim();
  if (!contestantName) {
    ui.alert('Contestant name is required.');
    return;
  }

  const songPrompt = ui.prompt('Add Contestant', 'Enter song title:', ui.ButtonSet.OK_CANCEL);
  if (songPrompt.getSelectedButton() !== ui.Button.OK) return;
  const songTitle = songPrompt.getResponseText().trim();
  if (!songTitle) {
    ui.alert('Song title is required.');
    return;
  }

  const sheet = ss.getSheetByName(SHEETS.CONTESTANTS);
  const nextNumber = getNextContestantNumber_(sheet);
  const contestantId = 'C' + String(nextNumber).padStart(3, '0');
  const displayCode = 'Contestant ' + String(nextNumber).padStart(2, '0');
  const voteLink = buildVoteLink_(contestantId);
  sheet.appendRow([contestantId, contestantName, displayCode, songTitle, voteLink, '', 'Active']);
  const row = sheet.getLastRow();
  const qrFormula = buildQrFormula_(row);
  sheet.getRange(row, 5).setWrap(true);
  sheet.getRange(row, 6).setFormula(qrFormula).setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(row, 120);

  refreshTally();
  ui.alert('Added ' + displayCode + ' (' + contestantId + ').');
}

function generateQrCodes() {
  const ss = SpreadsheetApp.getActive();
  setupContestWorkbookIfNeeded_(ss);
  const sheet = ss.getSheetByName(SHEETS.CONTESTANTS);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert('No contestants found.');
    return;
  }

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const links = [];
  const formulas = [];
  for (let i = 0; i < ids.length; i++) {
    const contestantId = String(ids[i][0] || '').trim();
    if (!contestantId) {
      links.push(['']);
      formulas.push(['']);
      continue;
    }
    const voteLink = buildVoteLink_(contestantId);
    links.push([voteLink]);
    formulas.push([buildQrFormula_(i + 2)]);
  }
  sheet.getRange(2, 5, links.length, 1).setValues(links).setWrap(true);
  sheet.getRange(2, 6, formulas.length, 1).setFormulas(formulas);
  sheet.setRowHeights(2, links.length, 120);
  SpreadsheetApp.getUi().alert('QR vote links and QR code formulas were regenerated.');
}

function showMainVotingLink() {
  const votingUrl = buildGeneralVotingLink_();
  const judgeUrl = votingUrl + (votingUrl.indexOf('?') === -1 ? '?' : '&') + 'page=judge';
  const scoreboardUrl = votingUrl + (votingUrl.indexOf('?') === -1 ? '?' : '&') + 'page=scoreboard';
  SpreadsheetApp.getUi().alert(
    'Main Voting Link',
    'Use this one link or QR code for all audience voting:\n\n' + votingUrl +
      '\n\nJudge scoring page:\n' + judgeUrl +
      '\n\nPublic scoreboard page:\n' + scoreboardUrl,
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function openVoting() {
  setSetting_(SETTINGS.VOTING_STATUS, 'OPEN');
  SpreadsheetApp.getUi().alert('Voting is now OPEN.');
}

function closeVoting() {
  setSetting_(SETTINGS.VOTING_STATUS, 'CLOSED');
  SpreadsheetApp.getUi().alert('Voting is now CLOSED.');
}

function toggleShowNames() {
  const current = getSetting_(SETTINGS.SHOW_NAMES);
  const next = !toBoolean_(current);
  setSetting_(SETTINGS.SHOW_NAMES, next);
  refreshTally();
  SpreadsheetApp.getUi().alert('Show names on public scoreboard is now ' + String(next).toUpperCase() + '.');
}

function resetContestData() {
  const ui = SpreadsheetApp.getUi();
  const confirm = ui.alert(
    'Reset Contest Data',
    'This clears judge scores, audience votes, tally rows, and the public scoreboard. Contestants, criteria, and settings are kept. Continue?',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  const ss = SpreadsheetApp.getActive();
  clearDataRows_(ss.getSheetByName(SHEETS.JUDGE_SCORES));
  clearDataRows_(ss.getSheetByName(SHEETS.AUDIENCE_VOTES));
  clearDataRows_(ss.getSheetByName(SHEETS.TALLY));
  setupPublicScoreboard_(ss);
  refreshTally();
  ui.alert('Contest data was reset.');
}

function refreshTally() {
  const ss = SpreadsheetApp.getActive();
  setupContestWorkbookIfNeeded_(ss);

  const contestants = getContestants_().filter(function (contestant) {
    return isActiveStatus_(contestant.status);
  });
  const judgeScores = getJudgeScoresByContestant_();
  const voteCounts = getValidVoteCounts_();
  const judgeWeight = normalizeWeight_(getSetting_(SETTINGS.JUDGE_WEIGHT));
  const audienceWeight = normalizeWeight_(getSetting_(SETTINGS.AUDIENCE_WEIGHT));
  const showNames = toBoolean_(getSetting_(SETTINGS.SHOW_NAMES));

  let maxVotes = 0;
  contestants.forEach(function (contestant) {
    maxVotes = Math.max(maxVotes, voteCounts[contestant.id] || 0);
  });

  const rows = contestants.map(function (contestant) {
    const scores = judgeScores[contestant.id] || {};
    const judge1 = numericOrBlank_(scores['Judge 1']);
    const judge2 = numericOrBlank_(scores['Judge 2']);
    const judge3 = numericOrBlank_(scores['Judge 3']);
    const submittedScores = [judge1, judge2, judge3].filter(function (score) {
      return score !== '';
    });
    const averageJudgeScore = submittedScores.length
      ? round2_(submittedScores.reduce(function (sum, score) { return sum + score; }, 0) / submittedScores.length)
      : 0;
    const audienceVotes = voteCounts[contestant.id] || 0;
    const audienceScore = maxVotes > 0 ? round2_((audienceVotes / maxVotes) * 100) : 0;
    const finalScore = round2_((averageJudgeScore * judgeWeight) + (audienceScore * audienceWeight));
    return {
      id: contestant.id,
      displayName: showNames ? contestant.name : contestant.displayCode,
      judge1: judge1,
      judge2: judge2,
      judge3: judge3,
      averageJudgeScore: averageJudgeScore,
      audienceVotes: audienceVotes,
      audienceScore: audienceScore,
      finalScore: finalScore,
      status: contestant.status
    };
  });

  rows.sort(function (a, b) {
    if (b.finalScore !== a.finalScore) return b.finalScore - a.finalScore;
    return b.audienceVotes - a.audienceVotes;
  });

  const tallyRows = rows.map(function (row, index) {
    return [
      index + 1,
      row.id,
      row.displayName,
      row.judge1,
      row.judge2,
      row.judge3,
      row.averageJudgeScore,
      row.audienceVotes,
      row.audienceScore,
      row.finalScore,
      row.status
    ];
  });

  const tally = ss.getSheetByName(SHEETS.TALLY);
  clearDataRows_(tally);
  if (tallyRows.length) {
    tally.getRange(2, 1, tallyRows.length, TALLY_HEADERS.length).setValues(tallyRows);
    tally.getRange(2, 4, tallyRows.length, 6).setNumberFormat('0.00');
    tally.getRange(2, 10, tallyRows.length, 1).setNumberFormat('0.00');
  }
  styleTally_(tally);
  renderPublicScoreboard_(rows);
}

function doGet(e) {
  const page = String((e && e.parameter && e.parameter.page) || '').toLowerCase();
  if (page === 'judge') {
    return HtmlService.createTemplateFromFile('Judge')
      .evaluate()
      .setTitle('Judge Scoring')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  if (page === 'scoreboard') {
    return HtmlService.createTemplateFromFile('Scoreboard')
      .evaluate()
      .setTitle('Public Scoreboard')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  const template = HtmlService.createTemplateFromFile('Index');
  // Single voting page mode: ignore old per-contestant ?id= links and let voters choose.
  template.initialContestantId = '';
  return template
    .evaluate()
    .setTitle('Audience Voting')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getAudiencePageData(contestantId, voterId) {
  setupContestWorkbookIfNeeded_(SpreadsheetApp.getActive());
  contestantId = sanitizeText_(contestantId);
  const votingStatus = String(getSetting_(SETTINGS.VOTING_STATUS) || 'CLOSED').toUpperCase();
  const alreadyVoted = voterId ? hasValidVote_(voterId) : false;
  const activeContestants = getContestants_().filter(function (contestant) {
    return isActiveStatus_(contestant.status);
  });

  if (!contestantId) {
    return {
      ok: activeContestants.length > 0,
      mode: 'select',
      contestName: getSetting_(SETTINGS.CONTEST_NAME),
      votingOpen: votingStatus === 'OPEN',
      alreadyVoted: alreadyVoted,
      message: activeContestants.length ? '' : 'No active contestants found.',
      contestants: activeContestants.map(function (contestant) {
        return {
          id: contestant.id,
          displayName: contestant.name || contestant.displayCode,
          songTitle: contestant.songTitle
        };
      })
    };
  }

  const contestant = findContestant_(contestantId);

  if (!contestant || !isActiveStatus_(contestant.status)) {
    if (activeContestants.length) {
      return {
        ok: true,
        mode: 'select',
        contestName: getSetting_(SETTINGS.CONTEST_NAME),
        votingOpen: votingStatus === 'OPEN',
        alreadyVoted: alreadyVoted,
        message: 'Choose a contestant.',
        contestants: activeContestants.map(function (contestant) {
          return {
            id: contestant.id,
            displayName: contestant.name || contestant.displayCode,
            songTitle: contestant.songTitle
          };
        })
      };
    }
    return {
      ok: false,
      contestName: getSetting_(SETTINGS.CONTEST_NAME),
      votingOpen: votingStatus === 'OPEN',
      message: 'Contestant not found or inactive.'
    };
  }

  return {
    ok: true,
    contestName: getSetting_(SETTINGS.CONTEST_NAME),
    votingOpen: votingStatus === 'OPEN',
    alreadyVoted: alreadyVoted,
    contestantId: contestant.id,
    displayCode: contestant.displayCode,
    displayName: contestant.name || contestant.displayCode,
    songTitle: contestant.songTitle
  };
}

function submitAudienceVote(contestantId, voterId) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActive();
    setupContestWorkbookIfNeeded_(ss);

    const votingStatus = String(getSetting_(SETTINGS.VOTING_STATUS) || 'CLOSED').toUpperCase();
    if (votingStatus !== 'OPEN') {
      return { ok: false, message: 'Voting is closed.' };
    }

    contestantId = sanitizeText_(contestantId);
    voterId = sanitizeText_(voterId);
    if (!contestantId || !voterId) {
      return { ok: false, message: 'Missing vote information. Please reload the page and try again.' };
    }

    const contestant = findContestant_(contestantId);
    if (!contestant || !isActiveStatus_(contestant.status)) {
      return { ok: false, message: 'Contestant not found or inactive.' };
    }

    const voteSheet = ss.getSheetByName(SHEETS.AUDIENCE_VOTES);
    if (hasValidVote_(voterId)) {
      voteSheet.appendRow([new Date(), voterId, contestantId, 0, 'Invalid']);
      return { ok: false, message: 'This device or browser has already submitted a vote.' };
    }

    voteSheet.appendRow([new Date(), voterId, contestantId, 1, 'Valid']);
    refreshTally();
    return { ok: true, message: 'Vote submitted. Thank you.' };
  } finally {
    lock.releaseLock();
  }
}

function getJudgePageData() {
  setupContestWorkbookIfNeeded_(SpreadsheetApp.getActive());
  return {
    contestName: getSetting_(SETTINGS.CONTEST_NAME),
    judges: ['Judge 1', 'Judge 2', 'Judge 3'],
    criteria: getCriteria_(),
    contestants: getContestants_().filter(function (contestant) {
      return isActiveStatus_(contestant.status);
    }).map(function (contestant) {
      return {
        id: contestant.id,
        label: contestant.displayCode + ' - ' + contestant.name + ' (' + contestant.songTitle + ')'
      };
    })
  };
}

function getExistingJudgeScore(judgeName, contestantId) {
  judgeName = sanitizeText_(judgeName);
  contestantId = sanitizeText_(contestantId);
  if (!judgeName || !contestantId) return { found: false };

  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEETS.JUDGE_SCORES);
  const rowNumber = findJudgeScoreRow_(sheet, judgeName, contestantId);
  if (!rowNumber) return { found: false };

  const criteria = getCriteria_();
  const row = sheet.getRange(rowNumber, 1, 1, JUDGE_HEADERS.length).getValues()[0];
  const scores = {};
  criteria.forEach(function (item, index) {
    scores[item.name] = row[3 + index];
  });
  const totalScoreIndex = 3 + criteria.length;
  const remarksIndex = totalScoreIndex + 1;
  return {
    found: true,
    scores: scores,
    totalScore: row[totalScoreIndex],
    remarks: row[remarksIndex] || ''
  };
}

function submitJudgeScore(payload) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(10000);
  try {
    setupContestWorkbookIfNeeded_(SpreadsheetApp.getActive());
    payload = payload || {};
    const judgeName = sanitizeText_(payload.judgeName);
    const contestantId = sanitizeText_(payload.contestantId);
    const remarks = sanitizeText_(payload.remarks || '');
    const validJudges = ['Judge 1', 'Judge 2', 'Judge 3'];

    if (validJudges.indexOf(judgeName) === -1) {
      return { ok: false, message: 'Select a valid judge name.' };
    }
    const contestant = findContestant_(contestantId);
    if (!contestant || !isActiveStatus_(contestant.status)) {
      return { ok: false, message: 'Select a valid active contestant.' };
    }

    const criteria = getCriteria_();
    const scoresByCriteria = payload.scores || {};
    const scoreValues = [];
    let totalScore = 0;

    for (let i = 0; i < criteria.length; i++) {
      const item = criteria[i];
      const raw = scoresByCriteria[item.name];
      const score = Number(raw);
      if (raw === '' || raw === null || raw === undefined || isNaN(score)) {
        return { ok: false, message: item.name + ' score is required.' };
      }
      if (score < 0 || score > item.maxScore) {
        return { ok: false, message: item.name + ' must be between 0 and ' + item.maxScore + '.' };
      }
      scoreValues.push(score);
      totalScore += (score / item.maxScore) * item.weight;
    }

    totalScore = round2_(totalScore);
    const sheet = SpreadsheetApp.getActive().getSheetByName(SHEETS.JUDGE_SCORES);
    const existingRow = findJudgeScoreRow_(sheet, judgeName, contestantId);
    const rowValues = [new Date(), judgeName, contestantId]
      .concat(scoreValues)
      .concat([totalScore, remarks]);

    if (existingRow) {
      sheet.getRange(existingRow, 1, 1, rowValues.length).setValues([rowValues]);
      refreshTally();
      return { ok: true, updated: true, message: 'Existing score updated. Total score: ' + totalScore.toFixed(2) };
    }

    sheet.appendRow(rowValues);
    refreshTally();
    return { ok: true, updated: false, message: 'Score submitted. Total score: ' + totalScore.toFixed(2) };
  } finally {
    lock.releaseLock();
  }
}

function getPublicScoreboardData() {
  setupContestWorkbookIfNeeded_(SpreadsheetApp.getActive());
  refreshTally();
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEETS.TALLY);
  const lastRow = sheet.getLastRow();
  const rows = lastRow < 2 ? [] : sheet.getRange(2, 1, lastRow - 1, TALLY_HEADERS.length).getValues();
  return {
    contestName: getSetting_(SETTINGS.CONTEST_NAME),
    showNames: toBoolean_(getSetting_(SETTINGS.SHOW_NAMES)),
    votingStatus: getSetting_(SETTINGS.VOTING_STATUS),
    rows: rows.map(function (row) {
      return {
        rank: row[0],
        displayName: row[2],
        audienceVotes: row[7],
        finalScore: row[9]
      };
    })
  };
}

function setupContestWorkbookIfNeeded_(ss) {
  if (!ss.getSheetByName(SHEETS.SETTINGS)) setupSettings_(ss);
  if (!ss.getSheetByName(SHEETS.CONTESTANTS)) setupContestants_(ss);
  if (!ss.getSheetByName(SHEETS.CRITERIA)) setupCriteria_(ss);
  if (!ss.getSheetByName(SHEETS.JUDGE_SCORES)) setupJudgeScores_(ss);
  if (!ss.getSheetByName(SHEETS.AUDIENCE_VOTES)) setupAudienceVotes_(ss);
  if (!ss.getSheetByName(SHEETS.TALLY)) setupTally_(ss);
  if (!ss.getSheetByName(SHEETS.PUBLIC_SCOREBOARD)) setupPublicScoreboard_(ss);
}

function setupSettings_(ss) {
  const sheet = getOrCreateSheet_(ss, SHEETS.SETTINGS);
  const existing = {};
  if (sheet.getLastRow() > 1) {
    const current = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
    current.forEach(function (row) {
      if (row[0]) existing[String(row[0]).trim()] = row[1];
    });
  }
  sheet.clear();
  sheet.getRange(1, 1, 1, 3).setValues([['Setting', 'Value', 'Notes']]);
  sheet.getRange(2, 1, 6, 3).setValues([
    [SETTINGS.CONTEST_NAME, existing[SETTINGS.CONTEST_NAME] || 'Singing Contest', 'Shown on voting, judging, and scoreboard pages.'],
    [SETTINGS.JUDGE_WEIGHT, existing[SETTINGS.JUDGE_WEIGHT] || 0.7, 'Use decimal or percent format. Example: 70%.'],
    [SETTINGS.AUDIENCE_WEIGHT, existing[SETTINGS.AUDIENCE_WEIGHT] || 0.3, 'Use decimal or percent format. Example: 30%.'],
    [SETTINGS.SHOW_NAMES, existing.hasOwnProperty(SETTINGS.SHOW_NAMES) ? existing[SETTINGS.SHOW_NAMES] : false, 'TRUE shows real names. FALSE shows display codes only.'],
    [SETTINGS.VOTING_STATUS, existing[SETTINGS.VOTING_STATUS] || 'CLOSED', 'Use OPEN or CLOSED.'],
    [SETTINGS.WEB_APP_URL, existing[SETTINGS.WEB_APP_URL] || '', 'Paste the deployed Web App URL here, then run Generate QR Codes.']
  ]);
  sheet.getRange('A1:C1').setFontWeight('bold').setBackground('#12355B').setFontColor('#FFFFFF');
  sheet.getRange('B3:B4').setNumberFormat('0%');
  sheet.getRange('B5').insertCheckboxes();
  sheet.getRange('B6').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['OPEN', 'CLOSED'], true).build());
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, 3);
  sheet.setColumnWidth(1, 260);
  sheet.setColumnWidth(2, 220);
  sheet.setColumnWidth(3, 520);
}

function setupContestants_(ss) {
  const sheet = getOrCreateSheet_(ss, SHEETS.CONTESTANTS);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, CONTESTANT_HEADERS.length).setValues([CONTESTANT_HEADERS]);
  } else {
    sheet.getRange(1, 1, 1, CONTESTANT_HEADERS.length).setValues([CONTESTANT_HEADERS]);
  }
  styleHeader_(sheet, CONTESTANT_HEADERS.length);
  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, 7, 150);
  sheet.setColumnWidth(2, 220);
  sheet.setColumnWidth(4, 220);
  sheet.setColumnWidth(5, 360);
  sheet.setColumnWidth(6, 150);
  sheet.getRange('G2:G').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Active', 'Inactive'], true).build());
}

function setupCriteria_(ss) {
  const sheet = getOrCreateSheet_(ss, SHEETS.CRITERIA);
  let criteriaRows = [];
  if (sheet.getLastRow() > 1) {
    criteriaRows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues()
      .filter(function (row) { return row[0]; });
  }
  if (isLegacyDefaultCriteria_(criteriaRows)) criteriaRows = [];
  if (!criteriaRows.length) {
    criteriaRows = [
      ['Overall Performance', 10, 30],
      ['Entertainment Value', 10, 25],
      ['Audience Impact', 10, 20],
      ['Song Interpretation', 10, 15],
      ['Voice Quality', 10, 10]
    ];
  }
  sheet.clear();
  sheet.getRange(1, 1, 1, CRITERIA_HEADERS.length).setValues([CRITERIA_HEADERS]);
  sheet.getRange(2, 1, criteriaRows.length, 3).setValues(criteriaRows);
  styleHeader_(sheet, CRITERIA_HEADERS.length);
  sheet.getRange(2, 2, criteriaRows.length, 2).setNumberFormat('0.00');
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, 3);
}

function setupJudgeScores_(ss) {
  const sheet = getOrCreateSheet_(ss, SHEETS.JUDGE_SCORES);
  if (sheet.getLastRow() === 0) sheet.getRange(1, 1, 1, JUDGE_HEADERS.length).setValues([JUDGE_HEADERS]);
  else sheet.getRange(1, 1, 1, JUDGE_HEADERS.length).setValues([JUDGE_HEADERS]);
  styleHeader_(sheet, JUDGE_HEADERS.length);
  sheet.setFrozenRows(1);
  sheet.getRange('A2:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sheet.getRange('B2:B').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Judge 1', 'Judge 2', 'Judge 3'], true).build());
  sheet.getRange(2, 4, Math.max(sheet.getMaxRows() - 1, 1), JUDGE_HEADERS.length - 4).setNumberFormat('0.00');
  sheet.autoResizeColumns(1, JUDGE_HEADERS.length);
}

function setupAudienceVotes_(ss) {
  const sheet = getOrCreateSheet_(ss, SHEETS.AUDIENCE_VOTES);
  if (sheet.getLastRow() === 0) sheet.getRange(1, 1, 1, VOTE_HEADERS.length).setValues([VOTE_HEADERS]);
  else sheet.getRange(1, 1, 1, VOTE_HEADERS.length).setValues([VOTE_HEADERS]);
  styleHeader_(sheet, VOTE_HEADERS.length);
  sheet.setFrozenRows(1);
  sheet.getRange('A2:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sheet.getRange('D2:D').setNumberFormat('0');
  sheet.getRange('E2:E').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Valid', 'Invalid'], true).build());
  sheet.autoResizeColumns(1, VOTE_HEADERS.length);
}

function setupTally_(ss) {
  const sheet = getOrCreateSheet_(ss, SHEETS.TALLY);
  sheet.clear();
  sheet.getRange(1, 1, 1, TALLY_HEADERS.length).setValues([TALLY_HEADERS]);
  styleTally_(sheet);
}

function setupPublicScoreboard_(ss) {
  const sheet = getOrCreateSheet_(ss, SHEETS.PUBLIC_SCOREBOARD);
  sheet.clear();
  sheet.getRange('A1:D1').merge();
  sheet.getRange('A1').setValue(getSetting_(SETTINGS.CONTEST_NAME) || 'Singing Contest').setFontSize(30).setFontWeight('bold');
  sheet.getRange('A2:D2').merge();
  sheet.getRange('A2').setValue('Public Scoreboard').setFontSize(18).setFontWeight('bold');
  sheet.getRange(4, 1, 1, 4).setValues([['Rank', 'Contestant', 'Final Score', 'Audience Votes']]);
  sheet.getRange('A1:D2').setHorizontalAlignment('center').setBackground('#12355B').setFontColor('#FFFFFF');
  sheet.getRange('A4:D4').setFontWeight('bold').setFontSize(16).setBackground('#D9EAF7');
  sheet.setColumnWidths(1, 1, 110);
  sheet.setColumnWidths(2, 1, 360);
  sheet.setColumnWidths(3, 1, 190);
  sheet.setColumnWidths(4, 1, 190);
  sheet.setRowHeights(1, 2, 42);
  sheet.setFrozenRows(4);
}

function renderPublicScoreboard_(rows) {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(SHEETS.PUBLIC_SCOREBOARD);
  setupPublicScoreboard_(ss);
  if (!rows.length) return;

  const output = rows.map(function (row, index) {
    return [index + 1, row.displayName, row.finalScore, row.audienceVotes];
  });
  sheet.getRange(5, 1, output.length, 4).setValues(output);
  sheet.getRange(5, 1, output.length, 4).setFontSize(22).setVerticalAlignment('middle');
  sheet.getRange(5, 1, output.length, 1).setHorizontalAlignment('center').setFontWeight('bold');
  sheet.getRange(5, 3, output.length, 1).setNumberFormat('0.00').setHorizontalAlignment('right');
  sheet.getRange(5, 4, output.length, 1).setNumberFormat('0').setHorizontalAlignment('right');
  sheet.setRowHeights(5, output.length, 44);
}

function styleHeader_(sheet, headerCount) {
  sheet.getRange(1, 1, 1, headerCount)
    .setFontWeight('bold')
    .setBackground('#12355B')
    .setFontColor('#FFFFFF')
    .setHorizontalAlignment('center');
}

function styleTally_(sheet) {
  styleHeader_(sheet, TALLY_HEADERS.length);
  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, TALLY_HEADERS.length, 145);
  sheet.setColumnWidth(3, 220);
  sheet.getRange('D2:J').setNumberFormat('0.00');
  sheet.getRange('H2:H').setNumberFormat('0');
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function clearDataRows_(sheet) {
  if (!sheet) return;
  const lastRow = sheet.getLastRow();
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, lastCol).clearContent();
}

function getNextContestantNumber_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 1;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  let maxNumber = 0;
  ids.forEach(function (row) {
    const match = String(row[0] || '').match(/^C(\d+)$/i);
    if (match) maxNumber = Math.max(maxNumber, Number(match[1]));
  });
  return maxNumber + 1;
}

function buildVoteLink_(contestantId) {
  const baseUrl = buildGeneralVotingLink_();
  const separator = baseUrl.indexOf('?') === -1 ? '?' : '&';
  return baseUrl + separator + 'id=' + encodeURIComponent(contestantId);
}

function buildGeneralVotingLink_() {
  const baseUrl = String(getSetting_(SETTINGS.WEB_APP_URL) || ScriptApp.getService().getUrl() || '').trim();
  if (!baseUrl) {
    throw new Error('Set Settings > Web App URL after deploying the Apps Script web app.');
  }
  return baseUrl;
}

function buildQrFormula_(rowNumber) {
  return '=IMAGE("https://quickchart.io/qr?size=220&text="&ENCODEURL(E' + rowNumber + '))';
}

function getSetting_(key) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEETS.SETTINGS);
  if (!sheet) return '';
  const values = sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 1), 2).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]).trim() === key) return values[i][1];
  }
  return '';
}

function setSetting_(key, value) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEETS.SETTINGS);
  const values = sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 1), 1).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]).trim() === key) {
      sheet.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  sheet.appendRow([key, value, '']);
}

function getContestants_() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEETS.CONTESTANTS);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, CONTESTANT_HEADERS.length).getValues()
    .filter(function (row) { return row[0]; })
    .map(function (row) {
      return {
        id: sanitizeText_(row[0]),
        name: sanitizeText_(row[1]),
        displayCode: sanitizeText_(row[2]),
        songTitle: sanitizeText_(row[3]),
        voteLink: sanitizeText_(row[4]),
        status: sanitizeText_(row[6] || 'Active')
      };
    });
}

function findContestant_(contestantId) {
  contestantId = sanitizeText_(contestantId);
  const contestants = getContestants_();
  for (let i = 0; i < contestants.length; i++) {
    if (contestants[i].id === contestantId) return contestants[i];
  }
  return null;
}

function getCriteria_() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEETS.CRITERIA);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, 3).getValues()
    .filter(function (row) { return row[0]; })
    .map(function (row) {
      return {
        name: sanitizeText_(row[0]),
        maxScore: Number(row[1]) || 10,
        weight: Number(row[2]) || 0
      };
    });
}

function getJudgeScoresByContestant_() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEETS.JUDGE_SCORES);
  const lastRow = sheet.getLastRow();
  const output = {};
  if (lastRow < 2) return output;

  const rows = sheet.getRange(2, 1, lastRow - 1, JUDGE_HEADERS.length).getValues();
  const totalScoreIndex = JUDGE_HEADERS.indexOf('Total Score');
  rows.forEach(function (row) {
    const judgeName = sanitizeText_(row[1]);
    const contestantId = sanitizeText_(row[2]);
    const totalScore = Number(row[totalScoreIndex]);
    if (!judgeName || !contestantId || isNaN(totalScore)) return;
    if (!output[contestantId]) output[contestantId] = {};
    output[contestantId][judgeName] = totalScore;
  });
  return output;
}

function getValidVoteCounts_() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEETS.AUDIENCE_VOTES);
  const lastRow = sheet.getLastRow();
  const counts = {};
  if (lastRow < 2) return counts;

  const rows = sheet.getRange(2, 1, lastRow - 1, VOTE_HEADERS.length).getValues();
  rows.forEach(function (row) {
    const contestantId = sanitizeText_(row[2]);
    const voteCount = Number(row[3]) || 0;
    const status = sanitizeText_(row[4]);
    if (contestantId && status === 'Valid') {
      counts[contestantId] = (counts[contestantId] || 0) + voteCount;
    }
  });
  return counts;
}

function hasValidVote_(voterId) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEETS.AUDIENCE_VOTES);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;

  voterId = sanitizeText_(voterId);
  const rows = sheet.getRange(2, 1, lastRow - 1, VOTE_HEADERS.length).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (sanitizeText_(rows[i][1]) === voterId && sanitizeText_(rows[i][4]) === 'Valid') return true;
  }
  return false;
}

function findJudgeScoreRow_(sheet, judgeName, contestantId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  const rows = sheet.getRange(2, 1, lastRow - 1, JUDGE_HEADERS.length).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (sanitizeText_(rows[i][1]) === judgeName && sanitizeText_(rows[i][2]) === contestantId) {
      return i + 2;
    }
  }
  return 0;
}

function normalizeWeight_(value) {
  const number = Number(value);
  if (isNaN(number)) return 0;
  return number > 1 ? number / 100 : number;
}

function toBoolean_(value) {
  return value === true || String(value).toUpperCase() === 'TRUE';
}

function isLegacyDefaultCriteria_(rows) {
  if (!rows || rows.length !== 4) return false;
  const names = rows.map(function (row) {
    return sanitizeText_(row[0]).toUpperCase();
  }).join('|');
  return names === 'VOICE QUALITY|PITCH / TIMING|STAGE PRESENCE|SONG INTERPRETATION';
}

function isActiveStatus_(value) {
  return String(value || '').trim().toUpperCase() === 'ACTIVE';
}

function numericOrBlank_(value) {
  const number = Number(value);
  return isNaN(number) ? '' : round2_(number);
}

function round2_(value) {
  return Math.round((Number(value) || 0) * 100) / 100;
}

function sanitizeText_(value) {
  return String(value === null || value === undefined ? '' : value).trim();
}
