function CL_FROM_JOB2VERSION_ONLY() {
  // function automates cover letter creation 
  // given sheet containing:
  //	1. job title
  //	2. 
  // ===============================
  // CONFIG
  // ===============================
  // add date of script compile to each cover
  const fillDate = true;

  // ids (last part of webisite html) for the job and topic sentence matricies/sheets
  const VERSIONS_ID = "1cxc1iC3DOgHEblWf3wDpe7DMtjg5KbpM";
  const OUT_ID      = "1cYUnALLVN2GOEZ9-hLmn3AMIyY-B1qRE";

  const MAP_SHEET   = "job2versionMatrix";
  const TOPIC_SHEET = "topicSentences";

  // application reference variable 
  const ss = SpreadsheetApp.getActive();

  // ===============================
  // LOAD DATA
  // ===============================
  const M = ss.getSheetByName(MAP_SHEET).getDataRange().getValues();
  const T = ss.getSheetByName(TOPIC_SHEET).getDataRange().getValues();

  // ===============================
  // BUILD TOPIC LOOKUP
  // ===============================
  const topicById = {};
  for (let i = 1; i < T.length; i++) {
    const id = (T[i][0] || "").toString().trim().toUpperCase();
    const sentence = (T[i][1] || "").toString().trim();
    if (id && sentence) topicById[id] = sentence;
  }

  // ===============================
  // RESUME VERSION → TEMPLATE MAP
  // ===============================
  const resumeVersionMap = {
    "SYSTEMS / INTEGRATION": "A",
    "SOFTWARE": "B",
    "SCIENTIST": "C"
  };

  // ===============================
  // DRIVE SETUP
  // ===============================
  const versions = DriveApp.getFolderById(VERSIONS_ID);
  const parent   = DriveApp.getFolderById(OUT_ID);

  const stamp = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    "yyyyMMdd_HHmmss"
  );
  const out = parent.createFolder(stamp);

  const templateId = {
    A: versions.getFilesByName("sysEngCover").next().getId(),
    B: versions.getFilesByName("softEngCover").next().getId(),
    C: versions.getFilesByName("sciCover").next().getId()
  };

  // ===============================
  // MAIN LOOP
  // ===============================
  for (let i = 1; i < M.length; i++) {

    const position   = (M[i][0] || "").toString().trim();
    const rawVersion = (M[i][2] || "").toString().toUpperCase().trim();
    if (!position || !rawVersion) continue;

    const version = resumeVersionMap[rawVersion];
    if (!version) continue;

    const tsList = [M[i][3], M[i][4], M[i][5]]
      .map(x => (x || "").toString().trim().toUpperCase())
      .filter(x => x && x !== "—");

    let topic = "";
    let usedTS = "";

    for (let j = 0; j < tsList.length; j++) {
      if (topicById[tsList[j]]) {
        topic = topicById[tsList[j]];
        usedTS = tsList[j];
        break;
      }
    }
    if (!topic) continue;

    const noSpaces = position.replace(/\s+/g, "");
    const fileName = `cover${noSpaces}_${usedTS}`
                      .replace(/\s+/g, "") ;
    console.log({filename});
    const file = DriveApp
      .getFileById(templateId[version])
      .makeCopy(out);

    
    file.setName(`cover${position.replace(/\s+/g, "")}_${usedTS}`);
    Utilities.sleep(200);      // breaks Drive name cache

    const doc = DocumentApp.openById(file.getId());
    const body = doc.getBody();

    body.replaceText("\\{\\{POSITION\\}\\}", position);
    body.replaceText("\\{\\{TOPIC_SENTENCE\\}\\}", topic);

    if (fillDate) {
      const date = Utilities.formatDate(
        new Date(),
        Session.getScriptTimeZone(),
        "MMMM d, yyyy"
      );
      body.replaceText("\\{\\{DATE\\}\\}", date);
    }

    doc.saveAndClose();
  }
}


