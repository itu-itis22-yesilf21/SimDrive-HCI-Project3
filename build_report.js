// Builds SimDrive_HCI_Project3_Report.docx  (run: node build_report.js)
const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, ImageRun, Table, TableRow, TableCell, WidthType, ShadingType,
  AlignmentType, HeadingLevel, LevelFormat, Footer, PageNumber, TableOfContents, BorderStyle, PageBreak,
} = require('docx');

const FIG = path.join(__dirname, 'figures');
const FONT = 'Calibri';
const CONTENT = 9360; // 6.5 in

// ---------------------------------------------------------------- inline markup
// **bold**, *italic*, ==highlight== (yellow, for the team to check)
function runs(text, base = {}) {
  const out = [];
  const re = /(\*\*[^*]+\*\*|\*[^*]+\*|==[^=]+==)/g;
  let last = 0, m;
  while ((m = re.exec(text))) {
    if (m.index > last) out.push(new TextRun({ text: text.slice(last, m.index), ...base }));
    const t = m[0];
    if (t.startsWith('**')) out.push(new TextRun({ text: t.slice(2, -2), bold: true, ...base }));
    else if (t.startsWith('==')) out.push(new TextRun({ text: t.slice(2, -2), highlight: 'yellow', ...base }));
    else out.push(new TextRun({ text: t.slice(1, -1), italics: true, ...base }));
    last = m.index + t.length;
  }
  if (last < text.length) out.push(new TextRun({ text: text.slice(last), ...base }));
  return out;
}
const P = (t, o = {}) => new Paragraph({ children: runs(t, o.run || {}), spacing: o.spacing, alignment: o.align, keepNext: o.keepNext });
const H1 = t => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)] });
const H2 = t => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)] });
const H3 = t => new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(t)] });
const H4 = t => new Paragraph({ heading: HeadingLevel.HEADING_4, children: [new TextRun(t)] });
const B = (t, lvl = 0) => new Paragraph({ numbering: { reference: 'bullets', level: lvl }, children: runs(t), spacing: { after: 60 } });
const N = (t, ref = 'num1') => new Paragraph({ numbering: { reference: ref, level: 0 }, children: runs(t), spacing: { after: 60 } });
const caption = t => new Paragraph({ children: [new TextRun({ text: t, italics: true })], spacing: { before: 40, after: 220 } });
const tcap = t => new Paragraph({ children: [new TextRun({ text: t, italics: true })], spacing: { before: 120, after: 80 }, keepNext: true });

// ---------------------------------------------------------------- tables
const border = { style: BorderStyle.SINGLE, size: 4, color: 'A6A6A6' };
const borders = { top: border, bottom: border, left: border, right: border };
function table(head, rows, widths, opt = {}) {
  const total = widths.reduce((a, b) => a + b, 0);
  const keep = opt.keep;
  const cell = (t, w, isHead, hl) => new TableCell({
    width: { size: w, type: WidthType.DXA }, borders,
    shading: isHead ? { fill: 'E7E6E6', type: ShadingType.CLEAR, color: 'auto' } : undefined,
    margins: { top: 50, bottom: 50, left: 90, right: 90 },
    children: String(t).split('\n').map(line => new Paragraph({ children: runs(hl ? '==' + line + '==' : line, isHead ? { bold: true, size: 20 } : { size: 20 }), spacing: { after: 0 }, keepNext: !!keep })),
  });
  const trs = [];
  if (head) trs.push(new TableRow({ tableHeader: true, cantSplit: true, children: head.map((h, i) => cell(h, widths[i], true)) }));
  rows.forEach(r => trs.push(new TableRow({ cantSplit: true, children: r.map((c, i) => cell(c, widths[i], false, opt.highlight)) })));
  return new Table({ width: { size: total, type: WidthType.DXA }, columnWidths: widths, rows: trs });
}

// ---------------------------------------------------------------- figures
function img(file, wpx) {
  const buf = fs.readFileSync(path.join(FIG, file));
  // jpg size from SOF marker
  let i = 2, w = 0, h = 0;
  while (i < buf.length) {
    if (buf[i] !== 0xFF) { i++; continue; }
    const mk = buf[i + 1], len = buf.readUInt16BE(i + 2);
    if (mk >= 0xC0 && mk <= 0xC3) { h = buf.readUInt16BE(i + 5); w = buf.readUInt16BE(i + 7); break; }
    i += 2 + len;
  }
  return new ImageRun({ type: 'jpg', data: buf, transformation: { width: wpx, height: Math.round(h * wpx / w) }, altText: { title: file, description: file, name: file } });
}
const fig = (file, cap, wpx = 624) => [new Paragraph({ children: [img(file, wpx)], keepNext: true, spacing: { after: 40 }, alignment: AlignmentType.CENTER }), caption(cap)];
function figRow(files, cap, wpx) {
  const n = files.length, cw = Math.floor(CONTENT / n);
  const w = wpx || Math.floor(624 / n) - 6;
  const noB = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
  const nb = { top: noB, bottom: noB, left: noB, right: noB };
  return [new Table({
    width: { size: cw * n, type: WidthType.DXA }, columnWidths: files.map(() => cw),
    rows: [new TableRow({ cantSplit: true, children: files.map(f => new TableCell({ width: { size: cw, type: WidthType.DXA }, borders: nb, margins: { left: 30, right: 30 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [img(f, w)], spacing: { after: 0 } })] })) })],
  }), caption(cap)];
}

// ================================================================ CONTENT
const C = [];
const add = (...xs) => xs.flat().forEach(x => C.push(x));

add(
  new Paragraph({ children: [new TextRun({ text: 'SimDrive – HCI Project 3 Report', bold: true, size: 32 })], spacing: { before: 0, after: 120 } }),
  new Paragraph({ children: [new TextRun({ text: 'BLG 551E Human Computer Interfaces — Group Project Part 3', bold: true })], spacing: { after: 200 } }),
  table(['Field', 'Value'], [
    ['Project title', 'SimDrive: a simulation mode for your own car'],
    ['Group name', 'Garage Drivers'],
    ['Members', 'Emre Saraç - 504261538\nFurkan Bilal Yeşil - 504261567'],
    ['Instructor', 'Dr. Gökhan İnce'],
    ['Prototype', 'Runs in a web browser. Open prototype/index.html (see Appendix A)'],
    ['Code online', 'https://github.com/itu-itis22-yesilf21/SimDrive-HCI-Project3'],
    ['Try it online', 'https://itu-itis22-yesilf21.github.io/SimDrive-HCI-Project3/prototype/'],
  ], [2400, 6960]),
  new Paragraph({ children: [new TextRun({ text: 'Table of contents', bold: true })], spacing: { before: 280, after: 80 } }),
  new TableOfContents('Table of contents', { hyperlink: true, headingStyleRange: '1-2' }),
  new Paragraph({ children: [new PageBreak()] }),
);

// ---------------------------------------------------------------- 1
add(
  H1('1. Introduction'),
  P('SimDrive turns a parked car into a driving simulator. The windshield shows a virtual road, and the driver practises with the car’s own wheel, pedals and indicators. A phone app is used for things that need typing or reading: saved routes, invites and settings. An instructor can join a lesson from their own phone.'),
  P('In Project 1 we found our users and requirements and tested a paper prototype. In Project 2 we built a working prototype in the browser and tested it with four people (two in the pilot, two in the actual test). Both participants in the actual test finished all four tasks, and the mean SUS score was 75.0, above the average of 68. The test also found five usability issues, and our KLM analysis showed that the safety goal R1.3 (leave simulation mode in under 3 seconds) could not be met by anyone with the design as it was.'),
  P('In Project 3 we did three things:'),
  B('**Redesign.** We fixed the four issues with severity 2 or 3, made leaving fast enough to meet R1.3, and made a small change for the fifth issue (Section 2 explains why).'),
  B('**More functions for the demonstration.** Parts that only said "under development" in Project 2 now work: practising one spot again, comfort settings, and Draw, Talk and Restart from this spot on the instructor’s phone (Section 4).'),
  B('**This report.** It explains the redesign, documents every change with screenshots and ends with a discussion of the design as a whole (Section 5).'),
  P('Table 1 is a short overview of the changes.'),
  tcap('Table 1. Overview of the changes since Project 2'),
  table(['What', 'Why', 'Section'], [
    ['Exit coach while the brake is held in a drive, "Exit sim" in the pause menu, faster exit (1.5 s hold, real mode after 0.5 s)', 'Issue 1 (severity 3) and R1.3', '3.1'],
    ['The right indicator confirms the choice on the conditions screen', 'Issue 2 (severity 2)', '3.2'],
    ['"Watch in car" on the phone’s Last drive', 'Issue 3 (severity 2)', '3.3'],
    ['Lesson screen starts with the phone step; the brake opens the invite on the phone', 'Issue 4 (severity 2)', '3.4'],
    ['Soft "Ease off a little" cue between 51 and 53 km/h', 'Issue 5 (severity 1)', '3.5'],
    ['Practise this spot, comfort settings, instructor’s Draw, Talk and Restart from this spot, deleting drives', 'Compelling demonstration (R4.2, R5.2, R6.3, R6.4, R8, R5.3)', '4'],
  ], [5160, 2900, 1300]),
);

// ---------------------------------------------------------------- 2
add(
  H1('2. Redesign rationale'),
  H2('2.1 What the usability test told us'),
  P('Table 2 repeats the five issues from the Project 2 test (Table 9 of that report), with the evidence for each one. We also add the KLM result about leaving, because it is a design problem in its own right: even an expert who makes no mistakes waited 3.0 s (a 2 s hold plus 1 s until real mode), so R1.3 could not be met.'),
  tcap('Table 2. Problems found in Project 2'),
  table(['#', 'Problem', 'Task', 'People', 'Sev.', 'Other evidence'], [
    ['1', 'Holding the brake during a drive does nothing and says nothing, so people do not know how to leave', 'T1', 'U3, and U2 in the pilot', '3', 'Q2 "Leaving was easy": U3 gave 2. U3 held the brake for about 8 s'],
    ['2', 'The right indicator moves to the next dial without saving the choice', 'T2', 'U4', '2', 'U4 went back three times. U4 named the three small dials as the most confusing part'],
    ['3', 'Last drive on the phone lists the mistakes but cannot play them; the note is easy to miss', 'T3', 'U3, and U1 in the pilot', '2', 'U3 tapped the mistakes for about 15 s: "Can I watch it here?"'],
    ['4', 'People look for the invite on the windshield, not on the phone', 'T4', 'U4', '2', 'Q7 "Inviting was easy": U4 gave 2. U4 sent the invite after 38.9 s (target 30 s)'],
    ['5', '"Too fast" comes at 54 km/h, which feels harsh', 'T1', 'U3', '1', '"56 is almost 50, that is not really a mistake."'],
    ['K', 'Leaving needs 3.0 s of waiting, so R1.3 (under 3 s) cannot be met', 'T1', 'everyone (KLM)', '–', 'U3 needed 3.1 s, U4 2.9 s'],
  ], [400, 3000, 600, 1300, 560, 3500]),

  H2('2.2 How we decided what to fix'),
  P('The brief asks us to pick the solutions that give users the greatest improvement and that are feasible. We rated every problem on both:'),
  B('**Benefit for users.** We looked at the severity, how many of the four people had the problem, and how important the requirement behind it is in Project 1. Safety (R1) comes first, because SimDrive runs in a real car.'),
  B('**Feasibility.** We estimated the work in the prototype (small: under a day; medium: one or two days) and the risk of breaking something that already worked, for example the four tasks or the test panel.'),
  tcap('Table 3. Benefit and feasibility of each fix'),
  table(['#', 'Requirement (importance)', 'Benefit', 'Effort', 'Decision'], [
    ['1', 'R1.3 leave right away (Critical)', 'High: safety task, 2 of 4 people, lowest satisfaction score', 'Medium', 'Fix first'],
    ['K', 'R1.3 leave in under 3 s (Critical)', 'High: affects every user, every session', 'Small', 'Fix, together with 1'],
    ['3', 'R4.2 review and replay (High)', 'Medium: 2 of 4 people, slows T3', 'Small to medium', 'Fix'],
    ['4', 'R6.1 invite (High)', 'Medium: slowest task, missed the 30 s target', 'Small', 'Fix'],
    ['2', 'R3.2 conditions (High)', 'Medium: 1 person, but leads to a wrong drive', 'Small', 'Fix'],
    ['5', 'R4.1 warnings while driving (High)', 'Low: severity 1, a matter of feeling', 'Small for a cue; the threshold needs an instructor', 'Partly: soft cue only'],
  ], [450, 2500, 3100, 1550, 1760]),

  H2('2.3 Why we fixed these issues'),
  P('**Issue 1 and the exit time.** This was the only severity 3 issue, and it is about the most important requirement we have. If a driver cannot find how to leave, they may open the door or switch the car off, which is what W3 also said in the Project 1 walkthrough. The same problem came back in two of four sessions, and the only low satisfaction score besides inviting was about leaving. The KLM result showed that even after people learn the way out, the design itself is too slow for R1.3. So we treated both as one problem: "leaving must be easy to find and fast".'),
  P('**Issues 3 and 4.** Both come from the split between the car and the phone, which is a core idea of SimDrive (Project 1, Section 3.4). In both cases people tried the "wrong" device first. If we do not fix this, the split that should make SimDrive easier makes it harder. The fixes are small, because the screens already exist.'),
  P('**Issue 2.** Only one person had it, but it breaks the consistency of the dials: on every other screen a forward input means "yes, this one". The result is a drive with the wrong settings, which the user only notices after it starts. The fix is a few lines of code.'),

  H2('2.4 Why not other issues and ideas'),
  P('**Issue 5, the speed threshold.** The participant wanted the "Too fast" mistake to start later. Whether 54 km/h in a 50 zone is a mistake is a question about teaching driving, not about the interface, and we did not want to teach learners that a little speeding is fine. In Project 2 we wrote that we would ask an instructor first, and we have not done that yet. So we kept the rule and only changed how it feels: a soft cue now warns before the mistake counts (Section 3.5).'),
  P('**Letting the brake leave while driving.** This is what U3 expected. We did not do it, because drivers hold the brake at every red light and in traffic, so a hold would end drives by accident. This is the same reason we gave in Project 1 (Section 3.6).'),
  P('**Functions nobody needed in the tasks.** Racing (R7) is a Could requirement for our lowest priority user group, and other products already do it well (Project 1, Section 2.4). "Practice a move" (R3.1) needs a separate scene for each move. Adding a new route needs a map editor. Real two-way voice needs networking. None of these change what the user sees in a way we could test, and the brief says that complexity that is independent of the interface does not count. They still show the "under development" message, so the user knows the choice worked.'),
  P('**Problems from the test setup.** Using a keyboard instead of a real wheel and pedals, and a laptop screen instead of a windshield, made times longer. We cannot fix this in a browser prototype; Section 5.3 discusses it.'),

  H2('2.5 Why our redesign is the best way to address the issues'),
  P('For each issue we compared a few solutions. Table 4 shows the options and why we chose the one we did. We used the same design rules as in Project 2: Shneiderman’s eight golden rules from the course slides, and two of Nielsen’s heuristics, "recognition rather than recall" and "help users recognise and recover from errors".'),
  tcap('Table 4. Options we compared'),
  table(['#', 'Options', 'Chosen', 'Why'], [
    ['1', 'a) Brake hold also leaves while driving\nb) A message when the brake is held (Project 2 proposal)\nc) b, plus "Exit sim" in the pause menu, glowing controls and a shorter exit', 'c', 'a) is not safe (rule 5, prevent errors). b) only helps after people already tried the wrong thing. c) also gives a way out you can see on a menu (recognition, not recall). The coach appears only after standing still with the brake held for 1.5 s, and only once per drive, so it does not get in the way at every red light.'],
    ['K', 'a) Shorter hold only\nb) Real mode as soon as the hold ends\nc) Shorter hold (1.5 s) and real mode after 0.5 s', 'c', 'The hold protects against leaving by accident; 1.5 s is still twice as long as the 0.7 s that counts as a short press. The 0.5 s fade is still long enough to see the change from the virtual road to the garage (rule 4, closure).'],
    ['2', 'a) Remove "next dial" from the right indicator\nb) Keep the skip and show a warning\nc) The right indicator confirms, like the brake', 'c', 'a) takes away a shortcut that experts use. b) still lets people make the mistake. c) means both "forward" inputs do the same thing on every dial (rule 1, consistency). The dial that was just set turns green, and the summary line changes (rule 3, feedback).'],
    ['3', 'a) A bigger note (Project 2 proposal)\nb) Play replays on the phone\nc) A clear note, plus "Watch in car" on every mistake', 'c', 'b) loses what makes the replay useful: the first-person view with the tip drawn on the road. c) does what U3 wanted (watch it now) and keeps one place for replays. The phone never switches the car into simulation mode by itself; if the car is in real mode, the replay waits until the driver starts simulation mode.'],
    ['4', 'a) Steps with a phone icon (Project 2 proposal)\nb) Invite people from a dial on the windshield\nc) a, plus: the brake on the lesson screen opens the invite on the phone', 'c', 'b) breaks the model "choosing people and typing happen on the phone" from Project 1, and a long contact list does not fit on a dial. c) turns what U4 tried (pressing the brake) into a step forward instead of a dead end (rule 6, recovery). The driver still picks who is invited, which keeps them in control (rule 7).'],
    ['5', 'a) Count speeding above 55 km/h\nb) A soft cue before it counts', 'b', 'See Section 2.4. b) makes the warning feel fair without changing the driving rule.'],
  ], [450, 3200, 750, 4960]),
);

// ---------------------------------------------------------------- 3
add(
  H1('3. Changes since Phase Two'),
  P('This section shows every change, with a screenshot of Project 2 (before) and of Project 3 (after) where that helps. All screenshots come from the prototype itself.'),

  H2('3.1 Leaving simulation mode during a drive (issue 1 and R1.3)'),
  P('**Before.** While driving, the only ways out were the red EXIT SIM button on the touchscreen, or pausing with the hazard button and then holding the brake. The help bar said so, but nothing happened when people held the brake while driving (Figure 1, left).'),
  P('**After.** Three things changed.'),
  N('**Exit coach.** When the car stands still in a drive and the brake is held for 1.5 s, a card appears on the right side of the windshield: "Want to leave simulation mode? Press the hazard button to pause, then hold the brake, or hold the red EXIT SIM button." At the same time the hazard button and EXIT SIM glow on the dashboard, so the driver can see where they are. A last line says why the brake alone does not leave. The card shows only once per drive. The next time, only the exit hint in the help bar glows. The card stays at the side, so the road ahead stays visible.', 'num1'),
  N('**Exit sim in the pause menu.** The pause menu now has five options: Resume, Restart, Comfort, End drive and **Exit sim** (Figure 2, right). The way out is now something you can see and choose, not only a gesture you have to remember.', 'num1'),
  N('**Faster exit.** The hold is now 1.5 s instead of 2 s, and the car is back in real mode 0.5 s after the hold instead of 1 s. The EXIT button and the help bar say "1.5 s". The yellow "Real mode. The car can move." screen still appears (Figure 3).', 'num1'),
  ...figRow(['before_ws_s5.jpg', 'ws_coach.jpg'], 'Figure 1. Left: Project 2, nothing tells the driver how to leave. Right: Project 3, the exit coach after holding the brake while standing still'),
  ...fig('full_coach.jpg', 'Figure 2. The whole screen with the exit coach. The hazard button and the EXIT SIM button glow on the dashboard', 560),
  ...figRow(['before_ws_s6.jpg', 'ws_s6v3.jpg'], 'Figure 3. Pause menu. Left: Project 2, four options. Right: Project 3, with Exit sim'),
  P('**Effect on R1.3.** With the same KLM operators as in Project 2, leaving from a menu is now 0.28 s (press the brake) + 1.5 s (hold) + 0.5 s (until real mode) = 2.3 s, so an expert meets the 3 s goal. The prototype’s own timer measures 2.0 s from pressing the EXIT button to real mode. The expert time for the whole of T1 goes from 18.5 s to 17.5 s. We have not measured new participants (Section 5.3).'),
  tcap('Table 5. Leaving simulation mode, Project 2 and Project 3'),
  table(['', 'Project 2', 'Project 3'], [
    ['Hold (brake on a menu, or EXIT)', '2.0 s', '1.5 s'],
    ['Until the car is in real mode', '1.0 s', '0.5 s'],
    ['Expert time to leave (KLM)', '3.3 s', '2.3 s'],
    ['Meets R1.3 (under 3 s)', 'No', 'Yes'],
    ['Brake held while driving', 'Nothing happens', 'Exit coach once, then the help bar glows'],
    ['Ways out of a drive', 'EXIT button; pause, then hold the brake', 'EXIT button; pause, then Exit sim or hold the brake'],
  ], [3600, 2600, 3160], { keep: true }),

  H2('3.2 The conditions screen (issue 2)'),
  P('**Before.** On S4 the brake confirmed the option under the needle, but the right indicator jumped to the next dial and kept the old value. U4 aimed at Night, pressed the right indicator, and the drive was still set to Noon.'),
  P('**After.** The right indicator now does the same as the brake: it saves the option under the needle and moves on. The dial that was just saved gets a green frame and its value glows, and the summary line at the top changes at once (Figure 4, right). On the last step the right indicator says "Press the brake to start the drive", so only the brake starts a drive. The help bar now says "Brake or right indicator: confirm" instead of "Right indicator: next dial". The left indicator still goes back one dial.'),
  ...figRow(['before_ws_s4.jpg', 'ws_s4v3.jpg'], 'Figure 4. S4 Conditions. Left: Project 2. Right: Project 3, Rain was just confirmed with the right indicator, so the weather dial is green'),

  H2('3.3 Replays and the phone (issue 3)'),
  P('**Before.** Last drive on the phone listed the four mistakes. A small yellow note at the bottom said that replays play in the car. U3 tapped the mistakes for about 15 s, because they looked like they could be opened.'),
  P('**After.** The first thing on the screen is now a blue card: "Replays play on the windshield. Tap Watch in car and look up." Each mistake has a **Watch in car** button (Figure 5, middle). What happens next depends on the car:'),
  B('**The car is in simulation mode and not driving:** the replay of that mistake opens on the windshield, and the phone says "Playing on the windshield now. Look up." (Figure 6).'),
  B('**The car is in real mode:** the phone says "Turn on simulation mode in the car. This replay opens first." (Figure 5, right). As soon as the driver starts simulation mode, that replay opens.'),
  B('**The driver is driving:** the phone asks them to pause or finish the drive first. Nothing appears on the road.'),
  P('So the mistakes on the phone now do what people expected when they tapped them, while the replay stays in the one place where it is big enough to be useful.'),
  ...figRow(['before_ph_p5.jpg', 'ph_p5v3.jpg', 'ph_p5real.jpg'], 'Figure 5. Last drive on the phone. Left: Project 2. Middle: Project 3. Right: after tapping Watch in car while the car is in real mode', 196),
  ...fig('full_p5sent.jpg', 'Figure 6. Watch in car while the car is in simulation mode: the replay of the worst mistake opens on the windshield', 560),

  H2('3.4 Inviting the instructor (issue 4)'),
  P('**Before.** The lesson screen listed three steps as plain text, and the first one, "Open the SimDrive app on your phone", looked the same as the others. Pressing the brake before anyone had joined only showed "Nobody has joined yet." U4 pressed the brake twice before reading it.'),
  P('**After.** The lesson screen now shows three steps that each say where they happen: **On your phone**, **Wait** and **In the car** (Figure 7, right). The step to do now is highlighted; the phone step is purple with a phone icon, so it looks different from the car steps. Steps that are done get a green tick. Two more changes:'),
  B('**The brake opens the invite.** If the driver presses the brake before inviting anyone, the car opens the invite screen on the phone, the phone glows, and the windshield says "We opened the invite on your phone. Pick your instructor there and tap Send invite." The phone screen also says that the car opened it (Figure 8).'),
  B('**A hint on the phone.** While the lesson screen is open, the Invite someone row on the phone’s home screen is outlined in purple and says "for your lesson".'),
  P('When the invite is sent, the second step becomes active with "Invite sent to Mr. Demir. Waiting for them to join…" (Figure 9), and when he joins, the third step tells the driver to press the brake.'),
  ...figRow(['before_ws_lesson.jpg', 'ws_lessonv3.jpg'], 'Figure 7. The lesson screen. Left: Project 2. Right: Project 3, the phone step comes first and is highlighted'),
  ...fig('full_lessonnudge.jpg', 'Figure 8. After pressing the brake on the lesson screen, the invite opens on the phone', 560),
  ...fig('ws_lessonwait.jpg', 'Figure 9. The invite was sent: the second step is now active', 440),

  H2('3.5 The speed warning (issue 5)'),
  P('**Before.** The speed number turned red above 53 km/h, and after 1.5 s above that it counted as a "Too fast" mistake. Nothing warned the driver before that.'),
  P('**After.** Between 51 and 53 km/h the speed number turns amber and a blue message says "Ease off a little: 52 / 50" (Figure 10). It is not counted as a mistake and does not show up in the review. Above 53 km/h everything works as before. The blue colour is the same one we use for neutral information, so it does not look like an error.'),
  ...figRow(['before_ws_s5day.jpg', 'ws_speedsoft.jpg'], 'Figure 10. Left: Project 2, "Too fast" at 57 km/h. Right: Project 3, the soft cue at 52 km/h, no mistake counted'),

  H2('3.6 Smaller changes'),
  B('The help bar texts were updated to match the new behaviour, for example "To exit: pause, or hold red EXIT 1.5 s" while driving and "Brake: open the invite on your phone" on the lesson screen.'),
  B('"Delete all saved drives" in the phone settings now really deletes the drives (after the confirm sheet). The Last drive screen then says there are no saved drives.'),
  B('The hazard banner says "Practice: brake for the cyclist" when it is part of practising one spot, instead of "Sent by your instructor".'),
  B('The test panel still works as in Project 2, so the four tasks can be tested again in the same way. Its exit timer uses the new exit time.'),
);

// ---------------------------------------------------------------- 4
add(
  H1('4. New functions for the demonstration'),
  P('The brief asks for a prototype that shows what it would be like to use SimDrive if it were fully developed. In Project 2 several choices only showed an "under development" message. We built the ones that complete the main stories of our users: learning from a mistake, practising without feeling sick, and a lesson with an instructor who is not in the car.'),

  H2('4.1 Practise this spot (R4.2, R5.2)'),
  P('In Project 2 the replay showed what went wrong, but the "Practice this spot" choice did nothing. Now it starts a short drive that rebuilds the situation of the mistake. A message on the left says what to do, for example "Practice: Stop before the white line when the light turns red." (Figure 11). The drive ends by itself:'),
  B('as soon as the driver does it right, for example stops at the red light, overtakes with mirror and indicator, or stops for the cyclist;'),
  B('or as soon as they make the same mistake again.'),
  P('A result card then says "Well done. You got it right." or "Not yet. Try once more." with the right tip, and counts the tries ("right 1 of 2 tries"). A small dial on the right offers Try again, Back to mistakes and Home (Figure 12). This closes the loop "make a mistake, see it, practise it", which is what the instructor P5 asked for in Project 1 ("Next week, same thing").'),
  ...fig('ws_spot.jpg', 'Figure 11. Practising the stop line: the light ahead has just turned red', 440),
  ...figRow(['ws_spotok.jpg', 'ws_spotno.jpg'], 'Figure 12. The result of practising a spot. Left: done right. Right: the mistake happened again'),

  H2('4.2 Comfort settings (R8)'),
  P('Project 1 found that some people feel sick when the picture moves but the car does not. The Comfort option in the pause menu now opens a small dial with Normal, Smaller view, Softer picture and Both. The road behind the dial changes as soon as the needle moves, so the driver sees the effect before choosing (Figure 13, left). Smaller view darkens the edges of the windshield, where movement is most likely to cause sickness. Softer picture lowers the contrast and sharpness. The same two switches are in the phone settings, and both places stay in step.'),
  ...figRow(['ws_comfort.jpg', 'ws_comfortdrive.jpg'], 'Figure 13. Comfort settings. Left: choosing Smaller view in the pause menu. Right: driving with both settings on'),

  H2('4.3 The instructor’s phone (R6.3, R6.4)'),
  P('In Project 2 only Pause and Hazard worked on the instructor’s phone. Now all five buttons work (Figure 14):'),
  B('**Draw.** The instructor draws with a finger on the live view. The drawing appears in yellow on the driver’s windshield at the same place, for example a circle around the stop line and an arrow (Figure 15). The driver sees "Mr. Demir: Look at what I am drawing." The drawing fades after a few seconds, so it does not stay in the way.'),
  B('**Talk.** A sheet with short phrases such as "Check your mirror." or "Slow down a little." The phrase appears on the windshield and is read out loud by the browser’s speech voice. In a real product this would be a voice call; the quick phrases are useful even then, because the instructor can give the same advice with one tap.'),
  B('**Restart from this spot.** Takes the drive back 8 seconds and stops the car there, so the driver can try the same part again. The windshield says "Let’s try that part again. I took you back 8 seconds."'),
  P('During a demonstration we switch to the instructor’s phone with the tab above the phone, so the audience sees both sides of a lesson.'),
  ...figRow(['ph_p3v3.jpg', 'ph_draw.jpg', 'ph_talk.jpg'], 'Figure 14. The instructor’s phone. Left: live lesson. Middle: drawing on the live view. Right: Talk', 196),
  ...fig('full_draw.jpg', 'Figure 15. The instructor’s drawing appears on the driver’s windshield', 560),

  H2('4.4 What the prototype supports now'),
  P('Table 6 updates Table 1 of the Project 2 report. Bold text marks what changed.'),
  tcap('Table 6. What the prototype supports in Project 3'),
  table(['Part', 'Req.', 'How far it works'], [
    ['Start check and safe exit', 'R1', 'Works fully. **Exit coach, Exit sim in the pause menu, 2.3 s exit**'],
    ['Menus with wheel and brake', 'R2.2', 'Works fully. **Right indicator confirms on S4**'],
    ['Driving the virtual car', 'R2.1, R2.3, R4.1', 'Works fully. **Soft speed cue**'],
    ['Saved routes and conditions', 'R3.1, R3.2, R5.1, R5.2', 'Works fully. Adding a new route is under development'],
    ['Practice a move', 'R3.1', 'Menu only. Choosing a move is under development'],
    ['Review and replay', 'R4.2, R5.2', 'Works fully. **Practise this spot works. Watch in car from the phone**'],
    ['Progress', 'R4.3', 'Screen with example data'],
    ['Lesson with an instructor', 'R6.1 to R6.4', 'Invite, join, live view, pause and hazard. **Draw, Talk (quick phrases) and Restart from this spot work. The brake opens the invite.** Real two-way voice is under development'],
    ['Privacy', 'R5.3', 'Switches work. **Deleting drives works**'],
    ['Comfort settings', 'R8', '**Works: pause menu and phone settings**'],
    ['Racing', 'R7', 'Under development'],
    ['Difficulty level', 'R3.3', 'Left out (Low importance)'],
  ], [2700, 1700, 4960]),

  H2('4.5 Plan for the demonstration in class'),
  P('The demonstration follows one learner, Deniz, through a short practice session. It takes about six minutes.'),
  N('Start simulation mode from the touchscreen. Point out the start check and the green "Car is parked" badge.', 'num2'),
  N('My routes, City test route, Night and Rain, using the right indicator on the conditions screen.', 'num2'),
  N('Drive, get a soft speed cue, then stop at a red light and hold the brake: the exit coach appears.', 'num2'),
  N('Pause and show the new pause menu. Turn on Comfort, Smaller view.', 'num2'),
  N('End the drive. Open the worst mistake, watch the replay, then Practise this spot and get it right.', 'num2'),
  N('On the phone, open Last drive and tap Watch in car on another mistake.', 'num2'),
  N('Open Lesson and press the brake: the invite opens on the phone. Invite Mr. Demir and start the lesson.', 'num2'),
  N('Switch to the instructor’s phone: draw on the road, say "Check your mirror", send the cyclist, restart from this spot.', 'num2'),
  N('Leave with Exit sim from the pause menu and show "Real mode. The car can move."', 'num2'),
);

// ---------------------------------------------------------------- 5
add(
  H1('5. Final discussion of the design'),
  H2('5.1 Overall quality'),
  P('We think SimDrive is now a complete and consistent prototype. Every Must requirement and every Should requirement except R6.4 (real voice) works from start to end, and the four tasks we tested in Project 2 work in the same way, so they can be tested again. In Project 2 the design already scored above average for satisfaction (mean SUS 75.0) and both participants in the actual test finished all tasks without help. The redesign fixes every problem with severity 2 or more, and the KLM numbers show that the main safety goal can now be met.'),
  P('The most important limit is that we have **not tested the redesign with users**. The brief for this phase does not ask for a new test, but it means we can only argue that the changes help; we cannot show it. The next step would be the same four tasks with two to four new people, with the test panel we already have.'),

  H2('5.2 What works well'),
  B('**Safety is always visible.** The green "Car is parked" badge, the start check and the yellow "Real mode" screen worked from the start: both participants gave Q1 ("I always knew if the real car could move") a 5. The redesign keeps all of it and adds more ways out.'),
  B('**One way to use every menu.** Turn the wheel to aim, brake to choose, left indicator to go back. After the right indicator fix there is no exception left. The help bar tells new users what to do; experienced users do not need it.'),
  B('**Feedback that teaches.** Mistakes have a sentence, an icon and a level; the replay draws the tip on the road; practising a spot tells you if you got it right. The soft speed cue warns before it judges.'),
  B('**The lesson.** The hazard warning was noticed at once in Project 2 (Q8 mean 4.5, reactions under 1.4 s). With Draw, Talk and Restart from this spot, the instructor can now teach from far away almost like from the passenger seat.'),

  H2('5.3 What needs improvement'),
  B('**Car and phone.** Two of our five issues came from people using the wrong device first. We made the link between them stronger, but the split itself is still something people have to learn. A short first-time tour that shows "this is for the car, this is for the phone" could help.'),
  B('**Real controls and a real windshield.** All times so far come from a keyboard and a laptop screen. The dial needs about half a turn of a real steering wheel, and the projection may be hard to read in daylight. A test in a car, or at least with a gaming wheel and pedals, is needed before we can trust the time goals.'),
  B('**The exit coach in real traffic.** The coach appears once per drive after 1.5 s of holding the brake while standing still. This may still be too often at long red lights, or too late for a stressed user. Only a test can tell.'),
  B('**Motion sickness.** Comfort settings exist now, but we do not know if they are enough, and nobody who gets motion sick took part in our tests (we screened them out for safety).'),
  B('**Practice a move and racing** are still menus only. The speed threshold for "Too fast" still needs an instructor’s view.'),
  B('**Language and accessibility.** The prototype is in English only, and our users are in Turkey. Colours are always paired with words or icons, but we have not checked the contrast of the windshield texts in bright light, and there is no option for larger text.'),

  H2('5.4 Would the system work for the users from Phase One?'),
  tcap('Table 7. The final design and the user profiles from Project 1'),
  table(['Profile (priority)', 'Verdict', 'Why'], [
    ['A Learner driver (Must)', 'Yes', 'Practises the real test route, reviews and practises mistakes, takes lessons from home. Short sentences and positive messages, as the profile asked for. Needs a car and a garage, and the test route data.'],
    ['B New or nervous driver (Must)', 'Yes', 'Can practise alone at night, in rain or in traffic, with comfort settings and a pause that is always one button away. Soft cues and practising one spot fit "difficulty that grows slowly". Practising a single move (like a highway merge) is not built yet.'],
    ['C Driving instructor (Should)', 'Mostly', 'Pause, Hazard, Draw, Talk and Restart from this spot cover the actions the profile listed, each in one or two taps. Missing: notes and lesson plans, more than one student, and real voice.'],
    ['D Parent (Should)', 'Partly', 'The safety signs answer the parent’s main worry ("How do I know the car won’t just drive into the garage wall?"), and they can be invited and can see progress if the learner allows it. There is no view made for parents; they use the instructor’s screens.'],
    ['E Racing fan (Could)', 'Not yet', 'The real controls and the windshield view are what racing fans liked, but racing itself is still under development, as planned for a Could requirement.'],
  ], [2300, 1000, 6060]),
  P('So the design works for the two user groups we said it must support, and mostly for the instructors, who make SimDrive different from other products. Parents and racing fans are served less, which matches the priorities we set in Project 1.'),
);

// ---------------------------------------------------------------- who did what
add(
  H1('Who did what'),
  P('We split the work about equally between the two of us.'),
  table(['Member', 'Prototype (code)', 'Writing'], [
    ['Emre Saraç', 'Exit coach, Exit sim and the faster exit; conditions screen fix; soft speed cue; practise this spot; comfort settings', '2, 3.1, 3.2, 3.5, 4.1, 4.2'],
    ['Furkan Bilal Yeşil', 'Watch in car on the phone; lesson screen and opening the invite from the car; Draw, Talk and Restart from this spot on the instructor’s phone; deleting drives', '1, 3.3, 3.4, 3.6, 4.3 to 4.5, 5'],
    ['Both', 'Testing the prototype; screenshots; README', 'Choosing which issues to fix; comparing the options (Table 4); Appendix A; final editing'],
  ], [2000, 4600, 2760], { keep: true }),
);

// ---------------------------------------------------------------- references
add(
  H1('References'),
  B('Course slides, Week 2: Usability of Interactive Systems (ISO 9241 effectiveness, efficiency and satisfaction).'),
  B('Course slides, Week 3: Guidelines and Principles (eight golden rules of interface design; getting the user’s attention).'),
  B('Course slides: Group Project Part 3 brief.'),
  B('Shneiderman, B., Plaisant, C., Cohen, M., Jacobs, S., Elmqvist, N. and Diakopoulos, N. (2016). Designing the User Interface: Strategies for Effective Human-Computer Interaction, 6th ed. Pearson.'),
  B('Nielsen, J. (1994). 10 usability heuristics for user interface design. Nielsen Norman Group. https://www.nngroup.com/articles/ten-usability-heuristics/'),
  B('Card, S. K., Moran, T. P. and Newell, A. (1980). The keystroke-level model for user performance time with interactive systems. Communications of the ACM, 23(7), 396-410.'),
  B('Garage Drivers (2026). SimDrive: HCI Project 1 Report. BLG 551E.'),
  B('Garage Drivers (2026). SimDrive: HCI Project 2 Report. BLG 551E.'),
);

// ---------------------------------------------------------------- appendix
add(
  H1('Appendix A — Running the prototype'),
  P('The prototype is in the prototype folder that we hand in with this report and on GitHub: https://github.com/itu-itis22-yesilf21/SimDrive-HCI-Project3 (open prototype/index.html after downloading).'),
  P('You can also try it without downloading anything, in Chrome, Edge or Firefox: https://itu-itis22-yesilf21.github.io/SimDrive-HCI-Project3/prototype/. Press F11 for full screen.'),
  N('Open index.html in a browser (we used Chrome). Nothing needs to be installed and it works offline. If the browser blocks local files, run "python -m http.server 8000" in the folder and open http://localhost:8000.', 'num3'),
  N('Make the window full screen. The page scales itself to fit.', 'num3'),
  N('Use the keys in Table 8 and the mouse.', 'num3'),
  N('To play the instructor, click the "Instructor’s phone" tab above the phone during a lesson.', 'num3'),
  N('The test panel from Project 2 opens and closes with the backtick key (`).', 'num3'),
  tcap('Table 8. Keys that stand in for the car controls'),
  table(['Car control', 'Key or mouse'], [
    ['Steering wheel', '← and →, or drag the wheel'],
    ['Brake pedal', 'Space (or ↓)'],
    ['Gas pedal', '↑'],
    ['Left indicator / right indicator', 'Q / E'],
    ['Hazard button', 'H'],
    ['Look in the mirror', 'M'],
    ['Gear lever / handbrake', 'G / B'],
    ['Centre touchscreen and phone', 'Mouse (EXIT SIM: press and hold 1.5 s)'],
  ], [4000, 5360], { keep: true }),
  P('The README file in the same folder lists every change since Project 2 and the names of the screenshot states (for example index.html?shot=coach).'),
);

// ================================================================ DOCUMENT
const doc = new Document({
  creator: 'Garage Drivers',
  title: 'SimDrive – HCI Project 3 Report',
  features: { updateFields: true },
  styles: {
    default: { document: { run: { font: FONT, size: 22 }, paragraph: { spacing: { after: 160, line: 259 } } } },
    paragraphStyles: [
      { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size: 30, bold: true }, paragraph: { spacing: { before: 360, after: 120 }, keepNext: true, outlineLevel: 0 } },
      { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size: 25, bold: true }, paragraph: { spacing: { before: 260, after: 100 }, keepNext: true, outlineLevel: 1 } },
      { id: 'Heading3', name: 'Heading 3', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size: 23, bold: true }, paragraph: { spacing: { before: 220, after: 80 }, keepNext: true, outlineLevel: 2 } },
      { id: 'Heading4', name: 'Heading 4', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size: 22, bold: true }, paragraph: { spacing: { before: 160, after: 60 }, keepNext: true, outlineLevel: 3 } },
    ],
  },
  numbering: {
    config: [
      { reference: 'bullets', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 270 } } } }, { level: 1, format: LevelFormat.BULLET, text: '–', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 1080, hanging: 270 } } } }] },
      ...['num1', 'num2', 'num3'].map(r => ({ reference: r, levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 300 } } } }] })),
    ],
  },
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], size: 18, color: '808080' })] })] }) },
    children: C,
  }],
});

Packer.toBuffer(doc).then(buf => {
  const out = path.join(__dirname, 'SimDrive_HCI_Project3_Report.docx');
  fs.writeFileSync(out, buf);
  console.log('written', out, (buf.length / 1024 / 1024).toFixed(1) + ' MB');
});
