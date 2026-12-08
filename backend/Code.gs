/* =====================================================================
   HỆ THỐNG HỌC TIẾNG ANH THÍCH ỨNG BẰNG AI – MÁY CHỦ (Google Apps Script)
   Phiên bản ael-2.5.3. Script phải tạo từ Google Sheet (Extensions → Apps Script).
   Script properties: TEACHER_KEY (bắt buộc), DIARY_KEY (nếu dùng nhật ký), GEMINI_KEY/MODEL (tùy chọn)
   Mọi việc chấm điểm, xếp Level, chọn bài đều chạy ở máy chủ.
   ===================================================================== */
const VER = 'ael-2.5.4';
const P = PropertiesService.getScriptProperties();
const DAY = 86400000;
const KEYS = ['pre', 'post', 'late'];
const GROUPS = ['TN1', 'TN2', 'DC'];
const MAX_LEVEL = 3; // Level 4–5 đang nâng cấp

/* ---------- Sheets ---------- */
function ss() { const s = SpreadsheetApp.getActive(); if (!s) throw 'Script phải được tạo từ Google Sheet (Extensions → Apps Script)'; return s; }
function sh(n, h) {
  const S = ss(); let s = S.getSheetByName(n);
  if (!s) { s = S.insertSheet(n); s.appendRow(h); }
  else if (s.getLastColumn() < h.length) s.getRange(1, 1, 1, h.length).setValues([h]);
  return s;
}
const EV = () => sh('Events', ['ts', 'id', 'cls', 'grp', 'type', 'item', 'value', 'extra', 'ver']);
const ST = () => sh('Students', ['id', 'cls', 'grp', 'created', 'pinhash', 'salt']);
const IT = () => sh('Items', ['ts', 'id', 'grp', 'item', 'skill', 'level', 'ok', 'mode', 'score', 'ans']);
const BK = () => sh('Bank', ['id', 'batch', 'level', 'skill', 'type', 'data', 'ts']);
const BT = () => sh('Batches', ['batch', 'name', 'kind', 'count', 'active', 'ts', 'code']);
const LES = () => sh('Lessons', ['id', 'batch', 'level', 'title', 'data', 'ts']);
const NT = () => sh('Notes', ['ts', 'id', 'type', 'value', 'by']);
const RC = () => sh('Recs', ['ts', 'id', 'grp', 'level', 'skill', 'score', 'why', 'ver', 'src']);
const WR = () => sh('Writing', ['ts', 'id', 'grp', 'level', 'prompt', 'text', 'words', 'ai']);
const WRT = () => sh('WritingScores', ['ts', 'rater', 'id', 'round', 'task', 'vocab', 'gram', 'coh', 'total', 'note']);
const AL = () => sh('AI_Log', ['ts', 'id', 'grp', 'role', 'model', 'prompt', 'response', 'flag']);
const AIT = () => sh('AITeacher', ['ts', 'id', 'days', 'risk', 'level', 'stats', 'summary', 'src']);
const DR = () => sh('Diary', ['ts', 'no', 'kind', 'date', 'phase', 'author', 'role', 'content', 'method', 'result', 'evidence', 'ref', 'prev', 'hash', 'place']);
const SPK = () => sh('Speaking', ['ts', 'rater', 'id', 'round', 'pron', 'flu', 'vocab', 'task', 'total', 'note']);
const VJ = () => sh('VideoJobs', ['job_id','batch','status','provider_id','status_url','video_url','captions_url','error','created','updated','title']);
const VA = () => sh('VideoAssets', ['asset_id','batch','title','video_url','captions_url','duration','created','active']);
function rows(s) { const n = s.getLastRow(); return n < 2 ? [] : s.getRange(2, 1, n - 1, s.getLastColumn()).getValues(); }
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const T = v => new Date(v).getTime();
const evRow = (s, ty, item, value, extra) => [new Date(), s.id, s.cls, s.grp, ty, item == null ? '' : item, value == null ? '' : value, extra == null ? '' : extra, VER];

/* ---------- Bảo mật ---------- */
const hex = a => a.map(b => (b < 0 ? b + 256 : b).toString(16).padStart(2, '0')).join('');
const sha = t => hex(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, t, Utilities.Charset.UTF_8));
function secret() { let k = P.getProperty('SECRET'); if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); P.setProperty('SECRET', k); } return k; }
const sign = t => hex(Utilities.computeHmacSha256Signature(t, secret())).slice(0, 24);
function mkTok(id) { const b = id + '|' + (Date.now() + 12 * 3600 * 1000); return b + '|' + sign(b); }
function stu(d) {
  const id = String(d.id || '').trim().toUpperCase(), p = String(d.t || '').split('|');
  if (p.length != 3 || p[0] != id || sign(p[0] + '|' + p[1]) != p[2] || +p[1] < Date.now()) throw 'Phiên đăng nhập đã hết hạn, hãy đăng nhập lại';
  const r = rows(ST()).find(r => String(r[0]).toUpperCase() == id);
  if (!r) throw 'Không tìm thấy học sinh';
  return { id: String(r[0]), cls: r[1], grp: r[2] };
}
const chk = d => { const k = P.getProperty('TEACHER_KEY'); if (!k || d.key !== k) throw 'Sai mã giáo viên'; };

/* ---------- Học liệu (đáp án chỉ nằm ở máy chủ) ---------- */
// [kỹ năng, câu hỏi, các lựa chọn, đáp án đúng (chỉ số), văn bản đọc to (nếu là câu nghe)]
const BANK = [
  [ // Level 0 – Khởi động
    ['v', 'Từ nào bắt đầu bằng chữ B?', ['book', 'cat', 'dog', 'egg'], 0],
    ['v', '"Hello" nghĩa là gì?', ['xin chào', 'tạm biệt', 'cảm ơn', 'xin lỗi'], 0],
    ['v', '"five" là số mấy?', ['4', '5', '6', '7'], 1],
    ['v', '"red" là màu gì?', ['xanh', 'đỏ', 'vàng', 'đen'], 1],
    ['g', 'Chọn câu chào đúng:', ['Good morning', 'Good eat', 'Good book', 'Good red'], 0],
    ['g', 'My ___ is Lan. (tên)', ['name', 'nine', 'nice', 'none'], 0],
    ['g', 'Chữ cái đứng sau "C" là:', ['B', 'D', 'E', 'A'], 1],
    ['g', 'Chọn số "ten":', ['8', '9', '10', '11'], 2],
    ['l', 'Listen and choose the word.', ['cat', 'hat', 'cut', 'cap'], 0, 'cat'],
    ['l', 'Listen and choose.', ['three', 'tree', 'free', 'she'], 0, 'three'],
    ['l', 'Listen: which number?', ['seven', 'eleven', 'seventeen', 'seventy'], 0, 'seven'],
    ['l', 'Listen: choose the greeting.', ['Hello', 'Hollow', 'Yellow', 'Follow'], 0, 'Hello']
  ],
  [ // Level 1 – Nhận biết (A1)
    ['v', '"Book" nghĩa là gì?', ['sách', 'bút', 'bàn', 'ghế'], 0],
    ['v', 'Choose the animal.', ['dog', 'desk', 'door', 'dish'], 0],
    ['v', 'The opposite of "big" is ___.', ['small', 'tall', 'long', 'new'], 0],
    ['v', '"Mẹ" trong tiếng Anh là ___.', ['mother', 'brother', 'teacher', 'friend'], 0],
    ['g', 'I ___ a student.', ['am', 'is', 'are', 'be'], 0],
    ['g', 'This is ___ pen.', ['a', 'an', 'two', 'many'], 0],
    ['g', 'She ___ my sister.', ['is', 'am', 'are', 'be'], 0],
    ['g', '___ is your name?', ['What', 'Where', 'When', 'Who'], 0],
    ['l', 'Listen: what color?', ['red', 'blue', 'green', 'black'], 1, 'The sky is blue.'],
    ['l', 'Listen: how old is Nam?', ['ten', 'twelve', 'fifteen', 'seventeen'], 1, 'Nam is twelve years old.'],
    ['l', 'Listen: what is it?', ['a pen', 'a book', 'a bag', 'a desk'], 2, 'It is a bag.'],
    ['l', 'Listen: where is she from?', ['Vietnam', 'China', 'Japan', 'Korea'], 0, 'She is from Vietnam.']
  ],
  [ // Level 2 – Nghe hiểu (A1+–A2)
    ['v', 'Where do you buy food?', ['market', 'library', 'airport', 'stadium'], 0],
    ['v', 'A person who treats sick people is a ___.', ['doctor', 'farmer', 'driver', 'singer'], 0],
    ['v', 'Choose the weather word.', ['rainy', 'hungry', 'angry', 'happy'], 0],
    ['v', 'Which one is a fruit?', ['banana', 'bread', 'rice', 'milk'], 0],
    ['g', 'My father ___ coffee every morning.', ['drink', 'drinks', 'drinking', 'drank'], 1],
    ['g', '___ you like tea?', ['Do', 'Does', 'Are', 'Is'], 0],
    ['g', 'My brother ___ play chess.', ["don't", "doesn't", "isn't", 'not'], 1],
    ['g', 'There ___ two books on the table.', ['is', 'am', 'are', 'be'], 2],
    ['l', 'Listen: when does he get up?', ['at 6', 'at 7', 'at 8', 'at 9'], 1, 'He gets up at seven every morning.'],
    ['l', 'Listen: where is the cat?', ['on the table', 'under the bed', 'in the box', 'behind the door'], 2, 'The cat is in the box.'],
    ['l', 'Listen: which drink does she want?', ['tea', 'milk', 'orange juice', 'water'], 2, 'She likes orange juice.'],
    ['l', 'Listen: who is cooking?', ['mother', 'father', 'brother', 'sister'], 0, 'My mother is cooking dinner.']
  ],
  [ // Level 3 – Giao tiếp ngắn (A2)
    ['v', '"How much is it?" hỏi về điều gì?', ['giá tiền', 'thời gian', 'nơi chốn', 'tuổi'], 0],
    ['v', 'I want to ___ a ticket.', ['buy', 'bake', 'bite', 'beat'], 0],
    ['v', 'You go to the ___ to borrow books.', ['library', 'bakery', 'pharmacy', 'garage'], 0],
    ['v', 'The bank is ___ the post office. (bên cạnh)', ['next to', 'because of', 'instead', 'although'], 0],
    ['g', 'We ___ to the zoo last Sunday.', ['go', 'goes', 'went', 'going'], 2],
    ['g', 'What are you ___ now?', ['do', 'does', 'doing', 'done'], 2],
    ['g', 'Where ___ she work?', ['do', 'does', 'is', 'are'], 1],
    ['g', 'She is ___ than her brother.', ['taller', 'tallest', 'more tall', 'tall'], 0],
    ['l', 'Listen: what does she want?', ['a cake', 'a coffee', 'a ticket', 'a book'], 1, 'I would like a cup of coffee, please.'],
    ['l', 'Listen: when is the party?', ['Friday', 'Saturday', 'Sunday', 'Monday'], 1, 'The party is on Saturday evening.'],
    ['l', 'Listen: how much is the shirt?', ['ten dollars', 'fifteen dollars', 'fifty dollars', 'sixty dollars'], 1, 'The shirt is fifteen dollars.'],
    ['l', 'Listen: why was he late?', ['the bus was late', 'he was sick', 'he forgot', 'he slept'], 0, 'Sorry I am late. My bus was late.']
  ]
];
// 3 đề kiểm tra cùng cấu trúc (3 từ vựng, 4 ngữ pháp, 3 nghe). Đề đang chờ thẩm định độ tương đương.
const QZ = {
  pre: [
    ['v', '"Library" nghĩa là gì?', ['thư viện', 'nhà hàng', 'bệnh viện', 'sân bay'], 0],
    ['v', 'A person who teaches students is a ___.', ['teacher', 'doctor', 'farmer', 'driver'], 0],
    ['v', 'The first meal of the day is ___.', ['breakfast', 'lunch', 'dinner', 'supper'], 0],
    ['g', 'She ___ to school by bike.', ['go', 'goes', 'going', 'gone'], 1],
    ['g', 'I ___ a film yesterday.', ['watch', 'watches', 'watched', 'watching'], 2],
    ['g', 'There is ___ umbrella.', ['a', 'an', 'the', 'some'], 1],
    ['g', '___ do you live?', ['Where', 'Who', 'Whose', 'Which'], 0],
    ['l', 'Listen: what time does the class start?', ['7:00', '7:30', '8:00', '8:30'], 1, 'The class starts at seven thirty.'],
    ['l', 'Listen: what does he like?', ['football', 'music', 'reading', 'swimming'], 0, 'He likes playing football.'],
    ['l', 'Listen: where are they going?', ['the park', 'the market', 'the cinema', 'the library'], 2, 'We are going to the cinema.'],
    ['r', 'Read the passage: The school library is open from 8 a.m. to 4 p.m. Students may borrow two books for one week. They must show their student card at the desk. The library is closed on Sundays.\nHow many books may a student borrow?', ['One', 'Two', 'Three', 'Four'], 1],
    ['r', 'Read the passage: The school library is open from 8 a.m. to 4 p.m. Students may borrow two books for one week. They must show their student card at the desk. The library is closed on Sundays.\nWhen is the library closed?', ['On Monday', 'On Friday', 'On Saturday', 'On Sunday'], 3]
  ],
  post: [
    ['v', '"Hospital" nghĩa là gì?', ['bệnh viện', 'trường học', 'chợ', 'nhà ga'], 0],
    ['v', 'A person who grows rice is a ___.', ['farmer', 'singer', 'pilot', 'waiter'], 0],
    ['v', 'The meal in the middle of the day is ___.', ['lunch', 'breakfast', 'dinner', 'snack'], 0],
    ['g', 'He ___ like fish.', ["don't", "doesn't", "isn't", 'not'], 1],
    ['g', 'We ___ in Hanoi last year.', ['are', 'was', 'were', 'is'], 2],
    ['g', 'The cat is ___ the box.', ['at', 'in', 'to', 'of'], 1],
    ['g', '___ is your birthday?', ['When', 'Who', 'Whose', 'Which'], 0],
    ['l', 'Listen: what time does the film start?', ['6:00', '6:30', '7:00', '7:30'], 2, 'The film starts at seven o\'clock.'],
    ['l', 'Listen: what does she like?', ['tennis', 'painting', 'cooking', 'dancing'], 2, 'She likes cooking with her mother.'],
    ['l', 'Listen: where are they going?', ['the zoo', 'the station', 'the school', 'the shop'], 0, 'We are going to the zoo.'],
    ['r', 'Read the passage: The science club meets every Wednesday at 3:30 p.m. in Room 12. Members bring a notebook and work in small teams. New students are welcome. Students who want to join should write their names on the list by Friday.\nWhen does the club meet?', ['On Monday', 'On Wednesday', 'On Friday', 'On Saturday'], 1],
    ['r', 'Read the passage: The science club meets every Wednesday at 3:30 p.m. in Room 12. Members bring a notebook and work in small teams. New students are welcome. Students who want to join should write their names on the list by Friday.\nWhat should members bring?', ['A notebook', 'A dictionary', 'A camera', 'A football'], 0]
  ],
  late: [
    ['v', '"Airport" nghĩa là gì?', ['sân bay', 'bến xe', 'bưu điện', 'siêu thị'], 0],
    ['v', 'A person who drives a bus is a ___.', ['driver', 'waiter', 'dentist', 'painter'], 0],
    ['v', 'The last meal of the day is ___.', ['dinner', 'breakfast', 'lunch', 'snack'], 0],
    ['g', 'She ___ her homework last night.', ['do', 'does', 'did', 'doing'], 2],
    ['g', 'My birthday is ___ May.', ['on', 'at', 'in', 'to'], 2],
    ['g', 'They ___ playing football now.', ['is', 'am', 'are', 'be'], 2],
    ['g', '___ do you get up?', ['What time', 'Who', 'Why', 'Whose'], 0],
    ['l', 'Listen: what time does the shop close?', ['8:00', '8:30', '9:00', '9:30'], 2, 'The shop closes at nine o\'clock.'],
    ['l', 'Listen: what does he like?', ['chess', 'badminton', 'swimming', 'running'], 1, 'He likes playing badminton.'],
    ['l', 'Listen: where are they going?', ['the bank', 'the museum', 'the beach', 'the hospital'], 2, 'We are going to the beach.'],
    ['r', 'Read the passage: Class 10 will visit the city museum on Saturday. The bus leaves from the school gate at 8:15 a.m. Students should bring lunch and a bottle of water. The group will return to school at about 4 p.m. Please tell the teacher if you cannot come.\nWhere will the bus leave from?', ['The museum', 'The school gate', 'The city park', 'The bus station'], 1],
    ['r', 'Read the passage: Class 10 will visit the city museum on Saturday. The bus leaves from the school gate at 8:15 a.m. Students should bring lunch and a bottle of water. The group will return to school at about 4 p.m. Please tell the teacher if you cannot come.\nWhat should students bring?', ['A notebook and a pen', 'A camera only', 'Lunch and water', 'A school uniform'], 2]
  ]
};
// Nghe chép và đọc theo mẫu (có sẵn trong hệ thống; bài tải lên từ Word/PDF được thêm vào cùng kho)
const DICT = [
  ['book', 'hello', 'five'],
  ['I am ten years old.', 'This is my brother.', 'He likes dogs.'],
  ['They play football on Sunday.', 'We have lunch at noon.', 'Her bag is under the chair.'],
  ['Can you tell me the way to the station?', 'I went to the market yesterday.', 'How much is this jacket?']
];
const SPEAK = [
  ['Hello.', 'My name is Lan.', 'I am fine, thank you.', 'Good morning.'],
  ['I am a student.', 'This is my family.', 'I like dogs and cats.', 'What is your name?'],
  ['I get up at six every day.', 'There are two books on the table.', 'My favorite fruit is banana.', 'Do you like tea?'],
  ['I would like a cup of coffee, please.', 'Excuse me, where is the library?', 'Last Sunday I went to the zoo with my family.', 'How much is this shirt?']
];
// Chỉ mục id → câu hỏi
const READ = [
  [['Mai has a cat. The cat is white. It likes milk.', 'What colour is the cat?', ['Black', 'White', 'Brown', 'Grey'], 1], ['Tom is at school. He has a red bag. His book is in the bag.', "Where is Tom's book?", ['In the bag', 'On the desk', 'At home', 'In the car'], 0]],
  [['Lan gets up at six. She has breakfast and walks to school. School starts at seven.', 'How does Lan go to school?', ['By bus', 'By bike', 'On foot', 'By car'], 2], ['On Sundays, my family visits my grandparents. We have lunch together and play cards in the afternoon.', 'What do they do in the afternoon?', ['Cook lunch', 'Play cards', 'Go shopping', 'Watch TV'], 1]],
  [['Last weekend, Nam went to Da Lat with his class. The weather was cold, so they wore jackets. They visited a flower garden and bought some strawberries.', 'Why did they wear jackets?', ['It rained', 'The weather was cold', 'They were tired', 'It was windy'], 1], ['The school library opens from 7 a.m. to 5 p.m. on weekdays. Students can borrow up to three books for two weeks. They must return books on time or pay a small fine.', 'How many books can students borrow?', ['One', 'Two', 'Three', 'Five'], 2]],
  [['Many students feel nervous when they speak English in class. Teachers say that practising a little every day is better than studying for many hours once a week. Short daily practice helps students remember new words and feel more confident.', 'What do teachers recommend?', ['Study many hours once a week', 'Practise a little every day', 'Avoid speaking in class', 'Learn only new words'], 1], ['Linh wanted to join the school English club, but she was afraid of making mistakes. Her friend told her that everyone makes mistakes when learning. Linh decided to try, and now she enjoys the club.', 'Why did Linh decide to join?', ['Her friend told her mistakes are normal', 'The teacher forced her', 'She wanted a prize', 'She had no other club'], 0]]
];
const WPROMPT = [['Write 2–3 sentences about your pet or an animal you like.', 'Write 2–3 sentences about your best friend.'], ['Write 3–4 sentences about your daily routine.', 'Write 3–4 sentences about your favourite food.'], ['Write 4–5 sentences about what you did last weekend.', 'Write 4–5 sentences about your school.'], ['Write a short paragraph (5–7 sentences) about a goal you want to achieve this year.', 'Write a short paragraph about how you learn English best.']];
const WMIN = [8, 15, 25, 40];
const IDX = {};
READ.forEach((arr, lv) => arr.forEach((x, i) => { const id = 'L' + lv + '-R' + (i + 1); IDX[id] = { id, lv, s: 'r', t: 'mcq', q: x[0] + '\n\n' + x[1], o: x[2], c: x[3] }; }));
BANK.forEach((arr, lv) => arr.forEach((x, i) => { IDX['L' + lv + '-' + (i + 1)] = { id: 'L' + lv + '-' + (i + 1), lv, s: x[0], t: x[4] ? 'lmcq' : 'mcq', q: x[1], o: x[2], c: x[3], a: x[4] }; }));
DICT.forEach((arr, lv) => arr.forEach((x, i) => { const id = 'L' + lv + '-D' + (i + 1); IDX[id] = { id, lv, s: 'l', t: 'dict', a: x }; }));
SPEAK.forEach((arr, lv) => arr.forEach((x, i) => { const id = 'L' + lv + '-S' + (i + 1); IDX[id] = { id, lv, s: 's', t: 'speak', ref: x }; }));
KEYS.forEach(k => QZ[k].forEach((x, i) => { IDX['Q' + k + '-' + (i + 1)] = { id: 'Q' + k + '-' + (i + 1), lv: -1, s: x[0], t: x[4] ? 'lmcq' : 'mcq', q: x[1], o: x[2], c: x[3], a: x[4] }; }));
// Bài tải lên (đọc từ bảng Bank, chỉ các bộ bài đang bật). Mỗi lần gọi máy chủ đọc lại một lần.
let _cm = null;
function custom() {
  if (_cm) return _cm; _cm = {}; const on = {};
  rows(BT()).forEach(r => { if (+r[4] == 1 && r[2] == 'exercise') on[r[0]] = String(r[6] || ''); });
  rows(BK()).forEach(r => { if (!(r[1] in on)) return; let o; try { o = JSON.parse(r[5]); } catch (e) { return; } o.id = r[0]; o.lv = +r[2]; o.s = r[3]; o.t = r[4]; o.code = on[r[1]]; _cm[o.id] = o; });
  return _cm;
}
const getItem = id => IDX[id] || custom()[id];
const shuf = a => { a = a.slice(); for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); const t = a[i]; a[i] = a[j]; a[j] = t; } return a; };
const shufDiff = a => { let b = shuf(a), n = 0; while (a.length > 1 && b.join('\u0001') == a.join('\u0001') && n++ < 8) b = shuf(a); return b; };
function pub(x, rv) { // gửi cho học sinh: không có đáp án
  const b = { i: x.id, t: x.t, s: x.s, rv: rv ? 1 : 0 };
  if (x.t == 'mcq' || x.t == 'lmcq' || x.t == 'video_mcq') { b.q = x.q; b.o = x.o; b.u = x.a || ''; if(x.t=='video_mcq') b.video=x.video; }
  else if (x.t == 'categorize') { b.q=x.q; b.categories=x.categories; b.entries=shuf(x.entries.map(e=>e[0])); }
  else if (x.t == 'error_fix') { b.q=x.q; b.wrong=x.wrong; }
  else if (x.t == 'dialogue_gap') { b.dialogue=x.dialogue; b.q='Hoàn thành lượt lời còn thiếu.'; }
  else if (x.t == 'cloze') { b.parts = x.parts; b.n = x.slots.length; b.bank = shuf(x.slots.map(s => s[0]).concat(x.dis || [])); b.q = x.q || ''; }
  else if (x.t == 'order') { b.bank = shufDiff(x.tokens); b.q = x.tr || ''; }
  else if (x.t == 'match') { b.left = x.pairs.map(p => p[0]); b.bank = shuf(x.pairs.map(p => p[1])); }
  else if (x.t == 'dict') { b.u = x.a; b.q = 'Nghe và chép lại câu bạn nghe được.'; }
  else if (x.t == 'speak') { b.ref = x.ref; b.q = 'Đọc to câu sau.'; }
  return b;
}
const placeItems = () => [0, 1, 2, 3].flatMap(l => ['v', 'g', 'l'].map(s => IDX[Object.keys(IDX).find(k => IDX[k].lv === l && IDX[k].s === s && /mcq/.test(IDX[k].t))]));
const qzItems = k => QZ[k].map((x, i) => IDX['Q' + k + '-' + (i + 1)]);
const qzOpen = () => { try { return Object.assign({ pre: true, post: false, late: false }, JSON.parse(P.getProperty('QZ_OPEN') || '{}')); } catch (e) { return { pre: true, post: false, late: false }; } };

/* ---------- Chuẩn hóa văn bản, chấm điểm theo dạng bài ---------- */
const NUMW = { 0: 'zero', 1: 'one', 2: 'two', 3: 'three', 4: 'four', 5: 'five', 6: 'six', 7: 'seven', 8: 'eight', 9: 'nine', 10: 'ten', 11: 'eleven', 12: 'twelve', 13: 'thirteen', 14: 'fourteen', 15: 'fifteen', 16: 'sixteen', 17: 'seventeen', 18: 'eighteen', 19: 'nineteen', 20: 'twenty' };
const sd = s => String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\u0111/g, 'd').replace(/\u0110/g, 'D').toLowerCase().replace(/\s+/g, ' ').trim();
const toks = s => String(s == null ? '' : s).toLowerCase().replace(/[\u2018\u2019]/g, "'").replace(/[^a-z0-9' ]+/g, ' ').split(/\s+/).filter(Boolean).map(w => NUMW[w] || w);
const nrm = s => toks(s).join(' ');
function lcsFlags(a, b) {
  const n = a.length, m = b.length, t = []; for (let i = 0; i <= n; i++) t.push(new Array(m + 1).fill(0));
  for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) t[i][j] = a[i] == b[j] ? t[i + 1][j + 1] + 1 : Math.max(t[i + 1][j], t[i][j + 1]);
  const f = new Array(n).fill(false); let i = 0, j = 0;
  while (i < n && j < m) { if (a[i] == b[j]) { f[i] = true; i++; j++; } else if (t[i + 1][j] >= t[i][j + 1]) i++; else j++; }
  return f;
}
function wscore(ref, hyp) { // điểm 0–100 theo số từ khớp đúng thứ tự; d = cờ đúng/sai cho từng từ mẫu
  const r = toks(ref), h = toks(hyp); if (!r.length) return { sc: 0, d: [] };
  const f = lcsFlags(r, h), k = f.filter(Boolean).length;
  return { sc: Math.round(k / Math.max(r.length, h.length) * 100), d: r.map((w, i) => ({ w, ok: f[i] })) };
}
function grade(x, a) { // trả về {ok, sc, cor, d, ans}
  const pct = (k, n) => Math.round(k / n * 100);
  if (x.t == 'categorize') { const A=Array.isArray(a)?a:[], hit=x.entries.map((e,i)=>sd(e[1])==sd(A[i])), sc=pct(hit.filter(Boolean).length,x.entries.length); return {ok:sc>=80,sc,cor:x.entries.map(e=>e[1]),ans:A.join(' | ')}; }
  if (x.t == 'error_fix') { const ok=nrm(a)==nrm(x.correct); return {ok,sc:ok?100:wscore(x.correct,a).sc,cor:x.correct,ans:String(a||'')}; }
  if (x.t == 'dialogue_gap') { const ok=x.answer.some(v=>nrm(v)==nrm(a)); return {ok,sc:ok?100:0,cor:x.answer[0],ans:String(a||'')}; }
  if (x.t == 'mcq' || x.t == 'lmcq' || x.t == 'video_mcq') { const c = (a === undefined || a === null || a === '') ? -1 : +a, ok = c === x.c; return { ok, sc: ok ? 100 : 0, cor: x.c, ans: String(c) }; }
  if (x.t == 'cloze') {
    const A = Array.isArray(a) ? a : [], hit = x.slots.map((sl, i) => sl.some(v => nrm(v) == nrm(A[i]))), sc = pct(hit.filter(Boolean).length, x.slots.length);
    return { ok: sc >= 80, sc, cor: x.slots.map(sl => sl[0]), ans: A.join(' | ') };
  }
  if (x.t == 'order') {
    const A = Array.isArray(a) ? a : [], got = nrm(A.join(' ')), ok = x.accept.some(v => nrm(v) == got);
    return { ok, sc: ok ? 100 : wscore(x.main, A.join(' ')).sc, cor: x.main, ans: A.join(' ') };
  }
  if (x.t == 'match') {
    const A = Array.isArray(a) ? a : [], hit = x.pairs.map((p, i) => sd(p[1]) == sd(A[i])), sc = pct(hit.filter(Boolean).length, x.pairs.length);
    return { ok: sc >= 80, sc, cor: x.pairs.map(p => p[1]), ans: A.join(' | ') };
  }
  const ref = x.t == 'speak' ? x.ref : x.a, w = wscore(ref, a); // dict, speak
  return { ok: w.sc >= (x.t == 'speak' ? 70 : 80), sc: w.sc, cor: ref, d: w.d, ans: String(a == null ? '' : a) };
}

/* ---------- Trạng thái học sinh ---------- */
const TZ = () => Session.getScriptTimeZone();
const dstr = t => Utilities.formatDate(new Date(t), TZ(), 'yyyy-MM-dd');
function itemHistory(id) { // item → {ts, ok, box}
  const h = {};
  rows(IT()).forEach(r => {
    if (String(r[1]) != id || String(r[7]).indexOf('quiz') == 0) return;
    const o = h[r[3]] = h[r[3]] || { box: 0, ok: false, ts: 0, first: 0 };
    o.ts = T(r[0]); o.ok = +r[6] == 1; o.box = o.ok ? o.box + 1 : 0; if (o.ok && !o.first) o.first = o.ts;
  });
  return h;
}
function state(id, grp) {
  const ev = rows(EV()).filter(r => String(r[1]) == id), it = rows(IT()).filter(r => String(r[1]) == id);
  let place = null, lv = null, sk = 0, low = 0, reason = '', ses = 0, co = 0, w7 = 0, talk = 0; const quiz = {}, accs = [], days = {}, now = Date.now();
  ev.forEach(r => {
    const ty = r[4], t = T(r[0]);
    if (ty == 'place') place = +r[6];
    if (ty == 'level') { lv = +r[6]; const p = String(r[7]).split(','); sk = +p[0] || 0; low = +p[1] || 0; reason = String(r[5]); }
    if (ty == 'session') { ses++; accs.push(+r[6]); days[dstr(t)] = 1; if (now - t < 7 * DAY) w7++; }
    if (ty == 'coach') { co++; days[dstr(t)] = 1; }
    if (ty == 'quiz') quiz[r[5]] = +r[6];
    if (ty == 'talk') talk += +r[6] || 0;
    if (ty == 'shadow') talk += +r[7] || 0;
  });
  let streakDays = 0; for (let t = now; ; t -= DAY) { if (days[dstr(t)]) streakDays++; else if (t < now - 0.5 * DAY) break; if (streakDays > 400) break; }
  const sk2 = { v: { n: 0, ok: 0 }, g: { n: 0, ok: 0 }, l: { n: 0, ok: 0 } }, vocab = {};
  it.forEach(r => { if (String(r[7]).indexOf('quiz') == 0) return; const s = sk2[r[4]] = sk2[r[4]] || { n: 0, ok: 0 }; s.n++; s.ok += +r[6] == 1 ? 1 : 0; if (r[4] == 'v' && +r[6] == 1) vocab[r[3]] = 1; });
  let weak = null, wv = 2; Object.keys(sk2).forEach(k => { if (sk2[k].n >= 4 && sk2[k].ok / sk2[k].n < wv) { wv = sk2[k].ok / sk2[k].n; weak = k; } });
  const level = grp == 'TN2' ? Math.min(MAX_LEVEL, Math.floor(ses / 2)) : (lv != null ? lv : (place || 0));
  return { place, level, streak: sk, low, reason: grp == 'TN2' ? 'Lộ trình cố định: mỗi 2 buổi luyện lên 1 Level' : reason, sessions: ses, coach: co, quiz, week7: w7, days: streakDays, skills: sk2, vocab: Object.keys(vocab).length, recent: accs.slice(-8), weak, talkMin: Math.round(talk / 6) / 10 };
}

/* ---------- Hồ sơ năng lực theo kỹ năng và đề xuất có giải thích ---------- */
const SKNAME = { l: 'Nghe', s: 'Nói', r: 'Đọc', w: 'Viết', v: 'Từ vựng', g: 'Ngữ pháp' };
const SKR = { l: 1, s: 1, r: 0.8, w: 0.6, g: 0.8, v: 0.8 };      // mức liên quan với mục tiêu giao tiếp (ứng viên, cần hiệu chuẩn)
const W4D = { G: 0.5, R: 0.2, P: 0.1, E: 0.2 };
function weights() { try { const o = JSON.parse(P.getProperty('WEIGHTS') || 'null'); if (o && ['G', 'R', 'P', 'E'].every(k => typeof o[k] == 'number')) return o; } catch (e) { } return W4D; }                   // trọng số khung Score = w1G + w2R + w3P + w4E (ứng viên, cần hiệu chuẩn)
const conf = n => n == 0 ? 'chưa có dữ liệu' : n < 6 ? 'thấp' : n < 12 ? 'trung bình' : 'khá';
function writeScore(id) { // điểm viết do giáo viên chấm (trung bình các lượt chấm gần nhất, thang 100)
  const a = rows(WRT()).filter(r => String(r[2]).toUpperCase() == String(id).toUpperCase()); if (!a.length) return { p: null, n: 0 };
  const last = a.slice(-4); return { p: Math.round(last.reduce((t, r) => t + (+r[8] || 0), 0) / last.length), n: a.length };
}
function profile(id, it) {
  it = it || rows(IT()).filter(r => String(r[1]) == id && String(r[7]).indexOf('quiz') != 0);
  const P2 = {}; ['l', 's', 'r', 'v', 'g'].forEach(k => { const a = it.filter(r => r[4] == k), ok = a.filter(r => +r[6] == 1).length; P2[k] = { p: a.length ? Math.round(ok / a.length * 100) : null, n: a.length, c: conf(a.length) }; });
  const w = writeScore(id); P2.w = { p: w.p, n: w.n, c: w.n ? 'điểm giáo viên chấm' : 'chờ giáo viên chấm' }; return P2;
}
function recommend(id, level, asr) {
  const it = rows(IT()).filter(r => String(r[1]) == id && String(r[7]).indexOf('quiz') != 0), cm = custom(), now = Date.now(), prof = profile(id, it);
  const all = Object.keys(IDX).filter(k => IDX[k].lv >= 0).map(k => IDX[k]).concat(Object.keys(cm).map(k => cm[k])), wr = rows(WR()).filter(r => String(r[1]) == id), list = [];
  Object.keys(SKR).forEach(k => {
    let n, ok, last;
    if (k == 'w') { n = wr.length; last = n ? T(wr[n - 1][0]) : 0; ok = prof.w.p == null ? null : prof.w.p / 100 * n; }
    else { const a = it.filter(r => r[4] == k); n = a.length; ok = a.filter(r => +r[6] == 1).length; last = n ? T(a[n - 1][0]) : 0; }
    const acc = k == 'w' ? (prof.w.p == null ? 0.5 : prof.w.p / 100) : (ok + 1) / (n + 2), G = 1 - acc, R = SKR[k], Pr = k == 'w' ? 1 : all.some(x => x.s == k && x.lv <= level && (k != 's' || (x.t == 'speak' && asr))) ? 1 : 0, E = last ? Math.min(1, (now - last) / (7 * DAY)) : 0.6; // chưa từng luyện: ưu tiên thăm dò nhưng thấp hơn kỹ năng đã đo là yếu
    const W4 = weights(), sc = Math.round((W4.G * G + W4.R * R + W4.P * Pr + W4.E * E) * 1000) / 1000, pct = prof[k].p, days = last ? Math.floor((now - last) / DAY) : null;
    list.push({ skill: k, name: SKNAME[k], score: sc, G: Math.round(G * 100) / 100, R, P: Pr, E: Math.round(E * 100) / 100, n, pct, days, feasible: Pr == 1,
      why: SKNAME[k] + ': ' + (pct == null ? (k == 'w' ? 'chưa có điểm giáo viên chấm' : 'chưa có dữ liệu, cần làm thử') : (k == 'w' ? 'điểm viết ' + pct + '/100' : 'đúng ' + pct + '% trên ' + n + ' câu')) + (days != null ? ', ' + days + ' ngày chưa luyện' : ', chưa luyện') + (Pr ? '' : ', chưa có bài ở Level này') + ' → điểm ưu tiên ' + sc });
  });
  list.sort((a, b) => (b.feasible - a.feasible) || (b.score - a.score));
  const pins = rows(NT()).filter(r => String(r[1]).toUpperCase() == String(id).toUpperCase() && r[2] == 'pin'), pin = pins.length ? String(pins[pins.length - 1][3]) : '';
  let top = list[0];
  if (pin && SKR[pin]) { const f = list.find(x => x.skill == pin); if (f && f.feasible) { top = Object.assign({}, f, { why: 'Giáo viên ghim kỹ năng ' + SKNAME[pin] + '. ' + f.why, pinned: true }); } }
  return { top, list, pin, profile: prof };
}

/* ---------- Chọn bài luyện: ôn lại câu cần ôn + bài mới theo Level ---------- */
const SR = [1, 3, 7, 14, 30]; // ngày
function pickPractice(id, level, o) {
  o = o || {}; const h = itemHistory(id), now = Date.now(), cm = custom(), all = Object.keys(IDX).filter(k => IDX[k].lv >= 0).map(k => IDX[k]).concat(Object.keys(cm).map(k => cm[k]));
  const okMode = x => { if (o.mode == 'listen') return x.s == 'l'; if (o.mode == 'read') return x.s == 'r'; if (o.mode == 'speak') return x.t == 'speak'; return x.t != 'speak' || !!o.asr; };
  const inScope = x => o.code ? x.code == o.code : x.lv <= level;
  const due = [];
  Object.keys(h).forEach(k => {
    const x = getItem(k); if (!x || !okMode(x) || !inScope(x)) return;
    const wait = (h[k].ok ? SR[Math.min(h[k].box - 1, 4)] : 1) * DAY;
    if (now - h[k].ts >= wait) due.push({ x, over: now - h[k].ts - wait });
  });
  due.sort((a, b) => b.over - a.over);
  const rev = due.slice(0, 2).map(d => d.x), used = {}; rev.forEach(x => used[x.id] = 1);
  const rank = x => ({ x, seen: h[x.id] ? h[x.id].ts : 0, r: Math.random() });
  const byOld = (a, b) => a.seen - b.seen || a.r - b.r;
  const want = o.code ? 8 : 5, need = want - rev.length, pool = all.filter(x => !used[x.id] && okMode(x) && (o.code ? x.code == o.code : x.lv == level)).map(rank).sort(byOld).map(p => p.x);
  let fresh;
  if (o.skill && !o.code) { const a = pool.filter(x => x.s == o.skill), b = pool.filter(x => x.s != o.skill), k = Math.min(a.length, Math.ceil(need * 0.6)); fresh = a.slice(0, k).concat(b.slice(0, need - k)); if (fresh.length < need) fresh = fresh.concat(a.slice(k, k + need - fresh.length)); }
  else fresh = pool.slice(0, need);
  if (!o.code && fresh.length < want - rev.length) { // Level hiện tại chưa đủ bài: bổ sung từ các Level thấp hơn
    const have = {}; fresh.forEach(x => have[x.id] = 1);
    all.filter(x => !used[x.id] && !have[x.id] && okMode(x) && x.lv < level).map(rank).sort(byOld).slice(0, want - rev.length - fresh.length).forEach(p => fresh.push(p.x));
  }
  return rev.map(x => pub(x, 1)).concat(fresh.map(x => pub(x, 0)));
}

/* ---------- AI ---------- */
function gem(sys, contents) {
  const key = P.getProperty('GEMINI_KEY'); if (!key) throw 'Chưa cấu hình GEMINI_KEY';
  const model = P.getProperty('MODEL') || 'gemini-2.0-flash';
  const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent?key=' + key, { method: 'post', contentType: 'application/json', muteHttpExceptions: true, payload: JSON.stringify({ systemInstruction: { parts: [{ text: sys }] }, contents }) });
  let j; try { j = JSON.parse(r.getContentText()); } catch (e) { return null; }
  return j.candidates && j.candidates[0] && j.candidates[0].content && j.candidates[0].content.parts[0].text;
}
// Lọc thông tin nhận dạng (email, số điện thoại) trước khi gửi AI và trước khi lưu nhật ký
const clean = t => String(t).replace(/[\w.+-]+@[\w-]+\.[\w.]+/g, '[email]').replace(/\+?\d[\d\s.-]{7,}\d/g, '[số]').slice(0, 300);
const ROLES = { 'a classmate': 1, 'a friendly English teacher': 1 }; // 2 vai; vai du khách, người phỏng vấn đang nâng cấp

/* ---------- Gán nhóm theo lớp nguyên vẹn, cân bằng giữa các lớp ---------- */
function assign(R, cls) {
  const same = R.find(r => String(r[1]).toUpperCase() == cls);
  if (same) return same[2];
  const c = { TN1: 0, TN2: 0, DC: 0 }, seen = {};
  R.forEach(r => { const k = String(r[1]).toUpperCase(); if (!seen[k]) { seen[k] = 1; if (c[r[2]] != null) c[r[2]]++; } });
  const m = Math.min(c.TN1, c.TN2, c.DC), a = GROUPS.filter(k => c[k] == m);
  return a[Math.floor(Math.random() * a.length)];
}

/* ---------- Điểm nói theo rubric (giám khảo nhập) ---------- */
const rub = v => { v = Math.round(+v); if (!(v >= 0 && v <= 5)) throw 'Điểm mỗi tiêu chí từ 0 đến 5'; return v; };

/* ---------- Đọc bài học / bài tập từ văn bản (đã trích từ Word hoặc PDF) ---------- */
const cleanLines = t => String(t == null ? '' : t).replace(/\r/g, '').replace(/[ ​­﻿]/g, ' ').replace(/[“”]/g, '"').replace(/[‘’]/g, "'").replace(/[–—]/g, '-').split('\n').map(l => l.replace(/[ \t]+/g, ' ').trim()).filter(l => !/^\/\//.test(l));
const KV = /^([^:：]{1,24})[:：]\s*(.*)$/;
const FK = { 'cau hoi': 'q', 'video': 'video', 'muc': 'entries', 'tu': 'entries', 'phan loai': 'categories', 'cau sai': 'wrong', 'cau dung': 'correct', 'hoi thoai': 'dialogue', 'cho trong': 'answer', 'doan van': 'text', 'dap an': 'ans', 'dap an khac': 'alt', 'giai thich': 'exp', 'ky nang': 'skill', 'level': 'lv', 'tu gay nhieu': 'dis', 'noi dung nghe': 'audio', 'cau': 'sent', 'dich': 'tr', 'cap ghep': 'pairs', 'cau mau': 'ref' };
const TYPES = [['video trac nghiem', 'video_mcq'], ['phan loai', 'categorize'], ['sua loi', 'error_fix'], ['hoan thanh hoi thoai', 'dialogue_gap'], ['nghe chep', 'dict'], ['nghe', 'lmcq'], ['trac nghiem', 'mcq'], ['dien khuyet', 'cloze'], ['sap xep', 'order'], ['ghep', 'match'], ['doc theo', 'speak'], ['noi', 'speak']];
const typeOf = n => { n = sd(n); const t = TYPES.find(x => n.indexOf(x[0]) >= 0); return t ? t[1] : null; };
const DEFSK = { video_mcq: 'l', categorize: 'v', error_fix: 'g', dialogue_gap: 's', mcq: 'g', lmcq: 'l', cloze: 'r', order: 'g', match: 'v', dict: 'l', speak: 's' };
const SKN = { v: 'v', 'tu vung': 'v', g: 'g', 'ngu phap': 'g', l: 'l', nghe: 'l', s: 's', noi: 's', r: 'r', doc: 'r' };
const nwords = s => String(s).trim().split(/\s+/).filter(Boolean).length;

function fieldsOf(b) {
  const F = {}, opts = []; let k = null;
  b.lines.forEach(l => {
    if (!l) { if (['text','pairs','alt','entries','dialogue'].indexOf(k)>=0) F[k] += '\n'; return; }
    const m = l.match(KV), key = m && FK[sd(m[1])];
    if (key) { k = key; F[k] = m[2]; return; }
    const o = l.match(/^([A-F])[.)]\s*(.+)$/);
    if (o && /mcq/.test(b.type || '')) { opts.push([o[1], o[2]]); k = 'opt'; return; }
    if (k == 'opt') { opts[opts.length - 1][1] += ' ' + l; return; }
    if (k) F[k] = (F[k] ? F[k] + (['text','pairs','alt','entries','dialogue'].indexOf(k)>=0 ? '\n' : ' ') : '') + l;
  });
  F.opts = opts; return F;
}
function buildItem(b, meta) {
  const F = fieldsOf(b), t = b.type, e = m => { throw m; };
  if (!t) e('Loại bài không nhận ra: [' + b.raw + ']. Dùng TRẮC NGHIỆM, NGHE TRẮC NGHIỆM, ĐIỀN KHUYẾT, SẮP XẾP, GHÉP CẶP, NGHE CHÉP hoặc NÓI.');
  const sk = F.skill ? SKN[sd(F.skill)] : DEFSK[t]; if (!sk) e('Kỹ năng "' + F.skill + '" không hợp lệ (dùng: từ vựng, ngữ pháp, nghe, nói, đọc).');
  const lv = F.lv != null && F.lv !== '' ? parseInt(F.lv) : meta.lv; if (lv == null || isNaN(lv)) e('Thiếu LEVEL (ghi "Level: 1" ở đầu tệp hoặc trong từng câu).'); if (lv < 0 || lv > 5) e('LEVEL phải từ 0 đến 5.');
  const it = { t, s: sk, lv, exp: F.exp || '' };
  if (t == 'categorize') {
    it.q = F.q || e('Thiếu Câu hỏi:');
    it.categories = (F.categories || '').split(/[;,|]/).map(x => x.trim()).filter(Boolean);
    it.entries = (F.entries || '').split('\n').map(x => x.trim()).filter(Boolean).map(line => { const a=line.split('|'); if(a.length<2) e('Mỗi mục cần dạng Từ/cụm từ | Nhóm'); return [a[0].trim(),a.slice(1).join('|').trim()]; });
    if(it.categories.length<2 || it.entries.length<3 || it.entries.length>12) e('Cần ít nhất 2 nhóm và 3–12 mục phân loại.');
    if(it.entries.some(x=>it.categories.indexOf(x[1])<0)) e('Nhóm của từng mục phải trùng một tên trong Phân loại:');
  } else if (t == 'error_fix') {
    it.q = F.q || 'Find and correct the mistake.'; it.wrong = F.wrong || e('Thiếu Câu sai:'); it.correct = F.correct || e('Thiếu Câu đúng:');
    if(nwords(it.wrong)>25 || nwords(it.correct)>25) e('Câu sửa lỗi tối đa 25 từ.');
  } else if (t == 'dialogue_gap') {
    it.dialogue = F.dialogue || F.text || e('Thiếu Hội thoại:'); it.answer = (F.answer || '').split('|').map(x=>x.trim()).filter(Boolean);
    if(!it.dialogue.includes('[[') || !it.dialogue.includes(']]')) e('Hội thoại cần chỗ trống dạng [[đáp án]].');
    if(!it.answer.length) { const m=it.dialogue.match(/\[\[(.+?)\]\]/); if(m) it.answer=[m[1].split('|')[0].trim()]; }
    if(!it.answer.length) e('Thiếu Cho trống:');
  } else if (t == 'video_mcq') {
    it.video = F.video || ''; if(!/^https:\/\//i.test(it.video)) e('Video cần URL HTTPS.');
    it.q = F.q || e('Thiếu Câu hỏi:'); if(F.opts.length<2||F.opts.length>6) e('Cần 2–6 lựa chọn A–F.');
    const m=String(F.ans||'').match(/^([A-F])\b/i), c=m?'ABCDEF'.indexOf(m[1].toUpperCase()):-1; if(c<0||c>=F.opts.length)e('Thiếu/sai Đáp án A–F.');
    it.o=F.opts.map(o=>o[1]);it.c=c;
  } else if (t == 'mcq' || t == 'lmcq') {
    if (t == 'lmcq') { if (!F.audio) e('Thiếu "Nội dung nghe:".'); if (nwords(F.audio) > 30) e('Nội dung nghe tối đa 30 từ.'); it.a = F.audio; }
    it.q = F.q || (t == 'lmcq' ? 'Listen and choose.' : e('Thiếu "Câu hỏi:".'));
    if (F.opts.length < 2 || F.opts.length > 6) e('Cần 2 đến 6 lựa chọn dạng "A. ...".');
    F.opts.forEach((o, i) => { if (o[0] != 'ABCDEF'[i]) e('Các lựa chọn phải theo thứ tự A, B, C, D...'); });
    const m = String(F.ans || '').match(/^([A-F])\b/i), c = m ? 'ABCDEF'.indexOf(m[1].toUpperCase()) : -1;
    if (c < 0 || c >= F.opts.length) e('Thiếu hoặc sai "Đáp án:" (một chữ cái A–F có trong các lựa chọn).');
    it.o = F.opts.map(o => o[1]); it.c = c;
  } else if (t == 'cloze') {
    const txt = F.text; if (!txt) e('Thiếu "Đoạn văn:".'); if (txt.length > 1500) e('Đoạn văn tối đa 1500 ký tự.');
    const re = /\[\[(.+?)\]\]/g, slots = [], parts = []; let last = 0, m;
    while ((m = re.exec(txt))) { parts.push(txt.slice(last, m.index).replace(/^\n+|\n+$/g, ' ')); slots.push(m[1].split('|').map(x => x.trim()).filter(Boolean)); last = re.lastIndex; }
    parts.push(txt.slice(last));
    if (!slots.length) e('Đoạn văn cần ít nhất một chỗ trống dạng [[đáp án]].'); if (slots.length > 12) e('Tối đa 12 chỗ trống.'); if (slots.some(s => !s.length)) e('Có chỗ trống [[ ]] bị rỗng.');
    it.parts = parts.map(p => p.replace(/\n{3,}/g, '\n\n')); it.slots = slots; it.dis = F.dis ? F.dis.split(/[,;]/).map(x => x.trim()).filter(Boolean) : [];
  } else if (t == 'order') {
    if (!F.sent) e('Thiếu "Câu:".'); const raw = F.sent.trim().split(/\s+/);
    if (raw.length < 3 || raw.length > 15) e('Câu cần từ 3 đến 15 từ.');
    it.main = F.sent.trim(); it.accept = [it.main].concat((F.alt || '').split(/\n|\|/).map(x => x.trim()).filter(Boolean));
    it.tokens = raw.map((w, i) => i == 0 && !/^I\b/.test(w) && /^[A-Z][a-z]/.test(w) ? w[0].toLowerCase() + w.slice(1) : w); it.tr = F.tr || '';
  } else if (t == 'match') {
    it.pairs = (F.pairs || '').split('\n').map(l => l.trim()).filter(Boolean).map(l => { const i = l.indexOf('='); if (i < 1 || i == l.length - 1) e('Dòng ghép cặp phải có dạng "trái = phải": ' + l); return [l.slice(0, i).trim(), l.slice(i + 1).trim()]; });
    if (it.pairs.length < 2 || it.pairs.length > 8) e('Cần 2 đến 8 cặp ghép.');
    if (new Set(it.pairs.map(p => sd(p[1]))).size != it.pairs.length) e('Vế phải của các cặp không được trùng nhau.');
  } else if (t == 'dict') {
    if (!F.audio) e('Thiếu "Nội dung nghe:".'); if (nwords(F.audio) > 25) e('Câu nghe chép tối đa 25 từ.'); it.a = F.audio.trim();
  } else if (t == 'speak') {
    if (!F.ref) e('Thiếu "Câu mẫu:".'); if (nwords(F.ref) > 25) e('Câu mẫu tối đa 25 từ.'); it.ref = F.ref.trim();
  }
  return it;
}
function parseExercises(text) {
  const L = cleanLines(text), meta = { name: '', code: '', lv: null }, blocks = [], errors = [], warnings = []; let cur = null;
  L.forEach(l => {
    const h = l.match(/^#\s*(\d+)?\s*\[([^\]]+)\]\s*(.*)$/);
    if (h) { cur = { n: h[1] || String(blocks.length + 1), type: typeOf(h[2]), raw: h[2], lines: [] }; if (h[3]) cur.lines.push(h[3]); blocks.push(cur); return; }
    if (cur) { cur.lines.push(l); return; }
    const m = l.match(KV); if (!m) return; const k = sd(m[1]);
    if (k == 'bai tap' || k == 'ten bai') meta.name = m[2].trim(); else if (k == 'level') meta.lv = parseInt(m[2]); else if (k == 'ma bai') meta.code = m[2].replace(/\s+/g, '').slice(0, 20);
  });
  const items = [], counts = {};
  blocks.forEach(b => {
    try { const it = buildItem(b, meta); items.push(it); counts[it.t] = (counts[it.t] || 0) + 1; if (it.lv > MAX_LEVEL) warnings.push('Câu ' + b.n + ': Level ' + it.lv + ' chưa hiển thị cho học sinh (Level 4–5 đang nâng cấp).'); }
    catch (x) { errors.push({ n: b.n, msg: String(x && x.message ? x.message : x) }); }
  });
  if (!blocks.length) errors.push({ n: 0, msg: 'Không tìm thấy câu nào. Mỗi câu bắt đầu bằng một dòng dạng "#1 [TRẮC NGHIỆM]".' });
  return { name: meta.name, code: meta.code, lv: meta.lv, items, counts, errors, warnings };
}
function parseLesson(text) {
  const L = cleanLines(text), meta = { name: '', code: '', lv: null, goal: [] }, S = {}, errors = [], warnings = []; let sec = null, inGoal = false;
  L.forEach(l => {
    const h = l.match(/^\[([^\]]+)\]\s*$/); if (h) { sec = sd(h[1]); S[sec] = S[sec] || []; inGoal = false; return; }
    if (sec) { S[sec].push(l); return; }
    const m = l.match(KV), k = m && sd(m[1]);
    if (k == 'bai hoc' || k == 'ten bai') { meta.name = m[2].trim(); inGoal = false; return; }
    if (k == 'level') { meta.lv = parseInt(m[2]); inGoal = false; return; }
    if (k == 'ma bai') { meta.code = m[2].replace(/\s+/g, '').slice(0, 20); inGoal = false; return; }
    if (k == 'muc tieu') { inGoal = true; if (m[2]) meta.goal.push(m[2]); return; }
    if (inGoal && l) meta.goal.push(l.replace(/^[-•*]\s*/, ''));
  });
  const nz = a => (a || []).filter(Boolean);
  const vocab = nz(S['tu vung']).map(l => { const p = l.split('|'), q = p[0].split('='); if (q.length < 2) { warnings.push('Bỏ qua dòng từ vựng không có dấu "=": ' + l); return null; } return [q[0].trim(), q.slice(1).join('=').trim(), (p[1] || '').trim()]; }).filter(Boolean);
  const dialogue = []; nz(S['hoi thoai']).forEach(l => { const m = l.match(KV); if (m && m[1].length <= 20 && m[2]) dialogue.push([m[1].trim(), m[2].trim()]); else dialogue.push(['', l]); });
  const para = a => nz(a).map(l => /^##\s*/.test(l) ? { h: 1, t: l.replace(/^##\s*/, '') } : { h: 0, t: l.replace(/^[-•*]\s*/, '• ') });
  const speak = nz(S['luyen noi']).map(l => l.replace(/^[-•*]\s*/, '')).filter(x => nwords(x) <= 25).slice(0, 12);
  if (!meta.name) errors.push({ n: 0, msg: 'Thiếu dòng "BÀI HỌC: tên bài".' });
  if (meta.lv == null || isNaN(meta.lv) || meta.lv < 0 || meta.lv > 5) errors.push({ n: 0, msg: 'Thiếu hoặc sai "LEVEL:" (0 đến 5).' });
  else if (meta.lv > MAX_LEVEL) warnings.push('Level ' + meta.lv + ' chưa hiển thị cho học sinh (Level 4–5 đang nâng cấp).');
  const data = { name: meta.name, code: meta.code, lv: meta.lv, goal: meta.goal, vocab: vocab.slice(0, 40), dialogue: dialogue.slice(0, 30), content: para(S['noi dung']).slice(0, 60), grammar: para(S['ngu phap']).slice(0, 40), tips: nz(S['luu y']).slice(0, 15), speak };
  if (!vocab.length && !dialogue.length && !data.content.length && !data.grammar.length) errors.push({ n: 0, msg: 'Bài học trống: cần ít nhất một mục [TỪ VỰNG], [HỘI THOẠI], [NỘI DUNG] hoặc [NGỮ PHÁP].' });
  return { name: meta.name, code: meta.code, lv: meta.lv, data, errors, warnings };
}
const newBatch = () => 'B' + Date.now().toString(36) + Math.floor(Math.random() * 36).toString(36);
function delRows(sheet, col, val) { // xóa các dòng có cột col = val (gom theo đoạn liên tiếp, xóa từ dưới lên)
  const R = rows(sheet), runs = []; R.forEach((r, i) => { if (String(r[col]) == val) { const l = runs[runs.length - 1]; if (l && l[0] + l[1] == i) l[1]++; else runs.push([i, 1]); } });
  for (let k = runs.length - 1; k >= 0; k--) sheet.deleteRows(runs[k][0] + 2, runs[k][1]);
  return runs.reduce((s, r) => s + r[1], 0);
}
function doParse(d, save) {
  const text = String(d.text || '').slice(0, 300000); if (text.replace(/\s/g, '').length < 20) throw 'Tệp không có nội dung văn bản (PDF dạng ảnh quét chưa đọc được).';
  const kind = d.kind == 'lesson' ? 'lesson' : 'exercise', fname = String(d.name || '').replace(/\.[a-z0-9]+$/i, '').slice(0, 60);
  if (kind == 'exercise') {
    const r = parseExercises(text), name = r.name || fname || 'Bộ bài tập', out = { kind, name, code: r.code, level: r.lv, count: r.items.length, counts: r.counts, errors: r.errors, warnings: r.warnings };
    if (!save) return out;
    if (!r.items.length) throw 'Không có câu hợp lệ để nhập. Hãy sửa lỗi theo danh sách rồi tải lại.';
    if (r.items.length > 300) throw 'Tối đa 300 câu mỗi tệp.';
    const l = LockService.getScriptLock(); l.waitLock(10000);
    try {
      const b = newBatch(), now = new Date(), bk = BK(), n0 = bk.getLastRow(), data = r.items.map((it, i) => { const o = Object.assign({}, it); delete o.t; delete o.s; delete o.lv; return ['U' + b + '-' + (i + 1), b, it.lv, it.s, it.t, JSON.stringify(o), now]; });
      bk.getRange(n0 + 1, 1, data.length, 7).setValues(data);
      const bt = BT(); bt.appendRow([b, name, 'exercise', data.length, 1, now, r.code]); out.batch = b; return out;
    } finally { l.releaseLock(); }
  }
  const r = parseLesson(text), out = { kind, name: r.name || fname, code: r.code, level: r.lv, count: 1, counts: { vocab: r.data.vocab.length, dialogue: r.data.dialogue.length, speak: r.data.speak.length }, videoScript: r.data.dialogue.map(x => (x[0] ? x[0] + ': ' : '') + x[1]).join('\n'), errors: r.errors, warnings: r.warnings };
  if (!save) return out;
  if (r.errors.length) throw 'Bài học còn lỗi: ' + r.errors[0].msg;
  const b = newBatch(), now = new Date(); LES().appendRow(['LS' + b, b, r.lv, r.name, JSON.stringify(r.data), now]); BT().appendRow([b, r.name, 'lesson', 1, 1, now, r.code]); out.batch = b; return out;
}
const activeBatches = () => { const o = {}; rows(BT()).forEach(r => { if (+r[4] == 1) o[r[0]] = 1; }); return o; };

const resOut = res => res.map(r => ({ i: r.x.id, ok: r.ok, sc: r.g.sc, c: r.g.cor, d: r.g.d, exp: r.x.exp || '' }));

/* ---------- Điều phối ---------- */
function doGet() { return out({ ok: 1, msg: 'Máy chủ hoạt động', ver: VER, time: new Date() }); }
function doPost(e) {
  try {
    _cm = null; const d = JSON.parse(e.postData.contents);
    if (!Object.prototype.hasOwnProperty.call(H, d.a)) throw 'Hành động không hợp lệ';
    return out(H[d.a](d));
  } catch (x) { return out({ error: String(x && x.message ? x.message : x) }); }
}

/* ---------- Giám sát quá trình tự học: tín hiệu quy tắc + Giáo viên AI ---------- */
const GUARD_KINDS = { paste: 'Dán văn bản vào ô trả lời', drop: 'Kéo thả văn bản vào ô', copy: 'Sao chép nội dung đề', burst: 'Chữ xuất hiện đột ngột', blur: 'Rời khỏi trang khi làm bài' };
const ASK_RE = /(đáp án|dap an|giải (hộ|giúp)|làm (hộ|giúp)|dịch (hộ|giúp|cả|toàn)|viết (hộ|giúp)|\banswers?\b|translate (this|the|all)|write (me )?(an? )?(essay|paragraph|text)|do my homework|correct option)/i;
const AIT_SYS = 'Bạn là Giáo viên AI hỗ trợ giáo viên thật giám sát việc tự học tiếng Anh. Bạn nhận JSON các tín hiệu (không có nội dung bài làm). Viết tối đa 120 từ tiếng Việt gồm: (1) tóm tắt quá trình học; (2) các tín hiệu đáng lưu ý, nói rõ đây chỉ là dấu hiệu, không kết luận gian lận; (3) hai việc giáo viên nên làm (trò chuyện, kiểm tra lại, hướng dẫn dùng AI). Không xếp loại, không cho điểm, không nhắc tên học sinh.';
function signals(days, demo, only) {
  const now = Date.now(), from = now - days * DAY, M = {};
  rows(ST()).forEach(r => { const id = String(r[0]); if (only ? id != only : (!demo && /^DEMO/i.test(id))) return; M[id] = { id, cls: r[1], grp: r[2], items: 0, sessions: 0, fast: 0, coach: 0, ask: 0, guard: {}, gTotal: 0, wfast: 0, writes: 0, last: null, acc: [] }; });
  rows(EV()).forEach(r => {
    const m = M[String(r[1])]; if (!m) return; const t = T(r[0]); if (!m.last || t > m.last) m.last = t; if (t < from) return; const ty = r[4];
    if (ty == 'session') { m.sessions++; m.acc.push(+r[6]); if (+r[7] < 15) m.fast++; }
    else if (ty == 'coach') m.coach++;
    else if (ty == 'aiflag') m.ask++;
    else if (ty == 'guard') { const k = String(r[7]); m.guard[k] = (m.guard[k] || 0) + (+r[6] || 0); m.gTotal += +r[6] || 0; }
    else if (ty == 'wtime') { m.writes++; const w = +r[7], sec = +r[6]; if (w >= 30 && sec > 0 && w / (sec / 60) > 80) m.wfast++; }
  });
  rows(IT()).forEach(r => { const m = M[String(r[1])]; if (m && T(r[0]) >= from) m.items++; });
  return Object.keys(M).map(k => assess(M[k], now, days));
}
function assess(m, now, days) {
  const R = [], g = m.guard, paste = (g.paste || 0) + (g.drop || 0), burst = g.burst || 0, blur = g.blur || 0, copy = g.copy || 0; let risk = 0;
  if (paste) { risk += Math.min(40, paste * 8); R.push({ k: 'paste', t: 'Có ' + paste + ' lần cố dán hoặc kéo thả văn bản vào ô trả lời (hệ thống đã chặn).' }); }
  if (burst) { risk += Math.min(25, burst * 8); R.push({ k: 'burst', t: 'Có ' + burst + ' lần chữ xuất hiện đột ngột trong ô trả lời (có thể do chép từ nơi khác hoặc bộ gõ hỗ trợ).' }); }
  if (m.wfast) { risk += Math.min(20, m.wfast * 10); R.push({ k: 'wfast', t: m.wfast + ' bài viết có tốc độ gõ bất thường (trên 80 từ/phút).' }); }
  if (m.ask) { risk += Math.min(20, m.ask * 5); R.push({ k: 'ask', t: 'Có ' + m.ask + ' lần nhờ AI Coach đưa đáp án hoặc làm hộ bài.' }); }
  if (m.fast) { risk += Math.min(10, m.fast * 5); R.push({ k: 'fast', t: m.fast + ' buổi luyện hoàn thành dưới 15 giây.' }); }
  if (copy) { risk += Math.min(10, copy * 2); R.push({ k: 'copy', t: 'Có ' + copy + ' lần sao chép nội dung đề.' }); }
  if (blur >= 10) { risk += Math.min(10, Math.floor(blur / 5)); R.push({ k: 'blur', t: 'Rời khỏi trang ' + blur + ' lần khi làm bài (có thể do tra cứu hoặc việc khác).' }); }
  if (m.coach >= 30 && m.items < m.coach) { risk += 10; R.push({ k: 'reliance', t: 'Trao đổi với AI Coach (' + m.coach + ' lượt) nhiều hơn số câu tự luyện (' + m.items + ').' }); }
  const lastDays = m.last ? Math.floor((now - m.last) / DAY) : null;
  if (lastDays == null || lastDays >= 5) R.push({ k: 'idle', t: lastDays == null ? 'Chưa có hoạt động học.' : 'Vắng ' + lastDays + ' ngày.', info: 1 });
  risk = Math.min(100, risk);
  const acc = m.acc.length ? Math.round(m.acc.reduce((a, b) => a + b, 0) / m.acc.length) : null;
  return { id: m.id, cls: m.cls, grp: m.grp, risk, level: risk >= 40 ? 'red' : risk >= 15 ? 'yellow' : 'green', reasons: R, stats: { items: m.items, sessions: m.sessions, coach: m.coach, ask: m.ask, fast: m.fast, guard: g, gTotal: m.gTotal, wfast: m.wfast, writes: m.writes, acc, lastDays } };
}
function ruleNarr(a) {
  const s = a.stats, out = ['Trong kỳ xem xét: ' + s.sessions + ' buổi luyện, ' + s.items + ' câu, độ chính xác TB ' + (s.acc == null ? 'chưa có' : s.acc + '%') + ', ' + s.coach + ' lượt AI Coach.'];
  if (a.reasons.filter(x => !x.info).length) out.push('Dấu hiệu cần lưu ý (chỉ là dấu hiệu, chưa kết luận): ' + a.reasons.filter(x => !x.info).map(x => x.t).join(' '));
  else out.push('Chưa thấy dấu hiệu bất thường trong dữ liệu ghi nhận.');
  if (a.level != 'green') out.push('Gợi ý cho giáo viên: trò chuyện trực tiếp với học sinh, nhắc quy tắc dùng AI, và cho làm lại một bài ngắn dưới sự quan sát nếu cần. Quyết định thuộc về giáo viên.');
  return out.join(' ');
}
function tutorMsgs(a) {
  const s = a.stats, M = [];
  if (s.gTotal && (s.guard.paste || s.guard.drop)) M.push('Hệ thống không cho dán vào ô trả lời. Hãy tự gõ để việc học thật sự có ích cho bạn.');
  if (s.ask) M.push('Bạn đã nhờ AI Coach đưa đáp án ' + s.ask + ' lần. AI chỉ nên gợi ý; hãy thử tự làm trước rồi hỏi lại nhé.');
  if (s.coach >= 30 && s.items < s.coach) M.push('Bạn trò chuyện với AI khá nhiều so với số câu luyện. Thử luyện thêm vài câu mỗi ngày.');
  if (!s.sessions && (s.lastDays == null || s.lastDays >= 3)) M.push('Tuần này bạn chưa luyện tập. Mỗi buổi chỉ cần 5 câu, vài phút thôi.');
  else if (s.acc != null && s.acc < 50) M.push('Độ chính xác tuần này còn thấp (' + s.acc + '%). Hãy ôn lại các câu sai trước khi học tiếp.');
  else if (s.sessions >= 2 && !M.length) M.push('Bạn luyện đều và tự làm bài. Tiếp tục phát huy!');
  if (!M.length) M.push('Hãy luyện đều đặn. Giáo viên AI ghi nhận quá trình học của bạn để hỗ trợ kịp thời, không dùng để chấm điểm.');
  return M;
}
const dhash = (prev, f) => sha(prev + '|' + f.join('|'));
const dfields = (f, place) => place ? f.concat([place]) : f; // 'place' chỉ vào chuỗi băm khi có giá trị (tương thích mục cũ)
function diaryVerify(R) {
  let prev = 'GENESIS';
  for (let i = 0; i < R.length; i++) {
    const r = R.slice ? R[i] : R[i], f = dfields([r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[11], r[0]].map(String), String(r[14] || ''));
    if (String(r[12]) != prev || String(r[13]) != dhash(prev, f) || String(r[1]) != String(i + 1)) return { ok: false, bad: i + 1 };
    prev = String(r[13]);
  }
  return { ok: true, bad: 0, n: R.length };
}

/* ---------- AEL 2.5.1: Avatar video providers ----------
   D-ID adapter (V2 Photo Avatar):
   Script Properties: AVATAR_PROVIDER=did, DID_API_KEY, DID_SOURCE_URL,
   DID_VOICE_ID (optional). The API key is server-side only.
   Generic adapter remains available for compatible providers.
*/
function avatarHost(url) { const m=String(url||'').match(/^https:\/\/([^/:?#]+)(?::\d+)?(?:[/?#]|$)/i); return m?m[1].toLowerCase():''; }
function avatarRequest(method, url, body) {
  const base=P.getProperty('AVATAR_API_URL'); if(!avatarHost(url) || avatarHost(url)!=avatarHost(base)) throw 'URL provider không an toàn: chỉ cho phép HTTPS cùng máy chủ đã cấu hình.';
  const token=P.getProperty('AVATAR_API_TOKEN'); if(!token) throw 'Chưa cấu hình AVATAR_API_TOKEN trong Script Properties.';
  const opt={method,contentType:'application/json',headers:{Authorization:'Bearer '+token},muteHttpExceptions:true}; if(body) opt.payload=JSON.stringify(body);
  const resp=UrlFetchApp.fetch(url,opt), code=resp.getResponseCode(), raw=resp.getContentText(); let j={}; try{j=JSON.parse(raw)}catch(e){}
  if(code<200||code>=300) throw 'Avatar provider trả lỗi HTTP '+code+': '+String(j.message||raw).slice(0,250); return j;
}
function didRequest(method, path, body) {
  const key=P.getProperty('DID_API_KEY'); if(!key) throw 'Chưa cấu hình DID_API_KEY trong Script Properties của Apps Script.';
  if(!/^\/(talks)(\/|$)/.test(path)) throw 'Đường dẫn D-ID không hợp lệ.';
  const url='https://api.d-id.com'+path, opt={method,contentType:'application/json',headers:{Authorization:'Basic '+key,Accept:'application/json'},muteHttpExceptions:true};
  if(body) opt.payload=JSON.stringify(body);
  const resp=UrlFetchApp.fetch(url,opt), code=resp.getResponseCode(), raw=resp.getContentText(); let j={}; try{j=JSON.parse(raw)}catch(e){}
  if(code<200||code>=300) { const msg=String(j.message||j.description||raw||'').slice(0,300); if(code==402) throw 'D-ID báo không đủ credit (HTTP 402). Hãy kiểm tra hạn mức/tài khoản API.'; if(code==401||code==403) throw 'D-ID từ chối xác thực/quyền truy cập (HTTP '+code+'). Kiểm tra DID_API_KEY và quyền API.'; throw 'D-ID API lỗi HTTP '+code+': '+msg; }
  return j;
}
function persistAvatarVideo(url,title,job) {
  const folderId=String(P.getProperty('AVATAR_DRIVE_FOLDER_ID')||'').trim(); if(!folderId) return {url,persisted:false};
  const share=String(P.getProperty('AVATAR_DRIVE_SHARE')||'').toUpperCase(); if(['DOMAIN_WITH_LINK','ANYONE_WITH_LINK'].indexOf(share)<0) throw 'Cần cấu hình AVATAR_DRIVE_SHARE=DOMAIN_WITH_LINK hoặc ANYONE_WITH_LINK để học sinh có quyền xem video.';
  if(!/^https:\/\//i.test(String(url||''))) throw 'URL video cần HTTPS trước khi lưu Drive.';
  const resp=UrlFetchApp.fetch(url,{muteHttpExceptions:true,followRedirects:true}), code=resp.getResponseCode();
  if(code<200||code>=300) throw 'Không tải được video từ Avatar provider để lưu Drive (HTTP '+code+').';
  const blob=resp.getBlob(), bytes=blob.getBytes(); if(bytes.length>45*1024*1024) throw 'Video lớn hơn giới hạn lưu tự động 45 MB. Hãy tải video và lưu theo quy trình của nhà trường.';
  blob.setName(String(title||'AEL-avatar')+'-'+String(job||'video')+'.mp4');
  const file=DriveApp.getFolderById(folderId).createFile(blob);
  if(share=='DOMAIN_WITH_LINK') file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK,DriveApp.Permission.VIEW);
  else if(share=='ANYONE_WITH_LINK') file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
  else throw 'Video đã lưu vào Drive nhưng chưa có quyền xem cho học sinh. Cấu hình AVATAR_DRIVE_SHARE=DOMAIN_WITH_LINK (khuyến nghị trong Google Workspace trường) hoặc ANYONE_WITH_LINK sau khi được nhà trường phê duyệt.';
  return {url:'https://drive.google.com/uc?export=download&id='+file.getId(),persisted:true};
}
function makeAvatarVideo(d) {
  chk(d); const provider=String(P.getProperty('AVATAR_PROVIDER')||'generic').toLowerCase();
  const script=String(d.script||'').trim().slice(0,12000); if(script.length<10) throw 'Kịch bản hội thoại quá ngắn.';
  const title=String(d.title||'AEL English dialogue').slice(0,100), batch=String(d.batch||'').slice(0,80); let j={}, statusUrl='';
  if(provider=='did' || provider=='d-id') {
    const source=String(P.getProperty('DID_SOURCE_URL')||'https://d-id-public-bucket.s3.us-west-2.amazonaws.com/alice.jpg');
    if(!/^https:\/\//i.test(source)) throw 'DID_SOURCE_URL phải là đường dẫn HTTPS tới ảnh avatar được phép sử dụng.';
    const voice=String(d.voice_id||P.getProperty('DID_VOICE_ID')||'en-US-JennyNeural').slice(0,100);
    // D-ID V2 Talks API: one avatar/voice reads all turns. Strip Word speaker labels (A:, B:) so TTS does not pronounce them.
    const didText=script.split(/\r?\n/).map(line=>line.replace(/^\s*[A-Za-z][A-Za-z0-9 _-]{0,20}:\s*/, '').trim()).filter(Boolean).join('\n');
    if(didText.length<10) throw 'Kịch bản sau khi tách nhãn người nói quá ngắn.';
    j=didRequest('post','/talks',{source_url:source,name:title,script:{type:'text',input:didText,provider:{type:'microsoft',voice_id:voice}}});
    const did=String(j.id||''); if(!/^tlk_[A-Za-z0-9_-]+$/.test(did)) throw 'D-ID không trả mã tác vụ hợp lệ.';
    statusUrl='https://api.d-id.com/talks/'+encodeURIComponent(did);
    j.status=String(j.status||'created'); j.video_url=String(j.result_url||''); j.status_url=statusUrl;
  } else {
    const base=P.getProperty('AVATAR_API_URL'); if(!base) throw 'Chưa cấu hình AVATAR_API_URL. Chọn AVATAR_PROVIDER=did để dùng D-ID.';
    const payload={title,script,language:String(d.language||'en'),avatar_id:String(d.avatar_id||P.getProperty('AVATAR_DEFAULT_ID')||''),voice_id:String(d.voice_id||P.getProperty('AVATAR_DEFAULT_VOICE')||'')};
    j=avatarRequest('post',base,payload); statusUrl=String(j.status_url||'');
  }
  const id=String(j.id||j.job_id||''); if(!id) throw 'Provider không trả id/job_id. Hãy kiểm tra cấu hình API.';
  const rawStatus=String(j.status||'queued'), status=/^(created|pending)$/i.test(rawStatus)?'queued':rawStatus;
  const video=String(j.video_url||j.result_url||''); if(video && !/^https:\/\//i.test(video)) throw 'Provider trả video_url không phải HTTPS.';
  if(j.captions_url && !/^https:\/\//i.test(String(j.captions_url))) throw 'Provider trả captions_url không phải HTTPS.';
  const now=new Date(), job='VJ'+Utilities.getUuid().replace(/-/g,'').slice(0,18); VJ().appendRow([job,batch,status,id,statusUrl,video,String(j.captions_url||''),'',now,now,title]);
  if(video && ['completed','complete','succeeded','success','done'].indexOf(status.toLowerCase())>=0) VA().appendRow([job,batch,title,video,String(j.captions_url||''),'',now,1]);
  return {job_id:job,status,video_url:video,message:'Đã gửi yêu cầu tạo video Avatar '+(provider=='did'?'qua D-ID':'qua provider đã cấu hình')+'.'};
}
/* ---------- AEL 2.5.2: Canva + D-ID manual handoff (no provider API key) ----------
   Teacher creates the avatar video in Canva, uploads MP4 to Drive, then attaches
   the Drive file to the imported lesson batch. No Canva/D-ID API is called. */
function attachCanvaVideo(d) {
  chk(d);
  const batch=String(d.batch||'').trim(), title=String(d.title||'AEL Avatar dialogue').trim().slice(0,100);
  const url=String(d.url||'').trim();
  if(!batch) throw 'Thiếu mã bộ bài học.';
  if(!rows(BT()).some(r=>String(r[0])===batch && String(r[2])==='lesson')) throw 'Không tìm thấy bộ bài học. Hãy nhập bài học trước.';
  const m=url.match(/^https:\/\/drive\.google\.com\/(?:file\/d\/([A-Za-z0-9_-]{10,})|open\?id=([A-Za-z0-9_-]{10,})|uc\?.*?id=([A-Za-z0-9_-]{10,}))/i);
  const fileId=m && (m[1]||m[2]||m[3]);
  if(!fileId) throw 'Chỉ chấp nhận liên kết Google Drive dạng /file/d/ID/view hoặc open?id=ID.';
  let file; try { file=DriveApp.getFileById(fileId); } catch(e) { throw 'Không truy cập được tệp Drive. Hãy kiểm tra tài khoản đang triển khai Apps Script có quyền xem tệp.'; }
  if(file.getMimeType()!=='video/mp4') throw 'Tệp được chọn không phải MP4. Hãy xuất video từ Canva ở định dạng MP4.';
  if(file.getSize()>45*1024*1024) throw 'Video vượt giới hạn 45 MB của AEL MVP. Hãy xuất lại video với độ phân giải hoặc thời lượng thấp hơn.';
  const share=String(P.getProperty('AEL_VIDEO_SHARE')||'').toUpperCase();
  if(share==='DOMAIN_WITH_LINK') file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK,DriveApp.Permission.VIEW);
  else if(share==='ANYONE_WITH_LINK') file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
  // Default is privacy-preserving: do not change the file's existing sharing policy.
  let access='UNKNOWN'; try { access=String(file.getSharingAccess()); } catch(e) {}
  const sh=VA(), now=new Date(), asset='CV'+Utilities.getUuid().replace(/-/g,'').slice(0,16);
  const old=rows(sh); old.forEach((r,i)=>{if(String(r[1])===batch && +r[7]===1) sh.getRange(i+2,8).setValue(0);});
  const view='https://drive.google.com/file/d/'+fileId+'/view';
  const media='https://drive.google.com/uc?export=download&id='+fileId;
  sh.appendRow([asset,batch,title,media,'','',now,1]);
  return {ok:1,asset_id:asset,file_url:view,video_url:media,message:'Đã gắn video MP4 vào bài học. '+(access==='PRIVATE'?'CẢNH BÁO: tệp đang ở chế độ riêng tư; học sinh có thể không xem được. Hãy cấp quyền cho đúng tài khoản/lớp.':'Hãy thử mở bằng tài khoản học sinh để xác nhận quyền xem.'),sharing:share||'UNCHANGED',access};
}

function refreshAvatarVideo(d) {
  chk(d); const job=String(d.job_id||''), sheet=VJ(), R=rows(sheet), i=R.findIndex(r=>String(r[0])==job); if(i<0) throw 'Không tìm thấy tác vụ video.';
  const r=R[i]; if(['completed','complete','succeeded','success','done','failed','error'].indexOf(String(r[2]).toLowerCase())>=0 && r[5]) return {job_id:job,status:r[2],video_url:r[5],captions_url:r[6],error:r[7]};
  try {
    let j={}; const provider=String(P.getProperty('AVATAR_PROVIDER')||'generic').toLowerCase();
    if(provider=='did'||provider=='d-id') { if(!/^tlk_[A-Za-z0-9_-]+$/.test(String(r[3]))) throw 'Mã tác vụ D-ID không hợp lệ.'; j=didRequest('get','/talks/'+encodeURIComponent(String(r[3]))); }
    else { const url=r[4] || (P.getProperty('AVATAR_API_URL')+'/'+encodeURIComponent(r[3])); j=avatarRequest('get',url); }
    const raw=String(j.status||r[2]), status=/^(done|completed|complete|succeeded|success)$/i.test(raw)?'completed':(/^(error|failed)$/i.test(raw)?'failed':raw);
    let video=String(j.video_url||j.result_url||j.url||r[5]||''); const caps=String(j.captions_url||r[6]||''); let err=String(j.error||j.message||'');
    if(video && !/^https:\/\//i.test(video)) throw 'Provider trả video_url không phải HTTPS.'; if(caps && !/^https:\/\//i.test(caps)) throw 'Provider trả captions_url không phải HTTPS.';
    if(video && status=='completed' && !r[5] && P.getProperty('AVATAR_DRIVE_FOLDER_ID')) { try { const saved=persistAvatarVideo(video,r[10],job); video=saved.url; } catch(storeErr) { err='Video đã tạo nhưng chưa lưu được vào Drive: '+String(storeErr); } }
    sheet.getRange(i+2,3,1,9).setValues([[status,r[3],r[4],video,caps,err,r[8],new Date(),r[10]]]);
    if(video && status=='completed' && !rows(VA()).some(a=>String(a[0])==job)) VA().appendRow([job,r[1],r[10],video,caps,'',new Date(),1]);
    return {job_id:job,status,video_url:video,captions_url:caps,error:err};
  } catch(e){sheet.getRange(i+2,8).setValue(String(e));sheet.getRange(i+2,10).setValue(new Date());throw e;}
}


/* ---------- Word-to-Dialogue: AI tạo hội thoại từ tài liệu giáo viên ---------- */
function dialogueSourceText(v) {
  return String(v || '')
    .replace(/[\w.+-]+@[\w-]+\.[\w.]+/g, '[đã ẩn email]')
    .replace(/\+?\d[\d\s().-]{7,}\d/g, '[đã ẩn số điện thoại]')
    .replace(/\bhttps?:\/\/\S+/gi, '[đã ẩn liên kết]')
    .replace(/\s+/g, ' ').trim().slice(0, 12000);
}
function dialogueTurns(text) {
  return String(text || '').split(/\r?\n/).map(line => {
    const m = line.trim().match(/^([A-Za-z][A-Za-z0-9 _-]{0,19}):\s*(.{2,200})$/);
    return m ? [m[1].trim(), m[2].trim()] : null;
  }).filter(Boolean);
}
function generateDialogue(d) {
  chk(d);
  const title = String(d.title || 'English conversation').trim().slice(0, 100);
  const level = Number(d.level);
  if (!Number.isInteger(level) || level < 0 || level > MAX_LEVEL) throw 'Level hội thoại phải từ 0 đến ' + MAX_LEVEL;
  const source = dialogueSourceText(d.content);
  if (source.length < 80) throw 'Tài liệu cần ít nhất 80 ký tự nội dung để tạo hội thoại.';
  if (!P.getProperty('GEMINI_KEY')) throw 'Chưa cấu hình GEMINI_KEY trong Script Properties. Giáo viên có thể nhập hội thoại thủ công.';
  const cefr = ['Pre-A1','A1','A1+','A2'][level];
  const sys = 'You are an English-language teaching material writer for Vietnamese secondary-school learners. Create a natural, age-appropriate educational dialogue strictly grounded in the supplied source. Do not invent facts that are not in the source. Do not include personal data. Avoid sensitive, unsafe, romantic, violent, or adult themes. Use two speakers named A and B only. Adapt vocabulary and sentence complexity to the requested level. Output ONLY 8 to 14 lines in the exact format A: sentence or B: sentence, alternating speakers. Each line must contain one short utterance. Include a greeting/opening, meaningful exchange, and natural closing. No title, numbering, markdown, translations, or explanations.';
  const prompt = 'Create a dialogue titled "' + title.replace(/["\\]/g, '') + '" at level ' + level + ' (' + cefr + '). Keep the key learning points and vocabulary from this source:\n\n' + source;
  const raw = gem(sys, [{ role: 'user', parts: [{ text: prompt }] }]);
  if (!raw) throw 'AI chưa tạo được hội thoại. Kiểm tra GEMINI_KEY/MODEL và thử lại.';
  const turns = dialogueTurns(raw);
  if (turns.length < 8 || turns.length > 14 || turns.some((x, i) => x[0] != (i % 2 ? 'B' : 'A'))) throw 'AI trả về hội thoại chưa đúng định dạng. Hãy thử tạo lại hoặc giáo viên tự biên tập.';
  return { title, level, script: turns.map(x => x[0] + ': ' + x[1]).join('\n'), turns, count: turns.length, sourceName: String(d.name || '').slice(0, 100), requiresReview: true };
}
function saveGeneratedDialogue(d) {
  chk(d);
  if (d.approved !== true) throw 'Giáo viên cần đánh dấu đã rà soát và duyệt nội dung trước khi lưu.';
  const title = String(d.title || '').trim().slice(0, 100), level = Number(d.level);
  if (!title) throw 'Thiếu tên bài hội thoại.';
  if (!Number.isInteger(level) || level < 0 || level > MAX_LEVEL) throw 'Level không hợp lệ.';
  const turns = dialogueTurns(d.script);
  if (turns.length < 4 || turns.length > 20) throw 'Hội thoại đã duyệt cần từ 4 đến 20 lượt lời theo định dạng A: / B:.';
  if (turns.some((x, i) => x[0] != (i % 2 ? 'B' : 'A'))) throw 'Hai vai A/B cần luân phiên đúng thứ tự.';
  const batch = newBatch(), now = new Date();
  const data = { name: title, code: '', lv: level, goal: ['Luyện giao tiếp theo nội dung tài liệu do giáo viên cung cấp'], vocab: [], dialogue: turns, content: [], grammar: [], tips: [], speak: [], sourceType: 'teacher_uploaded_document', aiGenerated: true, teacherApproved: true, approvedAt: now.toISOString() };
  LES().appendRow(['LS' + batch, batch, level, title, JSON.stringify(data), now]);
  BT().appendRow([batch, title, 'lesson', 1, 1, now, '']);
  return { batch, title, level, turns: turns.length, approved: true };
}

const H = {
  /* ===== Học sinh ===== */
  login(d) {
    const l = LockService.getScriptLock(); l.waitLock(10000);
    try {
      const id = String(d.id || '').trim().toUpperCase(), cls = String(d.cls || '').trim().toUpperCase(), pin = String(d.pin || '');
      if (!/^[A-Z0-9_-]{2,20}$/.test(id)) throw 'Mã học sinh không hợp lệ';
      if (!/^\d{4,6}$/.test(pin)) throw 'PIN gồm 4–6 chữ số';
      const s = ST(), R = rows(s), i = R.findIndex(r => String(r[0]).toUpperCase() == id), cache = CacheService.getScriptCache(), fk = 'f:' + id;
      if (+cache.get(fk) >= 5) throw 'Sai PIN quá 5 lần. Hãy đợi 10 phút hoặc nhờ giáo viên đặt lại PIN.';
      let r;
      if (i < 0) {
        if (!cls) throw 'Thiếu lớp';
        const salt = Utilities.getUuid(); r = [id, cls, assign(R, cls), new Date(), sha(salt + pin), salt]; s.appendRow(r);
      } else {
        r = R[i];
        if (!r[4]) { const salt = Utilities.getUuid(); s.getRange(i + 2, 5, 1, 2).setValues([[sha(salt + pin), salt]]); }
        else if (sha(r[5] + pin) != r[4]) { cache.put(fk, String((+cache.get(fk) || 0) + 1), 600); throw 'Sai PIN'; }
        else cache.remove(fk);
      }
      EV().appendRow(evRow({ id, cls: r[1], grp: r[2] }, 'login'));
      return { id, cls: r[1], grp: r[2], t: mkTok(id) };
    } finally { l.releaseLock(); }
  },
  me(d) {
    const s = stu(d), st = state(s.id, s.grp), o = Object.assign({ grp: s.grp, open: qzOpen(), maxLevel: MAX_LEVEL }, st);
    if (s.grp != 'DC' && st.place != null) { const rc = recommend(s.id, st.level, true); o.profile = rc.profile; if (s.grp == 'TN1') { o.rec = rc.top; o.recList = rc.list; } }
    return o;
  },
  wprompt(d) {
    const s = stu(d); if (s.grp == 'DC') throw 'Nhóm đối chứng không dùng phần luyện viết'; const st = state(s.id, s.grp);
    if (st.place == null) throw 'Hãy làm bài xếp Level trước';
    const ps = []; for (let l = st.level; l >= Math.max(0, st.level - 1); l--) WPROMPT[l].forEach((t, i) => ps.push({ k: l + '-' + i, t, min: WMIN[l] }));
    return { prompts: ps, level: st.level };
  },
  write(d) { // bài viết ngắn: lưu để giáo viên chấm theo rubric; AI chỉ nhận xét hỗ trợ, không cho điểm
    const s = stu(d); if (s.grp == 'DC') throw 'Nhóm đối chứng không dùng phần luyện viết'; const st = state(s.id, s.grp);
    const m = String(d.k || '').match(/^(\d)-(\d)$/); if (!m || +m[1] > st.level || !WPROMPT[+m[1]] || !WPROMPT[+m[1]][+m[2]]) throw 'Đề viết không hợp lệ';
    const lv = +m[1], prompt = WPROMPT[lv][+m[2]], text = clean(d.text || '').replace(/\s+/g, ' ').trim(), words = nwords(text);
    if (words < WMIN[lv]) throw 'Bài viết cần ít nhất ' + WMIN[lv] + ' từ (hiện có ' + words + ').'; if (words > 200) throw 'Bài viết tối đa 200 từ.';
    if (rows(WR()).filter(r => String(r[1]) == s.id).length >= 60) throw 'Bạn đã dùng hết số lượt luyện viết.';
    let fb = ''; try { fb = String(gem('You give brief, kind feedback on a short English text written by a Vietnamese high-school student at level ' + lv + ' of 3. Reply in at most 70 words: one thing done well, then at most two corrections each showing the corrected sentence, then one short tip in Vietnamese. Never give a score or grade. Do not rewrite the whole text. Task: ' + prompt, [{ role: 'user', parts: [{ text: text }] }]) || '').slice(0, 600); } catch (e) { fb = ''; }
    WR().appendRow([new Date(), s.id, s.grp, lv, prompt, text, words, fb]); EV().appendRow(evRow(s, 'write', m[1] + '-' + m[2], words)); EV().appendRow(evRow(s, 'wtime', m[1] + '-' + m[2], Math.max(0, Math.min(3600, Math.round(+d.secs || 0))), words));
    return { saved: 1, words, fb };
  },

  next(d) { // lấy bộ câu hỏi (không kèm đáp án)
    const s = stu(d), st = state(s.id, s.grp), m = d.mode; let items, nxRec = null;
    if (m == 'place') { if (st.place != null) throw 'Bạn đã làm bài xếp Level'; items = placeItems().map(x => pub(x, 0)); }
    else if (m == 'quiz') {
      if (KEYS.indexOf(d.k) < 0) throw 'Bài kiểm tra không hợp lệ';
      if (!qzOpen()[d.k]) throw 'Bài kiểm tra này chưa mở';
      if (d.k in st.quiz) throw 'Bạn đã làm bài kiểm tra này';
      items = qzItems(d.k).map(x => pub(x, 0));
    } else if (m == 'practice' || m == 'listen' || m == 'speak' || m == 'read') {
      if (s.grp == 'DC') throw 'Nhóm đối chứng không dùng phần luyện tập';
      if (st.place == null) throw 'Hãy làm bài xếp Level trước';
      if (m == 'speak' && !d.asr) throw 'Trình duyệt chưa hỗ trợ nhận dạng giọng nói. Hãy dùng Chrome hoặc Edge.';
      let rec = null, po = { mode: m, code: d.code ? String(d.code) : '', asr: !!d.asr };
      if (m == 'practice' && s.grp == 'TN1' && !po.code) { // nhóm thích ứng: ưu tiên kỹ năng được đề xuất, ghi lại lịch sử đề xuất
        const rc = recommend(s.id, st.level, po.asr), pick = rc.top.skill != 'w' && rc.top.feasible ? rc.top : rc.list.find(x => x.skill != 'w' && x.feasible);
        if (pick) { po.skill = pick.skill; rec = { skill: pick.skill, name: pick.name, why: rc.top.pinned && rc.top.skill == pick.skill ? rc.top.why : pick.why, pinned: !!(rc.top.pinned && rc.top.skill == pick.skill) }; RC().appendRow([new Date(), s.id, s.grp, st.level, pick.skill, pick.score, rec.why, VER, rec.pinned ? 'giáo viên ghim' : 'tự động']); }
      }
      items = pickPractice(s.id, st.level, po); if (rec) nxRec = rec;
      if (!items.length) throw 'Chưa có bài phù hợp ở Level này.';
    } else throw 'Chế độ không hợp lệ';
    CacheService.getScriptCache().put('nx:' + s.id, JSON.stringify({ m, k: d.k || '', ids: items.map(x => x.i), t: Date.now(), asr: d.asr ? 1 : 0 }), 21600);
    return nxRec ? { items, rec: nxRec } : { items };
  },

  submit(d) { // chấm bài ở máy chủ
    const s = stu(d), cache = CacheService.getScriptCache(), raw = cache.get('nx:' + s.id);
    if (!raw) throw 'Phiên làm bài đã hết hạn, hãy bắt đầu lại';
    const nx = JSON.parse(raw); cache.remove('nx:' + s.id);
    const secs = Math.round((Date.now() - nx.t) / 1000), minPer = +(P.getProperty('MIN_SECS_PER_ITEM') || 2);
    if (secs < nx.ids.length * minPer) throw 'Nộp bài quá nhanh, hãy làm lại';
    const A = d.ans || {}, res = nx.ids.map(id => getItem(id)).filter(x => x).map(x => { const g = grade(x, A[x.id]); return { x, g, ok: g.ok }; });
    if (!res.length) throw 'Bài đã bị gỡ, hãy bắt đầu lại';
    const ok = res.filter(r => r.ok).length, acc = Math.round(ok / res.length * 100), now = new Date(), mode = nx.m == 'quiz' ? 'quiz:' + nx.k : nx.m;
    const st = state(s.id, s.grp);
    const log = IT(); res.forEach(r => log.appendRow([now, s.id, s.grp, r.x.id, r.x.s, r.x.lv, r.ok ? 1 : 0, mode, r.g.sc, String(r.g.ans).slice(0, 120)]));
    const ev = EV(), talk = Math.max(0, Math.min(600, Math.round(+d.talk || 0)));
    if (talk > 0 && nx.m == 'speak') ev.appendRow(evRow(s, 'talk', 'speak', talk));
    if (nx.m == 'place') {
      let p = 0; for (let l = 0; l < 4; l++) { const g = res.filter(r => r.x.lv == l); if (g.filter(r => r.ok).length >= 2) p++; else break; }
      p = Math.min(p, MAX_LEVEL); ev.appendRow(evRow(s, 'place', '', p, acc));
      return { place: p, acc, level: p };
    }
    if (nx.m == 'quiz') {
      const by = {}; ['v', 'g', 'l', 'r'].forEach(k => { const g = res.filter(r => r.x.s == k); by[k] = g.length ? Math.round(g.filter(r => r.ok).length / g.length * 100) : null; });
      ev.appendRow(evRow(s, 'quiz', nx.k, acc, JSON.stringify(by)));
      return { pc: acc, by };
    }
    // luyện tập
    let lv = st.level, sk = st.streak, low = st.low || 0, reason = '';
    ev.appendRow(evRow(s, 'session', st.level, acc, secs));
    if (s.grp == 'TN1') {
      if (acc >= 80) { low = 0; sk = Math.min(3, sk + 1); if (sk >= 3 && lv < MAX_LEVEL) { lv++; sk = 0; reason = 'Lên Level: đạt ≥80% ba buổi liên tiếp'; } else reason = lv >= MAX_LEVEL && sk >= 3 ? 'Đã ở Level cao nhất hiện có (Level 4–5 đang nâng cấp)' : 'Đạt ≥80% (' + sk + '/3 buổi liên tiếp)'; }
      else if (acc < 50) { sk = 0; low++; if (low >= 2 && lv > 0) { lv--; low = 0; reason = 'Xuống Level: dưới 50% hai buổi liên tiếp'; } else reason = 'Củng cố: dưới 50%, giữ Level và ôn lại câu sai'; }
      else { sk = 0; low = 0; reason = acc <= 85 ? 'Vừa sức (70–85%): giữ Level' : 'Giữ Level, cần ≥80% ba buổi liên tiếp để lên'; }
      ev.appendRow(evRow(s, 'level', reason, lv, sk + ',' + low));
      return { acc, level: lv, streak: sk, reason, changed: lv != st.level, results: resOut(res) };
    }
    lv = Math.min(MAX_LEVEL, Math.floor((st.sessions + 1) / 2));
    return { acc, level: lv, streak: 0, reason: 'Lộ trình cố định: mỗi 2 buổi luyện lên 1 Level', changed: lv != st.level, results: resOut(res) };
  },

  coach(d) {
    const s = stu(d); if (s.grp == 'DC') throw 'Nhóm đối chứng không dùng AI Coach';
    const st = state(s.id, s.grp); if (st.coach >= 200) throw 'Bạn đã dùng hết số lượt AI Coach.';
    const role = ROLES[d.role] ? d.role : 'a classmate';
    let m = (d.msgs || []).slice(-8).map(x => ({ r: x.r == 'u' ? 'u' : 'm', t: clean(x.t) }));
    while (m.length && m[0].r != 'u') m.shift();
    if (!m.length || m[m.length - 1].r != 'u') throw 'Hãy nhập một câu để bắt đầu';
    const n = [4, 6, 10, 14][st.level];
    const sys = 'You are a friendly English conversation partner playing the role of ' + role + ' for a Vietnamese high-school student at CEFR ' + ['below A1', 'A1', 'A1+ to A2', 'A2'][st.level] + '. Use very simple words and short sentences (max ' + n + ' words per sentence, at most 2 sentences per reply). Ask one simple question each turn. If the student makes a mistake, gently give the corrected sentence once, then continue. If the student writes Vietnamese, give a short English hint. Only talk about school, family, hobbies and daily life. Never ask for or repeat personal information (full name, address, phone number, school name). Politely redirect anything unsafe or off-topic. Never do the student\'s homework: do not give answers to exercises or tests, do not translate whole texts and do not write essays or paragraphs for the student; if asked, say you will give a small hint instead and ask the student to try first.';
    let text = gem(sys, m.map(x => ({ role: x.r == 'u' ? 'user' : 'model', parts: [{ text: x.t }] })));
    if (!text) throw 'AI chưa phản hồi được, thử lại sau.';
    text = String(text).slice(0, 400);
    const last = m[m.length - 1].t;
    if (ASK_RE.test(last)) EV().appendRow(evRow(s, 'aiflag', 'ask_answer', 1, last.length));
    AL().appendRow([new Date(), s.id, s.grp, role, P.getProperty('MODEL') || 'gemini-2.0-flash', last, text, '']);
    EV().appendRow(evRow(s, 'coach', role, 1, last.length));
    const sp = Math.max(0, Math.min(120, Math.round(+d.secs || 0))); if (sp > 0) EV().appendRow(evRow(s, 'talk', 'coach', sp));
    return { text, left: 200 - st.coach - 1 };
  },
  flag(d) { const s = stu(d); EV().appendRow(evRow(s, 'flag', 'coach', 1, clean(d.text || ''))); return { ok: 1 }; },

  lessons(d) {
    const s = stu(d); if (s.grp == 'DC') throw 'Nhóm đối chứng không dùng phần bài học'; const st = state(s.id, s.grp), on = activeBatches();
    return { rows: rows(LES()).filter(r => on[r[1]] && +r[2] <= st.level).map(r => ({ id: r[0], level: +r[2], title: r[3], code: (rows(BT()).find(b => b[0] == r[1]) || [])[6] || '' })).sort((a, b) => b.level - a.level || String(a.title).localeCompare(b.title)) };
  },
  lesson(d) {
    const s = stu(d); if (s.grp == 'DC') throw 'Nhóm đối chứng không dùng phần bài học'; const st = state(s.id, s.grp), on = activeBatches(), r = rows(LES()).find(r => r[0] == d.lid && on[r[1]]);
    if (!r || +r[2] > st.level) throw 'Không tìm thấy bài học hoặc chưa mở ở Level của bạn';
    EV().appendRow(evRow(s, 'lesson', r[0], 1)); const video=rows(VA()).filter(v=>String(v[1])==String(r[1]) && +v[7]==1).slice(-1)[0]; return { data: JSON.parse(r[4]), video: video ? {url:video[3],captions:video[4],title:video[2]} : null };
  },
  shadow(d) { // đọc theo câu mẫu trong bài học: chỉ phản hồi, không tính vào Level
    const s = stu(d); if (s.grp == 'DC') throw 'Nhóm đối chứng không dùng phần này';
    const ref = String(d.ref || '').slice(0, 200), w = wscore(ref, String(d.text || '').slice(0, 200)), secs = Math.max(0, Math.min(120, Math.round(+d.secs || 0)));
    EV().appendRow(evRow(s, 'shadow', String(d.lesson || '').slice(0, 30), w.sc, secs)); return { sc: w.sc, d: w.d };
  },
  /* ===== Giáo viên ===== */
  video_attach(d) { return attachCanvaVideo(d); },
  video_create(d) { return makeAvatarVideo(d); },
  video_status(d) { return refreshAvatarVideo(d); },
  video_jobs(d) { chk(d); return {rows:rows(VJ()).slice(-30).reverse().map(r=>({job_id:r[0],batch:r[1],status:r[2],video_url:r[5],error:r[7],title:r[10]}))}; },
  preview(d) { chk(d); return doParse(d, false); },
  importfile(d) { chk(d); return doParse(d, true); },
  dialogue_generate(d) { return generateDialogue(d); },
  dialogue_save(d) { return saveGeneratedDialogue(d); },
  batches(d) { chk(d); return { rows: rows(BT()).map(r => ({ batch: r[0], name: r[1], kind: r[2], count: r[3], active: +r[4] == 1, ts: r[5], code: r[6] })).reverse() }; },
  setbatch(d) { chk(d); const t = BT(), i = rows(t).findIndex(r => r[0] == d.batch); if (i < 0) throw 'Không tìm thấy bộ bài'; t.getRange(i + 2, 5, 1, 1).setValues([[d.active ? 1 : 0]]); return { ok: 1 }; },
  delbatch(d) { chk(d); const b = String(d.batch || ''); if (!b) throw 'Thiếu mã bộ bài'; const n = delRows(BK(), 1, b) + delRows(LES(), 1, b); delRows(BT(), 0, b); return { removed: n }; },
  stats(d) { chk(d); return buildStats(!!d.demo); },
  student(d) { // hồ sơ một học sinh: radar kỹ năng, đề xuất và lịch sử
    chk(d); const id = String(d.sid || '').trim().toUpperCase(), r = rows(ST()).find(r => String(r[0]).toUpperCase() == id); if (!r) throw 'Không có mã học sinh này';
    const st = state(id, r[2]), rc = recommend(id, st.level, true), idl = x => String(x[1]).toUpperCase() == id;
    return { id, cls: r[1], grp: r[2], level: st.level, place: st.place, sessions: st.sessions, recent: st.recent, profile: rc.profile, list: rc.list, pin: rc.pin,
      recs: rows(RC()).filter(idl).slice(-12).reverse().map(x => [x[0], x[4], x[6], x[8]]), notes: rows(NT()).filter(idl).slice(-12).reverse().map(x => [x[0], x[2], x[3], x[4]]) };
  },
  setlevel(d) { // giáo viên đặt Level cho nhóm thích ứng (ghi lại lý do); TN2 và ĐC giữ nguyên để bảo toàn đối chứng
    chk(d); const id = String(d.sid || '').trim().toUpperCase(), r = rows(ST()).find(r => String(r[0]).toUpperCase() == id); if (!r) throw 'Không có mã học sinh này';
    if (r[2] != 'TN1') throw 'Chỉ đổi Level cho nhóm TN1. Nhóm TN2 (lộ trình cố định) và ĐC giữ nguyên để bảo toàn thiết kế đối chứng.';
    const lv = Math.round(+d.level); if (!(lv >= 0 && lv <= MAX_LEVEL)) throw 'Level từ 0 đến ' + MAX_LEVEL; const why = String(d.reason || '').trim().slice(0, 150); if (!why) throw 'Hãy ghi lý do điều chỉnh';
    const s = { id, cls: r[1], grp: r[2] }; EV().appendRow(evRow(s, 'level', 'Giáo viên đặt Level: ' + why, lv, '0,0')); NT().appendRow([new Date(), id, 'level', lv + ': ' + why, 'GV']); return { ok: 1 };
  },
  pin(d) { chk(d); const id = String(d.sid || '').trim().toUpperCase(), r = rows(ST()).find(r => String(r[0]).toUpperCase() == id); if (!r) throw 'Không có mã học sinh này'; if (r[2] != 'TN1') throw 'Chỉ ghim kỹ năng cho nhóm TN1';
    const k = String(d.skill || ''); if (k && !SKR[k]) throw 'Kỹ năng không hợp lệ'; NT().appendRow([new Date(), id, 'pin', k, 'GV']); return { ok: 1 }; },
  note(d) { chk(d); const id = String(d.sid || '').trim().toUpperCase(); if (!rows(ST()).some(r => String(r[0]).toUpperCase() == id)) throw 'Không có mã học sinh này'; const t = clean(d.text || ''); if (!t) throw 'Ghi chú trống'; NT().appendRow([new Date(), id, 'note', t, 'GV']); return { ok: 1 }; },
  writings(d) { chk(d); return { rows: rows(WR()).slice(-40).reverse().map(r => [r[0], r[1], r[2], r[3], r[4], r[5], r[7]]) }; },
  wrate(d) { // giáo viên chấm bài viết theo rubric 0–5 (nội dung, từ vựng, ngữ pháp, mạch lạc)
    chk(d); const id = String(d.sid || '').trim().toUpperCase(), rater = String(d.rater || '').trim().slice(0, 20); if (!rater) throw 'Thiếu mã người chấm'; if (!rows(ST()).some(r => String(r[0]).toUpperCase() == id)) throw 'Không có mã học sinh này';
    const a = rub(d.task), b = rub(d.vocab), c = rub(d.gram), e = rub(d.coh), tot = (a + b + c + e) * 5; WRT().appendRow([new Date(), rater, id, KEYS.indexOf(d.round) >= 0 ? d.round : '', a, b, c, e, tot, String(d.note || '').slice(0, 200)]); return { total: tot };
  },
  students(d) { chk(d); return { rows: rows(ST()).map(r => [r[0], r[1], r[2], r[3], r[4] ? 'đã đặt PIN' : 'chưa đặt PIN']) }; },
  addstu(d) {
    chk(d); const l = LockService.getScriptLock(); l.waitLock(10000);
    try {
      const s = ST(), R = rows(s); let add = 0, skip = 0;
      String(d.text || '').split(/\r?\n/).forEach(line => {
        const p = line.split(/[,;\t]/).map(x => x.trim()); if (!p[0]) return;
        const id = p[0].toUpperCase(), cls = (p[1] || '').toUpperCase(); let g = (p[2] || '').toUpperCase();
        if (!/^[A-Z0-9_-]{2,20}$/.test(id) || !cls || R.some(r => String(r[0]).toUpperCase() == id)) { skip++; return; }
        if (GROUPS.indexOf(g) < 0) g = assign(R, cls);
        const row = [id, cls, g, new Date(), '', '']; s.appendRow(row); R.push(row); add++;
      });
      return { added: add, skipped: skip };
    } finally { l.releaseLock(); }
  },
  resetpin(d) { chk(d); const s = ST(), id = String(d.id).trim().toUpperCase(), i = rows(s).findIndex(r => String(r[0]).toUpperCase() == id); if (i < 0) throw 'Không tìm thấy mã học sinh'; s.getRange(i + 2, 5, 1, 2).setValues([['', '']]); CacheService.getScriptCache().remove('f:' + id); return { ok: 1 }; },
  setcfg(d) { chk(d); const o = qzOpen(); KEYS.forEach(k => { if (d.open && k in d.open) o[k] = !!d.open[k]; }); P.setProperty('QZ_OPEN', JSON.stringify(o));
    if (d.weights) { const w = {}; ['G', 'R', 'P', 'E'].forEach(k => { w[k] = +d.weights[k]; if (!(w[k] >= 0 && w[k] <= 1)) throw 'Trọng số ' + k + ' phải từ 0 đến 1'; }); const sum = w.G + w.R + w.P + w.E; if (Math.abs(sum - 1) > 0.02) throw 'Tổng 4 trọng số phải bằng 1 (hiện ' + sum.toFixed(2) + ')'; P.setProperty('WEIGHTS', JSON.stringify(w)); }
    return { open: o, weights: weights() };
  },
  aelexport(d) { chk(d); return aelExport(!!d.demo); },
  /* ===== Giám sát quá trình tự học ===== */
  guard(d) { // trình duyệt báo số lần dán/kéo thả/sao chép/rời trang (chỉ đếm, không gửi nội dung)
    const s = stu(d), g = d.g || {}, ctx = ['write', 'dict', 'coach', 'quiz', 'learn', 'lesson'].indexOf(d.ctx) >= 0 ? d.ctx : 'other', ev = EV(); let n = 0;
    Object.keys(GUARD_KINDS).forEach(k => { const v = Math.max(0, Math.min(20, Math.round(+g[k] || 0))); if (v) { ev.appendRow(evRow(s, 'guard', ctx, v, k)); n += v; } });
    return { ok: 1, n };
  },
  tutor(d) { const s = stu(d), a = signals(7, true, s.id)[0]; return { msgs: a ? tutorMsgs(a) : [] }; },
  aiteacher(d) {
    chk(d); const days = Math.max(1, Math.min(60, Math.round(+d.days || 7))), all = signals(days, !!d.demo).sort((a, b) => b.risk - a.risk);
    if (!d.sid) return { days, rows: all, n: { red: all.filter(x => x.level == 'red').length, yellow: all.filter(x => x.level == 'yellow').length, green: all.filter(x => x.level == 'green').length } };
    const sid = String(d.sid).trim().toUpperCase(), a = all.find(x => String(x.id).toUpperCase() == sid); if (!a) throw 'Không tìm thấy học sinh';
    let text = ruleNarr(a), src = 'rule';
    if (d.ai) { try { const g = gem(AIT_SYS, [{ role: 'user', parts: [{ text: JSON.stringify({ code: a.id, group: a.grp, days, risk: a.risk, reasons: a.reasons.map(x => x.t), stats: a.stats }) }] }]); if (g) { text = String(g).slice(0, 900); src = 'gemini'; } } catch (e) { } }
    AIT().appendRow([new Date(), a.id, days, a.risk, a.level, JSON.stringify(a.stats), text, src]);
    return { a, text, src };
  },
  /* ===== Nhật ký nghiên cứu điện tử (ghi nối tiếp, không sửa/xóa, có chuỗi băm) ===== */
  diary_add(d) {
    const k = P.getProperty('DIARY_KEY'); if (!k) throw 'Chưa đặt DIARY_KEY trong Script properties'; if (d.dkey !== k) throw 'Sai mã nhật ký';
    const l = LockService.getScriptLock(); l.waitLock(10000);
    try {
      const t = DR(), R = rows(t), now = new Date(), v = x => String(x == null ? '' : x).replace(/\s+/g, ' ').trim().slice(0, 800);
      const date = v(d.date), kind = d.kind == 'correction' ? 'correction' : 'entry', ref = kind == 'correction' ? v(d.ref) : '';
      const place = v(d.place), phase = v(d.phase), author = v(d.author), role = v(d.role), content = v(d.content), method = v(d.method), result = v(d.result), evidence = v(d.evidence);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw 'Ngày không hợp lệ (định dạng YYYY-MM-DD)';
      const dt = new Date(date + 'T00:00:00+07:00'); if (isNaN(dt.getTime()) || dt.getTime() > now.getTime() + DAY) throw 'Không được ghi ngày trong tương lai';
      if (!author || !role) throw 'Cần ghi người thực hiện và vai trò';
      if (content.length < 20) throw 'Hãy mô tả công việc cụ thể (ít nhất 20 ký tự)';
      if (kind == 'correction' && !R.some(r => String(r[1]) == ref)) throw 'Mục cần đính chính không tồn tại';
      const prev = R.length ? String(R[R.length - 1][13]) : 'GENESIS', no = String(R.length + 1), ts = now.toISOString();
      const f = dfields([no, kind, date, phase, author, role, content, method, result, evidence, ref, ts], place), h = dhash(prev, f);
      t.getRange(R.length + 2, 1, 1, 15).setNumberFormat('@').setValues([[ts, no, kind, date, phase, author, role, content, method, result, evidence, ref, prev, h, place]]);
      const lag = Math.floor((now.getTime() - dt.getTime()) / DAY);
      return { no, hash: h.slice(0, 12), late: lag > 3 ? lag : 0 };
    } finally { l.releaseLock(); }
  },
  diary_confirm(d) { // người hướng dẫn xác nhận (ít nhất mỗi tháng) — không thay học sinh viết nhật ký
    chk(d); const month = String(d.month || ''); if (!/^\d{4}-\d{2}$/.test(month)) throw 'Tháng không hợp lệ (YYYY-MM)';
    const l = LockService.getScriptLock(); l.waitLock(10000);
    try {
      const t = DR(), R = rows(t), n = R.filter(r => r[2] != 'confirm' && String(r[3]).slice(0, 7) == month).length;
      if (!n) throw 'Tháng này chưa có mục nhật ký nào để xác nhận';
      const now = new Date(), prev = String(R[R.length - 1][13]), no = String(R.length + 1), ts = now.toISOString(), content = 'Đã xem nhật ký và dữ liệu gốc tháng ' + month + ' (' + n + ' mục).' + (d.note ? ' ' + String(d.note).slice(0, 300) : '');
      const f = [no, 'confirm', month + '-01', 'Xác nhận hằng tháng', 'Người hướng dẫn', 'GVHD', content, '', '', '', '', ts], h = dhash(prev, f);
      t.getRange(R.length + 2, 1, 1, 15).setNumberFormat('@').setValues([[ts, no, 'confirm', month + '-01', 'Xác nhận hằng tháng', 'Người hướng dẫn', 'GVHD', content, '', '', '', '', prev, h, '']]);
      return { no, n };
    } finally { l.releaseLock(); }
  },
  diary_list(d) {
    const k = P.getProperty('DIARY_KEY'), tk = P.getProperty('TEACHER_KEY'); if (!(k && d.dkey === k) && !(tk && (d.key === tk || d.dkey === tk))) throw 'Sai mã nhật ký';
    const R = rows(DR()), v = diaryVerify(R), by = {};
    R.forEach(r => { const m = String(r[3]).slice(0, 7); by[m] = by[m] || { month: m, n: 0, confirmed: false }; if (r[2] == 'confirm') by[m].confirmed = true; else by[m].n++; });
    const dates = R.filter(r => r[2] != 'confirm').map(r => String(r[3])).sort(), gaps = [];
    for (let i = 1; i < dates.length; i++) { const g = Math.round((new Date(dates[i]) - new Date(dates[i - 1])) / DAY); if (g > 14) gaps.push({ from: dates[i - 1], to: dates[i], days: g }); }
    const nowM = dstr(Date.now()).slice(0, 7); if (R.length && !by[nowM]) by[nowM] = { month: nowM, n: 0, confirmed: false };
    return { rows: R.map(r => ({ ts: String(r[0]), no: String(r[1]), kind: r[2], date: String(r[3]), phase: r[4], author: r[5], role: r[6], content: r[7], method: r[8], result: r[9], evidence: r[10], ref: r[11], place: String(r[14] || ''), hash: String(r[13]).slice(0, 12), late: r[2] == 'entry' ? Math.max(0, Math.floor((new Date(String(r[0])) - new Date(String(r[3]) + 'T00:00:00+07:00')) / DAY)) : 0 })), verify: v, months: Object.keys(by).sort().map(x => by[x]), gaps };
  },
  samples(d) {
    chk(d); const R = rows(AL()), flags = rows(EV()).filter(r => r[4] == 'flag').length;
    return { n: R.length, flags, rows: R.slice(-30).reverse().map(r => [r[0], r[1], r[2], r[3], '[ĐÃ ẨN NỘI DUNG]', '[ĐÃ ẨN NỘI DUNG]']) };
  },
  speak(d) { // giám khảo nhập điểm nói theo rubric
    chk(d); const id = String(d.sid || '').trim().toUpperCase(), rater = String(d.rater || '').trim().slice(0, 20);
    if (!rater) throw 'Thiếu mã giám khảo'; if (!rows(ST()).some(r => String(r[0]).toUpperCase() == id)) throw 'Không có mã học sinh này';
    if (KEYS.indexOf(d.round) < 0) throw 'Đợt đo không hợp lệ';
    const a = rub(d.pron), b = rub(d.flu), c = rub(d.vocab), e = rub(d.task);
    SPK().appendRow([new Date(), rater, id, d.round, a, b, c, e, (a + b + c + e) * 5, String(d.note || '').slice(0, 200)]);
    return { total: (a + b + c + e) * 5 };
  },
  export(d) {
    chk(d); const m = { Events: EV, Items: IT, Speaking: SPK, Recs: RC, Writing: WR, WritingScores: WRT, Notes: NT, AITeacher: AIT, Diary: DR };
    if (d.sheet == 'AI_Log') { const a = rows(AL()); return { rows: [['ts','id','grp','role','model','prompt','response','flag']].concat(a.map(r => [r[0],r[1],r[2],r[3],r[4],'[ĐÃ ẨN NỘI DUNG]','[ĐÃ ẨN NỘI DUNG]',r[7]])) }; }
    if (d.sheet == 'Students') return { rows: [['id', 'cls', 'grp', 'created']].concat(rows(ST()).map(r => [r[0], r[1], r[2], r[3]])) };
    if (!m[d.sheet]) throw 'Bảng không hợp lệ';
    const s = m[d.sheet](); return { rows: s.getLastRow() ? s.getDataRange().getValues() : [] };
  }
};

/* ---------- Thống kê cho dashboard giáo viên / nhà nghiên cứu ---------- */
function buildStats(demo) {
  const isDemo = id => /^DEMO/i.test(String(id)), S = rows(ST()).filter(r => !!demo || !isDemo(r[0])), E = rows(EV()), I = rows(IT()), SP = rows(SPK()), now = Date.now(), U = {};
  S.forEach(r => { U[String(r[0])] = { id: String(r[0]), cls: r[1], grp: r[2], t0: null, place: null, lv: null, ses: 0, acc: [], secs: 0, co: 0, q: {}, qs: {}, act: [], sess: [], first: {}, talk: 0, sp: [], li: [], sk: {} }; });
  E.forEach(r => {
    const u = U[String(r[1])]; if (!u) return; const t = T(r[0]), ty = r[4];
    if (ty == 'login' && u.t0 === null) u.t0 = t;
    if (ty == 'place') u.place = +r[6];
    if (ty == 'level') u.lv = +r[6];
    if (ty == 'session') { u.ses++; u.acc.push(+r[6]); u.secs += +r[7] || 0; u.act.push(t); u.sess.push(t); }
    if (ty == 'coach') { u.co++; u.act.push(t); }
    if (ty == 'quiz') { u.q[r[5]] = +r[6]; try { u.qs[r[5]] = JSON.parse(r[7]); } catch (e) { } }
    if (ty == 'talk') u.talk += +r[6] || 0;
    if (ty == 'shadow') u.talk += +r[7] || 0;
  });
  I.forEach(r => {
    const u = U[String(r[1])]; if (!u || String(r[7]).indexOf('quiz') == 0 || r[7] == 'place') return;
    { const z = u.sk[r[4]] = u.sk[r[4]] || { n: 0, ok: 0 }; z.n++; z.ok += +r[6] == 1 ? 1 : 0; }
    if (r[4] == 's' && r[8] !== '') u.sp.push(+r[8]); if (r[4] == 'l') u.li.push(+r[6] * 100);
    if (r[4] != 'v' || +r[6] != 1) return; const k = r[3]; if (!(k in u.first)) u.first[k] = T(r[0]);
  });
  const list = Object.keys(U).map(k => U[k]), act = list.filter(u => u.t0 !== null);
  const T0 = act.length ? Math.min.apply(null, act.map(u => u.t0)) : now;
  const nw = Math.min(30, Math.floor((now - T0) / (7 * DAY)) + 1), labels = []; for (let w = 0; w < nw; w++) labels.push('T' + (w + 1));
  const mean = a => { a = a.filter(x => x != null && !isNaN(x)); return a.length ? +(a.reduce((s, x) => s + x, 0) / a.length).toFixed(2) : null; };
  const lvOf = u => u.grp == 'TN2' ? Math.min(MAX_LEVEL, Math.floor(u.ses / 2)) : (u.lv != null ? u.lv : u.place);
  // điểm nói: trung bình các giám khảo cho mỗi (học sinh, đợt)
  const spk = {}, diff = [];
  SP.forEach(r => { const k = r[2] + '|' + r[3]; (spk[k] = spk[k] || []).push(+r[8]); });
  const spkU = {}; Object.keys(spk).forEach(k => { const a = spk[k], p = k.split('|'); (spkU[p[1]] = spkU[p[1]] || {})[p[0]] = mean(a); if (a.length >= 2) diff.push(Math.abs(a[0] - a[1])); });
  const retention = (us, f, days, wk) => { const el = us.filter(u => u.t0 !== null && now >= u.t0 + (wk ? wk * 7 : days) * DAY); if (!el.length) return null; const ok = el.filter(u => f(u)).length; return { p: Math.round(ok / el.length * 100), n: el.length }; };
  const groups = {}, series = {};
  GROUPS.forEach(g => {
    const all = list.filter(u => u.grp == g), us = all.filter(u => u.t0 !== null), o = { n: all.length, nAct: us.length };
    o.ses = mean(us.map(u => u.ses)); o.acc = mean(us.flatMap(u => u.acc)); o.lvl = mean(us.map(lvOf));
    o.coach = mean(us.map(u => u.co)); o.min = mean(us.map(u => Math.round(u.secs / 60)));
    o.vocab = mean(us.map(u => Object.keys(u.first).length));
    o.prof = {}; ['l', 's', 'r', 'v', 'g'].forEach(k => { o.prof[k] = mean(us.map(u => u.sk[k] && u.sk[k].n ? u.sk[k].ok / u.sk[k].n * 100 : null)); }); o.prof.w = mean(us.map(u => writeScore(u.id).p));
    o.talk = mean(us.map(u => Math.round(u.talk / 6) / 10)); o.spkacc = mean(us.map(u => mean(u.sp))); o.lisacc = mean(us.map(u => mean(u.li)));
    KEYS.forEach(k => { const has = us.filter(u => k in u.q); o[k] = mean(has.map(u => u.q[k])); o['lis_' + k] = mean(has.map(u => u.qs[k] && u.qs[k].l)); o['read_' + k] = mean(has.map(u => u.qs[k] && u.qs[k].r)); o['n_' + k] = has.length; });
    o.spk = {}; KEYS.forEach(k => { const v = us.map(u => (spkU[k] || {})[u.id]); o.spk[k] = mean(v); });
    o.ret = {
      d7: retention(us, u => u.act.some(t => t >= u.t0 + 7 * DAY), 7), d30: retention(us, u => u.act.some(t => t >= u.t0 + 30 * DAY), 30),
      w4: retention(us, u => u.act.some(t => t >= u.t0 + 21 * DAY && t < u.t0 + 28 * DAY), 0, 4),
      w12: retention(us, u => u.act.some(t => t >= u.t0 + 77 * DAY && t < u.t0 + 84 * DAY), 0, 12),
      w24: retention(us, u => u.act.some(t => t >= u.t0 + 161 * DAY && t < u.t0 + 168 * DAY), 0, 24)
    };
    groups[g] = o;
    const wk = [], vo = [];
    for (let w = 0; w < nw; w++) {
      const a = T0 + w * 7 * DAY, b = a + 7 * DAY;
      wk.push(us.length ? +(us.reduce((s, u) => s + u.sess.filter(t => t >= a && t < b).length, 0) / us.length).toFixed(2) : null);
      vo.push(us.length ? +(us.reduce((s, u) => s + Object.keys(u.first).filter(k => u.first[k] < b).length, 0) / us.length).toFixed(1) : null);
    }
    series[g] = { ses: wk, voc: vo };
  });
  const risk = [], tbl = [];
  act.forEach(u => {
    const last = u.act.length ? Math.max.apply(null, u.act) : u.t0, idle = Math.floor((now - last) / DAY), l3 = u.acc.slice(-3), low = l3.length == 3 && l3.every(a => a < 50);
    tbl.push([u.id, u.cls, u.grp, lvOf(u), u.ses, mean(u.acc), idle]);
    if (u.grp != 'DC' && (idle >= 5 || low)) risk.push({ id: u.id, cls: u.cls, grp: u.grp, level: lvOf(u), idle, why: (idle >= 5 ? 'Vắng ' + idle + ' ngày' : '') + (idle >= 5 && low ? '; ' : '') + (low ? '3 buổi gần nhất <50%' : '') });
  });
  risk.sort((a, b) => b.idle - a.idle);
  return { ver: VER, weights: weights(), groups, weeks: { labels, series }, risk, students: tbl, open: qzOpen(), kappa: 'Cohen kappa: đang nâng cấp', raterDiff: mean(diff) };
}


/* ---------- DỮ LIỆU MINH HỌA cho buổi báo cáo (chạy tay trong trình soạn thảo Apps Script) ----------
   seedDemo(): tạo 9 học sinh DEMO-xx (3 mỗi nhóm) với 5 tuần dữ liệu giả lập. Trang giáo viên chỉ hiện khi tích "Hiện dữ liệu minh họa".
   clearDemo(): xóa toàn bộ dữ liệu DEMO. Dữ liệu này KHÔNG phải học sinh thật, tuyệt đối không đưa vào số liệu nghiên cứu. */
function seedDemo() {
  clearDemo(); let seed = 12345; const rnd = () => (seed = (seed * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff;
  const now = Date.now(), st = ST(), ev = EV(), it = IT(), rc = RC(), wr = WR(), wt = WRT(), ids = Object.keys(IDX).filter(k => IDX[k].lv >= 0 && /^L\d-\d+$/.test(k));
  const EVR = [], ITR = [], STR = [], RCR = [];
  GROUPS.forEach((g, gi) => [1, 2, 3].forEach(n => {
    const id = 'DEMO-' + g + n, cls = 'DEMO' + (gi + 1), t0 = now - 35 * DAY + n * 3600000, base = { l: 0.35, s: 0.55, r: 0.6, v: 0.55, g: 0.5 }, gain = g == 'TN1' ? 0.022 : g == 'TN2' ? 0.012 : 0;
    STR.push([id, cls, g, new Date(t0), '', '']); const S0 = { id, cls, grp: g };
    EVR.push(evRow(S0, 'login')); EVR[EVR.length - 1][0] = new Date(t0); EVR.push(evRow(S0, 'place', '', 1, 60)); EVR[EVR.length - 1][0] = new Date(t0 + 60000);
    if (g == 'DC') { const q = pc => { const r = evRow(S0, 'quiz', 'pre', pc, JSON.stringify({ v: pc, g: pc, l: pc })); r[0] = new Date(t0 + 120000); EVR.push(r); }; q(Math.round(45 + rnd() * 10)); const p = Math.round(47 + rnd() * 10); const r = evRow(S0, 'quiz', 'post', p, JSON.stringify({ v: p, g: p, l: p })); r[0] = new Date(now - 2 * DAY); EVR.push(r); return; }
    let lv = 1, streak = 0, ses = 0;
    for (let w = 0; w < 5; w++) for (let k = 0; k < 3; k++) {
      if (rnd() < 0.15 + (g == 'TN2' ? 0.1 : 0)) continue; const t = t0 + (w * 7 + k * 2 + 1) * DAY, sk = ['l', 's', 'r', 'v', 'g'][Math.floor(rnd() * 5)]; let okc = 0;
      for (let q = 0; q < 5; q++) { const s2 = q < 3 ? sk : ['v', 'g', 'l'][q % 3], p = Math.min(0.95, base[s2] + gain * (ses + (s2 == sk ? 3 : 0))), ok = rnd() < p ? 1 : 0; okc += ok; ITR.push([new Date(t + q * 20000), id, g, ids[Math.floor(rnd() * ids.length)], s2, lv, ok, 'practice', ok ? 100 : 0, '']); }
      const acc = okc * 20; ses++; let r = evRow(S0, 'session', lv, acc, 150 + Math.round(rnd() * 120)); r[0] = new Date(t); EVR.push(r);
      if (g == 'TN1') { if (acc >= 80) { streak++; if (streak >= 3 && lv < MAX_LEVEL) { lv++; streak = 0; } } else streak = 0; r = evRow(S0, 'level', 'minh họa', lv, streak + ',0'); r[0] = new Date(t + 1000); EVR.push(r); const skn = ['l', 's', 'r', 'v', 'g'][ses % 5]; RCR.push([new Date(t - 5000), id, g, lv, skn, 0.6, SKNAME[skn] + ': dữ liệu minh họa', VER, 'tự động']); }
      if (rnd() < 0.5) { r = evRow(S0, 'coach', 'a classmate', 1, 20); r[0] = new Date(t + 5000); EVR.push(r); r = evRow(S0, 'talk', 'coach', 40 + Math.round(rnd() * 60)); r[0] = new Date(t + 6000); EVR.push(r); }
    }
    const pre = Math.round(42 + rnd() * 12), post = Math.round(pre + (g == 'TN1' ? 18 : 9) + rnd() * 6);
    [['pre', pre, t0 + 120000], ['post', post, now - 2 * DAY]].forEach(a => { const r = evRow(S0, 'quiz', a[0], a[1], JSON.stringify({ v: a[1], g: a[1], l: a[1] - 5 })); r[0] = new Date(a[2]); EVR.push(r); });
  }));
  [['DEMO-TN12', 'DEMO1', 'TN1', 'guard', 'write', 3, 'paste'], ['DEMO-TN12', 'DEMO1', 'TN1', 'guard', 'write', 2, 'burst'], ['DEMO-TN12', 'DEMO1', 'TN1', 'aiflag', 'ask_answer', 2, 12], ['DEMO-TN13', 'DEMO1', 'TN1', 'guard', 'learn', 12, 'blur'], ['DEMO-TN22', 'DEMO2', 'TN2', 'guard', 'dict', 1, 'paste']].forEach((a, i) => { const r = evRow({ id: a[0], cls: a[1], grp: a[2] }, a[3], a[4], a[5], a[6]); r[0] = new Date(now - (1 + i % 3) * DAY); EVR.push(r); });
  st.getRange(st.getLastRow() + 1, 1, STR.length, 6).setValues(STR);
  ev.getRange(ev.getLastRow() + 1, 1, EVR.length, 9).setValues(EVR); it.getRange(it.getLastRow() + 1, 1, ITR.length, 10).setValues(ITR); rc.getRange(rc.getLastRow() + 1, 1, RCR.length, 9).setValues(RCR);
  const wr1 = ['DEMO-TN11', 'DEMO-TN21'].map(id => [new Date(now - 3 * DAY), id, id.indexOf('TN1') > 0 ? 'TN1' : 'TN2', 1, WPROMPT[1][0], 'I get up at six. I have breakfast and go to school. (bài mẫu minh họa)', 15, 'Minh họa']);
  wr.getRange(wr.getLastRow() + 1, 1, wr1.length, 8).setValues(wr1); wt.appendRow([new Date(), 'DEMO', 'DEMO-TN11', 'post', 4, 3, 3, 3, 65, 'minh họa']);
  return 'Đã tạo ' + STR.length + ' học sinh DEMO, ' + EVR.length + ' sự kiện, ' + ITR.length + ' câu làm.';
}
function clearDemo() {
  let n = 0; [[ST(), 0], [EV(), 1], [IT(), 1], [RC(), 1], [WR(), 1], [NT(), 1], [WRT(), 2]].forEach(a => { const R = rows(a[0]), runs = []; R.forEach((r, i) => { if (/^DEMO/i.test(String(r[a[1]]))) { const l = runs[runs.length - 1]; if (l && l[0] + l[1] == i) l[1]++; else runs.push([i, 1]); } }); for (let k = runs.length - 1; k >= 0; k--) { a[0].deleteRows(runs[k][0] + 2, runs[k][1]); n += runs[k][1]; } });
  return 'Đã xóa ' + n + ' dòng dữ liệu DEMO.';
}


/* ---------- Xuất dữ liệu nghiên cứu theo khung bảng của AEL Research (không có họ tên học sinh) ---------- */
const GMAP = { TN1: 'EXP-ADAPTIVE', TN2: 'CTRL-FIXED', DC: 'CTRL-NORMAL' };
function putSheet(name, header, data) {
  const t = sh(name, header), n = t.getLastRow(); if (n > 1) t.deleteRows(2, n - 1);
  if (data.length) t.getRange(2, 1, data.length, header.length).setValues(data); return data.length;
}
function aelExport(demo) {
  const keep = id => !!demo || !/^DEMO/i.test(String(id)), iso = x => (x instanceof Date ? x : new Date(x)).toISOString();
  const S = rows(ST()).filter(r => keep(r[0]));
  const out = {};
  out.AEL_Students = putSheet('AEL_Students', ['ResearchCode', 'Class', 'ResearchGroup', 'CreatedAt'], S.map(r => [r[0], r[1], GMAP[r[2]] || r[2], iso(r[3])]));
  const AR = [], TYPE = { pre: 'Entry', post: 'Post', late: 'Delayed' }, SKC = { v: 'V', g: 'G', l: 'L', r: 'R' }; let k = 0;
  rows(EV()).filter(r => r[4] == 'quiz' && keep(r[1])).forEach(r => {
    let by = {}; try { by = JSON.parse(r[7]) || {}; } catch (e) { }
    Object.keys(SKC).forEach(c => { if (by[c] != null && isFinite(+by[c])) AR.push(['AR-' + (++k), r[1], TYPE[r[5]] || r[5], SKC[c], Math.max(0, Math.min(100, +by[c])), 'AUTO', 'N/A', iso(r[0])]); });
  });
  // One record per learner/round/skill. When two raters score the same task,
  // export their mean so the spreadsheet does not count raters as extra learners.
  const ratedRows = (source, skill) => {
    const groups = {};
    source.filter(r => keep(r[2]) && KEYS.indexOf(String(r[3])) >= 0).forEach(r => {
      const score = Number(r[8]); if (!isFinite(score) || score < 0 || score > 100) return;
      const key = String(r[2]) + '|' + String(r[3]);
      const g = groups[key] || (groups[key] = { id: r[2], round: r[3], scores: [], raters: [], dates: [] });
      g.scores.push(score); if (r[1] && g.raters.indexOf(String(r[1])) < 0) g.raters.push(String(r[1])); g.dates.push(r[0]);
    });
    Object.keys(groups).forEach(key => {
      const g = groups[key], mean = g.scores.reduce((a, b) => a + b, 0) / g.scores.length;
      AR.push(['AR-' + (++k), g.id, TYPE[g.round] || g.round, skill, Math.round(mean * 10) / 10,
        g.raters.join('+') || 'RATER_UNKNOWN', 'Yes', iso(g.dates[g.dates.length - 1])]);
    });
  };
  ratedRows(rows(SPK()), 'S');
  ratedRows(rows(WRT()), 'W');
  out.AEL_AssessmentResults = putSheet('AEL_AssessmentResults', ['ResultID', 'ResearchCode', 'AssessmentType', 'SkillCode', 'NormalizedScore', 'RaterID', 'VerifiedByTeacher', 'SubmittedAt'], AR);
  out.AEL_AIRecommendations = putSheet('AEL_AIRecommendations', ['RecID', 'ResearchCode', 'TargetSkill', 'Level', 'Score', 'AlgorithmVersion', 'Explanation_VI', 'Source', 'CreatedAt'],
    rows(RC()).filter(r => keep(r[1])).map((r, i) => ['REC-' + (i + 1), r[1], String(r[4]).toUpperCase(), r[3], +r[5], r[7], r[6], r[8], iso(r[0])]));
  // Research export deliberately excludes free-text chat content. It retains only
  // role/category and the fact that a response existed, preventing accidental PII leakage.
  out.AEL_AIInteractions = putSheet('AEL_AIInteractions', ['InteractionID', 'ResearchCode', 'PromptCategory', 'SanitizedPrompt', 'AIResponseSummary', 'FlaggedByTeacher', 'Timestamp'],
    rows(AL()).filter(r => keep(r[1])).map((r, i) => ['INT-' + (i + 1), r[1], r[3], '[Nội dung hội thoại không xuất trong bộ dữ liệu nghiên cứu]', '[Có phản hồi AI; nội dung không xuất]', r[7] ? 'Yes' : 'No', iso(r[0])]));
  out.AEL_LearningProgress = putSheet('AEL_LearningProgress', ['ResearchCode', 'Sessions', 'Level', 'TalkMinutes'], S.filter(r => r[2] != 'DC').map(r => { const st = state(String(r[0]), r[2]); return [r[0], st.sessions, st.level, st.talkMin]; }));
  return out;
}
