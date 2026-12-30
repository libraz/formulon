#include "threaded_comment.h"

#include <array>
#include <chrono>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "sheet.h"
#include "sheet_index_error.h"
#include "utils/date_time.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/index_sort.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "utils/utf8_length.h"
#include "workbook.h"

namespace formulon {
namespace {

// The legacy-note text Excel writes for a thread in each UI locale: a heading, the lead-in before the opening
// comment and the lead-in before each reply. Line breaks are LF here; the writer stores them as CRLF.
struct StubWords {
  std::string_view head;
  std::string_view comment;
  std::string_view reply;
};

// Indexed by `ExcelLocale`.
constexpr std::array<StubWords, 14> kStubWords = {{
    {"[スレッド化されたコメント]\n\n使用している Excel "
     "のバージョンでは、このスレッド化されたコメントを表示できますが、新しいバージョンの Excel "
     "でファイルを開いた場合はコメントに対する編集がすべて削除されます。詳細: "
     "https://go.microsoft.com/fwlink/?linkid=870924\n\n",
     "コメント:\n    ", "\n返信:\n"},  // kJaJP
    {"[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it "
     "will get removed if the file is opened in a newer version of Excel. Learn more: "
     "https://go.microsoft.com/fwlink/?linkid=870924\n\n",
     "Comment:\n    ", "\nReply:\n    "},  // kEnUS
    {"[Kommentarthread]\n\nIhre Version von Excel gestattet Ihnen das Lesen dieses Kommentarthreads. Jegliche "
     "Bearbeitungen daran werden jedoch entfernt, wenn die Datei in einer neueren Version von Excel geöffnet wird. "
     "Weitere Informationen: https://go.microsoft.com/fwlink/?linkid=870924.\n\n",
     "Kommentar:\n    ", "\nAntwort:\n    "},  // kDeDE
    {"[Commentaire à thread]\n\nVotre version d’Excel vous permet de lire ce commentaire à thread. Toutefois, les "
     "modifications qui y sont apportées seront supprimées si le fichier est ouvert dans une version plus récente "
     "d’Excel. En savoir plus : https://go.microsoft.com/fwlink/?linkid=870924\n\n",
     "Commentaire :\n    ", "\nRéponse :\n    "},  // kFrFR
    {"[线程批注]\n\n你的Excel版本可读取此线程批注; "
     "但如果在更新版本的Excel中打开文件，则对批注所作的任何改动都将被删除。了解详细信息: "
     "https://go.microsoft.com/fwlink/?linkid=870924\n\n",
     "注释:\n    ", "\n答复:\n    "},  // kZhCN
    {"[스레드 댓글]\n\n사용 중인 버전의 Excel에서 이 스레드 댓글을 읽을 수 있지만 파일을 이후 버전의 Excel에서 열면 "
     "편집 내용이 모두 제거됩니다. 자세한 정보: https://go.microsoft.com/fwlink/?linkid=870924.\n\n",
     "댓글:\n    ", "\n답글:\n    "},  // kKoKR
    {"[ข้อคิดเห็นแบบเธรด]\n\nExcel เวอร์ชันของคุณช่วยให้คุณสามารถอ่านข้อคิดเห็นแบบเธรดนี้ อย่างไรก็ตาม การแก้ไขใดๆ "
     "จะได้รับการเอาออกถ้าไฟล์ถูกเปิดใน Excel เวอร์ชันใหม่กว่า เรียนรู้เพิ่มเติม: https://go.microsoft.com/fwlink/?linkid=870924\n\n",
     "ข้อคิดเห็น:\n    ", "\nตอบกลับ:\n    "},  // kThTH
    {"[Comentario encadenado]\n\nSu versión de Excel le permite leer este comentario encadenado; sin embargo, las "
     "ediciones que se apliquen se quitarán si el archivo se abre en una versión más reciente de Excel. Más "
     "información: https://go.microsoft.com/fwlink/?linkid=870924\n\n",
     "Comentario:\n    ", "\nRespuesta:\n    "},  // kEsES
    {"[Comentario encadenado]\n\nTu versión de Excel te permite leer este comentario encadenado; sin embargo, las "
     "ediciones que se apliquen se quitarán si el archivo se abre en una versión más reciente de Excel. Más "
     "información: https://go.microsoft.com/fwlink/?linkid=870924\n\n",
     "Comentario:\n    ", "\nRespuesta:\n    "},  // kEsMX
    {"[Comentário encadeado]\n\nSua versão do Excel permite que você leia este comentário encadeado, no entanto, as "
     "edições serão removidas se o arquivo for aberto em uma versão mais recente do Excel. Saiba mais: "
     "https://go.microsoft.com/fwlink/?linkid=870924\n\n",
     "Comentário:\n    ", "\nResponder:\n    "},  // kPtBR
    {"[Цепочка примечаний]\n\nВаша версия Excel позволяет прочитать эту цепочку примечаний, но если открыть файл в "
     "более поздней версии Excel, все внесенные в нее изменения будут удалены. Подробнее: "
     "https://go.microsoft.com/fwlink/?linkid=870924\n\n",
     "Комментарий:\n    ", "\nОтветить:\n    "},  // kRuRU
    {"[對話串註解]\n\n您的 Excel 版本可讓您讀取此對話串註解; 但若以較新的 Excel "
     "版本開啟此檔案，將會移除對它進行的所有編輯。深入了解: https://go.microsoft.com/fwlink/?linkid=870924。\n\n",
     "註解:\n    ", "\n回覆:\n    "},  // kZhTW
    {"[Commento in thread]\n\nLa versione di Excel in uso consente di leggere questo commento in thread, ma tutte le "
     "modifiche a esso apportate verranno rimosse se il file viene aperto in una versione più recente di Excel. "
     "Ulteriori informazioni: https://go.microsoft.com/fwlink/?linkid=870924\n\n",
     "Commento:\n", "\nRispondi:\n"},  // kItIT
    {"[Opmerkingenthread]\n\nU kunt deze opmerkingenthread lezen in uw versie van Excel. Eventuele wijzigingen aan de "
     "thread gaan echter verloren als het bestand wordt geopend in een nieuwere versie van Excel. Meer informatie: "
     "https://go.microsoft.com/fwlink/?linkid=870924\n\n",
     "Opmerking:\n    ", "\nBeantwoorden:\n    "},  // kNlNL
}};

// The uppercase spelling Excel writes; `id` is a well-formed GUID in either case.
std::string CanonicalGuid(std::string_view id) {
  return strings::to_ascii_upper(id);
}

// Out of line so the string building is emitted once rather than at every validation site.
// The context is `key="value"`, caller text verbatim; an empty `value` is `key=`.
[[gnu::noinline]] Error Refuse(FormulonErrorCode code, std::string_view message, std::string_view key,
                               std::string_view value) {
  std::string detail(key);
  detail += '=';
  if (!value.empty()) {
    detail += '"';
    detail.append(value);
    detail += '"';
  }
  return make_error(code, std::string(message), std::move(detail));
}

Error Invalid(std::string_view message, std::string_view key, std::string_view value) {
  return Refuse(FormulonErrorCode::kInvalidArgument, message, key, value);
}

// The listed person whose id is `id` (ASCII case-insensitive), or null.
const Person* FindPerson(const std::vector<Person>& persons, std::string_view id) noexcept {
  for (const Person& p : persons) {
    if (strings::case_insensitive_eq(p.id, id)) {
      return &p;
    }
  }
  return nullptr;
}

// Rewrites `id` to the listed spelling of its person; `kNotFound` when nobody is listed under it.
Expected<void, Error> BindPerson(const std::vector<Person>& persons, std::string& id, std::string_view key,
                                 std::string_view what) {
  const Person* person = FindPerson(persons, id);
  if (person == nullptr) {
    return Refuse(FormulonErrorCode::kNotFound, what, key, id);
  }
  id = person->id;
  return Expected<void, Error>::Ok();
}

// splitmix64 finaliser: a bijective 64-bit mix.
std::uint64_t Mix(std::uint64_t x) noexcept {
  x += 0x9E3779B97F4A7C15ULL;
  x = (x ^ (x >> 30U)) * 0xBF58476D1CE4E5B9ULL;
  x = (x ^ (x >> 27U)) * 0x94D049BB133111EBULL;
  return x ^ (x >> 31U);
}

std::uint64_t ClockSeed(const date_time::CivilTime& t) noexcept {
  std::uint64_t seed = static_cast<std::uint64_t>(static_cast<std::int64_t>(t.date.y));
  for (const unsigned field : {t.date.m, t.date.d, t.time.h, t.time.m, t.time.s}) {
    seed = Mix(seed ^ field);
  }
  return seed;
}

// `{XXXXXXXX-XXXX-4XXX-YXXX-XXXXXXXXXXXX}` (a version-4 layout) from two 64-bit words.
std::string FormatGuid(std::uint64_t high, std::uint64_t low) {
  high = (high & ~0xF000ULL) | 0x4000ULL;
  low = (low & ~(0xC000ULL << 48U)) | (0x8000ULL << 48U);
  std::string out = "{";
  for (int nibble = 0; nibble < 32; ++nibble) {
    if (nibble == 8 || nibble == 12 || nibble == 16 || nibble == 20) {
      out.push_back('-');
    }
    const std::uint64_t word = nibble < 16 ? high : low;
    out.push_back(strings::hex_digit_upper(static_cast<unsigned>((word >> (60 - 4 * (nibble % 16))) & 0xFU)));
  }
  out.push_back('}');
  return out;
}

// `YYYY-MM-DDTHH:MM:SS.00`, the `dT` form.
std::string FormatStamp(const date_time::CivilTime& t) {
  const auto two = [](std::string& out, unsigned value) {
    out.push_back(static_cast<char>('0' + value / 10U % 10U));
    out.push_back(static_cast<char>('0' + value % 10U));
  };
  const unsigned year = static_cast<unsigned>(t.date.y);
  std::string out;
  two(out, year / 100U);
  two(out, year);
  out.push_back('-');
  two(out, t.date.m);
  out.push_back('-');
  two(out, t.date.d);
  out.push_back('T');
  two(out, t.time.h);
  out.push_back(':');
  two(out, t.time.m);
  out.push_back(':');
  two(out, t.time.s);
  out.append(".00");
  return out;
}

Expected<void, Error> ValidateText(std::string_view text, std::vector<Mention>& mentions,
                                   const std::vector<Person>& persons) {
  const std::uint64_t units = utf16_units_in(text);
  for (Mention& m : mentions) {
    if (!is_threaded_comment_guid(m.mention_id)) {
      return Invalid("mentions.mention_id is not a GUID", "mentions.mention_id", m.mention_id);
    }
    m.mention_id = CanonicalGuid(m.mention_id);
    RETURN_IF_ERROR(
        BindPerson(persons, m.person_id, "mentions.person_id", "mentions.person_id names an unknown person"));
    const std::uint64_t end = static_cast<std::uint64_t>(m.start) + m.length;
    if (end > units) {
      return make_error(FormulonErrorCode::kInvalidArgument, "mentions.end lies outside the text",
                        "mentions.end=" + std::to_string(end) + " count=" + std::to_string(units));
    }
  }
  return Expected<void, Error>::Ok();
}

Expected<Sheet*, Error> SheetAt(Workbook& wb, std::size_t sheet) {
  if (sheet >= wb.sheet_count()) {
    return sheet_index_out_of_range(sheet, wb.sheet_count());
  }
  return &wb.sheet(sheet);
}

}  // namespace

bool is_threaded_comment_guid(std::string_view s) noexcept {
  if (s.size() != 38U || s.front() != '{' || s.back() != '}') {
    return false;
  }
  for (std::size_t i = 1; i + 1 < s.size(); ++i) {
    const bool dash = i == 9U || i == 14U || i == 19U || i == 24U;
    if (dash ? s[i] != '-' : strings::hex_digit_value(s[i]) < 0) {
      return false;
    }
  }
  return true;
}

bool is_threaded_comment_timestamp(std::string_view s) noexcept {
  constexpr std::string_view kShape = "dddd-dd-ddTdd:dd:dd.dd";
  if (s.size() != kShape.size()) {
    return false;
  }
  for (std::size_t i = 0; i < s.size(); ++i) {
    if (kShape[i] == 'd' ? !strings::is_ascii_digit(s[i]) : s[i] != kShape[i]) {
      return false;
    }
  }
  return true;
}

std::size_t find_threaded_comment(const std::vector<ThreadedComment>& list, std::string_view id) noexcept {
  for (std::size_t i = 0; i < list.size(); ++i) {
    if (strings::case_insensitive_eq(list[i].id, id)) {
      return i;
    }
  }
  return list.size();
}

std::size_t find_thread_at(const std::vector<ThreadedComment>& list, std::uint32_t row, std::uint32_t col) noexcept {
  for (std::size_t i = 0; i < list.size(); ++i) {
    if (list[i].parent_id.empty() && list[i].row == row && list[i].col == col) {
      return i;
    }
  }
  return list.size();
}

std::vector<std::size_t> thread_replies_in_save_order(const std::vector<ThreadedComment>& list, std::size_t root) {
  std::vector<std::size_t> replies;
  for (std::size_t i = 0; i < list.size(); ++i) {
    if (strings::case_insensitive_eq(list[i].parent_id, list[root].id)) {
      replies.push_back(i);
    }
  }
  sort_replies_for_save(list, replies);
  return replies;
}

void sort_replies_for_save(const std::vector<ThreadedComment>& list, std::vector<std::size_t>& replies) {
  sort_by_index(replies, [&list](std::size_t a, std::size_t b) {
    const ThreadedComment& x = list[a];
    const ThreadedComment& y = list[b];
    return x.created != y.created ? x.created < y.created : x.id < y.id;
  });
}

std::string threaded_comment_stub_text(const std::vector<ThreadedComment>& list, std::size_t root,
                                       const std::vector<std::size_t>& replies, ExcelLocale locale) {
  const StubWords& words = kStubWords.at(static_cast<std::size_t>(locale));
  std::string out(words.head);
  out.append(words.comment);
  out.append(list[root].text);
  for (const std::size_t index : replies) {
    out.append(words.reply);
    out.append(list[index].text);
  }
  return out;
}

Expected<void, Error> Workbook::add_person(Person person) {
  if (person.id.empty()) {
    do {
      person.id = next_threaded_comment_guid();
    } while (FindPerson(persons_, person.id) != nullptr);
  }
  if (!is_threaded_comment_guid(person.id)) {
    return Invalid("id is not a GUID", "id", person.id);
  }
  person.id = CanonicalGuid(person.id);
  if (FindPerson(persons_, person.id) != nullptr) {
    return Refuse(FormulonErrorCode::kAlreadyExists, "id already listed", "id", person.id);
  }
  if (person.display_name.empty()) {
    return make_error(FormulonErrorCode::kInvalidArgument, "display_name is empty", "display_name=");
  }
  persons_.push_back(std::move(person));
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::remove_person(std::string_view id) {
  const Person* person = FindPerson(persons_, id);
  if (person == nullptr) {
    return Refuse(FormulonErrorCode::kNotFound, "no such person", "id", id);
  }
  const std::size_t index = static_cast<std::size_t>(person - persons_.data());
  for (std::size_t s = 0; s < sheet_count(); ++s) {
    for (const ThreadedComment& c : sheet(s).threaded_comments()) {
      bool referenced = strings::case_insensitive_eq(c.person_id, id);
      for (const Mention& m : c.mentions) {
        referenced = referenced || strings::case_insensitive_eq(m.person_id, id);
      }
      if (referenced) {
        return Refuse(FormulonErrorCode::kPreconditionFailed, "a threaded comment still names this person", "id", id);
      }
    }
  }
  persons_.erase(persons_.begin() + static_cast<std::ptrdiff_t>(index));
  return Expected<void, Error>::Ok();
}

std::string Workbook::next_threaded_comment_guid() {
  if (!guid_seed_.has_value()) {
    // A pinned clock makes the sequence reproducible; otherwise the host clock and this workbook's address seed it.
    guid_seed_ = pinned_now_.has_value()
                     ? ClockSeed(*pinned_now_)
                     : Mix(static_cast<std::uint64_t>(std::chrono::system_clock::now().time_since_epoch().count()) ^
                           static_cast<std::uint64_t>(reinterpret_cast<std::uintptr_t>(this)));
  }
  const std::uint64_t high = Mix(*guid_seed_ ^ ++guid_sequence_);
  const std::uint64_t low = Mix(high ^ *guid_seed_);
  return FormatGuid(high, low);
}

void Workbook::fill_mention_ids(std::vector<Mention>& mentions) {
  for (Mention& m : mentions) {
    if (m.mention_id.empty()) {
      m.mention_id = next_threaded_comment_guid();
    }
  }
}

Expected<std::string, Error> Workbook::add_threaded_comment(std::size_t sheet_index, ThreadedComment comment) {
  ASSIGN_OR_RETURN(Sheet * target, SheetAt(*this, sheet_index));
  std::vector<ThreadedComment>& list = target->mutable_threaded_comments();
  if (comment.id.empty()) {
    do {
      comment.id = next_threaded_comment_guid();
    } while (find_threaded_comment(list, comment.id) != list.size());
  }
  if (!is_threaded_comment_guid(comment.id)) {
    return Invalid("id is not a GUID", "id", comment.id);
  }
  comment.id = CanonicalGuid(comment.id);
  if (find_threaded_comment(list, comment.id) != list.size()) {
    return Refuse(FormulonErrorCode::kAlreadyExists, "id already used on this sheet", "id", comment.id);
  }
  RETURN_IF_ERROR(BindPerson(persons_, comment.person_id, "person_id", "person_id is not in the person list"));
  if (comment.created.empty()) {
    comment.created = FormatStamp(pinned_now_.has_value() ? *pinned_now_ : date_time::host_utc_civil_time());
  } else if (comment.created.back() == 'Z') {
    comment.created.pop_back();
  }
  if (!is_threaded_comment_timestamp(comment.created)) {
    return Invalid("created is not YYYY-MM-DDTHH:MM:SS.ss", "created", comment.created);
  }
  fill_mention_ids(comment.mentions);
  RETURN_IF_ERROR(ValidateText(comment.text, comment.mentions, persons_));

  std::size_t insert_at = list.size();
  if (comment.parent_id.empty()) {
    if (!Sheet::coord_in_grid(comment.row, comment.col)) {
      return make_error(FormulonErrorCode::kInvalidArgument, "row and col lie outside the grid",
                        "row=" + std::to_string(comment.row) + " col=" + std::to_string(comment.col));
    }
    if (find_thread_at(list, comment.row, comment.col) != list.size()) {
      return make_error(FormulonErrorCode::kAlreadyExists, "cell already has a thread",
                        "row=" + std::to_string(comment.row) + " col=" + std::to_string(comment.col));
    }
    for (const CellComment& note : target->comments()) {
      if (note.row == comment.row && note.col == comment.col) {
        return make_error(FormulonErrorCode::kAlreadyExists, "cell already has a note",
                          "row=" + std::to_string(comment.row) + " col=" + std::to_string(comment.col));
      }
    }
  } else {
    const std::size_t root = find_threaded_comment(list, comment.parent_id);
    if (root == list.size() || !list[root].parent_id.empty()) {
      return Invalid("parent_id is not a thread on this sheet", "parent_id", comment.parent_id);
    }
    comment.parent_id = list[root].id;
    comment.row = list[root].row;
    comment.col = list[root].col;
    comment.done = false;
    insert_at = root + 1U;
    for (std::size_t i = insert_at; i < list.size(); ++i) {
      if (strings::case_insensitive_eq(list[i].parent_id, comment.parent_id)) {
        insert_at = i + 1U;
      }
    }
  }
  std::string id = comment.id;
  list.insert(list.begin() + static_cast<std::ptrdiff_t>(insert_at), std::move(comment));
  return id;
}

Expected<void, Error> Workbook::edit_threaded_comment(std::size_t sheet_index, std::string_view id, std::string text,
                                                      std::vector<Mention> mentions) {
  ASSIGN_OR_RETURN(Sheet * target, SheetAt(*this, sheet_index));
  std::vector<ThreadedComment>& list = target->mutable_threaded_comments();
  const std::size_t index = find_threaded_comment(list, id);
  if (index == list.size()) {
    return Refuse(FormulonErrorCode::kNotFound, "no such comment", "id", id);
  }
  fill_mention_ids(mentions);
  RETURN_IF_ERROR(ValidateText(text, mentions, persons_));
  list[index].text = std::move(text);
  list[index].mentions = std::move(mentions);
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::set_thread_resolved(std::size_t sheet_index, std::string_view thread_id, bool done) {
  ASSIGN_OR_RETURN(Sheet * target, SheetAt(*this, sheet_index));
  std::vector<ThreadedComment>& list = target->mutable_threaded_comments();
  const std::size_t index = find_threaded_comment(list, thread_id);
  if (index == list.size()) {
    return Refuse(FormulonErrorCode::kNotFound, "no comment with this id", "id", thread_id);
  }
  if (!list[index].parent_id.empty()) {
    return Invalid("id names a reply, not a thread", "id", thread_id);
  }
  list[index].done = done;
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::remove_threaded_comment(std::size_t sheet_index, std::string_view id) {
  ASSIGN_OR_RETURN(Sheet * target, SheetAt(*this, sheet_index));
  std::vector<ThreadedComment>& list = target->mutable_threaded_comments();
  const std::size_t index = find_threaded_comment(list, id);
  if (index == list.size()) {
    return Refuse(FormulonErrorCode::kNotFound, "no such comment", "id", id);
  }
  target->keep_used_rows();
  if (!list[index].parent_id.empty()) {
    list.erase(list.begin() + static_cast<std::ptrdiff_t>(index));
    return Expected<void, Error>::Ok();
  }
  const std::string root_id = list[index].id;
  std::vector<ThreadedComment> kept;
  kept.reserve(list.size());
  for (ThreadedComment& c : list) {
    if (!strings::case_insensitive_eq(c.id, root_id) && !strings::case_insensitive_eq(c.parent_id, root_id)) {
      kept.push_back(std::move(c));
    }
  }
  list = std::move(kept);
  return Expected<void, Error>::Ok();
}

}  // namespace formulon
