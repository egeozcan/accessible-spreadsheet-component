import type { Message } from '../messages.js';

/** Comments: their card, the list of all, what cells and menus say. */
export interface CommentStrings {
  /** The author without a `currentUser` */
  author: Message;
  /** Entry of the Insert menu and the cell menu of a cell without one */
  addMenu: Message;
  openMenu: Message;
  allMenu: Message;
  next: Message;
  previous: Message;
  removeMenu: Message;
  onlyOwn: Message;

  mark: Message;
  markReplies: Message;
  /** For a cell where several people began a thread */
  markMore: Message;
  markResolved: Message;
  has: Message;
  hasKeys: Message;
  described: Message;

  cardTitle: Message;
  newTitle: Message;
  list: Message;
  edited: Message;
  resolved: Message;
  orphan: Message;
  edit: Message;
  editBy: Message;
  remove: Message;
  removeBy: Message;
  resolve: Message;
  resolveBy: Message;
  reopen: Message;
  reopenBy: Message;
  replyTo: Message;
  threadBy: Message;
  commentField: Message;
  replyField: Message;
  editField: Message;
  sendHint: Message;
  sendComment: Message;
  sendReply: Message;
  save: Message;
  cancel: Message;
  close: Message;

  empty: Message;
  tooLong: Message;
  full: Message;
  notSaved: Message;
  /** The page kept the comments of pasted cells out */
  notPasted: Message;
  added: Message;
  replied: Message;
  saved: Message;
  removed: Message;
  removedThread: Message;
  /** Several cells at once */
  removedMany: Message;
  resolvedNow: Message;
  reopenedNow: Message;
  goneMeanwhile: Message;
  deletedMeanwhile: Message;
  keptDraft: Message;
  /** `reason`: "Ana deleted row 3" */
  draftLost: Message;
  /** A co-editor's, on the active cell */
  arrived: Message;
  /** For undo and redo */
  named: Message;

  listTitle: Message;
  show: Message;
  showOpen: Message;
  showResolved: Message;
  showAll: Message;
  none: Message;
  threads: Message;
  threadsShown: Message;
  replies: Message;
  moreReplies: Message;
  position: Message;
  hidden: Message;
  hiddenColumn: Message;
}

export const commentsEn: CommentStrings = {
  author: 'Author',
  addMenu: 'Add comment…',
  openMenu: { one: 'Open comment…', other: 'Open {count} comments…' },
  allMenu: 'All comments…',
  next: 'Next comment',
  previous: 'Previous comment',
  removeMenu: 'Delete comments',
  onlyOwn: 'You can only delete your own comments',

  mark: 'comment by {name}',
  markReplies: { one: 'comment by {name}, {count} reply', other: 'comment by {name}, {count} replies' },
  markMore: { one: '{count} comment', other: '{count} comments' },
  markResolved: '{text}, resolved',
  has: { one: 'has {count} comment', other: 'has {count} comments' },
  hasKeys: { one: 'has {count} comment, {keys} opens it', other: 'has {count} comments, {keys} opens them' },
  described: { one: '{count} comment, by {name}', other: '{count} comments, the last by {name}' },

  cardTitle: 'Comments on {ref}',
  newTitle: 'New comment on {ref}',
  list: 'Comments',
  edited: 'edited {time}',
  resolved: 'Resolved',
  orphan: 'Reply to a deleted comment',
  edit: 'Edit',
  editBy: 'Edit comment by {name}',
  remove: 'Delete',
  removeBy: 'Delete comment by {name}',
  resolve: 'Resolve',
  resolveBy: 'Resolve thread by {name}',
  reopen: 'Reopen',
  reopenBy: 'Reopen thread by {name}',
  replyTo: 'Reply to',
  threadBy: 'Thread by {name}: {text}',
  commentField: 'Comment',
  replyField: 'Reply',
  editField: 'Comment by {name}',
  sendHint: 'Ctrl+Enter sends it',
  sendComment: 'Add comment',
  sendReply: 'Send reply',
  save: 'Save',
  cancel: 'Cancel',
  close: 'Close',

  empty: 'Write something first',
  tooLong: 'A comment can have at most {max} characters',
  full: 'This sheet has as many comments as it can have',
  notSaved: 'The change was not made',
  notPasted: 'Comments were not pasted',
  added: 'Comment added',
  replied: 'Reply added',
  saved: 'Comment changed',
  removed: 'Comment deleted',
  removedThread: { one: 'Comment and {count} reply deleted', other: 'Comment and {count} replies deleted' },
  removedMany: { one: '{count} comment deleted', other: '{count} comments deleted' },
  resolvedNow: 'Thread resolved',
  reopenedNow: 'Thread open again',
  goneMeanwhile: 'The comment was deleted meanwhile. Your text is in the field below',
  deletedMeanwhile: 'Someone deleted a comment here',
  keptDraft: 'Your unsent comment on {ref} is kept',
  draftLost: 'Your unsent comment on {ref} is lost: {reason}',
  arrived: '{name} commented on {ref}: {text}',
  named: 'comment on {ref}',

  listTitle: 'All comments',
  show: 'Show',
  showOpen: 'Open',
  showResolved: 'Resolved',
  showAll: 'Open and resolved',
  none: 'There are none',
  threads: { one: '{count} thread', other: '{count} threads' },
  threadsShown: 'The first {shown} of {count} threads',
  replies: { one: '{count} reply', other: '{count} replies' },
  moreReplies: { one: '{count} more reply', other: '{count} more replies' },
  position: 'Comment {index} of {count}',
  hidden: '{ref} is in a hidden row',
  hiddenColumn: '{ref} is in a hidden column',
};

export const commentsTr: CommentStrings = {
  author: 'Yazar',
  addMenu: 'Yorum ekle…',
  openMenu: { one: 'Yorumu aç…', other: '{count} yorumu aç…' },
  allMenu: 'Tüm yorumlar…',
  next: 'Sonraki yorum',
  previous: 'Önceki yorum',
  removeMenu: 'Yorumları sil',
  onlyOwn: 'Yalnızca kendi yorumlarınızı silebilirsiniz',

  mark: 'yorum, yazan: {name}',
  markReplies: { one: 'yorum, yazan: {name}, {count} yanıt', other: 'yorum, yazan: {name}, {count} yanıt' },
  markMore: { one: '{count} yorum', other: '{count} yorum' },
  markResolved: '{text}, çözüldü',
  has: { one: '{count} yorum var', other: '{count} yorum var' },
  hasKeys: { one: '{count} yorum var, {keys} açar', other: '{count} yorum var, {keys} açar' },
  described: { one: '{count} yorum, yazan: {name}', other: '{count} yorum, sonuncuyu yazan: {name}' },

  cardTitle: '{ref} hücresindeki yorumlar',
  newTitle: '{ref} hücresine yeni yorum',
  list: 'Yorumlar',
  edited: 'düzenlendi: {time}',
  resolved: 'Çözüldü',
  orphan: 'Silinmiş bir yoruma yanıt',
  edit: 'Düzenle',
  editBy: 'Yorumu düzenle, yazan: {name}',
  remove: 'Sil',
  removeBy: 'Yorumu sil, yazan: {name}',
  resolve: 'Çözüldü olarak işaretle',
  resolveBy: 'Konuyu çözüldü olarak işaretle, başlatan: {name}',
  reopen: 'Yeniden aç',
  reopenBy: 'Konuyu yeniden aç, başlatan: {name}',
  replyTo: 'Yanıtlanan konu',
  threadBy: 'Başlatan {name}: {text}',
  commentField: 'Yorum',
  replyField: 'Yanıt',
  editField: 'Yorum, yazan: {name}',
  sendHint: 'Ctrl+Enter gönderir',
  sendComment: 'Yorum ekle',
  sendReply: 'Yanıtı gönder',
  save: 'Kaydet',
  cancel: 'İptal',
  close: 'Kapat',

  empty: 'Önce bir şey yazın',
  tooLong: 'Bir yorum en çok {max} karakter olabilir',
  full: 'Bu sayfada olabilecek en çok sayıda yorum var',
  notSaved: 'Değişiklik yapılmadı',
  notPasted: 'Yorumlar yapıştırılmadı',
  added: 'Yorum eklendi',
  replied: 'Yanıt eklendi',
  saved: 'Yorum değiştirildi',
  removed: 'Yorum silindi',
  removedThread: { one: 'Yorum ve {count} yanıt silindi', other: 'Yorum ve {count} yanıt silindi' },
  removedMany: { one: '{count} yorum silindi', other: '{count} yorum silindi' },
  resolvedNow: 'Konu çözüldü olarak işaretlendi',
  reopenedNow: 'Konu yeniden açıldı',
  goneMeanwhile: 'Yorum bu arada silindi. Metniniz aşağıdaki alanda',
  deletedMeanwhile: 'Buradaki bir yorum başkası tarafından silindi',
  keptDraft: '{ref} hücresi için gönderilmemiş yorumunuz saklandı',
  draftLost: '{ref} hücresi için gönderilmemiş yorumunuz kayboldu: {reason}',
  arrived: '{name}, {ref} hücresine yorum yazdı: {text}',
  named: '{ref} hücresindeki yorum',

  listTitle: 'Tüm yorumlar',
  show: 'Göster',
  showOpen: 'Açık',
  showResolved: 'Çözülmüş',
  showAll: 'Açık ve çözülmüş',
  none: 'Hiç yok',
  threads: { one: '{count} konu', other: '{count} konu' },
  threadsShown: '{count} konudan ilk {shown} tanesi',
  replies: { one: '{count} yanıt', other: '{count} yanıt' },
  moreReplies: { one: '{count} yanıt daha', other: '{count} yanıt daha' },
  position: 'Yorum {index} / {count}',
  hidden: '{ref} gizli bir satırda',
  hiddenColumn: '{ref} gizli bir sütunda',
};
