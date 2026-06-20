#!/usr/bin/osascript -l JavaScript
//
// olk.js — JXA dispatcher for Microsoft Outlook (Legacy/Classic) on macOS.
// Invoked by the `olk` Python launcher:  osascript -l JavaScript olk.js <cmd> <jsonParams>
// Always prints a single JSON line: {ok:true,data:...} or {ok:false,error:"..."}.
//

function run(argv) {
  var app = Application('Microsoft Outlook');
  app.includeStandardAdditions = false;
  var cmd = argv[0] || '';
  var p = argv[1] ? JSON.parse(argv[1]) : {};
  try {
    return JSON.stringify({ ok: true, data: dispatch(app, cmd, p) });
  } catch (e) {
    return JSON.stringify({ ok: false, error: (e && e.message) ? e.message : String(e) });
  }
}

// ---- helpers -------------------------------------------------------------

function safe(fn, dflt) {
  try { var v = fn(); return (v === undefined || v === null) ? (dflt === undefined ? null : dflt) : v; }
  catch (e) { return (dflt === undefined ? null : dflt); }
}

function dateStr(d) {
  try { return d ? d.toISOString() : null; } catch (e) { return d ? String(d) : null; }
}

// Map a friendly name to a default folder, else search by name.
function resolveFolder(app, name) {
  if (!name) return app.inbox;
  var key = String(name).toLowerCase();
  var map = {
    'inbox': function () { return app.inbox; },
    'sent': function () { return app.sentItems; },
    'sentitems': function () { return app.sentItems; },
    'drafts': function () { return app.drafts; },
    'draft': function () { return app.drafts; },
    'deleted': function () { return app.deletedItems; },
    'trash': function () { return app.deletedItems; },
    'junk': function () { return app.junkMail; },
    'spam': function () { return app.junkMail; },
    'outbox': function () { return app.outbox; }
  };
  if (map[key]) return map[key]();
  // search custom folders by name
  var hits = app.mailFolders.whose({ name: name })();
  if (hits.length > 0) return hits[0];
  throw new Error('folder not found: ' + name);
}

// Outlook returns email-address values as plain records, so name/address
// are properties (no call parens).
function senderInfo(m) {
  var s = safe(function () { return m.sender(); }, {});
  return { name: (s && s.name) || null, address: (s && s.address) || null };
}

function recipientList(specifierFn) {
  var out = [];
  try {
    var arr = specifierFn();
    for (var i = 0; i < arr.length; i++) {
      var ea = safe(function () { return arr[i].emailAddress(); }, {});
      out.push({ name: (ea && ea.name) || null, address: (ea && ea.address) || null });
    }
  } catch (e) {}
  return out;
}

function msgSummary(m) {
  var s = senderInfo(m);
  return {
    id: safe(function () { return m.id(); }),
    subject: safe(function () { return m.subject(); }, ''),
    from: s.name ? (s.name + ' <' + s.address + '>') : s.address,
    date: dateStr(safe(function () { return m.timeReceived(); }) || safe(function () { return m.timeSent(); })),
    unread: !safe(function () { return m.isRead(); }, true),
    flagged: safe(function () { return m.todoFlag(); }, 'not flagged') !== 'not flagged',
    hasAttachments: safe(function () { return m.attachments().length > 0; }, false)
  };
}

function msgById(app, id) {
  // app-level messages collection supports id lookup
  var m = app.messages.byId(parseInt(id, 10));
  m.id(); // force resolution / throw if missing
  return m;
}

// Pull the n most recent messages from a folder, newest first.
// Collection order is NOT date-sorted, so bulk-fetch received times
// (one Apple event) and pick the newest n indices.
function recentMessages(folder, n) {
  var msgs = folder.messages;
  var dates = msgs.timeReceived();          // single bulk fetch
  // Sent/Drafts items have no received time; fall back to sent time.
  if (dates.length && !dates[0]) {
    var sent = safe(function () { return msgs.timeSent(); }, []);
    for (var j = 0; j < dates.length; j++) if (!dates[j] && sent[j]) dates[j] = sent[j];
  }
  var total = dates.length;
  if (total === 0) return [];
  var idx = [];
  for (var i = 0; i < total; i++) idx.push(i);
  idx.sort(function (a, b) {
    var da = dates[a] ? dates[a].getTime() : 0;
    var db = dates[b] ? dates[b].getTime() : 0;
    return db - da;                          // newest first
  });
  var take = Math.min(n, total);
  var out = [];
  for (var k = 0; k < take; k++) out.push(msgSummary(msgs[idx[k]]));
  return out;
}

// ---- commands ------------------------------------------------------------

function dispatch(app, cmd, p) {
  switch (cmd) {

    case 'accounts': {
      var out = [];
      var kinds = ['exchangeAccounts', 'imapAccounts', 'pop3Accounts'];
      for (var k = 0; k < kinds.length; k++) {
        var acc = safe(function () { return app[kinds[k]](); }, []);
        for (var i = 0; i < acc.length; i++) {
          out.push({
            type: kinds[k].replace('Accounts', ''),
            name: safe(function () { return acc[i].name(); }),
            email: safe(function () { return acc[i].emailAddress(); })
          });
        }
      }
      return out;
    }

    case 'folders': {
      var fs = app.mailFolders();
      var out = [];
      for (var i = 0; i < fs.length; i++) {
        out.push({
          name: safe(function () { return fs[i].name(); }),
          unread: safe(function () { return fs[i].unreadCount(); })
        });
      }
      return out;
    }

    case 'list': {
      var folder = resolveFolder(app, p.folder);
      var n = p.n || 20;
      var items = recentMessages(folder, n);
      if (p.unread) items = items.filter(function (x) { return x.unread; });
      return items;
    }

    case 'read': {
      var m = msgById(app, p.id);
      var s = senderInfo(m);
      return {
        id: safe(function () { return m.id(); }),
        subject: safe(function () { return m.subject(); }, ''),
        from: s,
        to: recipientList(function () { return m.toRecipients(); }),
        cc: recipientList(function () { return m.ccRecipients(); }),
        date: dateStr(safe(function () { return m.timeReceived(); })),
        unread: !safe(function () { return m.isRead(); }, true),
        body: safe(function () { return m.plainTextContent(); }, ''),
        attachments: safe(function () {
          var a = m.attachments(), r = [];
          for (var i = 0; i < a.length; i++) r.push(a[i].name());
          return r;
        }, [])
      };
    }

    case 'search': {
      var folder = resolveFolder(app, p.folder);
      var q = p.query || '';
      var n = p.n || 20;
      var hits = folder.messages.whose({
        _or: [{ subject: { _contains: q } }, { content: { _contains: q } }]
      })();
      var out = [];
      for (var i = hits.length - 1; i >= 0 && out.length < n; i--) {
        out.push(msgSummary(hits[i]));
      }
      return out;
    }

    // NOTE: send/reply are handled in the Python launcher via AppleScript —
    // JXA cannot instantiate outgoing messages on this Outlook build.

    case 'delete': {
      var m = msgById(app, p.id);
      m.delete();   // moves to Deleted Items
      return { deleted: p.id };
    }

    case 'move': {
      var m = msgById(app, p.id);
      var dest = resolveFolder(app, p.to);
      app.move(m, { to: dest });
      return { moved: p.id, to: p.to };
    }

    case 'mark': {
      var m = msgById(app, p.id);
      m.isRead = (p.state === 'read');
      return { id: p.id, read: (p.state === 'read') };
    }

    case 'flag': {
      var m = msgById(app, p.id);
      m.todoFlag = (p.state === 'off') ? 'not flagged' : 'not completed';
      return { id: p.id, flagged: p.state !== 'off' };
    }

    default:
      throw new Error('unknown command: ' + cmd);
  }
}
