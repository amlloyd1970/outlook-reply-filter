Office.onReady();

const BLOCKED_ADDRESSES = [
  "clientcentralnotifications@yardi.com"
];

async function onComposeStart(event) {
  const item = Office.context.mailbox.item;

  await Promise.all([
    filterField(item.to),
    filterField(item.cc),
    filterField(item.bcc)
  ]);

  event.completed();
}

function filterField(field) {
  return new Promise((resolve) => {
    field.getAsync((result) => {
      if (
        result.status !== Office.AsyncResultStatus.Succeeded ||
        !result.value ||
        result.value.length === 0
      ) {
        return resolve();
      }

      const original = result.value;
      const filtered = original.filter(
        (r) => !BLOCKED_ADDRESSES.includes(r.emailAddress.toLowerCase())
      );

      if (filtered.length === original.length) {
        return resolve();
      }

      field.setAsync(filtered, () => resolve());
    });
  });
}

Office.actions.associate("onComposeStart", onComposeStart);
