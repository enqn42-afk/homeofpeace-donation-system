function sendDonationChatNotice(rowNum) {
  const ss = ss_();
  const raw = ss.getSheetByName(SHEET_RAW);

  const v = raw.getRange(rowNum, 1, 1, raw.getLastColumn()).getValues()[0];

const email   = v[1];   // B 이메일
const donor   = v[2];   // C 후원자
const content = v[3];   // D 후원내용
const photo   = v[5];   // F 사진

const emp = getEmployeeInfo_(email);

  if (!donor || !content) return;

  const items = String(content)
    .split(/\r?\n/)
    .map(s => s.trim())
    .filter(Boolean)
    .map(s => '• ' + s)
    .join('\n');

  const imageUrl = makeDriveImageUrl_(photo);

  const widgets = [

  {
    decoratedText: {
      topLabel: '👤 후원자',
      text: String(donor)
    }
  },

  {
    decoratedText: {
      topLabel: '🙋 등록자',
      text: emp.name
    }
  },

  {
    decoratedText: {
      topLabel: '📦 후원물품',
      text: items
    }
  }

];

  if (imageUrl) {
    widgets.push({
      image: {
        imageUrl: imageUrl,
        altText: '후원물품 사진'
      }
    });

    widgets.push({
      buttonList: {
        buttons: [
          {
            text: '📷 사진 크게 보기',
            onClick: {
              openLink: {
                url: String(photo)
              }
            }
          }
        ]
      }
    });
  }

  widgets.push({
    decoratedText: {
      text: '🤝 소중한 나눔에 감사드립니다.'
    }
  });

  const payload = {
    cardsV2: [
      {
        cardId: 'donation_notice',
        card: {
          header: {
            title: '🎁 후원물품 접수',
            subtitle: '평화의집 후원관리 시스템'
          },
          sections: [
            {
              widgets: widgets
            }
          ]
        }
      }
    ]
  };

  UrlFetchApp.fetch(DONATION_CHAT_WEBHOOK_URL, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
}

function makeDriveImageUrl_(url) {
  const fileId = extractDriveFileIdForChat_(url);
  if (!fileId) return '';

  try {
    const file = DriveApp.getFileById(fileId);

    // 링크 있는 사용자 보기 가능
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    // Google Chat 카드에서 더 잘 보이는 썸네일 주소
    return 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1000';
  } catch (e) {
    return '';
  }
}

function extractDriveFileIdForChat_(url) {
  if (!url) return '';

  const text = String(url);

  let match = text.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (match) return match[1];

  match = text.match(/\/d\/([a-zA-Z0-9_-]+)/);
  if (match) return match[1];

  match = text.match(/open\?id=([a-zA-Z0-9_-]+)/);
  if (match) return match[1];

  return '';
}