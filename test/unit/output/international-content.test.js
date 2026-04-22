/**
 * Tests for international and Unicode email content handling.
 *
 * WHAT: Validates that the formatter and HTML-to-text converter handle
 * international characters, RTL text, emoji, CJK characters, and mixed
 * encodings without corruption or crashes.
 *
 * WHY: Enterprise Outlook accounts receive email in many languages.
 * Common failures include:
 * - Subject line truncation mid-character (CJK characters are multi-byte)
 * - RTL text (Arabic, Hebrew) reversed or garbled in table output
 * - Emoji stripped or replaced with ? in text conversion
 * - HTML entity encoding of non-ASCII characters failing
 * - String length calculations wrong for surrogate pairs
 *
 * HOW TO DEBUG: If a test fails, check:
 * (1) Is the terminal/font supporting the characters?
 * (2) Is the Node.js/V8 version handling the Unicode correctly?
 * (3) Did the HTML-to-text converter strip valid content?
 *
 * Graph API: Microsoft Graph returns UTF-8 encoded JSON. Unicode
 * characters in subject, body, and sender names are preserved.
 * See: https://learn.microsoft.com/en-us/graph/api/resources/message
 */

import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { htmlToText, isHtml } from '../../../src/node/output/html-to-text.js';
import { mailDetail, mailList } from '../../../src/node/output/formatter.js';

const __dirname = dirname(fileURLToPath(import.meta.url));

function makeMessage(overrides = {}) {
  return {
    id: overrides.id || 'AAMkADtest-intl',
    subject: overrides.subject || 'Test Subject',
    from: overrides.from || { emailAddress: { name: 'Sender', address: 'sender@example.com' } },
    receivedDateTime: overrides.receivedDateTime || '2025-07-15T10:30:00Z',
    bodyPreview: overrides.bodyPreview || 'Preview...',
    isRead: overrides.isRead ?? false,
    importance: overrides.importance || 'normal',
    hasAttachments: overrides.hasAttachments ?? false,
    body: overrides.body || { contentType: 'Text', content: 'Hello World' },
    ...overrides,
  };
}

// ── CJK (Chinese, Japanese, Korean) ──────────────────────────────────────

describe('CJK content handling', () => {
  it('should preserve Japanese subject and body', () => {
    const msg = makeMessage({
      subject: '会議の日程変更について',
      from: { emailAddress: { name: '田中太郎', address: 'tanaka@example.co.jp' } },
      body: { contentType: 'Text', content: '来週の会議は水曜日に変更になりました。ご確認ください。' },
    });
    const result = mailDetail(msg);
    expect(result).toContain('会議の日程変更について');
    expect(result).toContain('田中太郎');
    expect(result).toContain('来週の会議は水曜日に変更になりました');
  });

  it('should preserve Chinese characters in HTML email', () => {
    const html = '<p>尊敬的客户，</p><p>您的订单 #12345 已经发货。预计到达时间为三个工作日。</p><p>谢谢，<br/>客服团队</p>';
    const result = htmlToText(html);
    expect(result).toContain('尊敬的客户');
    expect(result).toContain('订单 #12345');
    expect(result).toContain('客服团队');
  });

  it('should preserve Korean content', () => {
    const msg = makeMessage({
      subject: '프로젝트 업데이트',
      body: { contentType: 'Text', content: '안녕하세요. 이번 주 프로젝트 진행 상황을 알려드립니다.' },
    });
    const result = mailDetail(msg);
    expect(result).toContain('프로젝트 업데이트');
    expect(result).toContain('안녕하세요');
  });

  it('should handle mixed CJK and ASCII in subject', () => {
    const msg = makeMessage({
      subject: 'Re: Q3 Report - 第3四半期レポート (Updated 2025/07/15)',
    });
    const result = mailDetail(msg);
    expect(result).toContain('Q3 Report');
    expect(result).toContain('第3四半期レポート');
    expect(result).toContain('2025/07/15');
  });

  it('should list multiple CJK messages without corruption', () => {
    const messages = [
      makeMessage({ id: 'msg-jp', subject: '日本語のメール', from: { emailAddress: { name: '佐藤', address: 'sato@example.jp' } } }),
      makeMessage({ id: 'msg-cn', subject: '中文邮件', from: { emailAddress: { name: '王伟', address: 'wang@example.cn' } } }),
      makeMessage({ id: 'msg-kr', subject: '한국어 이메일', from: { emailAddress: { name: '김민수', address: 'kim@example.kr' } } }),
    ];
    const result = mailList(messages);
    expect(result).toContain('日本語のメール');
    expect(result).toContain('中文邮件');
    expect(result).toContain('한국어 이메일');
  });
});

// ── RTL (Arabic, Hebrew) ─────────────────────────────────────────────────

describe('RTL content handling', () => {
  it('should preserve Arabic text', () => {
    const msg = makeMessage({
      subject: 'تحديث المشروع',
      from: { emailAddress: { name: 'أحمد محمد', address: 'ahmed@example.sa' } },
      body: { contentType: 'Text', content: 'مرحبا، يرجى مراجعة التقرير المرفق والرد في أقرب وقت ممكن.' },
    });
    const result = mailDetail(msg);
    expect(result).toContain('تحديث المشروع');
    expect(result).toContain('أحمد محمد');
    expect(result).toContain('مرحبا');
  });

  it('should preserve Hebrew text', () => {
    const msg = makeMessage({
      subject: 'עדכון פרויקט',
      body: { contentType: 'Text', content: 'שלום, אנא עיין בדוח המצורף.' },
    });
    const result = mailDetail(msg);
    expect(result).toContain('עדכון פרויקט');
    expect(result).toContain('שלום');
  });

  it('should handle Arabic HTML with dir="rtl" attribute', () => {
    const html = '<div dir="rtl"><p>مرحبا بكم في الاجتماع السنوي</p><p>نرجو الحضور في الموعد المحدد</p></div>';
    const result = htmlToText(html);
    expect(result).toContain('مرحبا بكم');
    expect(result).not.toContain('dir=');
    expect(result).not.toContain('<div');
  });
});

// ── Emoji ────────────────────────────────────────────────────────────────

describe('Emoji content handling', () => {
  it('should preserve emoji in subject', () => {
    const msg = makeMessage({
      subject: '🎉 Release v2.0 is live! 🚀',
    });
    const result = mailDetail(msg);
    expect(result).toContain('🎉');
    expect(result).toContain('🚀');
    expect(result).toContain('Release v2.0');
  });

  it('should preserve emoji in HTML body', () => {
    const html = '<p>Great job team! 👏👏👏</p><p>Let\'s celebrate 🍾🥂</p>';
    const result = htmlToText(html);
    expect(result).toContain('👏👏👏');
    expect(result).toContain('🍾🥂');
  });

  it('should handle emoji in sender name', () => {
    const msg = makeMessage({
      from: { emailAddress: { name: '🤖 Build Bot', address: 'bot@example.com' } },
    });
    const result = mailDetail(msg);
    expect(result).toContain('🤖 Build Bot');
  });

  it('should handle compound emoji (skin tones, ZWJ sequences)', () => {
    const html = '<p>Team: 👩‍💻👨‍💼🧑🏽‍🔬</p>';
    const result = htmlToText(html);
    expect(result).toContain('👩‍💻');
    expect(result).toContain('👨‍💼');
  });

  it('should handle flag emoji', () => {
    const html = '<p>Offices: 🇺🇸 🇬🇧 🇯🇵 🇩🇪 🇫🇷</p>';
    const result = htmlToText(html);
    expect(result).toContain('🇺🇸');
    expect(result).toContain('🇯🇵');
  });
});

// ── European/Accented characters ─────────────────────────────────────────

describe('European accented characters', () => {
  it('should preserve French accented characters', () => {
    const msg = makeMessage({
      subject: 'Réunion à 14h — Présentation du résumé',
      from: { emailAddress: { name: 'François Müller', address: 'francois@example.fr' } },
      body: { contentType: 'Text', content: 'Bonjour à tous, la réunion est confirmée. À bientôt !' },
    });
    const result = mailDetail(msg);
    expect(result).toContain('Réunion à 14h');
    expect(result).toContain('François Müller');
    expect(result).toContain('réunion est confirmée');
  });

  it('should preserve German umlauts and eszett', () => {
    const msg = makeMessage({
      subject: 'Größe der Änderungen',
      body: { contentType: 'Text', content: 'Bitte überprüfen Sie die Änderungen für das Büro in München.' },
    });
    const result = mailDetail(msg);
    expect(result).toContain('Größe');
    expect(result).toContain('überprüfen');
    expect(result).toContain('München');
  });

  it('should handle HTML-encoded accented characters', () => {
    const html = '<p>Caf&#233; cr&#232;me &#224; la fran&#231;aise</p>';
    const result = htmlToText(html);
    expect(result).toContain('Café');
    expect(result).toContain('crème');
    expect(result).toContain('à');
    expect(result).toContain('française');
  });

  it('should handle Nordic characters (ø, æ, å)', () => {
    const msg = makeMessage({
      subject: 'Møde i København',
      body: { contentType: 'Text', content: 'Hej! Vi mødes på Rådhuspladsen kl. 15.' },
    });
    const result = mailDetail(msg);
    expect(result).toContain('København');
    expect(result).toContain('Rådhuspladsen');
  });
});

// ── Mixed scripts in a single email ──────────────────────────────────────

describe('Mixed script emails', () => {
  it('should handle email with multiple scripts', () => {
    const html = `
      <p>Hello / こんにちは / مرحبا / 你好 / Привет</p>
      <p>Meeting details below:</p>
      <ul>
        <li>Location: 東京オフィス (Tokyo Office)</li>
        <li>Time: 14:00 JST</li>
        <li>Agenda: プロジェクト更新 / Project Update</li>
      </ul>
    `;
    const result = htmlToText(html);
    expect(result).toContain('こんにちは');
    expect(result).toContain('مرحبا');
    expect(result).toContain('你好');
    expect(result).toContain('Привет');
    expect(result).toContain('東京オフィス');
    expect(result).toContain('Tokyo Office');
  });

  it('should handle Cyrillic (Russian) content', () => {
    const msg = makeMessage({
      subject: 'Обновление проекта',
      from: { emailAddress: { name: 'Иван Петров', address: 'ivan@example.ru' } },
      body: { contentType: 'Text', content: 'Пожалуйста, проверьте последние изменения.' },
    });
    const result = mailDetail(msg);
    expect(result).toContain('Обновление проекта');
    expect(result).toContain('Иван Петров');
  });

  it('should handle Thai script', () => {
    const html = '<p>สวัสดีครับ การประชุมจะเริ่มเวลา 10:00 น.</p>';
    const result = htmlToText(html);
    expect(result).toContain('สวัสดีครับ');
  });

  it('should handle Devanagari (Hindi) script', () => {
    const html = '<p>नमस्ते, कृपया रिपोर्ट की जाँच करें।</p>';
    const result = htmlToText(html);
    expect(result).toContain('नमस्ते');
    expect(result).toContain('रिपोर्ट');
  });
});

// ── Edge cases ───────────────────────────────────────────────────────────

describe('Unicode edge cases', () => {
  it('should handle zero-width characters', () => {
    const text = 'Hello\u200B\u200BWorld'; // zero-width space
    const result = htmlToText(text);

    // Should not crash, content should be present
    expect(result).toContain('Hello');
    expect(result).toContain('World');
  });

  it('should handle mathematical symbols', () => {
    const html = '<p>Formula: ∑(x²) = ∫f(x)dx, where x ∈ ℝ and ∀n ∃m</p>';
    const result = htmlToText(html);
    expect(result).toContain('∑');
    expect(result).toContain('∫');
    expect(result).toContain('∈');
    expect(result).toContain('ℝ');
  });

  it('should handle currency symbols', () => {
    const html = '<p>Prices: $100, €85, £70, ¥11,000, ₹7,500, ₩120,000</p>';
    const result = htmlToText(html);
    expect(result).toContain('$100');
    expect(result).toContain('€85');
    expect(result).toContain('£70');
    expect(result).toContain('¥11,000');
    expect(result).toContain('₹7,500');
  });

  it('should handle very long subject with no word breaks (CJK)', () => {
    // CJK doesn't use spaces between words
    const subject = '東京オフィスの会議室予約システムの新しいバージョンについてのお知らせとご案内';
    const msg = makeMessage({ subject });
    const result = mailDetail(msg);
    expect(result).toContain(subject);
  });

  it('should handle empty sender name with non-ASCII email', () => {
    const msg = makeMessage({
      from: { emailAddress: { name: '', address: 'über@example.de' } },
    });
    const result = mailDetail(msg);

    // Should not crash, should show email address
    expect(result).toContain('über@example.de');
  });

  it('should handle surrogate pairs (astral plane characters)', () => {
    // Characters outside BMP (U+10000+)
    const text = 'Ancient script: 𐀀𐀁𐀂 and music: 𝄞𝄡';
    const result = htmlToText(text);
    expect(result).toContain('𐀀');
    expect(result).toContain('𝄞');
  });
});
