const { looksLikeHtml, renderBody, renderDocument } = require('../../email/body-format');

const LIST = 'style="margin-top:0in; margin-bottom:0in"';

describe('looksLikeHtml', () => {
  test.each(['<HTML><body>hi</body></HTML>', '<p>hi</p>', 'one<br>two', '<ul><li>a</li></ul>', 'a <b>bold</b> word'])(
    'recognises %s', (body) => expect(looksLikeHtml(body)).toBe(true)
  );

  test.each(['a < b and c > d', 'write to <a@example.com>', 'Daniel <p.smith@example.com>', 'use Array<string>', ''])(
    'leaves %j as text', (body) => expect(looksLikeHtml(body)).toBe(false)
  );
});

describe('renderBody', () => {
  test('escapes text and keeps line breaks', () => {
    expect(renderBody('a < b\r\nsecond')).toBe('a &lt; b<br>second');
  });

  test('passes HTML through, unless told it is text', () => {
    expect(renderBody('<p>hi</p>')).toBe('<p>hi</p>');
    expect(renderBody('<p>hi</p>', false)).toBe('&lt;p&gt;hi&lt;/p&gt;');
    expect(renderBody('a &amp; b', true)).toBe('a &amp; b');
  });

  test('turns typed bullets and numbers into lists, keeping the blank lines around them', () => {
    const body = 'Details:\n- one\n- two\n\nQuestions:\n\n1. first?\n2. second?\n\nThanks';

    expect(renderBody(body)).toBe(
      `<div>Details:</div><ul ${LIST}><li>one</li><li>two</li></ul>` +
      `<div>&nbsp;<br>Questions:<br>&nbsp;</div><ol ${LIST}><li>first?</li><li>second?</li></ol>` +
      '<div>&nbsp;<br>Thanks</div>'
    );
  });

  test('nests indented items inside their parent', () => {
    expect(renderBody('1. one\n   - a\n   - b\n2. two')).toBe(
      `<ol ${LIST}><li>one<ul ${LIST}><li>a</li><li>b</li></ul></li><li>two</li></ol>`
    );
  });

  test('keeps one list when items are separated by blank lines', () => {
    expect(renderBody('1. one\n\n2. two')).toBe(`<ol ${LIST}><li>one</li><li>two</li></ol>`);
  });

  test('keeps the typed starting number', () => {
    expect(renderBody('3. three\n4. four')).toBe(`<ol start="3" ${LIST}><li>three</li><li>four</li></ol>`);
  });

  test('starts a new list when the marker type changes', () => {
    expect(renderBody('- a\n- b\n1. c\n2. d')).toBe(
      `<ul ${LIST}><li>a</li><li>b</li></ul><ol ${LIST}><li>c</li><li>d</li></ol>`
    );
  });

  test('leaves a lone marker alone, such as a dashed sign-off', () => {
    expect(renderBody('Thanks\n- Daniel')).toBe('Thanks<br>- Daniel');
  });

  test('escapes markup inside list items', () => {
    expect(renderBody('- a < b\n- c')).toContain('<li>a &lt; b</li>');
  });
});

describe('renderDocument', () => {
  test('wraps the body in the compose font with the signature below', () => {
    const html = renderDocument('Hi', undefined, '<p>SIG</p>');

    expect(html).toMatch(/^<html><body><div [^>]*Calibri[^>]*>Hi<div>&nbsp;<\/div><p>SIG<\/p><\/div><\/body><\/html>$/);
  });

  test('keeps a full document intact and puts the signature inside its body', () => {
    expect(renderDocument('<html><body><p>Hi</p></body></html>', undefined, '<p>SIG</p>'))
      .toBe('<html><body><p>Hi</p><div>&nbsp;</div><p>SIG</p></body></html>');
  });
});
