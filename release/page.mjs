/** The frame that the releases page and the sign-in page share. */
export const page = (title, body) => `<!doctype html>
<html lang="en-GB">
<head>
<meta charset="utf-8"><meta name="viewport" content="width=device-width"><meta name="robots" content="noindex">
<title>${title}</title>
<style>
:root{color-scheme:light dark;--page:#fff;--text:#242424;--sub:#5c5c5c;--line:#e5e5e5;--field:#8a8a8a;--tint:#f5f5f5;--accent:#03787c;--on:#fff;--bad:#b10e1c}
@media (prefers-color-scheme:dark){:root{--page:#1f1f1f;--text:#f5f5f5;--sub:#b8b8b8;--line:#3d3d3d;--field:#8a8a8a;--tint:#2b2b2b;--accent:#4fb0b4;--on:#101414;--bad:#ff99a4}}
*{box-sizing:border-box}
body{max-width:680px;margin:0 auto;padding:48px 24px;font:16px/24px "Segoe UI",system-ui,sans-serif;color:var(--text);background:var(--page)}
h1{margin:0 0 8px;font-size:30px;line-height:38px;font-weight:600}h2{margin:0;font-size:20px;line-height:28px;font-weight:600}h3{margin:24px 0 0;font-size:16px;font-weight:600}
p{margin:8px 0;color:var(--sub)}section{padding:24px 0;border-top:1px solid var(--line)}ul{margin:8px 0;padding-left:20px}a{color:var(--accent)}
.button{display:inline-block;padding:8px 20px;font:inherit;font-weight:600;text-decoration:none;color:var(--on);background:var(--accent);border:0;border-radius:2px;cursor:pointer}
.line{display:flex;align-items:flex-start;gap:8px;margin:8px 0}.line code{flex:1;min-width:0;padding:8px 12px;overflow-wrap:anywhere;font:14px/24px Consolas,monospace;background:var(--tint);border:1px solid var(--line);border-radius:2px}
label{display:block;margin:24px 0 4px;font-weight:600}input{display:block;width:100%;max-width:320px;margin-bottom:16px;padding:8px 12px;font:inherit;color:var(--text);background:var(--page);border:1px solid var(--field);border-radius:2px}
:focus-visible{outline:2px solid var(--accent);outline-offset:2px}.bad{color:var(--bad)}.test{overflow-wrap:anywhere;padding:12px 16px;color:#7a4100;background:#fdebcf;border-radius:4px}.test a{color:inherit}#flow-form input{max-width:none;margin-bottom:0}#flow-form label{margin-top:16px}.buttons{display:flex;flex-wrap:wrap;gap:8px;margin:20px 0 8px}.link{padding:0;font:inherit;color:var(--accent);background:none;border:0;text-decoration:underline;cursor:pointer}summary{cursor:pointer}
</style>
</head>
<body>
${body}
</body>
</html>
`;
