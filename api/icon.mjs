const OUTLOOK_PNG = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAIAAAACACAYAAADDPmHLAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAA9sSURBVHhe7Z0JVFV1HscZ3FNWRdxyGXM0W8ayxi2z0RQ1K87MaaYzZyobqWyayqZNcAFTNjfURBAR1Cx1mnIqEjAVHDM3EBWU5cF7IiAEgkuKqHPub87vPt72v/t777533/P/Pedz6nAu73r/3+/vv93LfT4+VFRUVFRUVFRUVFRUVFRUVFRUVFRUVFRUVFRUVFRUVFRuVKeI3FG+EdmzO8zJjvF28Drxesk2uPv0es4I34jc3R0icuBuxTciO7tjxJ6xZNN4vdhqj8i+STbI3UtuvM8reV3JdvJK+UZkz+U2AKXDnJwUsq28T6/njKCVL8Kc7KfIJvMq+Ubk5HEummKNgWwz79EreV15LphC4PNG9mCy6bxCONslL5bCw99ywsm28wr5RuTM41wshcuc7Biy7bxC7EYIebEULnd7AHp8eBhC4k47Hfxc8lxI7yXH4f7MStXB85Dn5uVuDwCaNWJno9PBzyXPhaA54eWgOnge8ty80ADQAJBt5xWiAaABoAHgOT8HGgAaALLtvEI0ADQANAA85+dAA0ADQLadV4gGgAaABoDn/By0FgCGYbozDBPMMEw/hmGG2svvE4+u/U3kf0GKx1NKYVpWsyBPfXsJxnzdBKP/3cQxWQwaAAUCgI7txk3IKrs2Z+Px5g+if/h55dvf1n1mL3/K1J0O23AOpHh2mx5e+LpBkBe/a4S/ZjfBS7nN8NL+y/DMnmZ4REYYaABkCgB6MQwz6aM99SnPba2+MHmTAR5fXwUPr6mEoSsq3M6DSTr23zMxVQ8zt15gQ/HqgSvw5DeXOKbTAChQe9U/iBX/x+0Xzo1JroLey8rAZ36JZvGLPgePrquE6Znn4Q+f62FKRgX0TzzDmk1C7wZKCM3Hbn7qJsOtIYkVnMbWMv3iygB7qrDkEhgXewQ6vZbLbVhPwR0BwG4fKx/Nx6oiG9gT6LLwLEzaaICwdafZySSnYT0FVwegveufhN2+p1U+Sa+lpTAtXQ/Tkgog+O193Mb1BFwdAIZhhuGED8d8skE9kZGrdRCWWs4OBZzG9QTcEICJs7acbwj+pJTTmJ6Ib2QJPJ1ugGczKyB4cSF0jypg6fIu/7Cg1iNoJEKTUA6uDADDMH67iq+8iWMn2ZDOIDCmFJ5KM8C87+ohZl+jmfk5DezPByeWc37HGeCSNXxXHYxMuwC91hhYMAScxlZx55EEz0OemxcXB6B37IHGuFFrKzmNaC9dF56FF3fUwI5TV0CO8qquw9zdF9mwkJ9lL7hf8NwXNfBoRg0NgJgYhhmE4z+Om2Qj2sP0jPNgaLlNeixLl2/+D2Z/Wcv5THsYEF8Oz++shXHb66BvcjVLz+VlEBB90sJiI32SKmDIlosWMi0MNpFhos6GQZu5DEznp9fyUugeeQLuIej6/k/Q+Z2D0OmtA24JwFDcpsWKIRtRCX1iy2RXvJSwRxixyrFA4vWE77oIT+xqgHvTalkGbKwx0z/VQr+UC2b6brDQJ7nayHoLoZ+eN9N7nYWQtQYzph6nV5IBeppYrWcJRlZZCFqJVLEErqgC//gy6L6wKN8n2uCaPxV3RgBwHLe36oWEvYEjw5I5ADuNARiQZjHfOgBC5vdN5gYgdL0C89dYmW8dABHzjVRCwPJKCEisLPVLqFD/xRGOBkAN8026eYdhhxTynHKwDoCQ+dYBUGK+dQCEzJeqflHzTSRWgn9CxXzSM6fKkQBgt6+W+SZhCHC1QJ5bCpsASJhvEwAF5lsHQIn5xgAYzbcOAMf8dgLideq9M8CRAOBYLSUMCC77yDEdew6c+RddvEn+Ckf4GUpXCKYATNhZL99863HfOgAS5pMBkDZfovqtzPdP0IF/fEV9QJIhkPTOKbI3ALiuFxNWLq71cUlI/i4JzvxxzBcTTjDJ3xPDGIA6mLCDGwAh86WqX475vNWvxPzlhPnt9IjTZZLeOUX2BAC7fjRYSGim0rEbJ3xSw4mSzyQDwFf9SswXCoCk+ZwAiJvPqf4EHfgl6GDQ5tpbAdEq9AL2BCDpx0ukN2ZhMOydvUtNKHefvcb5HSGsA8BnPhkAe8y3CYAs87kBkDI/OEkPY3KvQtjJ29Ajtsz5L45QGgDs0uuv3SG9McvRjRyc8IlJbrhMARj/hSUAQubzVr8S83nGfcVdP4/5Q7fVw5Rjbaz5xgCosCJQGgCcuAkpu/wXzvH2INbDpBxt5hzPh1gAJM0XqH4h86WqX9J863E/sRKCVlXB6D2XzcYj00/ehu6xOufvECoNAHbDQgrfVs053h7E5hg4RJDH84HX87xVAHirX4H5zh33hbv+gem1MPnITRvjJ/3YCgM31WgjAEKz9dLGNs6xjiAWNDl3EK0DwGs+z7ivuOuXZT43AHzmB63SwyPftXCq/re7m6FXkh56rqpyfwDGbqgivTALu23yeEfAuYSQ5MwzTAEY9/lFXvOlql/SfEe3eq26/oGb6zhVP+XoTbbqe66sNNM9tty9ARAzRckSTQ44DAhJTtjIACgx31XjftCKKnjoq0s2VY+M/r4FQtZUQfBKnQ1uDwDu6AlJ6U6dHISWhHI2hdgA7OQJgALznTHuC3X9OC958lCrjfFY9UMyaiB4RQUvbg8AzsD5hBM28lhnILTVjD8njyWxDgDvuO/EJR/XfOHqx5/xVn1WC4Ss1kHw8nJBui11cwCE7vfLnZkrxZHzmQOw3SoAEtUvx3ze6pdpPvZEZNU/fawNhm2rg6DEckncHoDMgsukF6xwZUAe6wyEeoAj1a2cY0k4AZAwXygAkuZzAsBv/v3/aoSpBbdszB+79wr0TtJBUEKZLNweALE5AHmsM8ClJZ/kbAmTAbDHfJsAyDKfGwA854S86/xVz2OyGG4PgNguoNwtWrnglrPQZpCc3UCbAPBVvxLzecZ9OV3/yC+5VT9+31XovboCguJLFeP2AOBOn5Dw9jB5vCOI3RPA28zk8STWAeCYL1D9QuZLVT9pfsi685yqn3aiDUburIfAuHN24/YA4FJPSHJm5kqIz2siT2EWbkiRx5OwAdhRB2O318ky31nj/rDtDfD0ccsNnLDCWzBh/1Xou0YHgbFnHcLtAUCEJmYoOVu0chC74yh3wmkMQK0xAC7Y6sXPGPvDNRvj2arfUQeBy0qcgiYCIDYRlLNDJwexp41wJUIezwdfAJQu+czmWweAx3ybqi80mv/kwV+g31odBCwtcRrdlmggADjZE5IjD4OYwC1goepHyb3jaA7AZ8YACHX9QuZLVT+aj8c9lnPFpuqRh3bVQ9CyEgj4pNipaCIAiNidOly6ObItLDbE4AOk5PFCWAdAyHxHxv3BmXUw5Si36vt/quMY5yw0EwCxXgCFRikNAY77YsFC4TKU/D0hbAIgYT4ZADHzQ9aeh9HfC1T90mIIWHJGNbosKdVGABChXUGTMARyZusIdvtilY/CnkXOE8YmTAEY81mtIvN5q7/dfPy7QXPVt5s/+fANGJhSCf5LTquOpgKAZgjdrbMWbtoI/WEH/q0AThyFHjIxyZ65BV7PcxiAbeIBkDR/tZ79OT6YQVb9I//5GYJii8E/5pRL0FQAEKxwod06UhgWrHK8wYP/Fdrm5ZM9m0xsAL6wBIDPfJsACJg/cFMt+0iW2fiCNph8+DoMTNaBf3SRS9FcABCxh0ScITnbvnzg9fwlq5G9HSxpPs+4jz/jVH1BGzyW1QSBS8+A3+Iil6PJACC4NJPbEygR7jmQ55ILXs/sfS3w8qlbcN/2BlHzyeq/N63Gqupvs8ZPOdIKQ9P04LfopNvoEq3RACA4zout35UI5wT4hhHyHErA63llXzO8evYOTC+6A4/nXGW3hKXMf+CrJphWYFv1Y/ZcguDYMxxDXI1aARjyXtbFzcMdfCEDgks/oaeG5Ar/tgBXBeRnK2VQQjm8nNsEs4vxbtwtNgR4GxbX73zm90+9AE/kt9/AaTd+ypEbMDStCvwWFmoCVQIAAH3w7aD4/l2yEe0FJ4e4TJSa3VsL9wDk7vLJAd93+MwWPYTvb2HNRFPxaVsMwqhvWtg7dibzH/jqEqfqx++9DCEJJdBjQaFmUCUA+Br4LQWX3h23Qc9pRGeApuJYjjN/01r/SHUr+/94xw8nkUo3jeSA7zyalVEJwxJOw69Tq2DKTzcsQSi6A5MOt8J92xrgiYM32GCw5he0wdRjN2H41mroEVWgOTqpEQAA8G28fmfmjIzzv3Rb5JmviOUD3yT+bIYOQmNOsi9mClxSBL/LajKGoP0hDQyC0fj2qs9tgZC4M+zxWkSVAKAYhnl4zpe1Wc56U5i7wRdHh2XoYWpqKXSff9yGISk6mHqsFcJOGHsDNhAn2mD4FgPnWK2hWgAAIKCw9tafZ2YaWjz9baHYi03epIdZm8thWFwR3PPxMQ69lp2CcbnN7P36iQeuQOjyYs4xWqTTIpUCgMLl4IpDTTH4xtCOUfL33LUGfpHEzHQdjF9XwmlAkkHry6FH1HHOz7WKqgHAuQDDMONwKJiQoocAFSZmaoKvime/OCK9CsJSz0EQGvvRUa9C1QCg2r8cagIuC3FS6Cmvjsd9A+z2sfJnbDwHA5YUQLePjnodqgcAZfraGJwTvLC9+jQOCbhHgDtrOLnC/7ob/HdgOHHzCnursHQ9PLOpDMatOQOBkceg24dHvBKXBMCk9i+Ompinb31pwd6GtbhdLEX4Vv3PM7AKXcTM9AqYtakUZqSeheGxhdDtg5+8mg6LzrouACbh6+RxuxgniVKMSS49NjKuEFxJ6IKj0PX9w3cFbgmAEvlHF+Z3/eePQFEHGoC7nA4LPCEA7x0CijpoPwCLC/O7zDsEFHXwgAAU5OMXM1HUQfsBWFiQ3+Wdg0BRB80HwG/hifzOb+cDRR20H4CoE/md/5EHFHXwgAAc30f+oynOQ/MBuDetenbntw4ARR1+FanxAPTfUDMWv/uOog6+kcUvkm2uKQ3KNHTt9Pf9QFEHn49LB5Ntrjl1enMfUNSBbGtNatB6Q5+Oc38AinPxiSoZRba1ZtV344Xwjm/sBYpz8I0scf5Xxagt8iIo9kO2rccodH317I6v5wLFPjyy8kmFrDf06fBaLlCU4RN1Tv0vjnalQlMMg/skG+aGflodY8RgJmQtPz2TeFhVZSbImhUWAszoYgISLfiZiOcHv5PHQjkLvpyRlyVG8KUNNkRbwL/kYVlkCz7Zw7LAFt+o4nk+kWdGkG1HRUVFRUVFRUVFRUVFRUVFRUVFRUVFRUVFRUVFRUVlpf8D85bBggijjJQAAAAASUVORK5CYII=",
  "base64"
);

const OUTLOOK_SVG = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 128 128" width="128" height="128">
  <defs>
    <linearGradient id="envBack" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="#28A8EA"/>
      <stop offset="100%" stop-color="#0078D4"/>
    </linearGradient>
    <linearGradient id="envFront" x1="0" y1="0" x2="0" y2="1">
      <stop offset="0%" stop-color="#1490DF"/>
      <stop offset="100%" stop-color="#0364B8"/>
    </linearGradient>
  </defs>
  <rect x="34" y="16" width="76" height="60" rx="8" fill="#0364B8"/>
  <rect x="44" y="26" width="22" height="14" rx="2" fill="#28A8EA"/>
  <rect x="72" y="26" width="28" height="14" rx="2" fill="#50D9FF"/>
  <rect x="44" y="46" width="22" height="14" rx="2" fill="#1490DF"/>
  <rect x="72" y="46" width="28" height="14" rx="2" fill="#28A8EA"/>
  <rect x="28" y="48" width="88" height="64" rx="10" fill="url(#envBack)"/>
  <path d="M28 56 L72 86 L116 56 V102 C116 107.5 111.5 112 106 112 H38 C32.5 112 28 107.5 28 102 Z" fill="url(#envFront)"/>
  <path d="M28 56 L72 86 L116 56" fill="none" stroke="#50D9FF" stroke-width="3" stroke-linecap="round" stroke-linejoin="round"/>
  <rect x="10" y="38" width="54" height="54" rx="10" fill="#0078D4"/>
  <rect x="10" y="38" width="54" height="54" rx="10" fill="none" stroke="#FFFFFF" stroke-width="2.5" stroke-opacity="0.25"/>
  <ellipse cx="37" cy="65" rx="14" ry="16" fill="none" stroke="#FFFFFF" stroke-width="6.5"/>
</svg>`;

export default function handler(req, res) {
  const url = new URL(req.url || "/", "https://localhost");
  const format = (url.searchParams.get("format") || "png").toLowerCase();

  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Cache-Control", "public, max-age=86400");
  res.statusCode = 200;

  if (format === "svg") {
    res.setHeader("Content-Type", "image/svg+xml; charset=utf-8");
    res.end(OUTLOOK_SVG);
    return;
  }

  res.setHeader("Content-Type", "image/png");
  res.setHeader("Content-Length", String(OUTLOOK_PNG.length));
  res.end(OUTLOOK_PNG);
}