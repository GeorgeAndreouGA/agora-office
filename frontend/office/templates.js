/*
 * The desktop editors compile their menu templates with `new Function`, which the
 * Content-Security-Policy forbids. This runs them through a JavaScript interpreter
 * (eval5) instead, so the policy stays strict. The build points the template library here.
 */
window.__compileTemplate = function (argument, source) {
  return new window.eval5.Interpreter(window).evaluate('(function(' + argument + ',_){' + source + '})');
};
