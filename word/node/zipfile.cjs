// lib/zipfile.js of mammoth 1.13.1, copyright 2013 Michael Williamson, BSD-2-Clause, changed to open the file with fflate in place
// of jszip. The licence is in THIRD-PARTY-NOTICES.txt of the built package, and in node_modules/mammoth.
var base64js = require("base64-js");
var fflate = require("fflate");

exports.openArrayBuffer = openArrayBuffer;
exports.splitPath = splitPath;
exports.joinPath = joinPath;

function openArrayBuffer(arrayBuffer) {
    return Promise.resolve().then(function() {
        var files = fflate.unzipSync(new Uint8Array(arrayBuffer));

        function exists(name) {
            return Object.prototype.hasOwnProperty.call(files, name);
        }

        function read(name, encoding) {
            return Promise.resolve().then(function() {
                var array = files[name];
                if (encoding === "base64") {
                    return base64js.fromByteArray(array);
                } else if (encoding) {
                    var decoder = new TextDecoder(encoding);
                    return decoder.decode(array);
                } else {
                    return array;
                }
            });
        }

        function write(name, contents) {
            files[name] = typeof contents === "string" ? fflate.strToU8(contents) : contents;
        }

        function toArrayBuffer() {
            return Promise.resolve(fflate.zipSync(files).buffer);
        }

        return {
            exists: exists,
            read: read,
            write: write,
            toArrayBuffer: toArrayBuffer
        };
    });
}

function splitPath(path) {
    var lastIndex = path.lastIndexOf("/");
    if (lastIndex === -1) {
        return {dirname: "", basename: path};
    } else {
        return {
            dirname: path.substring(0, lastIndex),
            basename: path.substring(lastIndex + 1)
        };
    }
}

function joinPath() {
    var nonEmptyPaths = Array.prototype.filter.call(arguments, function(path) {
        return path;
    });

    var relevantPaths = [];

    nonEmptyPaths.forEach(function(path) {
        if (/^\//.test(path)) {
            relevantPaths = [path];
        } else {
            relevantPaths.push(path);
        }
    });

    return relevantPaths.join("/");
}
