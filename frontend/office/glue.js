/*
 * Greek Office glue: lets the Euro-Office editors run with no Document Server.
 *
 * The build appends this file to sdkjs/{word,cell,slide}/sdk-all-min.js, inside the editor
 * frame. It replaces the parts of the editor that expect a server:
 *   - the socket connection (answered in the page),
 *   - licence and permission messages,
 *   - "download as" (converted in the page by x2t, compiled to WebAssembly),
 *   - image insertion (pictures stay in memory as blob: URLs).
 * Nothing here talks to the network.
 *
 * Derived from the serverless glue of @kreijstal/eurooffice and Ranuts/document.
 * Copyright their authors and the Greek Office authors. Licence: AGPL-3.0-only.
 */
(function () {
  'use strict';
  var AscCommon = window.AscCommon;
  var Asc = window.Asc;
  var VERSION = window.__OFFICE_VERSION__;
  if (!AscCommon || !AscCommon.baseEditorsApi || !AscCommon.CDocsCoApi) return;
  if (!AscCommon.DocsCoApi) AscCommon.DocsCoApi = new AscCommon.CDocsCoApi()._CoAuthoringApi.constructor;

  window.isOffline = true;
  window.compareVersions = true;

  var api = AscCommon.baseEditorsApi.prototype;
  var coApi = AscCommon.CDocsCoApi.prototype;

  var IMAGE_TYPES = {
    'image/png': 'png', 'image/jpeg': 'jpg', 'image/jpg': 'jpg', 'image/gif': 'gif', 'image/bmp': 'bmp',
    'image/webp': 'webp', 'image/svg+xml': 'svg', 'image/tiff': 'tiff', 'image/ico': 'ico', 'image/x-icon': 'ico',
  };
  var mediaCount = 0;
  function mediaPath(ext) {
    mediaCount += 1;
    return 'media/' + Date.now() + '_' + mediaCount + '.' + (ext || 'png');
  }

  /* ---------- the fake server ---------- */

  // Pasted or linked pictures: only data: URLs are taken. Remote http(s) images are never
  // fetched, so opening or pasting a document cannot tell another server about it.
  function answerImageUrls(message) {
    var urls = message.message.data.map(function (value) {
      try {
        var ext = AscCommon.getImageTypeFromBase64(value);
        if (ext) return { path: mediaPath(ext), url: AscCommon.base64ToBlobUrl(value) };
      } catch (e) {
        /* not a data: image */
      }
      return null;
    }).filter(Boolean);
    if (!urls.length && message.message.data.length) {
      return { type: 'documentOpen', data: { type: 'imgurls', status: 'err', data: String(AscCommon.c_oAscServerError.UploadURL) } };
    }
    return { type: 'documentOpen', data: { type: 'imgurls', status: 'ok', data: { error: 0, urls: urls } } };
  }

  function answer(message) {
    switch (message.type) {
      case 'openDocument':
        return message.message.c === 'imgurls' ? answerImageUrls(message) : message;
      case 'isSaveLock':
        return { type: 'saveLock', saveLock: false };
      case 'saveChanges':
        return { type: 'unSaveLock', index: -1, time: Date.now() };
      case 'auth':
        message.buildVersion = VERSION;
        return message;
      default:
        return message;
    }
  }

  AscCommon.DocsCoApi.prototype._initSocksJs = function () {
    var self = this;
    this.socketio = {
      emit: function (name, message) {
        var reply = answer(message);
        if (self._onServerMessage) self._onServerMessage(reply);
      },
    };
    return this.socketio;
  };

  /* ---------- licence and permissions ---------- */

  coApi.onLicense = function (data) {
    this._CoAuthoringApi._onLicense(data);
  };
  coApi.onAuth = function (data) {
    this._CoAuthoringApi._onAuth(data);
  };
  api.onLicense = function (data) {
    this.CoAuthoringApi.onLicense(data);
  };
  api.onAuth = function (data) {
    this.CoAuthoringApi.onAuth(data);
  };
  api._onEndPermissions = function () {
    if (!this.isOnLoadLicense) return;
    var permissions = new AscCommon.asc_CAscEditorPermissions();
    permissions.setLicenseType(Asc.c_oLicenseResult.Success);
    permissions.setCanBranding(true);
    permissions.setCustomization(true);
    permissions.setRights(Asc.c_oRights.Edit);
    // Without the matching version the editor asks to reload ("Editor updated").
    permissions.setBuildVersion(VERSION);
    this.sendEvent('asc_onGetEditorPermissions', permissions);
  };

  /* ---------- opening ---------- */

  api.asc_setLocalRestrictions = function (value, keepDesktop) {
    this.localRestrintions = value;
    if (value !== Asc.c_oAscLocalRestrictionType.None) this.asc_addRestriction(Asc.c_oAscRestrictionType.View);
    else this.asc_removeRestriction(Asc.c_oAscRestrictionType.View);
    if (!keepDesktop && window.AscDesktopEditor && window.AscDesktopEditor.SetLocalRestrictions) {
      window.AscDesktopEditor.SetLocalRestrictions(value);
    }
  };

  api.loadDocumentData = function (converted) {
    this.asc_setLocalRestrictions(Asc.c_oAscLocalRestrictionType.None);
    this.onEndLoadFile({ bSerFormat: true, data: converted.binary });
    AscCommon.g_oDocumentUrls.init(converted.media);
  };

  /* ---------- pictures chosen from disk ---------- */

  AscCommon.UploadImageFiles = function (files, documentId, userId, jwt, shardKey, wopiSrc, userSessionId, callback) {
    if (!files || !files.length) {
      callback(Asc.c_oAscError.ID.UplImageFileCount);
      return;
    }
    var added = {};
    var urls = [];
    for (var i = 0; i < files.length; i += 1) {
      var file = files[i];
      var ext = IMAGE_TYPES[(file.type || '').split(';')[0].trim().toLowerCase()];
      if (!ext) {
        var name = file.name || file.fileName || '';
        var dot = name.lastIndexOf('.');
        ext = dot !== -1 ? name.substring(dot + 1).toLowerCase() : 'png';
      }
      var url = URL.createObjectURL(file);
      added[mediaPath(ext)] = url;
      urls.push(url);
    }
    AscCommon.g_oDocumentUrls.addUrls(added);
    callback(Asc.c_oAscError.ID.No, urls);
  };

  /* ---------- download as / print ---------- */

  function sourceFor(editor, params, container) {
    var data = container.data;
    return params.format === 'pdf' && editor.isUseNativeViewer && editor.isDocumentRenderer()
      ? { binary: editor.getDocumentRenderer().getFileNativeBinary(), pdfChanges: data }
      : { binary: data || editor.documentUrl, pdfChanges: null };
  }

  var PICTURE_TYPES = ['JPG', 'TIFF', 'TGA', 'GIF', 'PNG', 'EMF', 'WMF', 'BMP', 'CR2', 'PCX', 'RAS', 'PSD', 'ICO'];

  /* PDF export and printing: the page drawing names each picture by its URL. The editor turns the
     blob: URLs it made itself into data, but ours name files that the converter holds, so it must be
     given the file name (media/...) instead. Without this every picture comes out black. */
  function nameOurPictures() {
    var blobs = AscCommon.g_oDocumentBlobUrls;
    if (!blobs || blobs.namesOurPictures) return;
    var imageSource = blobs.getImageBase64;
    blobs.getImageBase64 = function (url) {
      var local = !this.blobUrl2Data[url] && AscCommon.g_oDocumentUrls.getLocal(url);
      return local || imageSource.call(this, url);
    };
    blobs.namesOurPictures = true;
  }

  api.downloadAs = function (actionType, options) {
    var crypto = !!(window.AscDesktopEditor && window.AscDesktopEditor.CryptoMode > 0);
    if (crypto) window.isCloudCryptoDownloadAs = true;
    nameOurPictures();
    if (this._waitPrint(actionType, options)) return;
    var insert = this.insertDocumentUrlsData;
    if (options.isGetTextFromUrl && insert && insert.documents.length) {
      this._convertChosenDocument(insert.documents.shift());
      return;
    }
    if (actionType) this.sync_StartAction(Asc.c_oAscAsyncActionType.BlockInteraction, actionType);

    // Print opens the browser's print dialog on the finished PDF. Where the browser cannot show a
    // PDF inside a page (phones), the PDF is saved instead, to be printed from there.
    var canPrint = navigator.pdfViewerEnabled !== false && !window.matchMedia('(pointer: coarse)').matches;
    var downloadType =
      actionType === Asc.c_oAscAsyncAction.Print && canPrint
        ? AscCommon.DownloadType.Print
        : options.isDownloadEvent
          ? options.oDocumentMailMerge
            ? AscCommon.DownloadType.MailMerge
            : AscCommon.DownloadType.Download
          : AscCommon.DownloadType.None;

    var container = { data: null, part: null, index: 0, count: 0 };
    var request = {
      c: 'save',
      id: this.documentId,
      userid: this.documentUserId,
      tokenSession: this.CoAuthoringApi.get_jwt(),
      outputformat: options.fileType,
      title: AscCommon.changeFileExtention(
        this.documentTitle,
        AscCommon.getExtentionByFormat(options.fileType),
        Asc.c_nMaxDownloadTitleLen,
      ),
      nobase64: typeof ArrayBuffer !== 'undefined' && !crypto,
      isSaveAs: options.isSaveAs,
      saveAsPath: options.wopiSaveAsPath,
    };
    var locale = this.asc_getLocale() || undefined;
    if (typeof locale === 'string') locale = Asc.g_oLcidNameToIdMap[locale];
    request.lcid = locale;
    if (downloadType === AscCommon.DownloadType.Print) {
      request.withoutPassword = true;
      request.inline = 1;
    }

    var types = Asc.c_oAscFileType;
    var isPicture = PICTURE_TYPES.some(function (name) {
      return types[name] === options.fileType;
    });
    if (isPicture) {
      request.thumbnail = { aspect: 2, first: false };
      request.thumbnail.format =
        options.fileType === types.PNG ? 4 : options.fileType === types.GIF ? 2 : options.fileType === types.BMP ? 1 : 3;
      request.outputformat = types.IMG;
      request.title = AscCommon.changeFileExtention(this.documentTitle, 'zip', Asc.c_nMaxDownloadTitleLen);
      var params = { spreadsheetLayout: { ignorePrintArea: true, scale: 100 } };
      params.locale = this.asc_getLocale();
      params.documentLayout = { openedAt: this.openedAt, headingsColor: this.headingsColor };
      if (this.watermarkDraw && this.watermarkDraw.inputContentSrc) {
        params.watermark = JSON.parse(this.watermarkDraw.inputContentSrc);
      }
      request.jsonparams = params;
    } else if (
      (options.fileType === types.PDF || options.fileType === types.PDFA) &&
      this.watermarkDraw &&
      this.watermarkDraw.inputContentSrc
    ) {
      request.jsonparams = { watermark: JSON.parse(this.watermarkDraw.getCorrectedInputContentSrc()) };
    }
    if (options.textParams && options.textParams.asc_getAssociation() !== undefined) {
      request.textParams = { association: options.textParams.asc_getAssociation() };
    }
    if (!this._downloadAs(actionType, options, request, container, downloadType)) {
      this._downloadAsFromLocal(actionType, options, request, container, downloadType);
    }
  };

  // "Text from file", "Compare" and "Combine": a document server would convert the chosen file.
  // The converter in this page does it and hands the editor the same answer.
  api._convertChosenDocument = function (chosen) {
    var self = this;
    var insert = this.insertDocumentUrlsData;
    var fail = function (error) {
      console.error(error);
      self.endInsertDocumentUrls();
      self.sendEvent('asc_onError', Asc.c_oAscError.ID.ConvertationOpenError, Asc.c_oAscError.Level.NoCritical);
    };
    if (!chosen || !chosen.data) return fail(new Error('only files from this computer can be read'));
    AscCommon.x2t
      .convertToBin(chosen.data, 'chosen.' + chosen.format, chosen.format)
      .then(function (result) {
        var urls = { 'output.bin': URL.createObjectURL(new Blob([result.binary])) };
        var added = {};
        Object.keys(result.media || {}).forEach(function (path) {
          // A new name, so a picture never replaces one with the same name in the open document.
          added[mediaPath(path.split('.').pop())] = result.media[path];
          urls[path] = result.media[path];
        });
        AscCommon.g_oDocumentUrls.addUrls(added);
        insert.convertCallback(self, urls);
      })
      .catch(fail);
  };

  api._downloadAsFromLocal = function (actionType, options, request, container, downloadType) {
    var self = this;
    var fileName = AscCommon.GetFileName(request.title);
    var fileExt = AscCommon.GetFileExtension(request.title);
    var source = sourceFor(this, request, container);
    // Save asks for the bytes itself; anything else is a download. Each conversion keeps its own
    // destination, so a save and a "Download as" running together never get each other's file.
    var deliver = options.deliver || function (bytes, name) { AscCommon.x2t.downloadFile(bytes, name); };
    AscCommon.x2t
      .convertFromBin({
        binary: source.binary,
        pdfChanges: source.pdfChanges,
        fileName: fileName,
        fileExt: request.format,
        targetExt: fileExt,
        formatTo: downloadType === AscCommon.DownloadType.Print ? undefined : options.fileType,
        medias: AscCommon.g_oDocumentUrls.urls,
        // What the CSV and text dialogs chose.
        textOptions: {
          encoding: request.codepage,
          delimiter: request.delimiter,
          delimiterChar: request.delimiterChar,
        },
      })
      .then(function (result) {
        if (downloadType === AscCommon.DownloadType.Print) {
          var bytes = result && result.binary ? result.binary : result;
          if (self._localPrintUrl) URL.revokeObjectURL(self._localPrintUrl);
          self._localPrintUrl = URL.createObjectURL(new Blob([bytes], { type: 'application/pdf' }));
          self.processSavedFile(self._localPrintUrl, downloadType);
        } else {
          deliver(result.binary, result.fileName + result.fileExt);
        }
      })
      .catch(function (error) {
        console.error(error);
        self.sendEvent('asc_onError', Asc.c_oAscError.ID.ConvertationSaveError, Asc.c_oAscError.Level.NoCritical);
      });
    if (!actionType) return;
    var blocking = Asc.c_oAscAsyncActionType.BlockInteraction;
    this.sync_EndAction(blocking, actionType);
    if (options.deliver) return;
    // The desktop interface puts its spinner up again after the CSV and text dialogs, because a
    // server would end the action later. So end it once more, after the dialog has done that.
    setTimeout(function () {
      self.sync_StartAction(blocking, actionType);
      self.sync_EndAction(blocking, actionType);
    }, 0);
  };

  // The phone interface cancels link clicks to route them itself, which silently drops downloads.
  // It leaves links marked "external" to the browser.
  window.addEventListener(
    'click',
    function (event) {
      var link = event.target.closest && event.target.closest('a[download]');
      if (link) link.classList.add('external');
    },
    true,
  );

  api.asc_DownloadOrigin = function (options) {
    options = options || new Asc.asc_CDownloadOptions(Asc.c_oAscFileType.UNKNOWN);
    options.asc_setFileType(AscCommon.getFormatByExtention(this.documentFormat));
    this.asc_DownloadAs(options);
  };

  /* ---------- fonts for PDF export ---------- */

  // Font files are lightly scrambled on disk; the first 32 bytes are XOR-ed with this key.
  var FONT_KEY = [160, 102, 214, 32, 20, 150, 71, 250, 149, 105, 184, 80, 176, 65, 73, 72];
  var STYLES = { indexR: '', indexB: '_Bold', indexBI: '_Bold_Italic', indexI: '_Italic' };

  AscCommon.fetchFonts = function (done) {
    var infos = (window.AscFonts && window.AscFonts.g_font_infos) || [];
    var loader = AscCommon.g_font_loader;
    var fonts = [];
    var pending = [];
    infos.forEach(function (info) {
      if (!info.NeedStyles) return;
      Object.keys(STYLES).forEach(function (key) {
        var index = info[key];
        if (typeof index !== 'number' || index === -1) return;
        var fileName = info.Name + STYLES[key] + '.ttf';
        pending.push(
          fetch(loader.fontFilesPath + loader.fontFiles[index].Id)
            .then(function (response) {
              if (!response.ok) throw new Error('HTTP ' + response.status);
              return response.arrayBuffer();
            })
            .then(function (buffer) {
              var bytes = new Uint8Array(buffer);
              for (var i = 0; i < Math.min(32, bytes.length); i += 1) bytes[i] ^= FONT_KEY[i % 16];
              fonts.push({ fileName: fileName, binary: bytes });
            })
            .catch(function (error) {
              console.warn('font not loaded', fileName, error);
            }),
        );
      });
    });
    Promise.all(pending).then(function () {
      done(fonts);
    });
  };
})();
