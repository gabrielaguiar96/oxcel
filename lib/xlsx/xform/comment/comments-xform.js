const XmlStream = require('../../../utils/xml-stream');
const utils = require('../../../utils/utils');
const BaseXform = require('../base-xform');

const Authors = require('./authors');
const CommentXform = require('./comment-xform');

const CommentsXform = (module.exports = function() {
  this.map = {
    comment: new CommentXform(),
  };
});

utils.inherits(
  CommentsXform,
  BaseXform,
  {
    COMMENTS_ATTRIBUTES: {
      xmlns: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
    },
    ID_ATTRIBUTES: {
      'xmlns:mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
      'mc:Ignorable': 'xr',
      'xmlns:xr': 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision',
    },
  },
  {
    render(xmlStream, model) {
      model = model || this.model;
      xmlStream.openXml(XmlStream.StdDocAttributes);
      const hasIds = model.comments.some(({kept}) => kept && kept.uid);
      xmlStream.openNode('comments', {
        ...CommentsXform.COMMENTS_ATTRIBUTES,
        ...(hasIds && CommentsXform.ID_ATTRIBUTES),
      });

      const authors = new Authors();
      this.map.comment.hasCodes = this.hasCodes;
      model.comments.forEach(comment => {
        comment.author = authors.idOf(comment);
      });
      xmlStream.writeXml(authors.xml);

      // comments
      xmlStream.openNode('commentList');
      model.comments.forEach(comment => {
        this.map.comment.render(xmlStream, comment);
      });
      xmlStream.closeNode();
      xmlStream.closeNode();
    },

    parseOpen(node) {
      if (this.parser) {
        this.parser.parseOpen(node);
        return true;
      }
      switch (node.name) {
        case 'authors':
          this.authors = [];
          return true;
        case 'author':
          this.authors.push('');
          this.isAuthor = true;
          return true;
        case 'commentList':
          this.model = {
            comments: [],
          };
          return true;
        case 'comment':
          this.parser = this.map.comment;
          this.parser.parseOpen(node);
          return true;
        default:
          return false;
      }
    },
    parseText(text) {
      if (this.parser) {
        this.parser.parseText(text);
      } else if (this.isAuthor) {
        this.authors[this.authors.length - 1] += text;
      }
    },
    parseClose(name) {
      switch (name) {
        case 'commentList':
          return false;
        case 'comment': {
          const {model} = this.parser;
          const author = (this.authors || [])[model.authorId];
          if (author && author !== Authors.NOBODY) model.note.author = author;
          this.model.comments.push(model);
          this.parser = undefined;
          return true;
        }
        case 'author':
          this.isAuthor = false;
          return true;
        default:
          if (this.parser) {
            this.parser.parseClose(name);
          }
          return true;
      }
    },
  }
);
