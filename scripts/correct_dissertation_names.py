"""Correct the transposed forenames on printed p. 78 of the OpenBooks PDF.

Uses the existing embedded Garamond glyphs and retains the original line widths.
The incremental save preserves the other pages, navigation and original metadata.
"""
from pathlib import Path
import argparse,hashlib,re
from pypdf import PdfReader,PdfWriter
from pypdf.generic import ArrayObject,ByteStringObject,ContentStream,FloatObject,NameObject

SOURCE_SHA256='b4807038e03deee13394934c6ee8c74c0c82745424ef0f2e57832cc5e58ad446'

def correct(source,output):
 source=Path(source);output=Path(output)
 assert source.resolve()!=output.resolve(),'Keep the source until validation is complete.'
 assert hashlib.sha256(source.read_bytes()).hexdigest()==SOURCE_SHA256,'Unexpected source edition.'
 reader=PdfReader(source);writer=PdfWriter(reader,incremental=True)
 page=writer.pages[79];font=page['/Resources']['/Font']['/TT1'].get_object()
 pairs=re.findall(rb'<([0-9A-Fa-f]{2})>\s*<([0-9A-Fa-f]{4})>',font['/ToUnicode'].get_object().get_data())
 decode={int(a,16):chr(int(b,16))for a,b in pairs};encode={v:k for k,v in decode.items()}
 widths=font['/Widths'];first=font['/FirstChar']
 stream=ContentStream(page.get_contents(),writer);changes=[]
 for index,(operands,operator)in enumerate(stream.operations):
  if operator!=b'TJ':continue
  array=operands[0];tokens=[]
  for item in array:
   if isinstance(item,(str,bytes)):
    raw=item if isinstance(item,bytes)else item.original_bytes
    tokens.extend(('glyph',c)for c in raw)
   else:tokens.append(('kern',float(item)))
  raw=bytes(v for k,v in tokens if k=='glyph')
  text=''.join(decode.get(v,'\ufffd')for v in raw)
  replacement=next(((a,b)for a,b in [('Nathan','Bruce'),('Bruce','Nathan')]if a+' 'in text),None)
  if replacement is None:continue
  before,after=replacement;assert text.count(before)==1
  a=text.index(before);b=a+len(before);positions=[j for j,(k,v)in enumerate(tokens)if k=='glyph']
  start=positions[a];end=positions[b]if b<len(positions)else len(tokens)
  newer=tokens[:start]+[('glyph',encode[c])for c in after]+tokens[end:]
  def advance(items):return sum(float(widths[v-first])if k=='glyph'else-v for k,v in items)
  delta=advance(newer)-advance(tokens);spaces=sum(k=='glyph'and decode[v]==' 'for k,v in newer)
  adjusted=[]
  for kind,value in newer:
   adjusted.append(ByteStringObject(bytes([value]))if kind=='glyph'else FloatObject(value))
   if kind=='glyph'and decode[value]==' ':adjusted.append(FloatObject(delta/spaces))
  stream.operations[index]=([ArrayObject(adjusted)],operator)
  changes.append((before,after))
 assert changes==[('Nathan','Bruce'),('Bruce','Nathan')],changes
 page.replace_contents(stream)
 writer.add_metadata({'/ModDate':'D:20261210120000+01\'00\''})
 with output.open('wb')as f:writer.write(f)
 final=PdfReader(output);assert len(final.pages)==len(reader.pages)==337
 for i,(old,new)in enumerate(zip(reader.pages,final.pages)):
  if i!=79:assert old.get_contents().get_data()==new.get_contents().get_data(),i
 old=reader.pages[79].extract_text();new=final.pages[79].extract_text()
 assert new==old.replace('Nathan Schneier','Bruce Schneier').replace('Bruce Sanders','Nathan Sanders')
 assert reader.outline==final.outline
 print('Verified: two forenames corrected; all other 336 page contents unchanged.')
 print('SHA-256:',hashlib.sha256(output.read_bytes()).hexdigest())

if __name__=='__main__':
 p=argparse.ArgumentParser();p.add_argument('source');p.add_argument('output');a=p.parse_args();correct(a.source,a.output)
