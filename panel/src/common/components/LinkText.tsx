import * as React from 'react';

const ADDRESS: RegExp = /(https:\/\/[^\s<>"]*[^\s<>"'.,;:!?)\]])/;

/** Text in which web addresses are links. An article is written as its title, a colon and its address, and shows as its title. */
export const LinkText: React.FC<{ text: string; render?: (text: string) => React.ReactNode }> = ({ text, render = part => part }) => (
  <>
    {text.split(/((?:^|\n)[^\n]*?: https:\/\/[^\s<>"]+(?=\n|$))/).map((block, index) => {
      const article: RegExpExecArray | null = index % 2 ? /^(\n?)([^\n]*?): (https:\/\/\S+)$/.exec(block) : null;
      if (article && article[2].indexOf('https://') === -1) {
        return <React.Fragment key={index}>{article[1]}<a href={article[3]} target="_blank" rel="noopener noreferrer">{article[2]}</a></React.Fragment>;
      }
      return block.split(ADDRESS).map((part, i) => (
        <React.Fragment key={`${index}-${i}`}>{i % 2 ? <a href={part} target="_blank" rel="noopener noreferrer">{part}</a> : render(part)}</React.Fragment>
      ));
    })}
  </>
);
