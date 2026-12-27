import * as React from 'react';
import { Label } from '@fluentui/react/lib/Label';
import { TagPicker, type ITag } from '@fluentui/react/lib/Pickers';
import type { ISupportHubService } from '../services/ISupportHubService';

// Only addresses are saved with a request, so names are looked up, once for each page.
const known: Record<string, Promise<string>> = {};
function findName(service: ISupportHubService, address: string): Promise<string> {
  if (!known[address]) {
    known[address] = service.searchPeople(address)
      .then(people => people.filter(person => person.email.toLowerCase() === address.toLowerCase())[0]?.name || address, () => address);
  }
  return known[address];
}

/** The names of people from their addresses, which are shown until the names have loaded. */
export function useNames(service: ISupportHubService, addresses: string[]): (address: string) => string {
  const [names, setNames] = React.useState<Record<string, string>>({});
  const all: string = addresses.join(';');
  React.useEffect(() => {
    let current: boolean = true;
    addresses.forEach(address => {
      findName(service, address).then(name => { if (current) { setNames(previous => ({ ...previous, [address]: name })); } }, () => undefined);
    });
    return () => { current = false; };
  }, [service, all]);
  return address => names[address] || address;
}

/** Sam Reid, Alex Morgan and Jo Ellis */
export const listNames = (names: string[]): string =>
  names.length < 2 ? names.join('') : `${names.slice(0, -1).join(', ')} and ${names[names.length - 1]}`;

export interface IPeopleFieldProps {
  service: ISupportHubService;
  /** Email addresses. */
  value: string[];
  /** Addresses that can't be chosen, because they get the emails anyway. */
  exclude?: string[];
  disabled?: boolean;
  /** For when it opens after a click. */
  autoFocus?: boolean;
  /** Leaves out the label above it, for when there is one beside it. */
  hideLabel?: boolean;
  onChange: (value: string[]) => void;
}

/** Chooses people in the organisation to copy in, by typing their name. */
export const PeopleField: React.FC<IPeopleFieldProps> = ({ service, value, exclude = [], disabled, autoFocus, hideLabel, onChange }) => {
  const id: string = React.useId();
  const nameOf = useNames(service, value);
  const search = async (text: string, chosen?: ITag[]): Promise<ITag[]> => {
    if (text.trim().length < 2) {
      return [];
    }
    const taken: string[] = exclude.map(address => address.toLowerCase()).concat((chosen || []).map(tag => String(tag.key)));
    const people = await service.searchPeople(text.trim()).catch(() => []);
    return people.filter(person => taken.indexOf(person.email.toLowerCase()) === -1).map(person => ({ key: person.email.toLowerCase(), name: `${person.name} (${person.email})` }));
  };
  return (
    <div>
      {!hideLabel && <Label htmlFor={id}>CC</Label>}
      <TagPicker
        selectedItems={value.map(address => ({ key: address, name: nameOf(address) }))}
        onResolveSuggestions={search}
        resolveDelay={300}
        getTextFromItem={tag => tag.name}
        pickerSuggestionsProps={{ noResultsFoundText: 'Nobody found', loadingText: 'Looking…' }}
        inputProps={{ id, 'aria-label': 'CC', placeholder: value.length ? undefined : 'Type a name', autoFocus }}
        removeButtonAriaLabel="Remove"
        disabled={disabled}
        onChange={tags => onChange((tags || []).map(tag => String(tag.key)))}
      />
    </div>
  );
};
