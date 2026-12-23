import * as React from 'react';
import { NormalPeoplePicker, IPersonaProps } from '@fluentui/react';
import { FieldSchema, Person, RegisterService } from '../contracts';
import { errorText } from '../registerLogic';
import styles from './PersonField.module.scss';

export default function PersonField(props: {field:FieldSchema;value:Person|null;service:Pick<RegisterService,'people'|'resolvePerson'>;disabled:boolean;error?:string;onChange(value:Person|null):void;onPending(value:boolean):void}): React.ReactElement {
  const [error,setError] = React.useState('');
  return <div className={styles.personField}>
    <label id={'label-'+props.field.InternalName}>{props.field.Title}{props.field.Required && ' *'}</label>
    <NormalPeoplePicker aria-labelledby={'label-'+props.field.InternalName} disabled={props.disabled} itemLimit={1}
      selectedItems={props.value ? [{text:props.value.Title,id:String(props.value.Id),secondaryText:props.value.EMail}] : []}
      resolveDelay={350} inputProps={{'aria-label':props.field.Title,placeholder:'Search by name or email'}}
      onResolveSuggestions={async text => {
        try {setError('');return (await props.service.people(text)).map(p=>({text:p.text,secondaryText:p.secondaryText,key:p.key}));}
        catch(e) {setError(errorText(e));return [];}
      }}
      onChange={items => {
        if (!items || !items.length) {props.onChange(null);return;}
        const item:IPersonaProps = items[0]; props.onPending(true); setError('');
        props.service.resolvePerson({key:String(item.key),text:String(item.text),secondaryText:item.secondaryText})
          .then(person=>props.onChange(person)).catch(e=>setError(errorText(e))).finally(()=>props.onPending(false));
      }}
      pickerSuggestionsProps={{suggestionsHeaderText:'People',noResultsFoundText:'No matching people',loadingText:'Searching',suggestionsAvailableAlertText:'People suggestions available'}} />
    {(error || props.error) && <p role="alert" className={styles.fieldError}>{error || props.error}</p>}
  </div>;
}
