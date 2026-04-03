import * as React from 'react';
import { ListView, IViewField } from "@pnp/spfx-controls-react/lib/ListView";
import { sp } from "@pnp/sp/presets/all";
import { ISmartListViewProps } from './ISmartListViewProps';
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

const SmartListView: React.FC<ISmartListViewProps> = ({ listName, filter, context }) => {
  console.log('WTF 1');

  console.log('listName:', listName);
  console.log('filter:', filter);
  console.log('context exists?', !!context);
  console.log('context type:', typeof context);

 
  const [items, setItems] = React.useState<any[]>([]);
  const [loading, setLoading] = React.useState(true);

  React.useEffect(() => {
    const fetchItems = async () => {
      try {
        sp.setup({
            spfxContext: context as any
          });
        console.log('Fetching items');
        let query = sp.web.lists.getByTitle(listName).items;
        console.log('Items fetched');
        if (filter) {
          query = query.filter(filter);
        }
        
        const results = await query.top(10).get();
        setItems(results);
      } catch (error) {
        console.error('Error fetching items:', error);
      } finally {
        setLoading(false);
      }
    };

    fetchItems();
  }, [listName, filter]);

  const viewFields: IViewField[] = [
    {
      name: "Title",
      displayName: "Title",
      maxWidth: 250,
      minWidth: 100
    },
    {
      name: "MontantApprouve",
      displayName: "Montant Approuve",
      maxWidth: 250,
      minWidth: 100
    },
    {
      name: "Statut_x0020_de_x0020_la_x0020_d",
      displayName: "Statut de la demande",
      maxWidth: 250,
      minWidth: 100
    },
    // Add more fields as needed
  ];

  if (loading) return <div>Loading...</div>;

  return (
    <>
    <ListView
      items={items}
      viewFields={viewFields}
      compact={true}
      selectionMode={0}
    />
    </>
  );
};

export default SmartListView;