import * as React from 'react';
import type { ISpfxCrudProps } from './ISpfxCrudProps';
import { getSP, getGraph } from '../../../pnpjsConfig';
import { SPFI } from "@pnp/sp";
import { GraphFI } from "@pnp/graph";

import {
  FluentProvider,
  webLightTheme,
  webDarkTheme,
  Button,
  Input,
  Table,
  TableHeader,
  TableRow,
  TableHeaderCell,
  TableBody,
  TableCell,
  Dialog,
  DialogTrigger,
  DialogSurface,
  DialogTitle,
  DialogBody,
  DialogActions,
  DialogContent,
  Field,
  Spinner,
} from '@fluentui/react-components';

export interface IListItem {
  Id: number;
  Title: string;
}

export default function SpfxCrud(props: ISpfxCrudProps) {
  const { isDarkTheme, listName } = props;
  const [items, setItems] = React.useState<IListItem[]>([]);
  const [loading, setLoading] = React.useState<boolean>(false);
  const [error, setError] = React.useState<string | undefined>();
  const [profile, setProfile] = React.useState<any>(null);

  const [isDialogOpen, setIsDialogOpen] = React.useState(false);
  const [currentItem, setCurrentItem] = React.useState<IListItem>({ Id: 0, Title: '' });
  const [formTitle, setFormTitle] = React.useState<string>('');

  const sp: SPFI = getSP();
  const graph: GraphFI = getGraph();

  const loadProfile = async (): Promise<void> => {
    try {
      const user = await graph.me();
      setProfile(user);
    } catch (e) {
      console.error("Error loading profile", e);
    }
  };

  const loadItems = async (): Promise<void> => {
    try {
      setLoading(true);
      setError(undefined);
      const res: any[] = await sp.web.lists.getByTitle(listName).items.select('Id', 'Title')();
      setItems(res as IListItem[]);
    } catch (e: any) {
      setError(e.message || "Error loading items");
      console.error(e);
    } finally {
      setLoading(false);
    }
  };

  React.useEffect(() => {
    void loadProfile();
  }, []);

  React.useEffect(() => {
    if (listName) {
      void loadItems();
    } else {
      setItems([]);
    }
  }, [listName]);

  const openDialog = (item?: IListItem) => {
    if (item) {
      setCurrentItem(item);
      setFormTitle(item.Title);
    } else {
      setCurrentItem({ Id: 0, Title: '' });
      setFormTitle('');
    }
    setIsDialogOpen(true);
  };

  const closeDialog = () => {
    setIsDialogOpen(false);
  };

  const saveItem = async () => {
    if (!formTitle) return;
    try {
      setLoading(true);
      if (currentItem.Id > 0) {
        // Update
        await sp.web.lists.getByTitle(listName).items.getById(currentItem.Id).update({
          Title: formTitle
        });
      } else {
        // Create
        await sp.web.lists.getByTitle(listName).items.add({
          Title: formTitle
        });
      }
      closeDialog();
      await loadItems();
    } catch (e: any) {
      setError(e.message || "Error saving item");
      console.error(e);
      setLoading(false);
    }
  };

  const deleteItem = async (id: number) => {
    if (confirm("Are you sure you want to delete this item?")) {
      try {
        setLoading(true);
        await sp.web.lists.getByTitle(listName).items.getById(id).delete();
        await loadItems();
      } catch (e: any) {
        setError(e.message || "Error deleting item");
        console.error(e);
        setLoading(false);
      }
    }
  };

  return (
    <FluentProvider theme={isDarkTheme ? webDarkTheme : webLightTheme} style={{ padding: '20px' }}>
      <div>
        <h2>SPFx CRUD with Fluent UI v9 and PnPjs</h2>
        {profile && (
          <div style={{ marginBottom: '20px' }}>
            <strong>Current User (Graph API):</strong> {profile.displayName} ({profile.userPrincipalName})
          </div>
        )}

        {error && <div style={{ color: 'red', marginBottom: '10px' }}>Error: {error}</div>}

        {!listName ? (
          <div>Please configure a list name in the web part properties.</div>
        ) : (
          <div>
            <div style={{ display: 'flex', gap: '10px', marginBottom: '20px' }}>
              <Button appearance="primary" onClick={() => openDialog()} disabled={loading}>Add Item</Button>
              <Button onClick={loadItems} disabled={loading}>Refresh</Button>
            </div>

            {loading ? <Spinner /> : (
              <Table aria-label="Items Table">
                <TableHeader>
                  <TableRow>
                    <TableHeaderCell>ID</TableHeaderCell>
                    <TableHeaderCell>Title</TableHeaderCell>
                    <TableHeaderCell>Actions</TableHeaderCell>
                  </TableRow>
                </TableHeader>
                <TableBody>
                  {items.map((item) => (
                    <TableRow key={item.Id}>
                      <TableCell>{item.Id}</TableCell>
                      <TableCell>{item.Title}</TableCell>
                      <TableCell>
                        <Button appearance="subtle" onClick={() => openDialog(item)}>Edit</Button>
                        <Button appearance="subtle" onClick={() => deleteItem(item.Id)}>Delete</Button>
                      </TableCell>
                    </TableRow>
                  ))}
                </TableBody>
              </Table>
            )}

            <Dialog open={isDialogOpen} onOpenChange={(_, data) => setIsDialogOpen(data.open)}>
              <DialogSurface>
                <DialogBody>
                  <DialogTitle>{currentItem.Id > 0 ? 'Edit Item' : 'Add Item'}</DialogTitle>
                  <DialogContent>
                    <Field label="Title" required>
                      <Input value={formTitle} onChange={(e, data) => setFormTitle(data.value)} />
                    </Field>
                  </DialogContent>
                  <DialogActions>
                    <DialogTrigger disableButtonEnhancement>
                      <Button appearance="secondary" onClick={closeDialog}>Cancel</Button>
                    </DialogTrigger>
                    <Button appearance="primary" onClick={saveItem}>Save</Button>
                  </DialogActions>
                </DialogBody>
              </DialogSurface>
            </Dialog>
          </div>
        )}
      </div>
    </FluentProvider>
  );
}
