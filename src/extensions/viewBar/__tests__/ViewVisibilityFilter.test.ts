import { IRawSpView } from '../models/IViewBarModels';
import { filterVisibleViews } from '../services/ViewVisibilityFilter';

describe('ViewVisibilityFilter', () => {
  const sampleViews: IRawSpView[] = [
    {
      Id: '1',
      Title: 'All Items',
      ServerRelativeUrl: '/sites/portal/Lists/scOrders/AllItems.aspx',
      DefaultView: true,
      Hidden: false,
      PersonalView: false
    },
    {
      Id: '2',
      Title: 'My Personal View',
      ServerRelativeUrl: '/sites/portal/Lists/scOrders/Personal.aspx',
      DefaultView: false,
      Hidden: false,
      PersonalView: true
    },
    {
      Id: '3',
      Title: 'Admin Audit',
      ServerRelativeUrl: '/sites/portal/Lists/scOrders/AdminAudit.aspx',
      DefaultView: false,
      Hidden: true,
      PersonalView: false
    },
    {
      Id: '4',
      Title: '',
      ServerRelativeUrl: '/sites/portal/Lists/scOrders/Nameless.aspx',
      DefaultView: false,
      Hidden: true,
      PersonalView: false
    },
    {
      Id: '5',
      Title: 'Merge',
      ServerRelativeUrl: '/sites/portal/scDocs/Forms/MergeForm.aspx',
      DefaultView: false,
      Hidden: true,
      PersonalView: false
    },
    {
      Id: '6',
      Title: 'Repair',
      ServerRelativeUrl: '/sites/portal/scDocs/Forms/Repair.aspx',
      DefaultView: false,
      Hidden: true,
      PersonalView: false
    }
  ];

  it('excludes personal views, system views, and hidden views for standard users', () => {
    const result = filterVisibleViews(sampleViews, false);
    expect(result.map((v) => v.Id)).toEqual(['1']);
  });

  it('includes non-system hidden views for admins and privileged group members', () => {
    const result = filterVisibleViews(sampleViews, true);
    expect(result.map((v) => v.Id)).toEqual(['1', '3']);
  });
});
