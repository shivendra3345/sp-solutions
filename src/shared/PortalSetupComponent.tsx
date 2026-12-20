import * as React from 'react';
import {
    Box,
    Button,
    Card,
    CardContent,
    LinearProgress,
    List,
    ListItem,
    ListItemText,
    Typography,
} from '@material-ui/core';
import { SPFI } from '@pnp/sp';
import { getSP } from '../services/pnpjsconfig';
import { Web } from '@pnp/sp/webs';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/fields';

type LogType = 'success' | 'error' | 'info';

interface IPortalSetupState {
    isRunning: boolean;
    progress: number;
    logs: Array<{ message: string; type: LogType }>;
}

const FONT = '-apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif';

export default class PortalSetupComponent extends React.Component<any, IPortalSetupState> {
    public state: IPortalSetupState = {
        isRunning: false,
        progress: 0,
        logs: [],
    };

    private addLog = (message: string, type: LogType = 'info') => {
        this.setState((prev) => ({ logs: [...prev.logs, { message, type }] }));
    };

    private getWeb = (): any => {
        const sp: SPFI = getSP() || getSP(this.props.context);
        const siteUrl = (this.props.context?.pageContext?.site?.absoluteUrl || '').replace(/\/$/, '');
        return Web([sp.web, siteUrl]);
    };

    private async ensureList(web: any, title: string, template: number, description: string): Promise<any> {
        try {
            await web.lists.getByTitle(title).select('Id')();
            this.addLog(`List exists: ${title}`, 'success');
            return web.lists.getByTitle(title);
        } catch (e) {
            this.addLog(`Creating list: ${title}`, 'info');
            await web.lists.add(title, description, template, false);
            this.addLog(`Created list: ${title}`, 'success');
            return web.lists.getByTitle(title);
        }
    }

    private async ensureTextField(list: any, fieldName: string): Promise<void> {
        try {
            await list.fields.getByInternalNameOrTitle(fieldName).select('InternalName')();
            this.addLog(`  Field exists: ${fieldName}`, 'success');
            return;
        } catch (e) {
            await list.fields.addText(fieldName, { Required: false });
            this.addLog(`  Added text field: ${fieldName}`, 'success');
        }
    }

    private async ensureNumberField(list: any, fieldName: string): Promise<void> {
        try {
            await list.fields.getByInternalNameOrTitle(fieldName).select('InternalName')();
            this.addLog(`  Field exists: ${fieldName}`, 'success');
            return;
        } catch (e) {
            await list.fields.addNumber(fieldName, { Required: false });
            this.addLog(`  Added number field: ${fieldName}`, 'success');
        }
    }

    private async ensureBooleanField(list: any, fieldName: string): Promise<void> {
        try {
            await list.fields.getByInternalNameOrTitle(fieldName).select('InternalName')();
            this.addLog(`  Field exists: ${fieldName}`, 'success');
            return;
        } catch (e) {
            await list.fields.addBoolean(fieldName);
            this.addLog(`  Added boolean field: ${fieldName}`, 'success');
        }
    }

    private async ensureNoteField(list: any, fieldName: string): Promise<void> {
        try {
            await list.fields.getByInternalNameOrTitle(fieldName).select('InternalName')();
            this.addLog(`  Field exists: ${fieldName}`, 'success');
            return;
        } catch (e) {
            await list.fields.addMultilineText(fieldName, { RichText: false });
            this.addLog(`  Added note field: ${fieldName}`, 'success');
        }
    }

    private async ensureUserField(list: any, fieldName: string): Promise<void> {
        try {
            await list.fields.getByInternalNameOrTitle(fieldName).select('InternalName')();
            this.addLog(`  Field exists: ${fieldName}`, 'success');
            return;
        } catch (e) {
            await list.fields.addUser(fieldName, { Required: false, SelectionMode: 0 });
            this.addLog(`  Added user field: ${fieldName}`, 'success');
        }
    }

    private ensureSeed = async (list: any, item: Record<string, any>, label: string): Promise<void> => {
        const existing = await list.items.select('Id').top(1)();
        if (existing && existing.length > 0) {
            this.addLog(`Seed exists in ${label}`, 'success');
            return;
        }
        await list.items.add(item);
        this.addLog(`Added seed row in ${label}`, 'success');
    };

    private runProvision = async (): Promise<void> => {
        this.setState({ isRunning: true, progress: 0, logs: [] });

        const web = this.getWeb();

        try {
            this.addLog('Starting non-helpdesk provisioning...', 'info');

            const configList = await this.ensureList(web, 'config', 100, 'Portal configuration list');
            await this.ensureNoteField(configList, 'json');
            await this.ensureNumberField(configList, 'isactive');
            await this.ensureSeed(configList, { Title: 'DefaultConfig', json: '{}', isactive: 1 }, 'config');
            this.setState({ progress: 12 });

            const bannerList = await this.ensureList(web, 'Banner', 100, 'Home page hero banners');
            await this.ensureTextField(bannerList, 'Thumbnail');
            this.setState({ progress: 24 });

            const peopleList = await this.ensureList(web, 'People', 100, 'People spotlight list');
            await this.ensureUserField(peopleList, 'Employee');
            await this.ensureBooleanField(peopleList, 'IsActive');
            this.setState({ progress: 36 });

            const announcementList = await this.ensureList(web, 'Announcement', 100, 'Ticker announcements');
            await this.ensureNoteField(announcementList, 'Description');
            await this.ensureBooleanField(announcementList, 'IsActive');
            this.setState({ progress: 48 });

            const tabsList = await this.ensureList(web, 'Tabs', 100, 'Home tabs list');
            await this.ensureTextField(tabsList, 'Link');
            await this.ensureTextField(tabsList, 'Logo');
            await this.ensureBooleanField(tabsList, 'IsActive');
            await this.ensureNumberField(tabsList, 'TabOrder');
            this.setState({ progress: 60 });

            const quickLinksList = await this.ensureList(web, 'QuickLinks', 100, 'Quick links list');
            await this.ensureTextField(quickLinksList, 'Link');
            await this.ensureBooleanField(quickLinksList, 'IsActive');
            await this.ensureNumberField(quickLinksList, 'Order0');
            this.setState({ progress: 72 });

            this.setState({ progress: 100 });

            this.addLog('Provisioning completed successfully.', 'success');
        } catch (e: any) {
            this.addLog(`Provisioning failed: ${e?.message || String(e)}`, 'error');
        } finally {
            this.setState({ isRunning: false });
        }
    };

    public render(): React.ReactElement<any> {
        const { isRunning, progress, logs } = this.state;

        return (
            <Box p={3} style={{ fontFamily: FONT }}>
                <Card style={{ maxWidth: 980, margin: '0 auto', border: '1px solid #E2E8F0' }}>
                    <CardContent>
                        <Typography variant="h5" style={{ fontWeight: 700, marginBottom: 8 }}>
                            Portal Setup (Non-Helpdesk)
                        </Typography>
                        <Typography variant="body2" style={{ color: '#475569', marginBottom: 16 }}>
                            This provisions lists used by Home and Event Carousel webparts.
                        </Typography>

                        <Button
                            variant="contained"
                            color="primary"
                            disabled={isRunning}
                            onClick={this.runProvision}
                            style={{ textTransform: 'none', fontWeight: 700, marginBottom: 16 }}
                        >
                            {isRunning ? 'Provisioning...' : 'Run Provisioning'}
                        </Button>

                        {isRunning && <LinearProgress variant="determinate" value={progress} />}

                        <List dense>
                            {logs.map((log, idx) => (
                                <ListItem key={`${idx}-${log.message}`}>
                                    <ListItemText
                                        primary={log.message}
                                        primaryTypographyProps={{
                                            style: {
                                                color: log.type === 'error' ? '#B91C1C' : log.type === 'success' ? '#047857' : '#334155',
                                                fontFamily: FONT,
                                            }
                                        }}
                                    />
                                </ListItem>
                            ))}
                        </List>
                    </CardContent>
                </Card>
            </Box>
        );
    }
}
