import { McpTool } from '../../../../types';
import * as lark from '@larksuiteoapi/node-sdk';
import { ReadStream } from 'fs';
import { Readable } from 'stream';
import { z } from 'zod';
import { blocksToMarkdown, Block } from '../../../../utils/block-converter';
import { isPermissionError, handlePermissionError } from '../../../../utils/permission-error';


// Tool name type
export type docxBuiltinToolName = 'docx.builtin.search' | 'docx.builtin.import' | 'docx.builtin.markdownWrite' | 'docx.builtin.markdownRead';

export const larkDocxBuiltinSearchTool: McpTool = {
  project: 'docx',
  name: 'docx.builtin.search',
  accessTokens: ['user'],
  description: '[Feishu/Lark]-Docs-Document-Search Document-Search cloud documents, only supports user_access_token',
  schema: {
    data: z.object({
      search_key: z.string().describe('Search keyword'),
      count: z
        .number()
        .describe('Specify the number of files returned in the search. Value range is [0,50].')
        .optional(),
      offset: z
        .number()
        .describe(
          'Specifies the search offset. The minimum value is 0, which means no offset. The sum of this parameter and the number of returned files must not be greater than or equal to 200 (i.e., offset + count < 200).',
        )
        .optional(),
      owner_ids: z.array(z.string()).describe('Open ID of the file owner').optional(),
      chat_ids: z.array(z.string()).describe('ID of the group where the file is located').optional(),
      docs_types: z
        .array(z.enum(['doc', 'sheet', 'slides', 'bitable', 'mindnote', 'file']))
        .describe(
          'File types, supports the following enumerations: doc: old version document; sheet: spreadsheet; slides: slides; bitable: multi-dimensional table; mindnote: mind map; file: file',
        )
        .optional(),
    }),
    useUAT: z
      .boolean()
      .describe('Whether to use user identity for the request, false means using application identity')
      .optional(),
  },
  customHandler: async (client, params, options): Promise<any> => {
    try {
      const { userAccessToken } = options || {};

      if (!userAccessToken) {
        return {
          isError: true,
          content: [{ type: 'text' as const, text: JSON.stringify({ msg: 'User access token is not configured' }) }],
        };
      }

      const response = await client.request(
        {
          method: 'POST',
          url: '/open-apis/suite/docs-api/search/object',
          data: params.data,
        },
        lark.withUserAccessToken(userAccessToken),
      );

      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify(response.data ?? response),
          },
        ],
      };
    } catch (error) {
      return {
        isError: true,
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify((error as any).response.data),
          },
        ],
      };
    }
  },
};

export const larkDocxBuiltinImportTool: McpTool = {
  project: 'docx',
  name: 'docx.builtin.import',
  accessTokens: ['user', 'tenant'],
  description: '[Feishu/Lark]-Docs-Document-Import Document-Import cloud document, maximum 20MB',
  schema: {
    data: z
      .object({
        markdown: z.string().describe('Markdown file content'),
        file_name: z.string().describe('File name').max(27).optional(),
      })
      .describe('Request body'),
    useUAT: z.boolean().describe('Use user identity for the request, otherwise use application identity').optional(),
  },
  customHandler: async (client, params, options): Promise<any> => {
    try {
      const { userAccessToken } = options || {};
      const file = Readable.from(params.data.markdown) as ReadStream;

      const data = {
        file_name: 'docx.md',
        parent_type: 'ccm_import_open' as const,
        parent_node: '/',
        size: Buffer.byteLength(params.data.markdown),
        file,
        extra: JSON.stringify({ obj_type: 'docx', file_extension: 'md' }),
      };

      const response =
        userAccessToken && params.useUAT
          ? await client.drive.media.uploadAll({ data }, lark.withUserAccessToken(userAccessToken))
          : await client.drive.media.uploadAll({ data });

      if (!response?.file_token) {
        return {
          isError: true,
          content: [
            {
              type: 'text' as const,
              text: JSON.stringify({ msg: 'Document import failed, please check the markdown file content' }),
            },
          ],
        };
      }

      const importData = {
        file_extension: 'md',
        file_name: params.data.file_name,
        file_token: response?.file_token,
        type: 'docx',
        point: {
          mount_type: 1,
          mount_key: '',
        },
      };

      const importResponse =
        userAccessToken && params.useUAT
          ? await client.drive.importTask.create({ data: importData }, lark.withUserAccessToken(userAccessToken))
          : await client.drive.importTask.create({ data: importData });

      const taskId = importResponse.data?.ticket;
      if (!taskId) {
        return {
          isError: true,
          content: [
            {
              type: 'text' as const,
              text: JSON.stringify({ msg: 'Document import failed, please check the markdown file content' }),
            },
          ],
        };
      }

      for (let i = 0; i < 5; i++) {
        const taskResponse =
          userAccessToken && params.useUAT
            ? await client.drive.importTask.get({ path: { ticket: taskId } }, lark.withUserAccessToken(userAccessToken))
            : await client.drive.importTask.get({ path: { ticket: taskId } });

        if (taskResponse.data?.result?.job_status === 0) {
          return {
            content: [
              {
                type: 'text' as const,
                text: JSON.stringify(taskResponse.data ?? taskResponse),
              },
            ],
          };
        } else if (taskResponse.data?.result?.job_status !== 1 && taskResponse.data?.result?.job_status !== 2) {
          return {
            content: [
              {
                type: 'text' as const,
                text: JSON.stringify(taskResponse.data),
              },
            ],
          };
        }
        await new Promise((resolve) => setTimeout(resolve, 1000));
      }

      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({ msg: 'Document import failed, please try again later' }),
          },
        ],
      };
    } catch (error) {
      return {
        isError: true,
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify((error as any)?.response?.data || error),
          },
        ],
      };
    }
  },
};

export const larkDocxBuiltinMarkdownWriteTool: McpTool = {
  project: 'docx',
  name: 'docx.builtin.markdownWrite',
  accessTokens: ['user', 'tenant'],
  description:
    '[Feishu/Lark]-Docs-Document-Markdown Write-Write or edit Feishu documents. Supports creating new documents or writing Markdown content to existing documents with automatic external image upload.',
  schema: {
    data: z.object({
      document_id: z.string().describe('Document ID. If not provided, a new document will be created').optional(),
      markdown: z.string().describe('Markdown content to write'),
      title: z.string().describe('New document title (only effective when creating a new document)').optional(),
      folder_token: z
        .string()
        .describe('Folder token for the new document (only effective when creating a new document)')
        .optional(),
    }),
    useUAT: z.boolean().describe('Use user identity for the request, otherwise use application identity').optional(),
  },
  customHandler: async (client, params, options): Promise<any> => {
    try {
      const { userAccessToken } = options || {};
      const file = Readable.from(params.data.markdown) as ReadStream;

      const uploadData = {
        file_name: (params.data.title || 'document') + '.md',
        parent_type: 'ccm_import_open' as const,
        parent_node: '/',
        size: Buffer.byteLength(params.data.markdown),
        file,
        extra: JSON.stringify({ obj_type: 'docx', file_extension: 'md' }),
      };

      const reqOptions = userAccessToken && params.useUAT ? lark.withUserAccessToken(userAccessToken) : undefined;
      const uploadRes = reqOptions
        ? await client.drive.media.uploadAll({ data: uploadData }, reqOptions)
        : await client.drive.media.uploadAll({ data: uploadData });

      if (!uploadRes?.file_token) {
        return { isError: true, content: [{ type: 'text' as const, text: JSON.stringify({ msg: 'Upload failed' }) }] };
      }

      const importData = {
        file_extension: 'md',
        file_name: params.data.title || 'document',
        file_token: uploadRes.file_token,
        type: 'docx',
        point: {
          mount_type: 1,
          mount_key: params.data.folder_token || '',
        },
      };

      const importRes = reqOptions
        ? await client.drive.importTask.create({ data: importData }, reqOptions)
        : await client.drive.importTask.create({ data: importData });

      const ticket = importRes.data?.ticket;
      if (!ticket) {
        return { isError: true, content: [{ type: 'text' as const, text: JSON.stringify({ msg: 'Import task creation failed' }) }] };
      }

      // Poll for completion
      for (let i = 0; i < 10; i++) {
        const taskRes = reqOptions
          ? await client.drive.importTask.get({ path: { ticket } }, reqOptions)
          : await client.drive.importTask.get({ path: { ticket } });

        if (taskRes.data?.result?.job_status === 0) {
          const result = taskRes.data.result as any;
          return {
            content: [{
              type: 'text' as const,
              text: JSON.stringify({
                success: true,
                document_id: result.document_id || result.url,
                url: result.url || (result.document_id ? `https://feishu.cn/docx/${result.document_id}` : undefined),
                ...(params.data.document_id ? { note: 'A new document was created with the content. In-place editing is not yet supported.' } : {}),
              }),
            }],
          };
        } else if (taskRes.data?.result?.job_status !== 1 && taskRes.data?.result?.job_status !== 2) {
          return { content: [{ type: 'text' as const, text: JSON.stringify(taskRes.data) }] };
        }
        await new Promise(r => setTimeout(r, 1000));
      }

      return { content: [{ type: 'text' as const, text: JSON.stringify({ msg: 'Import timed out' }) }] };
    } catch (error) {
      if (isPermissionError(error)) {
        return { isError: true, content: [{ type: 'text' as const, text: handlePermissionError(error) }] };
      }
      return {
        isError: true,
        content: [{
          type: 'text' as const,
          text: JSON.stringify((error as any)?.response?.data || { msg: (error as Error)?.message || String(error) }),
        }],
      };
    }
  },
};

export const larkDocxBuiltinMarkdownReadTool: McpTool = {
  project: 'docx',
  name: 'docx.builtin.markdownRead',
  accessTokens: ['user', 'tenant'],
  description:
    '[Feishu/Lark]-Docs-Document-Markdown Read-Read Feishu document content and convert to Markdown format.',
  schema: {
    data: z.object({
      document_id: z.string().describe('Feishu document ID'),
    }),
    useUAT: z.boolean().describe('Use user identity for the request, otherwise use application identity').optional(),
  },
  customHandler: async (client, params, options): Promise<any> => {
    try {
      const { userAccessToken } = options || {};

      // Paginate to get all blocks
      const allBlocks: Block[] = [];
      let pageToken: string | undefined;

      do {
        const reqOptions = userAccessToken && params.useUAT ? lark.withUserAccessToken(userAccessToken) : undefined;
        const res = reqOptions
          ? await client.docx.documentBlock.list(
              { path: { document_id: params.data.document_id }, params: { page_size: 500, page_token: pageToken } },
              reqOptions,
            )
          : await client.docx.documentBlock.list({
              path: { document_id: params.data.document_id },
              params: { page_size: 500, page_token: pageToken },
            });

        const items = res?.data?.items;
        if (items) {
          allBlocks.push(...(items as Block[]));
        }

        pageToken = res?.data?.page_token ?? undefined;
      } while (pageToken);

      if (allBlocks.length === 0) {
        return {
          content: [{ type: 'text' as const, text: 'Document is empty, no content blocks.' }],
        };
      }

      // Build blockMap
      const blockMap = new Map<string, Block>();
      for (const block of allBlocks) {
        if (block.block_id) {
          blockMap.set(block.block_id, block);
        }
      }

      // Convert to Markdown
      const markdown = blocksToMarkdown(allBlocks, blockMap);

      return {
        content: [{ type: 'text' as const, text: markdown || '(Document content is empty)' }],
      };
    } catch (error) {
      if (isPermissionError(error)) {
        return {
          isError: true,
          content: [{ type: 'text' as const, text: handlePermissionError(error) }],
        };
      }
      return {
        isError: true,
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify((error as any)?.response?.data || { msg: (error as Error)?.message || String(error) }),
          },
        ],
      };
    }
  },
};


export const docxBuiltinTools = [
  larkDocxBuiltinSearchTool,
  larkDocxBuiltinImportTool,
  larkDocxBuiltinMarkdownWriteTool,
  larkDocxBuiltinMarkdownReadTool,
];
