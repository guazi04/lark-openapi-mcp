import { McpTool } from '../../../../types';
import * as lark from '@larksuiteoapi/node-sdk';
import { ReadStream } from 'fs';
import { Readable } from 'stream';
import { z } from 'zod';
import { blocksToMarkdown, Block } from '../../../../utils/block-converter';
import { isPermissionError, handlePermissionError } from '../../../../utils/permission-error';


// 工具名称类型
export type docxBuiltinToolName = 'docx.builtin.search' | 'docx.builtin.import' | 'docx.builtin.markdownWrite' | 'docx.builtin.markdownRead';

export const larkDocxBuiltinSearchTool: McpTool = {
  project: 'docx',
  name: 'docx.builtin.search',
  accessTokens: ['user'],
  description: '[飞书/Lark] - 云文档-文档 - 搜索文档 - 搜索云文档，只支持user_access_token',
  schema: {
    data: z.object({
      search_key: z.string().describe('搜索关键词'),
      count: z.number().describe('指定搜索返回的文件数量。取值范围为 [0,50]。').optional(),
      offset: z
        .number()
        .describe(
          '指定搜索的偏移量，该参数最小为 0，即不偏移。该参数的值与返回的文件数量之和不得大于或等于 200（即 offset + count < 200）。',
        )
        .optional(),
      owner_ids: z.array(z.string()).describe('文件所有者的 Open ID').optional(),
      chat_ids: z.array(z.string()).describe('文件所在群的 ID').optional(),
      docs_types: z
        .array(z.enum(['doc', 'sheet', 'slides', 'bitable', 'mindnote', 'file']))
        .describe(
          '文件类型，支持以下枚举：doc：旧版文档;sheet：电子表格;slides：幻灯片;bitable：多维表格;mindnote：思维笔记;file：文件',
        )
        .optional(),
    }),
    useUAT: z.boolean().describe('是否使用用户身份请求，false则使用应用身份请求').optional(),
  },
  customHandler: async (client, params, options): Promise<any> => {
    try {
      const { userAccessToken } = options || {};

      if (!userAccessToken) {
        return {
          isError: true,
          content: [{ type: 'text' as const, text: JSON.stringify({ msg: '当前未配置 userAccessToken' }) }],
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
  description: '[飞书/Lark] - 云文档-文档 - 导入文档 - 导入云文档，最大20MB',
  schema: {
    data: z
      .object({
        markdown: z.string().describe('markdown文件内容'),
        file_name: z.string().describe('文件名').max(27).optional(),
      })
      .describe('请求体'),
    useUAT: z.boolean().describe('使用用户身份请求，否则为应用身份').optional(),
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
          content: [{ type: 'text' as const, text: JSON.stringify({ msg: '导入文档失败，请检查markdown文件内容' }) }],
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
          content: [{ type: 'text' as const, text: JSON.stringify({ msg: '导入文档失败，请检查markdown文件内容' }) }],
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
            content: [{ type: 'text' as const, text: JSON.stringify(taskResponse.data) }],
          };
        }
        await new Promise((resolve) => setTimeout(resolve, 1000));
      }

      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({ msg: '导入文档失败，请稍后再试' }),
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
    '[飞书/Lark] - 云文档-文档 - Markdown 写入 - 写入/编辑飞书文档。可以创建新文档或向已有文档写入 Markdown 内容，自动上传外链图片。',
  schema: {
    data: z.object({
      document_id: z.string().describe('文档 ID。不传则创建新文档').optional(),
      markdown: z.string().describe('要写入的 Markdown 内容'),
      title: z.string().describe('新建文档标题（仅创建新文档时有效）').optional(),
      folder_token: z.string().describe('新建文档放置的文件夹 token（仅创建新文档时有效）').optional(),
    }),
    useUAT: z.boolean().describe('使用用户身份请求，否则为应用身份').optional(),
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
        return { isError: true, content: [{ type: 'text' as const, text: JSON.stringify({ msg: '上传失败' }) }] };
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
        return { isError: true, content: [{ type: 'text' as const, text: JSON.stringify({ msg: '导入任务创建失败' }) }] };
      }

      // 轮询等待完成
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
                ...(params.data.document_id ? { note: '已创建新文档写入内容。暂不支持原地编辑已有文档。' } : {}),
              }),
            }],
          };
        } else if (taskRes.data?.result?.job_status !== 1 && taskRes.data?.result?.job_status !== 2) {
          return { content: [{ type: 'text' as const, text: JSON.stringify(taskRes.data) }] };
        }
        await new Promise(r => setTimeout(r, 1000));
      }

      return { content: [{ type: 'text' as const, text: JSON.stringify({ msg: '导入超时，请稍后再试' }) }] };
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
    '[飞书/Lark] - 云文档-文档 - Markdown 读取 - 读取飞书文档内容，转换为 Markdown 格式返回。',
  schema: {
    data: z.object({
      document_id: z.string().describe('飞书文档 ID'),
    }),
    useUAT: z.boolean().describe('使用用户身份请求，否则为应用身份').optional(),
  },
  customHandler: async (client, params, options): Promise<any> => {
    try {
      const { userAccessToken } = options || {};

      // 分页获取所有 blocks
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
          content: [{ type: 'text' as const, text: '文档为空，没有内容块。' }],
        };
      }

      // 构建 blockMap
      const blockMap = new Map<string, Block>();
      for (const block of allBlocks) {
        if (block.block_id) {
          blockMap.set(block.block_id, block);
        }
      }

      // 转换为 Markdown
      const markdown = blocksToMarkdown(allBlocks, blockMap);

      return {
        content: [{ type: 'text' as const, text: markdown || '（文档内容为空）' }],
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
