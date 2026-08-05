import pandas as pd
def get_data(data_dict):

  df=pd.DataFrame(data_dict['data'])

  df["票房"] = df["票房"].astype(int)

  group_dis_sum=df.groupby('制片地区')['票房'].sum()

  group_dis_sum=group_dis_sum.sort_values(ascending=False)

  # print(group_dis_sum,type(group_dis_sum))
  dis_dict={}

  for i in group_dis_sum.index[:3]:

    dis_dict[i]=str(group_dis_sum[i])

  df['评分']=pd.to_numeric(df['评分'],errors='coerce')

  df['评分分组']=df['评分'].apply(_scroe_group)

  group_score_sum=df.groupby('评分分组')['票房'].sum()

  scr_list=["3.0-3.5","9.0-9,5","无评分"]

  score_dict={}

  for i in scr_list:

    score_dict[i]=str(group_score_sum[i])

  list_dict=[dis_dict,score_dict]

  print(list_dict)
  return list_dict