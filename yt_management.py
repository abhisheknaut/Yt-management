from pymongo import MongoClient
from bson import ObjectId
import win32com.client

# for voice
engine =win32com.client.Dispatch("SAPI.SpVoice")

# database connection
client = MongoClient("mongodb://127.0.0.1:27017/manager_yt",tlsAllowInvalidCertificates = True)
db = client["yt_management"]
# print(client)
video_collection = db["videos"]
# print(video_collection)


# All tasks code here,
def Add_videos(name,time):
    try:
        add = video_collection.insert_one({"name":name,"time":time})
        print("video added successfully !")
    except Exception as e:
        print("your video is not add")
    

def list_videos():
    for video in  video_collection.find():
       print(f"ID :{video['_id']} name :{video['name']} time:{video['time']}")


def update_videos(video_id,newName,newTime):
    change = video_collection.update_one({'_id':ObjectId(video_id)},{"$set":{"name":newName,"time":newTime}})
    print("changes completed successfully")

def delete_video(video_id):
    video_collection.delete_one({'_id':ObjectId(video_id)})
    print("your video delete !")

# command
print('\n YOUTUBE MANAGER APP')
engine.speak('YOUTUBE MANAGER APP')
def main():
    while True:
        print('1, LIST ALL VIDEOS')
        print('2, ADD A NEW VIDEOS')
        print('3, UPDATE VIDEOS')
        print('4, DELETE VIDEO')
        print('5, EXIT')

        choice = int(input("enter the choice : "))
        if choice ==1:
            list_videos()
        elif choice ==2:
            name =input("Enter the video name : ")
            time = input("Enter video time : ")
            Add_videos(name, time)
        elif choice ==3:
            video_id = input('Enter video id : ')
            newName = input("Enter the updated name : ")
            newTime = input("Enter the updated video_time: ")
            update_videos(video_id , newName ,newTime)
        elif choice ==4:
            video_id = input("Enter a id which video do you want to delete : ")
            delete_video(video_id)  
        elif choice ==5:
            break
        else:
            print("please choose a correct option!!")
            
if __name__=="__main__":
    main()